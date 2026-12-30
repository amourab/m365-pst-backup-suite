"""Exchange Online Full Access delegation helper (PowerShell ExchangeOnlineManagement).

Allows an Exchange Administrator to audit or grant
Full Access (Read and manage) delegation across Microsoft 365 mailboxes cleanly:
- Uses interactive browser MFA / passkey sign-in via Connect-ExchangeOnline
  (NEVER asks for, stores, or logs any password).
- Grants ONLY FullAccess (-AccessRights FullAccess -InheritanceType All -AutoMapping $false)
  so Outlook is not overloaded by automapping hundreds of mailboxes, and NEVER grants Send As
  or Send on Behalf.
- Skips mailboxes that already have FullAccess for the operator.
- Streams live per-mailbox progress and writes a persistent delegation log file.
"""

from __future__ import annotations

import json
import logging
import os
import subprocess
import tempfile
import threading
import time
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Callable, Optional

from src.config import DEFAULT_OPERATOR_EMAIL, get_logs_dir, redact_secrets

logger = logging.getLogger("m365_pst.delegation")

# Hide console popup window when spawning PowerShell from --windowed .exe
_CREATE_NO_WINDOW = 0x08000000 if os.name == "nt" else 0


@dataclass
class DelegationProgress:
    done: int
    total: int
    mailbox: str
    status: str  # connecting, already_delegated, granted, missing, skipped_self, failed, info
    detail: str = ""


@dataclass
class DelegationSummary:
    operator_email: str
    audit_only: bool
    total_mailboxes: int = 0
    already_delegated: int = 0
    newly_granted: int = 0
    missing_delegation: int = 0
    skipped_self: int = 0
    failed: int = 0
    errors: list[tuple[str, str]] = field(default_factory=list)
    log_file: str = ""
    cancelled: bool = False
    duration_seconds: float = 0.0
    error_banner: str = ""


def _ps_quote(value: str) -> str:
    """Safely single-quote a string for PowerShell."""
    return "'" + value.replace("'", "''") + "'"


def check_exo_module_installed() -> tuple[bool, str]:
    """Check whether ExchangeOnlineManagement PowerShell module is installed."""
    if os.name != "nt":
        return False, "Exchange Online PowerShell delegation is only supported on Windows."

    cmd = [
        "powershell.exe",
        "-NoProfile",
        "-NonInteractive",
        "-Command",
        "$m = Get-Module -ListAvailable ExchangeOnlineManagement | Select-Object -First 1; "
        "if ($m) { Write-Output \"OK|$($m.Version)\" } else { Write-Output 'MISSING' }",
    ]
    try:
        res = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            timeout=25,
            creationflags=_CREATE_NO_WINDOW,
        )
        out = (res.stdout or "").strip()
        for line in out.splitlines():
            if line.startswith("OK|"):
                ver = line.split("|", 1)[1].strip()
                return True, f"ExchangeOnlineManagement v{ver} is installed and ready."
        return (
            False,
            "ExchangeOnlineManagement PowerShell module is not installed yet. "
            "Click 'Install EXO Module' (CurrentUser scope, no admin rights required).",
        )
    except Exception as exc:
        return False, f"Could not check PowerShell module status: {exc}"


def install_exo_module(
    on_log: Optional[Callable[[str], None]] = None,
) -> tuple[bool, str]:
    """Install ExchangeOnlineManagement in CurrentUser scope (no Windows admin needed)."""
    if os.name != "nt":
        return False, "Only supported on Windows."

    ps_script = (
        "$ErrorActionPreference = 'Stop'; "
        "[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; "
        "if (-not (Get-PackageProvider -Name NuGet -ErrorAction SilentlyContinue)) { "
        "  Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force | Out-Null "
        "}; "
        "Install-Module -Name ExchangeOnlineManagement -Scope CurrentUser -Force -AllowClobber; "
        "Write-Output 'INSTALL_OK'"
    )
    if on_log:
        on_log("Installing ExchangeOnlineManagement PowerShell module (CurrentUser scope)...")

    try:
        res = subprocess.run(
            [
                "powershell.exe",
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-Command",
                ps_script,
            ],
            capture_output=True,
            text=True,
            timeout=300,
            creationflags=_CREATE_NO_WINDOW,
        )
        combined = ((res.stdout or "") + "\n" + (res.stderr or "")).strip()
        if res.returncode == 0 and "INSTALL_OK" in combined:
            msg = "Installed ExchangeOnlineManagement PowerShell module successfully."
            if on_log:
                on_log(msg)
            return True, msg
        return (
            False,
            f"Could not install ExchangeOnlineManagement automatically (exit {res.returncode}). "
            f"Details: {combined[:400]}",
        )
    except Exception as exc:
        return False, f"Module installation error: {exc}"


def build_delegation_ps_script(
    operator_email: str,
    target_mailboxes: Optional[list[str]],
    audit_only: bool,
    auto_mapping: bool = False,
) -> str:
    """Generate the Exchange Online PowerShell script for Full Access delegation/audit."""
    op_q = _ps_quote(operator_email.strip())
    audit_flag = "$true" if audit_only else "$false"
    automap_flag = "$true" if auto_mapping else "$false"

    if target_mailboxes:
        addrs = ", ".join(_ps_quote(m.strip()) for m in target_mailboxes if m.strip())
        target_loader = f"$mailboxes = @({addrs})"
    else:
        target_loader = (
            "Write-Output 'EVENT|0|0||connecting|Loading all Exchange Online mailboxes...'\n"
            "$mailboxes = @(Get-EXOMailbox -ResultSize Unlimited "
            "-RecipientTypeDetails UserMailbox,SharedMailbox | "
            "ForEach-Object { $_.PrimarySmtpAddress.ToString() } | Sort-Object -Unique)"
        )

    return f"""$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$operator = {op_q}
$auditOnly = {audit_flag}
$autoMapping = {automap_flag}

try {{
    if (-not (Get-Module -ListAvailable ExchangeOnlineManagement)) {{
        throw "ExchangeOnlineManagement PowerShell module is not installed on this PC. Click 'Install EXO Module' first."
    }}
    Import-Module ExchangeOnlineManagement -ErrorAction Stop
    Write-Output "EVENT|0|0|$operator|connecting|Opening Microsoft 365 sign-in in your web browser ($operator)..."

    $connectParams = @{{
        UserPrincipalName = $operator
        ShowBanner        = $false
        ErrorAction       = 'Stop'
    }}
    # Force system web browser instead of Windows WAM (WAM fails when spawned without a console window)
    $cmdParams = (Get-Command Connect-ExchangeOnline).Parameters
    if ($cmdParams.ContainsKey('DisableWAM')) {{
        $connectParams['DisableWAM'] = $true
    }}
    Connect-ExchangeOnline @connectParams
    Write-Output "EVENT|0|0|$operator|info|Connected to Exchange Online as $operator."

    {target_loader}
    $total = $mailboxes.Count
    Write-Output "EVENT|0|$total||info|Checking Full Access delegation across $total mailbox(es) for $operator..."

    $idx = 0
    foreach ($mb in $mailboxes) {{
        $idx++
        if ($mb.ToLower() -eq $operator.ToLower()) {{
            Write-Output "EVENT|$idx|$total|$mb|skipped_self|Operator's own mailbox (already has full access)."
            continue
        }}
        try {{
            $existing = Get-EXOMailboxPermission -Identity $mb -User $operator -ErrorAction SilentlyContinue |
                Where-Object {{ ($_.AccessRights -contains 'FullAccess') -and (-not $_.Deny) }}
            if ($existing) {{
                Write-Output "EVENT|$idx|$total|$mb|already_delegated|Full Access already in place."
                continue
            }}
            if ($auditOnly) {{
                Write-Output "EVENT|$idx|$total|$mb|missing|Missing Full Access delegation for $operator."
                continue
            }}
            Add-MailboxPermission -Identity $mb -User $operator -AccessRights FullAccess -InheritanceType All -AutoMapping:$autoMapping -Confirm:$false -ErrorAction Stop | Out-Null
            Write-Output "EVENT|$idx|$total|$mb|granted|Granted Full Access (AutoMapping=$autoMapping)."
        }} catch {{
            $errMsg = ($_.Exception.Message -replace '[\\r\\n|]+', ' ').Trim()
            Write-Output "EVENT|$idx|$total|$mb|failed|$errMsg"
        }}
    }}
    Write-Output "EVENT|$total|$total||done|Delegation job finished."
}} catch {{
    $fatal = ($_.Exception.Message -replace '[\\r\\n|]+', ' ').Trim()
    Write-Output "FATAL|$fatal"
    exit 1
}} finally {{
    try {{ Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null }} catch {{}}
}}
"""


def run_delegation_job(
    operator_email: str = DEFAULT_OPERATOR_EMAIL,
    target_mailboxes: Optional[list[str]] = None,
    audit_only: bool = False,
    auto_mapping: bool = False,
    on_progress: Optional[Callable[[DelegationProgress], None]] = None,
    on_log: Optional[Callable[[str], None]] = None,
    cancel_event: Optional[threading.Event] = None,
    logs_dir: Optional[Path] = None,
) -> DelegationSummary:
    """Run Exchange Online Full Access delegation or audit with live streaming progress."""
    started = time.monotonic()
    stamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    log_folder = logs_dir or get_logs_dir()
    log_folder.mkdir(parents=True, exist_ok=True)
    log_path = log_folder / f"delegation_{stamp}.log"

    summary = DelegationSummary(
        operator_email=operator_email.strip() or DEFAULT_OPERATOR_EMAIL,
        audit_only=audit_only,
        log_file=str(log_path),
    )

    def _write_log(line: str) -> None:
        safe = redact_secrets(line)
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(log_path, "a", encoding="utf-8") as fh:
            fh.write(f"{ts} {safe}\n")
        logger.info(safe)
        if on_log:
            on_log(safe)

    if os.name != "nt":
        summary.error_banner = "Exchange Online delegation requires Windows PowerShell."
        _write_log(f"[ERROR] {summary.error_banner}")
        return summary

    if not summary.operator_email or "@" not in summary.operator_email:
        summary.error_banner = "A valid operator email address (e.g. admin@yourdomain.com) is required."
        _write_log(f"[ERROR] {summary.error_banner}")
        return summary

    script_text = build_delegation_ps_script(
        operator_email=summary.operator_email,
        target_mailboxes=target_mailboxes,
        audit_only=audit_only,
        auto_mapping=auto_mapping,
    )

    mode_lbl = "Audit (read-only)" if audit_only else "Grant Full Access (-AutoMapping $false)"
    scope_lbl = f"{len(target_mailboxes)} selected mailbox(es)" if target_mailboxes else "ALL tenant mailboxes"
    _write_log(f"Starting Exchange Online delegation: mode={mode_lbl}, operator={summary.operator_email}, scope={scope_lbl}")

    with tempfile.NamedTemporaryFile(
        mode="w", suffix=".ps1", prefix="m365_delegate_", delete=False, encoding="utf-8"
    ) as tf:
        tf.write(script_text)
        script_path = Path(tf.name)

    proc: Optional[subprocess.Popen[str]] = None
    try:
        proc = subprocess.Popen(
            [
                "powershell.exe",
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                str(script_path),
            ],
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="replace",
            creationflags=_CREATE_NO_WINDOW,
        )

        assert proc.stdout is not None
        for raw_line in proc.stdout:
            if cancel_event and cancel_event.is_set():
                summary.cancelled = True
                _write_log("Delegation job cancelled by operator.")
                proc.terminate()
                break

            line = raw_line.strip()
            if not line:
                continue

            if line.startswith("FATAL|"):
                err = line.split("|", 1)[1].strip()
                if "ExchangeOnlineManagement" in err and "not installed" in err:
                    summary.error_banner = err
                else:
                    summary.error_banner = (
                        f"Exchange Online connection failed: {err}\n\n"
                        "What to do next: Make sure your default web browser is working, "
                        "complete the Microsoft 365 Exchange Admin sign-in in the browser tab "
                        "that opens, or click 'Open Delegation Log' to inspect details."
                    )
                _write_log(f"[ERROR] {summary.error_banner}")
                continue

            if line.startswith("EVENT|"):
                parts = line.split("|", 5)
                if len(parts) == 6:
                    _, done_s, total_s, mb, status, detail = parts
                    done = int(done_s) if done_s.isdigit() else 0
                    total = int(total_s) if total_s.isdigit() else summary.total_mailboxes
                    if total > 0:
                        summary.total_mailboxes = total

                    if status == "already_delegated":
                        summary.already_delegated += 1
                    elif status == "granted":
                        summary.newly_granted += 1
                    elif status == "missing":
                        summary.missing_delegation += 1
                    elif status == "skipped_self":
                        summary.skipped_self += 1
                    elif status == "failed":
                        summary.failed += 1
                        summary.errors.append((mb, detail))

                    if mb:
                        _write_log(f"[{done}/{total}] {mb}: {status.upper()} — {detail}")
                    else:
                        _write_log(detail)

                    if on_progress:
                        on_progress(
                            DelegationProgress(
                                done=done,
                                total=total,
                                mailbox=mb,
                                status=status,
                                detail=detail,
                            )
                        )
                continue

            # Ignore harmless Exchange Online progress noise; log meaningful messages
            if not line.startswith("WARNING: Your connection has been redirected"):
                _write_log(f"[EXO] {line}")

        proc.wait(timeout=15)
    except Exception as exc:
        summary.error_banner = f"Delegation runner error: {exc}"
        _write_log(f"[ERROR] {summary.error_banner}")
    finally:
        if proc and proc.poll() is None:
            try:
                proc.kill()
            except Exception:
                pass
        try:
            script_path.unlink(missing_ok=True)
        except OSError:
            pass

    summary.duration_seconds = time.monotonic() - started
    _write_log(
        f"Delegation finished in {summary.duration_seconds:.1f}s: "
        f"total={summary.total_mailboxes}, already_delegated={summary.already_delegated}, "
        f"newly_granted={summary.newly_granted}, missing={summary.missing_delegation}, "
        f"failed={summary.failed}"
    )
    return summary


@dataclass
class BatchDelegationResult:
    """Result of delegating or revoking a single wave (e.g. 10 mailboxes)."""

    already_delegated: list[str] = field(default_factory=list)
    newly_granted: list[str] = field(default_factory=list)
    skipped_self: list[str] = field(default_factory=list)
    revoked: list[str] = field(default_factory=list)
    failed: dict[str, str] = field(default_factory=dict)
    fatal_error: str = ""


def build_persistent_exo_bridge_script(operator_email: str) -> str:
    """Build a persistent PowerShell bridge script that signs into Exchange Online ONCE
    and handles repeated DELEGATE_BATCH / REVOKE_BATCH / QUIT JSON commands over stdin/stdout.
    """
    op_q = _ps_quote(operator_email.strip() or DEFAULT_OPERATOR_EMAIL)
    return f"""$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::InputEncoding  = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$operator = {op_q}

function Send-Json($obj) {{
    $json = $obj | ConvertTo-Json -Compress -Depth 6
    [Console]::Out.WriteLine("JSON|" + $json)
    [Console]::Out.Flush()
}}

function Connect-ExoSession {{
    if (-not (Get-Module -ListAvailable ExchangeOnlineManagement)) {{
        throw "ExchangeOnlineManagement PowerShell module is not installed on this PC. Open Tools -> Delegate Full Access -> Install EXO Module first."
    }}
    Import-Module ExchangeOnlineManagement -ErrorAction Stop
    Send-Json @{{ type = 'status'; message = "Opening Microsoft 365 sign-in in your browser ($operator)..." }}
    $connectParams = @{{
        UserPrincipalName = $operator
        ShowBanner        = $false
        ErrorAction       = 'Stop'
    }}
    $cmdParams = (Get-Command Connect-ExchangeOnline).Parameters
    if ($cmdParams.ContainsKey('DisableWAM')) {{
        $connectParams['DisableWAM'] = $true
    }}
    Connect-ExchangeOnline @connectParams
    Send-Json @{{ type = 'connected'; operator = $operator }}
}}

try {{
    Connect-ExoSession
    while ($true) {{
        $line = [Console]::In.ReadLine()
        if ($null -eq $line) {{ break }}
        $line = $line.Trim()
        if (-not $line) {{ continue }}
        $req = $line | ConvertFrom-Json
        $cmd = [string]$req.cmd

        if ($cmd -eq 'QUIT') {{
            Send-Json @{{ type = 'bye' }}
            break
        }}
        elseif ($cmd -eq 'PING') {{
            Send-Json @{{ type = 'pong' }}
            continue
        }}
        elseif ($cmd -eq 'DELEGATE_BATCH') {{
            $autoMap = [bool]$req.auto_mapping
            $targets = @($req.mailboxes)
            $mountedSet = New-Object 'System.Collections.Generic.HashSet[string]'
            if ($null -ne $req.already_mounted) {{
                foreach ($m in @($req.already_mounted)) {{
                    $ms = ([string]$m).Trim().ToLower()
                    if ($ms) {{ [void]$mountedSet.Add($ms) }}
                }}
            }}
            $already = New-Object System.Collections.ArrayList
            $granted = New-Object System.Collections.ArrayList
            $selfs   = New-Object System.Collections.ArrayList
            $failed  = @{{}}
            $canSilentPrivate = $false
            try {{
                $afp = (Get-Command Add-MailboxFolderPermission -ErrorAction SilentlyContinue).Parameters
                if ($afp -and $afp.ContainsKey('SendNotificationToUser') -and $afp.ContainsKey('SharingPermissionFlags')) {{
                    $canSilentPrivate = $true
                }}
            }} catch {{}}
            $idx = 0
            $tot = $targets.Count
            foreach ($mb in $targets) {{
                $idx++
                $addr = ([string]$mb).Trim()
                if (-not $addr) {{ continue }}
                if ($addr.ToLower() -eq $operator.ToLower()) {{
                    [void]$selfs.Add($addr)
                    Send-Json @{{ type = 'item'; done = $idx; total = $tot; mailbox = $addr; status = 'skipped_self'; detail = 'Operator own mailbox' }}
                    continue
                }}
                try {{
                    $existing = Get-EXOMailboxPermission -Identity $addr -User $operator -ErrorAction SilentlyContinue |
                        Where-Object {{ ($_.AccessRights -contains 'FullAccess') -and (-not $_.Deny) }}
                    if ($existing) {{
                        if ($autoMap -and (-not $mountedSet.Contains($addr.ToLower()))) {{
                            # Re-apply with AutoMapping=$true in case existing permission was created with AutoMapping=$false
                            Remove-MailboxPermission -Identity $addr -User $operator -AccessRights FullAccess -InheritanceType All -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
                            Add-MailboxPermission -Identity $addr -User $operator -AccessRights FullAccess -InheritanceType All -AutoMapping:$true -Confirm:$false -ErrorAction Stop | Out-Null
                            if ($canSilentPrivate) {{
                                try {{
                                    $calId = "$addr" + ':\\Calendar'
                                    $exFp = Get-EXOMailboxFolderPermission -Identity $calId -User $operator -ErrorAction SilentlyContinue
                                    if ($exFp) {{
                                        Set-MailboxFolderPermission -Identity $calId -User $operator -AccessRights Editor -SharingPermissionFlags Delegate,CanViewPrivateItems -SendNotificationToUser:$false -ErrorAction SilentlyContinue | Out-Null
                                    }} else {{
                                        Add-MailboxFolderPermission -Identity $calId -User $operator -AccessRights Editor -SharingPermissionFlags Delegate,CanViewPrivateItems -SendNotificationToUser:$false -ErrorAction SilentlyContinue | Out-Null
                                    }}
                                }} catch {{}}
                            }}
                            [void]$granted.Add($addr)
                            Send-Json @{{ type = 'item'; done = $idx; total = $tot; mailbox = $addr; status = 'granted'; detail = 'Enabled AutoMapping=True + Turbo CopyTo access' }}
                            continue
                        }}
                        # Ensure CanViewPrivateItems flag is set silently (unlocks native 10x Folder.CopyTo on Inbox!)
                        if ($canSilentPrivate) {{
                            try {{
                                $calId = "$addr" + ':\\Calendar'
                                $exFp = Get-EXOMailboxFolderPermission -Identity $calId -User $operator -ErrorAction SilentlyContinue
                                if (-not $exFp -or ([string]$exFp.SharingPermissionFlags -notlike '*CanViewPrivateItems*')) {{
                                    if ($exFp) {{
                                        Set-MailboxFolderPermission -Identity $calId -User $operator -AccessRights Editor -SharingPermissionFlags Delegate,CanViewPrivateItems -SendNotificationToUser:$false -ErrorAction SilentlyContinue | Out-Null
                                    }} else {{
                                        Add-MailboxFolderPermission -Identity $calId -User $operator -AccessRights Editor -SharingPermissionFlags Delegate,CanViewPrivateItems -SendNotificationToUser:$false -ErrorAction SilentlyContinue | Out-Null
                                    }}
                                }}
                            }} catch {{}}
                        }}
                        [void]$already.Add($addr)
                        Send-Json @{{ type = 'item'; done = $idx; total = $tot; mailbox = $addr; status = 'already_delegated'; detail = 'Full Access already active' }}
                        continue
                    }}
                    Add-MailboxPermission -Identity $addr -User $operator -AccessRights FullAccess -InheritanceType All -AutoMapping:$autoMap -Confirm:$false -ErrorAction Stop | Out-Null
                    if ($canSilentPrivate) {{
                        try {{
                            $calId = "$addr" + ':\\Calendar'
                            $exFp = Get-EXOMailboxFolderPermission -Identity $calId -User $operator -ErrorAction SilentlyContinue
                            if ($exFp) {{
                                Set-MailboxFolderPermission -Identity $calId -User $operator -AccessRights Editor -SharingPermissionFlags Delegate,CanViewPrivateItems -SendNotificationToUser:$false -ErrorAction SilentlyContinue | Out-Null
                            }} else {{
                                Add-MailboxFolderPermission -Identity $calId -User $operator -AccessRights Editor -SharingPermissionFlags Delegate,CanViewPrivateItems -SendNotificationToUser:$false -ErrorAction SilentlyContinue | Out-Null
                            }}
                        }} catch {{}}
                    }}
                    [void]$granted.Add($addr)
                    Send-Json @{{ type = 'item'; done = $idx; total = $tot; mailbox = $addr; status = 'granted'; detail = "Granted Full Access (AutoMapping=$autoMap)" }}
                }} catch {{
                    $errMsg = ($_.Exception.Message -replace '[\\r\\n]+', ' ').Trim()
                    $failed[$addr] = $errMsg
                    Send-Json @{{ type = 'item'; done = $idx; total = $tot; mailbox = $addr; status = 'failed'; detail = $errMsg }}
                }}
            }}
            Send-Json @{{
                type = 'batch_done'
                already_delegated = @($already)
                newly_granted = @($granted)
                skipped_self = @($selfs)
                failed = $failed
            }}
        }}
        elseif ($cmd -eq 'REVOKE_BATCH') {{
            $targets = @($req.mailboxes)
            $revoked = New-Object System.Collections.ArrayList
            $failed  = @{{}}
            foreach ($mb in $targets) {{
                $addr = ([string]$mb).Trim()
                if (-not $addr -or ($addr.ToLower() -eq $operator.ToLower())) {{ continue }}
                try {{
                    Remove-MailboxPermission -Identity $addr -User $operator -AccessRights FullAccess -InheritanceType All -Confirm:$false -ErrorAction Stop | Out-Null
                    try {{
                        $calId = "$addr" + ':\\Calendar'
                        Remove-MailboxFolderPermission -Identity $calId -User $operator -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
                    }} catch {{}}
                    [void]$revoked.Add($addr)
                }} catch {{
                    $failed[$addr] = ($_.Exception.Message -replace '[\\r\\n]+', ' ').Trim()
                }}
            }}
            Send-Json @{{ type = 'revoke_done'; revoked = @($revoked); failed = $failed }}
        }}
        elseif ($cmd -eq 'LIST_MAILBOXES') {{
            $mbs = @(Get-EXOMailbox -ResultSize Unlimited -RecipientTypeDetails UserMailbox,SharedMailbox |
                ForEach-Object {{
                    $smtp = ([string]$_.PrimarySmtpAddress).Trim()
                    $dn   = (([string]$_.DisplayName) -replace '[\\r\\n|]+', ' ').Trim()
                    if ($smtp -and $smtp.Contains('@')) {{
                        @{{ address = $smtp; display_name = $(if ($dn) {{ $dn }} else {{ $smtp }}) }}
                    }}
                }})
            Send-Json @{{ type = 'mailboxes'; items = @($mbs) }}
        }}
        elseif ($cmd -eq 'GET_STATS_BATCH') {{
            $targets = @($req.mailboxes)
            $stats = @{{}}
            $statsErr = ''
            try {{
                foreach ($mb in $targets) {{
                    $addr = ([string]$mb).Trim()
                    if (-not $addr) {{ continue }}
                    $inboxCnt = -1
                    $sentCnt  = -1
                    $totCnt   = -1
                    $szBytes  = -1
                    try {{
                        $inArr = @(Get-EXOMailboxFolderStatistics -Identity $addr -FolderScope Inbox -ErrorAction SilentlyContinue)
                        if ($inArr.Count -eq 0) {{
                            $inArr = @(Get-MailboxFolderStatistics -Identity $addr -FolderScope Inbox -ErrorAction SilentlyContinue)
                        }}
                        if ($inArr.Count -gt 0) {{
                            $inPick = $inArr | Where-Object {{ $_.FolderType -eq 'Inbox' }}
                            $inObj = if ($inPick) {{ @($inPick)[0] }} else {{ $inArr[0] }}
                            if ($inObj -and ($null -ne $inObj.ItemsInFolderAndSubfolders)) {{
                                $inboxCnt = [int]$inObj.ItemsInFolderAndSubfolders
                            }}
                        }}
                    }} catch {{}}
                    try {{
                        $snArr = @(Get-EXOMailboxFolderStatistics -Identity $addr -FolderScope SentItems -ErrorAction SilentlyContinue)
                        if ($snArr.Count -eq 0) {{
                            $snArr = @(Get-MailboxFolderStatistics -Identity $addr -FolderScope SentItems -ErrorAction SilentlyContinue)
                        }}
                        if ($snArr.Count -gt 0) {{
                            $snPick = $snArr | Where-Object {{ $_.FolderType -eq 'SentItems' }}
                            $snObj = if ($snPick) {{ @($snPick)[0] }} else {{ $snArr[0] }}
                            if ($snObj -and ($null -ne $snObj.ItemsInFolderAndSubfolders)) {{
                                $sentCnt = [int]$snObj.ItemsInFolderAndSubfolders
                            }}
                        }}
                    }} catch {{}}
                    try {{
                        $stArr = @(Get-EXOMailboxStatistics -Identity $addr -ErrorAction SilentlyContinue)
                        if ($stArr.Count -eq 0) {{
                            $stArr = @(Get-MailboxStatistics -Identity $addr -ErrorAction SilentlyContinue)
                        }}
                        if ($stArr.Count -gt 0) {{
                            $stObj = $stArr[0]
                            if ($null -ne $stObj.ItemCount) {{
                                $totCnt = [int]$stObj.ItemCount
                            }}
                            if ($null -ne $stObj.TotalItemSize) {{
                                $rawSz = [string]$stObj.TotalItemSize
                                if ($rawSz -match '\\(([0-9,]+)\\s+bytes\\)') {{
                                    $szBytes = [int64]($Matches[1] -replace ',', '')
                                }} elseif ($stObj.TotalItemSize.Value -and $stObj.TotalItemSize.Value.PSObject.Methods['ToBytes']) {{
                                    $szBytes = [int64]$stObj.TotalItemSize.Value.ToBytes()
                                }}
                            }}
                        }}
                    }} catch {{}}
                    $stats[$addr.ToLower()] = @{{
                        inbox_items = $inboxCnt
                        sent_items  = $sentCnt
                        total_items = $totCnt
                        size_bytes  = $szBytes
                    }}
                }}
            }} catch {{
                $statsErr = ($_.Exception.Message -replace '[\\r\\n]+', ' ').Trim()
            }}
            Send-Json @{{ type = 'stats_done'; stats = $stats; error = $statsErr }}
        }}
        elseif ($cmd -eq 'GET_SIZES_BATCH') {{
            $targets = @($req.mailboxes)
            $sizes = @{{}}
            $sizeErr = ''
            $doneCnt = 0
            $totTargets = $targets.Count
            try {{
                foreach ($mb in $targets) {{
                    $doneCnt++
                    $addr = ([string]$mb).Trim()
                    if (-not $addr) {{ continue }}
                    $totCnt  = -1
                    $szBytes = -1
                    try {{
                        $stArr = @(Get-EXOMailboxStatistics -Identity $addr -ErrorAction SilentlyContinue)
                        if ($stArr.Count -eq 0) {{
                            $stArr = @(Get-MailboxStatistics -Identity $addr -ErrorAction SilentlyContinue)
                        }}
                        if ($stArr.Count -gt 0) {{
                            $stObj = $stArr[0]
                            if ($null -ne $stObj.ItemCount) {{
                                $totCnt = [int]$stObj.ItemCount
                            }}
                            if ($null -ne $stObj.TotalItemSize) {{
                                $rawSz = [string]$stObj.TotalItemSize
                                if ($rawSz -match '\\(([0-9,]+)\\s+bytes\\)') {{
                                    $szBytes = [int64]($Matches[1] -replace ',', '')
                                }} elseif ($stObj.TotalItemSize.Value -and $stObj.TotalItemSize.Value.PSObject.Methods['ToBytes']) {{
                                    $szBytes = [int64]$stObj.TotalItemSize.Value.ToBytes()
                                }}
                            }}
                        }}
                    }} catch {{}}
                    $sizes[$addr.ToLower()] = @{{
                        size_bytes  = $szBytes
                        total_items = $totCnt
                    }}
                    if (($doneCnt % 15) -eq 0 -or $doneCnt -eq $totTargets) {{
                        Send-Json @{{ type = 'size_progress'; done = $doneCnt; total = $totTargets }}
                    }}
                }}
            }} catch {{
                $sizeErr = ($_.Exception.Message -replace '[\\r\\n]+', ' ').Trim()
            }}
            Send-Json @{{ type = 'sizes_done'; sizes = $sizes; error = $sizeErr }}
        }}
    }}
}} catch {{
    $fatal = ($_.Exception.Message -replace '[\\r\\n]+', ' ').Trim()
    Send-Json @{{ type = 'fatal'; error = $fatal }}
    exit 1
}} finally {{
    try {{ Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null }} catch {{}}
}}
"""


class PersistentEXOSession:
    """Single-sign-in persistent Exchange Online PowerShell worker for batch-of-10 waves.

    Connects ONCE as operator_email and reuses that authenticated
    session across all 10-account batches (reconnecting automatically if a long pause expires it).
    """

    def __init__(
        self,
        operator_email: str = DEFAULT_OPERATOR_EMAIL,
        on_log: Optional[Callable[[str], None]] = None,
    ) -> None:
        self.operator_email = (operator_email or DEFAULT_OPERATOR_EMAIL).strip()
        self._on_log = on_log
        self._proc: Optional[subprocess.Popen[str]] = None
        self._script_path: Optional[Path] = None
        self._lock = threading.RLock()
        self._connected = False

    def _log(self, msg: str) -> None:
        safe = redact_secrets(msg)
        logger.info(safe)
        if self._on_log:
            self._on_log(safe)

    @property
    def is_connected(self) -> bool:
        return self._connected and self._proc is not None and self._proc.poll() is None

    def connect(self, cancel_event: Optional[threading.Event] = None) -> None:
        """Start the background EXO PowerShell bridge and sign in once."""
        with self._lock:
            if self.is_connected:
                return
            self.close()
            if os.name != "nt":
                raise RuntimeError("Exchange Online delegation requires Windows PowerShell.")
            if not self.operator_email or "@" not in self.operator_email:
                raise RuntimeError(
                    "Operator email address is not configured. Sign into Classic Outlook or set Operator Email in Settings."
                )

            script_text = build_persistent_exo_bridge_script(self.operator_email)
            with tempfile.NamedTemporaryFile(
                mode="w", suffix=".ps1", prefix="m365_exo_bridge_", delete=False, encoding="utf-8"
            ) as tf:
                tf.write(script_text)
                self._script_path = Path(tf.name)

            self._log(
                f"[EXO] Starting persistent Exchange Online session for {self.operator_email} "
                "(one browser sign-in reused for all 10-account batches)..."
            )
            self._proc = subprocess.Popen(
                [
                    "powershell.exe",
                    "-NoProfile",
                    "-ExecutionPolicy",
                    "Bypass",
                    "-File",
                    str(self._script_path),
                ],
                stdin=subprocess.PIPE,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="replace",
                bufsize=1,
                creationflags=_CREATE_NO_WINDOW,
            )

            assert self._proc.stdout is not None
            for raw_line in self._proc.stdout:
                if cancel_event and cancel_event.is_set():
                    self.close()
                    raise RuntimeError("Cancelled while connecting to Exchange Online.")
                line = raw_line.strip()
                if not line:
                    continue
                if line.startswith("JSON|"):
                    try:
                        evt = json.loads(line[5:])
                    except Exception:
                        continue
                    etype = evt.get("type")
                    if etype == "status":
                        self._log(f"[EXO] {evt.get('message', '')}")
                    elif etype == "connected":
                        self._connected = True
                        self._log(f"[EXO] Connected to Exchange Online as {self.operator_email}.")
                        return
                    elif etype == "fatal":
                        err = evt.get("error", "Exchange Online connection failed.")
                        self.close()
                        raise RuntimeError(err)
                elif not line.startswith("WARNING: Your connection has been redirected"):
                    self._log(f"[EXO] {line}")

            rc = self._proc.poll()
            self.close()
            raise RuntimeError(f"Exchange Online PowerShell bridge exited before connecting (code {rc}).")

    def delegate_batch(
        self,
        mailboxes: list[str],
        auto_mapping: bool = True,
        on_item: Optional[Callable[[DelegationProgress], None]] = None,
        cancel_event: Optional[threading.Event] = None,
        already_mounted: Optional[list[str]] = None,
    ) -> BatchDelegationResult:
        """Delegate a wave of mailboxes (e.g. 10 accounts) using the live EXO session."""
        with self._lock:
            if not self.is_connected:
                self.connect(cancel_event=cancel_event)

            assert self._proc is not None and self._proc.stdin is not None and self._proc.stdout is not None
            payload = json.dumps(
                {
                    "cmd": "DELEGATE_BATCH",
                    "mailboxes": list(mailboxes),
                    "auto_mapping": bool(auto_mapping),
                    "already_mounted": [s.strip().lower() for s in (already_mounted or []) if s],
                }
            )
            try:
                self._proc.stdin.write(payload + "\n")
                self._proc.stdin.flush()
            except OSError:
                # Session dropped (e.g. after long checkpoint pause) — reconnect once cleanly
                self._log("[EXO] Session expired during pause — reconnecting to Exchange Online...")
                self.connect(cancel_event=cancel_event)
                assert self._proc is not None and self._proc.stdin is not None
                self._proc.stdin.write(payload + "\n")
                self._proc.stdin.flush()

            res = BatchDelegationResult()
            assert self._proc.stdout is not None
            for raw_line in self._proc.stdout:
                if cancel_event and cancel_event.is_set():
                    res.fatal_error = "Cancelled by operator."
                    return res
                line = raw_line.strip()
                if not line:
                    continue
                if line.startswith("JSON|"):
                    try:
                        evt = json.loads(line[5:])
                    except Exception:
                        continue
                    etype = evt.get("type")
                    if etype == "item":
                        prog = DelegationProgress(
                            done=int(evt.get("done", 0)),
                            total=int(evt.get("total", len(mailboxes))),
                            mailbox=str(evt.get("mailbox", "")),
                            status=str(evt.get("status", "info")),
                            detail=str(evt.get("detail", "")),
                        )
                        self._log(f"[EXO {prog.done}/{prog.total}] {prog.mailbox}: {prog.status.upper()} — {prog.detail}")
                        if on_item:
                            on_item(prog)
                    elif etype == "batch_done":
                        res.already_delegated = list(evt.get("already_delegated") or [])
                        res.newly_granted = list(evt.get("newly_granted") or [])
                        res.skipped_self = list(evt.get("skipped_self") or [])
                        res.failed = dict(evt.get("failed") or {})
                        return res
                    elif etype == "fatal":
                        res.fatal_error = str(evt.get("error", "Exchange Online fatal error"))
                        self.close()
                        return res
                elif not line.startswith("WARNING: Your connection has been redirected"):
                    self._log(f"[EXO] {line}")

            res.fatal_error = "Exchange Online PowerShell bridge stopped unexpectedly."
            self.close()
            return res

    def get_batch_mailbox_stats(
        self,
        mailboxes: list[str],
        cancel_event: Optional[threading.Event] = None,
    ) -> dict[str, dict[str, int]]:
        """Query Exchange Online for exact Inbox, SentItems, and total item counts for a batch.

        Used to verify that exported .pst files are genuinely usable (catching false 0-item 265 KB
        stubs caused by un-synced Cached Mode stores) AND to skip slow MAPI pre-scans!
        """
        with self._lock:
            if not mailboxes or not self.is_connected:
                return {}
            assert self._proc is not None and self._proc.stdin is not None and self._proc.stdout is not None
            payload = json.dumps({"cmd": "GET_STATS_BATCH", "mailboxes": list(mailboxes)})
            try:
                self._proc.stdin.write(payload + "\n")
                self._proc.stdin.flush()
            except OSError:
                return {}

            for raw_line in self._proc.stdout:
                if cancel_event and cancel_event.is_set():
                    return {}
                line = raw_line.strip()
                if line.startswith("JSON|"):
                    try:
                        evt = json.loads(line[5:])
                    except Exception:
                        continue
                    if evt.get("type") == "stats_done":
                        raw = evt.get("stats") or {}
                        err_txt = str(evt.get("error") or "").strip()
                        if err_txt:
                            self._log(f"[EXO Verify WARNING] Stats query note: {err_txt}")
                        out: dict[str, dict[str, int]] = {}
                        for k, v in raw.items():
                            if isinstance(v, dict):
                                out[str(k).lower()] = {
                                    "inbox_items": int(v.get("inbox_items", -1)),
                                    "sent_items": int(v.get("sent_items", -1)),
                                    "total_items": int(v.get("total_items", -1)),
                                    "size_bytes": int(v.get("size_bytes", -1)),
                                }
                        return out
                    if evt.get("type") == "fatal":
                        self._log(f"[EXO Verify WARNING] Session reported fatal error during stats: {evt.get('error', '')}")
                        self.close()
                        return {}
            return {}

    def get_mailbox_sizes(
        self,
        mailboxes: list[str],
        cancel_event: Optional[threading.Event] = None,
        on_progress: Optional[Callable[[int, int], None]] = None,
    ) -> dict[str, dict[str, int]]:
        """Fast 1-call-per-mailbox size query (TotalItemSize bytes + ItemCount) for smallest-to-biggest sorting."""
        with self._lock:
            if not mailboxes:
                return {}
            if not self.is_connected:
                self.connect(cancel_event=cancel_event)
            assert self._proc is not None and self._proc.stdin is not None and self._proc.stdout is not None
            payload = json.dumps({"cmd": "GET_SIZES_BATCH", "mailboxes": list(mailboxes)})
            try:
                self._proc.stdin.write(payload + "\n")
                self._proc.stdin.flush()
            except OSError:
                return {}

            for raw_line in self._proc.stdout:
                if cancel_event and cancel_event.is_set():
                    return {}
                line = raw_line.strip()
                if line.startswith("JSON|"):
                    try:
                        evt = json.loads(line[5:])
                    except Exception:
                        continue
                    etype = evt.get("type")
                    if etype == "size_progress":
                        if on_progress:
                            on_progress(int(evt.get("done", 0)), int(evt.get("total", len(mailboxes))))
                    elif etype == "sizes_done":
                        raw = evt.get("sizes") or {}
                        err_txt = str(evt.get("error") or "").strip()
                        if err_txt:
                            self._log(f"[EXO Size Sort Note] {err_txt}")
                        out: dict[str, dict[str, int]] = {}
                        for k, v in raw.items():
                            if isinstance(v, dict):
                                out[str(k).lower()] = {
                                    "size_bytes": int(v.get("size_bytes", -1)),
                                    "total_items": int(v.get("total_items", -1)),
                                }
                        return out
                    elif etype == "fatal":
                        self._log(f"[EXO Size Sort WARNING] Session reported fatal error: {evt.get('error', '')}")
                        self.close()
                        return {}
            return {}

    def revoke_batch(
        self,
        mailboxes: list[str],
        cancel_event: Optional[threading.Event] = None,
    ) -> tuple[list[str], dict[str, str]]:
        """Optionally revoke Full Access from completed mailboxes after their PST is exported."""
        with self._lock:
            if not mailboxes or not self.is_connected:
                return [], {}
            assert self._proc is not None and self._proc.stdin is not None and self._proc.stdout is not None
            payload = json.dumps({"cmd": "REVOKE_BATCH", "mailboxes": list(mailboxes)})
            try:
                self._proc.stdin.write(payload + "\n")
                self._proc.stdin.flush()
            except OSError:
                return [], {"_session": "EXO session closed before revoke."}

            for raw_line in self._proc.stdout:
                if cancel_event and cancel_event.is_set():
                    return [], {}
                line = raw_line.strip()
                if line.startswith("JSON|"):
                    try:
                        evt = json.loads(line[5:])
                    except Exception:
                        continue
                    if evt.get("type") == "revoke_done":
                        return list(evt.get("revoked") or []), dict(evt.get("failed") or {})
                    if evt.get("type") == "fatal":
                        return [], {"_fatal": str(evt.get("error", ""))}
            return [], {}

    def close(self) -> None:
        """Gracefully disconnect Exchange Online and terminate the PowerShell bridge."""
        with self._lock:
            self._connected = False
            proc = self._proc
            self._proc = None
            if proc is not None:
                try:
                    if proc.poll() is None and proc.stdin is not None:
                        proc.stdin.write(json.dumps({"cmd": "QUIT"}) + "\n")
                        proc.stdin.flush()
                        proc.wait(timeout=8)
                except Exception:
                    try:
                        proc.kill()
                    except Exception:
                        pass
            if self._script_path is not None:
                try:
                    self._script_path.unlink(missing_ok=True)
                except OSError:
                    pass
                self._script_path = None


def build_list_mailboxes_ps_script(operator_email: str) -> str:
    """Build an Exchange Online PowerShell script that fetches all User & Shared mailboxes.

    Uses interactive browser sign-in (-DisableWAM) — never asks for or stores passwords.
    Completely bypasses Classic Outlook GAL / Object Model Guard / OAB hangs.
    """
    op_q = _ps_quote((operator_email or DEFAULT_OPERATOR_EMAIL).strip())
    return f"""$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$operator = {op_q}

try {{
    if (-not (Get-Module -ListAvailable ExchangeOnlineManagement)) {{
        throw "ExchangeOnlineManagement PowerShell module is not installed on this PC. Click 'Grant Delegation' -> 'Install EXO Module' first."
    }}
    Import-Module ExchangeOnlineManagement -ErrorAction Stop
    Write-Output "STATUS|Opening Microsoft 365 sign-in in your web browser ($operator)..."

    $connectParams = @{{
        UserPrincipalName = $operator
        ShowBanner        = $false
        ErrorAction       = 'Stop'
    }}
    $cmdParams = (Get-Command Connect-ExchangeOnline).Parameters
    if ($cmdParams.ContainsKey('DisableWAM')) {{
        $connectParams['DisableWAM'] = $true
    }}
    Connect-ExchangeOnline @connectParams
    Write-Output "STATUS|Connected as $operator. Fetching all Exchange Online mailboxes..."

    $count = 0
    Get-EXOMailbox -ResultSize Unlimited -RecipientTypeDetails UserMailbox,SharedMailbox | ForEach-Object {{
        $smtp = ([string]$_.PrimarySmtpAddress).Trim()
        $dn   = (([string]$_.DisplayName) -replace '[\\r\\n|]+', ' ').Trim()
        if ($smtp -and $smtp.Contains('@')) {{
            if (-not $dn) {{ $dn = $smtp }}
            $count++
            Write-Output "MB|$dn|$smtp"
        }}
    }}
    Write-Output "DONE|$count"
}} catch {{
    $fatal = ($_.Exception.Message -replace '[\\r\\n|]+', ' ').Trim()
    Write-Output "FATAL|$fatal"
    exit 1
}} finally {{
    try {{ Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null }} catch {{}}
}}
"""


def fetch_exo_mailboxes(
    operator_email: str = DEFAULT_OPERATOR_EMAIL,
    on_log: Optional[Callable[[str], None]] = None,
    cancel_event: Optional[threading.Event] = None,
) -> tuple[list[tuple[str, str]], str]:
    """Fetch all UserMailbox + SharedMailbox entries directly from Exchange Online.

    Returns (list_of_(address, display_name), error_message).
    """
    def _log(msg: str) -> None:
        safe = redact_secrets(msg)
        logger.info(safe)
        if on_log:
            on_log(safe)

    if os.name != "nt":
        return [], "Exchange Online PowerShell requires Windows."

    op = (operator_email or DEFAULT_OPERATOR_EMAIL).strip()
    script_text = build_list_mailboxes_ps_script(op)
    _log(f"[EXO Directory] Loading all Microsoft 365 mailboxes from Exchange Online as {op}...")

    with tempfile.NamedTemporaryFile(
        mode="w", suffix=".ps1", prefix="m365_exo_list_", delete=False, encoding="utf-8"
    ) as tf:
        tf.write(script_text)
        script_path = Path(tf.name)

    results: list[tuple[str, str]] = []
    seen: set[str] = set()
    error_msg = ""
    proc: Optional[subprocess.Popen[str]] = None
    try:
        proc = subprocess.Popen(
            [
                "powershell.exe",
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                str(script_path),
            ],
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            encoding="utf-8",
            errors="replace",
            creationflags=_CREATE_NO_WINDOW,
        )
        assert proc.stdout is not None
        for raw_line in proc.stdout:
            if cancel_event and cancel_event.is_set():
                proc.terminate()
                return results, "Cancelled by operator."
            line = raw_line.strip()
            if not line:
                continue
            if line.startswith("STATUS|"):
                _log(f"[EXO Directory] {line.split('|', 1)[1].strip()}")
            elif line.startswith("MB|"):
                parts = line.split("|", 2)
                if len(parts) == 3:
                    dn = parts[1].strip()
                    smtp = parts[2].strip()
                    lower = smtp.lower()
                    if "@" in smtp and lower not in seen:
                        seen.add(lower)
                        results.append((smtp, dn or smtp))
            elif line.startswith("FATAL|"):
                error_msg = line.split("|", 1)[1].strip()
                _log(f"[EXO Directory ERROR] {error_msg}")
            elif line.startswith("DONE|"):
                _log(f"[EXO Directory] Retrieved {len(results)} mailbox(es) from Exchange Online.")
            elif not line.startswith("WARNING: Your connection has been redirected"):
                _log(f"[EXO] {line}")
        proc.wait(timeout=15)
    except Exception as exc:
        error_msg = f"Exchange Online mailbox lookup failed: {exc}"
        _log(f"[EXO Directory ERROR] {error_msg}")
    finally:
        if proc and proc.poll() is None:
            try:
                proc.kill()
            except Exception:
                pass
        try:
            script_path.unlink(missing_ok=True)
        except OSError:
            pass

    results.sort(key=lambda pair: (pair[1].lower(), pair[0].lower()))
    return results, error_msg
