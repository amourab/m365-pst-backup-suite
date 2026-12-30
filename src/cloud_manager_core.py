"""Core engine for M365 PST Cloud Manager (standalone companion tool).

Focuses exclusively on:
1. Managing the PST export folder (default: C:\\MailboxBackups):
   - Classifies every file (READY, EXPORTING, LOCKED by Outlook, INVALID 265 KB stub, CORRUPT,
     LEGACY .inprogress, PROBE, FOREIGN).
   - Safe non-destructive sanitization (moves bad stubs to _quarantine_invalid/, cleans probes & temp,
     rescues completed files, never touches active .exporting files or foreign files).
2. Verified Cloud Upload & Local Cleanup (Google Drive default + Microsoft OneDrive support):
   - Reuses the existing rclone binary & saved OAuth credential in %LOCALAPPDATA%\\M365-PST-Downloader\\
     (Google Drive remote 'm365_pst_gdrive:' targeting the user-configured Drive folder URL/ID).
   - Also supports Microsoft OneDrive ('m365_pst_onedrive:' with one-click browser OAuth & target folder).
   - Smart remote deduplication: checks if an identical file (exact size + hash) is ALREADY on the
     cloud before uploading, avoiding wasted hours re-uploading multi-GB PSTs!
   - Live rclone progress streaming (% complete, MB/s speed, ETA) at BELOW_NORMAL CPU priority.
   - Auto-throttles bandwidth whenever an active '.exporting' marker is detected in the folder so
     M365-PST-Downloader keeps full speed, and lifts to UNLIMITED speed when no export is running.
   - Strict 2-factor verification (exact byte size + MD5/QuickXorHash/SHA1) + SQLite & portable
     '_completed_accounts.json' update BEFORE deleting any local PST.
"""

from __future__ import annotations

import csv
import json
import logging
import os
import re
import shutil
import subprocess
import threading
import time
from dataclasses import asdict, dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Callable, Optional

from src.config import (
    DEFAULT_GDRIVE_FOLDER_ID,
    DEFAULT_GDRIVE_FOLDER_URL,
    MIN_VALID_PST_BYTES,
    format_bytes,
    get_app_data_dir,
    redact_secrets,
)
from src.gdrive_uploader import (
    RCLONE_REMOTE_NAME,
    _RCLONE_CREATION_FLAGS,
    _is_file_lock_error,
    compute_file_md5,
    connect_gdrive_interactive,
    ensure_rclone_installed,
    find_rclone_exe,
    get_rclone_config_path,
    is_gdrive_connected,
    parse_gdrive_folder_id,
)
from src.outlook_export import inspect_pst_binary_header
from src.state_store import COMPLETED_LEDGER_FILENAME, QUARANTINE_DIR_NAME, StateStore

logger = logging.getLogger("m365_pst.cloud_manager")

CLOUD_MANAGER_VERSION = "1.2.0"
PROVIDER_GDRIVE = "gdrive"
PROVIDER_ONEDRIVE = "onedrive"
ONEDRIVE_REMOTE_NAME = "m365_pst_onedrive"
DEFAULT_EXPORT_FOLDER = r"C:\MailboxBackups"
DEFAULT_ONEDRIVE_FOLDER = "MailboxBackups"

_CREATE_NO_WINDOW = 0x08000000 if os.name == "nt" else 0
_DATE_SUFFIX_RE = re.compile(r"_\d{4}-\d{2}-\d{2}_to_\d{4}-\d{2}-\d{2}$")
_COPY_SUFFIX_RE = re.compile(r"\s*\(\d+\)$")
# Matches rclone --stats-one-line output like:
# "123.45 MiB / 1.600 GiB, 8%, 18.42 MiB/s, ETA 1m22s"
_RCLONE_STATS_RE = re.compile(
    r"([0-9.]+\s*[A-Za-z]+)\s*/\s*([0-9.]+\s*[A-Za-z]+),\s*(\d+)%,\s*([0-9.]+\s*[A-Za-z/]+),\s*ETA\s*([^\s,]+)"
)


def get_cloud_manager_config_path(app_data_dir: Optional[Path] = None) -> Path:
    base = app_data_dir or get_app_data_dir()
    base.mkdir(parents=True, exist_ok=True)
    return base / "cloud_manager_config.json"


@dataclass
class CloudManagerSettings:
    """Non-secret persisted settings for M365 PST Cloud Manager."""

    provider: str = PROVIDER_GDRIVE  # "gdrive" (default, reuses saved credential & URL) or "onedrive"
    export_folder: str = DEFAULT_EXPORT_FOLDER
    gdrive_folder_url: str = DEFAULT_GDRIVE_FOLDER_URL
    onedrive_folder_path: str = DEFAULT_ONEDRIVE_FOLDER
    delete_local_after_verify: bool = True
    auto_dedupe_online: bool = True
    auto_watch_interval_seconds: int = 30
    order_mode: str = "smallest_first"  # "smallest_first" | "largest_first" | "name"
    bwlimit_mode: str = "15M"  # "Unlimited", "25M", "15M", "10M", "5M"
    auto_throttle_when_exporting: bool = True
    keep_server_awake: bool = True

    def clamp(self) -> "CloudManagerSettings":
        if self.provider not in (PROVIDER_GDRIVE, PROVIDER_ONEDRIVE):
            self.provider = PROVIDER_GDRIVE
        self.export_folder = (self.export_folder or DEFAULT_EXPORT_FOLDER).strip()
        self.gdrive_folder_url = (self.gdrive_folder_url or DEFAULT_GDRIVE_FOLDER_URL).strip()
        self.onedrive_folder_path = (self.onedrive_folder_path or DEFAULT_ONEDRIVE_FOLDER).strip().strip("/\\")
        if not self.onedrive_folder_path:
            self.onedrive_folder_path = DEFAULT_ONEDRIVE_FOLDER
        try:
            self.auto_watch_interval_seconds = max(10, min(600, int(self.auto_watch_interval_seconds)))
        except (TypeError, ValueError):
            self.auto_watch_interval_seconds = 30
        if self.order_mode not in ("smallest_first", "largest_first", "name"):
            self.order_mode = "smallest_first"
        self.bwlimit_mode = (self.bwlimit_mode or "15M").strip()
        return self

    @classmethod
    def load(cls, path: Optional[Path] = None) -> "CloudManagerSettings":
        cfg = path or get_cloud_manager_config_path()
        if not cfg.exists():
            return cls().clamp()
        try:
            raw = json.loads(cfg.read_text(encoding="utf-8"))
            if not isinstance(raw, dict):
                return cls().clamp()
            known = {f.name for f in cls.__dataclass_fields__.values()}
            return cls(**{k: v for k, v in raw.items() if k in known}).clamp()
        except Exception:
            return cls().clamp()

    def save(self, path: Optional[Path] = None) -> Path:
        self.clamp()
        cfg = path or get_cloud_manager_config_path()
        cfg.parent.mkdir(parents=True, exist_ok=True)
        tmp = cfg.with_suffix(".tmp")
        tmp.write_text(json.dumps(asdict(self), indent=2), encoding="utf-8")
        tmp.replace(cfg)
        return cfg


@dataclass
class FolderFileEntry:
    """Inspection record for a single file inside the PST export folder."""

    path: Path
    filename: str
    mailbox: str
    size_bytes: int
    modified_iso: str
    state: str  # ready | exporting | locked | invalid_stub | corrupt | inprogress | probe | foreign | uploaded
    header_info: str
    detail: str = ""
    remote_verified: bool = False


@dataclass
class FolderScanSummary:
    """Snapshot of the export folder contents and disk space."""

    folder: str
    entries: list[FolderFileEntry] = field(default_factory=list)
    free_bytes: int = 0
    total_bytes: int = 0
    has_active_export: bool = False
    ledger_done_count: int = 0
    ledger_uploaded_count: int = 0

    @property
    def ready_entries(self) -> list[FolderFileEntry]:
        return [e for e in self.entries if e.state == "ready"]

    @property
    def ready_bytes(self) -> int:
        return sum(e.size_bytes for e in self.ready_entries)

    @property
    def locked_or_exporting_entries(self) -> list[FolderFileEntry]:
        return [e for e in self.entries if e.state in ("exporting", "locked")]

    @property
    def invalid_entries(self) -> list[FolderFileEntry]:
        return [e for e in self.entries if e.state in ("invalid_stub", "corrupt", "probe", "inprogress")]

    @property
    def foreign_entries(self) -> list[FolderFileEntry]:
        return [e for e in self.entries if e.state == "foreign"]


@dataclass
class TransferProgress:
    """Live transfer status for UI progress bar & speed display."""

    active: bool = False
    filename: str = ""
    mailbox: str = ""
    provider: str = PROVIDER_GDRIVE
    percent: float = 0.0
    transferred_str: str = ""
    total_str: str = ""
    speed_str: str = ""
    eta_str: str = ""
    phase: str = "Idle"
    bwlimit_active: str = ""


@dataclass
class CloudUploadOutcome:
    mailbox: str
    filename: str
    local_path: str
    size_bytes: int = 0
    uploaded: bool = False
    deduplicated: bool = False
    verified: bool = False
    local_deleted: bool = False
    locked: bool = False
    duration_seconds: float = 0.0
    error: str = ""


@dataclass
class EngineStats:
    running: bool = False
    auto_watch: bool = False
    uploaded_count: int = 0
    deduped_count: int = 0
    uploaded_bytes: int = 0
    freed_bytes: int = 0
    failed_count: int = 0
    locked_count: int = 0
    remaining_ready: int = 0
    last_error: str = ""
    last_scan_time: str = ""


@dataclass
class DriveQuotaInfo:
    """Google Drive / OneDrive storage quota from 'rclone about --json'."""

    total_bytes: int = 0
    used_bytes: int = 0
    free_bytes: int = 0
    trashed_bytes: int = 0

    def format_summary(self) -> str:
        if self.total_bytes > 0:
            pct = (self.used_bytes / self.total_bytes) * 100.0
            trash_part = f" • Trash {format_bytes(self.trashed_bytes)}" if self.trashed_bytes > 0 else ""
            return (
                f"{format_bytes(self.used_bytes)} / {format_bytes(self.total_bytes)} "
                f"({pct:.1f}% used • {format_bytes(self.free_bytes)} free{trash_part})"
            )
        if self.used_bytes > 0:
            return f"{format_bytes(self.used_bytes)} used"
        return "Quota unavailable"


@dataclass
class RemoteDriveFile:
    """Single file entry stored inside the target Google Drive / OneDrive folder."""

    file_id: str
    name: str
    mailbox: str
    size_bytes: int
    md5: str
    mod_time: str
    health: str  # valid | duplicate | stub_265kb | inprogress | tiny | foreign
    detail: str = ""


@dataclass
class RemoteDriveInventory:
    """Full inventory snapshot of the remote Google Drive / OneDrive backup folder."""

    files: list[RemoteDriveFile] = field(default_factory=list)
    subfolders: list[str] = field(default_factory=list)
    quota: Optional[DriveQuotaInfo] = None
    error: str = ""

    @property
    def total_bytes(self) -> int:
        return sum(f.size_bytes for f in self.files)

    @property
    def valid_files(self) -> list[RemoteDriveFile]:
        return [f for f in self.files if f.health == "valid"]

    @property
    def duplicate_files(self) -> list[RemoteDriveFile]:
        return [f for f in self.files if f.health == "duplicate"]

    @property
    def bad_files(self) -> list[RemoteDriveFile]:
        return [f for f in self.files if f.health in ("stub_265kb", "inprogress", "tiny")]

    @property
    def foreign_files(self) -> list[RemoteDriveFile]:
        return [f for f in self.files if f.health == "foreign"]


@dataclass
class AccountAuditRow:
    """Cross-check comparing Google Drive vs local folder vs known Microsoft 365 accounts."""

    mailbox: str
    display_name: str
    status: str  # on_drive | both_match | both_mismatch | local_only | missing
    drive_file: str = ""
    drive_bytes: int = 0
    drive_md5: str = ""
    local_file: str = ""
    local_bytes: int = 0
    detail: str = ""


def parse_rclone_progress_line(line: str) -> Optional[tuple[float, str, str, str, str]]:
    """Parse rclone --stats-one-line output -> (percent, transferred, total, speed, eta)."""
    m = _RCLONE_STATS_RE.search(line or "")
    if not m:
        return None
    transferred, total, pct_s, speed, eta = m.groups()
    try:
        pct = max(0.0, min(100.0, float(pct_s)))
    except ValueError:
        pct = 0.0
    return pct, transferred.strip(), total.strip(), speed.strip(), eta.strip()


def is_onedrive_connected(app_data_dir: Optional[Path] = None) -> tuple[bool, str]:
    """Check whether rclone + m365_pst_onedrive OAuth remote are configured."""
    exe = find_rclone_exe(app_data_dir)
    if not exe:
        return False, "rclone not installed yet — click 'Connect OneDrive'."
    conf = get_rclone_config_path(app_data_dir)
    if not conf.exists():
        return False, "OneDrive not signed in yet — click 'Connect OneDrive'."
    try:
        res = subprocess.run(
            [str(exe), "--config", str(conf), "listremotes"],
            capture_output=True,
            text=True,
            timeout=15,
            creationflags=_CREATE_NO_WINDOW,
        )
        remotes = [r.strip() for r in (res.stdout or "").splitlines() if r.strip()]
        if f"{ONEDRIVE_REMOTE_NAME}:" in remotes:
            return True, "OneDrive connected & ready for verified upload."
        return False, "OneDrive remote not configured yet — click 'Connect OneDrive'."
    except Exception as exc:
        return False, f"Could not check OneDrive status: {exc}"


def connect_onedrive_interactive(
    folder_path: str = DEFAULT_ONEDRIVE_FOLDER,
    on_log: Optional[Callable[[str], None]] = None,
    app_data_dir: Optional[Path] = None,
) -> tuple[bool, str]:
    """Install rclone if needed, open Microsoft OneDrive browser OAuth once, and ensure target folder exists."""
    def _log(msg: str) -> None:
        safe = redact_secrets(msg)
        logger.info(safe)
        if on_log:
            on_log(safe)

    ok_bin, bin_msg, exe = ensure_rclone_installed(on_log=on_log, app_data_dir=app_data_dir)
    if not ok_bin or exe is None:
        return False, bin_msg

    clean_folder = (folder_path or DEFAULT_ONEDRIVE_FOLDER).strip().strip("/\\") or DEFAULT_ONEDRIVE_FOLDER
    conf = get_rclone_config_path(app_data_dir)

    _log(f"[OneDrive] Opening Microsoft OneDrive sign-in in your web browser (target folder: '{clean_folder}')...")
    try:
        subprocess.run(
            [str(exe), "--config", str(conf), "config", "delete", ONEDRIVE_REMOTE_NAME],
            capture_output=True,
            text=True,
            timeout=15,
            creationflags=_CREATE_NO_WINDOW,
        )

        # Auto-config interactive Microsoft OAuth flow (selects primary OneDrive/Business drive)
        res = subprocess.run(
            [
                str(exe),
                "--config",
                str(conf),
                "config",
                "create",
                ONEDRIVE_REMOTE_NAME,
                "onedrive",
                "config_type",
                "onedrive",
            ],
            capture_output=True,
            text=True,
            timeout=240,
            creationflags=_CREATE_NO_WINDOW,
        )
        if res.returncode != 0:
            detail = redact_secrets(((res.stdout or "") + " " + (res.stderr or "")).strip())
            return False, f"OneDrive sign-in did not complete: {detail[:400]}"

        # Ensure destination folder exists on OneDrive
        _log(f"[OneDrive] Verifying target folder '{clean_folder}'...")
        mk = subprocess.run(
            [str(exe), "--config", str(conf), "mkdir", f"{ONEDRIVE_REMOTE_NAME}:{clean_folder}"],
            capture_output=True,
            text=True,
            timeout=45,
            creationflags=_CREATE_NO_WINDOW,
        )
        if mk.returncode != 0:
            detail = redact_secrets((mk.stderr or mk.stdout or "").strip())
            return False, f"Signed into Microsoft, but could not access OneDrive folder '{clean_folder}': {detail[:300]}"

        _log(f"[OneDrive] Connected & verified folder '{clean_folder}'!")
        return True, f"OneDrive connected and verified (Folder: '{clean_folder}')."
    except subprocess.TimeoutExpired:
        return False, "OneDrive browser sign-in timed out after 4 minutes. Click 'Connect OneDrive' to try again."
    except Exception as exc:
        return False, f"OneDrive setup error: {exc}"


def is_provider_connected(
    provider: str, app_data_dir: Optional[Path] = None
) -> tuple[bool, str]:
    if provider == PROVIDER_ONEDRIVE:
        return is_onedrive_connected(app_data_dir)
    return is_gdrive_connected(app_data_dir)


def connect_provider_interactive(
    provider: str,
    gdrive_folder_url: str,
    onedrive_folder_path: str,
    on_log: Optional[Callable[[str], None]] = None,
    app_data_dir: Optional[Path] = None,
) -> tuple[bool, str]:
    if provider == PROVIDER_ONEDRIVE:
        return connect_onedrive_interactive(
            folder_path=onedrive_folder_path,
            on_log=on_log,
            app_data_dir=app_data_dir,
        )
    return connect_gdrive_interactive(
        folder_url_or_id=gdrive_folder_url,
        on_log=on_log,
        app_data_dir=app_data_dir,
    )


def check_file_not_in_use(
    file_path: Path, min_idle_seconds: float = 8.0
) -> tuple[bool, str]:
    """Verify a PST file is NOT currently open/locked by Classic Outlook or M365-PST-Downloader.

    Checks (strictly non-destructive — never writes a single byte):
    1. Exists, ends with .pst, NOT .inprogress.pst, and has NO sibling '.pst.exporting' marker.
    2. Last-modified time is at least min_idle_seconds ago (file has settled cleanly).
    3. On Windows, probes Win32 CreateFileW(..., dwShareMode=0) and immediately closes the handle.
       If ANY process holds ANY open handle on the file, Windows returns INVALID_HANDLE_VALUE
       and we skip the file safely without interfering with the downloader!
    """
    nl = file_path.name.lower()
    if not file_path.exists() or not file_path.is_file():
        return False, "File does not exist."
    if nl.endswith(".inprogress.pst") or (file_path.parent / f"{file_path.name}.exporting").exists():
        return False, "Actively exporting (.exporting / .inprogress marker present)."

    try:
        st = file_path.stat()
    except OSError as exc:
        return False, f"Cannot stat file: {exc}"

    if min_idle_seconds > 0:
        age = time.time() - st.st_mtime
        if age < min_idle_seconds:
            return (
                False,
                f"File modified {age:.1f}s ago — waiting {min_idle_seconds:.0f}s to confirm export settled.",
            )

    if os.name == "nt":
        try:
            import ctypes
            from ctypes import wintypes

            GENERIC_READ = 0x80000000
            GENERIC_WRITE = 0x40000000
            OPEN_EXISTING = 3
            FILE_ATTRIBUTE_NORMAL = 0x80
            INVALID_HANDLE_VALUE = ctypes.c_void_p(-1).value

            kernel32 = ctypes.windll.kernel32
            kernel32.CreateFileW.argtypes = [
                wintypes.LPCWSTR,
                wintypes.DWORD,
                wintypes.DWORD,
                ctypes.c_void_p,
                wintypes.DWORD,
                wintypes.DWORD,
                ctypes.c_void_p,
            ]
            kernel32.CreateFileW.restype = ctypes.c_void_p
            kernel32.CloseHandle.argtypes = [ctypes.c_void_p]
            kernel32.CloseHandle.restype = wintypes.BOOL

            # dwShareMode=0 requires exclusive access -> fails immediately if Outlook/Downloader holds file!
            h = kernel32.CreateFileW(
                str(file_path),
                GENERIC_READ | GENERIC_WRITE,
                0,
                None,
                OPEN_EXISTING,
                FILE_ATTRIBUTE_NORMAL,
                None,
            )
            if not h or h == INVALID_HANDLE_VALUE:
                return False, "File is currently in use by another process (Outlook or PST Downloader)."
            kernel32.CloseHandle(h)
        except Exception:
            pass

    return True, "File is not in use."


def inspect_export_folder(
    export_dir: Path, state_store: StateStore, min_idle_seconds: float = 0.0
) -> FolderScanSummary:
    """Classify every file inside export_dir safely (zero modifications, zero Outlook COM calls)."""
    summary = FolderScanSummary(folder=str(export_dir))

    # Disk space check
    check_p = export_dir
    while not check_p.exists() and check_p.parent != check_p:
        check_p = check_p.parent
    try:
        u = shutil.disk_usage(str(check_p))
        summary.free_bytes = int(u.free)
        summary.total_bytes = int(u.total)
    except OSError:
        pass

    # Ledger counts (survives deleted local PSTs!)
    ledger_keys: set[str] = set()
    ledger_path = export_dir / COMPLETED_LEDGER_FILENAME
    if ledger_path.exists():
        try:
            raw_l = json.loads(ledger_path.read_text(encoding="utf-8"))
            if isinstance(raw_l, dict):
                summary.ledger_done_count = len(raw_l)
                summary.ledger_uploaded_count = sum(
                    1
                    for v in raw_l.values()
                    if isinstance(v, dict) and bool(v.get("uploaded_to_gdrive"))
                )
                ledger_keys = {str(k).strip().lower() for k in raw_l.keys() if "@" in str(k)}
        except Exception:
            pass

    if not export_dir.exists() or not export_dir.is_dir():
        return summary

    existing_states = state_store.get_all_mailbox_states()
    try:
        raw_files = sorted(export_dir.iterdir(), key=lambda p: p.name.lower())
    except OSError:
        return summary

    # Check if any .exporting marker exists -> M365-PST-Downloader is actively writing!
    exporting_markers = {
        p.name[:-len(".exporting")].lower()
        for p in raw_files
        if p.is_file() and p.name.lower().endswith(".pst.exporting")
    }
    summary.has_active_export = bool(exporting_markers)

    for entry in raw_files:
        if not entry.is_file():
            continue
        nl = entry.name.lower()
        if nl == COMPLETED_LEDGER_FILENAME.lower() or nl.endswith(".pst.exporting"):
            continue
        if nl.endswith(".csv") or nl.endswith(".txt") or nl.endswith(".json") or nl.endswith(".log"):
            continue

        try:
            st_os = entry.stat()
            sz = int(st_os.st_size)
            mtime_iso = datetime.fromtimestamp(st_os.st_mtime, tz=timezone.utc).strftime(
                "%Y-%m-%d %H:%M"
            )
        except OSError:
            continue

        # Probe files
        if nl.startswith(".write_test_") or nl.startswith("_pst_selftest"):
            summary.entries.append(
                FolderFileEntry(
                    path=entry,
                    filename=entry.name,
                    mailbox="—",
                    size_bytes=sz,
                    modified_iso=mtime_iso,
                    state="probe",
                    header_info="Probe",
                    detail="Stale test probe (safe to clean with Sanitize)",
                )
            )
            continue

        if not nl.endswith(".pst"):
            continue

        # Legacy .inprogress.pst
        if nl.endswith(".inprogress.pst"):
            raw_addr = entry.name[:-len(".inprogress.pst")].strip().lower()
            summary.entries.append(
                FolderFileEntry(
                    path=entry,
                    filename=entry.name,
                    mailbox=raw_addr if "@" in raw_addr else "—",
                    size_bytes=sz,
                    modified_iso=mtime_iso,
                    state="inprogress",
                    header_info="Legacy .inprogress",
                    detail="Legacy incomplete/locked file — click Sanitize to rescue or quarantine",
                )
            )
            continue

        stem = _COPY_SUFFIX_RE.sub("", _DATE_SUFFIX_RE.sub("", entry.stem).strip()).strip()
        if "@" not in stem:
            summary.entries.append(
                FolderFileEntry(
                    path=entry,
                    filename=entry.name,
                    mailbox="—",
                    size_bytes=sz,
                    modified_iso=mtime_iso,
                    state="foreign",
                    header_info="Unrecognized name",
                    detail="Foreign PST (not created by M365-PST-Downloader — untouched)",
                )
            )
            continue

        addr = stem.lower()
        db_st = existing_states.get(addr)
        is_verified_done = (db_st is not None and db_st.status_tag == "done") or (addr in ledger_keys)

        # Actively exporting right now
        if nl in exporting_markers:
            summary.entries.append(
                FolderFileEntry(
                    path=entry,
                    filename=entry.name,
                    mailbox=addr,
                    size_bytes=sz,
                    modified_iso=mtime_iso,
                    state="exporting",
                    header_info="In progress",
                    detail="Actively exporting (.exporting marker present — will NOT touch)",
                )
            )
            continue

        # Binary '!BDN' & Outlook/Downloader file-in-use inspection
        not_in_use, use_reason = check_file_not_in_use(entry, min_idle_seconds=min_idle_seconds)
        if not not_in_use:
            summary.entries.append(
                FolderFileEntry(
                    path=entry,
                    filename=entry.name,
                    mailbox=addr,
                    size_bytes=sz,
                    modified_iso=mtime_iso,
                    state="locked",
                    header_info="In Use / Settling",
                    detail=f"{use_reason} — skipped safely (will retry on next cycle)",
                )
            )
            continue

        hdr_status, hdr_msg = inspect_pst_binary_header(entry)
        if hdr_status == "locked":
            summary.entries.append(
                FolderFileEntry(
                    path=entry,
                    filename=entry.name,
                    mailbox=addr,
                    size_bytes=sz,
                    modified_iso=mtime_iso,
                    state="locked",
                    header_info="Locked (Outlook)",
                    detail="Outlook still holds file handle — will auto-upload once released",
                )
            )
            continue
        if hdr_status == "invalid" or sz < MIN_VALID_PST_BYTES:
            summary.entries.append(
                FolderFileEntry(
                    path=entry,
                    filename=entry.name,
                    mailbox=addr,
                    size_bytes=sz,
                    modified_iso=mtime_iso,
                    state="corrupt",
                    header_info="Invalid / Corrupt",
                    detail=hdr_msg,
                )
            )
            continue

        # Unverified empty 265 KB stub
        if (264 * 1024) <= sz <= (266 * 1024) and not is_verified_done:
            summary.entries.append(
                FolderFileEntry(
                    path=entry,
                    filename=entry.name,
                    mailbox=addr,
                    size_bytes=sz,
                    modified_iso=mtime_iso,
                    state="invalid_stub",
                    header_info="Empty 265 KB stub",
                    detail="Unverified 265 KB stub (click Sanitize to quarantine & re-download)",
                )
            )
            continue

        # Failed leftover that never succeeded
        if db_st is not None and db_st.status_tag == "failed" and not db_st.last_successful_run:
            summary.entries.append(
                FolderFileEntry(
                    path=entry,
                    filename=entry.name,
                    mailbox=addr,
                    size_bytes=sz,
                    modified_iso=mtime_iso,
                    state="invalid_stub",
                    header_info="Prior run failed",
                    detail=f"Previous export failed ({(db_st.last_error or '')[:80]}) — click Sanitize",
                )
            )
            continue

        summary.entries.append(
            FolderFileEntry(
                path=entry,
                filename=entry.name,
                mailbox=addr,
                size_bytes=sz,
                modified_iso=mtime_iso,
                state="ready",
                header_info="Valid !BDN ✓",
                detail="100% complete & verified — ready for cloud upload",
            )
        )

    return summary


class CloudStorageClient:
    """Unified verified uploader for Google Drive (default) and OneDrive via rclone."""

    def __init__(
        self,
        state_store: StateStore,
        provider: str = PROVIDER_GDRIVE,
        gdrive_folder_url: str = DEFAULT_GDRIVE_FOLDER_URL,
        onedrive_folder_path: str = DEFAULT_ONEDRIVE_FOLDER,
        app_data_dir: Optional[Path] = None,
        rclone_runner: Optional[Callable[[list[str]], tuple[int, str, str]]] = None,
    ) -> None:
        self.state_store = state_store
        self.provider = provider if provider in (PROVIDER_GDRIVE, PROVIDER_ONEDRIVE) else PROVIDER_GDRIVE
        self.gdrive_folder_id = parse_gdrive_folder_id(gdrive_folder_url)
        self.onedrive_folder_path = (onedrive_folder_path or DEFAULT_ONEDRIVE_FOLDER).strip().strip("/\\") or DEFAULT_ONEDRIVE_FOLDER
        self.app_data_dir = app_data_dir
        self._rclone_runner = rclone_runner

    @property
    def provider_label(self) -> str:
        return "OneDrive" if self.provider == PROVIDER_ONEDRIVE else "Google Drive"

    def _remote_dir_target(self) -> tuple[str, list[str]]:
        if self.provider == PROVIDER_ONEDRIVE:
            return f"{ONEDRIVE_REMOTE_NAME}:{self.onedrive_folder_path}", []
        flags = ["--drive-root-folder-id", self.gdrive_folder_id] if self.gdrive_folder_id else []
        return f"{RCLONE_REMOTE_NAME}:", flags

    def _remote_file_target(self, filename: str) -> tuple[str, list[str]]:
        if self.provider == PROVIDER_ONEDRIVE:
            return f"{ONEDRIVE_REMOTE_NAME}:{self.onedrive_folder_path}/{filename}", []
        flags = ["--drive-root-folder-id", self.gdrive_folder_id] if self.gdrive_folder_id else []
        return f"{RCLONE_REMOTE_NAME}:{filename}", flags

    def _require_target_configured(self) -> Optional[str]:
        if self.provider == PROVIDER_GDRIVE and not self.gdrive_folder_id:
            return "Enter your Google Drive folder URL or Folder ID first."
        return None

    def _run_rclone(
        self,
        args: list[str],
        cancel_event: Optional[threading.Event] = None,
        on_stderr_line: Optional[Callable[[str], None]] = None,
    ) -> tuple[int, str, str]:
        if self._rclone_runner is not None:
            return self._rclone_runner(args)

        exe = find_rclone_exe(self.app_data_dir)
        if not exe:
            return 1, "", f"rclone.exe not found. Click 'Connect {self.provider_label}' first."
        conf = get_rclone_config_path(self.app_data_dir)
        if not conf.exists():
            return 1, "", f"{self.provider_label} not signed in. Click 'Connect {self.provider_label}' first."

        cmd = [str(exe), "--config", str(conf)] + args
        proc = subprocess.Popen(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            errors="replace",
            creationflags=_RCLONE_CREATION_FLAGS,
        )

        stderr_lines: list[str] = []

        def _drain_stderr() -> None:
            assert proc.stderr is not None
            for raw in proc.stderr:
                line = raw.strip()
                if not line:
                    continue
                stderr_lines.append(line)
                if len(stderr_lines) > 200:
                    del stderr_lines[:100]
                if on_stderr_line:
                    on_stderr_line(line)

        t_err = threading.Thread(target=_drain_stderr, daemon=True)
        t_err.start()

        stdout_chunks: list[str] = []

        def _drain_stdout() -> None:
            assert proc.stdout is not None
            data = proc.stdout.read()
            if data:
                stdout_chunks.append(data)

        t_out = threading.Thread(target=_drain_stdout, daemon=True)
        t_out.start()

        while proc.poll() is None:
            if cancel_event and cancel_event.is_set():
                try:
                    proc.terminate()
                except Exception:
                    pass
                t_err.join(timeout=2.0)
                t_out.join(timeout=2.0)
                return -1, "", "Cancelled by operator."
            time.sleep(0.25)

        t_err.join(timeout=3.0)
        t_out.join(timeout=3.0)
        return proc.returncode, "".join(stdout_chunks), "\n".join(stderr_lines)

    def list_remote_files(
        self, cancel_event: Optional[threading.Event] = None
    ) -> tuple[dict[str, dict], str]:
        """Return ({filename_lower: {Size, Hashes, Name}}, error_msg) for files already in cloud folder."""
        cfg_err = self._require_target_configured()
        if cfg_err:
            return {}, cfg_err
        remote_dir, extra_flags = self._remote_dir_target()
        rc, out, err = self._run_rclone(
            ["lsjson", remote_dir, "--hash", "--max-depth", "1"] + extra_flags,
            cancel_event=cancel_event,
        )
        if rc != 0:
            return {}, redact_secrets((err or out or f"rclone exit {rc}").strip())[:300]
        try:
            items = json.loads(out or "[]")
            result: dict[str, dict] = {}
            if isinstance(items, list):
                for item in items:
                    if isinstance(item, dict) and not item.get("IsDir"):
                        nm = str(item.get("Name") or "").strip()
                        if nm:
                            result[nm.lower()] = item
            return result, ""
        except Exception as exc:
            return {}, f"Could not parse remote folder listing: {exc}"

    def get_quota(self, cancel_event: Optional[threading.Event] = None) -> tuple[Optional[DriveQuotaInfo], str]:
        """Query cloud storage quota (Total / Used / Free / Trash) via 'rclone about --json'."""
        remote_root = f"{ONEDRIVE_REMOTE_NAME}:" if self.provider == PROVIDER_ONEDRIVE else f"{RCLONE_REMOTE_NAME}:"
        rc, out, err = self._run_rclone(["about", remote_root, "--json"], cancel_event=cancel_event)
        if rc != 0:
            return None, redact_secrets((err or out or f"rclone about exit {rc}").strip())[:240]
        try:
            data = json.loads(out or "{}")
            return (
                DriveQuotaInfo(
                    total_bytes=int(data.get("total") or 0),
                    used_bytes=int(data.get("used") or 0),
                    free_bytes=int(data.get("free") or 0),
                    trashed_bytes=int(data.get("trashed") or 0),
                ),
                "",
            )
        except Exception as exc:
            return None, f"Could not parse quota JSON: {exc}"

    def inspect_remote_inventory(
        self,
        include_quota: bool = True,
        cancel_event: Optional[threading.Event] = None,
    ) -> RemoteDriveInventory:
        """Fetch full remote folder inventory with duplicate, stub, and health classification."""
        inv = RemoteDriveInventory()
        cfg_err = self._require_target_configured()
        if cfg_err:
            inv.error = cfg_err
            return inv
        remote_dir, extra_flags = self._remote_dir_target()
        rc, out, err = self._run_rclone(
            ["lsjson", remote_dir, "--hash", "--max-depth", "1"] + extra_flags,
            cancel_event=cancel_event,
        )
        if rc != 0:
            inv.error = redact_secrets((err or out or f"rclone lsjson exit {rc}").strip())[:320]
            return inv

        try:
            items = json.loads(out or "[]")
            if not isinstance(items, list):
                items = []
        except Exception as exc:
            inv.error = f"Could not parse remote listing: {exc}"
            return inv

        # Count occurrences of every filename to flag Google Drive duplicate filenames!
        name_counts: dict[str, int] = {}
        raw_files: list[dict] = []
        for it in items:
            if not isinstance(it, dict):
                continue
            nm = str(it.get("Name") or "").strip()
            if not nm:
                continue
            if it.get("IsDir"):
                inv.subfolders.append(nm)
                continue
            raw_files.append(it)
            name_counts[nm.lower()] = name_counts.get(nm.lower(), 0) + 1

        for it in sorted(raw_files, key=lambda x: str(x.get("Name") or "").lower()):
            nm = str(it.get("Name") or "").strip()
            nl = nm.lower()
            sz = int(it.get("Size") or 0)
            fid = str(it.get("ID") or "")
            hashes = it.get("Hashes") or {}
            md5 = str(hashes.get("md5") or hashes.get("MD5") or hashes.get("quickxor") or "").strip().lower()
            mod_raw = str(it.get("ModTime") or "")
            mod_clean = mod_raw[:16].replace("T", " ") if mod_raw else ""

            if nl.endswith(".inprogress.pst"):
                raw_addr = nm[:-len(".inprogress.pst")].strip().lower()
                mb = raw_addr if "@" in raw_addr else "—"
                health = "inprogress"
                detail = "Incomplete .inprogress.pst uploaded — move to quarantine or delete"
            elif nl.endswith(".pst"):
                stem = _COPY_SUFFIX_RE.sub("", _DATE_SUFFIX_RE.sub("", Path(nm).stem).strip()).strip()
                if "@" not in stem:
                    mb = "—"
                    health = "foreign"
                    detail = "Unrecognized filename on cloud"
                else:
                    mb = stem.lower()
                    if name_counts.get(nl, 0) > 1:
                        health = "duplicate"
                        detail = f"Duplicate filename ({name_counts[nl]} copies on Drive) — run Dedupe Drive"
                    elif sz < MIN_VALID_PST_BYTES:
                        health = "tiny"
                        detail = f"Too small ({format_bytes(sz)}) — corrupt/empty PST"
                    elif (264 * 1024) <= sz <= (266 * 1024):
                        health = "stub_265kb"
                        detail = "265 KB Outlook block — check if genuinely empty or failed stub"
                    else:
                        health = "valid"
                        detail = "Verified PST backup on cloud"
            else:
                mb = "—"
                health = "foreign"
                detail = "Non-PST file in folder"

            inv.files.append(
                RemoteDriveFile(
                    file_id=fid,
                    name=nm,
                    mailbox=mb,
                    size_bytes=sz,
                    md5=md5,
                    mod_time=mod_clean,
                    health=health,
                    detail=detail,
                )
            )

        if include_quota:
            quota, _ = self.get_quota(cancel_event=cancel_event)
            inv.quota = quota
        return inv

    def download_remote_file(
        self,
        remote_filename: str,
        dest_dir: Path,
        cancel_event: Optional[threading.Event] = None,
        on_log: Optional[Callable[[str], None]] = None,
        on_progress: Optional[Callable[[TransferProgress], None]] = None,
    ) -> tuple[bool, str, Optional[Path]]:
        """Download a PST from Google Drive / OneDrive back to dest_dir with live progress."""
        dest_dir.mkdir(parents=True, exist_ok=True)
        local_target = dest_dir / remote_filename
        remote_target, extra_flags = self._remote_file_target(remote_filename)

        if on_log:
            on_log(f"[{self.provider_label}] Downloading '{remote_filename}' -> '{local_target}'...")

        def _on_line(line: str) -> None:
            parsed = parse_rclone_progress_line(line)
            if parsed is not None and on_progress is not None:
                pct, tr, tot, spd, eta = parsed
                on_progress(
                    TransferProgress(
                        active=True,
                        filename=remote_filename,
                        provider=self.provider,
                        percent=pct,
                        transferred_str=tr,
                        total_str=tot,
                        speed_str=spd,
                        eta_str=eta,
                        phase=f"Downloading from {self.provider_label} ({pct:.0f}%)",
                        bwlimit_active="Unlimited",
                    )
                )

        rc, out, err = self._run_rclone(
            [
                "copyto",
                remote_target,
                str(local_target),
                "--transfers",
                "1",
                "--timeout",
                "1m",
                "--retries",
                "5",
                "--stats",
                "2s",
                "--stats-one-line",
                "-v",
            ]
            + extra_flags,
            cancel_event=cancel_event,
            on_stderr_line=_on_line,
        )
        if rc != 0:
            msg = redact_secrets((err or out or f"rclone exit {rc}").strip())[-300:]
            if on_log:
                on_log(f"[{self.provider_label} ERROR] Download failed for '{remote_filename}': {msg}")
            return False, msg, None
        sz = local_target.stat().st_size if local_target.exists() else 0
        ok_msg = f"Downloaded '{remote_filename}' ({format_bytes(sz)}) to '{dest_dir}'."
        if on_log:
            on_log(f"[{self.provider_label} ✓] {ok_msg}")
        return True, ok_msg, local_target

    def delete_remote_files(
        self,
        filenames: list[str],
        cancel_event: Optional[threading.Event] = None,
        on_log: Optional[Callable[[str], None]] = None,
    ) -> tuple[int, list[str]]:
        """Delete selected files on Google Drive (moves to Drive Trash) / OneDrive."""
        deleted = 0
        errors: list[str] = []
        for fn in filenames:
            if cancel_event and cancel_event.is_set():
                break
            remote_target, extra_flags = self._remote_file_target(fn)
            rc, out, err = self._run_rclone(
                ["deletefile", remote_target] + extra_flags,
                cancel_event=cancel_event,
            )
            if rc == 0:
                deleted += 1
                if on_log:
                    on_log(f"[{self.provider_label} ✓] Deleted '{fn}' (moved to cloud Trash).")
            else:
                msg = f"{fn}: {redact_secrets((err or out or f'exit {rc}').strip())[:200]}"
                errors.append(msg)
                if on_log:
                    on_log(f"[{self.provider_label} ERROR] Could not delete {msg}")
        return deleted, errors

    def move_remote_files_to_subfolder(
        self,
        filenames: list[str],
        subfolder_name: str = "_Quarantine_Invalid",
        cancel_event: Optional[threading.Event] = None,
        on_log: Optional[Callable[[str], None]] = None,
    ) -> tuple[int, list[str]]:
        """Non-destructively move selected/bad cloud files into a subfolder inside the Drive backup folder."""
        clean_sub = (subfolder_name or "_Quarantine_Invalid").strip().strip("/\\")
        moved = 0
        errors: list[str] = []
        for fn in filenames:
            if cancel_event and cancel_event.is_set():
                break
            src_target, extra_flags = self._remote_file_target(fn)
            if self.provider == PROVIDER_ONEDRIVE:
                dst_target = f"{ONEDRIVE_REMOTE_NAME}:{self.onedrive_folder_path}/{clean_sub}/{fn}"
            else:
                dst_target = f"{RCLONE_REMOTE_NAME}:{clean_sub}/{fn}"
            rc, out, err = self._run_rclone(
                ["moveto", src_target, dst_target] + extra_flags,
                cancel_event=cancel_event,
            )
            if rc == 0:
                moved += 1
                if on_log:
                    on_log(f"[{self.provider_label} ✓] Moved '{fn}' -> '{clean_sub}/{fn}'.")
            else:
                msg = f"{fn}: {redact_secrets((err or out or f'exit {rc}').strip())[:200]}"
                errors.append(msg)
                if on_log:
                    on_log(f"[{self.provider_label} ERROR] Could not move {msg}")
        return moved, errors

    def dedupe_remote_folder(
        self,
        mode: str = "largest",
        cancel_event: Optional[threading.Event] = None,
        on_log: Optional[Callable[[str], None]] = None,
    ) -> tuple[bool, str]:
        """Deduplicate same-named files on Google Drive keeping the largest/newest copy."""
        safe_mode = mode if mode in ("largest", "newest", "oldest", "rename") else "largest"
        remote_dir, extra_flags = self._remote_dir_target()
        if on_log:
            on_log(f"[{self.provider_label}] Running duplicate cleanup (--dedupe-mode {safe_mode})...")
        rc, out, err = self._run_rclone(
            ["dedupe", "--dedupe-mode", safe_mode, remote_dir, "--max-depth", "1"] + extra_flags,
            cancel_event=cancel_event,
        )
        if rc != 0:
            msg = redact_secrets((err or out or f"rclone dedupe exit {rc}").strip())[:300]
            if on_log:
                on_log(f"[{self.provider_label} ERROR] Dedupe failed: {msg}")
            return False, msg
        msg = f"Duplicate cleanup complete (kept {safe_mode} copy of any duplicate filenames)."
        if on_log:
            on_log(f"[{self.provider_label} ✓] {msg}")
        return True, msg

    def empty_drive_trash(
        self,
        cancel_event: Optional[threading.Event] = None,
        on_log: Optional[Callable[[str], None]] = None,
    ) -> tuple[bool, str]:
        """Empty Google Drive / OneDrive Trash via 'rclone cleanup' to reclaim storage quota."""
        remote_root = f"{ONEDRIVE_REMOTE_NAME}:" if self.provider == PROVIDER_ONEDRIVE else f"{RCLONE_REMOTE_NAME}:"
        if on_log:
            on_log(f"[{self.provider_label}] Emptying cloud Trash to reclaim storage quota...")
        rc, out, err = self._run_rclone(["cleanup", remote_root], cancel_event=cancel_event)
        if rc != 0:
            msg = redact_secrets((err or out or f"rclone cleanup exit {rc}").strip())[:300]
            if on_log:
                on_log(f"[{self.provider_label} ERROR] Could not empty Trash: {msg}")
            return False, msg
        msg = f"Emptied {self.provider_label} Trash successfully."
        if on_log:
            on_log(f"[{self.provider_label} ✓] {msg}")
        return True, msg

    def _matches_remote_entry(
        self, remote_entry: dict, local_size: int, local_md5: str
    ) -> tuple[bool, str]:
        remote_size = int(remote_entry.get("Size", -1))
        if remote_size != local_size:
            return (
                False,
                f"Size mismatch (local={local_size:,} B vs {self.provider_label}={remote_size:,} B).",
            )
        hashes = remote_entry.get("Hashes") or {}
        remote_md5 = str(hashes.get("md5") or hashes.get("MD5") or "").strip().lower()
        if remote_md5 and local_md5 and remote_md5 != local_md5:
            return (
                False,
                f"MD5 mismatch (local={local_md5} vs {self.provider_label}={remote_md5}).",
            )
        return True, "OK"

    def upload_verify_and_cleanup(
        self,
        local_pst: Path,
        mailbox_address: str,
        destination_dir: Path,
        delete_after_verify: bool = True,
        bwlimit: Optional[str] = None,
        pace_io: bool = False,
        remote_index: Optional[dict[str, dict]] = None,
        min_idle_seconds: float = 0.0,
        cancel_event: Optional[threading.Event] = None,
        on_log: Optional[Callable[[str], None]] = None,
        on_progress: Optional[Callable[[TransferProgress], None]] = None,
    ) -> CloudUploadOutcome:
        """Verify PST -> dedup check -> upload with live progress -> verify remote -> record -> delete."""
        started = time.monotonic()
        res = CloudUploadOutcome(
            mailbox=mailbox_address,
            filename=local_pst.name,
            local_path=str(local_pst),
        )

        def _log(msg: str) -> None:
            safe = redact_secrets(msg)
            logger.info(safe)
            if on_log:
                on_log(safe)

        def _emit_prog(
            pct: float,
            phase: str,
            transferred: str = "",
            total: str = "",
            speed: str = "",
            eta: str = "",
        ) -> None:
            if on_progress:
                on_progress(
                    TransferProgress(
                        active=True,
                        filename=local_pst.name,
                        mailbox=mailbox_address,
                        provider=self.provider,
                        percent=pct,
                        transferred_str=transferred,
                        total_str=total or format_bytes(res.size_bytes),
                        speed_str=speed,
                        eta_str=eta,
                        phase=phase,
                        bwlimit_active=bwlimit or "Unlimited",
                    )
                )

        cfg_err = self._require_target_configured()
        if cfg_err:
            res.error = cfg_err
            return res

        # Hard safety checks: NEVER upload incomplete, exporting, probe, or corrupt files!
        nl = local_pst.name.lower()
        if (
            not local_pst.exists()
            or not local_pst.is_file()
            or not nl.endswith(".pst")
            or nl.endswith(".inprogress.pst")
            or nl.startswith("_pst_selftest")
            or (local_pst.parent / f"{local_pst.name}.exporting").exists()
        ):
            res.error = f"Refused to upload incomplete/missing file: {local_pst.name}"
            return res

        local_size = local_pst.stat().st_size
        res.size_bytes = local_size
        if local_size < MIN_VALID_PST_BYTES:
            res.error = f"File '{local_pst.name}' is too small ({local_size} B) to be a valid PST."
            return res

        # Strictly skip any file currently in use or still settling (zero interference with Downloader!)
        not_in_use, use_reason = check_file_not_in_use(local_pst, min_idle_seconds=min_idle_seconds)
        if not not_in_use:
            res.locked = True
            res.error = use_reason
            return res

        hdr_status, hdr_msg = inspect_pst_binary_header(local_pst)
        if hdr_status == "locked":
            res.locked = True
            res.error = hdr_msg
            return res
        if hdr_status == "invalid" and self._rclone_runner is None:
            res.error = f"Refused corrupt PST: {hdr_msg}"
            _log(f"[{self.provider_label} ERROR] {res.error}")
            return res

        # Compute MD5 for Google Drive (and dedup check)
        _emit_prog(0.0, f"Hashing {local_pst.name} ({format_bytes(local_size)})...")
        try:
            local_md5 = compute_file_md5(local_pst, pace_fn=(lambda: pace_io))
        except OSError as exc:
            if _is_file_lock_error(str(exc)):
                res.locked = True
                res.error = f"Outlook holds file handle on '{local_pst.name}': {exc}"
                return res
            res.error = f"Could not hash '{local_pst.name}': {exc}"
            _log(f"[{self.provider_label} ERROR] {res.error}")
            return res

        # Instant cloud deduplication: if exact file (same size + hash) is ALREADY in cloud folder, skip re-upload!
        if remote_index and nl in remote_index:
            ok_dedup, _ = self._matches_remote_entry(remote_index[nl], local_size, local_md5)
            if ok_dedup:
                res.uploaded = True
                res.deduplicated = True
                res.verified = True
                _log(
                    f"[{self.provider_label} ✓ DEDUP] '{local_pst.name}' ({format_bytes(local_size)}) "
                    f"is ALREADY verified on {self.provider_label} (exact size & MD5 match — skipped re-upload)!"
                )
                return self._finalize_verified_upload(
                    res, local_pst, mailbox_address, destination_dir, delete_after_verify, local_md5, started, _log
                )

        remote_target, extra_flags = self._remote_file_target(local_pst.name)
        bw_note = f"cap {bwlimit}" if bwlimit else "unlimited speed"
        _log(
            f"[{self.provider_label}] Uploading '{local_pst.name}' ({format_bytes(local_size)}, {bw_note})..."
        )
        _emit_prog(0.0, f"Uploading to {self.provider_label}...")

        copy_args = [
            "copyto",
            str(local_pst),
            remote_target,
            "--transfers",
            "1",
            "--buffer-size",
            "16M",
            "--timeout",
            "1m",
            "--contimeout",
            "30s",
            "--retries",
            "5",
            "--low-level-retries",
            "10",
            "--checksum",
            "--stats",
            "2s",
            "--stats-one-line",
            "-v",
        ] + extra_flags
        if self.provider == PROVIDER_GDRIVE:
            copy_args.extend(["--drive-chunk-size", "64M"])
        else:
            copy_args.extend(["--onedrive-chunk-size", "60M"])
        if bwlimit and bwlimit.lower() not in ("0", "none", "unlimited", "off"):
            copy_args.extend(["--bwlimit", bwlimit])

        def _on_rclone_line(line: str) -> None:
            parsed = parse_rclone_progress_line(line)
            if parsed is not None:
                pct, tr, tot, spd, eta = parsed
                _emit_prog(pct, f"Uploading ({pct:.0f}% • {spd} • ETA {eta})", tr, tot, spd, eta)

        rc, out, err = self._run_rclone(
            copy_args, cancel_event=cancel_event, on_stderr_line=_on_rclone_line
        )
        if rc != 0:
            res.duration_seconds = time.monotonic() - started
            raw_err = redact_secrets((err or out or f"rclone exit code {rc}").strip())[-400:]
            if _is_file_lock_error(raw_err):
                res.locked = True
                res.error = raw_err
                return res
            res.error = raw_err
            _log(
                f"[{self.provider_label} ERROR] Upload failed for '{local_pst.name}' "
                f"(local file KEPT safe): {res.error}"
            )
            return res

        res.uploaded = True
        _emit_prog(99.0, f"Verifying size & checksum on {self.provider_label}...")

        # Strict 2-factor remote verification
        v_rc, v_out, v_err = self._run_rclone(
            ["lsjson", remote_target, "--hash"] + extra_flags,
            cancel_event=cancel_event,
        )
        if v_rc != 0:
            res.duration_seconds = time.monotonic() - started
            res.error = f"Verification query failed (local file KEPT safe): {(v_err or v_out).strip()[:300]}"
            _log(f"[{self.provider_label} ERROR] {res.error}")
            return res

        try:
            items = json.loads(v_out)
            if not isinstance(items, list) or not items:
                raise ValueError(f"Remote file not found on {self.provider_label} after upload.")
            ok_v, v_msg = self._matches_remote_entry(items[0], local_size, local_md5)
            if not ok_v:
                raise ValueError(v_msg)
            if remote_index is not None:
                remote_index[nl] = items[0]
        except Exception as exc:
            res.duration_seconds = time.monotonic() - started
            res.error = f"Verification failed (local file KEPT safe): {exc}"
            _log(f"[{self.provider_label} ERROR] {res.error}")
            return res

        res.verified = True
        return self._finalize_verified_upload(
            res, local_pst, mailbox_address, destination_dir, delete_after_verify, local_md5, started, _log
        )

    def _finalize_verified_upload(
        self,
        res: CloudUploadOutcome,
        local_pst: Path,
        mailbox_address: str,
        destination_dir: Path,
        delete_after_verify: bool,
        local_md5: str,
        started: float,
        log_fn: Callable[[str], None],
    ) -> CloudUploadOutcome:
        deleted = False
        if delete_after_verify:
            # Always persist portable ledger & SQLite BEFORE deleting; never fail if SQLite is momentarily busy
            try:
                self.state_store.record_completed_in_ledger(
                    destination_dir=destination_dir,
                    mailbox_address=mailbox_address,
                    total_bytes=res.size_bytes,
                    filename=local_pst.name,
                    uploaded_to_gdrive=True,
                    local_deleted=False,
                )
            except Exception:
                pass
            try:
                self.state_store.record_mailbox_uploaded(
                    mailbox_address=mailbox_address,
                    destination_dir=destination_dir,
                    filename=local_pst.name,
                    local_deleted=False,
                )
            except Exception:
                pass
            for _ in range(6):
                try:
                    local_pst.unlink()
                    deleted = True
                    break
                except OSError:
                    time.sleep(0.5)
            res.local_deleted = deleted

        try:
            self.state_store.record_completed_in_ledger(
                destination_dir=destination_dir,
                mailbox_address=mailbox_address,
                total_bytes=res.size_bytes,
                filename=local_pst.name,
                uploaded_to_gdrive=True,
                local_deleted=deleted,
            )
        except Exception:
            pass
        try:
            self.state_store.record_mailbox_uploaded(
                mailbox_address=mailbox_address,
                destination_dir=destination_dir,
                filename=local_pst.name,
                local_deleted=deleted,
            )
        except Exception:
            pass
        res.duration_seconds = time.monotonic() - started
        clean_note = (
            f"Deleted local PST (freed {format_bytes(res.size_bytes)})."
            if deleted
            else ("Kept local PST (locked by Outlook — will clean on next scan)." if delete_after_verify else "Kept local PST on disk.")
        )
        tag = "DEDUP ✓" if res.deduplicated else "✓"
        log_fn(
            f"[{self.provider_label} {tag}] Verified '{local_pst.name}' ({format_bytes(res.size_bytes)}, "
            f"MD5 {local_md5[:10]}...) in {res.duration_seconds:.1f}s — {clean_note}"
        )
        return res


class CloudWatchEngine:
    """Dedicated background engine for continuous folder watch, cloud dedup, verified upload & disk cleanup."""

    def __init__(
        self,
        state_store: StateStore,
        client: CloudStorageClient,
        export_dir: Path,
        delete_after_verify: bool = True,
        auto_dedupe_online: bool = True,
        min_idle_seconds: float = 8.0,
        order_mode: str = "smallest_first",
        bwlimit_mode: str = "15M",
        auto_throttle_when_exporting: bool = True,
        watch_interval_seconds: int = 30,
        on_log: Optional[Callable[[str], None]] = None,
        on_progress: Optional[Callable[[TransferProgress], None]] = None,
        on_stats: Optional[Callable[[EngineStats], None]] = None,
        on_scan: Optional[Callable[[FolderScanSummary], None]] = None,
        on_remote_inv: Optional[Callable[[RemoteDriveInventory], None]] = None,
    ) -> None:
        self.state_store = state_store
        self.client = client
        self.export_dir = export_dir
        self.delete_after_verify = delete_after_verify
        self.auto_dedupe_online = bool(auto_dedupe_online)
        self.min_idle_seconds = max(0.0, float(min_idle_seconds))
        self.order_mode = order_mode
        self.bwlimit_mode = bwlimit_mode
        self.auto_throttle_when_exporting = auto_throttle_when_exporting
        self.watch_interval_seconds = max(10, int(watch_interval_seconds))
        self._on_log = on_log
        self._on_progress = on_progress
        self._on_stats = on_stats
        self._on_scan = on_scan
        self._on_remote_inv = on_remote_inv

        self._stop_event = threading.Event()
        self._lock = threading.RLock()
        self._thread: Optional[threading.Thread] = None
        self._stats = EngineStats()

    def _log(self, msg: str) -> None:
        safe = redact_secrets(msg)
        logger.info(safe)
        if self._on_log:
            self._on_log(safe)

    @property
    def is_running(self) -> bool:
        with self._lock:
            return self._stats.running

    def get_stats(self) -> EngineStats:
        with self._lock:
            return EngineStats(**asdict(self._stats))

    def _emit_stats(self) -> None:
        if self._on_stats:
            self._on_stats(self.get_stats())

    def _effective_bwlimit(self, has_active_export: bool) -> Optional[str]:
        raw = (self.bwlimit_mode or "").strip()
        if raw.lower() in ("", "0", "none", "unlimited", "off"):
            return None
        if self.auto_throttle_when_exporting:
            return raw if has_active_export else None
        return raw

    def start(
        self,
        auto_watch: bool = True,
        selected_filenames: Optional[set[str]] = None,
    ) -> None:
        with self._lock:
            if self._stats.running:
                return
            self._stop_event.clear()
            self._stats = EngineStats(running=True, auto_watch=bool(auto_watch))
        self._emit_stats()

        self._thread = threading.Thread(
            target=self._run_loop,
            args=(bool(auto_watch), selected_filenames),
            name="m365-cloud-watch",
            daemon=True,
        )
        self._thread.start()

    def stop(self) -> None:
        self._stop_event.set()

    def join(self, timeout: Optional[float] = None) -> None:
        if self._thread is not None and self._thread.is_alive():
            self._thread.join(timeout=timeout)

    def _reconcile_online_single_copy(self) -> tuple[dict[str, dict], RemoteDriveInventory]:
        """Inspect Google Drive online, auto-dedupe any duplicates so ONLY 1 copy exists, and return fresh index."""
        inv = self.client.inspect_remote_inventory(
            include_quota=True, cancel_event=self._stop_event
        )
        if not inv.error and inv.duplicate_files and self.auto_dedupe_online and not self._stop_event.is_set():
            dup_names = sorted({f.name for f in inv.duplicate_files})
            self._log(
                f"[{self.client.provider_label} Dedupe] Detected {len(dup_names)} duplicate filename(s) online "
                f"({', '.join(dup_names[:4])}{'...' if len(dup_names) > 4 else ''}) — keeping ONLY 1 largest copy online..."
            )
            ok_d, _ = self.client.dedupe_remote_folder(
                mode="largest", cancel_event=self._stop_event, on_log=self._on_log
            )
            if ok_d:
                inv = self.client.inspect_remote_inventory(
                    include_quota=True, cancel_event=self._stop_event
                )

        if self._on_remote_inv and not inv.error:
            self._on_remote_inv(inv)

        remote_index: dict[str, dict] = {}
        for rf in inv.files:
            key = rf.name.lower()
            prev = remote_index.get(key)
            if prev is None or rf.size_bytes > int(prev.get("Size", -1)):
                remote_index[key] = {
                    "Name": rf.name,
                    "Size": rf.size_bytes,
                    "Hashes": {"md5": rf.md5} if rf.md5 else {},
                }
        return remote_index, inv

    def _run_loop(
        self, auto_watch: bool, selected_filenames: Optional[set[str]]
    ) -> None:
        mode_lbl = (
            f"Continuous Sync (1 Online • Empty Offline, checking every {self.watch_interval_seconds}s)"
            if auto_watch
            else "Single Sync Pass"
        )
        self._log(
            f"[Cloud Manager] Starting {mode_lbl} on '{self.export_dir}' -> {self.client.provider_label} "
            f"(delete_offline={self.delete_after_verify}, dedupe_online={self.auto_dedupe_online}, order={self.order_mode})."
        )
        cycle_num = 0
        try:
            while not self._stop_event.is_set():
                cycle_num += 1
                # STEP 1: Check ONLINE -> ensure ONLY ONE copy exists on Google Drive & refresh remote index
                remote_index, remote_inv = self._reconcile_online_single_copy()
                if remote_inv.error:
                    self._log(
                        f"[{self.client.provider_label} Note] Online check returned error ({remote_inv.error}); "
                        "will still verify individually."
                    )

                # STEP 2: Check OFFLINE -> pick ONLY .pst files that are NOT IN USE (zero interference with Downloader!)
                scan = inspect_export_folder(
                    self.export_dir,
                    self.state_store,
                    min_idle_seconds=self.min_idle_seconds,
                )
                with self._lock:
                    self._stats.last_scan_time = datetime.now().strftime("%H:%M:%S")
                    self._stats.locked_count = sum(1 for e in scan.entries if e.state in ("locked", "exporting"))
                if self._on_scan:
                    self._on_scan(scan)

                ready = list(scan.ready_entries)
                if selected_filenames:
                    sel_low = {s.lower() for s in selected_filenames}
                    ready = [e for e in ready if e.filename.lower() in sel_low]

                if self.order_mode == "smallest_first":
                    ready.sort(key=lambda e: (e.size_bytes, e.filename.lower()))
                elif self.order_mode == "largest_first":
                    ready.sort(key=lambda e: (-e.size_bytes, e.filename.lower()))
                else:
                    ready.sort(key=lambda e: e.filename.lower())

                with self._lock:
                    self._stats.remaining_ready = len(ready)
                self._emit_stats()

                if not ready:
                    in_use_n = len(scan.locked_or_exporting_entries)
                    online_n = len(remote_index)
                    dup_n = len(remote_inv.duplicate_files)
                    status_line = (
                        f"Online: {online_n} unique PST(s) ({dup_n} dup) • "
                        f"Offline: EMPTY (0 ready, {in_use_n} in-use skipped) — watching every {self.watch_interval_seconds}s"
                        if auto_watch
                        else f"Sync complete — Online: {online_n} unique PST(s) • Offline: 0 ready ({in_use_n} in-use skipped)"
                    )
                    if cycle_num == 1 or not auto_watch:
                        self._log(f"[Sync ✓] {status_line}")
                    if self._on_progress:
                        self._on_progress(
                            TransferProgress(
                                active=False,
                                provider=self.client.provider,
                                phase=status_line,
                            )
                        )
                    if not auto_watch:
                        break
                    for _ in range(self.watch_interval_seconds * 2):
                        if self._stop_event.is_set():
                            break
                        time.sleep(0.5)
                    continue

                uploaded_any_this_cycle = False
                for idx_f, entry in enumerate(ready, start=1):
                    if self._stop_event.is_set():
                        break
                    live_exporting = any(
                        p.name.lower().endswith(".pst.exporting")
                        for p in self.export_dir.iterdir()
                        if p.is_file()
                    )
                    bw = self._effective_bwlimit(live_exporting)

                    outcome = self.client.upload_verify_and_cleanup(
                        local_pst=entry.path,
                        mailbox_address=entry.mailbox,
                        destination_dir=self.export_dir,
                        delete_after_verify=self.delete_after_verify,
                        bwlimit=bw,
                        pace_io=live_exporting,
                        remote_index=remote_index,
                        min_idle_seconds=self.min_idle_seconds,
                        cancel_event=self._stop_event,
                        on_log=self._on_log,
                        on_progress=self._on_progress,
                    )

                    with self._lock:
                        self._stats.remaining_ready = max(0, len(ready) - idx_f)
                        if outcome.verified:
                            uploaded_any_this_cycle = True
                            if outcome.deduplicated:
                                self._stats.deduped_count += 1
                            else:
                                self._stats.uploaded_count += 1
                                self._stats.uploaded_bytes += outcome.size_bytes
                            if outcome.local_deleted:
                                self._stats.freed_bytes += outcome.size_bytes
                        elif outcome.locked:
                            self._stats.locked_count += 1
                            self._log(
                                f"[{self.client.provider_label}] Skipped '{entry.filename}' (currently in use) — will retry once free."
                            )
                        elif not self._stop_event.is_set():
                            self._stats.failed_count += 1
                            self._stats.last_error = outcome.error
                    self._emit_stats()

                    if self._on_scan:
                        self._on_scan(
                            inspect_export_folder(
                                self.export_dir,
                                self.state_store,
                                min_idle_seconds=self.min_idle_seconds,
                            )
                        )

                # STEP 3: Post-upload online verification -> guarantee ONLY ONE copy online & confirm offline empty!
                if uploaded_any_this_cycle and not self._stop_event.is_set():
                    remote_index, remote_inv = self._reconcile_online_single_copy()
                    after_scan = inspect_export_folder(
                        self.export_dir, self.state_store, min_idle_seconds=self.min_idle_seconds
                    )
                    if self._on_scan:
                        self._on_scan(after_scan)
                    self._log(
                        f"[Sync ✓] Cycle {cycle_num} verified — Online: {len(remote_index)} unique PST(s) "
                        f"({len(remote_inv.duplicate_files)} duplicate) | Offline ready remaining: {len(after_scan.ready_entries)} "
                        f"(in-use skipped: {len(after_scan.locked_or_exporting_entries)})."
                    )

                if not auto_watch:
                    break
                for _ in range(min(10, self.watch_interval_seconds) * 2):
                    if self._stop_event.is_set():
                        break
                    time.sleep(0.5)
        finally:
            with self._lock:
                self._stats.running = False
            if self._on_progress:
                self._on_progress(
                    TransferProgress(
                        active=False,
                        provider=self.client.provider,
                        phase="Stopped" if self._stop_event.is_set() else "Complete",
                    )
                )
            self._emit_stats()
            if self._on_scan:
                self._on_scan(inspect_export_folder(self.export_dir, self.state_store))
            self._log("[Cloud Manager] Worker stopped cleanly.")


def build_account_coverage_audit(
    remote_inv: RemoteDriveInventory,
    local_scan: FolderScanSummary,
    state_store: StateStore,
) -> list[AccountAuditRow]:
    """Cross-reference Google Drive files vs Local PST folder vs all known Microsoft 365 accounts."""
    from src.config import MIN_UNTRACKED_PST_BYTES

    display_by_addr: dict[str, str] = {}
    all_addrs: set[str] = set()

    # 1. Cached tenant directory (all known Microsoft 365 accounts)
    try:
        for addr, dn in state_store.load_mailbox_directory():
            al = (addr or "").strip().lower()
            if "@" in al:
                all_addrs.add(al)
                if dn:
                    display_by_addr[al] = dn
    except Exception:
        pass

    # 2. Known SQLite mailbox states
    states = state_store.get_all_mailbox_states()
    for al, st in states.items():
        if "@" in al:
            all_addrs.add(al)
            if st.display_name and al not in display_by_addr:
                display_by_addr[al] = st.display_name

    # 3. Best remote file per mailbox (prefer largest valid/duplicate file)
    remote_by_addr: dict[str, RemoteDriveFile] = {}
    for rf in remote_inv.files:
        if "@" not in rf.mailbox or rf.health in ("inprogress", "tiny", "foreign"):
            continue
        prev = remote_by_addr.get(rf.mailbox)
        if prev is None or rf.size_bytes > prev.size_bytes:
            remote_by_addr[rf.mailbox] = rf
        all_addrs.add(rf.mailbox)

    # 4. Best local ready/locked/exporting file per mailbox
    local_by_addr: dict[str, FolderFileEntry] = {}
    for lf in local_scan.entries:
        if "@" not in lf.mailbox or lf.state in ("probe", "foreign", "corrupt", "invalid_stub"):
            continue
        prev = local_by_addr.get(lf.mailbox)
        if prev is None or lf.size_bytes > prev.size_bytes:
            local_by_addr[lf.mailbox] = lf
        all_addrs.add(lf.mailbox)

    rows: list[AccountAuditRow] = []
    for addr in sorted(all_addrs):
        dn = display_by_addr.get(addr, addr)
        rf = remote_by_addr.get(addr)
        lf = local_by_addr.get(addr)
        st = states.get(addr)

        if rf is not None and lf is not None:
            if rf.size_bytes == lf.size_bytes and rf.size_bytes >= MIN_VALID_PST_BYTES:
                status = "both_match"
                detail = (
                    f"Exact size match ({format_bytes(rf.size_bytes)}) on Drive & Local — "
                    "safe to verify MD5 & free local disk space!"
                )
            else:
                status = "both_mismatch"
                detail = (
                    f"Size differs: Drive={format_bytes(rf.size_bytes)} vs Local={format_bytes(lf.size_bytes)} "
                    "(review or re-upload newer PST)"
                )
        elif rf is not None:
            status = "on_drive"
            if rf.health == "stub_265kb" and rf.size_bytes < MIN_UNTRACKED_PST_BYTES:
                detail = "On Google Drive (265 KB — verify if mailbox was genuinely empty)"
            else:
                detail = f"Safely backed up on cloud ({format_bytes(rf.size_bytes)})"
        elif lf is not None:
            status = "local_only"
            detail = f"On local disk only ({format_bytes(lf.size_bytes)}, {lf.state}) — ready to upload"
        else:
            if st is not None and st.gdrive_uploaded:
                status = "on_drive"
                detail = "Recorded as uploaded in ledger/SQLite"
            else:
                status = "missing"
                detail = "Not backed up yet (pending in M365-PST-Downloader)"

        rows.append(
            AccountAuditRow(
                mailbox=addr,
                display_name=dn,
                status=status,
                drive_file=rf.name if rf else "",
                drive_bytes=rf.size_bytes if rf else 0,
                drive_md5=rf.md5 if rf else "",
                local_file=lf.filename if lf else "",
                local_bytes=lf.size_bytes if lf else 0,
                detail=detail,
            )
        )

    # Show actionable accounts first (local_only, both_match, both_mismatch, missing, then on_drive)
    order_rank = {
        "both_match": 0,
        "both_mismatch": 1,
        "local_only": 2,
        "missing": 3,
        "on_drive": 4,
    }
    rows.sort(key=lambda r: (order_rank.get(r.status, 9), r.mailbox))
    return rows


def sync_ledger_from_drive(
    remote_inv: RemoteDriveInventory,
    export_dir: Path,
    state_store: StateStore,
    on_log: Optional[Callable[[str], None]] = None,
) -> int:
    """Import every valid PST currently on Google Drive into SQLite & _completed_accounts.json.

    Ensures M365-PST-Downloader automatically skips every account already safely stored on Google Drive
    (even across PC switches or after local PSTs were deleted!).
    """
    from src.config import ENGINE_OUTLOOK_PST, MIN_UNTRACKED_PST_BYTES, MODE_FULL

    synced = 0
    existing = state_store.get_all_mailbox_states()
    now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    for rf in remote_inv.files:
        if "@" not in rf.mailbox:
            continue
        if rf.health not in ("valid", "duplicate"):
            continue
        if rf.size_bytes < MIN_UNTRACKED_PST_BYTES:
            continue
        prev = existing.get(rf.mailbox)
        if prev is None or prev.status_tag != "done":
            state_store.record_mailbox_success(
                mailbox_address=rf.mailbox,
                display_name=(prev.display_name if prev else ""),
                engine=ENGINE_OUTLOOK_PST,
                mode=MODE_FULL,
                watermark=now_iso,
                items_exported_this_run=(prev.items_exported if prev else 0),
                bytes_written=rf.size_bytes,
                output_path=str(export_dir / rf.name),
                cumulative=False,
            )
        state_store.record_completed_in_ledger(
            destination_dir=export_dir,
            mailbox_address=rf.mailbox,
            display_name=(prev.display_name if prev else ""),
            items_exported=(prev.items_exported if prev else 0),
            total_bytes=rf.size_bytes,
            filename=rf.name,
            uploaded_to_gdrive=True,
            local_deleted=not (export_dir / rf.name).exists(),
        )
        state_store.record_mailbox_uploaded(
            mailbox_address=rf.mailbox,
            destination_dir=export_dir,
            filename=rf.name,
            local_deleted=not (export_dir / rf.name).exists(),
        )
        synced += 1

    if on_log:
        on_log(
            f"[Ledger Sync ✓] Synced {synced} verified cloud PST(s) into SQLite & "
            f"'{export_dir / COMPLETED_LEDGER_FILENAME}' so M365-PST-Downloader skips them automatically."
        )
    return synced


def export_drive_audit_csv(
    remote_inv: RemoteDriveInventory,
    audit_rows: list[AccountAuditRow],
    output_path: Path,
) -> Path:
    """Write a complete CSV audit report of Google Drive backups & Microsoft 365 account coverage."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with open(output_path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(
            [
                "mailbox",
                "display_name",
                "coverage_status",
                "drive_filename",
                "drive_size_bytes",
                "drive_size_human",
                "drive_md5",
                "local_filename",
                "local_size_bytes",
                "local_size_human",
                "detail",
            ]
        )
        for r in audit_rows:
            w.writerow(
                [
                    r.mailbox,
                    r.display_name,
                    r.status.upper(),
                    r.drive_file,
                    r.drive_bytes,
                    format_bytes(r.drive_bytes) if r.drive_bytes else "",
                    r.drive_md5,
                    r.local_file,
                    r.local_bytes,
                    format_bytes(r.local_bytes) if r.local_bytes else "",
                    r.detail,
                ]
            )
    return output_path

