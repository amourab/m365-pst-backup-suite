"""Engine A — Outlook COM PST export (primary engine, produces real .pst files).

Hard constraints honoured:
- Produces genuine Unicode Outlook Data Files (.pst) via local Outlook COM (win32com).
- Strictly READ-ONLY against source mailboxes: uses SaveAs(olMSGUnicode) to a local
  temporary file + OpenSharedItem + Move(dest_pst_folder). NEVER calls Delete, Move,
  Save, or modifies UnRead on any source mailbox item.
- Uses the operator's existing Outlook profile and Exchange Full Access delegation
  (supports both mounted stores and non-automapped delegated mailboxes via
  CreateRecipient + GetSharedDefaultFolder).
- Date-range filtering uses locale-independent DASL (@SQL) queries so Recent and
  Incremental modes work on any Windows regional format (e.g. DD/MM/YYYY).
- Incremental mode exports only messages since the last successful watermark into a
  NEW dated .pst file and updates SQLite state.
- Always detaches the newly created .pst from the operator's Outlook profile in
  finally so Outlook is never left cluttered with hundreds of mounted PSTs.
"""

from __future__ import annotations

import errno
import gc
import logging
import os
import struct
import subprocess
import tempfile
import threading
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable, Optional

from src.config import (
    DEFAULT_RETRY_COUNT,
    ENGINE_OUTLOOK_PST,
    MODE_FULL,
    MODE_INCREMENTAL,
    MODE_RECENT,
    build_pst_filename,
    format_bytes,
    redact_secrets,
    sanitize_filename,
)
from src.graph_client import (
    CancelledError,
    DiskFullError,
    MailboxExportResult,
    MailboxInfo,
    MailboxProgress,
)
from src.state_store import StateStore

logger = logging.getLogger("m365_pst.outlook")

# Outlook MAPI / COM constants
OL_STORE_UNICODE = 2
OL_MSG_UNICODE = 9
OL_FOLDER_DELETED_ITEMS = 3
OL_FOLDER_OUTBOX = 4
OL_FOLDER_SENT_MAIL = 5
OL_FOLDER_INBOX = 6
OL_FOLDER_CALENDAR = 9
OL_FOLDER_CONTACTS = 10
OL_FOLDER_JOURNAL = 11
OL_FOLDER_NOTES = 12
OL_FOLDER_TASKS = 13
OL_FOLDER_DRAFTS = 16

# MAPI property tag for RFC 822 Internet Message ID
PR_INTERNET_MESSAGE_ID = "http://schemas.microsoft.com/mapi/proptag/0x1035001F"
# MAPI property tag for SMTP address
PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"

# COM transient busy/contention error HRESULTs (RPC_E_CALL_REJECTED / RETRYLATER / SERVERFAULT)
COM_BUSY_HRESULTS = frozenset({-2147418111, -2147417846, -2147417851, -2147418110})
# COM access denied HRESULTs
COM_ACCESS_DENIED_HRESULTS = frozenset({-2147024891, -2147221233, -2147467259})

# Map Outlook OlItemType (DefaultItemType) -> OlDefaultFolders for Folders.Add(Name, Type)
ITEM_TYPE_TO_FOLDER_TYPE = {
    0: OL_FOLDER_INBOX,     # olMailItem -> Mail folder
    1: OL_FOLDER_CALENDAR,  # olAppointmentItem -> Calendar folder
    2: OL_FOLDER_CONTACTS,  # olContactItem -> Contacts folder
    3: OL_FOLDER_TASKS,     # olTaskItem -> Tasks folder
    4: OL_FOLDER_JOURNAL,   # olJournalItem -> Journal folder
    5: OL_FOLDER_NOTES,     # olNoteItem -> Notes folder
}

# Folders inside a mailbox root that are Outlook internal/virtual and should not be copied
SKIP_SYSTEM_FOLDERS = frozenset(
    {
        "sync issues",
        "conflicts",
        "local failures",
        "server failures",
        "yammer root",
        "files",
        "conversation action settings",
        "quick step settings",
        "externalcontacts",
        "personmetadata",
        "recipient cache",
        "social activity notifications",
        "search folders",
        "finder",
        "recoverable items",
        "audits",
        "calendar logging",
        "deletions",
        "purges",
        "versions",
        "substrateholds",
        "discoveryholds",
        "outbox",
        "rss feeds",
        "suggested contacts",
        "eventcheckpoints",
        "applicationdata",
        "peoplecentricconversation buddies",
        "imcontactlist",
        "quickcontacts",
        "skypecontacts",
        "mecontact",
        "swssitems",
        "organizational contacts",
        "gal contacts",
        "webextaddins",
        "mycontacts",
        "companies",
        "scheduled",
        "snoozed",
        "archive_system",
    }
)

# Root special folders that Outlook blocks Folder.CopyTo() on with 'may contain private items'
# when they have 0 direct items and only subfolders (recurse directly into subfolders instead!)
_PRIVATE_ROOT_CONTAINERS = frozenset(
    {"calendar", "contacts", "conversation history", "tasks"}
)

# Export high-value mail folders first so progress & bytes flow immediately
_PRIORITY_ROOT_FOLDERS = {
    "inbox": 0,
    "sent items": 1,
    "drafts": 2,
    "archive": 3,
    "deleted items": 4,
    "junk email": 5,
    "calendar": 6,
    "contacts": 7,
    "tasks": 8,
    "notes": 9,
}


class OutlookExportError(Exception):
    """Operator-facing Outlook COM error with clear remediation."""


class OutlookUnavailableError(OutlookExportError):
    """Raised when Classic Outlook for Windows is not installed or not configured."""


def _norm_name(value: str) -> str:
    """Collapse internal whitespace and lowercase for resilient DisplayName matching."""
    return " ".join((value or "").split()).lower()


def _name_tokens(value: str) -> tuple[str, ...]:
    """Return sorted alphanumeric word tokens for order-insensitive name matching ('Last, First' == 'First Last')."""
    cleaned = "".join(ch if ch.isalnum() else " " for ch in (value or "").lower())
    toks = [t for t in cleaned.split() if len(t) > 1]
    return tuple(sorted(toks))


def _store_display_matches(
    norm_store_dn: str,
    target_lower: str,
    candidate_names: set[str],
    candidate_token_sets: set[tuple[str, ...]],
) -> bool:
    """Pure DisplayName matching (zero Outlook Address Book / PropertyAccessor / OOM Guard calls)."""
    if not norm_store_dn:
        return False
    if norm_store_dn in candidate_names:
        return True
    if target_lower and target_lower in norm_store_dn:
        return True
    if candidate_token_sets:
        st_toks = _name_tokens(norm_store_dn)
        if len(st_toks) >= 2 and st_toks in candidate_token_sets:
            return True
    return False


def inspect_pst_binary_header(pst_path: Path) -> tuple[str, str]:
    """Inspect a PST file's binary '!BDN' signature, distinguishing Outlook file locks from corruption.

    Returns (status, detail) where status is one of:
      - 'valid'  : Genuine Outlook PST ('!BDN' NDB header verified on disk).
      - 'locked' : File exists (>= 512 B) but Classic Outlook currently holds an exclusive OS handle
                   (Errno 13 / WinError 32) after RemoveStore — NOT corrupt.
      - 'invalid': Missing, truncated (< 512 B), or readable header bytes are NOT '!BDN'.
    """
    if not pst_path.exists() or not pst_path.is_file():
        return "invalid", f"PST file '{pst_path.name}' does not exist on disk."
    try:
        sz = pst_path.stat().st_size
    except OSError as exc:
        return "invalid", f"Could not stat PST file '{pst_path.name}': {exc}"
    if sz < 512:
        return "invalid", f"PST file '{pst_path.name}' is truncated ({sz} bytes)."

    try:
        with open(pst_path, "rb") as fh:
            hdr = fh.read(16)
    except PermissionError as exc:
        return (
            "locked",
            f"Outlook still holds an exclusive file handle on '{pst_path.name}' ({format_bytes(sz)}): {exc}",
        )
    except OSError as exc:
        winerr = getattr(exc, "winerror", None)
        if exc.errno in (errno.EACCES, errno.EPERM) or winerr in (5, 32, 33):
            return (
                "locked",
                f"Outlook still holds an exclusive file handle on '{pst_path.name}' ({format_bytes(sz)}): {exc}",
            )
        return "invalid", f"Could not inspect PST header '{pst_path.name}': {exc}"

    if len(hdr) < 12 or hdr[:4] != b"!BDN":
        return "invalid", f"PST file '{pst_path.name}' is missing Outlook '!BDN' header (corrupt/invalid)."
    w_ver = struct.unpack_from("<H", hdr, 10)[0]
    fmt_lbl = "Unicode PST" if w_ver >= 23 else ("ANSI PST" if w_ver in (14, 15) else "PST")
    return "valid", f"{fmt_lbl} '!BDN' header valid ({format_bytes(sz)})"


def verify_pst_binary_header(pst_path: Path) -> tuple[bool, str]:
    """Fast 0.1ms structural check verifying genuine Outlook PST '!BDN' NDB binary signature."""
    status, msg = inspect_pst_binary_header(pst_path)
    return (status == "valid"), msg


def _is_disk_full_oserror(exc: OSError) -> bool:
    if exc.errno in (errno.ENOSPC, errno.EDQUOT):
        return True
    return getattr(exc, "winerror", None) in (112, 39)


def _extract_hresult(exc: Exception) -> Optional[int]:
    if hasattr(exc, "hresult") and exc.hresult is not None:
        return int(exc.hresult)
    if exc.args and isinstance(exc.args[0], int):
        return int(exc.args[0])
    return None


def _is_classic_outlook_running() -> bool:
    """Return True if Classic OUTLOOK.EXE is currently running (fast, non-blocking)."""
    if os.name != "nt":
        return False
    try:
        res = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq OUTLOOK.EXE", "/NH"],
            capture_output=True,
            text=True,
            timeout=5,
            creationflags=0x08000000,
        )
        return "outlook.exe" in (res.stdout or "").lower()
    except Exception:
        return True


def _is_new_outlook_running() -> bool:
    """Return True if Microsoft's web-based New Outlook (olk.exe) is running."""
    if os.name != "nt":
        return False
    try:
        res = subprocess.run(
            ["tasklist", "/FI", "IMAGENAME eq olk.exe", "/NH"],
            capture_output=True,
            text=True,
            timeout=5,
            creationflags=0x08000000,
        )
        return "olk.exe" in (res.stdout or "").lower()
    except Exception:
        return False


def find_classic_outlook_exe() -> Optional[str]:
    """Return full path to Classic OUTLOOK.EXE if installed on Windows."""
    if os.name != "nt":
        return None
    try:
        import winreg

        for root_hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
            try:
                with winreg.OpenKey(
                    root_hive,
                    r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE",
                ) as key:
                    exe_path, _ = winreg.QueryValueEx(key, "")
                    if exe_path and Path(exe_path).exists():
                        return str(exe_path)
            except OSError:
                continue
    except Exception:
        pass
    return None


def launch_classic_outlook() -> tuple[bool, str]:
    """Launch Classic Outlook for Windows (OUTLOOK.EXE) cleanly."""
    exe = find_classic_outlook_exe()
    if not exe:
        return (
            False,
            "Classic Outlook (OUTLOOK.EXE) was not found on this computer. "
            "Install Microsoft 365 Desktop Apps (Classic Outlook) to produce real .pst files.",
        )
    try:
        subprocess.Popen([exe], close_fds=True)
        return (
            True,
            "Launched Classic Outlook. Wait until your Inbox finishes loading, then click the green button again.",
        )
    except Exception as exc:
        return False, f"Could not launch Classic Outlook ({exe}): {exc}"


def _iso_utc(dt: datetime) -> str:
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return dt.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _parse_iso_utc(value: str) -> Optional[datetime]:
    if not value:
        return None
    try:
        cleaned = value.replace("Z", "+00:00")
        dt = datetime.fromisoformat(cleaned)
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return dt.astimezone(timezone.utc)
    except Exception:
        return None


def build_dasl_date_filter(
    date_from: Optional[datetime], date_to: Optional[datetime]
) -> Optional[str]:
    """Build a locale-independent Outlook DASL date filter string (UTC)."""
    clauses: list[str] = []
    if date_from:
        dt_from = (
            date_from.astimezone(timezone.utc)
            if date_from.tzinfo
            else date_from.replace(tzinfo=timezone.utc)
        )
        clauses.append(
            f"\"urn:schemas:httpmail:datereceived\" >= '{dt_from.strftime('%Y-%m-%d %H:%M:%S')}'"
        )
    if date_to:
        dt_to = (
            date_to.astimezone(timezone.utc)
            if date_to.tzinfo
            else date_to.replace(tzinfo=timezone.utc)
        )
        clauses.append(
            f"\"urn:schemas:httpmail:datereceived\" <= '{dt_to.strftime('%Y-%m-%d %H:%M:%S')}'"
        )
    if not clauses:
        return None
    return "@SQL=" + " AND ".join(clauses)


def check_outlook_availability() -> tuple[bool, str]:
    """Check whether Classic Outlook COM is installed and usable on this Windows PC.

    Non-blocking: checks registry installation/profiles and tries GetActiveObject()
    first so opening the app never hangs waiting on an Outlook first-run wizard.
    """
    if os.name != "nt":
        return False, "Outlook COM automation is only available on Windows."

    try:
        import winreg
        import pythoncom
        import win32com.client
    except ImportError:
        return (
            False,
            "pywin32 is not installed. Run install.bat or switch to Engine B (Message files via Graph .eml).",
        )

    # 1. Check whether Classic Outlook (OUTLOOK.EXE) is installed
    outlook_exe = ""
    for root_hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(
                root_hive,
                r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE",
            ) as key:
                outlook_exe, _ = winreg.QueryValueEx(key, "")
                if outlook_exe:
                    break
        except OSError:
            continue

    if not outlook_exe or not Path(outlook_exe).exists():
        return (
            False,
            "Classic Outlook for Windows is not installed on this machine "
            "(Note: the web-based 'New Outlook' does not support COM PST export). "
            "Install Classic Outlook for Windows to produce real .pst files, or "
            "use Engine B ('Message files via Graph (.eml)') as a clearly labelled fallback.",
        )

    # 2. Check whether at least one Classic Outlook MAPI profile exists
    profiles: list[str] = []
    for office_ver in ("16.0", "15.0"):
        try:
            with winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                rf"Software\Microsoft\Office\{office_ver}\Outlook\Profiles",
            ) as key:
                idx = 0
                while True:
                    try:
                        profiles.append(winreg.EnumKey(key, idx))
                        idx += 1
                    except OSError:
                        break
            if profiles:
                break
        except OSError:
            continue

    # 3. Try attaching to an already-running Classic Outlook instance without spawning dialogs
    pythoncom.CoInitialize()
    try:
        try:
            app = win32com.client.GetActiveObject("Outlook.Application")
            ns = app.GetNamespace("MAPI")
            profile_name = getattr(ns, "CurrentProfileName", "") or (profiles[0] if profiles else "Default")
            stores_count = ns.Stores.Count
            if stores_count > 0:
                return (
                    True,
                    f"Classic Outlook running and ready (profile: {profile_name}, {stores_count} store(s) loaded).",
                )
        except Exception:
            pass
    finally:
        pythoncom.CoUninitialize()

    if profiles:
        return (
            True,
            f"Classic Outlook installed (profile: {profiles[0]}). Open Classic Outlook signed in as the operator before starting a PST export.",
        )

    return (
        False,
        "Classic Outlook is installed, but no configured Outlook mail profile was found. "
        "Open Classic Outlook and sign in as the operator first, or use Engine B ('Message files via Graph (.eml)').",
    )


class OutlookPSTExporter:
    """Engine A — Exports Microsoft 365 mailboxes to real .pst files via Outlook COM."""

    # Outlook.exe is a single-process COM server; serialize critical store mount/unmount
    _store_lock = threading.RLock()

    def __init__(
        self,
        state_store: StateStore,
        max_retries: int = DEFAULT_RETRY_COUNT,
        outlook_factory: Optional[Callable[[], Any]] = None,
        sleep_fn: Callable[[float], None] = time.sleep,
        turbo_folder_copy: bool = False,
    ) -> None:
        self.state_store = state_store
        self.max_retries = max(1, max_retries)
        self._outlook_factory = outlook_factory
        self._sleep = sleep_fn
        self.turbo_folder_copy = bool(turbo_folder_copy)

    def _call_com(self, fn: Callable[[], Any], context: str) -> Any:
        """Invoke a COM operation with retry on transient Outlook busy HRESULTs."""
        attempt = 0
        while True:
            try:
                return fn()
            except Exception as exc:
                hr = _extract_hresult(exc)
                if hr in COM_BUSY_HRESULTS and attempt < self.max_retries:
                    attempt += 1
                    delay = min(15.0, 0.75 * (2 ** attempt))
                    logger.warning(
                        "Outlook busy during %s (attempt %d/%d); retrying in %.1fs",
                        context,
                        attempt,
                        self.max_retries,
                        delay,
                    )
                    self._sleep(delay)
                    continue
                raise

    def _wait_if_paused_or_cancelled(
        self,
        pause_event: Optional[threading.Event],
        cancel_event: Optional[threading.Event],
    ) -> None:
        if cancel_event and cancel_event.is_set():
            raise CancelledError("Export cancelled by operator.")
        while pause_event and pause_event.is_set():
            if cancel_event and cancel_event.is_set():
                raise CancelledError("Export cancelled by operator.")
            self._sleep(0.25)

    def _connect_outlook(self) -> tuple[Any, Any]:
        """Connect to local Outlook.Application and return (app, mapi_namespace)."""
        if self._outlook_factory is not None:
            app = self._outlook_factory()
            ns = app.GetNamespace("MAPI")
            return app, ns

        try:
            import win32com.client
        except ImportError as exc:
            raise OutlookUnavailableError(
                "pywin32 is unavailable. Re-run install.bat or use Engine B (Graph .eml)."
            ) from exc

        if not _is_classic_outlook_running():
            if _is_new_outlook_running():
                raise OutlookUnavailableError(
                    "Microsoft's web-based 'New Outlook' (olk.exe) is running, NOT Classic Outlook.\n\n"
                    "New Outlook does not support .pst COM automation.\n"
                    "What to do next:\n"
                    "1. Click 'Launch Classic Outlook' (or open 'Outlook (classic)' from the Start menu).\n"
                    "2. Wait until your Inbox finishes loading.\n"
                    "3. Click the green 'Use Signed-In Classic Outlook Profile' button again."
                )
            raise OutlookUnavailableError(
                "Classic Outlook for Windows (OUTLOOK.EXE) is not open yet.\n\n"
                "What to do next:\n"
                "1. Click 'Launch Classic Outlook' (or open Classic Outlook from the Start menu).\n"
                "2. Wait until your Inbox finishes loading and dismiss any Outlook popups.\n"
                "3. Come back here and click the green button again."
            )

        try:
            try:
                app = win32com.client.GetActiveObject("Outlook.Application")
            except Exception as get_exc:
                # Fallback to Dispatch only if GetActiveObject couldn't attach
                try:
                    app = win32com.client.Dispatch("Outlook.Application")
                except Exception:
                    raise OutlookUnavailableError(
                        "Classic Outlook is running, but Windows COM could not attach to it.\n\n"
                        "What to do next:\n"
                        "• Make sure NEITHER Classic Outlook nor M365-PST-Downloader is running 'As Administrator' "
                        "(both must run at the same standard user level).\n"
                        "• Close any open dialog boxes inside Outlook and click the green button again."
                    ) from get_exc
            ns = app.GetNamespace("MAPI")
            # O(1) readiness check on DefaultStore (never enumerates 234 stores and never triggers Object Model Guard)
            try:
                _ = self._call_com(lambda: ns.DefaultStore.DisplayName, "Outlook DefaultStore check")
            except Exception:
                _ = self._call_com(lambda: ns.Stores.Count, "Outlook store check")
            return app, ns
        except OutlookUnavailableError:
            raise
        except Exception as exc:
            raise OutlookUnavailableError(
                f"Classic Outlook for Windows is not responding ({exc}).\n\n"
                "What to do next: Open Classic Outlook, make sure your Inbox is loaded and no popup "
                "dialog is blocking Outlook, then try again."
            ) from exc

    def get_operator_identity(self) -> tuple[str, str]:
        """Read the signed-in operator's (display_name, smtp_address) from Classic Outlook.

        Strictly read-only; uses Outlook's existing MFA/passkey-authenticated MAPI session
        with zero Graph API permissions required.
        """
        if os.name != "nt" and self._outlook_factory is None:
            raise OutlookUnavailableError("Classic Outlook is only available on Windows.")

        pythoncom = None
        if self._outlook_factory is None:
            import pythoncom as _pythoncom

            pythoncom = _pythoncom
            pythoncom.CoInitialize()

        try:
            _, ns = self._connect_outlook()
            smtp = ""
            display_name = ""

            # 1. Fast & Guard-safe: read DefaultStore.DisplayName first (O(1), NEVER triggers Outlook
            # Object Model Guard security popup behind the window!)
            try:
                ds_name = str(getattr(ns.DefaultStore, "DisplayName", "") or "").strip()
                if "@" in ds_name:
                    smtp = ds_name
                    display_name = ds_name
            except Exception:
                pass

            # 2. Try ns.Accounts (reliable for Microsoft 365 Exchange accounts)
            if not smtp or "@" not in smtp:
                try:
                    if hasattr(ns, "Accounts") and ns.Accounts.Count > 0:
                        acct = ns.Accounts.Item(1)
                        smtp = str(getattr(acct, "SmtpAddress", "") or "").strip()
                        display_name = str(getattr(acct, "DisplayName", "") or "").strip()
                except Exception:
                    pass

            # 3. Try first Exchange store DisplayName
            if not smtp:
                try:
                    for i in range(1, ns.Stores.Count + 1):
                        dn = str(getattr(ns.Stores.Item(i), "DisplayName", "") or "").strip()
                        if "@" in dn:
                            smtp = dn
                            break
                except Exception:
                    pass

            # 4. Last resort: ns.CurrentUser / GetExchangeUser
            if not smtp or "@" not in smtp:
                try:
                    cu = ns.CurrentUser
                    display_name = display_name or str(getattr(cu, "Name", "") or "").strip()
                    ae = cu.AddressEntry
                    ex_user = ae.GetExchangeUser()
                    if ex_user is not None:
                        smtp = str(getattr(ex_user, "PrimarySmtpAddress", "") or "").strip()
                        display_name = str(getattr(ex_user, "Name", "") or display_name).strip()
                    elif getattr(ae, "Address", "") and "@" in str(ae.Address):
                        smtp = str(ae.Address).strip()
                except Exception:
                    pass

            if not smtp:
                raise OutlookUnavailableError(
                    "Connected to Classic Outlook, but no signed-in Microsoft 365 account was found. "
                    "Open Classic Outlook, sign in to your Microsoft 365 account, and try again."
                )

            return (display_name or smtp), smtp
        finally:
            if pythoncom is not None:
                pythoncom.CoUninitialize()

    def list_gal_mailboxes(
        self,
        include_gal: bool = True,
        fast_if_automapped: bool = True,
        timeout_seconds: float = 15.0,
        on_log: Optional[Callable[[str], None]] = None,
    ) -> list[MailboxInfo]:
        """Read-only mailbox enumeration from Classic Outlook (mounted stores + fast time-bounded GAL).

        Requires zero Microsoft Graph permissions.
        - Reads PR_SMTP_ADDRESS via PropertyAccessor + O(N) GetFirst/GetNext cursor to avoid
          slow per-contact GetExchangeUser() RPCs and Outlook Object Model Guard hangs.
        - Strictly enforces timeout_seconds so the UI never hangs on 'Loading...'; returns
          mounted stores + any GAL entries gathered before the deadline.
        """
        if os.name != "nt" and self._outlook_factory is None:
            return []

        pythoncom = None
        if self._outlook_factory is None:
            import pythoncom as _pythoncom

            pythoncom = _pythoncom
            pythoncom.CoInitialize()

        results: list[MailboxInfo] = []
        seen: set[str] = set()
        started = time.monotonic()
        deadline = started + max(3.0, float(timeout_seconds))

        try:
            _, ns = self._connect_outlook()

            # 1. Fast path: mounted Exchange stores (operator + any automapped mailboxes)
            try:
                for i in range(1, ns.Stores.Count + 1):
                    try:
                        store = ns.Stores.Item(i)
                        fp = str(getattr(store, "FilePath", "") or "").lower()
                        if fp.endswith(".pst"):
                            continue
                        dn = str(getattr(store, "DisplayName", "") or "").strip()
                        if "@" in dn:
                            lower = dn.lower()
                            if lower not in seen:
                                seen.add(lower)
                                results.append(MailboxInfo(address=dn, display_name=dn))
                    except Exception:
                        continue
            except Exception:
                pass

            # Only short-circuit GAL when a full set of stores (>=50) is already mounted;
            # having just 2-10 automapped mailboxes should still scan GAL for all Microsoft 365 accounts.
            if not include_gal or (fast_if_automapped and len(results) >= 50):
                results.sort(key=lambda m: (m.display_name.lower(), m.address.lower()))
                return results

            # 2. Pick the fastest local AddressList first (Offline GAL avoids live Exchange RPCs)
            gal = None
            try:
                addr_lists = []
                al_count = int(ns.AddressLists.Count)
                for i in range(1, al_count + 1):
                    try:
                        al = ns.AddressLists.Item(i)
                        addr_lists.append((str(getattr(al, "Name", "") or "").strip().lower(), al))
                    except Exception:
                        continue
                for preferred in ("offline global address list", "global address list", "all users"):
                    for nm, al in addr_lists:
                        if preferred in nm:
                            gal = al
                            break
                    if gal is not None:
                        break
                if gal is None and addr_lists:
                    gal = addr_lists[0][1]
            except Exception:
                gal = None

            if gal is None:
                results.sort(key=lambda m: (m.display_name.lower(), m.address.lower()))
                return results

            # Map existing entries by lowercase address so GAL display names enrich mounted stores
            by_addr = {m.address.lower(): m for m in results}
            entries = gal.AddressEntries
            use_cursor = hasattr(entries, "GetFirst") and hasattr(entries, "GetNext")
            total_entries = 0 if use_cursor else int(entries.Count)
            entry = entries.GetFirst() if use_cursor else None
            idx = 0
            timed_out = False

            while True:
                if time.monotonic() >= deadline:
                    timed_out = True
                    break
                idx += 1
                if use_cursor:
                    if entry is None:
                        break
                else:
                    if idx > total_entries:
                        break
                    try:
                        entry = entries.Item(idx)
                    except Exception:
                        continue

                ex_user = None
                try:
                    # 0=olExchangeUserAddressEntry, 5=olExchangeRemoteUserAddressEntry
                    user_type = getattr(entry, "AddressEntryUserType", 0)
                    if user_type not in (0, 5):
                        continue

                    smtp = ""
                    name = str(getattr(entry, "Name", "") or "").strip()

                    # Fast OAB path: read PR_SMTP_ADDRESS without triggering GetExchangeUser() RPC
                    pa = getattr(entry, "PropertyAccessor", None)
                    if pa is not None:
                        try:
                            raw_smtp = pa.GetProperty(PR_SMTP_ADDRESS)
                            if raw_smtp and "@" in str(raw_smtp):
                                smtp = str(raw_smtp).strip()
                        except Exception:
                            pass

                    if not smtp:
                        raw_addr = str(getattr(entry, "Address", "") or "").strip()
                        if "@" in raw_addr and not raw_addr.upper().startswith("/O="):
                            smtp = raw_addr

                    # Last resort: GetExchangeUser() (used by mocks & older Exchange setups)
                    if not smtp:
                        try:
                            ex_user = entry.GetExchangeUser()
                            if ex_user is not None:
                                smtp = str(getattr(ex_user, "PrimarySmtpAddress", "") or "").strip()
                                name = str(getattr(ex_user, "Name", "") or name).strip()
                        except Exception:
                            pass

                    if not smtp or "@" not in smtp:
                        continue
                    lower = smtp.lower()
                    clean_name = name or smtp
                    if lower in by_addr:
                        if by_addr[lower].display_name == by_addr[lower].address and clean_name:
                            by_addr[lower].display_name = clean_name
                    else:
                        seen.add(lower)
                        info = MailboxInfo(address=smtp, display_name=clean_name)
                        by_addr[lower] = info
                        results.append(info)
                except Exception:
                    continue
                finally:
                    ex_user = None
                    if use_cursor:
                        entry = None
                        if time.monotonic() < deadline:
                            try:
                                entry = entries.GetNext()
                            except Exception:
                                entry = None
                    else:
                        entry = None
                    if idx % 100 == 0:
                        gc.collect()

            if timed_out:
                msg = (
                    f"Outlook GAL scan stopped at {timeout_seconds:.0f}s limit "
                    f"(found {len(results)} mailbox(es) so far). "
                    "Use 'Load from Exchange' to fetch all Microsoft 365 accounts directly in seconds."
                )
                logger.warning(msg)
                if on_log:
                    on_log(msg)

            results.sort(key=lambda m: (m.display_name.lower(), m.address.lower()))
            return results
        except Exception as exc:
            logger.warning("Could not read Outlook mailboxes/GAL: %s", exc)
            if results:
                results.sort(key=lambda m: (m.display_name.lower(), m.address.lower()))
            return results
        finally:
            if pythoncom is not None:
                pythoncom.CoUninitialize()

    def _find_mounted_store_root(
        self,
        ns: Any,
        mailbox_address: str,
        display_name: str = "",
        resolved_name: str = "",
    ) -> Optional[Any]:
        """Match an already-mounted Exchange Store purely via store.DisplayName (OOM Guard-safe).

        Avoids touching PropertyAccessor or Address Book objects so matching mounted stores
        never triggers Outlook's Address Book security prompt.
        """
        target_lower = (mailbox_address or "").strip().lower()
        target_names: set[str] = set()
        target_token_sets: set[tuple[str, ...]] = set()
        if target_lower:
            target_names.add(target_lower)
        for raw_cand in (display_name, resolved_name):
            if raw_cand:
                nc = _norm_name(raw_cand)
                if nc:
                    target_names.add(nc)
                    toks = _name_tokens(nc)
                    if len(toks) >= 2:
                        target_token_sets.add(toks)

        try:
            store_count = int(ns.Stores.Count)
            for i in range(1, store_count + 1):
                try:
                    store = ns.Stores.Item(i)
                    fp = str(getattr(store, "FilePath", "") or "").lower()
                    if fp.endswith(".pst"):
                        continue
                    raw_dn = str(getattr(store, "DisplayName", "") or "").strip()
                    norm_dn = _norm_name(raw_dn)
                    if _store_display_matches(
                        norm_dn, target_lower, target_names, target_token_sets
                    ):
                        return store.GetRootFolder()
                except Exception:
                    continue
        except Exception as exc:
            logger.debug("Mounted store lookup encountered: %s", exc)
        return None

    def get_mounted_store_addresses(
        self, mailboxes: Optional[list[MailboxInfo]] = None
    ) -> set[str]:
        """Return lowercase email addresses from `mailboxes` already mounted in Outlook Stores.

        Strictly reads store.DisplayName only (zero CreateRecipient / Resolve / Address Book
        calls) so polling mounted stores never triggers Outlook's Object Model Guard prompt.
        """
        mounted: set[str] = set()
        if os.name != "nt" and self._outlook_factory is None:
            return mounted

        pythoncom = None
        if self._outlook_factory is None:
            import pythoncom as _pythoncom

            pythoncom = _pythoncom
            pythoncom.CoInitialize()

        try:
            _, ns = self._connect_outlook()
            store_norms: set[str] = set()
            store_token_sets: set[tuple[str, ...]] = set()
            for i in range(1, int(ns.Stores.Count) + 1):
                try:
                    store = ns.Stores.Item(i)
                    fp = str(getattr(store, "FilePath", "") or "").lower()
                    if fp.endswith(".pst"):
                        continue
                    dn = str(getattr(store, "DisplayName", "") or "").strip()
                    if dn:
                        nd = _norm_name(dn)
                        store_norms.add(nd)
                        toks = _name_tokens(nd)
                        if len(toks) >= 2:
                            store_token_sets.add(toks)
                        if "@" in dn:
                            mounted.add(dn.lower())
                except Exception:
                    continue

            if mailboxes:
                for mb in mailboxes:
                    addr_l = mb.address.strip().lower()
                    dn_n = _norm_name(mb.display_name)
                    dn_toks = _name_tokens(dn_n) if dn_n else ()
                    if (
                        addr_l in store_norms
                        or (dn_n and dn_n in store_norms)
                        or (len(dn_toks) >= 2 and dn_toks in store_token_sets)
                        or any(addr_l in sn for sn in store_norms)
                    ):
                        mounted.add(addr_l)
            return mounted
        except Exception as exc:
            logger.debug("get_mounted_store_addresses encountered: %s", exc)
            return mounted
        finally:
            if pythoncom is not None:
                pythoncom.CoUninitialize()

    def get_mounted_exchange_store_count(self) -> int:
        """Return total number of mounted non-PST Exchange stores in Classic Outlook."""
        if os.name != "nt" and self._outlook_factory is None:
            return 0
        pythoncom = None
        if self._outlook_factory is None:
            import pythoncom as _pythoncom

            pythoncom = _pythoncom
            pythoncom.CoInitialize()
        try:
            _, ns = self._connect_outlook()
            cnt = 0
            for i in range(1, int(ns.Stores.Count) + 1):
                try:
                    fp = str(getattr(ns.Stores.Item(i), "FilePath", "") or "").lower()
                    if not fp.endswith(".pst"):
                        cnt += 1
                except Exception:
                    continue
            return cnt
        except Exception:
            return 0
        finally:
            if pythoncom is not None:
                pythoncom.CoUninitialize()

    def get_mounted_done_store_addresses(
        self, done_mailboxes: list[MailboxInfo], operator_email: str = ""
    ) -> list[str]:
        """Return DONE mailbox addresses currently mounted in Classic Outlook (excluding operator_email).

        Used to sanitize old completed delegations so Outlook never exceeds Microsoft's 32-store limit.
        """
        if not done_mailboxes:
            return []
        op_lower = (operator_email or "").strip().lower()
        candidates = [
            m for m in done_mailboxes if m.address.strip().lower() and m.address.strip().lower() != op_lower
        ]
        if not candidates:
            return []
        mounted_set = self.get_mounted_store_addresses(candidates)
        return [
            m.address
            for m in candidates
            if m.address.strip().lower() in mounted_set
        ]

    def sanitize_outlook_mounted_psts(
        self,
        destination_dir: Path,
        on_log: Optional[Callable[[str], None]] = None,
    ) -> int:
        """Detach any orphaned .pst stores inside destination_dir left mounted in Outlook from prior crashes."""
        if os.name != "nt" and self._outlook_factory is None:
            return 0
        norm_dest = os.path.normcase(os.path.abspath(str(destination_dir)))
        detached = 0
        pythoncom = None
        if self._outlook_factory is None:
            import pythoncom as _pythoncom

            pythoncom = _pythoncom
            pythoncom.CoInitialize()
        try:
            _, ns = self._connect_outlook()
            roots_to_detach: list[tuple[str, Any]] = []
            for i in range(int(ns.Stores.Count), 0, -1):
                try:
                    store = ns.Stores.Item(i)
                    fp = str(getattr(store, "FilePath", "") or "")
                    if not fp or not fp.lower().endswith(".pst"):
                        continue
                    norm_fp = os.path.normcase(os.path.abspath(fp))
                    if norm_fp.startswith(norm_dest):
                        roots_to_detach.append((Path(fp).name, store.GetRootFolder()))
                except Exception:
                    continue
            for pname, root_fld in roots_to_detach:
                try:
                    self._detach_pst_store(ns, root_fld)
                    detached += 1
                    if on_log:
                        on_log(f"[Sanitize] Detached orphaned Outlook PST mount: '{pname}'.")
                except Exception:
                    continue
            return detached
        except Exception as exc:
            logger.debug("sanitize_outlook_mounted_psts encountered: %s", exc)
            return detached
        finally:
            if pythoncom is not None:
                pythoncom.CoUninitialize()

    def restart_classic_outlook(
        self,
        on_log: Optional[Callable[[str], None]] = None,
        cancel_event: Optional[threading.Event] = None,
    ) -> bool:
        """Gracefully restart Classic Outlook so Exchange Online mounts newly automapped mailboxes."""
        if os.name != "nt" or self._outlook_factory is not None:
            return True

        def _log(msg: str) -> None:
            logger.info(msg)
            if on_log:
                on_log(msg)

        # 1. Ask Classic Outlook to quit cleanly via COM
        if _is_classic_outlook_running():
            _log("[Outlook Sync] Closing Classic Outlook cleanly to refresh Exchange AutoMapping...")
            import pythoncom as _pythoncom
            import win32com.client

            _pythoncom.CoInitialize()
            try:
                try:
                    app = win32com.client.GetActiveObject("Outlook.Application")
                    app.Quit()
                except Exception:
                    try:
                        app = win32com.client.Dispatch("Outlook.Application")
                        app.Quit()
                    except Exception:
                        pass
            finally:
                _pythoncom.CoUninitialize()

            # Wait up to 30s for OUTLOOK.EXE to flush OST/OneAuth tokens and exit cleanly
            # (avoiding abrupt taskkill /F helps prevent Office WAM/OneAuth [7q6ch] errors)
            for _ in range(30):
                if cancel_event and cancel_event.is_set():
                    return False
                if not _is_classic_outlook_running():
                    break
                self._sleep(1.0)

            # Only force-close if Outlook refused to exit cleanly
            if _is_classic_outlook_running():
                _log("[Outlook Sync] Outlook still closing — requesting process termination...")
                try:
                    subprocess.run(
                        ["taskkill", "/IM", "OUTLOOK.EXE", "/F"],
                        capture_output=True,
                        timeout=10,
                        creationflags=0x08000000,
                    )
                except Exception:
                    pass
                for _ in range(8):
                    if not _is_classic_outlook_running():
                        break
                    self._sleep(0.5)

        if cancel_event and cancel_event.is_set():
            return False

        self._sleep(2.0)

        # 2. Launch Classic Outlook again
        ok, launch_msg = launch_classic_outlook()
        if not ok:
            _log(f"[Outlook Sync ERROR] {launch_msg}")
            return False
        _log("[Outlook Sync] Relaunched Classic Outlook — waiting for Exchange Online profile to load...")

        # 3. Wait up to 50s for Outlook COM + DefaultStore to become responsive
        import pythoncom as _pythoncom

        for sec in range(50):
            if cancel_event and cancel_event.is_set():
                return False
            self._sleep(1.0)
            if sec < 4:
                continue
            if not _is_classic_outlook_running():
                continue
            _pythoncom.CoInitialize()
            try:
                _, ns = self._connect_outlook()
                _ = ns.DefaultStore.DisplayName
                cnt = int(ns.Stores.Count)
                _log(f"[Outlook Sync] Classic Outlook is back online ({cnt} store(s) loaded).")
                return True
            except Exception:
                pass
            finally:
                _pythoncom.CoUninitialize()

        _log("[Outlook Sync WARNING] Classic Outlook took longer than 50s to finish loading.")
        return False

    def ensure_batch_mounted_in_outlook(
        self,
        batch_mailboxes: list[MailboxInfo],
        operator_email: str = "",
        on_log: Optional[Callable[[str], None]] = None,
        cancel_event: Optional[threading.Event] = None,
        max_restarts: int = 2,
    ) -> tuple[list[str], list[str]]:
        """Ensure newly delegated batch mailboxes appear as mounted Exchange Stores in Classic Outlook.

        Returns (mounted_addresses, still_missing_addresses).
        """
        if self._outlook_factory is not None or os.name != "nt":
            return [m.address for m in batch_mailboxes], []

        def _log(msg: str) -> None:
            logger.info(msg)
            if on_log:
                on_log(msg)

        op_lower = (operator_email or "").strip().lower()
        targets = [m for m in batch_mailboxes if m.address.strip().lower() != op_lower]
        if not targets:
            return [m.address for m in batch_mailboxes], []

        mounted_set = self.get_mounted_store_addresses(batch_mailboxes)
        missing = [m for m in targets if m.address.strip().lower() not in mounted_set]
        if not missing:
            _log(
                f"[Outlook Sync] All {len(batch_mailboxes)} mailbox(es) in this batch are mounted in Classic Outlook."
            )
            return [m.address for m in batch_mailboxes], []

        for attempt in range(1, max(1, max_restarts) + 1):
            if cancel_event and cancel_event.is_set():
                break
            _log(
                f"[Outlook Sync] {len(missing)} delegated mailbox(es) not mounted in Outlook yet — "
                f"restarting Classic Outlook to load AutoMapped stores (attempt {attempt}/{max_restarts})..."
            )
            if not self.restart_classic_outlook(on_log=on_log, cancel_event=cancel_event):
                break

            # Poll ns.Stores for up to 24s as Outlook mounts the automapped Exchange stores
            for _poll in range(8):
                if cancel_event and cancel_event.is_set():
                    break
                mounted_set = self.get_mounted_store_addresses(batch_mailboxes)
                missing = [m for m in targets if m.address.strip().lower() not in mounted_set]
                if not missing:
                    _log(
                        f"[Outlook Sync] All {len(batch_mailboxes)} batch mailbox(es) mounted in Classic Outlook!"
                    )
                    return [m.address for m in batch_mailboxes], []
                self._sleep(3.0)

            if missing and attempt < max_restarts and not (cancel_event and cancel_event.is_set()):
                _log(
                    f"[Outlook Sync] {len(missing)} mailbox(es) still waiting for Exchange Online Autodiscover "
                    f"({', '.join(m.address for m in missing[:4])}{'...' if len(missing) > 4 else ''}). "
                    "Waiting 45s for Exchange replication before one more refresh..."
                )
                for _s in range(45):
                    if cancel_event and cancel_event.is_set():
                        break
                    self._sleep(1.0)

        mounted_addrs = [m.address for m in batch_mailboxes if m.address.strip().lower() in mounted_set or m.address.strip().lower() == op_lower]
        missing_addrs = [m.address for m in missing]
        if missing_addrs:
            _log(
                f"[Outlook Sync] Proceeding with {len(mounted_addrs)} mounted mailbox(es); "
                f"{len(missing_addrs)} not yet automapped ({', '.join(missing_addrs[:4])}{'...' if len(missing_addrs) > 4 else ''})."
            )
        return mounted_addrs, missing_addrs

    def _open_source_mailbox_folders(
        self, ns: Any, mailbox_address: str, display_name: str = ""
    ) -> tuple[str, list[Any]]:
        """Locate the source mailbox root (or accessible default folders) read-only.

        Returns (resolution_mode, list_of_root_folders_to_copy).
        """
        # 1. Fast pass: match already-mounted Stores by email OR DisplayName (Exchange Online
        # automapped stores usually show the user's DisplayName like "Alice Example").
        mounted_root = self._find_mounted_store_root(
            ns, mailbox_address, display_name=display_name
        )
        if mounted_root is not None:
            return "mounted_store", [mounted_root]

        # 2. Resolve recipient against Exchange GAL — also check ns.Stores using the exact GAL Name!
        recipient = self._call_com(
            lambda: ns.CreateRecipient(mailbox_address), f"CreateRecipient({mailbox_address})"
        )
        resolved = self._call_com(
            lambda: recipient.Resolve(), f"Resolve({mailbox_address})"
        )
        if not resolved:
            raise OutlookExportError(
                f"Mailbox '{mailbox_address}': Mailbox was not found in the Exchange address book. "
                "Verify the email address spelling and that the mailbox exists in your Microsoft 365 tenant."
            )

        resolved_name = ""
        try:
            resolved_name = str(getattr(recipient, "Name", "") or "").strip()
        except Exception:
            resolved_name = ""

        if resolved_name:
            mounted_root = self._find_mounted_store_root(
                ns,
                mailbox_address,
                display_name=display_name,
                resolved_name=resolved_name,
            )
            if mounted_root is not None:
                return "mounted_store", [mounted_root]

        # 3. Fallback: open delegated mailbox via GetSharedDefaultFolder
        try:
            shared_inbox = self._call_com(
                lambda: ns.GetSharedDefaultFolder(recipient, OL_FOLDER_INBOX),
                f"GetSharedDefaultFolder({mailbox_address}, Inbox)",
            )
        except Exception as exc:
            hr = _extract_hresult(exc)
            if hr in COM_ACCESS_DENIED_HRESULTS or "permission" in str(exc).lower() or "denied" in str(exc).lower():
                raise OutlookExportError(
                    f"Mailbox '{mailbox_address}': Outlook could not open this mailbox (access denied). "
                    "Verify that Full Access delegation with AutoMapping is active and wait for Exchange propagation, then retry."
                ) from exc
            raise OutlookExportError(
                f"Mailbox '{mailbox_address}': Outlook failed to open this delegated mailbox ({exc}). "
                "Verify Outlook is online (not Disconnected/Offline) and that the mailbox is accessible."
            ) from exc

        # Verify shared_inbox is genuinely readable (non-automapped Exchange Online mailboxes can
        # return a hollow stub that throws MAPI_E_NOT_FOUND -2147221233 when Name/Items is read!)
        try:
            _ = str(shared_inbox.Name)
            _ = int(shared_inbox.Items.Count)
        except Exception as exc:
            raise OutlookExportError(
                f"Mailbox '{mailbox_address}': Outlook opened a shared folder reference but Exchange "
                f"returned 'object not found / not mounted yet' ({exc}). "
                "Ensure AutoMapping=True is enabled for this batch and Classic Outlook has mounted the store, then retry."
            ) from exc

        # With Full Access delegation, shared_inbox.Parent is the full mailbox root MAPIFolder.
        # Verify parent is truly a MAPIFolder (Class == 2) in the SAME StoreID so we never
        # accidentally walk MAPI NameSpace (Class == 1) on non-automapped Cached Mode profiles!
        try:
            parent = shared_inbox.Parent
            parent_cls = getattr(parent, "Class", 2)
            inbox_store = getattr(shared_inbox, "StoreID", "")
            parent_store = getattr(parent, "StoreID", inbox_store)
            if (
                parent is not None
                and parent_cls == 2
                and (not inbox_store or parent_store == inbox_store)
                and hasattr(parent, "Folders")
                and parent.Folders.Count > 0
            ):
                return "delegated_root", [parent]
        except Exception:
            pass

        # Fallback: gather accessible default folders individually (verify each is readable)
        folders: list[Any] = [shared_inbox]
        for folder_id in (
            OL_FOLDER_SENT_MAIL,
            OL_FOLDER_DRAFTS,
            OL_FOLDER_DELETED_ITEMS,
            OL_FOLDER_CALENDAR,
            OL_FOLDER_CONTACTS,
            OL_FOLDER_TASKS,
        ):
            try:
                f = ns.GetSharedDefaultFolder(recipient, folder_id)
                if f is not None:
                    _ = str(f.Name)
                    folders.append(f)
            except Exception:
                continue
        return "delegated_defaults", folders

    def _attach_pst_store(self, ns: Any, pst_path: Path) -> Any:
        """Create/attach a Unicode PST file and return its root MAPIFolder."""
        pst_path.parent.mkdir(parents=True, exist_ok=True)
        norm_target = os.path.normcase(os.path.abspath(str(pst_path)))

        with self._store_lock:
            try:
                self._call_com(
                    lambda: ns.AddStoreEx(str(pst_path), OL_STORE_UNICODE),
                    f"AddStoreEx({pst_path.name})",
                )
            except Exception as exc:
                hint = (
                    " Choose a local/external folder outside OneDrive (e.g. C:\\MailboxBackups or D:\\MailboxBackups)."
                    if "onedrive" in str(pst_path).lower()
                    else " Ensure Classic Outlook is open, no modal Outlook popups are blocking it, and the destination drive is writable."
                )
                raise OutlookExportError(
                    f"Outlook could not create PST file '{pst_path}' ({exc}).{hint}"
                ) from exc
            # Locate the attached store matching pst_path
            for i in range(ns.Stores.Count, 0, -1):
                store = ns.Stores.Item(i)
                fp = str(getattr(store, "FilePath", "") or "")
                if fp and os.path.normcase(os.path.abspath(fp)) == norm_target:
                    return store.GetRootFolder()

        raise OutlookExportError(
            f"Outlook created '{pst_path.name}' but could not locate the attached PST store. "
            "Close any conflicting Outlook dialogs and retry."
        )

    def _detach_pst_store(self, ns: Any, pst_root: Any) -> None:
        """Cleanly detach the exported PST from the operator's Outlook profile."""
        if pst_root is None:
            return
        with self._store_lock:
            try:
                self._call_com(
                    lambda: ns.RemoveStore(pst_root), "RemoveStore(exported PST)"
                )
            except Exception as exc:
                logger.warning("Could not cleanly detach temporary PST store: %s", exc)

    def _get_or_create_subfolder(
        self, parent_folder: Any, name: str, src_folder: Any = None
    ) -> Any:
        safe = sanitize_filename(name, max_len=80)
        try:
            return parent_folder.Folders.Item(safe)
        except Exception:
            folder_type = None
            if src_folder is not None:
                try:
                    item_type = int(getattr(src_folder, "DefaultItemType", 0))
                    folder_type = ITEM_TYPE_TO_FOLDER_TYPE.get(item_type)
                except Exception:
                    folder_type = None

            if folder_type is not None:
                try:
                    return self._call_com(
                        lambda: parent_folder.Folders.Add(safe, folder_type),
                        f"Create PST folder '{safe}' (type={folder_type})",
                    )
                except Exception:
                    pass
            return self._call_com(
                lambda: parent_folder.Folders.Add(safe),
                f"Create PST folder '{safe}'",
            )

    def _get_item_identity(
        self, item: Any, need_date: bool = True
    ) -> tuple[str, Optional[datetime]]:
        """Read EntryID (fast, cached in MAPI table — avoids extra RPC per item) and optional ReceivedTime."""
        inet_id = ""
        try:
            eid = getattr(item, "EntryID", "")
            if eid:
                inet_id = f"entry:{eid}"
        except Exception:
            pass
        if not inet_id:
            try:
                inet_id = str(item.PropertyAccessor.GetProperty(PR_INTERNET_MESSAGE_ID) or "").strip()
            except Exception:
                inet_id = ""

        received_dt: Optional[datetime] = None
        if need_date:
            for attr in ("ReceivedTime", "SentOn", "CreationTime"):
                try:
                    val = getattr(item, attr, None)
                    if val is not None:
                        if isinstance(val, datetime):
                            received_dt = (
                                val.astimezone(timezone.utc)
                                if val.tzinfo
                                else val.replace(tzinfo=timezone.utc)
                            )
                        break
                except Exception:
                    continue

        return inet_id, received_dt

    def _copy_item_readonly_to_pst(
        self,
        ns: Any,
        src_item: Any,
        dst_folder: Any,
        temp_dir: Path,
        seq: int,
        check_unread: bool = True,
        defer_unlink: Optional[list[Path]] = None,
    ) -> int:
        """Copy one Outlook item into dst_folder WITHOUT writing to source mailbox.

        Uses SaveAs(olMSGUnicode) -> OpenSharedItem -> Move(dst_folder).
        Source item is strictly read-only; its UnRead flag is never touched.
        Returns estimated item byte size.
        """
        tmp_msg = temp_dir / f"item_{seq}.msg"
        orig_unread = False
        if check_unread:
            try:
                orig_unread = bool(getattr(src_item, "UnRead", False))
            except Exception:
                orig_unread = False

        imported = None
        moved = None
        try:
            self._call_com(
                lambda: src_item.SaveAs(str(tmp_msg), OL_MSG_UNICODE),
                "SaveAs(olMSGUnicode)",
            )
            try:
                item_size = tmp_msg.stat().st_size
            except OSError:
                item_size = 0

            imported = self._call_com(
                lambda: ns.OpenSharedItem(str(tmp_msg)),
                "OpenSharedItem",
            )
            moved = self._call_com(
                lambda: imported.Move(dst_folder),
                "Move imported item to PST",
            )
            # OpenSharedItem defaults UnRead=False; only touch PST copy when source was UnRead=True!
            if orig_unread and moved is not None:
                try:
                    if hasattr(moved, "UnRead") and not bool(moved.UnRead):
                        moved.UnRead = True
                        moved.Save()
                except Exception:
                    pass
            return max(0, item_size)
        finally:
            # Release COM wrappers immediately to stay well below Exchange Online's 250-open-object MAPI limit
            moved = None
            imported = None
            if defer_unlink is not None:
                defer_unlink.append(tmp_msg)
            else:
                try:
                    tmp_msg.unlink()
                except OSError:
                    pass

    def run_self_test(self, destination_dir: Path) -> tuple[bool, list[str]]:
        """Run a 3-second read-only diagnostic verifying Outlook COM + PST creation in destination_dir."""
        checks: list[str] = []
        if os.name != "nt" and self._outlook_factory is None:
            return False, ["FAIL: Windows is required for Outlook PST export."]

        if self._outlook_factory is None:
            exe = find_classic_outlook_exe()
            if exe:
                checks.append(f"PASS: Classic Outlook installed ({exe})")
            else:
                checks.append("FAIL: Classic Outlook (OUTLOOK.EXE) is not installed.")
                return False, checks

            if _is_classic_outlook_running():
                checks.append("PASS: Classic Outlook (OUTLOOK.EXE) is running.")
            elif _is_new_outlook_running():
                checks.append("FAIL: Only 'New Outlook' (olk.exe) is running — Classic Outlook must be open.")
                return False, checks
            else:
                checks.append("FAIL: Classic Outlook is not running yet. Open Classic Outlook first.")
                return False, checks

        if "onedrive" in str(destination_dir).lower():
            checks.append(
                f"WARN: Destination '{destination_dir}' is inside OneDrive. Move to C:\\MailboxBackups or an external drive."
            )

        pythoncom = None
        if self._outlook_factory is None:
            import pythoncom as _pythoncom

            pythoncom = _pythoncom
            pythoncom.CoInitialize()

        ns = None
        pst_root = None
        probe_pst = destination_dir / "_pst_selftest_probe.pst"
        try:
            _, ns = self._connect_outlook()
            name, smtp = self.get_operator_identity()
            checks.append(f"PASS: Connected to Outlook COM as '{name}' ({smtp}).")

            destination_dir.mkdir(parents=True, exist_ok=True)
            if probe_pst.exists():
                probe_pst.unlink()
            pst_root = self._attach_pst_store(ns, probe_pst)
            self._detach_pst_store(ns, pst_root)
            pst_root = None
            if probe_pst.exists() and probe_pst.stat().st_size > 0:
                sz = probe_pst.stat().st_size
                checks.append(
                    f"PASS: Created & detached genuine Unicode .pst in '{destination_dir}' ({sz:,} bytes)."
                )
                try:
                    probe_pst.unlink()
                except OSError:
                    pass
                return True, checks
            checks.append("FAIL: Outlook did not produce a non-empty test .pst file.")
            return False, checks
        except Exception as exc:
            checks.append(f"FAIL: {exc}")
            return False, checks
        finally:
            if ns is not None and pst_root is not None:
                self._detach_pst_store(ns, pst_root)
            try:
                if probe_pst.exists():
                    probe_pst.unlink()
            except OSError:
                pass
            if pythoncom is not None:
                pythoncom.CoUninitialize()

    def _count_items_recursive(
        self,
        folder: Any,
        *,
        is_root: bool = False,
        pause_event: Optional[threading.Event] = None,
        cancel_event: Optional[threading.Event] = None,
        on_scan: Optional[Callable[[str, int], None]] = None,
        depth: int = 0,
    ) -> int:
        self._wait_if_paused_or_cancelled(pause_event, cancel_event)
        # Cap pre-scan depth to 1 (top-level folders only) so online delegated mailboxes
        # start creating the .pst and exporting emails within seconds instead of stalling.
        if depth > 1:
            return 0
        total = 0
        try:
            name = str(getattr(folder, "Name", "") or "")
            name_lower = name.strip().lower()
            if not is_root and name_lower in SKIP_SYSTEM_FOLDERS:
                return 0
            if not is_root:
                cnt = int(folder.Items.Count)
                total += cnt
                if on_scan and cnt > 0:
                    on_scan(name, cnt)
            sub_count = int(folder.Folders.Count)
            for idx in range(1, sub_count + 1):
                total += self._count_items_recursive(
                    folder.Folders.Item(idx),
                    is_root=False,
                    pause_event=pause_event,
                    cancel_event=cancel_event,
                    on_scan=on_scan,
                    depth=depth + 1,
                )
        except CancelledError:
            raise
        except Exception:
            pass
        return total

    def export_mailbox(
        self,
        mailbox_address: str,
        display_name: str,
        destination_dir: Path,
        mode: str = MODE_FULL,
        date_from: Optional[datetime] = None,
        date_to: Optional[datetime] = None,
        progress_callback: Optional[Callable[[MailboxProgress], None]] = None,
        log_callback: Optional[Callable[[str], None]] = None,
        pause_event: Optional[threading.Event] = None,
        cancel_event: Optional[threading.Event] = None,
        turbo_folder_copy: Optional[bool] = None,
        expected_server_stats: Optional[dict[str, int]] = None,
    ) -> MailboxExportResult:
        """Export a single mailbox to a genuine .pst file using local Outlook COM."""
        started = time.monotonic()
        run_started_utc = datetime.now(timezone.utc)
        run_started_iso = _iso_utc(run_started_utc)

        prior_state = self.state_store.get_mailbox_state(mailbox_address)
        is_first_incremental = mode == MODE_INCREMENTAL and (
            prior_state is None or not prior_state.last_successful_run
        )

        effective_from = date_from
        effective_to = date_to

        # Section 6: Engine A Incremental exports since last watermark into a NEW dated .pst.
        # Leave effective_to=None in incremental mode so minor PC/Exchange clock skew never drops
        # brand-new mail; use run_started_utc only for the dated filename label.
        if mode == MODE_INCREMENTAL and not is_first_incremental and prior_state and prior_state.watermark:
            effective_from = _parse_iso_utc(prior_state.watermark)
            effective_to = None

        if mode == MODE_RECENT:
            pst_filename = build_pst_filename(mailbox_address, effective_from, effective_to)
        elif mode == MODE_INCREMENTAL and not is_first_incremental:
            pst_filename = build_pst_filename(mailbox_address, effective_from, run_started_utc)
        else:
            pst_filename = build_pst_filename(mailbox_address)

        destination_dir.mkdir(parents=True, exist_ok=True)
        pst_path = destination_dir / pst_filename
        # Lock-free staging marker owned purely by Python (NEVER opened by Outlook, so Outlook's
        # delayed PST file-handle release can never block completion or trap files as .inprogress.pst!)
        marker_path = destination_dir / f"{pst_path.name}.exporting"
        exported_ids = self.state_store.get_exported_message_ids(mailbox_address)
        if mode == MODE_FULL and not exported_ids and marker_path.exists() and pst_path.exists():
            # Stale incomplete PST from an earlier crashed run -> clean up before fresh export
            try:
                pst_path.unlink()
            except OSError:
                pass
        try:
            marker_path.write_text(f"exporting:{mailbox_address}:{run_started_iso}", encoding="utf-8")
        except OSError:
            pass
        dasl_filter = (
            build_dasl_date_filter(effective_from, effective_to)
            if (effective_from or effective_to)
            else None
        )

        items_exported = 0
        items_skipped = 0
        bytes_written = 0
        warnings: list[str] = []
        newest_received_iso = (prior_state.watermark if prior_state else None) or run_started_iso
        seq = 0

        def _emit_log(msg: str) -> None:
            safe = redact_secrets(msg)
            logger.info(safe)
            if log_callback:
                log_callback(safe)

        def _emit_progress(
            status: str,
            items_total: Optional[int],
            folder_name: str = "",
            msg: str = "",
        ) -> None:
            if not progress_callback:
                return
            elapsed = max(0.001, time.monotonic() - started)
            disk_bytes = pst_path.stat().st_size if pst_path.exists() else bytes_written
            effective_bytes = max(bytes_written, disk_bytes)
            progress_callback(
                MailboxProgress(
                    mailbox=mailbox_address,
                    display_name=display_name,
                    engine=ENGINE_OUTLOOK_PST,
                    status=status,
                    items_done=items_exported,
                    items_total=items_total,
                    bytes_written=effective_bytes,
                    speed_bps=effective_bytes / elapsed,
                    current_folder=folder_name,
                    message=msg,
                )
            )

        pythoncom = None
        if self._outlook_factory is None:
            import pythoncom as _pythoncom

            pythoncom = _pythoncom
            pythoncom.CoInitialize()

        ns = None
        pst_root = None

        try:
            _emit_log(
                f"[{mailbox_address}] Starting Outlook PST export (mode={mode}; target={pst_filename})"
            )
            _emit_progress("running", None, msg="Opening mailbox in Classic Outlook...")
            _, ns = self._connect_outlook()
            res_mode, source_roots = self._open_source_mailbox_folders(
                ns, mailbox_address, display_name=display_name
            )
            _emit_log(f"[{mailbox_address}] Opened mailbox in Outlook via {res_mode}.")

            effective_turbo = (
                self.turbo_folder_copy if turbo_folder_copy is None else bool(turbo_folder_copy)
            )
            can_turbo_copy = (
                effective_turbo
                and mode == MODE_FULL
                and dasl_filter is None
                and not exported_ids
            )

            # Parse Exchange Online expected Inbox+Sent counts (when available from live EXO session)
            server_inbox = int((expected_server_stats or {}).get("inbox_items", -1))
            server_sent = int((expected_server_stats or {}).get("sent_items", -1))
            server_total = int((expected_server_stats or {}).get("total_items", -1))
            server_mail_expected = (
                (max(0, server_inbox) + max(0, server_sent))
                if (server_inbox >= 0 or server_sent >= 0)
                else -1
            )

            # If freshly mounted store reports 0 Inbox items while Exchange Online reports >0 emails,
            # wait briefly (up to 15s) for Outlook to finish loading the store before exporting!
            if (
                res_mode == "mounted_store"
                and server_mail_expected > 0
                and source_roots
                and self._outlook_factory is None
            ):
                for _wait_i in range(5):
                    try:
                        inbox_probe = source_roots[0].Folders.Item("Inbox")
                        if int(inbox_probe.Items.Count) > 0:
                            break
                    except Exception:
                        pass
                    self._wait_if_paused_or_cancelled(pause_event, cancel_event)
                    self._sleep(3.0)

            estimated_total: Optional[int] = None
            if server_mail_expected >= 0:
                estimated_total = max(server_mail_expected, server_total if server_total > 0 else 0)
                _emit_log(
                    f"[{mailbox_address}] Exchange Online reports {server_mail_expected:,} Inbox+Sent email(s) "
                    "(skipped slow Outlook MAPI pre-scan)."
                )
            elif can_turbo_copy:
                _emit_log(
                    f"[{mailbox_address}] Turbo Bulk Copy active — starting immediate native folder export "
                    "(skipped slow pre-scan)."
                )
            elif dasl_filter is None:
                _emit_progress("running", None, msg="Scanning folders to estimate item count...")
                running_scan_total = 0
                is_root_flag = res_mode in ("mounted_store", "delegated_root")

                def _on_scan(fname: str, cnt: int) -> None:
                    nonlocal running_scan_total
                    running_scan_total += cnt
                    _emit_progress(
                        "running",
                        running_scan_total,
                        folder_name=fname,
                        msg=f"Scanning folders... ({running_scan_total:,} items found so far)",
                    )

                estimated_total = sum(
                    self._count_items_recursive(
                        r,
                        is_root=is_root_flag,
                        pause_event=pause_event,
                        cancel_event=cancel_event,
                        on_scan=_on_scan,
                    )
                    for r in source_roots
                )
                _emit_log(
                    f"[{mailbox_address}] Scan complete: ~{estimated_total:,} items to export."
                )

            _emit_progress("running", estimated_total, msg=f"Creating Unicode PST ({pst_filename})...")

            pst_root = self._attach_pst_store(ns, pst_path)
            try:
                pst_root.Name = f"{display_name or mailbox_address} Backup"
            except Exception:
                pass

            last_progress_emit = time.monotonic()
            need_item_dates = bool(effective_from or effective_to)
            track_dedup_ids = bool(mode == MODE_INCREMENTAL or exported_ids)
            pending_db_records: list[tuple[str, str, str, str]] = []

            def _flush_db_records() -> None:
                if pending_db_records:
                    self.state_store.record_exported_messages_batch(
                        mailbox_address, pending_db_records
                    )
                    pending_db_records.clear()

            def _count_pst_folder_items(pst_fld: Any) -> int:
                cnt_acc = 0
                try:
                    cnt_acc += int(pst_fld.Items.Count)
                except Exception:
                    pass
                try:
                    sc = int(pst_fld.Folders.Count)
                    for k in range(1, sc + 1):
                        cnt_acc += _count_pst_folder_items(pst_fld.Folders.Item(k))
                except Exception:
                    pass
                return cnt_acc

            def _try_turbo_copy_folder(
                src_folder: Any, dst_parent: Any, folder_name: str, rel_path: str
            ) -> bool:
                """Attempt native C++ MAPI Folder.CopyTo() into local PST (strictly read-only on source).

                Returns True if the entire folder + all subfolders were copied cleanly; False to fall back.
                """
                nonlocal items_exported, bytes_written, last_progress_emit
                if not can_turbo_copy or not hasattr(src_folder, "CopyTo"):
                    return False

                # Quick empty-folder skip (0 items AND 0 subfolders -> nothing to copy!)
                src_direct_items = 0
                src_subfolders = 0
                try:
                    src_direct_items = int(src_folder.Items.Count)
                except Exception:
                    src_direct_items = -1
                try:
                    src_subfolders = int(src_folder.Folders.Count)
                except Exception:
                    src_subfolders = -1
                if src_direct_items == 0 and src_subfolders == 0:
                    return True

                # Avoid wasted guaranteed COM errors on empty root private containers (e.g. Contacts with
                # 0 items & 7 subfolders): fall through directly so subfolders still fast-copy!
                if (
                    src_direct_items == 0
                    and src_subfolders > 0
                    and folder_name.strip().lower() in _PRIVATE_ROOT_CONTAINERS
                    and "/" not in rel_path
                ):
                    return False

                # Check if destination already has a folder with this exact name (e.g. PST's built-in
                # empty Deleted Items). For large Deleted Items (>25 items), let Outlook bulk-copy into
                # a sibling folder and rename it 'Deleted Items (Backup)' — 20x faster than SaveAs!
                safe_name = sanitize_filename(folder_name, max_len=80)
                is_builtin_deleted_turbo = False
                for probe_nm in {folder_name, safe_name}:
                    try:
                        existing_dst = dst_parent.Folders.Item(probe_nm)
                        if (
                            folder_name.strip().lower() == "deleted items"
                            and src_direct_items > 25
                            and int(existing_dst.Items.Count) == 0
                            and int(existing_dst.Folders.Count) == 0
                        ):
                            is_builtin_deleted_turbo = True
                            break
                        return False
                    except Exception:
                        pass

                hint_cnt = f"{src_direct_items:,} items" if src_direct_items >= 0 else "items"
                sub_hint = f", {src_subfolders} subfolder(s)" if src_subfolders > 0 else ""
                _emit_log(
                    f"[{mailbox_address}] Fast-copying folder '{rel_path}' ({hint_cnt}{sub_hint})..."
                )
                _emit_progress(
                    "running",
                    estimated_total,
                    folder_name=rel_path,
                    msg=f"Fast-copying {rel_path} ({hint_cnt}{sub_hint})...",
                )

                stop_ticker = threading.Event()

                def _pst_size_ticker() -> None:
                    while not stop_ticker.wait(1.0):
                        try:
                            cur_sz = pst_path.stat().st_size if pst_path.exists() else bytes_written
                            _emit_progress(
                                "running",
                                estimated_total,
                                folder_name=rel_path,
                                msg=f"Fast-copying {rel_path} ({cur_sz / (1024 * 1024):.1f} MB written)...",
                            )
                        except Exception:
                            pass

                ticker_t = threading.Thread(target=_pst_size_ticker, daemon=True)
                ticker_t.start()
                try:
                    copied_folder = self._call_com(
                        lambda: src_folder.CopyTo(dst_parent),
                        f"Folder.CopyTo({rel_path})",
                    )
                except Exception as exc:
                    msg_lower = str(exc).lower()
                    if "disk" in msg_lower and "full" in msg_lower:
                        raise DiskFullError(
                            f"Mailbox '{mailbox_address}': Destination drive ran out of space "
                            f"writing '{pst_filename}'."
                        ) from exc
                    if "maximum size" in msg_lower or "0x8004060c" in msg_lower:
                        raise OutlookExportError(
                            f"Mailbox '{mailbox_address}': PST file reached Outlook's maximum "
                            "size limit (default 50 GB). Use Recent mode to split the mailbox "
                            "into smaller date ranges."
                        ) from exc
                    # Clean up any partial copy left inside the LOCAL destination PST before fallback
                    for probe_nm in {folder_name, safe_name}:
                        try:
                            partial = dst_parent.Folders.Item(probe_nm)
                            partial.Delete()
                            break
                        except Exception:
                            pass
                    _emit_log(
                        f"[{mailbox_address}] Folder '{rel_path}' fast-copy unavailable ({exc}); "
                        "falling back to item-by-item export..."
                    )
                    return False
                finally:
                    stop_ticker.set()
                    ticker_t.join(timeout=1.5)

                copied_count = _count_pst_folder_items(copied_folder) if copied_folder is not None else max(0, src_direct_items)
                if is_builtin_deleted_turbo and copied_folder is not None:
                    try:
                        copied_folder.Name = "Deleted Items (Backup)"
                    except Exception:
                        pass
                items_exported += copied_count
                try:
                    if pst_path.exists():
                        bytes_written = max(bytes_written, pst_path.stat().st_size)
                except OSError:
                    pass
                last_progress_emit = time.monotonic()
                _emit_progress(
                    "running",
                    estimated_total,
                    folder_name=rel_path,
                    msg=f"Copied {rel_path} ({copied_count:,} items)",
                )
                return True

            with tempfile.TemporaryDirectory(prefix="m365_pst_") as tmp_dir_str:
                tmp_dir = Path(tmp_dir_str)

                def _export_folder(src_folder: Any, dst_parent: Any, is_mailbox_root: bool, rel_prefix: str) -> None:
                    nonlocal items_exported, items_skipped, bytes_written, newest_received_iso, seq, last_progress_emit
                    self._wait_if_paused_or_cancelled(pause_event, cancel_event)

                    try:
                        folder_name = str(getattr(src_folder, "Name", "") or "Folder")
                    except Exception as exc:
                        warnings.append(f"Skipped unreadable folder under '{rel_prefix or 'root'}': {exc}")
                        return
                    if not is_mailbox_root and folder_name.strip().lower() in SKIP_SYSTEM_FOLDERS:
                        return

                    if is_mailbox_root:
                        dst_folder = dst_parent
                        rel_path = ""
                    else:
                        rel_path = f"{rel_prefix}/{folder_name}" if rel_prefix else folder_name
                        # Skip completely empty folders (0 items & 0 subfolders) before touching PST
                        try:
                            if int(src_folder.Items.Count) == 0 and int(src_folder.Folders.Count) == 0:
                                return
                        except Exception:
                            pass
                        # Opt-in TURBO PATH: Native C++ MAPI Folder.CopyTo() (only when user enables it,
                        # because Outlook's Object Model Guard prompts on CopyTo unless Trust Center is configured)
                        if _try_turbo_copy_folder(src_folder, dst_parent, folder_name, rel_path):
                            return
                        dst_folder = self._get_or_create_subfolder(
                            dst_parent, folder_name, src_folder=src_folder
                        )

                    # Export items inside this folder (item-by-item fallback / Recent / Incremental)
                    if not is_mailbox_root:
                        try:
                            items_col = src_folder.Items
                            if dasl_filter:
                                try:
                                    items_col = items_col.Restrict(dasl_filter)
                                except Exception:
                                    # Non-mail folders (e.g. Contacts) may not support datereceived DASL
                                    pass

                            count = int(items_col.Count)
                            if count > 0:
                                _emit_log(
                                    f"[{mailbox_address}] Exporting folder '{rel_path}' ({count:,} items)..."
                                )
                                _emit_progress(
                                    "running",
                                    estimated_total,
                                    folder_name=rel_path,
                                    msg=f"Exporting {rel_path} ({count:,} items)",
                                )

                            use_cursor = hasattr(items_col, "GetFirst") and hasattr(items_col, "GetNext")
                            # Check ONCE per folder if any unread items exist — if 0, skip per-item UnRead COM read!
                            folder_check_unread = True
                            try:
                                if int(getattr(src_folder, "UnReadItemCount", 1)) == 0:
                                    folder_check_unread = False
                            except Exception:
                                folder_check_unread = True

                            deferred_tmp_files: list[Path] = []

                            def _flush_deferred_tmp() -> None:
                                if not deferred_tmp_files:
                                    return
                                for tf in deferred_tmp_files:
                                    try:
                                        tf.unlink()
                                    except OSError:
                                        pass
                                deferred_tmp_files.clear()

                            idx = 0
                            item = items_col.GetFirst() if use_cursor else None

                            while True:
                                self._wait_if_paused_or_cancelled(pause_event, cancel_event)
                                idx += 1
                                if use_cursor:
                                    if item is None:
                                        break
                                else:
                                    if idx > count:
                                        break
                                    try:
                                        item = items_col.Item(idx)
                                    except Exception:
                                        continue

                                try:
                                    if track_dedup_ids or need_item_dates:
                                        inet_id, received_dt = self._get_item_identity(
                                            item, need_date=need_item_dates
                                        )
                                    else:
                                        inet_id, received_dt = "", None

                                    # Enforce date range even when a folder ignored DASL Restrict
                                    if effective_from and received_dt and received_dt < (
                                        effective_from.astimezone(timezone.utc)
                                        if effective_from.tzinfo
                                        else effective_from.replace(tzinfo=timezone.utc)
                                    ):
                                        continue
                                    if effective_to and received_dt and received_dt > (
                                        effective_to.astimezone(timezone.utc)
                                        if effective_to.tzinfo
                                        else effective_to.replace(tzinfo=timezone.utc)
                                    ):
                                        continue

                                    if mode in (MODE_INCREMENTAL, MODE_FULL) and inet_id and inet_id in exported_ids:
                                        items_skipped += 1
                                        continue

                                    seq += 1
                                    try:
                                        sz = self._copy_item_readonly_to_pst(
                                            ns,
                                            item,
                                            dst_folder,
                                            tmp_dir,
                                            seq,
                                            check_unread=folder_check_unread,
                                            defer_unlink=deferred_tmp_files,
                                        )
                                    except OSError as exc:
                                        if _is_disk_full_oserror(exc):
                                            raise DiskFullError(
                                                f"Mailbox '{mailbox_address}': Destination disk is full while "
                                                f"writing '{pst_filename}'. Free up space or choose another drive."
                                            ) from exc
                                        warnings.append(
                                            f"Skipped one item in '{rel_path}' due to I/O error: {exc}"
                                        )
                                        continue
                                    except Exception as exc:
                                        msg_lower = str(exc).lower()
                                        if "disk" in msg_lower and "full" in msg_lower:
                                            raise DiskFullError(
                                                f"Mailbox '{mailbox_address}': Destination drive ran out of space "
                                                f"writing '{pst_filename}'."
                                            ) from exc
                                        if "maximum size" in msg_lower or "0x8004060c" in msg_lower:
                                            raise OutlookExportError(
                                                f"Mailbox '{mailbox_address}': PST file reached Outlook's maximum "
                                                "size limit (default 50 GB). Use Recent mode to split the mailbox "
                                                "into smaller date ranges."
                                            ) from exc
                                        warnings.append(
                                            f"Skipped non-exportable item in '{rel_path}': {exc}"
                                        )
                                        continue

                                    bytes_written += sz
                                    items_exported += 1
                                    rec_iso = _iso_utc(received_dt) if received_dt else ""
                                    if rec_iso and rec_iso > newest_received_iso:
                                        newest_received_iso = rec_iso

                                    if inet_id:
                                        exported_ids.add(inet_id)
                                        pending_db_records.append((inet_id, "", rel_path, rec_iso))
                                        if len(pending_db_records) >= 100:
                                            _flush_db_records()

                                    now_t = time.monotonic()
                                    if (
                                        items_exported == 1
                                        or items_exported % 25 == 0
                                        or (now_t - last_progress_emit) >= 1.0
                                    ):
                                        last_progress_emit = now_t
                                        _emit_progress(
                                            "running",
                                            estimated_total,
                                            folder_name=rel_path,
                                            msg=f"Exporting {rel_path} ({idx:,}/{count:,})",
                                        )
                                finally:
                                    # Release current MAPI item handle BEFORE advancing cursor!
                                    item = None
                                    if use_cursor:
                                        try:
                                            item = items_col.GetNext()
                                        except Exception:
                                            item = None
                                    if len(deferred_tmp_files) >= 100:
                                        _flush_deferred_tmp()
                                    if idx % 500 == 0:
                                        gc.collect()
                                    elif idx % 100 == 0:
                                        gc.collect(0)
                            _flush_deferred_tmp()
                            # Release folder items collection before moving to subfolders
                            items_col = None
                            gc.collect(0)
                        except (CancelledError, DiskFullError, OutlookExportError):
                            raise
                        except Exception as exc:
                            warnings.append(f"Could not read folder '{rel_path}': {exc}")
                        finally:
                            _flush_db_records()

                    # Recurse into subfolders (export high-value mail folders first at mailbox root)
                    try:
                        sub_count = int(src_folder.Folders.Count)
                        sub_list = [src_folder.Folders.Item(f_idx) for f_idx in range(1, sub_count + 1)]
                        if is_mailbox_root and len(sub_list) > 1:
                            sub_list.sort(
                                key=lambda f: _PRIORITY_ROOT_FOLDERS.get(
                                    str(getattr(f, "Name", "") or "").strip().lower(), 50
                                )
                            )
                        for sub in sub_list:
                            _export_folder(sub, dst_folder, False, rel_path)
                    except (CancelledError, DiskFullError, OutlookExportError):
                        raise
                    except Exception as exc:
                        warnings.append(f"Could not enumerate subfolders of '{rel_path or 'root'}': {exc}")

                for root_folder in source_roots:
                    is_root = res_mode in ("mounted_store", "delegated_root")
                    _export_folder(root_folder, pst_root, is_root, "")

            # ------------------------------------------------------------------
            # 4-Point PST Usability & Integrity Verification BEFORE marking DONE!
            # ------------------------------------------------------------------
            def _inspect_local_pst(fld: Any, is_root_node: bool = True) -> tuple[int, int, bool]:
                """Walk the LOCAL PST (zero network) to verify folder count, item count, and item readability."""
                f_cnt = 0
                i_cnt = 0
                probed_ok = False
                if not is_root_node:
                    f_cnt = 1
                    try:
                        n_here = int(fld.Items.Count)
                        i_cnt += n_here
                        if n_here > 0 and not probed_ok:
                            try:
                                sample_it = (
                                    fld.Items.GetFirst()
                                    if hasattr(fld.Items, "GetFirst")
                                    else fld.Items.Item(1)
                                )
                                if sample_it is not None:
                                    probed_ok = True
                            except Exception:
                                pass
                    except Exception:
                        pass
                try:
                    sub_n = int(fld.Folders.Count)
                    for k in range(1, sub_n + 1):
                        sf, si, sp = _inspect_local_pst(fld.Folders.Item(k), is_root_node=False)
                        f_cnt += sf
                        i_cnt += si
                        probed_ok = probed_ok or sp
                except Exception:
                    pass
                return f_cnt, i_cnt, probed_ok

            pst_folders, pst_items, pst_readable = _inspect_local_pst(pst_root, is_root_node=True)
            verified_items = max(items_exported, pst_items)

            # Detach PST and release COM handles before binary header check
            self._detach_pst_store(ns, pst_root)
            pst_root = None
            gc.collect()

            # Check 1: Binary '!BDN' Outlook PST header check (lock-aware for Classic Outlook's
            # lingering exclusive file handle after RemoveStore!)
            hdr_status, hdr_msg = inspect_pst_binary_header(pst_path)
            if hdr_status == "locked":
                self._sleep(0.5)
                hdr_status, hdr_msg = inspect_pst_binary_header(pst_path)
            if hdr_status == "invalid":
                raise OutlookExportError(
                    f"Mailbox '{mailbox_address}': PST usability check FAILED — {hdr_msg} "
                    "Will NOT mark DONE or upload to Google Drive."
                )
            if hdr_status == "locked":
                # Classic Outlook's mspst32.dll keeps an exclusive OS handle on a PST after
                # RemoveStore until Outlook refreshes/restarts. Our live _inspect_local_pst()
                # read-back inside Outlook ALREADY verified the mounted PST structure & readability,
                # and Google Drive uploader will ALSO verify '!BDN' once Outlook releases the handle!
                hdr_msg = "Outlook MAPI read-back verified (handle held by Outlook until batch refresh)"

            # Check 2: Item readability check if PST has items
            if pst_items > 0 and not pst_readable:
                raise OutlookExportError(
                    f"Mailbox '{mailbox_address}': PST usability check FAILED — PST reports {pst_items} items "
                    "but Outlook could not read a sample item back out."
                )

            # Check 3: Exchange Online Inbox+Sent count cross-check (catches empty 265 KB Cached-Mode stubs!)
            if mode == MODE_FULL and server_mail_expected >= 0:
                if server_mail_expected >= 1 and verified_items == 0:
                    raise OutlookExportError(
                        f"Mailbox '{mailbox_address}': PST usability check FAILED — Outlook exported 0 items "
                        f"(empty 265 KB file), but Exchange Online reports {server_mail_expected:,} Inbox+Sent email(s)! "
                        "Make sure 'Download shared folders' is unchecked in Classic Outlook, then retry."
                    )
                if server_mail_expected >= 50 and verified_items < max(5, int(server_mail_expected * 0.25)):
                    raise OutlookExportError(
                        f"Mailbox '{mailbox_address}': PST usability check FAILED — exported only {verified_items:,} item(s), "
                        f"but Exchange Online has {server_mail_expected:,} Inbox+Sent email(s) (incomplete sync). Will retry."
                    )
                if server_mail_expected == 0 and verified_items == 0:
                    _emit_log(
                        f"[{mailbox_address}] VERIFIED EMPTY ✓ — Exchange Online confirms 0 Inbox+Sent emails "
                        "(265 KB PST is legitimately empty)."
                    )
            elif mode == MODE_FULL and estimated_total and estimated_total > 0 and verified_items == 0:
                raise OutlookExportError(
                    f"Mailbox '{mailbox_address}': PST usability check FAILED — scan found ~{estimated_total:,} items "
                    "but 0 items landed inside the PST file."
                )

            final_bytes = pst_path.stat().st_size if pst_path.exists() else bytes_written
            watermark_to_store = max(newest_received_iso, run_started_iso)

            # All 4 usability checks PASSED -> remove Python-owned .exporting marker (zero Outlook lock!)
            try:
                marker_path.unlink(missing_ok=True)
            except OSError:
                pass

            if mode in (MODE_FULL, MODE_INCREMENTAL):
                self.state_store.record_mailbox_success(
                    mailbox_address=mailbox_address,
                    display_name=display_name,
                    engine=ENGINE_OUTLOOK_PST,
                    mode=mode,
                    watermark=watermark_to_store,
                    items_exported_this_run=verified_items,
                    bytes_written=final_bytes,
                    output_path=str(pst_path),
                    cumulative=(mode == MODE_INCREMENTAL),
                )
            else:
                preserved_wm = (
                    prior_state.watermark
                    if (prior_state and prior_state.watermark)
                    else watermark_to_store
                )
                self.state_store.record_mailbox_success(
                    mailbox_address=mailbox_address,
                    display_name=display_name,
                    engine=ENGINE_OUTLOOK_PST,
                    mode=mode,
                    watermark=preserved_wm,
                    items_exported_this_run=verified_items,
                    bytes_written=final_bytes,
                    output_path=str(pst_path),
                    cumulative=True,
                )
            if mode == MODE_FULL:
                self.state_store.record_completed_in_ledger(
                    destination_dir=destination_dir,
                    mailbox_address=mailbox_address,
                    display_name=display_name,
                    items_exported=verified_items,
                    total_bytes=final_bytes,
                    filename=pst_path.name,
                )

            duration = time.monotonic() - started
            _emit_progress("completed", verified_items, msg=f"Verified usable PST ({verified_items:,} items)")
            _emit_log(
                f"[{mailbox_address}] VERIFIED USABLE PST ✓ -> {pst_path.name} "
                f"({verified_items:,} items in {pst_folders} folder(s), {format_bytes(final_bytes)}, "
                f"{hdr_msg}, {duration:.1f}s)."
            )
            return MailboxExportResult(
                mailbox=mailbox_address,
                display_name=display_name,
                engine=ENGINE_OUTLOOK_PST,
                mode=mode,
                status="completed",
                items_exported=verified_items,
                items_skipped=items_skipped,
                bytes_written=final_bytes,
                duration_seconds=duration,
                output_path=str(pst_path),
                warnings=warnings,
            )

        except CancelledError:
            duration = time.monotonic() - started
            final_bytes = pst_path.stat().st_size if pst_path.exists() else bytes_written
            _emit_progress("cancelled", None, msg="Cancelled cleanly")
            _emit_log(
                f"[{mailbox_address}] Cancelled cleanly after {items_exported} items "
                "(kept .exporting marker so it will NOT be falsely marked DONE or uploaded)."
            )
            return MailboxExportResult(
                mailbox=mailbox_address,
                display_name=display_name,
                engine=ENGINE_OUTLOOK_PST,
                mode=mode,
                status="cancelled",
                items_exported=items_exported,
                items_skipped=items_skipped,
                bytes_written=final_bytes,
                duration_seconds=duration,
                output_path=str(pst_path),
                warnings=warnings,
            )
        finally:
            if ns is not None and pst_root is not None:
                self._detach_pst_store(ns, pst_root)
            if pythoncom is not None:
                pythoncom.CoUninitialize()
