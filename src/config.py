"""Configuration, constants, path helpers, and secret-redacting logging."""

from __future__ import annotations

import json
import logging
import os
import re
import sys
from dataclasses import asdict, dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Optional

APP_NAME = "M365 Mailbox PST Downloader"
APP_SLUG = "M365-PST-Downloader"
APP_VERSION = "2.3.0"

# Default tenant and public-client configuration (NO client secret ever used)
# "organizations" works with any Microsoft 365 work/school tenant; replace with
# your specific tenant domain (e.g. contoso.onmicrosoft.com) or GUID in Settings.
DEFAULT_TENANT = "organizations"
# Microsoft Graph Command Line Tools well-known public client ID (supports
# http://localhost interactive browser + passkey/MFA). Operators can replace
# this with their own Entra ID Public Client App Registration ID in Settings.
DEFAULT_CLIENT_ID = "14d82eec-204b-4c2f-b7e8-296a70dab67e"

AUTHORITY_BASE = "https://login.microsoftonline.com"
GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"

# Strict network allowlist (Section 9: no telemetry, Microsoft endpoints only)
ALLOWED_HOSTS = frozenset(
    {
        "login.microsoftonline.com",
        "graph.microsoft.com",
        "login.live.com",
        "sts.windows.net",
    }
)

# Microsoft Graph delegated scopes (Section 4.1)
CORE_GRAPH_SCOPES = [
    "User.Read",
    "Mail.Read",
    "MailboxSettings.Read",
]

EXTENDED_GRAPH_SCOPES = [
    "User.Read",
    "Mail.Read",
    "MailboxSettings.Read",
    "Mail.Read.Shared",
    "User.ReadBasic.All",
]

# Export engine identifiers
ENGINE_OUTLOOK_PST = "outlook_pst"
ENGINE_GRAPH_EML = "graph_eml"

ENGINE_LABELS = {
    ENGINE_OUTLOOK_PST: "PST via Outlook (real .pst)",
    ENGINE_GRAPH_EML: "Message files via Graph (.eml)",
}

# Export mode identifiers
MODE_FULL = "full"
MODE_RECENT = "recent"
MODE_INCREMENTAL = "incremental"

# Job engine defaults (Section 4.3 & Section 5)
DEFAULT_CONCURRENT_MAILBOXES = 3
MIN_CONCURRENT_MAILBOXES = 1
MAX_CONCURRENT_MAILBOXES = 10

DEFAULT_PAGE_SIZE = 100
MIN_PAGE_SIZE = 25
MAX_PAGE_SIZE = 999

DEFAULT_RETRY_COUNT = 5
MIN_RETRY_COUNT = 1
MAX_RETRY_COUNT = 10

# Batch download size cap (GB) — optional safety guard alongside 100-account checkpoint
DEFAULT_BATCH_LIMIT_GB = 600.0
MIN_BATCH_LIMIT_GB = 0.0   # 0 = unlimited
MAX_BATCH_LIMIT_GB = 50000.0

# v2.0.0 Wave Pipeline defaults: delegate N accounts -> download those N -> stop every M accounts to cut files
DEFAULT_DELEGATE_BATCH_SIZE = 10
MIN_DELEGATE_BATCH_SIZE = 1
MAX_DELEGATE_BATCH_SIZE = 50

DEFAULT_CHECKPOINT_ACCOUNTS = 0
MIN_CHECKPOINT_ACCOUNTS = 0      # 0 = unlimited (no pause)
MAX_CHECKPOINT_ACCOUNTS = 10000

DEFAULT_DELEGATION_SETTLE_SECONDS = 8
MIN_DELEGATION_SETTLE_SECONDS = 0
MAX_DELEGATION_SETTLE_SECONDS = 180

# Retry modes for failed mailboxes
RETRY_MODE_AUTO = "auto"
RETRY_MODE_MANUAL = "manual"
DEFAULT_AUTO_RETRY_PASSES = 2

# Minimum byte size for a valid PST file (32 KB) vs an untracked disk-only PST (280 KB, above empty 265 KB Outlook block)
MIN_VALID_PST_BYTES = 32 * 1024  # 32 KB
MIN_UNTRACKED_PST_BYTES = 280 * 1024  # 280 KB (empty Outlook Unicode PST is exactly 265 KB = 271,360 B)

# Default operator account for Exchange Full Access delegation (auto-detected from Classic Outlook when blank)
DEFAULT_OPERATOR_EMAIL = ""

# Unattended Server Edition defaults (optional Google Drive upload + Hourly Outlook heartbeat)
DEFAULT_GDRIVE_FOLDER_URL = ""
DEFAULT_GDRIVE_FOLDER_ID = ""
DEFAULT_STATUS_EMAIL_TO = ""
DEFAULT_STATUS_EMAIL_INTERVAL_MINUTES = 60

# Safety margin for pre-flight disk-space checks (500 MB buffer)
DISK_SAFETY_MARGIN_BYTES = 500 * 1024 * 1024
# Conservative fallback estimate per mailbox when size is unknown (250 MB)
FALLBACK_MAILBOX_ESTIMATE_BYTES = 250 * 1024 * 1024


def get_app_data_dir() -> Path:
    """Return user-writable local app data directory (no admin rights required)."""
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        base = Path(local_app_data) / APP_SLUG
    else:
        base = Path.home() / f".{APP_SLUG.lower()}"
    base.mkdir(parents=True, exist_ok=True)
    return base


def get_logs_dir(app_data_dir: Optional[Path] = None) -> Path:
    logs_dir = (app_data_dir or get_app_data_dir()) / "logs"
    logs_dir.mkdir(parents=True, exist_ok=True)
    return logs_dir


def get_cache_dir(app_data_dir: Optional[Path] = None) -> Path:
    cache_dir = (app_data_dir or get_app_data_dir()) / "cache"
    cache_dir.mkdir(parents=True, exist_ok=True)
    return cache_dir


def get_state_db_path(app_data_dir: Optional[Path] = None) -> Path:
    return (app_data_dir or get_app_data_dir()) / "state.db"


def get_config_path(app_data_dir: Optional[Path] = None) -> Path:
    return (app_data_dir or get_app_data_dir()) / "config.json"


def resource_path(relative_path: str) -> Path:
    """Resolve bundled asset path for both source and PyInstaller --onefile runs."""
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        return Path(meipass) / relative_path
    return Path(__file__).resolve().parent.parent / relative_path


@dataclass
class AppSettings:
    """Non-secret user settings persisted in config.json."""

    tenant_id: str = DEFAULT_TENANT
    client_id: str = DEFAULT_CLIENT_ID
    concurrent_mailboxes: int = DEFAULT_CONCURRENT_MAILBOXES
    page_size: int = DEFAULT_PAGE_SIZE
    retry_count: int = DEFAULT_RETRY_COUNT
    last_destination: str = ""
    default_engine: str = ENGINE_OUTLOOK_PST
    auto_fallback_to_outlook: bool = True
    request_extended_graph_scopes: bool = True
    batch_limit_gb: float = DEFAULT_BATCH_LIMIT_GB
    operator_email: str = DEFAULT_OPERATOR_EMAIL
    retry_mode: str = RETRY_MODE_AUTO          # "auto" or "manual"
    auto_retry_passes: int = DEFAULT_AUTO_RETRY_PASSES
    skip_already_done: bool = True             # Auto-skip accounts already done (DB or prev-version files)
    open_progress_window: bool = True          # Auto-open dedicated Live Progress Monitor on Start
    auto_delegate_batches: bool = True         # Delegate batch of N via operator account before exporting each batch
    delegate_batch_size: int = DEFAULT_DELEGATE_BATCH_SIZE
    checkpoint_accounts: int = DEFAULT_CHECKPOINT_ACCOUNTS
    revoke_after_batch: bool = True            # Auto-revoke completed batch so Outlook only holds <=10 automapped stores at once
    delegation_settle_seconds: int = DEFAULT_DELEGATION_SETTLE_SECONDS
    turbo_folder_copy: bool = True             # Native Folder.CopyTo() (10x-20x faster; auto-falls back per folder if needed)
    keep_server_awake: bool = True             # Prevent Windows sleep/idle & register shutdown block reason during active backup
    gdrive_upload_enabled: bool = False        # OFF by default so 100% of network, CPU & disk go to fast PST downloads (toggle on or use 'Upload Now' anytime)
    gdrive_folder_url: str = DEFAULT_GDRIVE_FOLDER_URL
    gdrive_delete_local_after_upload: bool = True  # Delete local .pst ONLY after exact size + MD5 verification on Google Drive
    status_email_enabled: bool = False         # Send hourly status heartbeat email via Outlook (enable after setting recipient)
    status_email_to: str = DEFAULT_STATUS_EMAIL_TO
    status_email_interval_minutes: int = DEFAULT_STATUS_EMAIL_INTERVAL_MINUTES
    auto_sanitize: bool = True                 # Auto-clean invalid stubs/probes/temp/orphaned PSTs & excess DONE Exchange stores
    sync_online_gdrive_records: bool = True    # Read-only check of Google Drive folder before export to skip already-uploaded accounts
    sort_smallest_first: bool = True           # Order all pending accounts globally from smallest mailbox to biggest mailbox
    resource_boost_enabled: bool = True        # Boost Outlook priority, disable Win11 EcoQoS throttling, pace rclone bandwidth
    high_power_mode: bool = True               # Workstation high-power mode (HIGH priority + High Performance power plan + 2.8 GB Outlook RAM ceiling)
    gdrive_bwlimit_during_export: str = "15M"  # Polite rclone bandwidth cap while Outlook downloads (lifts to unlimited when idle/draining)
    outlook_recycle_ram_mb: float = 2800.0     # Cleanly recycle Classic Outlook between exports if RAM exceeds threshold
    min_free_disk_gb: float = 15.0             # Pause new exports while Google Drive frees disk space if destination drops below floor

    def clamp(self) -> "AppSettings":
        """Ensure numeric settings stay within safe bounds."""
        self.concurrent_mailboxes = max(
            MIN_CONCURRENT_MAILBOXES,
            min(MAX_CONCURRENT_MAILBOXES, int(self.concurrent_mailboxes)),
        )
        self.page_size = max(MIN_PAGE_SIZE, min(MAX_PAGE_SIZE, int(self.page_size)))
        self.retry_count = max(
            MIN_RETRY_COUNT, min(MAX_RETRY_COUNT, int(self.retry_count))
        )
        try:
            self.batch_limit_gb = max(
                MIN_BATCH_LIMIT_GB, min(MAX_BATCH_LIMIT_GB, float(self.batch_limit_gb))
            )
        except (TypeError, ValueError):
            self.batch_limit_gb = DEFAULT_BATCH_LIMIT_GB
        if self.retry_mode not in (RETRY_MODE_AUTO, RETRY_MODE_MANUAL):
            self.retry_mode = RETRY_MODE_AUTO
        self.auto_retry_passes = max(1, min(5, int(self.auto_retry_passes)))
        self.delegate_batch_size = max(
            MIN_DELEGATE_BATCH_SIZE,
            min(MAX_DELEGATE_BATCH_SIZE, int(self.delegate_batch_size)),
        )
        self.checkpoint_accounts = max(
            MIN_CHECKPOINT_ACCOUNTS,
            min(MAX_CHECKPOINT_ACCOUNTS, int(self.checkpoint_accounts)),
        )
        self.delegation_settle_seconds = max(
            MIN_DELEGATION_SETTLE_SECONDS,
            min(MAX_DELEGATION_SETTLE_SECONDS, int(self.delegation_settle_seconds)),
        )
        self.operator_email = (self.operator_email or DEFAULT_OPERATOR_EMAIL).strip()
        if self.default_engine not in (ENGINE_OUTLOOK_PST, ENGINE_GRAPH_EML):
            self.default_engine = ENGINE_OUTLOOK_PST
        self.tenant_id = (self.tenant_id or DEFAULT_TENANT).strip()
        self.client_id = (self.client_id or DEFAULT_CLIENT_ID).strip()
        self.gdrive_folder_url = (self.gdrive_folder_url or DEFAULT_GDRIVE_FOLDER_URL).strip()
        self.status_email_to = (self.status_email_to or DEFAULT_STATUS_EMAIL_TO).strip()
        try:
            self.status_email_interval_minutes = max(
                5, min(1440, int(self.status_email_interval_minutes))
            )
        except (TypeError, ValueError):
            self.status_email_interval_minutes = DEFAULT_STATUS_EMAIL_INTERVAL_MINUTES
        self.gdrive_bwlimit_during_export = (self.gdrive_bwlimit_during_export or "15M").strip()
        try:
            self.outlook_recycle_ram_mb = max(512.0, min(16384.0, float(self.outlook_recycle_ram_mb)))
        except (TypeError, ValueError):
            self.outlook_recycle_ram_mb = 1800.0
        try:
            self.min_free_disk_gb = max(2.0, min(500.0, float(self.min_free_disk_gb)))
        except (TypeError, ValueError):
            self.min_free_disk_gb = 15.0
        return self

    @classmethod
    def load(cls, config_path: Optional[Path] = None) -> "AppSettings":
        path = config_path or get_config_path()
        if not path.exists():
            return cls().clamp()
        try:
            raw = json.loads(path.read_text(encoding="utf-8"))
            if not isinstance(raw, dict):
                return cls().clamp()
            known = {f.name for f in cls.__dataclass_fields__.values()}
            filtered = {k: v for k, v in raw.items() if k in known}
            return cls(**filtered).clamp()
        except Exception:
            return cls().clamp()

    def save(self, config_path: Optional[Path] = None) -> Path:
        self.clamp()
        path = config_path or get_config_path()
        path.parent.mkdir(parents=True, exist_ok=True)
        # Never allow any credential-like key in config.json
        data = asdict(self)
        tmp = path.with_suffix(".tmp")
        tmp.write_text(json.dumps(data, indent=2), encoding="utf-8")
        tmp.replace(path)
        return path


# Patterns that must NEVER appear in any log file or GUI pane (Section 3.2 & 9)
_SECRET_PATTERNS = [
    (re.compile(r"(Bearer\s+)[A-Za-z0-9\-._~+/]+=*", re.IGNORECASE), r"\1[REDACTED]"),
    (
        re.compile(
            r"\beyJ[A-Za-z0-9_\-]{10,}\.[A-Za-z0-9_\-]{10,}\.[A-Za-z0-9_\-]{10,}\b"
        ),
        "[REDACTED_JWT]",
    ),
    (
        re.compile(
            r'(["\']?(?:access_token|refresh_token|id_token|client_secret|password|secret)["\']?\s*[:=]\s*["\']?)[^"\'\s,}]+',
            re.IGNORECASE,
        ),
        r"\1[REDACTED]",
    ),
]


def redact_secrets(text: str) -> str:
    """Scrub any token, JWT, Authorization header, or secret from log strings."""
    if not text:
        return text
    cleaned = text
    for pattern, replacement in _SECRET_PATTERNS:
        cleaned = pattern.sub(replacement, cleaned)
    return cleaned


class SecretRedactingFilter(logging.Filter):
    """Logging filter that guarantees no credential or token values are logged."""

    def filter(self, record: logging.LogRecord) -> bool:
        try:
            rendered = record.getMessage()
            sanitized = redact_secrets(rendered)
            if sanitized != rendered:
                record.msg = sanitized
                record.args = ()
            if record.exc_text:
                record.exc_text = redact_secrets(record.exc_text)
        except Exception:
            pass
        return True


def configure_logging(app_data_dir: Optional[Path] = None) -> Path:
    """Configure application file logging with secret redaction."""
    logs_dir = get_logs_dir(app_data_dir)
    stamp = datetime.now(timezone.utc).strftime("%Y%m%d")
    log_path = logs_dir / f"app_{stamp}.log"

    root = logging.getLogger("m365_pst")
    root.setLevel(logging.INFO)
    root.propagate = False

    # Avoid duplicate handlers if called more than once
    if not any(isinstance(h, logging.FileHandler) for h in root.handlers):
        handler = logging.FileHandler(log_path, encoding="utf-8")
        handler.setLevel(logging.DEBUG)
        handler.setFormatter(
            logging.Formatter(
                "%(asctime)s [%(levelname)s] [%(name)s] %(message)s",
                datefmt="%Y-%m-%d %H:%M:%S",
            )
        )
        handler.addFilter(SecretRedactingFilter())
        root.addHandler(handler)

    return log_path


_INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def sanitize_filename(name: str, max_len: int = 120) -> str:
    """Convert an arbitrary string (email, folder, subject) into a safe Windows name."""
    cleaned = _INVALID_FILENAME_CHARS.sub("_", (name or "").strip())
    cleaned = cleaned.rstrip(" .")
    if not cleaned:
        cleaned = "item"
    # Guard Windows reserved device names
    reserved = {
        "CON", "PRN", "AUX", "NUL",
        *(f"COM{i}" for i in range(1, 10)),
        *(f"LPT{i}" for i in range(1, 10)),
    }
    if cleaned.upper() in reserved:
        cleaned = f"_{cleaned}"
    if len(cleaned) > max_len:
        cleaned = cleaned[:max_len].rstrip(" .")
    return cleaned


def build_pst_filename(
    mailbox_address: str,
    date_from: Optional[datetime] = None,
    date_to: Optional[datetime] = None,
) -> str:
    """Build deterministic .pst filename matching Sections 4.1 & 6."""
    safe_addr = sanitize_filename(mailbox_address)
    if date_from and date_to:
        start_s = date_from.strftime("%Y-%m-%d")
        end_s = date_to.strftime("%Y-%m-%d")
        return f"{safe_addr}_{start_s}_to_{end_s}.pst"
    if date_from:
        start_s = date_from.strftime("%Y-%m-%d")
        end_s = datetime.now(timezone.utc).strftime("%Y-%m-%d")
        return f"{safe_addr}_{start_s}_to_{end_s}.pst"
    return f"{safe_addr}.pst"


def build_eml_folder_name(
    mailbox_address: str,
    date_from: Optional[datetime] = None,
    date_to: Optional[datetime] = None,
) -> str:
    """Build clearly labelled .eml folder name (Section 4.1 & 6: never labelled as .pst)."""
    safe_addr = sanitize_filename(mailbox_address)
    if date_from and date_to:
        start_s = date_from.strftime("%Y-%m-%d")
        end_s = date_to.strftime("%Y-%m-%d")
        return f"{safe_addr}_{start_s}_to_{end_s} - messages (EML, not PST)"
    if date_from:
        start_s = date_from.strftime("%Y-%m-%d")
        end_s = datetime.now(timezone.utc).strftime("%Y-%m-%d")
        return f"{safe_addr}_{start_s}_to_{end_s} - messages (EML, not PST)"
    return f"{safe_addr} - messages (EML, not PST)"


def format_bytes(num_bytes: float) -> str:
    """Human-readable byte formatter."""
    value = float(max(0, num_bytes))
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if value < 1024.0 or unit == "TB":
            if unit == "B":
                return f"{int(value)} B"
            return f"{value:.1f} {unit}"
        value /= 1024.0
    return f"{value:.1f} TB"


def format_duration(seconds: float) -> str:
    """Human-readable duration formatter."""
    secs = max(0, int(round(seconds)))
    hours, rem = divmod(secs, 3600)
    minutes, secs = divmod(rem, 60)
    if hours > 0:
        return f"{hours}h {minutes:02d}m {secs:02d}s"
    if minutes > 0:
        return f"{minutes}m {secs:02d}s"
    return f"{secs}s"
