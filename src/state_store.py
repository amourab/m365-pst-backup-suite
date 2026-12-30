"""Local SQLite state store for incremental exports, deduplication, and run history.

Section 4.4 requirements:
- Local SQLite database in the app's data folder.
- One row per mailbox: last successful run, watermark used, items exported, last error.
- Survives app restarts and is human-inspectable.
- Zero credentials or tokens stored in the database.
"""

from __future__ import annotations

import json
import re
import sqlite3
import threading
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Callable, Iterable, Optional

from src.config import (
    ENGINE_GRAPH_EML,
    ENGINE_OUTLOOK_PST,
    MIN_UNTRACKED_PST_BYTES,
    MIN_VALID_PST_BYTES,
    MODE_FULL,
    format_bytes,
    get_state_db_path,
    redact_secrets,
)


COMPLETED_LEDGER_FILENAME = "_completed_accounts.json"
QUARANTINE_DIR_NAME = "_quarantine_invalid"


@dataclass
class SanitizationReport:
    """Summary of automatic destination, temp, and Outlook sanitization actions."""

    probes_removed: int = 0
    markers_cleaned: int = 0
    rescued_inprogress: int = 0
    quarantined_invalid: int = 0
    reset_to_pending: int = 0
    temp_dirs_cleaned: int = 0
    temp_bytes_freed: int = 0
    outlook_psts_detached: int = 0
    done_stores_revoked: int = 0
    foreign_files_found: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)

    @property
    def total_actions(self) -> int:
        return (
            self.probes_removed
            + self.markers_cleaned
            + self.rescued_inprogress
            + self.quarantined_invalid
            + self.temp_dirs_cleaned
            + self.outlook_psts_detached
            + self.done_stores_revoked
        )

    def format_summary(self) -> str:
        parts: list[str] = []
        if self.probes_removed:
            parts.append(f"{self.probes_removed} probe file(s) removed")
        if self.markers_cleaned:
            parts.append(f"{self.markers_cleaned} stale .exporting marker(s) cleaned")
        if self.rescued_inprogress:
            parts.append(f"{self.rescued_inprogress} completed .inprogress PST(s) rescued")
        if self.quarantined_invalid:
            parts.append(f"{self.quarantined_invalid} empty/corrupt PST(s) quarantined")
        if self.reset_to_pending:
            parts.append(f"{self.reset_to_pending} account(s) reset for clean re-download")
        if self.temp_dirs_cleaned:
            parts.append(
                f"{self.temp_dirs_cleaned} stale temp item(s) cleared ({format_bytes(self.temp_bytes_freed)})"
            )
        if self.outlook_psts_detached:
            parts.append(f"{self.outlook_psts_detached} orphaned Outlook PST mount(s) detached")
        if self.done_stores_revoked:
            parts.append(f"{self.done_stores_revoked} already-DONE Exchange store(s) revoked")
        if not parts:
            return "Workspace already clean — no invalid stubs, stale probes, or orphaned handles found."
        return "; ".join(parts) + "."


@dataclass
class MailboxState:
    """Persisted state for a single mailbox."""

    mailbox_address: str
    display_name: str = ""
    last_successful_run: Optional[str] = None
    last_engine: Optional[str] = None
    last_mode: Optional[str] = None
    watermark: Optional[str] = None
    delta_links: dict[str, str] | None = None
    items_exported: int = 0
    last_run_items: int = 0
    total_bytes: int = 0
    last_output_path: Optional[str] = None
    last_error: Optional[str] = None
    updated_at: Optional[str] = None
    batch_status: str = "pending"  # done, pending, failed
    gdrive_uploaded: bool = False
    gdrive_uploaded_at: Optional[str] = None

    @property
    def status_tag(self) -> str:
        """Normalized status bucket for UI badges and filtering: done, pending, failed."""
        if self.batch_status in ("done", "pending", "failed"):
            if self.batch_status == "done" and self.last_successful_run:
                return "done"
            if self.batch_status == "failed" and self.last_error:
                return "failed"
        if self.last_successful_run:
            return "done"
        if self.last_error:
            return "failed"
        return "pending"

    def summary_label(self) -> str:
        """Short human-readable status for the GUI mailbox table."""
        tag = self.status_tag
        if tag == "done" and self.last_successful_run:
            short_date = self.last_successful_run[:10]
            sz = format_bytes(self.total_bytes) if self.total_bytes > 0 else "0 B"
            cloud_tag = " [GDrive ✓]" if self.gdrive_uploaded else ""
            if self.items_exported > 0:
                return f"DONE{cloud_tag} • {short_date} ({self.items_exported:,} items, {sz})"
            return f"DONE{cloud_tag} • {short_date} ({sz})"
        if tag == "failed":
            return "FAILED — retry needed"
        if self.last_successful_run:
            return f"PENDING (last: {self.last_successful_run[:10]})"
        return "PENDING (never exported)"


class StateStore:
    """Thread-safe SQLite state database for incremental tracking and resume."""

    def __init__(self, db_path: Optional[Path] = None) -> None:
        self.db_path = db_path or get_state_db_path()
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._lock = threading.RLock()
        self._init_schema()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path), timeout=30.0)
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA journal_mode=WAL;")
        conn.execute("PRAGMA synchronous=NORMAL;")
        conn.execute("PRAGMA foreign_keys=ON;")
        return conn

    def _init_schema(self) -> None:
        with self._lock:
            with self._connect() as conn:
                conn.executescript(
                    """
                    CREATE TABLE IF NOT EXISTS mailboxes (
                        mailbox_address     TEXT PRIMARY KEY,
                        display_name        TEXT DEFAULT '',
                        last_successful_run TEXT,
                        last_engine         TEXT,
                        last_mode           TEXT,
                        watermark           TEXT,
                        delta_links_json    TEXT DEFAULT '{}',
                        items_exported      INTEGER DEFAULT 0,
                        last_run_items      INTEGER DEFAULT 0,
                        total_bytes         INTEGER DEFAULT 0,
                        last_output_path    TEXT,
                        last_error          TEXT,
                        updated_at          TEXT,
                        batch_status        TEXT DEFAULT 'pending',
                        gdrive_uploaded     INTEGER DEFAULT 0,
                        gdrive_uploaded_at  TEXT
                    );

                    CREATE TABLE IF NOT EXISTS exported_messages (
                        mailbox_address     TEXT NOT NULL,
                        internet_message_id TEXT NOT NULL,
                        graph_message_id    TEXT,
                        folder_path         TEXT,
                        received_at         TEXT,
                        exported_at         TEXT NOT NULL,
                        PRIMARY KEY (mailbox_address, internet_message_id)
                    );

                    CREATE INDEX IF NOT EXISTS idx_exported_messages_mailbox
                        ON exported_messages (mailbox_address);

                    CREATE TABLE IF NOT EXISTS export_runs (
                        run_id              TEXT PRIMARY KEY,
                        started_at          TEXT NOT NULL,
                        finished_at         TEXT,
                        mode                TEXT NOT NULL,
                        engine              TEXT NOT NULL,
                        destination         TEXT NOT NULL,
                        mailboxes_total     INTEGER DEFAULT 0,
                        mailboxes_succeeded INTEGER DEFAULT 0,
                        mailboxes_failed    INTEGER DEFAULT 0,
                        total_items         INTEGER DEFAULT 0,
                        total_bytes         INTEGER DEFAULT 0,
                        status              TEXT NOT NULL
                    );

                    CREATE TABLE IF NOT EXISTS directory_cache (
                        mailbox_address     TEXT PRIMARY KEY,
                        display_name        TEXT DEFAULT '',
                        source              TEXT DEFAULT '',
                        updated_at          TEXT
                    );
                    """
                )
                # Lightweight schema migration for existing v1.0.x databases
                cols = {
                    row["name"]
                    for row in conn.execute("PRAGMA table_info(mailboxes)").fetchall()
                }
                if "batch_status" not in cols:
                    conn.execute(
                        "ALTER TABLE mailboxes ADD COLUMN batch_status TEXT DEFAULT 'pending'"
                    )
                    conn.execute(
                        """
                        UPDATE mailboxes
                        SET batch_status = CASE
                            WHEN last_successful_run IS NOT NULL THEN 'done'
                            WHEN last_error IS NOT NULL THEN 'failed'
                            ELSE 'pending'
                        END
                        """
                    )
                if "gdrive_uploaded" not in cols:
                    conn.execute(
                        "ALTER TABLE mailboxes ADD COLUMN gdrive_uploaded INTEGER DEFAULT 0"
                    )
                if "gdrive_uploaded_at" not in cols:
                    conn.execute(
                        "ALTER TABLE mailboxes ADD COLUMN gdrive_uploaded_at TEXT"
                    )
                dir_cols = {
                    row["name"]
                    for row in conn.execute("PRAGMA table_info(directory_cache)").fetchall()
                }
                if "size_bytes" not in dir_cols:
                    conn.execute(
                        "ALTER TABLE directory_cache ADD COLUMN size_bytes INTEGER DEFAULT -1"
                    )
                if "item_count" not in dir_cols:
                    conn.execute(
                        "ALTER TABLE directory_cache ADD COLUMN item_count INTEGER DEFAULT -1"
                    )

    @staticmethod
    def _now_iso() -> str:
        return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    @staticmethod
    def _row_to_state(row: sqlite3.Row) -> MailboxState:
        raw_delta = row["delta_links_json"] or "{}"
        try:
            delta_links = json.loads(raw_delta)
            if not isinstance(delta_links, dict):
                delta_links = {}
        except Exception:
            delta_links = {}

        return MailboxState(
            mailbox_address=row["mailbox_address"],
            display_name=row["display_name"] or "",
            last_successful_run=row["last_successful_run"],
            last_engine=row["last_engine"],
            last_mode=row["last_mode"],
            watermark=row["watermark"],
            delta_links=delta_links,
            items_exported=int(row["items_exported"] or 0),
            last_run_items=int(row["last_run_items"] or 0),
            total_bytes=int(row["total_bytes"] or 0),
            last_output_path=row["last_output_path"],
            last_error=row["last_error"],
            updated_at=row["updated_at"],
            batch_status=(row["batch_status"] if "batch_status" in row.keys() and row["batch_status"] else ("done" if row["last_successful_run"] else ("failed" if row["last_error"] else "pending"))),
            gdrive_uploaded=bool(row["gdrive_uploaded"]) if "gdrive_uploaded" in row.keys() else False,
            gdrive_uploaded_at=(row["gdrive_uploaded_at"] if "gdrive_uploaded_at" in row.keys() else None),
        )

    def get_mailbox_state(self, mailbox_address: str) -> Optional[MailboxState]:
        key = mailbox_address.strip().lower()
        with self._lock:
            with self._connect() as conn:
                row = conn.execute(
                    "SELECT * FROM mailboxes WHERE mailbox_address = ?", (key,)
                ).fetchone()
                return self._row_to_state(row) if row else None

    def get_all_mailbox_states(self) -> dict[str, MailboxState]:
        with self._lock:
            with self._connect() as conn:
                rows = conn.execute("SELECT * FROM mailboxes").fetchall()
                return {row["mailbox_address"]: self._row_to_state(row) for row in rows}

    def record_mailbox_success(
        self,
        mailbox_address: str,
        display_name: str,
        engine: str,
        mode: str,
        watermark: str,
        items_exported_this_run: int,
        bytes_written: int,
        output_path: str,
        delta_links: Optional[dict[str, str]] = None,
        cumulative: bool = True,
    ) -> MailboxState:
        """Persist a completed mailbox export (clears last_error and advances watermark)."""
        key = mailbox_address.strip().lower()
        now = self._now_iso()
        with self._lock:
            with self._connect() as conn:
                existing = conn.execute(
                    "SELECT items_exported, total_bytes, delta_links_json FROM mailboxes WHERE mailbox_address = ?",
                    (key,),
                ).fetchone()
                prev_items = int(existing["items_exported"] or 0) if existing else 0
                prev_bytes = int(existing["total_bytes"] or 0) if existing else 0
                prev_delta = {}
                if existing and existing["delta_links_json"]:
                    try:
                        prev_delta = json.loads(existing["delta_links_json"])
                    except Exception:
                        prev_delta = {}

                merged_delta = dict(prev_delta)
                if delta_links:
                    merged_delta.update(delta_links)

                new_total_items = (
                    prev_items + items_exported_this_run
                    if cumulative and existing
                    else items_exported_this_run
                )
                new_total_bytes = (
                    prev_bytes + bytes_written
                    if cumulative and existing
                    else bytes_written
                )

                conn.execute(
                    """
                    INSERT INTO mailboxes (
                        mailbox_address, display_name, last_successful_run, last_engine,
                        last_mode, watermark, delta_links_json, items_exported,
                        last_run_items, total_bytes, last_output_path, last_error,
                        updated_at, batch_status
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, NULL, ?, 'done')
                    ON CONFLICT(mailbox_address) DO UPDATE SET
                        display_name = COALESCE(NULLIF(excluded.display_name, ''), mailboxes.display_name),
                        last_successful_run = excluded.last_successful_run,
                        last_engine = excluded.last_engine,
                        last_mode = excluded.last_mode,
                        watermark = excluded.watermark,
                        delta_links_json = excluded.delta_links_json,
                        items_exported = excluded.items_exported,
                        last_run_items = excluded.last_run_items,
                        total_bytes = excluded.total_bytes,
                        last_output_path = excluded.last_output_path,
                        last_error = NULL,
                        updated_at = excluded.updated_at,
                        batch_status = 'done'
                    """,
                    (
                        key,
                        display_name,
                        now,
                        engine,
                        mode,
                        watermark,
                        json.dumps(merged_delta),
                        new_total_items,
                        items_exported_this_run,
                        new_total_bytes,
                        output_path,
                        now,
                    ),
                )
                row = conn.execute(
                    "SELECT * FROM mailboxes WHERE mailbox_address = ?", (key,)
                ).fetchone()
                return self._row_to_state(row)

    def record_mailbox_error(
        self,
        mailbox_address: str,
        error_message: str,
        display_name: str = "",
    ) -> None:
        """Record a mailbox failure without overwriting its previous good watermark."""
        key = mailbox_address.strip().lower()
        now = self._now_iso()
        safe_error = redact_secrets(error_message)
        with self._lock:
            with self._connect() as conn:
                conn.execute(
                    """
                    INSERT INTO mailboxes (
                        mailbox_address, display_name, last_error, updated_at, batch_status
                    ) VALUES (?, ?, ?, ?, 'failed')
                    ON CONFLICT(mailbox_address) DO UPDATE SET
                        display_name = COALESCE(NULLIF(excluded.display_name, ''), mailboxes.display_name),
                        last_error = excluded.last_error,
                        updated_at = excluded.updated_at,
                        batch_status = 'failed'
                    """,
                    (key, display_name, safe_error, now),
                )

    def record_mailbox_pending(
        self,
        mailbox_address: str,
        display_name: str = "",
        reason: str = "",
    ) -> None:
        """Mark a mailbox explicitly as PENDING (e.g. deferred when 600 GB batch cap hit)."""
        key = mailbox_address.strip().lower()
        now = self._now_iso()
        with self._lock:
            with self._connect() as conn:
                conn.execute(
                    """
                    INSERT INTO mailboxes (
                        mailbox_address, display_name, updated_at, batch_status
                    ) VALUES (?, ?, ?, 'pending')
                    ON CONFLICT(mailbox_address) DO UPDATE SET
                        display_name = COALESCE(NULLIF(excluded.display_name, ''), mailboxes.display_name),
                        updated_at = excluded.updated_at,
                        batch_status = CASE
                            WHEN mailboxes.batch_status = 'done' THEN 'done'
                            ELSE 'pending'
                        END
                    """,
                    (key, display_name, now),
                )

    def record_mailbox_uploaded(
        self,
        mailbox_address: str,
        destination_dir: Optional[Path] = None,
        filename: str = "",
        local_deleted: bool = False,
    ) -> None:
        """Mark a completed mailbox as verified-uploaded to Google Drive in SQLite & portable ledger."""
        key = (mailbox_address or "").strip().lower()
        if not key:
            return
        now = self._now_iso()
        with self._lock:
            with self._connect() as conn:
                conn.execute(
                    """
                    UPDATE mailboxes
                    SET gdrive_uploaded = 1, gdrive_uploaded_at = ?, updated_at = ?
                    WHERE mailbox_address = ?
                    """,
                    (now, now, key),
                )
        if destination_dir is not None:
            st = self.get_mailbox_state(key)
            self.record_completed_in_ledger(
                destination_dir=destination_dir,
                mailbox_address=key,
                display_name=(st.display_name if st else ""),
                items_exported=(st.items_exported if st else 0),
                total_bytes=(st.total_bytes if st else 0),
                filename=filename or (Path(st.last_output_path).name if (st and st.last_output_path) else f"{key}.pst"),
                uploaded_to_gdrive=True,
                local_deleted=local_deleted,
            )

    def record_completed_in_ledger(
        self,
        destination_dir: Path,
        mailbox_address: str,
        display_name: str = "",
        items_exported: int = 0,
        total_bytes: int = 0,
        filename: str = "",
        completed_at: Optional[str] = None,
        uploaded_to_gdrive: Optional[bool] = None,
        local_deleted: Optional[bool] = None,
    ) -> None:
        """Persist completed account into a portable JSON ledger inside destination_dir.

        Survives cutting/moving/deleting .pst files out of destination_dir AND moving the drive to another PC.
        """
        key = (mailbox_address or "").strip().lower()
        if not key or "@" not in key:
            return
        try:
            destination_dir.mkdir(parents=True, exist_ok=True)
            ledger_path = destination_dir / COMPLETED_LEDGER_FILENAME
            with self._lock:
                data: dict[str, dict] = {}
                if ledger_path.exists():
                    try:
                        loaded = json.loads(ledger_path.read_text(encoding="utf-8"))
                        if isinstance(loaded, dict):
                            data = loaded
                    except Exception:
                        data = {}
                prev = data.get(key) if isinstance(data.get(key), dict) else {}
                data[key] = {
                    "mailbox": key,
                    "display_name": display_name or prev.get("display_name", ""),
                    "items_exported": max(int(items_exported or 0), int(prev.get("items_exported", 0) or 0)),
                    "total_bytes": max(int(total_bytes or 0), int(prev.get("total_bytes", 0) or 0)),
                    "filename": filename or prev.get("filename", f"{key}.pst"),
                    "completed_at": completed_at or prev.get("completed_at") or self._now_iso(),
                    "uploaded_to_gdrive": bool(
                        uploaded_to_gdrive
                        if uploaded_to_gdrive is not None
                        else prev.get("uploaded_to_gdrive", False)
                    ),
                    "local_deleted": bool(
                        local_deleted
                        if local_deleted is not None
                        else prev.get("local_deleted", False)
                    ),
                }
                tmp = ledger_path.with_suffix(".tmp")
                tmp.write_text(json.dumps(data, indent=2, sort_keys=True), encoding="utf-8")
                tmp.replace(ledger_path)
        except Exception:
            pass

    def scan_destination_for_existing_backups(
        self, destination_dir: Path, recursive: bool = True
    ) -> list[tuple[str, str, int]]:
        """Detect mailboxes already exported (in destination_dir, subfolders, or portable ledger).

        Checks:
        1. Portable '_completed_accounts.json' ledger inside destination_dir (survives cutting PSTs & PC changes).
        2. Completed .pst files (> 32 KB) in destination_dir and subfolders (skips '*.inprogress.pst' & probe files).
        3. Completed '(EML, not PST)' folders with metadata.json.

        Imports any untracked completed mailbox as DONE into SQLite (and updates the portable ledger),
        and returns list of (mailbox_address, output_path, size_bytes) discovered.
        """
        if not destination_dir or not destination_dir.exists() or not destination_dir.is_dir():
            return []

        discovered: list[tuple[str, str, int]] = []
        seen_keys: set[str] = set()
        existing_states = self.get_all_mailbox_states()
        date_suffix_re = re.compile(r"_\d{4}-\d{2}-\d{2}_to_\d{4}-\d{2}-\d{2}$")
        copy_suffix_re = re.compile(r"\s*\(\d+\)$")

        # 1. Portable completed ledger(s) — survives cutting/moving PST files and switching PCs
        ledger_files: list[Path] = []
        top_ledger = destination_dir / COMPLETED_LEDGER_FILENAME
        if top_ledger.exists():
            ledger_files.append(top_ledger)
        if recursive:
            try:
                for sub_l in destination_dir.rglob(COMPLETED_LEDGER_FILENAME):
                    if sub_l != top_ledger:
                        ledger_files.append(sub_l)
            except OSError:
                pass

        for ledger_path in ledger_files:
            try:
                raw = json.loads(ledger_path.read_text(encoding="utf-8"))
                if not isinstance(raw, dict):
                    continue
                for k, info in raw.items():
                    if not isinstance(info, dict):
                        continue
                    addr = str(info.get("mailbox") or k).strip().lower()
                    if "@" not in addr:
                        continue
                    sz = int(info.get("total_bytes") or 0)
                    items_cnt = int(info.get("items_exported") or 0)
                    fname = str(info.get("filename") or f"{addr}.pst")
                    wm = str(info.get("completed_at") or self._now_iso())
                    dn = str(info.get("display_name") or "")
                    if addr not in seen_keys:
                        seen_keys.add(addr)
                        discovered.append((addr, str(ledger_path.parent / fname), sz))
                    st = existing_states.get(addr)
                    if st is None or st.status_tag != "done":
                        updated = self.record_mailbox_success(
                            mailbox_address=addr,
                            display_name=dn or (st.display_name if st else ""),
                            engine=ENGINE_OUTLOOK_PST,
                            mode=MODE_FULL,
                            watermark=wm,
                            items_exported_this_run=max(items_cnt, st.items_exported if st else 0),
                            bytes_written=max(sz, st.total_bytes if st else 0),
                            output_path=str(ledger_path.parent / fname),
                            cumulative=False,
                        )
                        existing_states[addr] = updated
            except Exception:
                continue

        # 2. Existing completed .pst files (top-level + subfolders; skip .inprogress.pst & self-test probe)
        try:
            pst_candidates = (
                list(destination_dir.rglob("*.pst"))
                if recursive
                else [p for p in destination_dir.iterdir() if p.is_file() and p.suffix.lower() == ".pst"]
            )
        except OSError:
            pst_candidates = []

        for entry in pst_candidates:
            try:
                if not entry.is_file():
                    continue
                # Never re-scan files moved into the invalid/empty quarantine folder
                if any(part.lower() == QUARANTINE_DIR_NAME for part in entry.relative_to(destination_dir).parts[:-1]):
                    continue
                name_lower = entry.name.lower()
                if name_lower.startswith("_pst_selftest"):
                    continue
                # Skip any active or crashed export still carrying a .exporting lock marker
                if (entry.parent / f"{entry.name}.exporting").exists():
                    continue

                # Auto-rescue legacy v2.1/v2.2.0 '*.inprogress.pst' files (>280 KB, valid !BDN) whose
                # SQLite record already completed cleanly before Outlook released its file handle
                if name_lower.endswith(".inprogress.pst"):
                    raw_addr = entry.name[:-len(".inprogress.pst")].strip().lower()
                    st_old = existing_states.get(raw_addr)
                    sz_old = entry.stat().st_size
                    if (
                        "@" in raw_addr
                        and sz_old >= MIN_UNTRACKED_PST_BYTES
                        and st_old is not None
                        and st_old.status_tag == "done"
                    ):
                        clean_target = entry.parent / f"{raw_addr}.pst"
                        try:
                            if not clean_target.exists():
                                entry.replace(clean_target)
                                entry = clean_target
                                name_lower = entry.name.lower()
                            else:
                                continue
                        except OSError:
                            continue
                    else:
                        continue

                size = entry.stat().st_size
                if size < MIN_VALID_PST_BYTES:
                    continue
                stem = copy_suffix_re.sub("", date_suffix_re.sub("", entry.stem).strip()).strip()
                if "@" not in stem:
                    continue
                key = stem.lower()

                st = existing_states.get(key)
                # Do NOT blindly mark a mailbox DONE if SQLite explicitly recorded it as FAILED
                # without ever completing (e.g. partial leftover from an earlier crashed run)
                if st is not None and st.status_tag == "failed" and not st.last_successful_run:
                    continue

                # Guard against Outlook's exact empty 265 KB (271,360 B) PST stub from earlier
                # failed runs when NOT verified in SQLite or _completed_accounts.json!
                is_empty_outlook_stub = (264 * 1024) <= size <= (266 * 1024)
                if is_empty_outlook_stub and (st is None or st.status_tag != "done"):
                    try:
                        with open(entry, "rb") as _fh:
                            if _fh.read(4) == b"!BDN":
                                continue
                    except OSError:
                        continue

                if key not in seen_keys:
                    seen_keys.add(key)
                    discovered.append((key, str(entry), size))

                mtime_iso = datetime.fromtimestamp(
                    entry.stat().st_mtime, tz=timezone.utc
                ).strftime("%Y-%m-%dT%H:%M:%SZ")
                if st is None or st.status_tag != "done":
                    updated = self.record_mailbox_success(
                        mailbox_address=key,
                        display_name=(st.display_name if st else ""),
                        engine=ENGINE_OUTLOOK_PST,
                        mode=MODE_FULL,
                        watermark=mtime_iso,
                        items_exported_this_run=(st.items_exported if st else 0),
                        bytes_written=size,
                        output_path=str(entry),
                        cumulative=False,
                    )
                    existing_states[key] = updated
                # Also mirror into portable ledger so cutting this .pst file later still remembers it!
                self.record_completed_in_ledger(
                    destination_dir=destination_dir,
                    mailbox_address=key,
                    display_name=(existing_states[key].display_name if key in existing_states else ""),
                    items_exported=(existing_states[key].items_exported if key in existing_states else 0),
                    total_bytes=size,
                    filename=entry.name,
                    completed_at=mtime_iso,
                )
            except Exception:
                continue

        # 3. Existing Graph .eml folders ('user@domain - messages (EML, not PST)')
        try:
            top_entries = list(destination_dir.iterdir())
        except OSError:
            top_entries = []

        for entry in top_entries:
            try:
                if entry.is_dir() and "messages (eml, not pst)" in entry.name.lower():
                    meta_file = entry / "metadata.json"
                    if not meta_file.exists():
                        continue
                    meta = json.loads(meta_file.read_text(encoding="utf-8"))
                    addr = str(meta.get("mailbox") or "").strip().lower()
                    if "@" not in addr:
                        continue
                    items_cnt = int(meta.get("items_exported") or 0)
                    total_b = int(meta.get("total_bytes") or 0)
                    if items_cnt <= 0 and total_b <= 0:
                        continue
                    if addr not in seen_keys:
                        seen_keys.add(addr)
                        discovered.append((addr, str(entry), total_b))
                    st = existing_states.get(addr)
                    if st is None or st.status_tag != "done":
                        wm = str(meta.get("watermark") or meta.get("finished_at") or self._now_iso())
                        updated = self.record_mailbox_success(
                            mailbox_address=addr,
                            display_name=str(meta.get("display_name") or ""),
                            engine=ENGINE_GRAPH_EML,
                            mode=str(meta.get("mode") or MODE_FULL),
                            watermark=wm,
                            items_exported_this_run=items_cnt,
                            bytes_written=total_b,
                            output_path=str(entry),
                            cumulative=False,
                        )
                        existing_states[addr] = updated
            except Exception:
                continue

        return discovered

    def sanitize_destination_folder(
        self,
        destination_dir: Path,
        on_log: Optional[Callable[[str], None]] = None,
        clean_temp: bool = True,
    ) -> SanitizationReport:
        """Sanitize destination_dir BEFORE a run (never destroys valid completed PSTs!).

        Actions performed safely:
        1. Deletes orphaned '.write_test_*' and '_pst_selftest*' probe files.
        2. Rescues legacy completed '*.inprogress.pst' (>= 280 KB, SQLite DONE) to clean '<email>.pst'.
        3. Moves incomplete '.exporting'-marked PSTs, empty 0-byte/truncated PSTs, corrupt non-'!BDN'
           PSTs, and unverified empty 265 KB stubs into '_quarantine_invalid/' (non-destructive) and
           resets their SQLite status to 'pending' so they re-download cleanly.
        4. Removes orphaned '.exporting' markers whose PST no longer exists.
        5. Warns (without touching) if foreign unrecognized PST files are present in destination_dir.
        6. Cleans abandoned temp staging dirs (> 2 hours old) in %TEMP%.
        """
        report = SanitizationReport()

        def _log(msg: str) -> None:
            if on_log:
                on_log(msg)

        if clean_temp:
            try:
                from src.resource_manager import clean_stale_temp_artifacts

                t_cnt, t_bytes = clean_stale_temp_artifacts()
                report.temp_dirs_cleaned = t_cnt
                report.temp_bytes_freed = t_bytes
            except Exception:
                pass

        if not destination_dir or not destination_dir.exists() or not destination_dir.is_dir():
            return report

        quarantine_dir = destination_dir / QUARANTINE_DIR_NAME
        existing_states = self.get_all_mailbox_states()
        date_suffix_re = re.compile(r"_\d{4}-\d{2}-\d{2}_to_\d{4}-\d{2}-\d{2}$")
        copy_suffix_re = re.compile(r"\s*\(\d+\)$")

        # Load portable ledger keys so verified legitimately-empty accounts are never quarantined
        ledger_keys: set[str] = set()
        ledger_path = destination_dir / COMPLETED_LEDGER_FILENAME
        if ledger_path.exists():
            try:
                raw_l = json.loads(ledger_path.read_text(encoding="utf-8"))
                if isinstance(raw_l, dict):
                    ledger_keys = {str(k).strip().lower() for k in raw_l.keys() if "@" in str(k)}
            except Exception:
                pass

        def _quarantine_file(target_file: Path, reason: str, reset_addr: str = "") -> bool:
            try:
                quarantine_dir.mkdir(parents=True, exist_ok=True)
                dest = quarantine_dir / target_file.name
                if dest.exists():
                    stamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
                    dest = quarantine_dir / f"{target_file.stem}_{stamp}{target_file.suffix}"
                target_file.replace(dest)
                report.quarantined_invalid += 1
                report.notes.append(f"Quarantined '{target_file.name}' ({reason})")
                if reset_addr and "@" in reset_addr:
                    self.reset_batch_statuses([reset_addr])
                    report.reset_to_pending += 1
                return True
            except OSError:
                # File currently locked by Outlook — leave untouched until Outlook releases handle
                return False

        try:
            entries = sorted(destination_dir.iterdir(), key=lambda p: p.name.lower())
        except OSError:
            return report

        # Pass 1: Remove stale write-test probes, self-test probes, and orphaned .exporting markers
        for entry in entries:
            if not entry.is_file():
                continue
            nl = entry.name.lower()
            if nl.startswith(".write_test_") or nl.startswith("_pst_selftest"):
                try:
                    entry.unlink()
                    report.probes_removed += 1
                except OSError:
                    pass
                continue
            if nl.endswith(".pst.exporting"):
                pst_sibling = entry.parent / entry.name[:-len(".exporting")]
                if not pst_sibling.exists():
                    try:
                        entry.unlink()
                        report.markers_cleaned += 1
                    except OSError:
                        pass
                else:
                    # Previous run crashed/failed mid-export leaving a .exporting marker on disk.
                    # SPECIAL RESCUE for v2.2.1 '[Errno 13] Permission denied' header-check bug:
                    # if the export actually finished (>= 280 KB, valid '!BDN' header) and failed ONLY
                    # on the post-detach header lock check, rescue it cleanly instead of discarding GBs!
                    raw_stem = date_suffix_re.sub("", pst_sibling.stem).strip().lower()
                    addr_hint = raw_stem if "@" in raw_stem else ""
                    st_prev = existing_states.get(addr_hint) if addr_hint else None
                    prev_err_l = (st_prev.last_error or "").lower() if st_prev else ""
                    is_v221_lock_bug = (
                        "could not inspect pst header" in prev_err_l
                        and ("permission denied" in prev_err_l or "errno 13" in prev_err_l)
                    )
                    rescued_v221 = False
                    if is_v221_lock_bug and addr_hint:
                        try:
                            sib_sz = pst_sibling.stat().st_size
                            if sib_sz >= MIN_UNTRACKED_PST_BYTES:
                                with open(pst_sibling, "rb") as _rfh:
                                    if _rfh.read(4) == b"!BDN":
                                        entry.unlink(missing_ok=True)
                                        mtime_iso = datetime.fromtimestamp(
                                            pst_sibling.stat().st_mtime, tz=timezone.utc
                                        ).strftime("%Y-%m-%dT%H:%M:%SZ")
                                        self.record_mailbox_success(
                                            mailbox_address=addr_hint,
                                            display_name=(st_prev.display_name if st_prev else ""),
                                            engine=ENGINE_OUTLOOK_PST,
                                            mode=MODE_FULL,
                                            watermark=mtime_iso,
                                            items_exported_this_run=(st_prev.items_exported if st_prev else 0),
                                            bytes_written=sib_sz,
                                            output_path=str(pst_sibling),
                                            cumulative=False,
                                        )
                                        self.record_completed_in_ledger(
                                            destination_dir=destination_dir,
                                            mailbox_address=addr_hint,
                                            display_name=(st_prev.display_name if st_prev else ""),
                                            items_exported=(st_prev.items_exported if st_prev else 0),
                                            total_bytes=sib_sz,
                                            filename=pst_sibling.name,
                                            completed_at=mtime_iso,
                                        )
                                        report.rescued_inprogress += 1
                                        report.markers_cleaned += 1
                                        report.notes.append(
                                            f"Rescued valid PST '{pst_sibling.name}' ({format_bytes(sib_sz)}) "
                                            "from v2.2.1 header-lock false error"
                                        )
                                        rescued_v221 = True
                        except OSError:
                            rescued_v221 = False
                    if not rescued_v221:
                        if _quarantine_file(pst_sibling, "incomplete .exporting leftover", reset_addr=addr_hint):
                            try:
                                entry.unlink()
                                report.markers_cleaned += 1
                            except OSError:
                                pass

        # Pass 2: Inspect remaining .pst files in top-level destination_dir
        try:
            entries = sorted(destination_dir.iterdir(), key=lambda p: p.name.lower())
        except OSError:
            entries = []

        for entry in entries:
            if not entry.is_file():
                continue
            nl = entry.name.lower()
            if not nl.endswith(".pst") or nl.startswith("_pst_selftest"):
                continue
            if (entry.parent / f"{entry.name}.exporting").exists():
                # Could not be quarantined above (still locked by Outlook) -> skip safely
                continue

            try:
                sz = entry.stat().st_size
            except OSError:
                continue

            # Legacy v2.1/v2.2.0 *.inprogress.pst files
            if nl.endswith(".inprogress.pst"):
                raw_addr = entry.name[:-len(".inprogress.pst")].strip().lower()
                st_old = existing_states.get(raw_addr)
                if (
                    "@" in raw_addr
                    and sz >= MIN_UNTRACKED_PST_BYTES
                    and st_old is not None
                    and st_old.status_tag == "done"
                ):
                    clean_target = entry.parent / f"{raw_addr}.pst"
                    try:
                        if not clean_target.exists():
                            entry.replace(clean_target)
                            report.rescued_inprogress += 1
                            report.notes.append(f"Rescued '{entry.name}' -> '{clean_target.name}'")
                    except OSError:
                        pass
                elif sz <= (266 * 1024):
                    _quarantine_file(
                        entry,
                        f"empty/aborted legacy .inprogress stub ({format_bytes(sz)})",
                        reset_addr=raw_addr if "@" in raw_addr else "",
                    )
                continue

            stem = copy_suffix_re.sub("", date_suffix_re.sub("", entry.stem).strip()).strip()
            if "@" not in stem:
                # Foreign unrecognized file (e.g. 'Example User (euser).pst' from another tool)
                report.foreign_files_found.append(entry.name)
                continue

            key = stem.lower()
            st = existing_states.get(key)
            is_verified_done = (st is not None and st.status_tag == "done") or (key in ledger_keys)

            # Truncated / 0-byte PST
            if sz < 512:
                _quarantine_file(entry, f"truncated/empty file ({sz} B)", reset_addr=key)
                continue

            # Binary '!BDN' check (skip safely if locked by Outlook!)
            try:
                with open(entry, "rb") as fh:
                    sig = fh.read(4)
                if sig != b"!BDN":
                    _quarantine_file(entry, "corrupt PST missing '!BDN' header", reset_addr=key)
                    continue
            except PermissionError:
                continue
            except OSError:
                continue

            # Unverified empty 265 KB Outlook PST stub (264-266 KB) NOT recorded as DONE
            if (264 * 1024) <= sz <= (266 * 1024) and not is_verified_done:
                _quarantine_file(
                    entry,
                    f"unverified empty 265 KB Outlook stub ({format_bytes(sz)})",
                    reset_addr=key,
                )

        if report.total_actions > 0:
            _log(f"[Sanitize ✓] {report.format_summary()}")
        if report.foreign_files_found:
            sample = ", ".join(report.foreign_files_found[:4])
            extra = f" (+{len(report.foreign_files_found) - 4} more)" if len(report.foreign_files_found) > 4 else ""
            _log(
                f"[Sanitize Note] Detected {len(report.foreign_files_found)} unrecognized file(s) in "
                f"'{destination_dir}' ({sample}{extra}) — left untouched. Make sure no second export "
                "tool is running against Outlook at the same time."
            )
        return report

    def reset_batch_statuses(self, mailbox_addresses: Optional[Iterable[str]] = None) -> int:
        """Reset mailboxes back to 'pending' so a fresh full backup cycle can be tracked."""
        now = self._now_iso()
        with self._lock:
            with self._connect() as conn:
                if mailbox_addresses is None:
                    cur = conn.execute(
                        "UPDATE mailboxes SET batch_status = 'pending', updated_at = ?",
                        (now,),
                    )
                    return int(cur.rowcount)
                keys = [(now, a.strip().lower()) for a in mailbox_addresses if a.strip()]
                if not keys:
                    return 0
                cur = conn.executemany(
                    "UPDATE mailboxes SET batch_status = 'pending', updated_at = ? WHERE mailbox_address = ?",
                    keys,
                )
                return int(cur.rowcount)

    def save_delta_link(
        self, mailbox_address: str, folder_id: str, delta_link: str
    ) -> None:
        """Incrementally persist a Graph folder deltaLink so partial runs can resume."""
        key = mailbox_address.strip().lower()
        now = self._now_iso()
        with self._lock:
            with self._connect() as conn:
                row = conn.execute(
                    "SELECT delta_links_json FROM mailboxes WHERE mailbox_address = ?",
                    (key,),
                ).fetchone()
                links: dict[str, str] = {}
                if row and row["delta_links_json"]:
                    try:
                        links = json.loads(row["delta_links_json"])
                    except Exception:
                        links = {}
                links[folder_id] = delta_link
                conn.execute(
                    """
                    INSERT INTO mailboxes (mailbox_address, delta_links_json, updated_at)
                    VALUES (?, ?, ?)
                    ON CONFLICT(mailbox_address) DO UPDATE SET
                        delta_links_json = excluded.delta_links_json,
                        updated_at = excluded.updated_at
                    """,
                    (key, json.dumps(links), now),
                )

    def get_delta_links(self, mailbox_address: str) -> dict[str, str]:
        state = self.get_mailbox_state(mailbox_address)
        return dict(state.delta_links or {}) if state else {}

    def get_exported_message_ids(self, mailbox_address: str) -> set[str]:
        """Return set of already-exported internetMessageId values for deduplication."""
        key = mailbox_address.strip().lower()
        with self._lock:
            with self._connect() as conn:
                rows = conn.execute(
                    "SELECT internet_message_id FROM exported_messages WHERE mailbox_address = ?",
                    (key,),
                ).fetchall()
                return {row["internet_message_id"] for row in rows}

    def has_exported_message(
        self, mailbox_address: str, internet_message_id: str
    ) -> bool:
        key = mailbox_address.strip().lower()
        with self._lock:
            with self._connect() as conn:
                row = conn.execute(
                    """
                    SELECT 1 FROM exported_messages
                    WHERE mailbox_address = ? AND internet_message_id = ?
                    """,
                    (key, internet_message_id),
                ).fetchone()
                return row is not None

    def record_exported_message(
        self,
        mailbox_address: str,
        internet_message_id: str,
        graph_message_id: str = "",
        folder_path: str = "",
        received_at: str = "",
    ) -> None:
        if not internet_message_id:
            return
        key = mailbox_address.strip().lower()
        now = self._now_iso()
        with self._lock:
            with self._connect() as conn:
                conn.execute(
                    """
                    INSERT OR IGNORE INTO exported_messages (
                        mailbox_address, internet_message_id, graph_message_id,
                        folder_path, received_at, exported_at
                    ) VALUES (?, ?, ?, ?, ?, ?)
                    """,
                    (
                        key,
                        internet_message_id,
                        graph_message_id,
                        folder_path,
                        received_at,
                        now,
                    ),
                )

    def record_exported_messages_batch(
        self,
        mailbox_address: str,
        records: Iterable[tuple[str, str, str, str]],
    ) -> None:
        """Batch-insert (internet_message_id, graph_message_id, folder_path, received_at)."""
        key = mailbox_address.strip().lower()
        now = self._now_iso()
        rows = [
            (key, inet_id, graph_id, folder_path, received_at, now)
            for inet_id, graph_id, folder_path, received_at in records
            if inet_id
        ]
        if not rows:
            return
        with self._lock:
            with self._connect() as conn:
                conn.executemany(
                    """
                    INSERT OR IGNORE INTO exported_messages (
                        mailbox_address, internet_message_id, graph_message_id,
                        folder_path, received_at, exported_at
                    ) VALUES (?, ?, ?, ?, ?, ?)
                    """,
                    rows,
                )

    def record_run_start(
        self,
        run_id: str,
        mode: str,
        engine: str,
        destination: str,
        mailboxes_total: int,
    ) -> None:
        now = self._now_iso()
        with self._lock:
            with self._connect() as conn:
                conn.execute(
                    """
                    INSERT OR REPLACE INTO export_runs (
                        run_id, started_at, mode, engine, destination,
                        mailboxes_total, status
                    ) VALUES (?, ?, ?, ?, ?, ?, 'running')
                    """,
                    (run_id, now, mode, engine, destination, mailboxes_total),
                )

    def record_run_finish(
        self,
        run_id: str,
        mailboxes_succeeded: int,
        mailboxes_failed: int,
        total_items: int,
        total_bytes: int,
        status: str,
    ) -> None:
        now = self._now_iso()
        with self._lock:
            with self._connect() as conn:
                conn.execute(
                    """
                    UPDATE export_runs SET
                        finished_at = ?,
                        mailboxes_succeeded = ?,
                        mailboxes_failed = ?,
                        total_items = ?,
                        total_bytes = ?,
                        status = ?
                    WHERE run_id = ?
                    """,
                    (
                        now,
                        mailboxes_succeeded,
                        mailboxes_failed,
                        total_items,
                        total_bytes,
                        status,
                        run_id,
                    ),
                )

    def save_mailbox_directory(
        self,
        entries: Iterable[tuple[str, str]],
        source: str = "directory",
    ) -> int:
        """Persist discovered (address, display_name) accounts locally so restarts load instantly."""
        now = self._now_iso()
        rows: list[tuple[str, str, str, str]] = []
        seen: set[str] = set()
        for addr, name in entries:
            clean_addr = (addr or "").strip()
            if not clean_addr or "@" not in clean_addr:
                continue
            key = clean_addr.lower()
            if key in seen:
                continue
            seen.add(key)
            clean_name = (name or "").strip() or clean_addr
            rows.append((key, clean_name, source, now))
        if not rows:
            return 0
        with self._lock:
            with self._connect() as conn:
                conn.executemany(
                    """
                    INSERT INTO directory_cache (mailbox_address, display_name, source, updated_at)
                    VALUES (?, ?, ?, ?)
                    ON CONFLICT(mailbox_address) DO UPDATE SET
                        display_name = CASE
                            WHEN excluded.display_name <> '' AND excluded.display_name <> excluded.mailbox_address
                                THEN excluded.display_name
                            WHEN directory_cache.display_name <> ''
                                THEN directory_cache.display_name
                            ELSE excluded.mailbox_address
                        END,
                        source = excluded.source,
                        updated_at = excluded.updated_at
                    """,
                    rows,
                )
        return len(rows)

    def load_mailbox_directory(self) -> list[tuple[str, str]]:
        """Return cached (address, display_name) list merged with any previously tracked mailboxes."""
        merged: dict[str, str] = {}
        with self._lock:
            with self._connect() as conn:
                for row in conn.execute(
                    "SELECT mailbox_address, display_name FROM directory_cache"
                ).fetchall():
                    addr = str(row["mailbox_address"] or "").strip()
                    if "@" in addr:
                        merged[addr.lower()] = str(row["display_name"] or "").strip() or addr
                for row in conn.execute(
                    "SELECT mailbox_address, display_name FROM mailboxes"
                ).fetchall():
                    addr = str(row["mailbox_address"] or "").strip()
                    if "@" not in addr:
                        continue
                    key = addr.lower()
                    dn = str(row["display_name"] or "").strip()
                    if key not in merged or (merged[key].lower() == key and dn):
                        merged[key] = dn or addr
        items = [(addr, name) for addr, name in merged.items()]
        items.sort(key=lambda pair: (pair[1].lower(), pair[0].lower()))
        return items

    def save_mailbox_sizes(self, sizes_by_addr: dict[str, dict[str, int]]) -> int:
        """Persist Exchange mailbox byte sizes & item counts for fast smallest-to-biggest ordering."""
        now = self._now_iso()
        rows: list[tuple[str, str, int, int, str]] = []
        for addr, info in (sizes_by_addr or {}).items():
            key = (addr or "").strip().lower()
            if "@" not in key or not isinstance(info, dict):
                continue
            sb = int(info.get("size_bytes", -1))
            ic = int(info.get("total_items", -1))
            if sb < 0 and ic < 0:
                continue
            rows.append((key, key, sb, ic, now))
        if not rows:
            return 0
        with self._lock:
            with self._connect() as conn:
                conn.executemany(
                    """
                    INSERT INTO directory_cache (mailbox_address, display_name, size_bytes, item_count, updated_at)
                    VALUES (?, ?, ?, ?, ?)
                    ON CONFLICT(mailbox_address) DO UPDATE SET
                        size_bytes = CASE WHEN excluded.size_bytes >= 0 THEN excluded.size_bytes ELSE directory_cache.size_bytes END,
                        item_count = CASE WHEN excluded.item_count >= 0 THEN excluded.item_count ELSE directory_cache.item_count END,
                        updated_at = excluded.updated_at
                    """,
                    rows,
                )
        return len(rows)

    def load_mailbox_sizes(self) -> dict[str, tuple[int, int]]:
        """Return cached {mailbox_address_lower: (size_bytes, item_count)} for smallest-first sorting."""
        out: dict[str, tuple[int, int]] = {}
        with self._lock:
            with self._connect() as conn:
                for row in conn.execute(
                    "SELECT mailbox_address, size_bytes, item_count FROM directory_cache"
                ).fetchall():
                    addr = str(row["mailbox_address"] or "").strip().lower()
                    sb = int(row["size_bytes"] if row["size_bytes"] is not None else -1)
                    ic = int(row["item_count"] if row["item_count"] is not None else -1)
                    if "@" in addr and (sb >= 0 or ic >= 0):
                        out[addr] = (sb, ic)
        return out
