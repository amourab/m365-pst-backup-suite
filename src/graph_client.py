"""Engine B — Microsoft Graph API direct message downloader (.eml, NEVER .pst).

Hard constraints honoured:
- Strictly READ-ONLY against mailboxes (HTTP GET only; never deletes, moves, or alters
  mail or changes read/unread state).
- Outputs RFC 822 MIME (.eml) files preserving folder structure plus metadata.json.
- Never labels .eml output as .pst; output folder explicitly says "(EML, not PST)".
- Supports Full, Recent (server-side $filter), and Incremental (deltaLink preferred,
  timestamp watermark + internetMessageId deduplication fallback).
- Honours Retry-After headers with exponential back-off for 429 / 503 / network drops.
- On HTTP 403 for another mailbox, immediately surfaces exact error + admin-consent
  step and does NOT loop or retry silently (caller can fall back to Engine A).
- Enforces Microsoft-only endpoint allowlist (no telemetry, no third-party calls).
"""

from __future__ import annotations

import errno
import json
import logging
import os
import random
import threading
import time
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Callable, Optional
from urllib.parse import quote, urlparse

import requests

from src.auth import AuthManager, GraphPermissionError, SignInExpiredError, format_graph_permission_error
from src.config import (
    ALLOWED_HOSTS,
    DEFAULT_PAGE_SIZE,
    DEFAULT_RETRY_COUNT,
    ENGINE_GRAPH_EML,
    GRAPH_BASE_URL,
    MODE_FULL,
    MODE_INCREMENTAL,
    MODE_RECENT,
    build_eml_folder_name,
    redact_secrets,
    sanitize_filename,
)
from src.state_store import StateStore

logger = logging.getLogger("m365_pst.graph")

TRANSIENT_STATUS_CODES = frozenset({408, 429, 500, 502, 503, 504})


class GraphExportError(Exception):
    """Operator-facing Graph export error (never a bare traceback)."""


class MailboxNotFoundError(GraphExportError):
    """Raised when the target mailbox does not exist or has no Exchange license."""


class DiskFullError(GraphExportError):
    """Raised when the destination drive runs out of space during write."""


class CancelledError(Exception):
    """Raised when the operator cancels the export job cleanly."""


@dataclass
class MailboxInfo:
    """Directory entry for a tenant mailbox."""

    address: str
    display_name: str
    user_id: str = ""
    estimated_bytes: Optional[int] = None


@dataclass
class MailboxProgress:
    """Live progress snapshot for a single mailbox export."""

    mailbox: str
    display_name: str
    engine: str
    status: str  # queued, running, paused, completed, failed, cancelled
    items_done: int = 0
    items_total: Optional[int] = None
    bytes_written: int = 0
    speed_bps: float = 0.0
    current_folder: str = ""
    message: str = ""


@dataclass
class MailboxExportResult:
    """Final outcome of a single mailbox export."""

    mailbox: str
    display_name: str
    engine: str
    mode: str
    status: str  # completed, failed, cancelled
    items_exported: int = 0
    items_skipped: int = 0
    bytes_written: int = 0
    duration_seconds: float = 0.0
    output_path: str = ""
    error: str = ""
    fallback_used: bool = False
    fallback_notice: str = ""
    warnings: list[str] = field(default_factory=list)


def _is_disk_full_oserror(exc: OSError) -> bool:
    if exc.errno in (errno.ENOSPC, errno.EDQUOT):
        return True
    winerror = getattr(exc, "winerror", None)
    return winerror in (112, 39)  # ERROR_DISK_FULL, ERROR_HANDLE_DISK_FULL


def _validate_endpoint(url: str) -> None:
    """Enforce Section 9: network calls only to approved Microsoft endpoints."""
    parsed = urlparse(url)
    host = (parsed.hostname or "").lower()
    if parsed.scheme != "https" or host not in ALLOWED_HOSTS:
        raise GraphExportError(
            f"Blocked unexpected network endpoint '{host or url}'. "
            "This application only communicates with official Microsoft endpoints."
        )


def _parse_retry_after(header_value: Optional[str]) -> Optional[float]:
    if not header_value:
        return None
    header_value = header_value.strip()
    try:
        secs = float(header_value)
        return max(0.5, min(secs, 300.0))
    except ValueError:
        return None


def _iso_utc(dt: datetime) -> str:
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return dt.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _extract_graph_error(response: requests.Response) -> tuple[str, str]:
    try:
        body = response.json()
        err = body.get("error") or {}
        return str(err.get("code") or f"HTTP_{response.status_code}"), str(
            err.get("message") or response.reason or "Unknown Graph error"
        )
    except Exception:
        return f"HTTP_{response.status_code}", (response.text[:300] or response.reason or "")


class GraphClient:
    """Microsoft Graph API read-only client & Engine B (.eml) exporter."""

    def __init__(
        self,
        auth: AuthManager,
        state_store: StateStore,
        page_size: int = DEFAULT_PAGE_SIZE,
        max_retries: int = DEFAULT_RETRY_COUNT,
        session: Optional[requests.Session] = None,
        sleep_fn: Callable[[float], None] = time.sleep,
    ) -> None:
        self.auth = auth
        self.state_store = state_store
        self.page_size = page_size
        self.max_retries = max(1, max_retries)
        self._session = session or requests.Session()
        self._sleep = sleep_fn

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

    def _request_get(
        self,
        url: str,
        *,
        mailbox: str = "",
        params: Optional[dict[str, Any]] = None,
        stream: bool = False,
        accept: str = "application/json",
        pause_event: Optional[threading.Event] = None,
        cancel_event: Optional[threading.Event] = None,
        allow_410: bool = False,
        allow_404: bool = False,
    ) -> requests.Response:
        """Execute a strictly read-only GET against Microsoft Graph with retries."""
        _validate_endpoint(url)

        refreshed_once = False
        attempt = 0

        while True:
            self._wait_if_paused_or_cancelled(pause_event, cancel_event)
            token = self.auth.get_access_token()
            headers = {
                "Authorization": f"Bearer {token}",
                "Accept": accept,
                "Prefer": f"odata.maxpagesize={self.page_size}",
            }

            try:
                resp = self._session.get(
                    url,
                    headers=headers,
                    params=params,
                    stream=stream,
                    timeout=(15, 90),
                )
            except (requests.ConnectionError, requests.Timeout) as exc:
                attempt += 1
                if attempt > self.max_retries:
                    raise GraphExportError(
                        f"Mailbox '{mailbox or 'directory'}': Network connection dropped "
                        f"after {self.max_retries} retries ({exc}). "
                        "Check your internet connection and click 'Retry failed'."
                    ) from exc
                delay = min(60.0, (2 ** attempt) + random.uniform(0.1, 0.8))
                logger.warning(
                    "Network error for %s (attempt %d/%d); backing off %.1fs",
                    mailbox or "Graph",
                    attempt,
                    self.max_retries,
                    delay,
                )
                self._sleep(delay)
                continue

            if resp.status_code == 200:
                return resp

            if resp.status_code == 410 and allow_410:
                return resp

            if resp.status_code == 404 and allow_404:
                return resp

            # 401 Unauthorized -> try refreshing token once; never loop silently
            if resp.status_code == 401:
                resp.close()
                if not refreshed_once:
                    refreshed_once = True
                    logger.info("HTTP 401 from Graph; attempting silent token refresh.")
                    continue
                raise SignInExpiredError(
                    f"Mailbox '{mailbox or 'directory'}': Your Microsoft 365 sign-in token was "
                    "rejected (HTTP 401). Sign in again using 'Sign in with Microsoft 365' and retry."
                )

            # 403 Forbidden -> Section 4.2: NEVER loop or retry silently; show exact error + admin-consent step
            if resp.status_code == 403:
                code, msg = _extract_graph_error(resp)
                resp.close()
                raise format_graph_permission_error(
                    mailbox=mailbox or "tenant directory",
                    status_code=403,
                    error_code=code,
                    error_message=msg,
                )

            # 404 Mailbox not found
            if resp.status_code == 404:
                code, msg = _extract_graph_error(resp)
                resp.close()
                raise MailboxNotFoundError(
                    f"Mailbox '{mailbox}': Mailbox or resource not found in Microsoft 365 "
                    f"({code}: {msg}). Verify the address exists and has an active Exchange Online mailbox."
                )

            # 429 Throttling / 503 / 504 transient errors -> honour Retry-After + exponential backoff
            if resp.status_code in TRANSIENT_STATUS_CODES:
                retry_after = _parse_retry_after(resp.headers.get("Retry-After"))
                code, msg = _extract_graph_error(resp)
                resp.close()
                attempt += 1
                if attempt > self.max_retries:
                    if resp.status_code == 429:
                        raise GraphExportError(
                            f"Mailbox '{mailbox or 'directory'}': Microsoft Graph throttled requests "
                            f"(HTTP 429) for {self.max_retries} consecutive attempts. "
                            "Lower 'Concurrent mailboxes' in Settings (e.g. to 1 or 2) and click 'Retry failed'."
                        )
                    raise GraphExportError(
                        f"Mailbox '{mailbox or 'directory'}': Microsoft Graph temporary service error "
                        f"(HTTP {resp.status_code} {code}: {msg}) persisted after {self.max_retries} retries. "
                        "Wait a minute and click 'Retry failed'."
                    )
                delay = retry_after if retry_after is not None else min(90.0, (2 ** attempt) + random.uniform(0.2, 1.0))
                logger.warning(
                    "Graph HTTP %d for %s (attempt %d/%d); waiting %.1fs (Retry-After=%s)",
                    resp.status_code,
                    mailbox or "Graph",
                    attempt,
                    self.max_retries,
                    delay,
                    resp.headers.get("Retry-After"),
                )
                self._sleep(delay)
                continue

            code, msg = _extract_graph_error(resp)
            resp.close()
            raise GraphExportError(
                f"Mailbox '{mailbox or 'directory'}': Unexpected Microsoft Graph error "
                f"(HTTP {resp.status_code} {code}: {msg}). Review the log file and retry."
            )

    def list_tenant_mailboxes(
        self,
        cancel_event: Optional[threading.Event] = None,
    ) -> list[MailboxInfo]:
        """List all user mailboxes in the tenant via Microsoft Graph."""
        mailboxes: list[MailboxInfo] = []
        seen: set[str] = set()
        url: Optional[str] = (
            f"{GRAPH_BASE_URL}/users"
            "?$select=id,displayName,mail,userPrincipalName&$top=999"
        )

        while url:
            resp = self._request_get(
                url,
                mailbox="tenant directory",
                cancel_event=cancel_event,
            )
            data = resp.json()
            resp.close()

            for user in data.get("value") or []:
                addr = (user.get("mail") or user.get("userPrincipalName") or "").strip()
                if not addr or "@" not in addr or "#EXT#" in addr:
                    continue
                lower = addr.lower()
                if lower in seen:
                    continue
                seen.add(lower)
                mailboxes.append(
                    MailboxInfo(
                        address=addr,
                        display_name=(user.get("displayName") or addr).strip(),
                        user_id=str(user.get("id") or ""),
                    )
                )

            url = data.get("@odata.nextLink")

        mailboxes.sort(key=lambda m: (m.display_name.lower(), m.address.lower()))
        logger.info("Loaded %d tenant mailboxes from Microsoft Graph.", len(mailboxes))
        return mailboxes

    def get_signed_in_mailbox(self) -> Optional[MailboxInfo]:
        """Fetch the currently signed-in operator's own mailbox via /me."""
        try:
            resp = self._request_get(
                f"{GRAPH_BASE_URL}/me?$select=id,displayName,mail,userPrincipalName",
                mailbox="current user",
            )
            data = resp.json()
            resp.close()
            addr = (data.get("mail") or data.get("userPrincipalName") or "").strip()
            if not addr:
                return None
            return MailboxInfo(
                address=addr,
                display_name=(data.get("displayName") or addr).strip(),
                user_id=str(data.get("id") or ""),
            )
        except Exception as exc:
            logger.warning("Could not fetch /me mailbox info: %s", exc)
            return None

    def _mailbox_prefix(self, mailbox_address: str) -> str:
        acct = self.auth.current_account
        if acct and acct.username.strip().lower() == mailbox_address.strip().lower():
            return f"{GRAPH_BASE_URL}/me"
        return f"{GRAPH_BASE_URL}/users/{quote(mailbox_address, safe='@.')}"

    def list_mail_folders(
        self,
        mailbox_address: str,
        *,
        pause_event: Optional[threading.Event] = None,
        cancel_event: Optional[threading.Event] = None,
    ) -> list[dict[str, Any]]:
        """Recursively enumerate all mail folders for a mailbox."""
        prefix = self._mailbox_prefix(mailbox_address)
        result: list[dict[str, Any]] = []

        def _walk(url: str, parent_rel_path: str) -> None:
            next_url: Optional[str] = url
            while next_url:
                resp = self._request_get(
                    next_url,
                    mailbox=mailbox_address,
                    pause_event=pause_event,
                    cancel_event=cancel_event,
                )
                data = resp.json()
                resp.close()

                for folder in data.get("value") or []:
                    fid = str(folder.get("id") or "")
                    raw_name = str(folder.get("displayName") or "Folder")
                    safe_name = sanitize_filename(raw_name, max_len=80)
                    rel_path = f"{parent_rel_path}/{safe_name}" if parent_rel_path else safe_name
                    entry = {
                        "id": fid,
                        "displayName": raw_name,
                        "rel_path": rel_path,
                        "totalItemCount": int(folder.get("totalItemCount") or 0),
                        "childFolderCount": int(folder.get("childFolderCount") or 0),
                    }
                    result.append(entry)
                    if entry["childFolderCount"] > 0 and fid:
                        child_url = (
                            f"{prefix}/mailFolders/{quote(fid, safe='')}/childFolders"
                            "?$select=id,displayName,childFolderCount,totalItemCount&$top=100"
                        )
                        _walk(child_url, rel_path)

                next_url = data.get("@odata.nextLink")

        root_url = (
            f"{prefix}/mailFolders"
            "?$select=id,displayName,childFolderCount,totalItemCount&$top=100"
        )
        _walk(root_url, "")
        return result

    def estimate_mailbox_bytes(self, mailbox_address: str) -> Optional[int]:
        """Best-effort mailbox byte estimate for pre-flight disk-space check."""
        try:
            folders = self.list_mail_folders(mailbox_address)
            total_items = sum(int(f.get("totalItemCount") or 0) for f in folders)
            # Conservative ~85 KB average message size for pre-flight warning
            return max(1024 * 1024, total_items * 85 * 1024)
        except Exception:
            return None

    def _download_mime_to_file(
        self,
        mailbox_address: str,
        message_id: str,
        dest_file: Path,
        *,
        pause_event: Optional[threading.Event] = None,
        cancel_event: Optional[threading.Event] = None,
    ) -> int:
        """Stream RFC 822 MIME ($value) atomically to disk. Returns bytes written."""
        prefix = self._mailbox_prefix(mailbox_address)
        url = f"{prefix}/messages/{quote(message_id, safe='')}/$value"

        resp = self._request_get(
            url,
            mailbox=mailbox_address,
            stream=True,
            accept="message/rfc822, */*",
            pause_event=pause_event,
            cancel_event=cancel_event,
            allow_404=True,
        )
        if resp.status_code == 404:
            resp.close()
            return -1  # Message vanished mid-export; skip cleanly

        dest_file.parent.mkdir(parents=True, exist_ok=True)
        tmp_file = dest_file.with_suffix(".eml.tmp")
        written = 0

        try:
            with open(tmp_file, "wb") as fh:
                for chunk in resp.iter_content(chunk_size=65536):
                    self._wait_if_paused_or_cancelled(pause_event, cancel_event)
                    if chunk:
                        fh.write(chunk)
                        written += len(chunk)
            tmp_file.replace(dest_file)
            return written
        except OSError as exc:
            try:
                if tmp_file.exists():
                    tmp_file.unlink()
            except OSError:
                pass
            if _is_disk_full_oserror(exc):
                raise DiskFullError(
                    f"Mailbox '{mailbox_address}': Destination disk is full while writing "
                    f"'{dest_file.name}'. Free up disk space or pick another destination drive, "
                    "then click 'Retry failed'."
                ) from exc
            raise GraphExportError(
                f"Mailbox '{mailbox_address}': Could not write file '{dest_file.name}' ({exc}). "
                "Verify destination folder permissions and available space."
            ) from exc
        except CancelledError:
            try:
                if tmp_file.exists():
                    tmp_file.unlink()
            except OSError:
                pass
            raise
        finally:
            resp.close()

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
    ) -> MailboxExportResult:
        """Export one mailbox as .eml files preserving folder structure + metadata.json."""
        started = time.monotonic()
        run_started_utc = datetime.now(timezone.utc)
        run_started_iso = _iso_utc(run_started_utc)

        prior_state = self.state_store.get_mailbox_state(mailbox_address)
        is_first_incremental = mode == MODE_INCREMENTAL and (
            prior_state is None or not prior_state.last_successful_run
        )

        # Determine output folder name (Section 4.1 & 6: explicitly EML, NEVER PST)
        if mode == MODE_RECENT:
            folder_label = build_eml_folder_name(mailbox_address, date_from, date_to)
        else:
            folder_label = build_eml_folder_name(mailbox_address)

        output_root = destination_dir / folder_label
        output_root.mkdir(parents=True, exist_ok=True)

        exported_ids = self.state_store.get_exported_message_ids(mailbox_address)
        saved_delta_links = self.state_store.get_delta_links(mailbox_address)
        updated_delta_links: dict[str, str] = dict(saved_delta_links)

        items_exported = 0
        items_skipped = 0
        bytes_written = 0
        warnings: list[str] = []
        metadata_messages: list[dict[str, Any]] = []
        folder_summaries: list[dict[str, Any]] = []
        newest_received_iso = (prior_state.watermark if prior_state else None) or run_started_iso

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
            progress_callback(
                MailboxProgress(
                    mailbox=mailbox_address,
                    display_name=display_name,
                    engine=ENGINE_GRAPH_EML,
                    status=status,
                    items_done=items_exported,
                    items_total=items_total,
                    bytes_written=bytes_written,
                    speed_bps=bytes_written / elapsed,
                    current_folder=folder_name,
                    message=msg,
                )
            )

        try:
            _emit_log(
                f"[{mailbox_address}] Starting Graph EML export (mode={mode}; "
                f"output folder: {folder_label})"
            )
            folders = self.list_mail_folders(
                mailbox_address, pause_event=pause_event, cancel_event=cancel_event
            )
            estimated_total = (
                sum(int(f.get("totalItemCount") or 0) for f in folders)
                if mode == MODE_FULL or is_first_incremental
                else None
            )
            _emit_progress("running", estimated_total, msg=f"Found {len(folders)} folders")

            prefix = self._mailbox_prefix(mailbox_address)

            for folder in folders:
                self._wait_if_paused_or_cancelled(pause_event, cancel_event)
                fid = folder["id"]
                rel_path = folder["rel_path"]
                local_folder = output_root / Path(*rel_path.split("/"))
                local_folder.mkdir(parents=True, exist_ok=True)

                folder_exported = 0
                folder_skipped = 0

                messages_iter, new_delta = self._fetch_folder_messages(
                    mailbox_address=mailbox_address,
                    prefix=prefix,
                    folder_id=fid,
                    mode=mode,
                    date_from=date_from,
                    date_to=date_to,
                    prior_watermark=prior_state.watermark if prior_state else None,
                    existing_delta_link=saved_delta_links.get(fid),
                    is_first_incremental=is_first_incremental,
                    pause_event=pause_event,
                    cancel_event=cancel_event,
                    warnings=warnings,
                )

                for msg in messages_iter:
                    self._wait_if_paused_or_cancelled(pause_event, cancel_event)

                    # Skip Graph delta tombstones (@removed)
                    if "@removed" in msg:
                        continue

                    graph_id = str(msg.get("id") or "")
                    if not graph_id:
                        continue

                    inet_id = str(msg.get("internetMessageId") or "").strip() or f"graph:{graph_id}"
                    received = str(msg.get("receivedDateTime") or "")
                    subject = str(msg.get("subject") or "no_subject")

                    # Deduplication for incremental mode & clean resume after cancel
                    if mode in (MODE_INCREMENTAL, MODE_FULL) and inet_id in exported_ids:
                        items_skipped += 1
                        folder_skipped += 1
                        continue

                    date_prefix = received[:10] if len(received) >= 10 else "undated"
                    short_id = sanitize_filename(graph_id[-16:], max_len=20)
                    safe_subj = sanitize_filename(subject, max_len=65)
                    eml_name = f"{date_prefix}_{safe_subj}_{short_id}.eml"
                    eml_path = local_folder / eml_name

                    written = self._download_mime_to_file(
                        mailbox_address,
                        graph_id,
                        eml_path,
                        pause_event=pause_event,
                        cancel_event=cancel_event,
                    )
                    if written < 0:
                        warnings.append(
                            f"Skipped message '{subject}' in '{rel_path}' (no longer present on server)."
                        )
                        continue

                    bytes_written += written
                    items_exported += 1
                    folder_exported += 1

                    # Record immediately in SQLite so mid-run cancel never duplicates on resume
                    exported_ids.add(inet_id)
                    self.state_store.record_exported_message(
                        mailbox_address=mailbox_address,
                        internet_message_id=inet_id,
                        graph_message_id=graph_id,
                        folder_path=rel_path,
                        received_at=received,
                    )

                    if received and received > newest_received_iso:
                        newest_received_iso = received

                    metadata_messages.append(
                        {
                            "internetMessageId": inet_id,
                            "graphId": graph_id,
                            "folder": rel_path,
                            "subject": subject,
                            "receivedDateTime": received,
                            "file": str(eml_path.relative_to(output_root)).replace("\\", "/"),
                            "bytes": written,
                        }
                    )

                    if items_exported % 5 == 0 or items_exported == 1:
                        _emit_progress(
                            "running",
                            estimated_total,
                            folder_name=rel_path,
                            msg=f"Exporting {rel_path}",
                        )

                if new_delta:
                    updated_delta_links[fid] = new_delta
                    self.state_store.save_delta_link(mailbox_address, fid, new_delta)

                folder_summaries.append(
                    {
                        "folder": rel_path,
                        "exported": folder_exported,
                        "skipped_duplicates": folder_skipped,
                    }
                )
                _emit_progress(
                    "running",
                    estimated_total,
                    folder_name=rel_path,
                    msg=f"Finished folder {rel_path}",
                )

            # Write per-mailbox metadata file (Section 4.1)
            finished_iso = _iso_utc(datetime.now(timezone.utc))
            watermark_to_store = max(newest_received_iso, run_started_iso)
            meta_payload = {
                "format": "EML (RFC 822 MIME) — NOT a PST file",
                "engine": ENGINE_GRAPH_EML,
                "mailbox": mailbox_address,
                "display_name": display_name,
                "mode": mode,
                "date_range": {
                    "from": _iso_utc(date_from) if date_from else None,
                    "to": _iso_utc(date_to) if date_to else None,
                },
                "started_at": run_started_iso,
                "finished_at": finished_iso,
                "watermark": watermark_to_store,
                "items_exported": items_exported,
                "items_skipped_duplicate": items_skipped,
                "total_bytes": bytes_written,
                "folders": folder_summaries,
                "warnings": warnings,
                "messages": metadata_messages,
            }
            meta_file = output_root / "metadata.json"
            tmp_meta = output_root / "metadata.json.tmp"
            tmp_meta.write_text(json.dumps(meta_payload, indent=2), encoding="utf-8")
            tmp_meta.replace(meta_file)

            # Update state store (do NOT overwrite incremental watermark on Recent range exports
            # if a prior incremental watermark already exists, unless none existed)
            if mode in (MODE_FULL, MODE_INCREMENTAL):
                self.state_store.record_mailbox_success(
                    mailbox_address=mailbox_address,
                    display_name=display_name,
                    engine=ENGINE_GRAPH_EML,
                    mode=mode,
                    watermark=watermark_to_store,
                    items_exported_this_run=items_exported,
                    bytes_written=bytes_written,
                    output_path=str(output_root),
                    delta_links=updated_delta_links,
                    cumulative=(mode == MODE_INCREMENTAL),
                )
            else:
                # Recent mode: still record last run visibility while preserving prior watermark if newer
                preserved_wm = (
                    prior_state.watermark
                    if (prior_state and prior_state.watermark)
                    else watermark_to_store
                )
                self.state_store.record_mailbox_success(
                    mailbox_address=mailbox_address,
                    display_name=display_name,
                    engine=ENGINE_GRAPH_EML,
                    mode=mode,
                    watermark=preserved_wm,
                    items_exported_this_run=items_exported,
                    bytes_written=bytes_written,
                    output_path=str(output_root),
                    delta_links=None,
                    cumulative=True,
                )

            duration = time.monotonic() - started
            _emit_progress("completed", items_exported, msg="Export complete")
            _emit_log(
                f"[{mailbox_address}] Completed Graph EML export: "
                f"{items_exported} items exported, {items_skipped} skipped, "
                f"{bytes_written:,} bytes in {duration:.1f}s."
            )
            return MailboxExportResult(
                mailbox=mailbox_address,
                display_name=display_name,
                engine=ENGINE_GRAPH_EML,
                mode=mode,
                status="completed",
                items_exported=items_exported,
                items_skipped=items_skipped,
                bytes_written=bytes_written,
                duration_seconds=duration,
                output_path=str(output_root),
                warnings=warnings,
            )

        except CancelledError:
            duration = time.monotonic() - started
            _emit_progress("cancelled", None, msg="Cancelled cleanly")
            _emit_log(
                f"[{mailbox_address}] Cancelled cleanly after {items_exported} items "
                "(completed items recorded for resume without duplicates)."
            )
            return MailboxExportResult(
                mailbox=mailbox_address,
                display_name=display_name,
                engine=ENGINE_GRAPH_EML,
                mode=mode,
                status="cancelled",
                items_exported=items_exported,
                items_skipped=items_skipped,
                bytes_written=bytes_written,
                duration_seconds=duration,
                output_path=str(output_root),
                warnings=warnings,
            )

    def _fetch_folder_messages(
        self,
        *,
        mailbox_address: str,
        prefix: str,
        folder_id: str,
        mode: str,
        date_from: Optional[datetime],
        date_to: Optional[datetime],
        prior_watermark: Optional[str],
        existing_delta_link: Optional[str],
        is_first_incremental: bool,
        pause_event: Optional[threading.Event],
        cancel_event: Optional[threading.Event],
        warnings: list[str],
    ) -> tuple[list[dict[str, Any]], Optional[str]]:
        """Retrieve messages for one folder using deltaLink, server-side $filter, or full scan."""
        select_fields = "id,internetMessageId,subject,receivedDateTime,hasAttachments,isRead"
        quoted_fid = quote(folder_id, safe="")

        # Mode 1: Recent — server-side date filter so the whole mailbox is NOT downloaded
        if mode == MODE_RECENT:
            filters: list[str] = []
            if date_from:
                filters.append(f"receivedDateTime ge {_iso_utc(date_from)}")
            if date_to:
                filters.append(f"receivedDateTime le {_iso_utc(date_to)}")
            url = f"{prefix}/mailFolders/{quoted_fid}/messages"
            params: dict[str, Any] = {
                "$select": select_fields,
                "$top": self.page_size,
                "$orderby": "receivedDateTime desc",
            }
            if filters:
                params["$filter"] = " and ".join(filters)
            return self._paginate_messages(
                url,
                mailbox_address=mailbox_address,
                params=params,
                pause_event=pause_event,
                cancel_event=cancel_event,
            )

        # Mode 2: Incremental — prefer Microsoft Graph delta query (deltaLink)
        if mode == MODE_INCREMENTAL:
            delta_url = existing_delta_link or (
                f"{prefix}/mailFolders/{quoted_fid}/messages/delta"
                f"?$select={select_fields}&$top={self.page_size}"
            )
            try:
                msgs, new_delta = self._paginate_messages(
                    delta_url,
                    mailbox_address=mailbox_address,
                    params=None,
                    pause_event=pause_event,
                    cancel_event=cancel_event,
                    allow_410=True,
                )
                if new_delta is not None or msgs:
                    return msgs, new_delta
                return msgs, new_delta
            except _DeltaExpiredError:
                warnings.append(
                    f"Delta token expired for folder {folder_id}; fell back to timestamp watermark + internetMessageId deduplication."
                )
                logger.warning(
                    "[%s] Graph deltaLink expired (HTTP 410); falling back to timestamp watermark.",
                    mailbox_address,
                )
            except GraphExportError as exc:
                # If delta endpoint isn't supported for a specific system folder, fall back cleanly
                if prior_watermark and not is_first_incremental:
                    warnings.append(
                        f"Delta query unavailable for folder {folder_id} ({exc}); used watermark fallback."
                    )
                else:
                    raise

            # Fallback mechanism: timestamp watermark + dedup by internetMessageId
            url = f"{prefix}/mailFolders/{quoted_fid}/messages"
            params = {"$select": select_fields, "$top": self.page_size}
            if prior_watermark and not is_first_incremental:
                params["$filter"] = f"receivedDateTime ge {prior_watermark}"
            return self._paginate_messages(
                url,
                mailbox_address=mailbox_address,
                params=params,
                pause_event=pause_event,
                cancel_event=cancel_event,
            )

        # Mode 3: Full — use delta query on first pass so future incremental runs have deltaLinks ready!
        url = f"{prefix}/mailFolders/{quoted_fid}/messages/delta"
        params = {"$select": select_fields, "$top": self.page_size}
        try:
            return self._paginate_messages(
                url,
                mailbox_address=mailbox_address,
                params=params,
                pause_event=pause_event,
                cancel_event=cancel_event,
            )
        except GraphExportError:
            # Fallback to standard messages list if delta not supported for folder
            fallback_url = f"{prefix}/mailFolders/{quoted_fid}/messages"
            return self._paginate_messages(
                fallback_url,
                mailbox_address=mailbox_address,
                params=params,
                pause_event=pause_event,
                cancel_event=cancel_event,
            )

    def _paginate_messages(
        self,
        initial_url: str,
        *,
        mailbox_address: str,
        params: Optional[dict[str, Any]],
        pause_event: Optional[threading.Event],
        cancel_event: Optional[threading.Event],
        allow_410: bool = False,
    ) -> tuple[list[dict[str, Any]], Optional[str]]:
        items: list[dict[str, Any]] = []
        next_url: Optional[str] = initial_url
        current_params = params
        delta_link: Optional[str] = None

        while next_url:
            resp = self._request_get(
                next_url,
                mailbox=mailbox_address,
                params=current_params,
                pause_event=pause_event,
                cancel_event=cancel_event,
                allow_410=allow_410,
            )
            if resp.status_code == 410:
                resp.close()
                raise _DeltaExpiredError("Graph delta link expired (HTTP 410).")

            data = resp.json()
            resp.close()
            current_params = None  # nextLink already carries query string

            batch = data.get("value") or []
            items.extend(batch)

            if data.get("@odata.deltaLink"):
                delta_link = str(data["@odata.deltaLink"])
            next_url = data.get("@odata.nextLink")

        return items, delta_link


class _DeltaExpiredError(Exception):
    """Internal signal that a stored Graph deltaLink returned HTTP 410 Gone."""
