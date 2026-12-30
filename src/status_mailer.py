"""Hourly Outlook status heartbeat email reporter.

Sends a clean HTML dashboard report via the operator's signed-in Classic Outlook every hour
while a backup run is active (plus optional startup, checkpoint, and completion reports).
If an expected hourly heartbeat does not arrive, the operator immediately knows the server
restarted or stalled.
"""

from __future__ import annotations

import html
import logging
import os
import shutil
import socket
import threading
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Optional

from src.config import (
    DEFAULT_STATUS_EMAIL_INTERVAL_MINUTES,
    DEFAULT_STATUS_EMAIL_TO,
    format_bytes,
    format_duration,
    redact_secrets,
)
from src.outlook_export import OutlookPSTExporter

logger = logging.getLogger("m365_pst.status_mailer")

OL_MAIL_ITEM = 0


@dataclass
class StatusSnapshot:
    event_type: str  # "STARTED", "HOURLY HEARTBEAT", "CHECKPOINT", "COMPLETED", "TEST"
    server_name: str
    operator_email: str
    destination_dir: str
    total_mailboxes: int = 0
    done_total: int = 0
    done_delta_last_hour: int = 0
    pending_total: int = 0
    failed_total: int = 0
    uploaded_gdrive_total: int = 0
    uploaded_delta_last_hour: int = 0
    upload_queue_pending: int = 0
    upload_active_file: str = ""
    upload_freed_bytes: int = 0
    upload_failed_count: int = 0
    current_batch: int = 0
    total_batches: int = 0
    active_mailbox: str = ""
    phase_label: str = ""
    elapsed_seconds: float = 0.0
    free_disk_bytes: int = 0
    total_disk_bytes: int = 0
    interval_minutes: int = DEFAULT_STATUS_EMAIL_INTERVAL_MINUTES
    resource_summary: str = ""
    recent_completed: list[str] = field(default_factory=list)
    recent_errors: list[str] = field(default_factory=list)
    server_notes: list[str] = field(default_factory=list)


def build_status_email_subject(snap: StatusSnapshot) -> str:
    tag = snap.event_type.upper()
    delta = f" (+{snap.done_delta_last_hour}/hr)" if snap.done_delta_last_hour > 0 else ""
    return (
        f"[M365 PST Backup | {tag}] "
        f"{snap.done_total}/{snap.total_mailboxes} Done{delta} | "
        f"{snap.uploaded_gdrive_total} Uploaded | "
        f"{snap.pending_total} Pending | Server: {snap.server_name}"
    )


def build_status_email_html(snap: StatusSnapshot) -> str:
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    esc = html.escape
    pct = (
        f"{(snap.done_total / snap.total_mailboxes) * 100:.1f}%"
        if snap.total_mailboxes > 0
        else "0.0%"
    )
    disk_txt = (
        f"{format_bytes(snap.free_disk_bytes)} free of {format_bytes(snap.total_disk_bytes)}"
        if snap.total_disk_bytes > 0
        else "N/A"
    )
    batch_txt = (
        f"Batch {snap.current_batch} / {snap.total_batches}"
        if snap.total_batches > 0
        else "—"
    )

    recent_html = (
        "<ul>" + "".join(f"<li>{esc(x)}</li>" for x in snap.recent_completed[-10:]) + "</ul>"
        if snap.recent_completed
        else "<p style='color:#64748b'>None yet in this session.</p>"
    )
    errors_html = (
        "<ul style='color:#b91c1c'>"
        + "".join(f"<li>{esc(x)}</li>" for x in snap.recent_errors[-10:])
        + "</ul>"
        if snap.recent_errors
        else "<p style='color:#166534'>No errors recorded.</p>"
    )
    notes_html = (
        "<ul>" + "".join(f"<li>{esc(x)}</li>" for x in snap.server_notes[:6]) + "</ul>"
        if snap.server_notes
        else ""
    )

    return f"""<!DOCTYPE html>
<html>
<body style="font-family:Segoe UI,Arial,sans-serif;color:#0f172a;background:#f8fafc;padding:18px;">
  <div style="max-width:680px;margin:0 auto;background:#ffffff;border:1px solid #cbd5e1;border-radius:10px;overflow:hidden;">
    <div style="background:#0f2942;color:#ffffff;padding:16px 20px;">
      <div style="font-size:18px;font-weight:bold;">M365 Mailbox PST Backup — {esc(snap.event_type)}</div>
      <div style="font-size:12px;color:#93c5fd;margin-top:4px;">
        Server: <b>{esc(snap.server_name)}</b> &nbsp;|&nbsp; Operator: {esc(snap.operator_email)} &nbsp;|&nbsp; {esc(now_str)}
      </div>
    </div>
    <div style="padding:18px 20px;">
      <table style="width:100%;border-collapse:collapse;margin-bottom:16px;font-size:13px;">
        <tr>
          <td style="padding:10px;border:1px solid #e2e8f0;background:#f1f5f9;"><b>Progress</b><br><span style="font-size:18px;color:#1d5fa7;font-weight:bold;">{snap.done_total} / {snap.total_mailboxes} ({pct})</span><br><span style="color:#475569;">+{snap.done_delta_last_hour} in last hour</span></td>
          <td style="padding:10px;border:1px solid #e2e8f0;background:#f0fdf4;"><b>Uploaded to Google Drive</b><br><span style="font-size:18px;color:#15803d;font-weight:bold;">{snap.uploaded_gdrive_total}</span><br><span style="color:#475569;">+{snap.uploaded_delta_last_hour}/hr • Freed {format_bytes(snap.upload_freed_bytes)}</span></td>
          <td style="padding:10px;border:1px solid #e2e8f0;background:#fffbeb;"><b>Pending / Failed</b><br><span style="font-size:18px;color:#b45309;font-weight:bold;">{snap.pending_total} pending</span><br><span style="color:#b91c1c;">{snap.failed_total} failed</span></td>
        </tr>
      </table>

      <table style="width:100%;border-collapse:collapse;font-size:13px;margin-bottom:14px;">
        <tr><td style="padding:6px 8px;border-bottom:1px solid #e2e8f0;width:190px;color:#475569;"><b>Current Phase</b></td><td style="padding:6px 8px;border-bottom:1px solid #e2e8f0;">{esc(snap.phase_label or 'Running')}</td></tr>
        <tr><td style="padding:6px 8px;border-bottom:1px solid #e2e8f0;color:#475569;"><b>Active Batch / Mailbox</b></td><td style="padding:6px 8px;border-bottom:1px solid #e2e8f0;">{esc(batch_txt)} &nbsp;•&nbsp; {esc(snap.active_mailbox or 'Idle / Between batches')}</td></tr>
        <tr><td style="padding:6px 8px;border-bottom:1px solid #e2e8f0;color:#475569;"><b>Google Drive Queue</b></td><td style="padding:6px 8px;border-bottom:1px solid #e2e8f0;">{snap.upload_queue_pending} queued • Active: {esc(snap.upload_active_file or 'Idle')} • Upload errors: {snap.upload_failed_count}</td></tr>
        <tr><td style="padding:6px 8px;border-bottom:1px solid #e2e8f0;color:#475569;"><b>Destination Disk</b></td><td style="padding:6px 8px;border-bottom:1px solid #e2e8f0;">{esc(snap.destination_dir)} ({esc(disk_txt)})</td></tr>
        {f'<tr><td style="padding:6px 8px;border-bottom:1px solid #e2e8f0;color:#475569;"><b>Server Resources</b></td><td style="padding:6px 8px;border-bottom:1px solid #e2e8f0;">{esc(snap.resource_summary)}</td></tr>' if snap.resource_summary else ''}
        <tr><td style="padding:6px 8px;border-bottom:1px solid #e2e8f0;color:#475569;"><b>Run Uptime</b></td><td style="padding:6px 8px;border-bottom:1px solid #e2e8f0;">{esc(format_duration(snap.elapsed_seconds))}</td></tr>
      </table>

      <h4 style="margin:12px 0 6px 0;color:#0f2942;">Recently Completed / Uploaded</h4>
      {recent_html}

      <h4 style="margin:12px 0 6px 0;color:#0f2942;">Recent Errors</h4>
      {errors_html}

      {f'<h4 style="margin:12px 0 6px 0;color:#0f2942;">Server Health Notes</h4>{notes_html}' if notes_html else ''}

      <div style="margin-top:16px;padding:10px 12px;background:#eff6ff;border-radius:6px;font-size:12px;color:#1e3a8a;">
        <b>Heartbeat Monitor:</b> This report sends automatically every {snap.interval_minutes} minute(s) while M365 Mailbox PST Downloader is active.
        If you do not receive the next report within ~{snap.interval_minutes + 5} minutes, check server <b>{esc(snap.server_name)}</b>.
      </div>
    </div>
  </div>
</body>
</html>"""


def send_outlook_status_email(
    to_email: str,
    subject: str,
    html_body: str,
    outlook_factory: Optional[Callable[[], Any]] = None,
    on_log: Optional[Callable[[str], None]] = None,
) -> tuple[bool, str]:
    """Send an HTML status email via the signed-in Classic Outlook COM profile."""
    recipient = (to_email or "").strip()
    if not recipient or "@" not in recipient:
        return False, "No valid recipient email address configured."

    if os.name != "nt" and outlook_factory is None:
        return False, "Outlook COM email requires Windows."

    def _log(msg: str) -> None:
        safe = redact_secrets(msg)
        logger.info(safe)
        if on_log:
            on_log(safe)

    # Retry up to 3 times in case Outlook is temporarily mid-restart between batches
    last_err = ""
    for attempt in range(1, 4):
        pythoncom = None
        if outlook_factory is None:
            import pythoncom as _pythoncom

            pythoncom = _pythoncom
            pythoncom.CoInitialize()
        try:
            with OutlookPSTExporter._store_lock:
                if outlook_factory is not None:
                    app = outlook_factory()
                else:
                    import win32com.client

                    try:
                        app = win32com.client.GetActiveObject("Outlook.Application")
                    except Exception:
                        app = win32com.client.Dispatch("Outlook.Application")

                mail = app.CreateItem(OL_MAIL_ITEM)
                mail.To = recipient
                mail.Subject = subject
                mail.HTMLBody = html_body
                mail.Send()
            _log(f"[Hourly Email ✓] Sent status report to {recipient}: {subject}")
            return True, f"Sent status email to {recipient}."
        except Exception as exc:
            last_err = str(exc)
            if attempt < 3:
                time.sleep(5.0)
                continue
        finally:
            if pythoncom is not None:
                pythoncom.CoUninitialize()

    msg = f"Could not send Outlook status email to {recipient}: {last_err}"
    _log(f"[Hourly Email WARNING] {msg}")
    return False, msg


def get_disk_usage_safe(path_str: str) -> tuple[int, int]:
    try:
        p = Path(path_str)
        while not p.exists() and p.parent != p:
            p = p.parent
        u = shutil.disk_usage(str(p))
        return int(u.free), int(u.total)
    except OSError:
        return 0, 0


class HourlyStatusReporter:
    """Daemon scheduler that sends an Outlook status report every N minutes (default 60)."""

    def __init__(
        self,
        to_email: str = DEFAULT_STATUS_EMAIL_TO,
        interval_minutes: int = DEFAULT_STATUS_EMAIL_INTERVAL_MINUTES,
        snapshot_provider: Optional[Callable[[str], StatusSnapshot]] = None,
        outlook_factory: Optional[Callable[[], Any]] = None,
        on_log: Optional[Callable[[str], None]] = None,
    ) -> None:
        self.to_email = (to_email or DEFAULT_STATUS_EMAIL_TO).strip()
        self.interval_minutes = max(5, int(interval_minutes or DEFAULT_STATUS_EMAIL_INTERVAL_MINUTES))
        self._snapshot_provider = snapshot_provider
        self._outlook_factory = outlook_factory
        self._on_log = on_log

        self._stop_event = threading.Event()
        self._thread: Optional[threading.Thread] = None
        self._last_done_count = 0
        self._last_uploaded_count = 0
        self._lock = threading.RLock()

    def send_now(self, event_type: str = "HOURLY HEARTBEAT") -> tuple[bool, str]:
        if not self._snapshot_provider:
            return False, "No status snapshot provider configured."
        with self._lock:
            snap = self._snapshot_provider(event_type)
            snap.interval_minutes = self.interval_minutes
            if not snap.server_name:
                snap.server_name = socket.gethostname()
            if event_type == "HOURLY HEARTBEAT":
                snap.done_delta_last_hour = max(0, snap.done_total - self._last_done_count)
                snap.uploaded_delta_last_hour = max(
                    0, snap.uploaded_gdrive_total - self._last_uploaded_count
                )
            self._last_done_count = snap.done_total
            self._last_uploaded_count = snap.uploaded_gdrive_total

        subject = build_status_email_subject(snap)
        body = build_status_email_html(snap)
        return send_outlook_status_email(
            to_email=self.to_email,
            subject=subject,
            html_body=body,
            outlook_factory=self._outlook_factory,
            on_log=self._on_log,
        )

    def start(self, send_startup_report: bool = True) -> None:
        with self._lock:
            if self._thread is not None and self._thread.is_alive():
                return
            self._stop_event.clear()

            if self._snapshot_provider:
                init_snap = self._snapshot_provider("STARTED")
                self._last_done_count = init_snap.done_total
                self._last_uploaded_count = init_snap.uploaded_gdrive_total

            def _loop() -> None:
                if send_startup_report and not self._stop_event.is_set():
                    self.send_now("STARTED")
                interval_sec = self.interval_minutes * 60.0
                while not self._stop_event.wait(interval_sec):
                    self.send_now("HOURLY HEARTBEAT")

            self._thread = threading.Thread(
                target=_loop, name="m365-hourly-email", daemon=True
            )
            self._thread.start()

    def stop(self, send_final_report: bool = False, final_label: str = "COMPLETED") -> None:
        self._stop_event.set()
        if send_final_report:
            self.send_now(final_label)
