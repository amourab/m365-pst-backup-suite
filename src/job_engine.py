"""Multi-threaded mailbox export job engine with pause/resume/cancel, retries, and reports.

Section 4.3 & Section 8 requirements:
- Work queue of one job per selected mailbox, processed by ThreadPoolExecutor
  (default 3 concurrent mailboxes, configurable in Settings).
- Each mailbox job is independent: one failing mailbox never stops the others.
- Pause, resume, and cancel for the whole job; cancelling stops cleanly and records
  what finished.
- Automatic retry with exponential backoff for transient errors.
- Pre-flight disk-space check before starting.
- Per-run log file (with full tracebacks) and summary report at the end; GUI receives
  only clear, actionable operator messages (no bare tracebacks).
"""

from __future__ import annotations

import concurrent.futures
import csv
import logging
import shutil
import threading
import time
import traceback
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Callable, Optional

from src.auth import GraphPermissionError, SignInExpiredError
from src.config import (
    DEFAULT_AUTO_RETRY_PASSES,
    DEFAULT_CONCURRENT_MAILBOXES,
    DEFAULT_DELEGATE_BATCH_SIZE,
    DEFAULT_DELEGATION_SETTLE_SECONDS,
    DEFAULT_GDRIVE_FOLDER_URL,
    DEFAULT_OPERATOR_EMAIL,
    DISK_SAFETY_MARGIN_BYTES,
    ENGINE_GRAPH_EML,
    ENGINE_OUTLOOK_PST,
    FALLBACK_MAILBOX_ESTIMATE_BYTES,
    MODE_FULL,
    MODE_INCREMENTAL,
    MODE_RECENT,
    RETRY_MODE_AUTO,
    RETRY_MODE_MANUAL,
    SecretRedactingFilter,
    format_bytes,
    format_duration,
    get_logs_dir,
    redact_secrets,
)
from src.delegation import DelegationProgress, PersistentEXOSession
from src.graph_client import (
    CancelledError,
    DiskFullError,
    GraphClient,
    GraphExportError,
    MailboxExportResult,
    MailboxInfo,
    MailboxNotFoundError,
    MailboxProgress,
)
from src.outlook_export import (
    OutlookExportError,
    OutlookPSTExporter,
    OutlookUnavailableError,
)
from src.state_store import StateStore

logger = logging.getLogger("m365_pst.job_engine")


@dataclass
class DiskSpaceCheckResult:
    """Result of the pre-flight destination disk-space check."""

    destination: str
    free_bytes: int
    estimated_bytes: int
    is_low_space: bool
    message: str


@dataclass
class CheckpointInfo:
    """Snapshot emitted when the 100-account (or GB cap) checkpoint pauses for disk cleanup."""

    cycle_number: int
    backed_up_in_cycle: int
    checkpoint_limit: int
    cycle_bytes_written: int
    total_done_overall: int
    remaining_pending: int
    destination_dir: str
    reason: str = "account_checkpoint"  # account_checkpoint | size_limit
    inventory_txt: str = ""
    inventory_csv: str = ""


@dataclass
class OverallProgress:
    """Overall job progress across all selected mailboxes."""

    total_mailboxes: int
    completed_mailboxes: int
    succeeded_mailboxes: int
    failed_mailboxes: int
    cancelled_mailboxes: int
    active_mailboxes: int
    total_items_exported: int
    total_bytes_written: int
    paused: bool = False
    cancelled: bool = False
    pending_mailboxes: int = 0
    skipped_done_mailboxes: int = 0
    batch_limit_bytes: int = 0
    batch_limit_reached: bool = False
    retry_pass: int = 0
    # v2.0 Wave Pipeline telemetry
    current_batch: int = 0
    total_batches: int = 0
    batch_size: int = DEFAULT_DELEGATE_BATCH_SIZE
    cycle_number: int = 1
    cycle_backed_up: int = 0
    checkpoint_accounts: int = 0
    waiting_for_continue: bool = False
    phase_label: str = ""


@dataclass
class RunSummary:
    """Final run summary shown on the GUI Summary screen and written to disk."""

    run_id: str
    mode: str
    engine: str
    destination: str
    started_at: str
    finished_at: str
    duration_seconds: float
    status: str  # completed, completed_with_errors, cancelled, batch_limit_reached
    results: list[MailboxExportResult] = field(default_factory=list)
    log_file: str = ""
    summary_file: str = ""
    csv_report_file: str = ""
    checkpoint_file: str = ""
    batch_limit_bytes: int = 0
    batch_limit_reached: bool = False

    @property
    def total_mailboxes(self) -> int:
        return len(self.results)

    @property
    def succeeded(self) -> list[MailboxExportResult]:
        return [r for r in self.results if r.status == "completed"]

    @property
    def skipped_done(self) -> list[MailboxExportResult]:
        return [r for r in self.results if r.status == "skipped_done"]

    @property
    def failed(self) -> list[MailboxExportResult]:
        return [r for r in self.results if r.status == "failed"]

    @property
    def pending_list(self) -> list[MailboxExportResult]:
        return [r for r in self.results if r.status == "pending"]

    @property
    def cancelled_list(self) -> list[MailboxExportResult]:
        return [r for r in self.results if r.status == "cancelled"]

    @property
    def total_items(self) -> int:
        return sum(r.items_exported for r in self.results)

    @property
    def total_bytes(self) -> int:
        return sum(r.bytes_written for r in self.results)


def preflight_disk_check(
    destination_dir: Path,
    mailboxes: list[MailboxInfo],
    mode: str,
    engine: str,
    state_store: StateStore,
    graph_client: Optional[GraphClient] = None,
) -> DiskSpaceCheckResult:
    """Estimate total export size where possible and warn if destination drive looks too small."""
    check_path = destination_dir
    while not check_path.exists() and check_path.parent != check_path:
        check_path = check_path.parent

    try:
        usage = shutil.disk_usage(str(check_path))
        free_bytes = int(usage.free)
    except OSError:
        return DiskSpaceCheckResult(
            destination=str(destination_dir),
            free_bytes=0,
            estimated_bytes=0,
            is_low_space=True,
            message=(
                f"Could not read free disk space for '{destination_dir}'. "
                "Verify the drive or folder is connected and writable before continuing."
            ),
        )

    mode_factor = 1.0
    if mode == MODE_RECENT:
        mode_factor = 0.25
    elif mode == MODE_INCREMENTAL:
        mode_factor = 0.15

    total_est = 0
    for idx, mb in enumerate(mailboxes):
        est = mb.estimated_bytes
        if est is None:
            prior = state_store.get_mailbox_state(mb.address)
            if prior and prior.total_bytes > 0:
                est = int(prior.total_bytes * mode_factor)
        if est is None and engine == ENGINE_GRAPH_EML and graph_client is not None and len(mailboxes) <= 10 and idx < 10:
            queried = graph_client.estimate_mailbox_bytes(mb.address)
            if queried is not None:
                est = int(queried * mode_factor)
        if est is None:
            est = int(FALLBACK_MAILBOX_ESTIMATE_BYTES * mode_factor)
        total_est += max(1024 * 1024, est)

    required_with_margin = total_est + DISK_SAFETY_MARGIN_BYTES
    is_low = free_bytes < required_with_margin

    if is_low:
        msg = (
            f"Low disk space warning on '{destination_dir}': "
            f"{format_bytes(free_bytes)} free, estimated need ~{format_bytes(total_est)} "
            f"(plus {format_bytes(DISK_SAFETY_MARGIN_BYTES)} safety margin) "
            f"for {len(mailboxes)} mailbox(es)."
        )
    else:
        msg = (
            f"Disk space OK: {format_bytes(free_bytes)} free "
            f"(estimated ~{format_bytes(total_est)} for {len(mailboxes)} mailbox(es))."
        )

    return DiskSpaceCheckResult(
        destination=str(destination_dir),
        free_bytes=free_bytes,
        estimated_bytes=total_est,
        is_low_space=is_low,
        message=msg,
    )


def format_operator_error(mailbox: str, exc: Exception) -> str:
    """Convert any exception into a clear operator message (never a bare traceback).

    Always states: which mailbox, what happened, and what to do next (Section 8).
    """
    if isinstance(
        exc,
        (
            GraphPermissionError,
            SignInExpiredError,
            MailboxNotFoundError,
            DiskFullError,
            GraphExportError,
            OutlookUnavailableError,
            OutlookExportError,
        ),
    ):
        msg = redact_secrets(str(exc))
        if mailbox and mailbox.lower() not in msg.lower():
            return f"Mailbox '{mailbox}': {msg}"
        return msg

    return redact_secrets(
        f"Mailbox '{mailbox}': Export stopped unexpectedly ({type(exc).__name__}: {exc}). "
        "Open the run log file for full diagnostic details, then click 'Retry failed'."
    )


def write_done_pending_inventory(
    all_mailboxes: list[MailboxInfo],
    state_store: StateStore,
    output_dir: Path,
) -> tuple[Path, Path]:
    """Write a complete DONE vs PENDING vs FAILED inventory report for all known accounts."""
    output_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    txt_path = output_dir / f"accounts_done_pending_{stamp}.txt"
    csv_path = output_dir / f"accounts_done_pending_{stamp}.csv"

    states = state_store.get_all_mailbox_states()
    done_rows: list[tuple[MailboxInfo, Optional[object]]] = []
    pending_rows: list[tuple[MailboxInfo, Optional[object]]] = []
    failed_rows: list[tuple[MailboxInfo, Optional[object]]] = []

    for mb in all_mailboxes:
        st = states.get(mb.address.lower())
        tag = st.status_tag if st else "pending"
        if tag == "done":
            done_rows.append((mb, st))
        elif tag == "failed":
            failed_rows.append((mb, st))
        else:
            pending_rows.append((mb, st))

    lines = [
        "========================================================================",
        f"  M365 Mailbox Backup Inventory — DONE vs PENDING ({stamp} UTC)",
        "========================================================================",
        f"Total accounts:  {len(all_mailboxes)}",
        f"DONE:            {len(done_rows)}",
        f"PENDING:         {len(pending_rows)}",
        f"FAILED:          {len(failed_rows)}",
        "",
        f"--- DONE ACCOUNTS ({len(done_rows)}) ---",
    ]
    for mb, st in done_rows:
        date_s = st.last_successful_run[:10] if st and st.last_successful_run else "—"
        sz = format_bytes(st.total_bytes) if st else "0 B"
        items = st.items_exported if st else 0
        lines.append(f"  [DONE]    {mb.address:<38} | {mb.display_name} | {date_s} | {items:,} items | {sz}")

    lines.append("")
    lines.append(f"--- PENDING ACCOUNTS ({len(pending_rows)}) ---")
    for mb, _ in pending_rows:
        lines.append(f"  [PENDING] {mb.address:<38} | {mb.display_name}")

    if failed_rows:
        lines.append("")
        lines.append(f"--- FAILED ACCOUNTS ({len(failed_rows)}) ---")
        for mb, st in failed_rows:
            err = (st.last_error or "") if st else ""
            lines.append(f"  [FAILED]  {mb.address:<38} | {mb.display_name} | {err}")

    txt_path.write_text("\n".join(lines) + "\n", encoding="utf-8")

    with open(csv_path, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(["status", "mailbox", "display_name", "last_export_utc", "items_exported", "size_bytes", "size_human", "last_output", "last_error"])
        for status_lbl, group in (("DONE", done_rows), ("PENDING", pending_rows), ("FAILED", failed_rows)):
            for mb, st in group:
                w.writerow([
                    status_lbl,
                    mb.address,
                    mb.display_name,
                    (st.last_successful_run or "") if st else "",
                    st.items_exported if st else 0,
                    st.total_bytes if st else 0,
                    format_bytes(st.total_bytes) if st else "0 B",
                    (st.last_output_path or "") if st else "",
                    (st.last_error or "") if st else "",
                ])

    return txt_path, csv_path


class JobEngine:
    """Orchestrates concurrent per-mailbox backup jobs with clean lifecycle controls."""

    def __init__(
        self,
        state_store: StateStore,
        graph_client: Optional[GraphClient] = None,
        outlook_exporter: Optional[OutlookPSTExporter] = None,
        concurrent_mailboxes: int = DEFAULT_CONCURRENT_MAILBOXES,
        auto_fallback_to_outlook: bool = True,
        logs_dir: Optional[Path] = None,
        batch_limit_bytes: int = 0,
        skip_already_done: bool = True,
        retry_mode: str = RETRY_MODE_AUTO,
        auto_retry_passes: int = DEFAULT_AUTO_RETRY_PASSES,
        # v2.0 Wave Pipeline: delegate N accounts -> download those N -> pause every M accounts
        auto_delegate_batches: bool = False,
        operator_email: str = DEFAULT_OPERATOR_EMAIL,
        delegate_batch_size: int = DEFAULT_DELEGATE_BATCH_SIZE,
        checkpoint_accounts: int = 0,
        revoke_after_batch: bool = False,
        delegation_settle_seconds: int = DEFAULT_DELEGATION_SETTLE_SECONDS,
        exo_session_factory: Optional[Callable[[], object]] = None,
        upload_queue: Optional[object] = None,
        resource_manager: Optional[object] = None,
        auto_sanitize: bool = True,
        sync_online_gdrive_records: bool = True,
        gdrive_folder_url: str = DEFAULT_GDRIVE_FOLDER_URL,
        sort_smallest_first: bool = True,
        remote_inventory_provider: Optional[Callable[[], object]] = None,
    ) -> None:
        self.state_store = state_store
        self.graph_client = graph_client
        self.outlook_exporter = outlook_exporter
        self.concurrent_mailboxes = max(1, int(concurrent_mailboxes))
        self.auto_fallback_to_outlook = auto_fallback_to_outlook
        self.logs_dir = logs_dir or get_logs_dir()
        self.batch_limit_bytes = max(0, int(batch_limit_bytes))
        self.skip_already_done = bool(skip_already_done)
        self.retry_mode = retry_mode if retry_mode in (RETRY_MODE_AUTO, RETRY_MODE_MANUAL) else RETRY_MODE_AUTO
        self.auto_retry_passes = max(0, int(auto_retry_passes))
        self.auto_delegate_batches = bool(auto_delegate_batches)
        self.operator_email = (operator_email or DEFAULT_OPERATOR_EMAIL).strip()
        self.delegate_batch_size = max(1, int(delegate_batch_size))
        self.checkpoint_accounts = max(0, int(checkpoint_accounts))
        self.revoke_after_batch = bool(revoke_after_batch)
        self.delegation_settle_seconds = max(0, int(delegation_settle_seconds))
        self.exo_session_factory = exo_session_factory
        self.upload_queue = upload_queue
        self.resource_manager = resource_manager
        self.auto_sanitize = bool(auto_sanitize)
        self.sync_online_gdrive_records = bool(sync_online_gdrive_records)
        self.gdrive_folder_url = (gdrive_folder_url or DEFAULT_GDRIVE_FOLDER_URL).strip()
        self.sort_smallest_first = bool(sort_smallest_first)
        self.remote_inventory_provider = remote_inventory_provider

        self._pause_event = threading.Event()
        self._cancel_event = threading.Event()
        self._batch_limit_event = threading.Event()
        self._waiting_checkpoint_event = threading.Event()
        self._continue_event = threading.Event()
        self._lock = threading.RLock()
        self._running = False
        self._thread: Optional[threading.Thread] = None
        self._live_telemetry: dict[str, object] = {}

    def get_live_telemetry(self) -> dict[str, object]:
        with self._lock:
            return dict(self._live_telemetry)

    @property
    def is_running(self) -> bool:
        with self._lock:
            return self._running

    @property
    def is_paused(self) -> bool:
        return self._pause_event.is_set()

    @property
    def is_waiting_for_continue(self) -> bool:
        return self._waiting_checkpoint_event.is_set()

    def pause(self) -> None:
        """Pause all active mailbox workers cleanly."""
        self._pause_event.set()

    def resume(self) -> None:
        """Resume paused mailbox workers."""
        self._pause_event.clear()

    def continue_after_checkpoint(self) -> None:
        """Resume next 100-account cycle after operator has cut/cleared PST files."""
        self._waiting_checkpoint_event.clear()
        self._batch_limit_event.clear()
        self._continue_event.set()

    def cancel(self) -> None:
        """Request clean cancellation across all workers."""
        self._cancel_event.set()
        self._pause_event.clear()
        self._waiting_checkpoint_event.clear()
        self._continue_event.set()

    def run_sync(
        self,
        mailboxes: list[MailboxInfo],
        destination_dir: Path,
        mode: str = MODE_FULL,
        engine: str = ENGINE_OUTLOOK_PST,
        date_from: Optional[datetime] = None,
        date_to: Optional[datetime] = None,
        on_mailbox_progress: Optional[Callable[[MailboxProgress], None]] = None,
        on_overall_progress: Optional[Callable[[OverallProgress], None]] = None,
        on_log: Optional[Callable[[str], None]] = None,
        on_error: Optional[Callable[[str, str], None]] = None,
        on_checkpoint: Optional[Callable[[CheckpointInfo], None]] = None,
    ) -> RunSummary:
        """Execute a full batch of mailbox exports synchronously and return RunSummary."""
        with self._lock:
            if self._running:
                raise RuntimeError("An export job is already running.")
            self._running = True
            self._pause_event.clear()
            self._cancel_event.clear()
            self._batch_limit_event.clear()
            self._waiting_checkpoint_event.clear()
            self._continue_event.clear()

        run_started_dt = datetime.now(timezone.utc)
        run_id = run_started_dt.strftime("%Y%m%d_%H%M%S")
        started_mono = time.monotonic()

        self.logs_dir.mkdir(parents=True, exist_ok=True)
        run_log_path = self.logs_dir / f"run_{run_id}.log"
        run_logger, run_handler = self._attach_run_logger(run_id, run_log_path)

        destination_dir.mkdir(parents=True, exist_ok=True)
        self.state_store.record_run_start(
            run_id=run_id,
            mode=mode,
            engine=engine,
            destination=str(destination_dir),
            mailboxes_total=len(mailboxes),
        )

        progress_lock = threading.RLock()
        completed_count = 0
        succeeded_count = 0
        skipped_done_count = 0
        failed_count = 0
        cancelled_count = 0
        pending_count = 0
        current_retry_pass = 0
        current_batch = 0
        total_batches = 0
        cycle_number = 1
        cycle_backed_up = 0
        cycle_bytes = 0
        phase_label = "Initializing..."
        active_set: set[str] = set()
        live_items: dict[str, int] = {}
        live_bytes: dict[str, int] = {}
        results_by_mailbox: dict[str, MailboxExportResult] = {}
        recent_completed: list[str] = []
        recent_errors: list[str] = []
        server_stats_by_mb: dict[str, dict[str, int]] = {}
        exo_session: Optional[object] = None

        def _sync_telemetry_locked() -> None:
            with self._lock:
                self._live_telemetry = {
                    "started_mono": started_mono,
                    "phase_label": phase_label,
                    "current_batch": current_batch,
                    "total_batches": total_batches,
                    "active_mailbox": next(iter(active_set), ""),
                    "recent_completed": list(recent_completed[-15:]),
                    "recent_errors": list(recent_errors[-15:]),
                }

        def _log(msg: str, level: int = logging.INFO) -> None:
            safe = redact_secrets(msg)
            run_logger.log(level, safe)
            if on_log:
                on_log(safe)

        def _check_batch_limit_locked() -> None:
            if self.batch_limit_bytes <= 0 or self._batch_limit_event.is_set():
                return
            downloaded = cycle_bytes if (self.auto_delegate_batches or self.checkpoint_accounts > 0) else sum(live_bytes.values())
            if downloaded >= self.batch_limit_bytes:
                self._batch_limit_event.set()
                _log(
                    f"[BATCH LIMIT] Downloaded {format_bytes(downloaded)} — reached configured "
                    f"stop limit of {format_bytes(self.batch_limit_bytes)}. Finishing active "
                    "mailbox(es) cleanly so you can archive files and free disk space."
                )

        def _emit_overall() -> None:
            with progress_lock:
                _sync_telemetry_locked()
            if not on_overall_progress:
                return
            with progress_lock:
                on_overall_progress(
                    OverallProgress(
                        total_mailboxes=len(mailboxes),
                        completed_mailboxes=completed_count,
                        succeeded_mailboxes=succeeded_count,
                        failed_mailboxes=failed_count,
                        cancelled_mailboxes=cancelled_count,
                        active_mailboxes=len(active_set),
                        total_items_exported=sum(live_items.values()),
                        total_bytes_written=sum(live_bytes.values()),
                        paused=self._pause_event.is_set(),
                        cancelled=self._cancel_event.is_set(),
                        pending_mailboxes=pending_count,
                        skipped_done_mailboxes=skipped_done_count,
                        batch_limit_bytes=self.batch_limit_bytes,
                        batch_limit_reached=self._batch_limit_event.is_set(),
                        retry_pass=current_retry_pass,
                        current_batch=current_batch,
                        total_batches=total_batches,
                        batch_size=self.delegate_batch_size,
                        cycle_number=cycle_number,
                        cycle_backed_up=cycle_backed_up,
                        checkpoint_accounts=self.checkpoint_accounts,
                        waiting_for_continue=self._waiting_checkpoint_event.is_set(),
                        phase_label=phase_label,
                    )
                )

        def _handle_mb_progress(prog: MailboxProgress) -> None:
            with progress_lock:
                if prog.status != "skipped_done":
                    live_items[prog.mailbox] = prog.items_done
                    live_bytes[prog.mailbox] = prog.bytes_written
                    _check_batch_limit_locked()
                if self._pause_event.is_set() and prog.status == "running":
                    prog.status = "paused"
            if on_mailbox_progress:
                on_mailbox_progress(prog)
            _emit_overall()

        # Pre-run automatic sanitization: detach orphaned Outlook PST mounts, clean probes/temp,
        # rescue valid completed PSTs, and quarantine empty 265 KB / corrupt stubs BEFORE scanning!
        if self.auto_sanitize:
            if (
                engine == ENGINE_OUTLOOK_PST
                and self.outlook_exporter is not None
                and hasattr(self.outlook_exporter, "sanitize_outlook_mounted_psts")
                and getattr(self.outlook_exporter, "_outlook_factory", None) is None
            ):
                try:
                    self.outlook_exporter.sanitize_outlook_mounted_psts(destination_dir, on_log=_log)
                except Exception:
                    pass
            try:
                self.state_store.sanitize_destination_folder(destination_dir, on_log=_log)
            except Exception as san_exc:
                _log(f"[Sanitize Note] Pre-run cleanup skipped: {san_exc}")

        # Apply compute/network resource optimization & check connectivity
        if self.resource_manager is not None:
            try:
                if hasattr(self.resource_manager, "apply_export_priorities"):
                    ok_prio, ol_cnt = self.resource_manager.apply_export_priorities()
                    if ok_prio:
                        _log(
                            f"[Resources] Priority optimization active (App + {ol_cnt} Outlook process(es) "
                            "set ABOVE_NORMAL; rclone set BELOW_NORMAL with adaptive bandwidth)."
                        )
                if hasattr(self.resource_manager, "sample_snapshot"):
                    snap = self.resource_manager.sample_snapshot(
                        destination_dir=destination_dir, probe_network=True
                    )
                    _log(f"[Resources] {snap.format_compact()}")
                if hasattr(self.resource_manager, "wait_for_network_ready"):
                    self.resource_manager.wait_for_network_ready(
                        cancel_event=self._cancel_event, max_wait_seconds=120.0
                    )
            except Exception as res_exc:
                _log(f"[Resources Note] {res_exc}")

        # Check ONLINE Google Drive records (read-only) BEFORE building queue so any account already
        # uploaded to Google Drive is ALWAYS skipped without duplicating work!
        if self.skip_already_done and mode == MODE_FULL and self.sync_online_gdrive_records:
            try:
                from src.cloud_manager_core import (
                    PROVIDER_GDRIVE,
                    CloudStorageClient,
                    sync_ledger_from_drive,
                )
                from src.gdrive_uploader import is_gdrive_connected

                remote_inv = None
                if self.remote_inventory_provider is not None:
                    remote_inv = self.remote_inventory_provider()
                elif (
                    getattr(self.outlook_exporter, "_outlook_factory", None) is None
                    and self.exo_session_factory is None
                    and is_gdrive_connected()[0]
                ):
                    phase_label = "Checking Google Drive online records to avoid duplicate downloads..."
                    _emit_overall()
                    gd_client = CloudStorageClient(
                        state_store=self.state_store,
                        provider=PROVIDER_GDRIVE,
                        gdrive_folder_url=self.gdrive_folder_url,
                    )
                    remote_inv = gd_client.inspect_remote_inventory(
                        include_quota=False, cancel_event=self._cancel_event
                    )

                if remote_inv is not None and not getattr(remote_inv, "error", ""):
                    valid_n = len(getattr(remote_inv, "valid_files", [])) + len(
                        getattr(remote_inv, "duplicate_files", [])
                    )
                    synced_n = sync_ledger_from_drive(
                        remote_inv, destination_dir, self.state_store, on_log=_log
                    )
                    if synced_n > 0 or valid_n > 0:
                        _log(
                            f"[Google Drive Online ✓] Verified {synced_n} account(s) already online "
                            f"in Google Drive ({format_bytes(getattr(remote_inv, 'total_bytes', 0))}) — "
                            "all uploaded accounts will be skipped automatically."
                        )
                elif remote_inv is not None and getattr(remote_inv, "error", ""):
                    _log(
                        f"[Google Drive Online Note] Could not check online records ({remote_inv.error}); "
                        "continuing with local DB & ledger."
                    )
            except Exception as gd_sync_exc:
                _log(f"[Google Drive Online Note] Skipped online check: {gd_sync_exc}")

        # Scan destination folder (including subfolders & portable _completed_accounts.json ledger)
        # so accounts already backed up (or cut/moved after completion) are ALWAYS avoided!
        if self.skip_already_done and mode == MODE_FULL:
            found_prev = self.state_store.scan_destination_for_existing_backups(
                destination_dir, recursive=True
            )
            if found_prev:
                _log(
                    f"Detected {len(found_prev)} completed backup(s) in '{destination_dir}' "
                    "(files/subfolders/ledger); all already-DONE accounts will be avoided automatically."
                )
        prior_states = self.state_store.get_all_mailbox_states()

        # Start background Google Drive upload queue (and sweep any existing 100%-complete PSTs!)
        if self.upload_queue is not None:
            try:
                self.upload_queue.start()
                self.upload_queue.enqueue_existing_completed_psts()
            except Exception as uq_exc:
                _log(f"[Google Drive WARNING] Could not start background upload queue: {uq_exc}")

        def _run_one(mb: MailboxInfo, is_retry: bool = False) -> MailboxExportResult:
            nonlocal completed_count, succeeded_count, skipped_done_count, failed_count, cancelled_count, pending_count
            mb_started = time.monotonic()

            # Skip mailboxes already backed up in previous runs/versions/Google Drive (Full mode + skip_already_done)
            if not is_retry and self.skip_already_done and mode == MODE_FULL:
                prev = prior_states.get(mb.address.lower())
                if prev and prev.status_tag == "done":
                    sz_txt = format_bytes(prev.total_bytes) if prev.total_bytes > 0 else "verified"
                    where_txt = "on Google Drive" if prev.gdrive_uploaded else "previously"
                    skip_msg = f"Already backed up {where_txt} ({sz_txt}) — skipped"
                    res = MailboxExportResult(
                        mailbox=mb.address,
                        display_name=mb.display_name,
                        engine=prev.last_engine or engine,
                        mode=mode,
                        status="skipped_done",
                        items_exported=0,
                        items_skipped=prev.items_exported,
                        bytes_written=0,
                        output_path=prev.last_output_path or "",
                    )
                    with progress_lock:
                        completed_count += 1
                        skipped_done_count += 1
                        results_by_mailbox[mb.address] = res
                    _handle_mb_progress(
                        MailboxProgress(
                            mailbox=mb.address,
                            display_name=mb.display_name,
                            engine=res.engine,
                            status="skipped_done",
                            items_done=prev.items_exported,
                            items_total=prev.items_exported or None,
                            bytes_written=prev.total_bytes,
                            message=skip_msg,
                        )
                    )
                    _log(f"[{mb.address}] {skip_msg}")
                    return res

            # If cancelled before this queued mailbox started, skip cleanly
            if self._cancel_event.is_set():
                res = MailboxExportResult(
                    mailbox=mb.address,
                    display_name=mb.display_name,
                    engine=engine,
                    mode=mode,
                    status="cancelled",
                )
                with progress_lock:
                    if not is_retry:
                        completed_count += 1
                        cancelled_count += 1
                    results_by_mailbox[mb.address] = res
                _emit_overall()
                return res

            # If the 600 GB (or configured) batch download limit was reached, defer remaining accounts as PENDING
            if self._batch_limit_event.is_set():
                self.state_store.record_mailbox_pending(
                    mb.address, mb.display_name, reason="Batch size cap reached"
                )
                res = MailboxExportResult(
                    mailbox=mb.address,
                    display_name=mb.display_name,
                    engine=engine,
                    mode=mode,
                    status="pending",
                )
                with progress_lock:
                    if not is_retry:
                        completed_count += 1
                        pending_count += 1
                    results_by_mailbox[mb.address] = res
                _handle_mb_progress(
                    MailboxProgress(
                        mailbox=mb.address,
                        display_name=mb.display_name,
                        engine=engine,
                        status="pending",
                        message="Deferred — batch size cap reached (ready for next batch after clearing space)",
                    )
                )
                _log(f"[{mb.address}] Marked PENDING (batch download limit reached).")
                return res

            with progress_lock:
                active_set.add(mb.address)
            if is_retry:
                _handle_mb_progress(
                    MailboxProgress(
                        mailbox=mb.address,
                        display_name=mb.display_name,
                        engine=engine,
                        status="retrying",
                        message=f"Auto-retry pass {current_retry_pass}/{self.auto_retry_passes}...",
                    )
                )
            _emit_overall()

            # Pre-mailbox compute, disk & network guards
            if self.resource_manager is not None and not self._cancel_event.is_set():
                try:
                    if hasattr(self.resource_manager, "wait_for_disk_headroom"):
                        self.resource_manager.wait_for_disk_headroom(
                            destination_dir=destination_dir,
                            upload_queue=self.upload_queue,
                            cancel_event=self._cancel_event,
                        )
                    if (
                        engine == ENGINE_OUTLOOK_PST
                        and self.outlook_exporter is not None
                        and getattr(self.outlook_exporter, "_outlook_factory", None) is None
                        and hasattr(self.resource_manager, "should_recycle_outlook")
                    ):
                        need_rec, ol_mb = self.resource_manager.should_recycle_outlook()
                        if need_rec:
                            _log(
                                f"[Resources] Classic Outlook memory reached {ol_mb:.0f} MB — "
                                "recycling Outlook cleanly to reclaim RAM & unlock completed PSTs..."
                            )
                            self.resource_manager.set_export_active(False)
                            self.outlook_exporter.restart_classic_outlook(
                                on_log=_log, cancel_event=self._cancel_event
                            )
                            if hasattr(self.resource_manager, "apply_export_priorities"):
                                self.resource_manager.apply_export_priorities()
                            if self.upload_queue is not None:
                                if hasattr(self.upload_queue, "requeue_deferred_locked"):
                                    self.upload_queue.requeue_deferred_locked()
                                if hasattr(self.upload_queue, "flush_pending_deletes"):
                                    self.upload_queue.flush_pending_deletes()
                except Exception:
                    pass

            try:
                if self.resource_manager is not None and hasattr(self.resource_manager, "set_export_active"):
                    self.resource_manager.set_export_active(True)
                res = self._execute_single_mailbox(
                    mb=mb,
                    destination_dir=destination_dir,
                    mode=mode,
                    engine=engine,
                    date_from=date_from,
                    date_to=date_to,
                    progress_cb=_handle_mb_progress,
                    log_cb=_log,
                    run_logger=run_logger,
                    expected_server_stats=server_stats_by_mb.get(mb.address.lower()),
                )
            except Exception as exc:
                # Full traceback goes to the log file ONLY (Section 8)
                run_logger.error(
                    "Unhandled error exporting '%s': %s\n%s",
                    mb.address,
                    redact_secrets(str(exc)),
                    redact_secrets(traceback.format_exc()),
                )
                friendly = format_operator_error(mb.address, exc)
                self.state_store.record_mailbox_error(mb.address, friendly, mb.display_name)
                res = MailboxExportResult(
                    mailbox=mb.address,
                    display_name=mb.display_name,
                    engine=engine,
                    mode=mode,
                    status="failed",
                    duration_seconds=time.monotonic() - mb_started,
                    error=friendly,
                )
                _handle_mb_progress(
                    MailboxProgress(
                        mailbox=mb.address,
                        display_name=mb.display_name,
                        engine=engine,
                        status="failed",
                        items_done=live_items.get(mb.address, 0),
                        bytes_written=live_bytes.get(mb.address, 0),
                        message=friendly,
                    )
                )
                if on_error:
                    on_error(mb.address, friendly)
                with progress_lock:
                    recent_errors.append(f"{mb.address}: {friendly[:140]}")
                _log(f"[ERROR] {friendly}", level=logging.ERROR)
            finally:
                if self.resource_manager is not None and hasattr(self.resource_manager, "set_export_active"):
                    self.resource_manager.set_export_active(False)

            # Immediately queue 100%-complete PST for verified Google Drive upload + local cleanup
            if (
                res.status == "completed"
                and res.output_path
                and self.upload_queue is not None
                and not self._cancel_event.is_set()
            ):
                try:
                    self.upload_queue.enqueue(Path(res.output_path), mb.address)
                except Exception as uq_exc:
                    _log(f"[Google Drive WARNING] Could not enqueue '{res.output_path}': {uq_exc}")

            with progress_lock:
                active_set.discard(mb.address)
                if res.status == "completed":
                    recent_completed.append(
                        f"{mb.address} ({res.items_exported:,} items, {format_bytes(res.bytes_written)})"
                    )
                if is_retry:
                    # Update counters if retry flipped a previously failed mailbox to completed
                    if res.status == "completed":
                        failed_count = max(0, failed_count - 1)
                        succeeded_count += 1
                else:
                    completed_count += 1
                    if res.status == "completed":
                        succeeded_count += 1
                    elif res.status == "cancelled":
                        cancelled_count += 1
                    elif res.status == "pending":
                        pending_count += 1
                    else:
                        failed_count += 1
                live_items[mb.address] = res.items_exported
                live_bytes[mb.address] = res.bytes_written
                results_by_mailbox[mb.address] = res
                _check_batch_limit_locked()

            _emit_overall()
            return res

        try:
            cap_desc = (
                format_bytes(self.batch_limit_bytes)
                if self.batch_limit_bytes > 0
                else "unlimited"
            )
            _log(
                f"Starting export run {run_id}: {len(mailboxes)} mailbox(es), "
                f"engine={engine}, mode={mode}, concurrency={self.concurrent_mailboxes}, "
                f"batch_limit={cap_desc}, skip_done={self.skip_already_done}, "
                f"retry_mode={self.retry_mode}, destination='{destination_dir}'."
            )
            _emit_overall()

            # Classic Outlook is a single-process STA COM server; serialize Engine A to 1 active
            # COM export at a time so Outlook never deadlocks or hits RPC contention across large tenants.
            # (Engine B Graph API uses full configured concurrency.)
            effective_conc = (
                1
                if engine == ENGINE_OUTLOOK_PST
                else self.concurrent_mailboxes
            )
            workers = min(effective_conc, max(1, len(mailboxes)))

            def _sort_smallest_to_biggest(
                pending_list: list[MailboxInfo], active_exo: Optional[object]
            ) -> list[MailboxInfo]:
                """Globally order pending mailboxes from SMALLEST to BIGGEST using Exchange sizes & cache."""
                if not self.sort_smallest_first or len(pending_list) <= 1:
                    return list(pending_list)

                cached = self.state_store.load_mailbox_sizes()
                known_sizes: dict[str, tuple[int, int]] = {}
                for mb_item in pending_list:
                    al = mb_item.address.lower()
                    if mb_item.estimated_bytes is not None and mb_item.estimated_bytes >= 0:
                        known_sizes[al] = (int(mb_item.estimated_bytes), cached.get(al, (-1, -1))[1])
                    elif al in cached:
                        known_sizes[al] = cached[al]

                # Query Exchange Online for any pending mailboxes without a known size yet
                missing_addrs = [
                    m.address
                    for m in pending_list
                    if m.address.lower() not in known_sizes or known_sizes[m.address.lower()][0] < 0
                ]
                if (
                    missing_addrs
                    and active_exo is not None
                    and hasattr(active_exo, "get_mailbox_sizes")
                    and not self._cancel_event.is_set()
                ):
                    try:
                        phase_label = (
                            f"Measuring Exchange mailbox sizes for {len(missing_addrs)} pending account(s) "
                            "(to download smallest -> biggest)..."
                        )
                        _log(f"[Smallest -> Biggest] {phase_label}")
                        _emit_overall()

                        def _on_sz_prog(done_n: int, tot_n: int) -> None:
                            nonlocal phase_label
                            phase_label = f"Measuring mailbox sizes ({done_n}/{tot_n}) to order smallest -> biggest..."
                            _emit_overall()

                        fetched = active_exo.get_mailbox_sizes(
                            missing_addrs,
                            cancel_event=self._cancel_event,
                            on_progress=_on_sz_prog,
                        )
                        if fetched:
                            self.state_store.save_mailbox_sizes(fetched)
                            for addr_k, info_d in fetched.items():
                                sb = int(info_d.get("size_bytes", -1))
                                ic = int(info_d.get("total_items", -1))
                                if sb >= 0 or ic >= 0:
                                    known_sizes[addr_k.lower()] = (sb, ic)
                    except Exception as sz_exc:
                        _log(f"[Smallest -> Biggest Note] Could not query all Exchange sizes ({sz_exc}); sorting with known sizes.")

                ordered = list(pending_list)
                for m_obj in ordered:
                    sb, _ = known_sizes.get(m_obj.address.lower(), (-1, -1))
                    if sb >= 0 and m_obj.estimated_bytes is None:
                        m_obj.estimated_bytes = sb

                def _sort_key(m_obj: MailboxInfo) -> tuple[int, int, int, str]:
                    sb, ic = known_sizes.get(m_obj.address.lower(), (-1, -1))
                    if sb >= 0:
                        return (0, sb, max(0, ic), m_obj.address.lower())
                    if ic >= 0:
                        return (1, ic, 0, m_obj.address.lower())
                    return (2, 0, 0, m_obj.address.lower())

                ordered.sort(key=_sort_key)

                measured = [m for m in ordered if known_sizes.get(m.address.lower(), (-1, -1))[0] >= 0]
                if measured:
                    first_preview = ", ".join(
                        f"{m.address.split('@')[0]} ({format_bytes(known_sizes[m.address.lower()][0])})"
                        for m in measured[:4]
                    )
                    biggest = measured[-1]
                    biggest_sz = format_bytes(known_sizes[biggest.address.lower()][0])
                    _log(
                        f"[Smallest -> Biggest ✓] Ordered {len(ordered)} pending account(s) from smallest to largest "
                        f"(measured {len(measured)}/{len(ordered)}): starting with [{first_preview}] ... "
                        f"largest last: {biggest.address.split('@')[0]} ({biggest_sz})."
                    )
                return ordered

            use_wave_pipeline = self.auto_delegate_batches or self.checkpoint_accounts > 0
            if use_wave_pipeline:
                # Phase 0: Immediately skip accounts already recorded as DONE (Google Drive online + local ledger/files!)
                work_queue: list[MailboxInfo] = []
                for mb in mailboxes:
                    if self.skip_already_done and mode == MODE_FULL:
                        prev = prior_states.get(mb.address.lower())
                        if prev and prev.status_tag == "done":
                            _run_one(mb, False)
                            continue
                    work_queue.append(mb)

                # Connect EXO session early when sorting globally smallest-to-biggest across all pending accounts!
                if work_queue and self.sort_smallest_first:
                    if self.auto_delegate_batches and exo_session is None:
                        exo_session = (
                            self.exo_session_factory()
                            if self.exo_session_factory is not None
                            else PersistentEXOSession(
                                operator_email=self.operator_email,
                                on_log=_log,
                            )
                        )
                    work_queue = _sort_smallest_to_biggest(work_queue, exo_session)

                total_batches = (
                    (len(work_queue) + self.delegate_batch_size - 1) // self.delegate_batch_size
                    if work_queue
                    else 0
                )
                _log(
                    f"[WAVE PIPELINE v2.2] Pending to back up: {len(work_queue)} account(s) "
                    f"(already done/online & skipped: {skipped_done_count}) | "
                    f"Order: {'Smallest -> Biggest' if self.sort_smallest_first else 'Default'} | "
                    f"Batch size: {self.delegate_batch_size} | "
                    f"Auto-delegate via {self.operator_email}: {self.auto_delegate_batches} | "
                    f"Checkpoint pause every: {self.checkpoint_accounts or 'unlimited'} account(s)."
                )

                remaining = list(work_queue)
                batch_idx = 0
                with concurrent.futures.ThreadPoolExecutor(
                    max_workers=workers, thread_name_prefix="m365-export"
                ) as executor:
                    while remaining and not self._cancel_event.is_set():
                        batch_idx += 1
                        slots_left = (
                            max(1, self.checkpoint_accounts - cycle_backed_up)
                            if self.checkpoint_accounts > 0
                            else self.delegate_batch_size
                        )
                        take_n = min(self.delegate_batch_size, slots_left, len(remaining))
                        wave = remaining[:take_n]
                        remaining = remaining[take_n:]
                        current_batch = batch_idx

                        # Step A: Delegate this batch of 10 via persistent Exchange Online session
                        if self.auto_delegate_batches:
                            phase_label = (
                                f"Delegating Batch {batch_idx}/{total_batches} "
                                f"({len(wave)} accounts) via {self.operator_email}..."
                            )
                            _log(f"=== {phase_label} ===")
                            _emit_overall()

                            if exo_session is None:
                                exo_session = (
                                    self.exo_session_factory()
                                    if self.exo_session_factory is not None
                                    else PersistentEXOSession(
                                        operator_email=self.operator_email,
                                        on_log=_log,
                                    )
                                )
                            try:
                                def _on_del_item(dp: DelegationProgress) -> None:
                                    _handle_mb_progress(
                                        MailboxProgress(
                                            mailbox=dp.mailbox,
                                            display_name=dp.mailbox,
                                            engine=engine,
                                            status="running",
                                            message=f"Delegation ({dp.done}/{dp.total}): {dp.status} — {dp.detail}",
                                        )
                                    )

                                # Sanitize excess mounted Exchange stores BEFORE Batch 1 (solves Outlook's 32-store AutoMapping ceiling!)
                                if (
                                    batch_idx == 1
                                    and self.auto_sanitize
                                    and engine == ENGINE_OUTLOOK_PST
                                    and self.outlook_exporter is not None
                                    and getattr(self.outlook_exporter, "_outlook_factory", None) is None
                                    and hasattr(self.outlook_exporter, "get_mounted_exchange_store_count")
                                    and hasattr(exo_session, "revoke_batch")
                                ):
                                    try:
                                        mounted_cnt = self.outlook_exporter.get_mounted_exchange_store_count()
                                        if mounted_cnt > 15:
                                            done_mbs = [
                                                MailboxInfo(address=st.mailbox_address, display_name=st.display_name)
                                                for st in prior_states.values()
                                                if st.status_tag == "done" and "@" in st.mailbox_address
                                            ]
                                            done_mounted = self.outlook_exporter.get_mounted_done_store_addresses(
                                                done_mbs, operator_email=self.operator_email
                                            )
                                            if done_mounted:
                                                _log(
                                                    f"[Sanitize] Classic Outlook has {mounted_cnt} Exchange stores mounted "
                                                    f"(Microsoft limit is 32). Revoking Full Access on {len(done_mounted)} "
                                                    "already-DONE account(s) to free AutoMapping slots & speed up Outlook..."
                                                )
                                                if isinstance(exo_session, PersistentEXOSession) and not exo_session.is_connected:
                                                    exo_session.connect(cancel_event=self._cancel_event)
                                                rev_ok, rev_fail = exo_session.revoke_batch(
                                                    done_mounted, cancel_event=self._cancel_event
                                                )
                                                _log(
                                                    f"[Sanitize ✓] Released {len(rev_ok)} already-DONE Exchange store(s) "
                                                    f"(errors={len(rev_fail)})."
                                                )
                                    except Exception as st_san_exc:
                                        _log(f"[Sanitize Note] Could not pre-clean DONE Exchange stores: {st_san_exc}")

                                # Check which wave mailboxes are already mounted in Classic Outlook so we
                                # don't touch already-mounted stores, while upgrading AutoMapping=$false ones.
                                already_mounted: set[str] = set()
                                if (
                                    engine == ENGINE_OUTLOOK_PST
                                    and hasattr(self.outlook_exporter, "get_mounted_store_addresses")
                                    and getattr(self.outlook_exporter, "_outlook_factory", None) is None
                                ):
                                    try:
                                        already_mounted = self.outlook_exporter.get_mounted_store_addresses(wave)
                                    except Exception:
                                        already_mounted = set()

                                use_automap = engine == ENGINE_OUTLOOK_PST
                                if isinstance(exo_session, PersistentEXOSession):
                                    del_res = exo_session.delegate_batch(
                                        [m.address for m in wave],
                                        auto_mapping=use_automap,
                                        on_item=_on_del_item,
                                        cancel_event=self._cancel_event,
                                        already_mounted=list(already_mounted),
                                    )
                                else:
                                    del_res = exo_session.delegate_batch(
                                        [m.address for m in wave],
                                        auto_mapping=use_automap,
                                        on_item=_on_del_item,
                                        cancel_event=self._cancel_event,
                                    )
                            except Exception as del_exc:
                                del_err = redact_secrets(str(del_exc))
                                _log(f"[ERROR] Exchange delegation failed for Batch {batch_idx}: {del_err}", level=logging.ERROR)
                                if on_error:
                                    on_error(self.operator_email, f"Delegation failed: {del_err}")
                                # Mark remaining accounts pending and stop cleanly
                                for pending_mb in wave + remaining:
                                    self.state_store.record_mailbox_pending(
                                        pending_mb.address, pending_mb.display_name, reason=f"Delegation error: {del_err}"
                                    )
                                    res = MailboxExportResult(
                                        mailbox=pending_mb.address,
                                        display_name=pending_mb.display_name,
                                        engine=engine,
                                        mode=mode,
                                        status="failed",
                                        error=f"Delegation failed: {del_err}",
                                    )
                                    with progress_lock:
                                        completed_count += 1
                                        failed_count += 1
                                        results_by_mailbox[pending_mb.address] = res
                                remaining = []
                                break

                            if del_res.fatal_error:
                                _log(f"[ERROR] Exchange Online error: {del_res.fatal_error}", level=logging.ERROR)
                                if on_error:
                                    on_error(self.operator_email, del_res.fatal_error)
                                for pending_mb in wave + remaining:
                                    res = MailboxExportResult(
                                        mailbox=pending_mb.address,
                                        display_name=pending_mb.display_name,
                                        engine=engine,
                                        mode=mode,
                                        status="failed",
                                        error=f"Delegation error: {del_res.fatal_error}",
                                    )
                                    with progress_lock:
                                        completed_count += 1
                                        failed_count += 1
                                        results_by_mailbox[pending_mb.address] = res
                                remaining = []
                                break

                            _log(
                                f"Batch {batch_idx} delegation ready: "
                                f"{len(del_res.newly_granted)} newly granted, "
                                f"{len(del_res.already_delegated)} already delegated, "
                                f"{len(del_res.skipped_self)} self, "
                                f"{len(del_res.failed)} failed."
                            )

                            # Query Exchange Online for exact Inbox+Sent counts (verifies usable PSTs & skips slow MAPI scan!)
                            if (
                                engine == ENGINE_OUTLOOK_PST
                                and isinstance(exo_session, PersistentEXOSession)
                                and not self._cancel_event.is_set()
                            ):
                                try:
                                    phase_label = f"Batch {batch_idx}/{total_batches}: Checking Exchange item counts for verification..."
                                    _emit_overall()
                                    b_stats = exo_session.get_batch_mailbox_stats(
                                        [m.address for m in wave], cancel_event=self._cancel_event
                                    )
                                    server_stats_by_mb.update(b_stats)
                                    valid_cnt = sum(
                                        1
                                        for v in b_stats.values()
                                        if v.get("inbox_items", -1) >= 0
                                        or v.get("sent_items", -1) >= 0
                                        or v.get("total_items", -1) >= 0
                                    )
                                    if valid_cnt > 0:
                                        self.state_store.save_mailbox_sizes(b_stats)
                                        # Order this batch SMALLEST-FIRST by byte size, then item count!
                                        def _est_size_key(mb_obj: MailboxInfo) -> tuple[int, int]:
                                            st_d = b_stats.get(mb_obj.address.lower()) or {}
                                            sb = int(st_d.get("size_bytes", -1))
                                            inb = int(st_d.get("inbox_items", -1))
                                            snt = int(st_d.get("sent_items", -1))
                                            tot = int(st_d.get("total_items", -1))
                                            items_k = (
                                                max(0, inb) + max(0, snt)
                                                if (inb >= 0 or snt >= 0)
                                                else (tot if tot >= 0 else 10**9)
                                            )
                                            return (sb if sb >= 0 else 10**15, items_k)

                                        wave.sort(key=_est_size_key)
                                        preview = ", ".join(
                                            f"{m.address.split('@')[0]}={format_bytes(_est_size_key(m)[0])}"
                                            if _est_size_key(m)[0] < 10**15
                                            else f"{m.address.split('@')[0]}={_est_size_key(m)[1]:,} items"
                                            for m in wave[:5]
                                        )
                                        _log(
                                            f"[EXO Verify] Retrieved Exchange stats for {valid_cnt}/{len(wave)} "
                                            f"account(s) in Batch {batch_idx} (smallest -> biggest: {preview})."
                                        )
                                    else:
                                        _log(
                                            f"[EXO Verify] Exchange item counts unavailable for Batch {batch_idx} "
                                            "(local MAPI + '!BDN' PST verification remains active)."
                                        )
                                except Exception as st_exc:
                                    _log(f"[EXO Verify] Could not fetch batch item counts (will still verify local PST): {st_exc}")

                            # Wait briefly ONLY when new permissions were granted so Exchange Online propagates
                            if del_res.newly_granted and self.delegation_settle_seconds > 0 and not self._cancel_event.is_set():
                                for sec in range(self.delegation_settle_seconds, 0, -1):
                                    if self._cancel_event.is_set():
                                        break
                                    phase_label = (
                                        f"Batch {batch_idx}/{total_batches}: {len(del_res.newly_granted)} newly delegated — "
                                        f"waiting {sec}s for Exchange AutoMapping sync..."
                                    )
                                    _emit_overall()
                                    time.sleep(1.0)

                            # Ensure Classic Outlook has mounted this batch's automapped stores before export
                            if (
                                engine == ENGINE_OUTLOOK_PST
                                and not self._cancel_event.is_set()
                                and hasattr(self.outlook_exporter, "ensure_batch_mounted_in_outlook")
                                and getattr(self.outlook_exporter, "_outlook_factory", None) is None
                            ):
                                phase_label = (
                                    f"Batch {batch_idx}/{total_batches}: Mounting {len(wave)} delegated mailbox(es) in Classic Outlook..."
                                )
                                _emit_overall()
                                self.outlook_exporter.ensure_batch_mounted_in_outlook(
                                    wave,
                                    operator_email=self.operator_email,
                                    on_log=_log,
                                    cancel_event=self._cancel_event,
                                    max_restarts=2,
                                )
                                # Re-apply ABOVE_NORMAL priority to fresh OUTLOOK.EXE PID after restart
                                if self.resource_manager is not None and hasattr(self.resource_manager, "apply_export_priorities"):
                                    try:
                                        self.resource_manager.apply_export_priorities()
                                    except Exception:
                                        pass
                                # Outlook restart releases any lingering PST file locks -> unlock queued uploads & deletes!
                                if self.upload_queue is not None:
                                    if hasattr(self.upload_queue, "requeue_deferred_locked"):
                                        try:
                                            self.upload_queue.requeue_deferred_locked()
                                        except Exception:
                                            pass
                                    if hasattr(self.upload_queue, "flush_pending_deletes"):
                                        try:
                                            self.upload_queue.flush_pending_deletes()
                                        except Exception:
                                            pass

                        if self._cancel_event.is_set():
                            break

                        # Step B: Download PSTs for this batch of 10 before moving to the next 10
                        phase_label = (
                            f"Downloading Batch {batch_idx}/{total_batches} ({len(wave)} accounts) | "
                            f"Cycle {cycle_number}: {cycle_backed_up}/{self.checkpoint_accounts or 'all'}"
                        )
                        _log(f"=== {phase_label} ===")
                        _emit_overall()

                        wave_futs = [executor.submit(_run_one, mb, False) for mb in wave]
                        for fut in concurrent.futures.as_completed(wave_futs):
                            fut.result()

                        # Per-wave auto-retry on transient failures before advancing to next 10
                        if (
                            self.retry_mode == RETRY_MODE_AUTO
                            and self.auto_retry_passes > 0
                            and not self._cancel_event.is_set()
                            and not self._batch_limit_event.is_set()
                        ):
                            for pass_num in range(1, self.auto_retry_passes + 1):
                                wave_failed = [
                                    m for m in wave
                                    if m.address in results_by_mailbox
                                    and results_by_mailbox[m.address].status == "failed"
                                ]
                                if not wave_failed or self._cancel_event.is_set():
                                    break
                                current_retry_pass = pass_num
                                _log(
                                    f"[BATCH {batch_idx} RETRY {pass_num}/{self.auto_retry_passes}] "
                                    f"Retrying {len(wave_failed)} failed mailbox(es) in this batch..."
                                )
                                if (
                                    engine == ENGINE_OUTLOOK_PST
                                    and pass_num == 1
                                    and hasattr(self.outlook_exporter, "ensure_batch_mounted_in_outlook")
                                    and getattr(self.outlook_exporter, "_outlook_factory", None) is None
                                ):
                                    self.outlook_exporter.ensure_batch_mounted_in_outlook(
                                        wave_failed,
                                        operator_email=self.operator_email,
                                        on_log=_log,
                                        cancel_event=self._cancel_event,
                                        max_restarts=1,
                                    )
                                _emit_overall()
                                rfuts = [executor.submit(_run_one, mb, True) for mb in wave_failed]
                                for fut in concurrent.futures.as_completed(rfuts):
                                    fut.result()
                            current_retry_pass = 0

                        # Tally succeeded accounts & bytes in this wave toward the 100-account cycle
                        wave_succeeded_addrs: list[str] = []
                        for m in wave:
                            r = results_by_mailbox.get(m.address)
                            if r and r.status == "completed":
                                wave_succeeded_addrs.append(m.address)
                                cycle_backed_up += 1
                                cycle_bytes += r.bytes_written

                        # Optional Step C: Revoke delegation for succeeded accounts in this wave
                        if self.revoke_after_batch and exo_session is not None and wave_succeeded_addrs and not self._cancel_event.is_set():
                            phase_label = f"Cleaning up delegation for {len(wave_succeeded_addrs)} completed account(s) in Batch {batch_idx}..."
                            _emit_overall()
                            revoked, rev_err = exo_session.revoke_batch(wave_succeeded_addrs, cancel_event=self._cancel_event)
                            _log(f"Batch {batch_idx} delegation cleanup: revoked={len(revoked)}, errors={len(rev_err)}")

                        _emit_overall()

                        # Step D: 100-Account Checkpoint Pause (or optional GB safety limit)
                        hit_acct_cp = self.checkpoint_accounts > 0 and cycle_backed_up >= self.checkpoint_accounts
                        hit_size_cp = self.batch_limit_bytes > 0 and cycle_bytes >= self.batch_limit_bytes
                        if (hit_acct_cp or hit_size_cp) and remaining and not self._cancel_event.is_set():
                            # Release Outlook PST handles before pausing so Google Drive / operator can move files cleanly
                            if (
                                self.upload_queue is not None
                                and hasattr(self.upload_queue, "has_locked_or_pending_deletes")
                                and self.upload_queue.has_locked_or_pending_deletes()
                                and engine == ENGINE_OUTLOOK_PST
                                and self.outlook_exporter is not None
                                and getattr(self.outlook_exporter, "_outlook_factory", None) is None
                            ):
                                try:
                                    self.outlook_exporter.restart_classic_outlook(
                                        on_log=_log, cancel_event=self._cancel_event
                                    )
                                    if hasattr(self.upload_queue, "requeue_deferred_locked"):
                                        self.upload_queue.requeue_deferred_locked()
                                    if hasattr(self.upload_queue, "flush_pending_deletes"):
                                        self.upload_queue.flush_pending_deletes()
                                except Exception:
                                    pass
                            reason = "account_checkpoint" if hit_acct_cp else "size_limit"
                            inv_txt, inv_csv = write_done_pending_inventory(mailboxes, self.state_store, destination_dir)
                            cp_info = CheckpointInfo(
                                cycle_number=cycle_number,
                                backed_up_in_cycle=cycle_backed_up,
                                checkpoint_limit=self.checkpoint_accounts,
                                cycle_bytes_written=cycle_bytes,
                                total_done_overall=succeeded_count + skipped_done_count,
                                remaining_pending=len(remaining),
                                destination_dir=str(destination_dir),
                                reason=reason,
                                inventory_txt=str(inv_txt),
                                inventory_csv=str(inv_csv),
                            )
                            _log(
                                f"[CHECKPOINT REACHED — CYCLE {cycle_number}] "
                                f"{cycle_backed_up} account(s) backed up ({format_bytes(cycle_bytes)}). "
                                f"{len(remaining)} account(s) still remaining. "
                                f"Cut/move the completed PST files from '{destination_dir}' to free space, "
                                "then click 'Continue' to resume the next batch."
                            )

                            if on_checkpoint is not None:
                                self._waiting_checkpoint_event.set()
                                self._continue_event.clear()
                                phase_label = (
                                    f"CHECKPOINT: {cycle_backed_up} accounts backed up — "
                                    f"cut PST files to free space, then click Continue ({len(remaining)} remaining)"
                                )
                                _emit_overall()
                                on_checkpoint(cp_info)

                                # Pause cleanly until operator clicks Continue OR Cancel
                                while not self._continue_event.wait(timeout=0.5):
                                    if self._cancel_event.is_set():
                                        break

                                self._waiting_checkpoint_event.clear()
                                if self._cancel_event.is_set():
                                    for pending_mb in remaining:
                                        self.state_store.record_mailbox_pending(
                                            pending_mb.address, pending_mb.display_name, reason="Stopped at checkpoint"
                                        )
                                        res = MailboxExportResult(
                                            mailbox=pending_mb.address,
                                            display_name=pending_mb.display_name,
                                            engine=engine,
                                            mode=mode,
                                            status="pending",
                                        )
                                        with progress_lock:
                                            completed_count += 1
                                            pending_count += 1
                                            results_by_mailbox[pending_mb.address] = res
                                    remaining = []
                                    break

                                # Operator clicked Continue! Reset cycle counters and resume!
                                cycle_number += 1
                                cycle_backed_up = 0
                                cycle_bytes = 0
                                self._batch_limit_event.clear()
                                phase_label = f"Resuming Cycle {cycle_number} ({len(remaining)} accounts remaining)..."
                                _log(f"[CONTINUE] Operator confirmed disk space freed — starting Cycle {cycle_number} ({len(remaining)} remaining).")
                                _emit_overall()
                            else:
                                # Non-interactive run: stop cleanly at checkpoint and mark remaining pending
                                self._batch_limit_event.set()
                                for pending_mb in remaining:
                                    self.state_store.record_mailbox_pending(
                                        pending_mb.address, pending_mb.display_name, reason="100-account checkpoint reached"
                                    )
                                    res = MailboxExportResult(
                                        mailbox=pending_mb.address,
                                        display_name=pending_mb.display_name,
                                        engine=engine,
                                        mode=mode,
                                        status="pending",
                                    )
                                    with progress_lock:
                                        completed_count += 1
                                        pending_count += 1
                                        results_by_mailbox[pending_mb.address] = res
                                remaining = []
                                break
            else:
                direct_ordered = _sort_smallest_to_biggest(mailboxes, None)
                with concurrent.futures.ThreadPoolExecutor(
                    max_workers=workers, thread_name_prefix="m365-export"
                ) as executor:
                    futures = [executor.submit(_run_one, mb, False) for mb in direct_ordered]
                    for fut in concurrent.futures.as_completed(futures):
                        fut.result()

                    # Automatic retry passes for failed mailboxes when retry_mode == "auto"
                    if (
                        self.retry_mode == RETRY_MODE_AUTO
                        and self.auto_retry_passes > 0
                        and not self._cancel_event.is_set()
                        and not self._batch_limit_event.is_set()
                    ):
                        for pass_num in range(1, self.auto_retry_passes + 1):
                            failed_to_retry = [
                                m
                                for m in mailboxes
                                if m.address in results_by_mailbox
                                and results_by_mailbox[m.address].status == "failed"
                            ]
                            if not failed_to_retry or self._cancel_event.is_set() or self._batch_limit_event.is_set():
                                break
                            current_retry_pass = pass_num
                            _log(
                                f"[AUTO-RETRY {pass_num}/{self.auto_retry_passes}] Retrying "
                                f"{len(failed_to_retry)} failed mailbox(es)..."
                            )
                            _emit_overall()
                            retry_futs = [executor.submit(_run_one, mb, True) for mb in failed_to_retry]
                            for fut in concurrent.futures.as_completed(retry_futs):
                                fut.result()

            # Wait for any remaining background Google Drive uploads to finish verifying & cleaning up
            if self.upload_queue is not None:
                if self.resource_manager is not None and hasattr(self.resource_manager, "set_export_active"):
                    self.resource_manager.set_export_active(False)  # Lift bandwidth cap -> full speed drain!
                drain = not self._cancel_event.is_set()
                if drain:
                    # If Outlook still holds exclusive PST locks on freshly exported files, cycle Outlook once
                    # so 100% of completed PSTs unlock, '!BDN'-verify, upload, and delete cleanly!
                    has_locked = (
                        self.upload_queue.has_locked_or_pending_deletes()
                        if hasattr(self.upload_queue, "has_locked_or_pending_deletes")
                        else False
                    )
                    if (
                        has_locked
                        and engine == ENGINE_OUTLOOK_PST
                        and self.outlook_exporter is not None
                        and getattr(self.outlook_exporter, "_outlook_factory", None) is None
                    ):
                        _log(
                            "[Google Drive] Refreshing Classic Outlook once to release remaining PST "
                            "file handles before final verified upload & cleanup..."
                        )
                        try:
                            self.outlook_exporter.restart_classic_outlook(
                                on_log=_log, cancel_event=self._cancel_event
                            )
                        except Exception:
                            pass
                    if hasattr(self.upload_queue, "requeue_deferred_locked"):
                        try:
                            self.upload_queue.requeue_deferred_locked()
                        except Exception:
                            pass
                    if hasattr(self.upload_queue, "flush_pending_deletes"):
                        try:
                            self.upload_queue.flush_pending_deletes()
                        except Exception:
                            pass
                    phase_label = "Finishing remaining Google Drive uploads & local cleanup..."
                    _emit_overall()
                    _log("[Google Drive] Waiting for queued uploads to finish verifying & cleaning up...")
                try:
                    self.upload_queue.stop_and_wait(drain=drain, timeout=7200.0)
                    u_stats = self.upload_queue.get_stats()
                    _log(
                        f"[Google Drive Summary] Uploaded & verified: {u_stats.uploaded_count} PST(s) "
                        f"({format_bytes(u_stats.uploaded_bytes)}), Local space freed: {format_bytes(u_stats.freed_bytes)}, "
                        f"Upload errors: {u_stats.failed_count}."
                    )
                except Exception as uq_exc:
                    _log(f"[Google Drive WARNING] Upload queue shutdown note: {uq_exc}")

            ordered_results = [results_by_mailbox[m.address] for m in mailboxes if m.address in results_by_mailbox]
            finished_dt = datetime.now(timezone.utc)
            total_duration = time.monotonic() - started_mono

            if self._cancel_event.is_set():
                run_status = "cancelled"
            elif self._batch_limit_event.is_set():
                run_status = "batch_limit_reached"
            elif any(r.status == "failed" for r in ordered_results):
                run_status = "completed_with_errors"
            else:
                run_status = "completed"

            summary = RunSummary(
                run_id=run_id,
                mode=mode,
                engine=engine,
                destination=str(destination_dir),
                started_at=run_started_dt.strftime("%Y-%m-%dT%H:%M:%SZ"),
                finished_at=finished_dt.strftime("%Y-%m-%dT%H:%M:%SZ"),
                duration_seconds=total_duration,
                status=run_status,
                results=ordered_results,
                log_file=str(run_log_path),
                batch_limit_bytes=self.batch_limit_bytes,
                batch_limit_reached=self._batch_limit_event.is_set(),
            )

            txt_path, csv_path, checkpoint_path = self._write_summary_reports(summary, destination_dir)
            summary.summary_file = str(txt_path)
            summary.csv_report_file = str(csv_path)
            summary.checkpoint_file = str(checkpoint_path)

            self.state_store.record_run_finish(
                run_id=run_id,
                mailboxes_succeeded=len(summary.succeeded),
                mailboxes_failed=len(summary.failed),
                total_items=summary.total_items,
                total_bytes=summary.total_bytes,
                status=run_status,
            )

            _log(
                f"Run {run_id} finished ({run_status}): "
                f"{len(summary.succeeded)} DONE, {len(summary.skipped_done)} skipped (already done), "
                f"{len(summary.pending_list)} PENDING, {len(summary.failed)} failed, "
                f"{len(summary.cancelled_list)} cancelled | "
                f"{summary.total_items:,} items, {format_bytes(summary.total_bytes)} "
                f"in {format_duration(total_duration)}."
            )
            return summary

        finally:
            if self.resource_manager is not None:
                try:
                    if hasattr(self.resource_manager, "set_export_active"):
                        self.resource_manager.set_export_active(False)
                    if hasattr(self.resource_manager, "restore_normal_priorities"):
                        self.resource_manager.restore_normal_priorities()
                except Exception:
                    pass
            if exo_session is not None:
                try:
                    exo_session.close()
                except Exception:
                    pass
            run_logger.removeHandler(run_handler)
            run_handler.close()
            with self._lock:
                self._running = False

    def start_async(
        self,
        mailboxes: list[MailboxInfo],
        destination_dir: Path,
        mode: str = MODE_FULL,
        engine: str = ENGINE_OUTLOOK_PST,
        date_from: Optional[datetime] = None,
        date_to: Optional[datetime] = None,
        on_mailbox_progress: Optional[Callable[[MailboxProgress], None]] = None,
        on_overall_progress: Optional[Callable[[OverallProgress], None]] = None,
        on_log: Optional[Callable[[str], None]] = None,
        on_error: Optional[Callable[[str, str], None]] = None,
        on_checkpoint: Optional[Callable[[CheckpointInfo], None]] = None,
        on_complete: Optional[Callable[[RunSummary], None]] = None,
    ) -> threading.Thread:
        """Start the batch export on a background coordinator thread for responsive GUI."""

        def _runner() -> None:
            summary = self.run_sync(
                mailboxes=mailboxes,
                destination_dir=destination_dir,
                mode=mode,
                engine=engine,
                date_from=date_from,
                date_to=date_to,
                on_mailbox_progress=on_mailbox_progress,
                on_overall_progress=on_overall_progress,
                on_log=on_log,
                on_error=on_error,
                on_checkpoint=on_checkpoint,
            )
            if on_complete:
                on_complete(summary)

        thread = threading.Thread(target=_runner, name="m365-job-coordinator", daemon=True)
        self._thread = thread
        thread.start()
        return thread

    def _execute_single_mailbox(
        self,
        *,
        mb: MailboxInfo,
        destination_dir: Path,
        mode: str,
        engine: str,
        date_from: Optional[datetime],
        date_to: Optional[datetime],
        progress_cb: Callable[[MailboxProgress], None],
        log_cb: Callable[[str], None],
        run_logger: logging.Logger,
        expected_server_stats: Optional[dict[str, int]] = None,
    ) -> MailboxExportResult:
        if engine == ENGINE_OUTLOOK_PST:
            if self.outlook_exporter is None:
                raise OutlookUnavailableError(
                    f"Mailbox '{mb.address}': Outlook PST engine is not initialized. "
                    "Switch to Engine B ('Message files via Graph (.eml)') or open Classic Outlook."
                )
            if expected_server_stats is not None:
                return self.outlook_exporter.export_mailbox(
                    mailbox_address=mb.address,
                    display_name=mb.display_name,
                    destination_dir=destination_dir,
                    mode=mode,
                    date_from=date_from,
                    date_to=date_to,
                    progress_callback=progress_cb,
                    log_callback=log_cb,
                    pause_event=self._pause_event,
                    cancel_event=self._cancel_event,
                    expected_server_stats=expected_server_stats,
                )
            return self.outlook_exporter.export_mailbox(
                mailbox_address=mb.address,
                display_name=mb.display_name,
                destination_dir=destination_dir,
                mode=mode,
                date_from=date_from,
                date_to=date_to,
                progress_callback=progress_cb,
                log_callback=log_cb,
                pause_event=self._pause_event,
                cancel_event=self._cancel_event,
            )

        if engine == ENGINE_GRAPH_EML:
            if self.graph_client is None:
                raise GraphExportError(
                    f"Mailbox '{mb.address}': Microsoft Graph client is not initialized. "
                    "Sign in with Microsoft 365 first."
                )
            try:
                return self.graph_client.export_mailbox(
                    mailbox_address=mb.address,
                    display_name=mb.display_name,
                    destination_dir=destination_dir,
                    mode=mode,
                    date_from=date_from,
                    date_to=date_to,
                    progress_callback=progress_cb,
                    log_callback=log_cb,
                    pause_event=self._pause_event,
                    cancel_event=self._cancel_event,
                )
            except GraphPermissionError as perm_err:
                # Section 4.2: Show exact error + admin-consent step and fall back to Engine A
                log_cb(f"[PERMISSIONS] {perm_err}")
                if self.auto_fallback_to_outlook and self.outlook_exporter is not None:
                    log_cb(
                        f"[{mb.address}] Graph delegated access was refused (HTTP 403). "
                        "Falling back to Engine A (PST via Outlook) for this mailbox."
                    )
                    try:
                        res = self.outlook_exporter.export_mailbox(
                            mailbox_address=mb.address,
                            display_name=mb.display_name,
                            destination_dir=destination_dir,
                            mode=mode,
                            date_from=date_from,
                            date_to=date_to,
                            progress_callback=progress_cb,
                            log_callback=log_cb,
                            pause_event=self._pause_event,
                            cancel_event=self._cancel_event,
                        )
                        res.fallback_used = True
                        res.fallback_notice = str(perm_err)
                        return res
                    except Exception as outlook_exc:
                        run_logger.error(
                            "Engine A fallback failed for '%s': %s\n%s",
                            mb.address,
                            outlook_exc,
                            redact_secrets(traceback.format_exc()),
                        )
                        raise GraphExportError(
                            f"{perm_err}\n\nFallback to Engine A (Outlook PST) also failed: "
                            f"{format_operator_error(mb.address, outlook_exc)}"
                        ) from outlook_exc
                raise

        raise ValueError(f"Unsupported export engine: {engine}")

    @staticmethod
    def _attach_run_logger(
        run_id: str, log_path: Path
    ) -> tuple[logging.Logger, logging.FileHandler]:
        run_logger = logging.getLogger(f"m365_pst.run.{run_id}")
        run_logger.setLevel(logging.DEBUG)
        handler = logging.FileHandler(log_path, encoding="utf-8")
        handler.setLevel(logging.DEBUG)
        handler.setFormatter(
            logging.Formatter(
                "%(asctime)s [%(levelname)s] %(message)s",
                datefmt="%Y-%m-%d %H:%M:%S",
            )
        )
        handler.addFilter(SecretRedactingFilter())
        run_logger.addHandler(handler)
        return run_logger, handler

    def _write_summary_reports(
        self, summary: RunSummary, destination_dir: Path
    ) -> tuple[Path, Path, Path]:
        """Write human-readable text, CSV, and Done/Pending checkpoint reports."""
        report_dir = destination_dir
        try:
            report_dir.mkdir(parents=True, exist_ok=True)
            test_probe = report_dir / f".write_test_{summary.run_id}"
            try:
                test_probe.write_text("", encoding="utf-8")
            finally:
                try:
                    test_probe.unlink(missing_ok=True)
                except OSError:
                    pass
        except OSError:
            report_dir = self.logs_dir

        txt_path = report_dir / f"export_summary_{summary.run_id}.txt"
        csv_path = report_dir / f"export_summary_{summary.run_id}.csv"
        checkpoint_path = report_dir / f"batch_checkpoint_{summary.run_id}.txt"

        cap_str = (
            format_bytes(summary.batch_limit_bytes)
            if summary.batch_limit_bytes > 0
            else "Unlimited"
        )
        lines = [
            "========================================================================",
            f"  M365 Mailbox PST Downloader — Export Summary (Run {summary.run_id})",
            "========================================================================",
            f"Status:       {summary.status}",
            f"Mode:         {summary.mode}",
            f"Engine:       {summary.engine}",
            f"Batch Cap:    {cap_str} (reached={summary.batch_limit_reached})",
            f"Destination:  {summary.destination}",
            f"Started UTC:  {summary.started_at}",
            f"Finished UTC: {summary.finished_at}",
            f"Duration:     {format_duration(summary.duration_seconds)}",
            f"Mailboxes:    {len(summary.succeeded)} DONE / {len(summary.pending_list)} PENDING / "
            f"{len(summary.failed)} failed / {len(summary.cancelled_list)} cancelled (total {summary.total_mailboxes})",
            f"Total items:  {summary.total_items:,}",
            f"Total size:   {format_bytes(summary.total_bytes)}",
            f"Run log:      {summary.log_file}",
            "",
            "Per-Mailbox Breakdown:",
            "------------------------------------------------------------------------",
        ]

        for r in summary.results:
            line = (
                f"- {r.mailbox} | status={r.status} | engine={r.engine} | mode={r.mode} | "
                f"items={r.items_exported:,} (skipped={r.items_skipped:,}) | "
                f"size={format_bytes(r.bytes_written)} | duration={format_duration(r.duration_seconds)}"
            )
            if r.output_path:
                line += f" | output={r.output_path}"
            lines.append(line)
            if r.fallback_used:
                lines.append(f"    [FALLBACK] {r.fallback_notice}")
            if r.error:
                lines.append(f"    [ERROR] {r.error}")
            for w in r.warnings:
                lines.append(f"    [WARN] {w}")

        txt_path.write_text("\n".join(lines) + "\n", encoding="utf-8")

        # Dedicated DONE vs PENDING checkpoint file so operator knows exactly what to archive & what remains
        cp_lines = [
            "========================================================================",
            f"  M365 Batch Checkpoint — DONE vs PENDING Accounts (Run {summary.run_id})",
            "========================================================================",
            f"Batch Status:    {summary.status}",
            f"Downloaded:      {format_bytes(summary.total_bytes)}  (Limit: {cap_str})",
            f"DONE in batch:   {len(summary.succeeded)}",
            f"PENDING next:    {len(summary.pending_list)}",
            f"FAILED:          {len(summary.failed)}",
            "",
            "NEXT STEPS AFTER 600 GB STOP:",
            "1. Copy/archive the DONE .pst files below to external/NAS storage.",
            "2. Delete the archived .pst files from this drive to free disk space.",
            "3. In M365 Mailbox PST Downloader, click 'Select Pending' and 'Start Export'.",
            "",
            f"--- DONE ACCOUNTS ({len(summary.succeeded)}) ---",
        ]
        for r in summary.succeeded:
            cp_lines.append(
                f"  [DONE]    {r.mailbox:<38} | {r.items_exported:,} items | {format_bytes(r.bytes_written)} | {r.output_path}"
            )
        cp_lines.append("")
        cp_lines.append(f"--- PENDING ACCOUNTS ({len(summary.pending_list)}) ---")
        for r in summary.pending_list:
            cp_lines.append(f"  [PENDING] {r.mailbox:<38} | {r.display_name}")
        if summary.failed:
            cp_lines.append("")
            cp_lines.append(f"--- FAILED ACCOUNTS ({len(summary.failed)}) ---")
            for r in summary.failed:
                cp_lines.append(f"  [FAILED]  {r.mailbox:<38} | {r.error}")

        checkpoint_path.write_text("\n".join(cp_lines) + "\n", encoding="utf-8")

        with open(csv_path, "w", newline="", encoding="utf-8") as fh:
            writer = csv.writer(fh)
            writer.writerow(
                [
                    "mailbox",
                    "display_name",
                    "mode",
                    "engine",
                    "items_exported",
                    "items_skipped",
                    "size_bytes",
                    "size_human",
                    "duration_seconds",
                    "status",
                    "output_path",
                    "error",
                ]
            )
            for r in summary.results:
                writer.writerow(
                    [
                        r.mailbox,
                        r.display_name,
                        r.mode,
                        r.engine,
                        r.items_exported,
                        r.items_skipped,
                        r.bytes_written,
                        format_bytes(r.bytes_written),
                        round(r.duration_seconds, 2),
                        r.status,
                        r.output_path,
                        r.error,
                    ]
                )

        return txt_path, csv_path, checkpoint_path
