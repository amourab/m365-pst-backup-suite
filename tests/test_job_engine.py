"""Tests for JobEngine:
- Multi-mailbox concurrent execution with per-mailbox & overall progress callbacks
- One failing mailbox (bad address / error) NEVER stops other mailboxes
- Graph 403 auto-fallback to Engine A with exact error notice
- Pre-flight disk-space check warning
- Summary TXT & CSV report generation + zero bare tracebacks in GUI errors
"""

from __future__ import annotations

from pathlib import Path

from src.auth import GraphPermissionError
from src.config import ENGINE_GRAPH_EML, ENGINE_OUTLOOK_PST, MODE_FULL
from src.graph_client import MailboxExportResult, MailboxInfo, MailboxNotFoundError, MailboxProgress
from src.job_engine import (
    JobEngine,
    OverallProgress,
    preflight_disk_check,
    write_done_pending_inventory,
)
from src.state_store import StateStore


class StubGraphExporter:
    def __init__(self, fail_addrs: set[str] | None = None, forbid_addrs: set[str] | None = None) -> None:
        self.fail_addrs = fail_addrs or set()
        self.forbid_addrs = forbid_addrs or set()

    def export_mailbox(
        self,
        mailbox_address: str,
        display_name: str,
        destination_dir: Path,
        mode: str = MODE_FULL,
        date_from=None,
        date_to=None,
        progress_callback=None,
        log_callback=None,
        pause_event=None,
        cancel_event=None,
    ) -> MailboxExportResult:
        if mailbox_address in self.forbid_addrs:
            raise GraphPermissionError(
                mailbox=mailbox_address,
                status_code=403,
                error_code="ErrorAccessDenied",
                error_message="Access is denied.",
                admin_consent_steps="Grant Mail.Read.Shared admin consent in Entra ID.",
            )
        if mailbox_address in self.fail_addrs:
            raise MailboxNotFoundError(
                f"Mailbox '{mailbox_address}': Mailbox not found. Check spelling."
            )

        if progress_callback:
            progress_callback(
                MailboxProgress(
                    mailbox=mailbox_address,
                    display_name=display_name,
                    engine=ENGINE_GRAPH_EML,
                    status="running",
                    items_done=5,
                    items_total=10,
                    bytes_written=50_000,
                    speed_bps=25_000.0,
                )
            )
            progress_callback(
                MailboxProgress(
                    mailbox=mailbox_address,
                    display_name=display_name,
                    engine=ENGINE_GRAPH_EML,
                    status="completed",
                    items_done=10,
                    items_total=10,
                    bytes_written=100_000,
                    speed_bps=50_000.0,
                )
            )
        return MailboxExportResult(
            mailbox=mailbox_address,
            display_name=display_name,
            engine=ENGINE_GRAPH_EML,
            mode=mode,
            status="completed",
            items_exported=10,
            bytes_written=100_000,
            duration_seconds=0.5,
            output_path=str(destination_dir / f"{mailbox_address} - messages (EML, not PST)"),
        )


class StubOutlookExporter:
    def export_mailbox(
        self,
        mailbox_address: str,
        display_name: str,
        destination_dir: Path,
        mode: str = MODE_FULL,
        date_from=None,
        date_to=None,
        progress_callback=None,
        log_callback=None,
        pause_event=None,
        cancel_event=None,
    ) -> MailboxExportResult:
        out = destination_dir / f"{mailbox_address}.pst"
        out.write_bytes(b"!BDN" + b"\x00" * 512)
        if progress_callback:
            progress_callback(
                MailboxProgress(
                    mailbox=mailbox_address,
                    display_name=display_name,
                    engine=ENGINE_OUTLOOK_PST,
                    status="completed",
                    items_done=7,
                    items_total=7,
                    bytes_written=516,
                    speed_bps=1024.0,
                )
            )
        return MailboxExportResult(
            mailbox=mailbox_address,
            display_name=display_name,
            engine=ENGINE_OUTLOOK_PST,
            mode=mode,
            status="completed",
            items_exported=7,
            bytes_written=516,
            duration_seconds=0.3,
            output_path=str(out),
        )


def test_multi_mailbox_failure_isolation_and_progress(tmp_path: Path) -> None:
    store = StateStore(tmp_path / "state.db")
    engine = JobEngine(
        state_store=store,
        graph_client=StubGraphExporter(fail_addrs={"bad.address@example.com"}),  # type: ignore[arg-type]
        outlook_exporter=StubOutlookExporter(),  # type: ignore[arg-type]
        concurrent_mailboxes=3,
        logs_dir=tmp_path / "logs",
        retry_mode="manual",
    )

    mailboxes = [
        MailboxInfo("user1@example.com", "User 1"),
        MailboxInfo("bad.address@example.com", "Bad User"),
        MailboxInfo("user2@example.com", "User 2"),
        MailboxInfo("user3@example.com", "User 3"),
    ]

    mb_updates: dict[str, list[MailboxProgress]] = {}
    overall_updates: list[OverallProgress] = []
    gui_errors: list[tuple[str, str]] = []

    summary = engine.run_sync(
        mailboxes=mailboxes,
        destination_dir=tmp_path / "dest",
        mode=MODE_FULL,
        engine=ENGINE_GRAPH_EML,
        on_mailbox_progress=lambda p: mb_updates.setdefault(p.mailbox, []).append(p),
        on_overall_progress=lambda o: overall_updates.append(o),
        on_error=lambda mb, msg: gui_errors.append((mb, msg)),
    )

    # Acceptance Criterion 9: 1 bad mailbox did NOT stop the other 3
    assert summary.status == "completed_with_errors"
    assert len(summary.succeeded) == 3
    assert len(summary.failed) == 1
    assert summary.failed[0].mailbox == "bad.address@example.com"

    # Acceptance Criterion 5: per-mailbox progress + overall progress emitted for every mailbox
    assert set(mb_updates.keys()) == {m.address for m in mailboxes}
    assert overall_updates[-1].completed_mailboxes == 4
    assert overall_updates[-1].total_mailboxes == 4

    # Section 8: no bare traceback in GUI error message; summary reports exist
    assert len(gui_errors) == 1
    assert "Traceback" not in gui_errors[0][1]
    assert "bad.address@example.com" in gui_errors[0][1]
    assert Path(summary.log_file).exists()
    assert Path(summary.summary_file).exists()
    assert Path(summary.csv_report_file).exists()


def test_graph_403_falls_back_to_engine_a(tmp_path: Path) -> None:
    store = StateStore(tmp_path / "state.db")
    engine = JobEngine(
        state_store=store,
        graph_client=StubGraphExporter(forbid_addrs={"exec@example.com"}),  # type: ignore[arg-type]
        outlook_exporter=StubOutlookExporter(),  # type: ignore[arg-type]
        concurrent_mailboxes=2,
        auto_fallback_to_outlook=True,
        logs_dir=tmp_path / "logs",
    )

    summary = engine.run_sync(
        mailboxes=[MailboxInfo("exec@example.com", "Executive")],
        destination_dir=tmp_path / "dest",
        mode=MODE_FULL,
        engine=ENGINE_GRAPH_EML,
    )
    assert summary.status == "completed"
    assert len(summary.succeeded) == 1
    res = summary.succeeded[0]
    assert res.engine == ENGINE_OUTLOOK_PST
    assert res.fallback_used is True
    assert "Mail.Read.Shared" in res.fallback_notice
    assert Path(res.output_path).exists()


def test_preflight_disk_check_warns_when_estimate_exceeds_free(tmp_path: Path) -> None:
    store = StateStore(tmp_path / "state.db")
    huge_mailbox = [MailboxInfo("giant@example.com", "Giant", estimated_bytes=10 * 1024**4)]
    check = preflight_disk_check(
        destination_dir=tmp_path,
        mailboxes=huge_mailbox,
        mode=MODE_FULL,
        engine=ENGINE_OUTLOOK_PST,
        state_store=store,
    )
    assert check.is_low_space is True
    assert "Low disk space warning" in check.message


def test_batch_size_cap_stops_cleanly_and_records_done_vs_pending(tmp_path: Path) -> None:
    store = StateStore(tmp_path / "state.db")
    # Each stub mailbox exports 100,000 bytes; cap at 150,000 bytes with concurrency=1 ->
    # first 2 complete (200,000 >= 150,000), remaining 2 are cleanly marked PENDING!
    engine = JobEngine(
        state_store=store,
        graph_client=StubGraphExporter(),  # type: ignore[arg-type]
        outlook_exporter=StubOutlookExporter(),  # type: ignore[arg-type]
        concurrent_mailboxes=1,
        logs_dir=tmp_path / "logs",
        batch_limit_bytes=150_000,
    )

    mailboxes = [
        MailboxInfo("m1@example.com", "Member 1"),
        MailboxInfo("m2@example.com", "Member 2"),
        MailboxInfo("m3@example.com", "Member 3"),
        MailboxInfo("m4@example.com", "Member 4"),
    ]
    # Simulate StubGraphExporter recording success in state store for m1 & m2 via real JobEngine tracking
    summary = engine.run_sync(
        mailboxes=mailboxes,
        destination_dir=tmp_path / "dest",
        mode=MODE_FULL,
        engine=ENGINE_GRAPH_EML,
    )

    assert summary.status == "batch_limit_reached"
    assert summary.batch_limit_reached is True
    assert len(summary.succeeded) == 2
    assert len(summary.pending_list) == 2
    assert {r.mailbox for r in summary.pending_list} == {"m3@example.com", "m4@example.com"}

    # Verify checkpoint report explicitly lists DONE and PENDING accounts
    cp_text = Path(summary.checkpoint_file).read_text(encoding="utf-8")
    assert "DONE ACCOUNTS (2)" in cp_text
    assert "PENDING ACCOUNTS (2)" in cp_text
    assert "m3@example.com" in cp_text
    assert "m4@example.com" in cp_text

    # Verify SQLite marked m3 & m4 as pending and inventory export works
    assert store.get_mailbox_state("m3@example.com").status_tag == "pending"  # type: ignore[union-attr]
    txt_inv, csv_inv = write_done_pending_inventory(mailboxes, store, tmp_path / "dest")
    assert txt_inv.exists() and csv_inv.exists()


def test_detects_previous_version_pst_and_skips_it(tmp_path: Path) -> None:
    store = StateStore(tmp_path / "state.db")
    dest = tmp_path / "backups"
    dest.mkdir()
    # Simulate an existing real PST created by an earlier version (40 KB)
    prev_pst = dest / "amorgan@example.com.pst"
    prev_pst.write_bytes(b"!BDN" + b"\x00" * (40 * 1024))

    engine = JobEngine(
        state_store=store,
        graph_client=StubGraphExporter(),  # type: ignore[arg-type]
        outlook_exporter=StubOutlookExporter(),  # type: ignore[arg-type]
        concurrent_mailboxes=2,
        logs_dir=tmp_path / "logs",
        skip_already_done=True,
    )
    summary = engine.run_sync(
        mailboxes=[
            MailboxInfo("amorgan@example.com", "A. Morgan"),
            MailboxInfo("newuser@example.com", "New User"),
        ],
        destination_dir=dest,
        mode=MODE_FULL,
        engine=ENGINE_OUTLOOK_PST,
    )
    assert len(summary.skipped_done) == 1
    assert summary.skipped_done[0].mailbox == "amorgan@example.com"
    assert len(summary.succeeded) == 1
    assert summary.succeeded[0].mailbox == "newuser@example.com"


def test_auto_retry_recovers_flaky_mailbox_and_manual_leaves_failed(tmp_path: Path) -> None:
    class FlakyExporter:
        def __init__(self) -> None:
            self.attempts = 0

        def export_mailbox(self, mailbox_address, display_name, destination_dir, **kwargs):
            self.attempts += 1
            if self.attempts == 1:
                raise MailboxNotFoundError(f"Mailbox '{mailbox_address}': Transient failure on attempt 1.")
            return MailboxExportResult(
                mailbox=mailbox_address,
                display_name=display_name,
                engine=ENGINE_GRAPH_EML,
                mode=MODE_FULL,
                status="completed",
                items_exported=5,
                bytes_written=10_000,
            )

    # 1. Auto retry succeeds on pass 2
    store1 = StateStore(tmp_path / "s1.db")
    flaky1 = FlakyExporter()
    eng_auto = JobEngine(
        state_store=store1,
        graph_client=flaky1,  # type: ignore[arg-type]
        logs_dir=tmp_path / "logs1",
        retry_mode="auto",
        auto_retry_passes=2,
    )
    s_auto = eng_auto.run_sync(
        mailboxes=[MailboxInfo("flaky@example.com", "Flaky")],
        destination_dir=tmp_path / "d1",
        mode=MODE_FULL,
        engine=ENGINE_GRAPH_EML,
    )
    assert s_auto.status == "completed"
    assert len(s_auto.succeeded) == 1
    assert flaky1.attempts == 2

    # 2. Manual retry stops after 1 attempt with exact failure reason
    store2 = StateStore(tmp_path / "s2.db")
    flaky2 = FlakyExporter()
    eng_manual = JobEngine(
        state_store=store2,
        graph_client=flaky2,  # type: ignore[arg-type]
        logs_dir=tmp_path / "logs2",
        retry_mode="manual",
    )
    s_manual = eng_manual.run_sync(
        mailboxes=[MailboxInfo("flaky@example.com", "Flaky")],
        destination_dir=tmp_path / "d2",
        mode=MODE_FULL,
        engine=ENGINE_GRAPH_EML,
    )
    assert s_manual.status == "completed_with_errors"
    assert len(s_manual.failed) == 1
    assert "Transient failure on attempt 1" in s_manual.failed[0].error
    assert flaky2.attempts == 1


def test_wave_pipeline_delegates_10_downloads_10_and_pauses_at_100_then_continues(tmp_path: Path) -> None:
    """v2.0.0 core workflow:
    - Delegates 10 accounts at a time and downloads those 10 BEFORE delegating the next 10.
    - Stops cleanly after 100 accounts are backed up so operator can cut PST files off disk.
    - Continues cleanly after cutting files when continue_after_checkpoint() is called,
      all the way to 230/230 without re-downloading any cut/completed account.
    """
    from src.delegation import BatchDelegationResult
    from src.job_engine import CheckpointInfo

    events: list[tuple[str, object]] = []
    delegated_batches: list[list[str]] = []
    revoked_batches: list[list[str]] = []
    checkpoints_seen: list[CheckpointInfo] = []

    class FakeEXOSession:
        def __init__(self) -> None:
            self.closed = False

        def delegate_batch(self, mailboxes, auto_mapping=False, on_item=None, cancel_event=None):
            batch = list(mailboxes)
            delegated_batches.append(batch)
            events.append(("delegate", len(batch)))
            return BatchDelegationResult(newly_granted=batch)

        def revoke_batch(self, mailboxes, cancel_event=None):
            batch = list(mailboxes)
            revoked_batches.append(batch)
            events.append(("revoke", len(batch)))
            return batch, {}

        def close(self) -> None:
            self.closed = True

    class RecordingPSTExporter:
        def __init__(self, store: StateStore) -> None:
            self.store = store
            self.exported: list[str] = []

        def export_mailbox(self, mailbox_address, display_name, destination_dir, mode="full", **kwargs):
            self.exported.append(mailbox_address)
            events.append(("export", mailbox_address))
            pst = Path(destination_dir) / f"{mailbox_address}.pst"
            pst.write_bytes(b"!BDN" + b"\x00" * (40 * 1024))
            self.store.record_mailbox_success(
                mailbox_address=mailbox_address,
                display_name=display_name,
                engine=ENGINE_OUTLOOK_PST,
                mode=mode,
                watermark="2026-12-10T00:00:00Z",
                items_exported_this_run=10,
                bytes_written=40 * 1024,
                output_path=str(pst),
            )
            return MailboxExportResult(
                mailbox=mailbox_address,
                display_name=display_name,
                engine=ENGINE_OUTLOOK_PST,
                mode=mode,
                status="completed",
                items_exported=10,
                bytes_written=40 * 1024,
                output_path=str(pst),
            )

    dest = tmp_path / "psts"
    dest.mkdir()
    store = StateStore(tmp_path / "wave_state.db")
    exporter = RecordingPSTExporter(store)
    exo = FakeEXOSession()

    all_230 = [MailboxInfo(f"user{i:03d}@example.com", f"User {i:03d}") for i in range(1, 231)]

    engine = JobEngine(
        state_store=store,
        outlook_exporter=exporter,  # type: ignore[arg-type]
        logs_dir=tmp_path / "logs",
        auto_delegate_batches=True,
        operator_email="admin@example.com",
        delegate_batch_size=10,
        checkpoint_accounts=100,
        revoke_after_batch=True,
        delegation_settle_seconds=0,
        exo_session_factory=lambda: exo,
    )

    def _on_cp(cp: CheckpointInfo) -> None:
        checkpoints_seen.append(cp)
        # Simulate operator cutting ALL .pst files out of dest to free disk space!
        for f in dest.glob("*.pst"):
            f.unlink()
        engine.continue_after_checkpoint()

    summary = engine.run_sync(
        mailboxes=all_230,
        destination_dir=dest,
        mode=MODE_FULL,
        engine=ENGINE_OUTLOOK_PST,
        on_checkpoint=_on_cp,
    )

    assert summary.status == "completed"
    assert len(summary.succeeded) == 230
    assert len(exporter.exported) == 230
    assert exo.closed is True

    # Exact 23 batches of 10: 10*10=100 (CP 1), 10*10=100 (CP 2), 3*10=30 (done)
    assert len(delegated_batches) == 23
    assert all(len(b) == 10 for b in delegated_batches)
    assert len(revoked_batches) == 23

    # Checkpoints fired at exact 100 and 200 accounts backed up
    assert len(checkpoints_seen) == 2
    assert checkpoints_seen[0].backed_up_in_cycle == 100
    assert checkpoints_seen[0].remaining_pending == 130
    assert checkpoints_seen[1].backed_up_in_cycle == 100
    assert checkpoints_seen[1].remaining_pending == 30

    # Strict wave ordering: Batch 1's 10 exports happen BEFORE Batch 2 is delegated!
    assert events[0] == ("delegate", 10)
    assert all(ev[0] == "export" for ev in events[1:11])
    assert events[11] == ("revoke", 10)
    assert events[12] == ("delegate", 10)

    # Re-running after operator cut ALL .pst files off disk skips all 230 already-DONE accounts!
    for f in dest.glob("*.pst"):
        f.unlink()
    exporter.exported.clear()
    delegated_batches.clear()
    summary2 = engine.run_sync(
        mailboxes=all_230,
        destination_dir=dest,
        mode=MODE_FULL,
        engine=ENGINE_OUTLOOK_PST,
    )
    assert len(summary2.skipped_done) == 230
    assert len(exporter.exported) == 0
    assert len(delegated_batches) == 0



