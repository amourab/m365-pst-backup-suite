"""Tests for v2.2 Unattended Server Edition:
- Google Drive folder ID parsing, upload + strict size/MD5 verification + safe local delete
- Refusal to upload .inprogress.pst or delete local file on verification mismatch
- Hourly Outlook status email report formatting and COM send
- ServerKeepAwakeGuard start/stop lifecycle
"""

from __future__ import annotations

import json
from pathlib import Path

from src.config import ENGINE_OUTLOOK_PST, MODE_FULL
from src.gdrive_uploader import (
    GoogleDriveUploader,
    GoogleDriveUploadQueue,
    compute_file_md5,
    parse_gdrive_folder_id,
)
from src.server_guard import ServerKeepAwakeGuard
from src.state_store import COMPLETED_LEDGER_FILENAME, StateStore
from src.status_mailer import (
    HourlyStatusReporter,
    StatusSnapshot,
    build_status_email_html,
    build_status_email_subject,
)


TEST_GDRIVE_ID = "1ExampleDriveFolderId1234567890"
TEST_GDRIVE_URL = f"https://drive.google.com/drive/folders/{TEST_GDRIVE_ID}?usp=sharing"


def test_parse_gdrive_folder_id_handles_sharing_url_and_raw_id() -> None:
    assert parse_gdrive_folder_id(TEST_GDRIVE_URL) == TEST_GDRIVE_ID
    assert parse_gdrive_folder_id(TEST_GDRIVE_ID) == TEST_GDRIVE_ID
    assert parse_gdrive_folder_id("") == ""


def test_gdrive_upload_verifies_size_and_md5_before_deleting_local_pst(tmp_path: Path) -> None:
    dest = tmp_path / "E_backup"
    dest.mkdir()
    pst = dest / "user1@example.com.pst"
    pst.write_bytes(b"PSTDATA!" * 8192)  # 64 KB
    md5_hex = compute_file_md5(pst)
    size_b = pst.stat().st_size

    store = StateStore(tmp_path / "state.db")
    store.record_mailbox_success(
        mailbox_address="user1@example.com",
        display_name="User One",
        engine=ENGINE_OUTLOOK_PST,
        mode=MODE_FULL,
        watermark="2026-12-12T00:00:00Z",
        items_exported_this_run=50,
        bytes_written=size_b,
        output_path=str(pst),
    )

    calls: list[list[str]] = []

    def _fake_rclone(args: list[str]) -> tuple[int, str, str]:
        calls.append(args)
        if args[0] == "copyto":
            assert "--drive-root-folder-id" in args
            assert "1ExampleDriveFolderId1234567890" in args
            return 0, "", ""
        if args[0] == "lsjson":
            return 0, json.dumps([{"Name": pst.name, "Size": size_b, "Hashes": {"md5": md5_hex}}]), ""
        return 1, "", "unexpected"

    uploader = GoogleDriveUploader(
        state_store=store,
        folder_url_or_id="https://drive.google.com/drive/folders/1ExampleDriveFolderId1234567890?usp=sharing",
        rclone_runner=_fake_rclone,
    )
    res = uploader.upload_verify_and_cleanup(
        local_pst=pst,
        mailbox_address="user1@example.com",
        destination_dir=dest,
        delete_after_verify=True,
    )
    assert res.uploaded is True
    assert res.verified is True
    assert res.local_deleted is True
    assert not pst.exists()  # Local PST deleted ONLY after verified match!

    # Account MUST stay permanently marked DONE + uploaded in SQLite and portable ledger!
    st = store.get_mailbox_state("user1@example.com")
    assert st is not None
    assert st.status_tag == "done"
    assert st.gdrive_uploaded is True

    ledger = json.loads((dest / COMPLETED_LEDGER_FILENAME).read_text(encoding="utf-8"))
    assert ledger["user1@example.com"]["uploaded_to_gdrive"] is True
    assert ledger["user1@example.com"]["local_deleted"] is True


def test_gdrive_upload_keeps_local_file_safe_on_md5_mismatch_and_blocks_inprogress(tmp_path: Path) -> None:
    dest = tmp_path / "E_backup"
    dest.mkdir()
    pst = dest / "user2@example.com.pst"
    pst.write_bytes(b"ABCD" * 16384)
    inprog = dest / "user3@example.com.inprogress.pst"
    inprog.write_bytes(b"PARTIAL" * 16384)

    store = StateStore(tmp_path / "state.db")

    def _bad_md5_rclone(args: list[str]) -> tuple[int, str, str]:
        if args[0] == "copyto":
            return 0, "", ""
        if args[0] == "lsjson":
            return 0, json.dumps([{"Name": pst.name, "Size": pst.stat().st_size, "Hashes": {"md5": "00000000000000000000000000000000"}}]), ""
        return 1, "", "err"

    uploader = GoogleDriveUploader(
        state_store=store,
        folder_url_or_id="1ExampleDriveFolderId1234567890",
        rclone_runner=_bad_md5_rclone,
    )

    # 1. Must refuse .inprogress.pst completely
    res_inprog = uploader.upload_verify_and_cleanup(inprog, "user3@example.com", dest, delete_after_verify=True)
    assert res_inprog.uploaded is False
    assert inprog.exists()

    # 2. Must NOT delete local PST when remote MD5 mismatches!
    res_bad = uploader.upload_verify_and_cleanup(pst, "user2@example.com", dest, delete_after_verify=True)
    assert res_bad.uploaded is True
    assert res_bad.verified is False
    assert res_bad.local_deleted is False
    assert pst.exists()


def test_gdrive_queue_sweeps_existing_completed_psts_only(tmp_path: Path) -> None:
    dest = tmp_path / "E_backup"
    dest.mkdir()
    done_pst = dest / "ready@example.com.pst"
    done_pst.write_bytes(b"R" * 65536)
    inprog_pst = dest / "partial@example.com.inprogress.pst"
    inprog_pst.write_bytes(b"P" * 65536)

    store = StateStore(tmp_path / "state.db")
    md5_hex = compute_file_md5(done_pst)
    size_b = done_pst.stat().st_size

    def _ok_rclone(args: list[str]) -> tuple[int, str, str]:
        if args[0] == "copyto":
            return 0, "", ""
        return 0, json.dumps([{"Name": done_pst.name, "Size": size_b, "Hashes": {"md5": md5_hex}}]), ""

    uploader = GoogleDriveUploader(store, "1ExampleDriveFolderId1234567890", rclone_runner=_ok_rclone)
    q = GoogleDriveUploadQueue(uploader, dest, delete_after_verify=True)
    q.start()
    queued = q.enqueue_existing_completed_psts()
    assert queued == 1
    q.stop_and_wait(drain=True)
    stats = q.get_stats()
    assert stats.uploaded_count == 1
    assert stats.freed_bytes == size_b
    assert not done_pst.exists()
    assert inprog_pst.exists()


def test_hourly_outlook_status_mailer_formats_and_sends_heartbeat() -> None:
    sent_mails: list[dict[str, str]] = []

    class _FakeMail:
        def __init__(self) -> None:
            self.To = ""
            self.Subject = ""
            self.HTMLBody = ""
        def Send(self) -> None:
            sent_mails.append({"to": self.To, "subject": self.Subject, "body": self.HTMLBody})

    class _FakeApp:
        def CreateItem(self, kind: int):
            assert kind == 0
            return _FakeMail()

    done_counter = [12]
    uploaded_counter = [10]

    def _snap(ev: str) -> StatusSnapshot:
        return StatusSnapshot(
            event_type=ev,
            server_name="M365-BACKUP-SRV",
            operator_email="admin@example.com",
            destination_dir=r"C:\MailboxBackups",
            total_mailboxes=200,
            done_total=done_counter[0],
            pending_total=200 - done_counter[0],
            uploaded_gdrive_total=uploaded_counter[0],
            upload_freed_bytes=5 * (1024 ** 3),
            current_batch=2,
            total_batches=20,
            active_mailbox="alex@example.com",
            phase_label="Downloading Batch 2/20",
            elapsed_seconds=3600,
            free_disk_bytes=240 * (1024 ** 3),
            total_disk_bytes=256 * (1024 ** 3),
            recent_completed=["amorgan@example.com (29.4 MB)"],
        )

    rep = HourlyStatusReporter(
        to_email="alerts@example.com",
        interval_minutes=60,
        snapshot_provider=_snap,
        outlook_factory=lambda: _FakeApp(),
    )
    ok1, _ = rep.send_now("STARTED")
    assert ok1 is True

    # Simulate 1 hour later with +8 more accounts backed up and +8 uploaded
    done_counter[0] = 20
    uploaded_counter[0] = 18
    ok2, _ = rep.send_now("HOURLY HEARTBEAT")
    assert ok2 is True
    assert len(sent_mails) == 2
    assert sent_mails[1]["to"] == "alerts@example.com"
    assert "20/200 Done (+8/hr)" in sent_mails[1]["subject"]
    assert "18 Uploaded" in sent_mails[1]["subject"]
    assert "M365-BACKUP-SRV" in sent_mails[1]["body"]
    assert "+8 in last hour" in sent_mails[1]["body"]


def test_server_keep_awake_guard_lifecycle() -> None:
    guard = ServerKeepAwakeGuard()
    assert guard.is_active is False
    guard.start(hwnd=None)
    assert guard.is_active is True
    guard.stop()
    assert guard.is_active is False


def test_pst_binary_header_verifier_and_empty_265kb_stub_and_legacy_rescue(tmp_path: Path) -> None:
    import struct
    from src.outlook_export import verify_pst_binary_header

    dest = tmp_path / "E_backup"
    dest.mkdir()

    # Valid Unicode PST header (!BDN + wVer=23 at offset 10)
    valid_hdr = b"!BDN" + b"\x00" * 6 + struct.pack("<H", 23) + b"\x00" * 4096
    good_pst = dest / "good@example.com.pst"
    good_pst.write_bytes(valid_hdr + b"\x00" * (400 * 1024))
    ok_h, msg_h = verify_pst_binary_header(good_pst)
    assert ok_h is True and "Unicode PST" in msg_h

    # Corrupt file missing !BDN must fail header check
    corrupt_pst = dest / "corrupt@example.com.pst"
    corrupt_pst.write_bytes(b"BAD!" + b"\x00" * 2048)
    ok_bad, _ = verify_pst_binary_header(corrupt_pst)
    assert ok_bad is False

    # Untracked empty 265 KB (271,360 B) Outlook PST stub MUST NOT be falsely marked DONE
    stub_265 = dest / "stub_user@example.com.pst"
    stub_265.write_bytes(b"!BDN" + b"\x00" * (271360 - 4))

    # Active export with .exporting marker MUST be ignored
    active_pst = dest / "busy@example.com.pst"
    active_pst.write_bytes(valid_hdr + b"\x00" * (500 * 1024))
    (dest / "busy@example.com.pst.exporting").write_text("exporting", encoding="utf-8")

    # Legacy completed >280 KB .inprogress.pst with DONE state MUST be auto-rescued to .pst
    legacy_inprog = dest / "legacy_user@example.com.inprogress.pst"
    legacy_inprog.write_bytes(valid_hdr + b"\x00" * (500 * 1024))

    store = StateStore(tmp_path / "state.db")
    store.record_mailbox_success(
        mailbox_address="legacy_user@example.com",
        display_name="Legacy User",
        engine=ENGINE_OUTLOOK_PST,
        mode=MODE_FULL,
        watermark="2026-12-12T11:37:00Z",
        items_exported_this_run=250,
        bytes_written=legacy_inprog.stat().st_size,
        output_path=str(legacy_inprog),
    )

    found = store.scan_destination_for_existing_backups(dest, recursive=True)
    found_addrs = {addr for addr, _, _ in found}
    assert "good@example.com" in found_addrs
    assert "legacy_user@example.com" in found_addrs
    assert (dest / "legacy_user@example.com.pst").exists()
    assert not legacy_inprog.exists()
    assert "stub_user@example.com" not in found_addrs  # Empty 265 KB stub rejected!
    assert "busy@example.com" not in found_addrs       # .exporting active file ignored!


def test_pst_usability_verifier_rejects_false_zero_item_when_exchange_has_emails(tmp_path: Path) -> None:
    import pytest
    from src.outlook_export import OutlookExportError, OutlookPSTExporter
    from tests.test_outlook_export import FakeFolder, FakeNamespace, FakeOutlookApp, FakeStore

    # Simulate Outlook returning 0 items in Inbox (e.g. un-synced Cached Mode store)
    empty_inbox = FakeFolder("Inbox", items=[])
    root = FakeFolder("staff@example.com", subfolders=[empty_inbox])
    empty_inbox.Parent = root

    ns = FakeNamespace({})
    ns.Stores._items.append(FakeStore("staff@example.com", root))

    store = StateStore(tmp_path / "state.db")
    exporter = OutlookPSTExporter(
        state_store=store,
        outlook_factory=lambda: FakeOutlookApp(ns),
        sleep_fn=lambda _: None,
    )
    out_dir = tmp_path / "out"

    # Case 1: Exchange Online reports 500 Inbox + 100 Sent emails -> MUST FAIL usability check!
    with pytest.raises(OutlookExportError, match="PST usability check FAILED"):
        exporter.export_mailbox(
            mailbox_address="staff@example.com",
            display_name="Staff",
            destination_dir=out_dir,
            mode=MODE_FULL,
            expected_server_stats={"inbox_items": 500, "sent_items": 100, "total_items": 650},
        )
    # .exporting marker MUST still exist and mailbox MUST NOT be marked DONE!
    assert (out_dir / "staff@example.com.pst.exporting").exists()
    assert store.get_mailbox_state("staff@example.com") is None

    # Case 2: Exchange Online confirms 0 Inbox + 0 Sent emails -> VERIFIED EMPTY ✓ succeeds!
    res_empty = exporter.export_mailbox(
        mailbox_address="staff@example.com",
        display_name="Staff",
        destination_dir=out_dir,
        mode=MODE_FULL,
        expected_server_stats={"inbox_items": 0, "sent_items": 0, "total_items": 0},
    )
    assert res_empty.status == "completed"
    assert res_empty.items_exported == 0
    assert not (out_dir / "staff@example.com.pst.exporting").exists()
    assert store.get_mailbox_state("staff@example.com").status_tag == "done"


def test_outlook_export_handles_lingering_pst_file_lock_without_false_failure(
    tmp_path: Path, monkeypatch
) -> None:
    """Reproduces the real Windows Classic Outlook Errno 13 lock after RemoveStore and verifies PASS."""
    from datetime import datetime, timezone
    from src import outlook_export
    from tests.test_outlook_export import (
        FakeFolder,
        FakeNamespace,
        FakeOutlookApp,
        FakeSourceItem,
        FakeStore,
    )

    now_dt = datetime(2026, 12, 12, 12, 0, tzinfo=timezone.utc)
    inbox = FakeFolder(
        "Inbox",
        items=[
            FakeSourceItem("e1", "<m1@example.com>", "Hello", now_dt, False),
            FakeSourceItem("e2", "<m2@example.com>", "World", now_dt, True),
        ],
    )
    root = FakeFolder("locked_user@example.com", subfolders=[inbox])
    inbox.Parent = root

    ns = FakeNamespace({})
    ns.Stores._items.append(FakeStore("locked_user@example.com", root))

    store = StateStore(tmp_path / "state.db")
    exporter = outlook_export.OutlookPSTExporter(
        state_store=store,
        outlook_factory=lambda: FakeOutlookApp(ns),
        sleep_fn=lambda _: None,
    )

    # Simulate Classic Outlook holding an exclusive OS file handle on the PST after RemoveStore
    monkeypatch.setattr(
        outlook_export,
        "inspect_pst_binary_header",
        lambda p: ("locked", f"Outlook still holds an exclusive file handle on '{p.name}': [Errno 13] Permission denied"),
    )

    out_dir = tmp_path / "out"
    res = exporter.export_mailbox(
        mailbox_address="locked_user@example.com",
        display_name="Locked User",
        destination_dir=out_dir,
        mode=MODE_FULL,
        expected_server_stats={"inbox_items": 2, "sent_items": 0, "total_items": 2},
    )
    assert res.status == "completed"
    assert res.items_exported == 2
    assert not (out_dir / "locked_user@example.com.pst.exporting").exists()
    assert store.get_mailbox_state("locked_user@example.com").status_tag == "done"


def test_sanitize_destination_folder_rescues_locked_and_quarantines_stubs(tmp_path: Path) -> None:
    dest = tmp_path / "MailboxBackups"
    dest.mkdir()
    store = StateStore(tmp_path / "state.db")
    bdn_hdr = b"!BDN" + b"\x00" * 6 + b"\x17\x00"

    # 1. Stale probe files
    (dest / ".write_test_20261212_085250").write_bytes(b"")
    (dest / "_pst_selftest_probe.pst").write_bytes(b"test")

    # 2. '[Errno 13] Permission denied' completed PST (MUST be rescued as DONE!)
    eab = dest / "locked_user@example.com.pst"
    eab.write_bytes(bdn_hdr + b"\x00" * (400 * 1024))
    (dest / "locked_user@example.com.pst.exporting").write_text("exporting", encoding="utf-8")
    store.record_mailbox_error(
        "locked_user@example.com",
        "Mailbox 'locked_user@example.com': PST usability check FAILED — Could not inspect PST header 'locked_user@example.com.pst': [Errno 13] Permission denied",
        "Locked User",
    )

    # 3. Unverified empty 265 KB stub (MUST be quarantined & reset)
    stub = dest / "stub_user@example.com.pst"
    stub.write_bytes(bdn_hdr + b"\x00" * (265 * 1024 - len(bdn_hdr)))

    # 4. Aborted empty legacy .inprogress.pst stub (MUST be quarantined)
    aborted = dest / "aborted_user@example.com.inprogress.pst"
    aborted.write_bytes(bdn_hdr + b"\x00" * (265 * 1024 - len(bdn_hdr)))

    # 5. Foreign PST file (MUST be left untouched and noted)
    foreign = dest / "Jane Doe (jdoe).pst"
    foreign.write_bytes(bdn_hdr + b"\x00" * (265 * 1024 - len(bdn_hdr)))

    rep = store.sanitize_destination_folder(dest, clean_temp=False)
    assert rep.probes_removed == 2
    assert rep.rescued_inprogress == 1
    assert rep.quarantined_invalid == 2
    assert "Jane Doe (jdoe).pst" in rep.foreign_files_found

    # Rescued PST is clean and marked DONE
    assert eab.exists()
    assert not (dest / "locked_user@example.com.pst.exporting").exists()
    assert store.get_mailbox_state("locked_user@example.com").status_tag == "done"

    # Bad stubs moved to _quarantine_invalid and NOT re-imported by scanner
    assert not stub.exists()
    assert not aborted.exists()
    assert (dest / "_quarantine_invalid" / "stub_user@example.com.pst").exists()
    assert foreign.exists()

    scanned = {a for a, _, _ in store.scan_destination_for_existing_backups(dest, recursive=True)}
    assert "locked_user@example.com" in scanned
    assert "stub_user@example.com" not in scanned


def test_resource_manager_adaptive_bwlimit_network_and_disk_guards(tmp_path: Path) -> None:
    from src.resource_manager import ResourceManager

    probe_calls = {"n": 0}

    def fake_probe() -> tuple[bool, float, str]:
        probe_calls["n"] += 1
        if probe_calls["n"] == 1:
            return False, 0.0, "offline"
        return True, 28.0, "outlook.office365.com:443 reachable (28 ms)"

    free_state = {"free": 5 * (1024 ** 3)}  # 5 GB free (< 15 GB floor)

    def fake_disk(_path: str) -> tuple[int, int, int]:
        tot = 256 * (1024 ** 3)
        return tot, tot - free_state["free"], free_state["free"]

    rm = ResourceManager(
        boost_enabled=True,
        gdrive_bwlimit_during_export="15M",
        min_free_disk_gb=15.0,
        network_probe_fn=fake_probe,
        disk_usage_fn=fake_disk,
    )

    # Adaptive rclone bandwidth limit: 15M while exporting, unlimited when idle
    assert rm.get_effective_rclone_bwlimit() is None
    rm.set_export_active(True)
    assert rm.get_effective_rclone_bwlimit() == "15M"
    rm.set_export_active(False)
    assert rm.get_effective_rclone_bwlimit() is None

    # Network guard waits out transient drop and recovers cleanly
    assert rm.wait_for_network_ready(max_wait_seconds=10.0, poll_interval=0.05) is True
    assert probe_calls["n"] == 2

    # Disk pressure detection
    is_low, free_b = rm.check_disk_pressure(tmp_path)
    assert is_low is True
    assert free_b == 5 * (1024 ** 3)


def test_gdrive_upload_queue_defers_locked_pst_and_requeues_after_unlock(
    tmp_path: Path, monkeypatch
) -> None:
    import time
    from src import outlook_export

    dest = tmp_path / "backup"
    dest.mkdir()
    pst = dest / "user1@example.com.pst"
    bdn_hdr = b"!BDN" + b"\x00" * 6 + b"\x17\x00"
    pst.write_bytes(bdn_hdr + b"Z" * (64 * 1024))
    expected_md5 = compute_file_md5(pst)
    expected_size = pst.stat().st_size

    lock_flag = {"locked": True}
    real_inspect = outlook_export.inspect_pst_binary_header

    def fake_inspect(p: Path) -> tuple[str, str]:
        if lock_flag["locked"]:
            return "locked", "Outlook holds handle"
        return real_inspect(p)

    monkeypatch.setattr(outlook_export, "inspect_pst_binary_header", fake_inspect)

    def fake_rclone(args: list[str]) -> tuple[int, str, str]:
        if args[0] == "copyto":
            return 0, "", ""
        if args[0] == "lsjson":
            return 0, json.dumps([{"Name": pst.name, "Size": expected_size, "Hashes": {"md5": expected_md5}}]), ""
        return 1, "", "unexpected"

    store = StateStore(tmp_path / "state.db")
    uploader = GoogleDriveUploader(
        state_store=store,
        folder_url_or_id="1ExampleDriveFolderId1234567890",
        rclone_runner=fake_rclone,
    )
    q = GoogleDriveUploadQueue(uploader=uploader, destination_dir=dest, delete_after_verify=True)
    q.start()
    q.enqueue(pst, "user1@example.com")

    # Wait briefly for worker to hit lock and defer cleanly (0 failures!)
    deadline = time.monotonic() + 5.0
    while time.monotonic() < deadline:
        st = q.get_stats()
        if st.locked_count == 1:
            break
        time.sleep(0.05)

    st_locked = q.get_stats()
    assert st_locked.locked_count == 1
    assert st_locked.failed_count == 0
    assert pst.exists()

    # Simulate Outlook restart releasing the file handle -> requeue & drain!
    lock_flag["locked"] = False
    assert q.requeue_deferred_locked() == 1
    q.stop_and_wait(drain=True, timeout=10.0)

    st_final = q.get_stats()
    assert st_final.uploaded_count == 1
    assert st_final.failed_count == 0
    assert st_final.locked_count == 0
    assert not pst.exists()


def test_job_engine_skips_accounts_already_online_on_gdrive_and_downloads_smallest_to_biggest(
    tmp_path: Path,
) -> None:
    """v2.2.3 guarantees:
    1. Accounts already uploaded to Google Drive online are skipped automatically (zero duplication!).
    2. Remaining pending accounts are downloaded globally from SMALLEST to BIGGEST across waves!
    """
    from src.cloud_manager_core import RemoteDriveFile, RemoteDriveInventory
    from src.config import ENGINE_OUTLOOK_PST
    from src.delegation import BatchDelegationResult
    from src.graph_client import MailboxExportResult, MailboxInfo
    from src.job_engine import JobEngine

    dest = tmp_path / "psts"
    dest.mkdir()
    store = StateStore(tmp_path / "state.db")

    # 5 accounts in alphabetical order with mixed sizes; 'already_online@example.com' is ALREADY on Drive!
    mailboxes = [
        MailboxInfo("already_online@example.com", "Already Online"),
        MailboxInfo("giant@example.com", "Giant Mailbox"),
        MailboxInfo("medium@example.com", "Medium Mailbox"),
        MailboxInfo("tiny@example.com", "Tiny Mailbox"),
        MailboxInfo("small@example.com", "Small Mailbox"),
    ]

    # Mock online Google Drive folder containing already_online@example.com.pst (50 MB)
    # AND an empty 265 KB stub for 'tiny@example.com.pst' (MUST NOT skip 265 KB unverified stub!)
    fake_remote = RemoteDriveInventory(
        files=[
            RemoteDriveFile(
                file_id="id1",
                name="already_online@example.com.pst",
                mailbox="already_online@example.com",
                size_bytes=50 * 1024 * 1024,
                md5="abc123",
                mod_time="2026-12-14 10:00",
                health="valid",
            ),
            RemoteDriveFile(
                file_id="id2",
                name="tiny@example.com.pst",
                mailbox="tiny@example.com",
                size_bytes=265 * 1024,
                md5="stub",
                mod_time="2026-12-14 10:01",
                health="stub_265kb",
            ),
        ]
    )

    class FakeSizingEXO:
        def __init__(self) -> None:
            self.size_queries: list[list[str]] = []
            self.delegated: list[list[str]] = []

        def get_mailbox_sizes(self, addrs, cancel_event=None, on_progress=None):
            self.size_queries.append(list(addrs))
            return {
                "giant@example.com": {"size_bytes": 9 * 1024**3, "total_items": 20000},
                "medium@example.com": {"size_bytes": 200 * 1024**2, "total_items": 1500},
                "small@example.com": {"size_bytes": 15 * 1024**2, "total_items": 120},
                "tiny@example.com": {"size_bytes": 500 * 1024, "total_items": 8},
            }

        def delegate_batch(self, addrs, auto_mapping=False, on_item=None, cancel_event=None):
            self.delegated.append(list(addrs))
            return BatchDelegationResult(newly_granted=list(addrs))

        def close(self) -> None:
            pass

    export_order: list[str] = []

    class OrderRecordingExporter:
        def export_mailbox(self, mailbox_address, display_name, destination_dir, mode="full", **kwargs):
            export_order.append(mailbox_address)
            pst = Path(destination_dir) / f"{mailbox_address}.pst"
            pst.write_bytes(b"!BDN" + b"\x00" * (40 * 1024))
            return MailboxExportResult(
                mailbox=mailbox_address,
                display_name=display_name,
                engine=ENGINE_OUTLOOK_PST,
                mode=mode,
                status="completed",
                items_exported=5,
                bytes_written=40 * 1024,
                output_path=str(pst),
            )

    exo = FakeSizingEXO()
    eng = JobEngine(
        state_store=store,
        outlook_exporter=OrderRecordingExporter(),  # type: ignore[arg-type]
        logs_dir=tmp_path / "logs",
        auto_delegate_batches=True,
        delegate_batch_size=2,  # 2 batches of 2 -> Batch 1 MUST get [tiny, small], Batch 2 [medium, giant]!
        delegation_settle_seconds=0,
        exo_session_factory=lambda: exo,
        sync_online_gdrive_records=True,
        sort_smallest_first=True,
        remote_inventory_provider=lambda: fake_remote,
    )

    summary = eng.run_sync(
        mailboxes=mailboxes,
        destination_dir=dest,
        mode=MODE_FULL,
        engine=ENGINE_OUTLOOK_PST,
    )

    # 1. already_online@example.com skipped automatically using Google Drive online record!
    assert [r.mailbox for r in summary.skipped_done] == ["already_online@example.com"]
    assert "already_online@example.com" not in export_order

    # 2. Remaining 4 downloaded strictly SMALLEST -> BIGGEST across waves!
    assert export_order == [
        "tiny@example.com",
        "small@example.com",
        "medium@example.com",
        "giant@example.com",
    ]
    assert exo.delegated == [
        ["tiny@example.com", "small@example.com"],
        ["medium@example.com", "giant@example.com"],
    ]

    # 3. Exchange sizes were cached in SQLite for instant sorting on subsequent runs!
    cached_sizes = store.load_mailbox_sizes()
    assert cached_sizes["tiny@example.com"][0] == 500 * 1024
    assert cached_sizes["giant@example.com"][0] == 9 * 1024**3


def test_target_csv_loader_power_requests_and_high_power_ecoqos(tmp_path: Path) -> None:
    """Verify generic CSV/TXT target loader, Modern Standby kernel power requests, and EcoQoS disable."""
    import os
    from src.resource_manager import ResourceManager, disable_process_power_throttling
    from src.server_guard import ServerKeepAwakeGuard, check_ac_power_status
    from src.target_list import load_target_accounts_file

    sample_csv = tmp_path / "targets.csv"
    sample_csv.write_text(
        "Name,Email\n"
        "Alice Johnson,alice@example.com\n"
        "Bob Smith,bob@example.com\n"
        "Duplicate Alice,ALICE@example.com\n"
        "Shared Finance,finance@example.com\n",
        encoding="utf-8",
    )
    mbs = load_target_accounts_file(sample_csv)
    assert len(mbs) == 3
    assert [m.address for m in mbs] == ["alice@example.com", "bob@example.com", "finance@example.com"]
    assert mbs[0].display_name == "Alice Johnson"

    sample_txt = tmp_path / "targets.txt"
    sample_txt.write_text(
        "# Comment line\n"
        "Carol Lee, carol@example.com\n"
        "dave@example.com\n",
        encoding="utf-8",
    )
    txt_mbs = load_target_accounts_file(sample_txt)
    assert [(m.display_name, m.address) for m in txt_mbs] == [
        ("Carol Lee", "carol@example.com"),
        ("dave@example.com", "dave@example.com"),
    ]

    # Kernel PowerRequest (Modern Standby lock) + AC power check cleanly acquire & release
    logs: list[str] = []
    guard = ServerKeepAwakeGuard(on_log=logs.append)
    guard.start()
    assert guard.is_active is True
    on_ac, batt_pct, _saver = check_ac_power_status()
    assert on_ac in (True, False, None)
    assert -1 <= batt_pct <= 100
    guard.stop()
    assert guard.is_active is False

    # EcoQoS disable + High-Power priority boost cleanly apply & restore on current process
    if os.name == "nt":
        assert disable_process_power_throttling(os.getpid(), disable=True) is True
        assert disable_process_power_throttling(os.getpid(), disable=False) is True
    rm = ResourceManager(boost_enabled=True, high_power_mode=True)
    ok_b, _ = rm.apply_export_priorities()
    assert ok_b is True or os.name != "nt"
    rm.restore_normal_priorities()




