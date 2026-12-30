"""Unit tests for standalone M365 PST Cloud Manager."""

from __future__ import annotations

import json
from pathlib import Path

from src.cloud_manager_core import (
    DEFAULT_EXPORT_FOLDER,
    ONEDRIVE_REMOTE_NAME,
    PROVIDER_GDRIVE,
    PROVIDER_ONEDRIVE,
    CloudManagerSettings,
    CloudStorageClient,
    CloudWatchEngine,
    inspect_export_folder,
    parse_rclone_progress_line,
)
from src.gdrive_uploader import compute_file_md5
from src.state_store import COMPLETED_LEDGER_FILENAME, StateStore

TEST_GDRIVE_ID = "1ExampleDriveFolderId1234567890"
TEST_GDRIVE_URL = f"https://drive.google.com/drive/folders/{TEST_GDRIVE_ID}?usp=sharing"


def _make_valid_pst(path: Path, payload: bytes = b"A" * (64 * 1024)) -> tuple[int, str]:
    bdn = b"!BDN" + b"\x00" * 6 + b"\x17\x00"
    path.write_bytes(bdn + payload)
    return path.stat().st_size, compute_file_md5(path)


def test_cloud_manager_defaults_and_progress_parser(tmp_path: Path) -> None:
    cfg = CloudManagerSettings.load(tmp_path / "missing.json")
    assert cfg.provider == PROVIDER_GDRIVE
    assert cfg.gdrive_folder_url == ""
    assert cfg.export_folder == DEFAULT_EXPORT_FOLDER

    parsed = parse_rclone_progress_line("412.50 MiB / 1.600 GiB, 25%, 18.42 MiB/s, ETA 1m05s")
    assert parsed == (25.0, "412.50 MiB", "1.600 GiB", "18.42 MiB/s", "1m05s")
    assert parse_rclone_progress_line("unrelated log text") is None


def test_inspect_export_folder_classifies_all_states_safely(tmp_path: Path) -> None:
    dest = tmp_path / "MailboxBackups"
    dest.mkdir()
    store = StateStore(tmp_path / "state.db")

    # 1. Valid completed PST -> ready
    _make_valid_pst(dest / "good@example.com.pst", b"X" * (400 * 1024))

    # 2. Active export (.exporting sibling) -> exporting (MUST NOT be ready!)
    _make_valid_pst(dest / "active@example.com.pst", b"Y" * (400 * 1024))
    (dest / "active@example.com.pst.exporting").write_text("exporting", encoding="utf-8")

    # 3. Unverified empty 265 KB stub -> invalid_stub
    bdn = b"!BDN" + b"\x00" * 6 + b"\x17\x00"
    (dest / "stub@example.com.pst").write_bytes(bdn + b"\x00" * (265 * 1024 - len(bdn)))

    # 4. Corrupt non-!BDN file -> corrupt
    (dest / "bad@example.com.pst").write_bytes(b"NOPE" * 16_000)

    # 5. Legacy .inprogress.pst -> inprogress
    (dest / "old@example.com.inprogress.pst").write_bytes(bdn + b"\x00" * (400 * 1024))

    # 6. Probe file -> probe
    (dest / ".write_test_20261212_085250").write_bytes(b"")

    # 7. Foreign file -> foreign
    (dest / "Jane Doe (jdoe).pst").write_bytes(bdn + b"\x00" * (265 * 1024 - len(bdn)))

    scan = inspect_export_folder(dest, store)
    assert scan.has_active_export is True
    by_name = {e.filename: e.state for e in scan.entries}
    assert by_name["good@example.com.pst"] == "ready"
    assert by_name["active@example.com.pst"] == "exporting"
    assert by_name["stub@example.com.pst"] == "invalid_stub"
    assert by_name["bad@example.com.pst"] == "corrupt"
    assert by_name["old@example.com.inprogress.pst"] == "inprogress"
    assert by_name[".write_test_20261212_085250"] == "probe"
    assert by_name["Jane Doe (jdoe).pst"] == "foreign"
    assert [e.filename for e in scan.ready_entries] == ["good@example.com.pst"]


def test_cloud_watch_engine_dedups_existing_remote_uploads_new_and_updates_ledger(tmp_path: Path) -> None:
    dest = tmp_path / "export"
    dest.mkdir()
    store = StateStore(tmp_path / "state.db")

    # File 1: already exists on Google Drive with exact size & MD5 -> instant dedup (NO copyto!)
    p_dup = dest / "already_on_drive@example.com.pst"
    dup_sz, dup_md5 = _make_valid_pst(p_dup, b"D" * (80 * 1024))

    # File 2: brand new PST -> uploads via copyto, verifies via lsjson, deletes locally!
    p_new = dest / "fresh@example.com.pst"
    new_sz, new_md5 = _make_valid_pst(p_new, b"N" * (120 * 1024))

    # File 3: actively exporting -> MUST be untouched and forces adaptive bwlimit 15M!
    p_act = dest / "downloading@example.com.pst"
    _make_valid_pst(p_act, b"A" * (100 * 1024))
    (dest / "downloading@example.com.pst.exporting").write_text("active", encoding="utf-8")

    rclone_calls: list[list[str]] = []

    def fake_rclone(args: list[str]) -> tuple[int, str, str]:
        rclone_calls.append(list(args))
        if args[0] == "lsjson" and "--max-depth" in args:
            return (
                0,
                json.dumps([{"Name": p_dup.name, "Size": dup_sz, "Hashes": {"md5": dup_md5}}]),
                "",
            )
        if args[0] == "copyto":
            return 0, "", ""
        if args[0] == "lsjson":
            return (
                0,
                json.dumps([{"Name": p_new.name, "Size": new_sz, "Hashes": {"md5": new_md5}}]),
                "",
            )
        return 1, "", "unexpected"

    client = CloudStorageClient(
        state_store=store,
        provider=PROVIDER_GDRIVE,
        gdrive_folder_url=TEST_GDRIVE_URL,
        rclone_runner=fake_rclone,
    )
    engine = CloudWatchEngine(
        state_store=store,
        client=client,
        export_dir=dest,
        delete_after_verify=True,
        auto_dedupe_online=True,
        min_idle_seconds=0.0,
        order_mode="smallest_first",
        bwlimit_mode="15M",
        auto_throttle_when_exporting=True,
    )
    engine.start(auto_watch=False)
    engine.join(timeout=15.0)

    stats = engine.get_stats()
    assert stats.deduped_count == 1
    assert stats.uploaded_count == 1
    assert stats.failed_count == 0
    assert stats.freed_bytes == dup_sz + new_sz

    # Only fresh@example.com.pst invoked copyto (already_on_drive was deduped!)
    copy_calls = [c for c in rclone_calls if c[0] == "copyto"]
    assert len(copy_calls) == 1
    assert p_new.name in copy_calls[0][1]
    assert "--bwlimit" in copy_calls[0] and "15M" in copy_calls[0]
    assert "--drive-root-folder-id" in copy_calls[0] and TEST_GDRIVE_ID in copy_calls[0]

    # Local verified files deleted, active export untouched, ledger recorded both!
    assert not p_dup.exists()
    assert not p_new.exists()
    assert p_act.exists()

    ledger = json.loads((dest / COMPLETED_LEDGER_FILENAME).read_text(encoding="utf-8"))
    assert ledger["already_on_drive@example.com"]["uploaded_to_gdrive"] is True
    assert ledger["fresh@example.com"]["uploaded_to_gdrive"] is True
    assert ledger["fresh@example.com"]["local_deleted"] is True


def test_onedrive_provider_builds_onedrive_remote_paths_and_verifies(tmp_path: Path) -> None:
    dest = tmp_path / "export"
    dest.mkdir()
    store = StateStore(tmp_path / "state.db")
    p_pst = dest / "staff@example.com.pst"
    sz, md5 = _make_valid_pst(p_pst, b"O" * (64 * 1024))

    seen_args: list[list[str]] = []

    def fake_rclone(args: list[str]) -> tuple[int, str, str]:
        seen_args.append(list(args))
        if args[0] == "copyto":
            return 0, "", ""
        if args[0] == "lsjson":
            return 0, json.dumps([{"Name": p_pst.name, "Size": sz, "Hashes": {}}]), ""
        return 1, "", "unexpected"

    client = CloudStorageClient(
        state_store=store,
        provider=PROVIDER_ONEDRIVE,
        onedrive_folder_path="MailboxBackups",
        rclone_runner=fake_rclone,
    )
    out = client.upload_verify_and_cleanup(
        local_pst=p_pst,
        mailbox_address="staff@example.com",
        destination_dir=dest,
        delete_after_verify=True,
    )
    assert out.verified is True
    assert out.local_deleted is True
    assert not p_pst.exists()
    copy_cmd = next(c for c in seen_args if c[0] == "copyto")
    assert f"{ONEDRIVE_REMOTE_NAME}:MailboxBackups/staff@example.com.pst" in copy_cmd
    assert "--onedrive-chunk-size" in copy_cmd


def test_remote_drive_inventory_management_audit_and_ledger_sync(tmp_path: Path) -> None:
    from src.cloud_manager_core import (
        build_account_coverage_audit,
        export_drive_audit_csv,
        sync_ledger_from_drive,
    )

    dest = tmp_path / "export"
    dest.mkdir()
    store = StateStore(tmp_path / "state.db")
    store.save_mailbox_directory(
        [
            ("alice@example.com", "Alice Example"),
            ("bob@example.com", "Bob Example"),
            ("carol@example.com", "Carol Example"),
            ("dave@example.com", "Dave Example"),
        ]
    )

    # Local disk has bob (exact match with Drive -> freeable!) and carol (local only)
    bob_sz, _ = _make_valid_pst(dest / "bob@example.com.pst", b"B" * (400 * 1024))
    _make_valid_pst(dest / "carol@example.com.pst", b"C" * (320 * 1024))

    commands: list[list[str]] = []

    def fake_rclone(args: list[str]) -> tuple[int, str, str]:
        commands.append(list(args))
        if args[0] == "lsjson":
            return (
                0,
                json.dumps(
                    [
                        {"ID": "1", "Name": "alice@example.com.pst", "Size": 900_000, "IsDir": False, "ModTime": "2026-12-13T10:00:00Z", "Hashes": {"md5": "aaa111"}},
                        {"ID": "2", "Name": "bob@example.com.pst", "Size": bob_sz, "IsDir": False, "ModTime": "2026-12-13T10:05:00Z", "Hashes": {"md5": "bbb222"}},
                        {"ID": "3", "Name": "dup@example.com.pst", "Size": 500_000, "IsDir": False, "ModTime": "2026-12-13T10:10:00Z", "Hashes": {"md5": "ddd111"}},
                        {"ID": "4", "Name": "dup@example.com.pst", "Size": 700_000, "IsDir": False, "ModTime": "2026-12-13T10:11:00Z", "Hashes": {"md5": "ddd222"}},
                        {"ID": "5", "Name": "empty@example.com.pst", "Size": 265 * 1024, "IsDir": False, "ModTime": "2026-12-13T10:12:00Z", "Hashes": {"md5": "eee"}},
                        {"ID": "6", "Name": "partial@example.com.inprogress.pst", "Size": 400_000, "IsDir": False, "ModTime": "2026-12-13T10:13:00Z", "Hashes": {"md5": "ppp"}},
                        {"ID": "7", "Name": "_Quarantine_Invalid", "Size": -1, "IsDir": True},
                    ]
                ),
                "",
            )
        if args[0] == "about":
            return (
                0,
                json.dumps(
                    {
                        "total": 2000 * 1024**3,
                        "used": 350 * 1024**3,
                        "free": 1650 * 1024**3,
                        "trashed": 12 * 1024**3,
                    }
                ),
                "",
            )
        if args[0] in ("moveto", "deletefile", "dedupe", "cleanup", "copyto"):
            return 0, "", ""
        return 1, "", "unexpected"

    client = CloudStorageClient(
        state_store=store,
        provider=PROVIDER_GDRIVE,
        gdrive_folder_url=TEST_GDRIVE_URL,
        rclone_runner=fake_rclone,
    )

    inv = client.inspect_remote_inventory(include_quota=True)
    assert inv.error == ""
    assert inv.quota is not None and inv.quota.free_bytes == 1650 * 1024**3
    assert "_Quarantine_Invalid" in inv.subfolders
    assert len(inv.valid_files) == 2
    assert len(inv.duplicate_files) == 2
    assert len(inv.bad_files) == 2  # empty 265KB + partial .inprogress

    # Move bad files to quarantine, dedupe, delete, empty trash
    moved, m_err = client.move_remote_files_to_subfolder(["empty@example.com.pst"], "_Quarantine_Invalid")
    assert moved == 1 and not m_err
    ok_d, _ = client.dedupe_remote_folder("largest")
    assert ok_d is True
    deleted, d_err = client.delete_remote_files(["partial@example.com.inprogress.pst"])
    assert deleted == 1 and not d_err
    ok_t, _ = client.empty_drive_trash()
    assert ok_t is True

    # Coverage audit compares Drive vs Local vs Directory!
    local_scan = inspect_export_folder(dest, store)
    audit = build_account_coverage_audit(inv, local_scan, store)
    by_mb = {r.mailbox: r.status for r in audit}
    assert by_mb["alice@example.com"] == "on_drive"
    assert by_mb["bob@example.com"] == "both_match"
    assert by_mb["carol@example.com"] == "local_only"
    assert by_mb["dave@example.com"] == "missing"

    # Sync ledger from Drive marks alice, bob, and dup DONE + uploaded!
    synced = sync_ledger_from_drive(inv, dest, store)
    assert synced >= 3
    assert store.get_mailbox_state("alice@example.com").status_tag == "done"
    assert store.get_mailbox_state("alice@example.com").gdrive_uploaded is True

    # CSV export writes all coverage rows cleanly
    csv_out = export_drive_audit_csv(inv, audit, tmp_path / "audit.csv")
    assert csv_out.exists()
    csv_txt = csv_out.read_text(encoding="utf-8")
    assert "alice@example.com" in csv_txt and "BOTH_MATCH" in csv_txt


def test_continuous_sync_enforces_single_copy_online_empty_offline_and_skips_in_use(tmp_path: Path) -> None:
    """Verifies:
    1. Auto-dedupes duplicate filenames online so ONLY ONE copy remains on Google Drive.
    2. Uploads only files NOT in use (skips settling/locked/.exporting files untouched).
    3. Deletes verified offline copy so offline folder is EMPTY of ready PSTs afterward.
    """
    from src.cloud_manager_core import check_file_not_in_use

    dest = tmp_path / "export"
    dest.mkdir()
    store = StateStore(tmp_path / "state.db")

    # Ready settled file (old mtime > 8s)
    p_ready = dest / "ready@example.com.pst"
    ready_sz, ready_md5 = _make_valid_pst(p_ready, b"R" * (100 * 1024))
    import os, time as _t
    old_ts = _t.time() - 60.0
    os.utime(p_ready, (old_ts, old_ts))

    # Newly written settling file (mtime just now -> MUST be skipped when min_idle_seconds=8.0!)
    p_settling = dest / "settling@example.com.pst"
    _make_valid_pst(p_settling, b"S" * (100 * 1024))

    ok_ready, _ = check_file_not_in_use(p_ready, min_idle_seconds=8.0)
    ok_settling, _ = check_file_not_in_use(p_settling, min_idle_seconds=8.0)
    assert ok_ready is True
    assert ok_settling is False

    # Simulate Drive starting with a duplicate copy of 'old@example.com.pst' -> MUST auto-dedupe!
    drive_state = {
        "deduped": False,
        "uploaded_ready": False,
    }
    rclone_cmds: list[list[str]] = []

    def fake_rclone(args: list[str]) -> tuple[int, str, str]:
        rclone_cmds.append(list(args))
        if args[0] == "about":
            return 0, json.dumps({"total": 1000, "used": 100, "free": 900, "trashed": 0}), ""
        if args[0] == "dedupe":
            drive_state["deduped"] = True
            return 0, "", ""
        if args[0] == "copyto":
            drive_state["uploaded_ready"] = True
            return 0, "", ""
        if args[0] == "lsjson" and "--max-depth" in args:
            items = [
                {"ID": "1", "Name": "old@example.com.pst", "Size": 500_000, "IsDir": False, "Hashes": {"md5": "m1"}},
            ]
            if not drive_state["deduped"]:
                items.append({"ID": "2", "Name": "old@example.com.pst", "Size": 300_000, "IsDir": False, "Hashes": {"md5": "m2"}})
            if drive_state["uploaded_ready"]:
                items.append({"ID": "3", "Name": p_ready.name, "Size": ready_sz, "IsDir": False, "Hashes": {"md5": ready_md5}})
            return 0, json.dumps(items), ""
        if args[0] == "lsjson":
            return 0, json.dumps([{"Name": p_ready.name, "Size": ready_sz, "Hashes": {"md5": ready_md5}}]), ""
        return 1, "", "unexpected"

    client = CloudStorageClient(
        state_store=store,
        provider=PROVIDER_GDRIVE,
        gdrive_folder_url=TEST_GDRIVE_URL,
        rclone_runner=fake_rclone,
    )
    eng = CloudWatchEngine(
        state_store=store,
        client=client,
        export_dir=dest,
        delete_after_verify=True,
        auto_dedupe_online=True,
        min_idle_seconds=8.0,
    )
    eng.start(auto_watch=False)
    eng.join(timeout=15.0)

    # 1. Online duplicate was automatically deduped!
    assert drive_state["deduped"] is True
    assert any(c[0] == "dedupe" for c in rclone_cmds)
    # 2. Settled file uploaded, verified, and deleted locally (offline empty of ready files!)
    assert drive_state["uploaded_ready"] is True
    assert not p_ready.exists()
    # 3. Recently modified settling file was NOT touched!
    assert p_settling.exists()


