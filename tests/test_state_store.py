"""Tests for SQLite StateStore persistence, watermarks, deltaLinks, and deduplication."""

from pathlib import Path

from src.config import ENGINE_GRAPH_EML, ENGINE_OUTLOOK_PST, MODE_FULL, MODE_INCREMENTAL
from src.state_store import StateStore


def test_state_store_persists_across_restarts(tmp_path: Path) -> None:
    db_path = tmp_path / "state.db"
    store1 = StateStore(db_path)

    store1.record_mailbox_success(
        mailbox_address="User.One@example.com",
        display_name="User One",
        engine=ENGINE_GRAPH_EML,
        mode=MODE_FULL,
        watermark="2026-12-08T10:00:00Z",
        items_exported_this_run=42,
        bytes_written=1024 * 500,
        output_path="D:/backups/user.one",
        delta_links={"inbox_id": "https://graph.microsoft.com/v1.0/delta?token=abc"},
    )
    store1.record_exported_message(
        "user.one@example.com", "<msg-1@example.com>", "g1", "Inbox", "2026-12-08T09:00:00Z"
    )

    # Re-open fresh instance simulating app restart
    store2 = StateStore(db_path)
    st = store2.get_mailbox_state("user.one@example.com")
    assert st is not None
    assert st.display_name == "User One"
    assert st.watermark == "2026-12-08T10:00:00Z"
    assert st.items_exported == 42
    assert st.last_error is None
    assert st.delta_links == {"inbox_id": "https://graph.microsoft.com/v1.0/delta?token=abc"}
    assert store2.has_exported_message("user.one@example.com", "<msg-1@example.com>")


def test_error_does_not_clobber_prior_watermark(tmp_path: Path) -> None:
    store = StateStore(tmp_path / "state.db")
    store.record_mailbox_success(
        mailbox_address="alice@example.com",
        display_name="Alice",
        engine=ENGINE_OUTLOOK_PST,
        mode=MODE_INCREMENTAL,
        watermark="2026-12-01T00:00:00Z",
        items_exported_this_run=10,
        bytes_written=4096,
        output_path="C:/backups/alice.pst",
    )
    store.record_mailbox_error(
        "alice@example.com",
        "Mailbox 'alice@example.com': Bearer eyJsecret.token.here failed",
    )
    st = store.get_mailbox_state("alice@example.com")
    assert st is not None
    assert st.watermark == "2026-12-01T00:00:00Z"
    assert st.last_error is not None
    assert "eyJsecret" not in st.last_error
    assert "[REDACTED]" in st.last_error


def test_portable_ledger_and_recursive_scan_avoid_inprogress_and_failed(tmp_path: Path) -> None:
    dest = tmp_path / "E_backup"
    dest.mkdir()
    sub = dest / "Batch1"
    sub.mkdir()

    # Completed PST in top-level + subfolder
    done_top = dest / "done1@example.com.pst"
    done_top.write_bytes(b"X" * 65536)
    done_sub = sub / "done2@example.com.pst"
    done_sub.write_bytes(b"Y" * 65536)

    # Incomplete staged file MUST be ignored (never falsely marked DONE)
    inprog = dest / "stuck@example.com.inprogress.pst"
    inprog.write_bytes(b"Z" * 131072)

    # Explicitly failed account with leftover PST MUST NOT be flipped to DONE
    crashed = dest / "crashed@example.com.pst"
    crashed.write_bytes(b"C" * 131072)

    store1 = StateStore(tmp_path / "pc1_state.db")
    store1.record_mailbox_error("crashed@example.com", "Outlook crashed mid-export", "Crashed User")

    found = store1.scan_destination_for_existing_backups(dest, recursive=True)
    found_addrs = {addr for addr, _, _ in found}
    assert found_addrs == {"done1@example.com", "done2@example.com"}
    assert store1.get_mailbox_state("done1@example.com").status_tag == "done"
    assert store1.get_mailbox_state("done2@example.com").status_tag == "done"
    assert store1.get_mailbox_state("stuck@example.com") is None
    assert store1.get_mailbox_state("crashed@example.com").status_tag == "failed"

    # Now CUT/DELETE both completed .pst files AND move to a brand-new PC (fresh state.db)!
    done_top.unlink()
    done_sub.unlink()
    store_pc2 = StateStore(tmp_path / "pc2_fresh_state.db")
    found_pc2 = store_pc2.scan_destination_for_existing_backups(dest, recursive=True)
    found_pc2_addrs = {addr for addr, _, _ in found_pc2}
    # Portable _completed_accounts.json ledger remembers BOTH even after cutting the PST files!
    assert "done1@example.com" in found_pc2_addrs
    assert "done2@example.com" in found_pc2_addrs
    assert store_pc2.get_mailbox_state("done1@example.com").status_tag == "done"
    assert store_pc2.get_mailbox_state("done2@example.com").status_tag == "done"

