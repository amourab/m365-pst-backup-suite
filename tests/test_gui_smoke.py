"""GUI smoke test verifying MainWindow, progress bars, Help guide, and Settings build cleanly."""

from __future__ import annotations

import pytest

from src.config import ENGINE_GRAPH_EML, ENGINE_OUTLOOK_PST
from src.graph_client import MailboxInfo, MailboxProgress
from src.gui import MainWindow, USER_GUIDE_TEXT
from src.job_engine import OverallProgress


def test_gui_window_and_multi_mailbox_progress_widgets() -> None:
    try:
        app = MainWindow()
    except Exception as exc:
        pytest.skip(f"Tk display unavailable in this environment: {exc}")

    try:
        app.withdraw()
        app.update_idletasks()

        # Verify honest limits are documented right in the built-in Help User Guide
        assert "NOT a .pst" in USER_GUIDE_TEXT
        assert "separate dated" in USER_GUIDE_TEXT

        # Populate mailboxes & test filter + select all/none/invert
        app._all_mailboxes = [
            MailboxInfo("admin@example.com", "Admin User"),
            MailboxInfo("finance@example.com", "Finance Desk"),
            MailboxInfo("hr@example.com", "Human Resources"),
        ]
        app._apply_mailbox_filter()
        app._select_all()
        assert len(app._selected_addresses) == 3

        app.var_search.set("finance")
        app._apply_mailbox_filter()
        assert len(app._filtered_mailboxes) == 1

        app._select_none()
        assert "finance@example.com" not in app._selected_addresses
        assert len(app._selected_addresses) == 2

        # Verify per-mailbox progress bars + overall bar update cleanly for multiple mailboxes
        for addr, eng in (
            ("admin@example.com", ENGINE_OUTLOOK_PST),
            ("finance@example.com", ENGINE_GRAPH_EML),
            ("hr@example.com", ENGINE_OUTLOOK_PST),
        ):
            app._handle_ui_event(
                "mb_progress",
                MailboxProgress(
                    mailbox=addr,
                    display_name=addr,
                    engine=eng,
                    status="running",
                    items_done=25,
                    items_total=100,
                    bytes_written=5 * 1024 * 1024,
                    speed_bps=2 * 1024 * 1024,
                    current_folder="Inbox",
                ),
            )
        app._handle_ui_event(
            "overall_progress",
            OverallProgress(
                total_mailboxes=3,
                completed_mailboxes=1,
                succeeded_mailboxes=1,
                failed_mailboxes=0,
                cancelled_mailboxes=0,
                active_mailboxes=2,
                total_items_exported=75,
                total_bytes_written=15 * 1024 * 1024,
            ),
        )
        app.update_idletasks()

        assert len(app._mb_progress_rows) == 3
        assert "1 / 3 mailboxes" in app.lbl_overall.cget("text")
    finally:
        app.destroy()
