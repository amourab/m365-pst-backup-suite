"""Application entry point for M365 Mailbox PST Downloader."""

from __future__ import annotations

import argparse
import ctypes
import logging
import os
import sys
from pathlib import Path

# Ensure repository root is importable when launched directly as src/main.py
_ROOT = Path(__file__).resolve().parent.parent
if str(_ROOT) not in sys.path:
    sys.path.insert(0, str(_ROOT))

from src.config import APP_NAME, APP_VERSION, configure_logging


def _enable_windows_dpi_awareness() -> None:
    if os.name != "nt":
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        try:
            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="M365-PST-Downloader",
        description=f"{APP_NAME} v{APP_VERSION}",
    )
    parser.add_argument(
        "--version",
        action="store_true",
        help="Print application version and exit (useful for packaging smoke tests).",
    )
    parser.add_argument(
        "--smoke-test",
        action="store_true",
        help="Initialize core modules and exit 0 without opening a GUI window.",
    )
    args = parser.parse_args(argv)

    if args.version:
        print(f"{APP_NAME} v{APP_VERSION}")
        return 0

    log_path = configure_logging()
    logger = logging.getLogger("m365_pst.main")
    logger.info("Launching %s v%s (log: %s)", APP_NAME, APP_VERSION, log_path)

    if args.smoke_test:
        from src.auth import AuthManager
        from src.config import AppSettings
        from src.graph_client import GraphClient
        from src.job_engine import JobEngine
        from src.outlook_export import OutlookPSTExporter
        from src.state_store import StateStore

        settings = AppSettings.load()
        store = StateStore()
        auth = AuthManager(tenant_id=settings.tenant_id, client_id=settings.client_id)
        gc = GraphClient(auth=auth, state_store=store)
        oe = OutlookPSTExporter(state_store=store)
        _ = JobEngine(state_store=store, graph_client=gc, outlook_exporter=oe)
        logger.info("Smoke test passed cleanly.")
        print(f"SMOKE_TEST_OK {APP_NAME} v{APP_VERSION}")
        return 0

    _enable_windows_dpi_awareness()

    from src.gui import run_app

    return run_app()


if __name__ == "__main__":
    raise SystemExit(main())
