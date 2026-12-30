"""Standalone entry point for M365 PST Cloud Manager.

Supports '--smoke-test' for post-build PyInstaller verification without opening a GUI window.
"""

from __future__ import annotations

import logging
import sys
import tempfile
from pathlib import Path

from src.cloud_manager_core import (
    CLOUD_MANAGER_VERSION,
    CloudManagerSettings,
    CloudStorageClient,
    CloudWatchEngine,
    inspect_export_folder,
    parse_rclone_progress_line,
)
from src.config import configure_logging
from src.state_store import StateStore


def _run_smoke_test() -> int:
    import gc

    with tempfile.TemporaryDirectory(
        prefix="m365_cloud_smoke_", ignore_cleanup_errors=True
    ) as tmp_dir:
        tmp = Path(tmp_dir)
        configure_logging(tmp)
        store = None
        try:
            store = StateStore(tmp / "state.db")
            cfg = CloudManagerSettings.load(tmp / "cloud_manager_config.json")
            cfg.save(tmp / "cloud_manager_config.json")
            export_dir = tmp / "export"
            export_dir.mkdir()
            scan = inspect_export_folder(export_dir, store)
            assert scan.entries == []
            client = CloudStorageClient(state_store=store)
            _ = CloudWatchEngine(state_store=store, client=client, export_dir=export_dir)
            parsed = parse_rclone_progress_line("100 MiB / 500 MiB, 20%, 15.2 MiB/s, ETA 26s")
            assert parsed is not None and parsed[0] == 20.0
        finally:
            if store is not None and hasattr(store, "close"):
                try:
                    store.close()
                except Exception:
                    pass
            store = None
            gc.collect()
            root_logger = logging.getLogger("m365_pst")
            for h in list(root_logger.handlers):
                try:
                    h.close()
                finally:
                    root_logger.removeHandler(h)
    print(f"M365-PST-Cloud-Manager v{CLOUD_MANAGER_VERSION} smoke-test PASSED.")
    return 0


def main(argv: list[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    if "--smoke-test" in args:
        return _run_smoke_test()

    configure_logging()
    try:
        from src.cloud_manager_gui import run_cloud_manager

        return run_cloud_manager()
    except Exception:
        logging.exception("Fatal startup error in M365 PST Cloud Manager")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
