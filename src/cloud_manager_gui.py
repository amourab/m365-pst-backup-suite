"""Standalone GUI for M365 PST Cloud Manager (separate from PST Downloader).

Three dedicated workspaces in one standalone executable:
1. Google Drive Files:
   - Browse every file currently stored inside your configured Google Drive backup folder,
     reusing your existing rclone.conf credential.
   - Live Google Drive storage quota (Used / Free / Trash), duplicate detection, 265 KB stub &
     incomplete-file flags, Download back to PC, Move to _Quarantine_Invalid on Drive,
     Delete to Drive Trash, Dedupe Drive (keep largest copy), and Empty Drive Trash.
2. Upload & Local Folder (C:\\MailboxBackups):
   - Auto-Watch & verified upload from local export folder to Google Drive (exact size + MD5
     verification + instant remote deduplication + ledger update before deleting local PSTs).
   - Auto-throttles bandwidth while M365-PST-Downloader is actively exporting, and sanitizes local
     probes, temp dirs, and empty 265 KB stubs safely.
3. Account Coverage Audit (Drive vs Local vs All Microsoft 365 Accounts):
   - Side-by-side status for every account (ON DRIVE ✓, BOTH MATCH — FREE LOCAL SPACE, LOCAL ONLY,
     SIZE MISMATCH, MISSING).
   - One-click 'Sync Ledger from Drive' so M365-PST-Downloader automatically skips every account
     already backed up on Google Drive, plus 'Export Audit CSV'.
"""

from __future__ import annotations

import logging
import os
import queue
import threading
import tkinter as tk
import webbrowser
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Optional

import customtkinter as ctk

from src.cloud_manager_core import (
    CLOUD_MANAGER_VERSION,
    DEFAULT_EXPORT_FOLDER,
    DEFAULT_ONEDRIVE_FOLDER,
    PROVIDER_GDRIVE,
    PROVIDER_ONEDRIVE,
    AccountAuditRow,
    CloudManagerSettings,
    CloudStorageClient,
    CloudWatchEngine,
    EngineStats,
    FolderScanSummary,
    RemoteDriveInventory,
    TransferProgress,
    build_account_coverage_audit,
    connect_provider_interactive,
    export_drive_audit_csv,
    inspect_export_folder,
    is_provider_connected,
    sync_ledger_from_drive,
)
from src.config import (
    DEFAULT_GDRIVE_FOLDER_URL,
    configure_logging,
    format_bytes,
    resource_path,
)
from src.server_guard import ServerKeepAwakeGuard
from src.state_store import QUARANTINE_DIR_NAME, StateStore

logger = logging.getLogger("m365_pst.cloud_gui")

NAVY_HEADER = "#0f2942"
PRIMARY_BLUE = "#1d5fa7"
PRIMARY_BLUE_HOVER = "#164b85"
SUCCESS_GREEN = "#1e7a4c"
SUCCESS_GREEN_HOVER = "#165c39"
TEAL_ACCENT = "#0e7490"
TEAL_ACCENT_HOVER = "#0a576c"
WARN_AMBER = "#b45309"
DANGER_RED = "#b91c1c"
DANGER_RED_HOVER = "#991b1b"


class CloudManagerWindow(ctk.CTk):
    """Standalone desktop app focused on managing Google Drive backups & syncing local PST folder."""

    def __init__(self) -> None:
        super().__init__()
        configure_logging()
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")

        self.title(f"M365 PST Cloud Manager v{CLOUD_MANAGER_VERSION}")
        self.geometry("1280x850")
        self.minsize(1100, 700)

        icon_p = resource_path("assets/app_icon.ico")
        if icon_p.exists():
            try:
                self.iconbitmap(str(icon_p))
            except Exception:
                pass

        self.settings = CloudManagerSettings.load()
        self.state_store = StateStore()
        self._ui_queue: queue.Queue[tuple[str, object]] = queue.Queue()
        self._server_guard = ServerKeepAwakeGuard(
            reason="M365 PST Cloud Manager is transferring/verifying backups — do not restart.",
            on_log=lambda m: self._ui_queue.put(("log", m)),
        )
        self._engine: Optional[CloudWatchEngine] = None
        self._remote_op_busy: bool = False
        self._remote_cancel = threading.Event()

        self._last_scan = FolderScanSummary(folder=self.settings.export_folder)
        self._last_remote = RemoteDriveInventory()
        self._last_audit: list[AccountAuditRow] = []
        self._last_stats = EngineStats()

        self._drive_filter: str = "all"
        self._local_filter: str = "all"
        self._audit_filter: str = "all"

        # Bound Tk variables
        self.var_provider = tk.StringVar(value=self.settings.provider)
        self.var_export_folder = tk.StringVar(value=self.settings.export_folder or DEFAULT_EXPORT_FOLDER)
        self.var_gdrive_url = tk.StringVar(value=self.settings.gdrive_folder_url or DEFAULT_GDRIVE_FOLDER_URL)
        self.var_onedrive_folder = tk.StringVar(value=self.settings.onedrive_folder_path or DEFAULT_ONEDRIVE_FOLDER)
        self.var_drive_search = tk.StringVar()
        self.var_audit_search = tk.StringVar()
        self.var_delete_after = tk.BooleanVar(value=self.settings.delete_local_after_verify)
        self.var_auto_dedupe_online = tk.BooleanVar(value=self.settings.auto_dedupe_online)
        self.var_auto_throttle = tk.BooleanVar(value=self.settings.auto_throttle_when_exporting)
        self.var_bwlimit = tk.StringVar(value=self.settings.bwlimit_mode or "15M")
        self.var_order = tk.StringVar(value=self._order_to_label(self.settings.order_mode))
        self.var_watch_secs = tk.StringVar(value=str(self.settings.auto_watch_interval_seconds))
        self.var_keep_awake = tk.BooleanVar(value=self.settings.keep_server_awake)

        self.var_drive_search.trace_add("write", lambda *_: self._render_drive_table())
        self.var_audit_search.trace_add("write", lambda *_: self._render_audit_table())

        self._build_header()
        self._build_kpi_bar()
        self._build_connection_bar()
        self._build_tabs()
        self._build_progress_and_log()

        self.protocol("WM_DELETE_WINDOW", self._on_close)

        # Auto-check saved credential + refresh Drive & local folder on startup
        self._check_provider_connection_async(refresh_remote_if_connected=True)
        self._refresh_local_async()
        self.after(120, self._poll_ui_queue)

    @staticmethod
    def _order_to_label(code: str) -> str:
        return {
            "smallest_first": "Smallest First",
            "largest_first": "Largest First",
            "name": "Alphabetical",
        }.get(code, "Smallest First")

    @staticmethod
    def _label_to_order(label: str) -> str:
        return {
            "Smallest First": "smallest_first",
            "Largest First": "largest_first",
            "Alphabetical": "name",
        }.get(label, "smallest_first")

    def _build_header(self) -> None:
        hdr = ctk.CTkFrame(self, fg_color=NAVY_HEADER, corner_radius=0, height=56)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        left = ctk.CTkFrame(hdr, fg_color="transparent")
        left.pack(side="left", padx=16, pady=8)
        ctk.CTkLabel(
            left,
            text="M365 PST Cloud Manager",
            font=ctk.CTkFont(size=18, weight="bold"),
            text_color="white",
        ).pack(side="left")
        ctk.CTkLabel(
            left,
            text=f"  v{CLOUD_MANAGER_VERSION}  •  Standalone Google Drive Backup Manager (Separate from Downloader)",
            font=ctk.CTkFont(size=12),
            text_color="#93c5fd",
        ).pack(side="left")

        right = ctk.CTkFrame(hdr, fg_color="transparent")
        right.pack(side="right", padx=14, pady=8)

        self.lbl_conn_badge = ctk.CTkLabel(
            right,
            text="Checking Google Drive auth...",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="#fde68a",
        )
        self.lbl_conn_badge.pack(side="left", padx=(0, 12))

        ctk.CTkButton(
            right,
            text="Open Google Drive",
            width=132,
            height=28,
            fg_color=TEAL_ACCENT,
            hover_color=TEAL_ACCENT_HOVER,
            font=ctk.CTkFont(size=12, weight="bold"),
            command=self._open_cloud_folder,
        ).pack(side="left", padx=4)

        ctk.CTkButton(
            right,
            text="Open Local PST Folder",
            width=146,
            height=28,
            fg_color=PRIMARY_BLUE,
            hover_color=PRIMARY_BLUE_HOVER,
            font=ctk.CTkFont(size=12, weight="bold"),
            command=self._open_local_folder,
        ).pack(side="left", padx=4)

    def _build_kpi_bar(self) -> None:
        bar = ctk.CTkFrame(self, fg_color="transparent")
        bar.pack(fill="x", padx=14, pady=(8, 4))
        for col in range(5):
            bar.grid_columnconfigure(col, weight=1, uniform="kpi")

        def _make_card(col: int, title: str, color: str) -> tuple[ctk.CTkLabel, ctk.CTkLabel]:
            card = ctk.CTkFrame(bar, corner_radius=8, border_width=1, border_color="#cbd5e1")
            card.grid(row=0, column=col, sticky="ew", padx=4)
            ctk.CTkLabel(
                card, text=title, font=ctk.CTkFont(size=10, weight="bold"), text_color="gray45"
            ).pack(anchor="w", padx=10, pady=(6, 0))
            val = ctk.CTkLabel(
                card, text="—", font=ctk.CTkFont(size=19, weight="bold"), text_color=color
            )
            val.pack(anchor="w", padx=10, pady=(0, 0))
            sub = ctk.CTkLabel(
                card, text="", font=ctk.CTkFont(size=10), text_color="gray45"
            )
            sub.pack(anchor="w", padx=10, pady=(0, 6))
            return val, sub

        self.kpi_drive_val, self.kpi_drive_sub = _make_card(0, "FILES ON GOOGLE DRIVE", SUCCESS_GREEN)
        self.kpi_quota_val, self.kpi_quota_sub = _make_card(1, "DRIVE STORAGE FREE", TEAL_ACCENT)
        self.kpi_issues_val, self.kpi_issues_sub = _make_card(2, "DRIVE DUPLICATES / STUBS", WARN_AMBER)
        self.kpi_local_val, self.kpi_local_sub = _make_card(3, "LOCAL READY TO UPLOAD", PRIMARY_BLUE)
        self.kpi_cov_val, self.kpi_cov_sub = _make_card(4, "ACCOUNT COVERAGE", "#6d28d9")

    def _build_connection_bar(self) -> None:
        card = ctk.CTkFrame(self, corner_radius=8, border_width=1, border_color="#cbd5e1")
        card.pack(fill="x", padx=14, pady=(2, 6))

        row = ctk.CTkFrame(card, fg_color="transparent")
        row.pack(fill="x", padx=10, pady=6)

        ctk.CTkLabel(row, text="Cloud:", font=ctk.CTkFont(weight="bold")).pack(side="left", padx=(0, 6))
        ctk.CTkRadioButton(
            row,
            text="Google Drive",
            variable=self.var_provider,
            value=PROVIDER_GDRIVE,
            width=102,
            command=self._on_provider_changed,
        ).pack(side="left", padx=(0, 6))
        ctk.CTkRadioButton(
            row,
            text="OneDrive",
            variable=self.var_provider,
            value=PROVIDER_ONEDRIVE,
            width=86,
            command=self._on_provider_changed,
        ).pack(side="left", padx=(0, 10))

        self.entry_target = ctk.CTkEntry(row, height=28)
        self.entry_target.pack(side="left", fill="x", expand=True, padx=(0, 6))
        self._sync_target_entry_var()

        self.btn_connect = ctk.CTkButton(
            row,
            text="Connect Drive",
            width=126,
            height=28,
            fg_color=TEAL_ACCENT,
            hover_color=TEAL_ACCENT_HOVER,
            font=ctk.CTkFont(size=12, weight="bold"),
            command=self._connect_clicked,
        )
        self.btn_connect.pack(side="left", padx=(0, 6))

        self.btn_refresh_all = ctk.CTkButton(
            row,
            text="Refresh Drive & Local",
            width=142,
            height=28,
            fg_color=PRIMARY_BLUE,
            hover_color=PRIMARY_BLUE_HOVER,
            font=ctk.CTkFont(size=12, weight="bold"),
            command=self._refresh_all_clicked,
        )
        self.btn_refresh_all.pack(side="left", padx=(0, 6))

        self.btn_quick_sync = ctk.CTkButton(
            row,
            text="▶ Start Continuous Sync",
            width=168,
            height=28,
            fg_color=SUCCESS_GREEN,
            hover_color=SUCCESS_GREEN_HOVER,
            font=ctk.CTkFont(size=12, weight="bold"),
            command=self._toggle_quick_sync,
        )
        self.btn_quick_sync.pack(side="left")

    def _build_tabs(self) -> None:
        self.tabs = ctk.CTkTabview(self, corner_radius=8)
        self.tabs.pack(fill="both", expand=True, padx=14, pady=(0, 4))

        tab_drive = self.tabs.add("Google Drive Files")
        tab_local = self.tabs.add("Upload & Local Folder")
        tab_audit = self.tabs.add("Account Coverage Audit")

        self._build_drive_tab(tab_drive)
        self._build_local_tab(tab_local)
        self._build_audit_tab(tab_audit)

    # ------------------------------------------------------------------
    # TAB 1: Direct Google Drive Management
    # ------------------------------------------------------------------
    def _build_drive_tab(self, parent: ctk.CTkFrame) -> None:
        parent.grid_rowconfigure(2, weight=1)
        parent.grid_columnconfigure(0, weight=1)

        # Action toolbar
        bar1 = ctk.CTkFrame(parent, fg_color="transparent")
        bar1.grid(row=0, column=0, sticky="ew", padx=4, pady=(4, 4))

        self.btn_drive_download = ctk.CTkButton(
            bar1,
            text="Download Selected",
            width=136,
            height=28,
            fg_color=PRIMARY_BLUE,
            hover_color=PRIMARY_BLUE_HOVER,
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._download_selected_drive_clicked,
        )
        self.btn_drive_download.pack(side="left", padx=(0, 6))

        self.btn_drive_quarantine_sel = ctk.CTkButton(
            bar1,
            text="Move Selected -> _Quarantine",
            width=182,
            height=28,
            fg_color=TEAL_ACCENT,
            hover_color=TEAL_ACCENT_HOVER,
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._move_selected_drive_quarantine_clicked,
        )
        self.btn_drive_quarantine_sel.pack(side="left", padx=(0, 6))

        self.btn_drive_delete = ctk.CTkButton(
            bar1,
            text="Delete Selected (Trash)",
            width=148,
            height=28,
            fg_color=DANGER_RED,
            hover_color=DANGER_RED_HOVER,
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._delete_selected_drive_clicked,
        )
        self.btn_drive_delete.pack(side="left", padx=(0, 12))

        self.btn_drive_dedupe = ctk.CTkButton(
            bar1,
            text="Dedupe Drive",
            width=106,
            height=28,
            fg_color=WARN_AMBER,
            hover_color="#92400e",
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._dedupe_drive_clicked,
        )
        self.btn_drive_dedupe.pack(side="left", padx=(0, 6))

        self.btn_drive_quarantine_bad = ctk.CTkButton(
            bar1,
            text="Quarantine 265KB/Bad",
            width=146,
            height=28,
            fg_color=WARN_AMBER,
            hover_color="#92400e",
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._quarantine_bad_drive_clicked,
        )
        self.btn_drive_quarantine_bad.pack(side="left", padx=(0, 6))

        self.btn_drive_empty_trash = ctk.CTkButton(
            bar1,
            text="Empty Drive Trash",
            width=126,
            height=28,
            fg_color="gray40",
            hover_color="gray30",
            font=ctk.CTkFont(size=11),
            command=self._empty_drive_trash_clicked,
        )
        self.btn_drive_empty_trash.pack(side="right")

        # Filter + search row
        bar2 = ctk.CTkFrame(parent, fg_color="transparent")
        bar2.grid(row=1, column=0, sticky="ew", padx=4, pady=(0, 4))

        self._drive_filter_btns: dict[str, ctk.CTkButton] = {}
        for code, lbl in (
            ("all", "All on Drive"),
            ("valid", "Valid PSTs"),
            ("duplicate", "Duplicates"),
            ("bad", "265KB / Bad"),
            ("foreign", "Foreign"),
        ):
            btn = ctk.CTkButton(
                bar2,
                text=lbl,
                width=104,
                height=25,
                fg_color=PRIMARY_BLUE if code == "all" else "gray75",
                text_color="white" if code == "all" else "#0f172a",
                hover_color=PRIMARY_BLUE_HOVER,
                font=ctk.CTkFont(size=11, weight="bold"),
                command=lambda c=code: self._set_drive_filter(c),
            )
            btn.pack(side="left", padx=(0, 4))
            self._drive_filter_btns[code] = btn

        ctk.CTkEntry(
            bar2,
            textvariable=self.var_drive_search,
            width=240,
            height=25,
            placeholder_text="Filter Drive files or email...",
        ).pack(side="left", padx=(10, 6))

        self.lbl_drive_count = ctk.CTkLabel(
            bar2, text="Click 'Refresh Drive & Local' to inspect Google Drive", font=ctk.CTkFont(size=11), text_color="gray45"
        )
        self.lbl_drive_count.pack(side="right")

        # Drive files treeview
        wrap = ctk.CTkFrame(parent, corner_radius=6, border_width=1, border_color="#cbd5e1")
        wrap.grid(row=2, column=0, sticky="nsew", padx=4, pady=(0, 4))
        wrap.grid_rowconfigure(0, weight=1)
        wrap.grid_columnconfigure(0, weight=1)

        cols = ("name", "mailbox", "size", "md5", "health", "modified", "detail")
        self.drive_tree = ttk.Treeview(wrap, columns=cols, show="headings", selectmode="extended")
        for cid, (txt, w, anc) in {
            "name": ("Google Drive File Name", 240, "w"),
            "mailbox": ("Account", 200, "w"),
            "size": ("Size", 90, "e"),
            "md5": ("MD5 / Hash", 130, "w"),
            "health": ("Health", 100, "center"),
            "modified": ("Uploaded / Mod", 120, "center"),
            "detail": ("Status / Notes", 310, "w"),
        }.items():
            self.drive_tree.heading(cid, text=txt)
            self.drive_tree.column(cid, width=w, anchor=anc)

        self.drive_tree.tag_configure("valid", foreground="#166534")
        self.drive_tree.tag_configure("duplicate", foreground="#b45309")
        self.drive_tree.tag_configure("stub_265kb", foreground="#b91c1c")
        self.drive_tree.tag_configure("inprogress", foreground="#991b1b")
        self.drive_tree.tag_configure("tiny", foreground="#991b1b")
        self.drive_tree.tag_configure("foreign", foreground="#475569")

        vsb = ttk.Scrollbar(wrap, orient="vertical", command=self.drive_tree.yview)
        self.drive_tree.configure(yscrollcommand=vsb.set)
        self.drive_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")

    # ------------------------------------------------------------------
    # TAB 2: Upload & Local Folder Management (C:\MailboxBackups)
    # ------------------------------------------------------------------
    def _build_local_tab(self, parent: ctk.CTkFrame) -> None:
        parent.grid_rowconfigure(4, weight=1)
        parent.grid_columnconfigure(0, weight=1)

        # Row 0: Local folder & Sanitize
        r0 = ctk.CTkFrame(parent, fg_color="transparent")
        r0.grid(row=0, column=0, sticky="ew", padx=4, pady=(4, 4))
        ctk.CTkLabel(r0, text="Export Folder:", font=ctk.CTkFont(weight="bold")).pack(side="left", padx=(0, 6))
        ctk.CTkEntry(r0, textvariable=self.var_export_folder, height=26).pack(
            side="left", fill="x", expand=True, padx=(0, 6)
        )
        ctk.CTkButton(r0, text="Browse...", width=76, height=26, command=self._browse_folder).pack(
            side="left", padx=(0, 4)
        )
        self.btn_sanitize = ctk.CTkButton(
            r0,
            text="Sanitize Local Folder",
            width=142,
            height=26,
            fg_color=WARN_AMBER,
            hover_color="#92400e",
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._sanitize_clicked,
        )
        self.btn_sanitize.pack(side="left", padx=(0, 4))
        ctk.CTkButton(
            r0,
            text="Quarantine",
            width=84,
            height=26,
            fg_color="gray40",
            hover_color="gray30",
            command=self._open_quarantine_folder,
        ).pack(side="left")

        # Row 1: Policy controls
        r1 = ctk.CTkFrame(parent, fg_color="transparent")
        r1.grid(row=1, column=0, sticky="ew", padx=4, pady=(0, 4))
        ctk.CTkCheckBox(
            r1,
            text="Delete offline after verify",
            variable=self.var_delete_after,
        ).pack(side="left", padx=(0, 8))
        ctk.CTkCheckBox(
            r1,
            text="Keep 1 copy online (auto-dedupe)",
            variable=self.var_auto_dedupe_online,
        ).pack(side="left", padx=(0, 8))
        ctk.CTkCheckBox(
            r1,
            text="Auto-throttle while downloading",
            variable=self.var_auto_throttle,
        ).pack(side="left", padx=(0, 8))
        ctk.CTkLabel(r1, text="Cap:", font=ctk.CTkFont(size=11)).pack(side="left", padx=(0, 4))
        ctk.CTkOptionMenu(
            r1,
            values=["15M", "25M", "10M", "5M", "Unlimited"],
            variable=self.var_bwlimit,
            width=92,
            height=25,
        ).pack(side="left", padx=(0, 8))
        ctk.CTkLabel(r1, text="Order:", font=ctk.CTkFont(size=11)).pack(side="left", padx=(0, 4))
        ctk.CTkOptionMenu(
            r1,
            values=["Smallest First", "Largest First", "Alphabetical"],
            variable=self.var_order,
            width=118,
            height=25,
        ).pack(side="left", padx=(0, 8))
        ctk.CTkLabel(r1, text="Watch(s):", font=ctk.CTkFont(size=11)).pack(side="left", padx=(0, 4))
        ctk.CTkEntry(r1, textvariable=self.var_watch_secs, width=42, height=25).pack(side="left", padx=(0, 8))
        ctk.CTkCheckBox(r1, text="Keep Awake", variable=self.var_keep_awake).pack(side="left")

        # Row 2: Upload buttons
        r2 = ctk.CTkFrame(parent, fg_color="transparent")
        r2.grid(row=2, column=0, sticky="ew", padx=4, pady=(0, 4))
        self.btn_auto_watch = ctk.CTkButton(
            r2,
            text="▶ Start Continuous Sync (1 Online • Empty Offline)",
            width=318,
            height=30,
            fg_color=SUCCESS_GREEN,
            hover_color=SUCCESS_GREEN_HOVER,
            font=ctk.CTkFont(size=12, weight="bold"),
            command=lambda: self._start_engine(auto_watch=True, selected_only=False),
        )
        self.btn_auto_watch.pack(side="left", padx=(0, 6))
        self.btn_upload_once = ctk.CTkButton(
            r2,
            text="Upload All Ready Once",
            width=162,
            height=30,
            fg_color=PRIMARY_BLUE,
            hover_color=PRIMARY_BLUE_HOVER,
            font=ctk.CTkFont(size=12, weight="bold"),
            command=lambda: self._start_engine(auto_watch=False, selected_only=False),
        )
        self.btn_upload_once.pack(side="left", padx=(0, 6))
        self.btn_upload_selected = ctk.CTkButton(
            r2,
            text="Upload Selected",
            width=128,
            height=30,
            fg_color=TEAL_ACCENT,
            hover_color=TEAL_ACCENT_HOVER,
            font=ctk.CTkFont(size=12, weight="bold"),
            command=lambda: self._start_engine(auto_watch=False, selected_only=True),
        )
        self.btn_upload_selected.pack(side="left", padx=(0, 6))
        self.btn_stop = ctk.CTkButton(
            r2,
            text="Stop",
            width=84,
            height=30,
            fg_color=DANGER_RED,
            hover_color=DANGER_RED_HOVER,
            font=ctk.CTkFont(size=12, weight="bold"),
            state="disabled",
            command=self._stop_engine,
        )
        self.btn_stop.pack(side="left", padx=(0, 10))
        self.lbl_export_notice = ctk.CTkLabel(
            r2, text="", font=ctk.CTkFont(size=11, weight="bold"), text_color=SUCCESS_GREEN
        )
        self.lbl_export_notice.pack(side="right")

        # Row 3: Local filter tabs
        r3 = ctk.CTkFrame(parent, fg_color="transparent")
        r3.grid(row=3, column=0, sticky="ew", padx=4, pady=(0, 4))
        self._local_filter_btns: dict[str, ctk.CTkButton] = {}
        for code, lbl in (
            ("all", "All Local"),
            ("ready", "Ready to Upload"),
            ("locked", "Exporting / Locked"),
            ("invalid", "Stubs / Invalid"),
            ("foreign", "Foreign"),
        ):
            btn = ctk.CTkButton(
                r3,
                text=lbl,
                width=116,
                height=24,
                fg_color=PRIMARY_BLUE if code == "all" else "gray75",
                text_color="white" if code == "all" else "#0f172a",
                hover_color=PRIMARY_BLUE_HOVER,
                font=ctk.CTkFont(size=11, weight="bold"),
                command=lambda c=code: self._set_local_filter(c),
            )
            btn.pack(side="left", padx=(0, 4))
            self._local_filter_btns[code] = btn
        self.lbl_local_count = ctk.CTkLabel(
            r3, text="0 local files", font=ctk.CTkFont(size=11), text_color="gray45"
        )
        self.lbl_local_count.pack(side="right")

        # Row 4: Local folder treeview
        wrap = ctk.CTkFrame(parent, corner_radius=6, border_width=1, border_color="#cbd5e1")
        wrap.grid(row=4, column=0, sticky="nsew", padx=4, pady=(0, 4))
        wrap.grid_rowconfigure(0, weight=1)
        wrap.grid_columnconfigure(0, weight=1)

        cols = ("filename", "mailbox", "size", "header", "state", "modified", "detail")
        self.local_tree = ttk.Treeview(wrap, columns=cols, show="headings", selectmode="extended")
        for cid, (txt, w, anc) in {
            "filename": ("Local File Name", 240, "w"),
            "mailbox": ("Account", 200, "w"),
            "size": ("Size", 90, "e"),
            "header": ("PST Check", 120, "w"),
            "state": ("Status", 105, "center"),
            "modified": ("Modified (UTC)", 120, "center"),
            "detail": ("Details", 310, "w"),
        }.items():
            self.local_tree.heading(cid, text=txt)
            self.local_tree.column(cid, width=w, anchor=anc)

        self.local_tree.tag_configure("ready", foreground="#166534")
        self.local_tree.tag_configure("exporting", foreground="#1d4ed8")
        self.local_tree.tag_configure("locked", foreground="#b45309")
        self.local_tree.tag_configure("invalid_stub", foreground="#b91c1c")
        self.local_tree.tag_configure("corrupt", foreground="#991b1b")
        self.local_tree.tag_configure("inprogress", foreground="#9a3412")
        self.local_tree.tag_configure("probe", foreground="#64748b")
        self.local_tree.tag_configure("foreign", foreground="#475569")

        vsb = ttk.Scrollbar(wrap, orient="vertical", command=self.local_tree.yview)
        self.local_tree.configure(yscrollcommand=vsb.set)
        self.local_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")

    # ------------------------------------------------------------------
    # TAB 3: Account Coverage Audit (Drive vs Local vs All Microsoft 365 Accounts)
    # ------------------------------------------------------------------
    def _build_audit_tab(self, parent: ctk.CTkFrame) -> None:
        parent.grid_rowconfigure(2, weight=1)
        parent.grid_columnconfigure(0, weight=1)

        bar1 = ctk.CTkFrame(parent, fg_color="transparent")
        bar1.grid(row=0, column=0, sticky="ew", padx=4, pady=(4, 4))

        self.btn_sync_ledger = ctk.CTkButton(
            bar1,
            text="Sync Ledger from Google Drive",
            width=206,
            height=28,
            fg_color=SUCCESS_GREEN,
            hover_color=SUCCESS_GREEN_HOVER,
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._sync_ledger_from_drive_clicked,
        )
        self.btn_sync_ledger.pack(side="left", padx=(0, 8))

        ctk.CTkButton(
            bar1,
            text="Export Drive Audit CSV...",
            width=164,
            height=28,
            fg_color=PRIMARY_BLUE,
            hover_color=PRIMARY_BLUE_HOVER,
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._export_audit_csv_clicked,
        ).pack(side="left", padx=(0, 8))

        self.lbl_audit_summary = ctk.CTkLabel(
            bar1, text="", font=ctk.CTkFont(size=11, weight="bold"), text_color=TEAL_ACCENT
        )
        self.lbl_audit_summary.pack(side="right")

        bar2 = ctk.CTkFrame(parent, fg_color="transparent")
        bar2.grid(row=1, column=0, sticky="ew", padx=4, pady=(0, 4))

        self._audit_filter_btns: dict[str, ctk.CTkButton] = {}
        for code, lbl in (
            ("all", "All Accounts"),
            ("on_drive", "On Drive ✓"),
            ("both_match", "Both (Freeable)"),
            ("local_only", "Local Only"),
            ("both_mismatch", "Mismatch"),
            ("missing", "Missing"),
        ):
            btn = ctk.CTkButton(
                bar2,
                text=lbl,
                width=106,
                height=25,
                fg_color=PRIMARY_BLUE if code == "all" else "gray75",
                text_color="white" if code == "all" else "#0f172a",
                hover_color=PRIMARY_BLUE_HOVER,
                font=ctk.CTkFont(size=11, weight="bold"),
                command=lambda c=code: self._set_audit_filter(c),
            )
            btn.pack(side="left", padx=(0, 4))
            self._audit_filter_btns[code] = btn

        ctk.CTkEntry(
            bar2,
            textvariable=self.var_audit_search,
            width=230,
            height=25,
            placeholder_text="Search account or name...",
        ).pack(side="left", padx=(8, 4))

        wrap = ctk.CTkFrame(parent, corner_radius=6, border_width=1, border_color="#cbd5e1")
        wrap.grid(row=2, column=0, sticky="nsew", padx=4, pady=(0, 4))
        wrap.grid_rowconfigure(0, weight=1)
        wrap.grid_columnconfigure(0, weight=1)

        cols = ("mailbox", "name", "status", "drive_sz", "local_sz", "md5", "detail")
        self.audit_tree = ttk.Treeview(wrap, columns=cols, show="headings", selectmode="extended")
        for cid, (txt, w, anc) in {
            "mailbox": ("Microsoft 365 Account", 210, "w"),
            "name": ("Display Name", 180, "w"),
            "status": ("Coverage", 125, "center"),
            "drive_sz": ("Google Drive", 110, "e"),
            "local_sz": ("Local Disk", 110, "e"),
            "md5": ("Drive MD5", 115, "w"),
            "detail": ("Action / Notes", 330, "w"),
        }.items():
            self.audit_tree.heading(cid, text=txt)
            self.audit_tree.column(cid, width=w, anchor=anc)

        self.audit_tree.tag_configure("on_drive", foreground="#166534")
        self.audit_tree.tag_configure("both_match", foreground="#0e7490")
        self.audit_tree.tag_configure("local_only", foreground="#1d4ed8")
        self.audit_tree.tag_configure("both_mismatch", foreground="#b45309")
        self.audit_tree.tag_configure("missing", foreground="#b91c1c")

        vsb = ttk.Scrollbar(wrap, orient="vertical", command=self.audit_tree.yview)
        self.audit_tree.configure(yscrollcommand=vsb.set)
        self.audit_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")

    # ------------------------------------------------------------------
    # Bottom Live Progress Strip & Log Console
    # ------------------------------------------------------------------
    def _build_progress_and_log(self) -> None:
        strip = ctk.CTkFrame(self, corner_radius=8, border_width=1, border_color="#cbd5e1")
        strip.pack(fill="x", padx=14, pady=(0, 4))

        top = ctk.CTkFrame(strip, fg_color="transparent")
        top.pack(fill="x", padx=10, pady=(4, 2))
        self.lbl_prog_title = ctk.CTkLabel(
            top, text="Idle — Ready to manage Google Drive & sync backups", font=ctk.CTkFont(size=11, weight="bold")
        )
        self.lbl_prog_title.pack(side="left")
        self.lbl_prog_speed = ctk.CTkLabel(
            top, text="", font=ctk.CTkFont(size=11, weight="bold"), text_color=PRIMARY_BLUE
        )
        self.lbl_prog_speed.pack(side="right")

        self.prog_bar = ctk.CTkProgressBar(strip, height=10)
        self.prog_bar.set(0.0)
        self.prog_bar.pack(fill="x", padx=10, pady=(0, 6))

        log_box = ctk.CTkFrame(self, fg_color="transparent")
        log_box.pack(fill="x", padx=14, pady=(0, 8))
        lh = ctk.CTkFrame(log_box, fg_color="transparent")
        lh.pack(fill="x")
        ctk.CTkLabel(lh, text="Live Google Drive Activity & Verification Log", font=ctk.CTkFont(size=11, weight="bold")).pack(
            side="left"
        )
        ctk.CTkButton(
            lh, text="Clear Log", width=70, height=20, fg_color="gray45", hover_color="gray35",
            font=ctk.CTkFont(size=10), command=self._clear_log,
        ).pack(side="right")

        self.txt_log = ctk.CTkTextbox(
            log_box,
            height=115,
            fg_color="#0f172a",
            text_color="#e2e8f0",
            font=ctk.CTkFont(family="Consolas", size=11),
            corner_radius=6,
        )
        self.txt_log.pack(fill="x", pady=(2, 0))
        self.txt_log.configure(state="disabled")

    # ------------------------------------------------------------------
    # Settings, Auth & Refresh Actions
    # ------------------------------------------------------------------
    def _sync_target_entry_var(self) -> None:
        if self.var_provider.get() == PROVIDER_ONEDRIVE:
            self.entry_target.configure(
                textvariable=self.var_onedrive_folder,
                placeholder_text="OneDrive folder path (e.g. MailboxBackups)",
            )
        else:
            self.entry_target.configure(
                textvariable=self.var_gdrive_url,
                placeholder_text="Google Drive folder URL or ID",
            )

    def _on_provider_changed(self) -> None:
        self._sync_target_entry_var()
        self._save_settings()
        self._check_provider_connection_async(refresh_remote_if_connected=True)

    def _save_settings(self) -> None:
        self.settings.provider = self.var_provider.get()
        self.settings.export_folder = self.var_export_folder.get().strip() or DEFAULT_EXPORT_FOLDER
        self.settings.gdrive_folder_url = self.var_gdrive_url.get().strip() or DEFAULT_GDRIVE_FOLDER_URL
        self.settings.onedrive_folder_path = self.var_onedrive_folder.get().strip() or DEFAULT_ONEDRIVE_FOLDER
        self.settings.delete_local_after_verify = self.var_delete_after.get()
        self.settings.auto_dedupe_online = self.var_auto_dedupe_online.get()
        self.settings.auto_throttle_when_exporting = self.var_auto_throttle.get()
        self.settings.bwlimit_mode = self.var_bwlimit.get()
        self.settings.order_mode = self._label_to_order(self.var_order.get())
        try:
            self.settings.auto_watch_interval_seconds = max(10, int(self.var_watch_secs.get().strip() or "30"))
        except ValueError:
            self.settings.auto_watch_interval_seconds = 30
        self.settings.keep_server_awake = self.var_keep_awake.get()
        self.settings.save()

    def _build_client(self) -> CloudStorageClient:
        self._save_settings()
        return CloudStorageClient(
            state_store=self.state_store,
            provider=self.settings.provider,
            gdrive_folder_url=self.settings.gdrive_folder_url,
            onedrive_folder_path=self.settings.onedrive_folder_path,
        )

    def _append_log(self, msg: str) -> None:
        stamp = datetime.now().strftime("%H:%M:%S")
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", f"[{stamp}] {msg}\n")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")

    def _clear_log(self) -> None:
        self.txt_log.configure(state="normal")
        self.txt_log.delete("1.0", "end")
        self.txt_log.configure(state="disabled")

    def _check_provider_connection_async(self, refresh_remote_if_connected: bool = False) -> None:
        prov = self.var_provider.get()
        lbl = "OneDrive" if prov == PROVIDER_ONEDRIVE else "Google Drive"
        self.lbl_conn_badge.configure(text=f"Checking {lbl}...", text_color="#fde68a")

        def _worker() -> None:
            ok, msg = is_provider_connected(prov)
            self._ui_queue.put(("conn_check", (prov, ok, msg, refresh_remote_if_connected)))

        threading.Thread(target=_worker, daemon=True).start()

    def _connect_clicked(self) -> None:
        self._save_settings()
        prov = self.settings.provider
        if prov == PROVIDER_GDRIVE and not self.settings.gdrive_folder_url.strip():
            messagebox.showwarning(
                "Google Drive Folder Required",
                "Paste your Google Drive destination folder URL or Folder ID into the target box first.\n\n"
                "Example: https://drive.google.com/drive/folders/<FOLDER_ID>",
            )
            return
        lbl = "OneDrive" if prov == PROVIDER_ONEDRIVE else "Google Drive"
        self.btn_connect.configure(state="disabled", text="Signing in...")
        self._append_log(f"[{lbl}] Launching browser sign-in...")

        def _worker() -> None:
            ok, msg = connect_provider_interactive(
                provider=prov,
                gdrive_folder_url=self.settings.gdrive_folder_url,
                onedrive_folder_path=self.settings.onedrive_folder_path,
                on_log=lambda m: self._ui_queue.put(("log", m)),
            )
            self._ui_queue.put(("conn_done", (prov, ok, msg)))

        threading.Thread(target=_worker, daemon=True).start()

    def _refresh_all_clicked(self) -> None:
        self._refresh_local_async()
        self._refresh_remote_async()

    def _refresh_local_async(self) -> None:
        dest = Path(self.var_export_folder.get().strip() or DEFAULT_EXPORT_FOLDER)

        def _worker() -> None:
            scan = inspect_export_folder(dest, self.state_store)
            self._ui_queue.put(("local_scan", scan))

        threading.Thread(target=_worker, daemon=True).start()

    def _refresh_remote_async(self) -> None:
        client = self._build_client()
        self.btn_refresh_all.configure(state="disabled", text="Loading Drive...")
        self.lbl_drive_count.configure(text=f"Loading {client.provider_label} folder & quota...")

        def _worker() -> None:
            inv = client.inspect_remote_inventory(include_quota=True)
            self._ui_queue.put(("remote_inv", inv))

        threading.Thread(target=_worker, daemon=True).start()

    # ------------------------------------------------------------------
    # Google Drive Direct Operations (Tab 1)
    # ------------------------------------------------------------------
    def _selected_drive_filenames(self) -> list[str]:
        return [str(self.drive_tree.item(iid, "values")[0]) for iid in self.drive_tree.selection()]

    def _run_remote_task(self, title: str, fn) -> None:
        if self._remote_op_busy:
            messagebox.showinfo("Busy", "Another Google Drive management operation is currently running.")
            return
        self._remote_op_busy = True
        self._remote_cancel.clear()
        self.lbl_prog_title.configure(text=title)

        def _worker() -> None:
            try:
                msg = fn()
                self._ui_queue.put(("remote_op_done", (True, msg)))
            except Exception as exc:
                self._ui_queue.put(("remote_op_done", (False, str(exc))))

        threading.Thread(target=_worker, daemon=True).start()

    def _download_selected_drive_clicked(self) -> None:
        names = self._selected_drive_filenames()
        if not names:
            messagebox.showinfo("Select Files", "Select one or more files in the Google Drive table to download.")
            return
        chosen = filedialog.askdirectory(
            title="Choose Download Destination Folder",
            initialdir=self.var_export_folder.get().strip() or DEFAULT_EXPORT_FOLDER,
        )
        if not chosen:
            return
        dest_dir = Path(chosen)
        client = self._build_client()

        def _do() -> str:
            ok_cnt = 0
            errs: list[str] = []
            for fn in names:
                ok, msg, _ = client.download_remote_file(
                    fn,
                    dest_dir,
                    cancel_event=self._remote_cancel,
                    on_log=lambda m: self._ui_queue.put(("log", m)),
                    on_progress=lambda p: self._ui_queue.put(("progress", p)),
                )
                if ok:
                    ok_cnt += 1
                else:
                    errs.append(f"{fn}: {msg}")
            if errs:
                return f"Downloaded {ok_cnt}/{len(names)} file(s) to '{dest_dir}'. Errors: {'; '.join(errs[:3])}"
            return f"Downloaded {ok_cnt} file(s) cleanly to '{dest_dir}'."

        self._run_remote_task(f"Downloading {len(names)} file(s) from Google Drive...", _do)

    def _move_selected_drive_quarantine_clicked(self) -> None:
        names = self._selected_drive_filenames()
        if not names:
            messagebox.showinfo("Select Files", "Select one or more files in the Google Drive table first.")
            return
        if not messagebox.askyesno(
            "Move to _Quarantine_Invalid on Google Drive?",
            f"Move {len(names)} selected file(s) into the '_Quarantine_Invalid' subfolder inside your Google Drive folder?\n\n"
            "(Safe & non-destructive — nothing is permanently deleted.)",
        ):
            return
        client = self._build_client()

        def _do() -> str:
            moved, errs = client.move_remote_files_to_subfolder(
                names,
                "_Quarantine_Invalid",
                cancel_event=self._remote_cancel,
                on_log=lambda m: self._ui_queue.put(("log", m)),
            )
            return f"Moved {moved}/{len(names)} file(s) to '_Quarantine_Invalid' on {client.provider_label}." + (
                f" Errors: {len(errs)}" if errs else ""
            )

        self._run_remote_task(f"Moving {len(names)} file(s) to _Quarantine_Invalid...", _do)

    def _delete_selected_drive_clicked(self) -> None:
        names = self._selected_drive_filenames()
        if not names:
            messagebox.showinfo("Select Files", "Select one or more files in the Google Drive table first.")
            return
        preview = "\n".join(f"  • {n}" for n in names[:8]) + (f"\n  ... (+{len(names) - 8} more)" if len(names) > 8 else "")
        if not messagebox.askyesno(
            "Delete Files on Google Drive?",
            f"Send {len(names)} file(s) to Google Drive Trash?\n\n{preview}",
            icon="warning",
        ):
            return
        client = self._build_client()

        def _do() -> str:
            deleted, errs = client.delete_remote_files(
                names,
                cancel_event=self._remote_cancel,
                on_log=lambda m: self._ui_queue.put(("log", m)),
            )
            return f"Deleted {deleted}/{len(names)} file(s) on {client.provider_label} (sent to Trash)." + (
                f" Errors: {len(errs)}" if errs else ""
            )

        self._run_remote_task(f"Deleting {len(names)} file(s) on Google Drive...", _do)

    def _dedupe_drive_clicked(self) -> None:
        if not messagebox.askyesno(
            "Deduplicate Google Drive Folder?",
            "Google Drive allows multiple files with the exact same name in one folder.\n\n"
            "Dedupe will keep the LARGEST complete copy of any duplicate filename and move smaller/duplicate copies to Drive Trash.\n\nContinue?",
        ):
            return
        client = self._build_client()

        def _do() -> str:
            ok, msg = client.dedupe_remote_folder(
                mode="largest",
                cancel_event=self._remote_cancel,
                on_log=lambda m: self._ui_queue.put(("log", m)),
            )
            if not ok:
                raise RuntimeError(msg)
            return msg

        self._run_remote_task("Deduplicating Google Drive folder...", _do)

    def _quarantine_bad_drive_clicked(self) -> None:
        bad = [f.name for f in self._last_remote.bad_files]
        if not bad:
            messagebox.showinfo("Drive Folder Clean", "No 265 KB stubs, tiny, or .inprogress.pst files found on Google Drive!")
            return
        if not messagebox.askyesno(
            "Quarantine Invalid / 265 KB Files on Drive?",
            f"Move {len(bad)} flagged file(s) (265 KB stubs / tiny / .inprogress) into '_Quarantine_Invalid' on Google Drive?\n\n"
            "(Safe & non-destructive — keeps your main Drive folder clean.)",
        ):
            return
        client = self._build_client()

        def _do() -> str:
            moved, errs = client.move_remote_files_to_subfolder(
                bad,
                "_Quarantine_Invalid",
                cancel_event=self._remote_cancel,
                on_log=lambda m: self._ui_queue.put(("log", m)),
            )
            return f"Moved {moved}/{len(bad)} flagged file(s) to '_Quarantine_Invalid' on {client.provider_label}." + (
                f" Errors: {len(errs)}" if errs else ""
            )

        self._run_remote_task(f"Moving {len(bad)} bad/stub file(s) to _Quarantine_Invalid...", _do)

    def _empty_drive_trash_clicked(self) -> None:
        if not messagebox.askyesno(
            "Empty Google Drive Trash?",
            "Permanently empty your Google Drive Trash to immediately reclaim storage quota?\n\n"
            "This cannot be undone for files currently in Google Drive Trash.",
            icon="warning",
        ):
            return
        client = self._build_client()

        def _do() -> str:
            ok, msg = client.empty_drive_trash(
                cancel_event=self._remote_cancel,
                on_log=lambda m: self._ui_queue.put(("log", m)),
            )
            if not ok:
                raise RuntimeError(msg)
            return msg

        self._run_remote_task("Emptying Google Drive Trash...", _do)

    # ------------------------------------------------------------------
    # Local Folder & Upload Actions (Tab 2)
    # ------------------------------------------------------------------
    def _browse_folder(self) -> None:
        chosen = filedialog.askdirectory(
            title="Select Local PST Export Folder",
            initialdir=self.var_export_folder.get().strip() or DEFAULT_EXPORT_FOLDER,
        )
        if chosen:
            self.var_export_folder.set(chosen)
            self._save_settings()
            self._refresh_local_async()

    def _open_local_folder(self) -> None:
        p = Path(self.var_export_folder.get().strip() or DEFAULT_EXPORT_FOLDER)
        if p.exists():
            os.startfile(str(p))  # type: ignore[attr-defined]
        else:
            messagebox.showwarning("Folder Not Found", f"Folder does not exist yet:\n{p}")

    def _open_quarantine_folder(self) -> None:
        q = Path(self.var_export_folder.get().strip() or DEFAULT_EXPORT_FOLDER) / QUARANTINE_DIR_NAME
        if q.exists():
            os.startfile(str(q))  # type: ignore[attr-defined]
        else:
            messagebox.showinfo("Quarantine Empty", f"No quarantined local files exist yet ({q}).")

    def _open_cloud_folder(self) -> None:
        if self.var_provider.get() == PROVIDER_ONEDRIVE:
            webbrowser.open("https://onedrive.live.com/")
        else:
            url = self.var_gdrive_url.get().strip() or DEFAULT_GDRIVE_FOLDER_URL
            if url and not url.lower().startswith(("http://", "https://")):
                url = f"https://drive.google.com/drive/folders/{url}"
            webbrowser.open(url or "https://drive.google.com/")

    def _sanitize_clicked(self) -> None:
        if self._engine and self._engine.is_running:
            messagebox.showinfo("Upload Active", "Stop the active upload/watch first before running Sanitize.")
            return
        dest = Path(self.var_export_folder.get().strip() or DEFAULT_EXPORT_FOLDER)
        if not dest.exists():
            messagebox.showwarning("Folder Not Found", f"Folder does not exist:\n{dest}")
            return
        active_markers = list(dest.glob("*.pst.exporting"))
        if active_markers:
            if not messagebox.askyesno(
                "Active Export Marker Detected",
                f"Found {len(active_markers)} '.exporting' file(s) in {dest}.\n\n"
                "Click NO if M365-PST-Downloader is currently exporting right now.\n"
                "Click YES only if M365-PST-Downloader is STOPPED and those are stale crash leftovers.",
            ):
                return
        self.btn_sanitize.configure(state="disabled", text="Sanitizing...")
        self._append_log(f"[Sanitize] Cleaning probes, temp dirs, empty 265 KB stubs & rescuing valid PSTs in '{dest}'...")

        def _worker() -> None:
            rep = self.state_store.sanitize_destination_folder(
                dest, on_log=lambda m: self._ui_queue.put(("log", m))
            )
            scan = inspect_export_folder(dest, self.state_store)
            self._ui_queue.put(("sanitize_done", (rep, scan)))

        threading.Thread(target=_worker, daemon=True).start()

    def _start_engine(self, auto_watch: bool, selected_only: bool) -> None:
        if self._engine and self._engine.is_running:
            return
        self._save_settings()
        dest = Path(self.settings.export_folder)
        if not dest.exists():
            messagebox.showwarning("Folder Not Found", f"PST export folder does not exist:\n{dest}")
            return
        selected_names: Optional[set[str]] = None
        if selected_only:
            sel = self.local_tree.selection()
            if not sel:
                messagebox.showinfo("Select Files", "Select one or more READY .pst rows in the local table first.")
                return
            selected_names = {str(self.local_tree.item(iid, "values")[0]) for iid in sel}
        ok_conn, conn_msg = is_provider_connected(self.settings.provider)
        if not ok_conn:
            if messagebox.askyesno("Connect Google Drive First?", f"{conn_msg}\n\nSign in now?"):
                self._connect_clicked()
            return
        if self.settings.keep_server_awake:
            try:
                hwnd = int(self.winfo_id())
            except Exception:
                hwnd = None
            self._server_guard.start(hwnd=hwnd)
        client = self._build_client()
        self._engine = CloudWatchEngine(
            state_store=self.state_store,
            client=client,
            export_dir=dest,
            delete_after_verify=self.settings.delete_local_after_verify,
            auto_dedupe_online=self.settings.auto_dedupe_online,
            min_idle_seconds=8.0,
            order_mode=self.settings.order_mode,
            bwlimit_mode=self.settings.bwlimit_mode,
            auto_throttle_when_exporting=self.settings.auto_throttle_when_exporting,
            watch_interval_seconds=self.settings.auto_watch_interval_seconds,
            on_log=lambda m: self._ui_queue.put(("log", m)),
            on_progress=lambda p: self._ui_queue.put(("progress", p)),
            on_stats=lambda s: self._ui_queue.put(("stats", s)),
            on_scan=lambda sc: self._ui_queue.put(("local_scan", sc)),
            on_remote_inv=lambda inv: self._ui_queue.put(("remote_inv", inv)),
        )
        self._set_running_buttons(True)
        self._engine.start(auto_watch=auto_watch, selected_filenames=selected_names)

    def _toggle_quick_sync(self) -> None:
        if self._engine and self._engine.is_running:
            self._stop_engine()
        else:
            self._start_engine(auto_watch=True, selected_only=False)

    def _stop_engine(self) -> None:
        if self._engine and self._engine.is_running:
            self._append_log("[Cloud Manager] Stop requested — halting cleanly (keeping local files safe)...")
            self._engine.stop()

    def _set_running_buttons(self, running: bool) -> None:
        st_start = "disabled" if running else "normal"
        st_stop = "normal" if running else "disabled"
        self.btn_auto_watch.configure(state=st_start)
        self.btn_upload_once.configure(state=st_start)
        self.btn_upload_selected.configure(state=st_start)
        self.btn_sanitize.configure(state=st_start)
        self.btn_stop.configure(state=st_stop)
        if running:
            self.btn_quick_sync.configure(
                text="■ Stop Continuous Sync",
                fg_color=DANGER_RED,
                hover_color=DANGER_RED_HOVER,
            )
        else:
            self.btn_quick_sync.configure(
                text="▶ Start Continuous Sync",
                fg_color=SUCCESS_GREEN,
                hover_color=SUCCESS_GREEN_HOVER,
            )

    # ------------------------------------------------------------------
    # Account Coverage Audit Actions (Tab 3)
    # ------------------------------------------------------------------
    def _sync_ledger_from_drive_clicked(self) -> None:
        if not self._last_remote.files:
            messagebox.showinfo("Load Google Drive First", "Click 'Refresh Drive & Local' first to load files from Google Drive.")
            return
        dest = Path(self.var_export_folder.get().strip() or DEFAULT_EXPORT_FOLDER)
        synced = sync_ledger_from_drive(
            self._last_remote,
            dest,
            self.state_store,
            on_log=lambda m: self._append_log(m),
        )
        self._refresh_local_async()
        messagebox.showinfo(
            "Ledger Synced from Google Drive",
            f"Recorded {synced} verified Google Drive PST backup(s) into SQLite & _completed_accounts.json.\n\n"
            "M365-PST-Downloader will automatically skip all of these accounts!",
        )

    def _export_audit_csv_clicked(self) -> None:
        if not self._last_audit:
            messagebox.showinfo("No Audit Data", "Click 'Refresh Drive & Local' first to generate the coverage audit.")
            return
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_str = filedialog.asksaveasfilename(
            title="Save Google Drive Audit CSV",
            defaultextension=".csv",
            initialfile=f"m365_cloud_audit_{stamp}.csv",
            filetypes=[("CSV Report", "*.csv")],
        )
        if not out_str:
            return
        saved = export_drive_audit_csv(self._last_remote, self._last_audit, Path(out_str))
        self._append_log(f"[Audit ✓] Exported Google Drive audit CSV to '{saved}'.")
        messagebox.showinfo("Audit CSV Exported", f"Saved complete Google Drive backup report to:\n{saved}")

    # ------------------------------------------------------------------
    # Filter Setters & Rendering
    # ------------------------------------------------------------------
    def _set_drive_filter(self, code: str) -> None:
        self._drive_filter = code
        for c, b in self._drive_filter_btns.items():
            b.configure(fg_color=PRIMARY_BLUE if c == code else "gray75", text_color="white" if c == code else "#0f172a")
        self._render_drive_table()

    def _set_local_filter(self, code: str) -> None:
        self._local_filter = code
        for c, b in self._local_filter_btns.items():
            b.configure(fg_color=PRIMARY_BLUE if c == code else "gray75", text_color="white" if c == code else "#0f172a")
        self._render_local_table()

    def _set_audit_filter(self, code: str) -> None:
        self._audit_filter = code
        for c, b in self._audit_filter_btns.items():
            b.configure(fg_color=PRIMARY_BLUE if c == code else "gray75", text_color="white" if c == code else "#0f172a")
        self._render_audit_table()

    def _rebuild_audit_and_kpis(self) -> None:
        self._last_audit = build_account_coverage_audit(
            self._last_remote, self._last_scan, self.state_store
        )
        self._render_kpis()
        self._render_drive_table()
        self._render_local_table()
        self._render_audit_table()

    def _render_kpis(self) -> None:
        inv = self._last_remote
        scan = self._last_scan
        stats = self._last_stats

        self.kpi_drive_val.configure(text=f"{len(inv.files)}")
        self.kpi_drive_sub.configure(text=f"{format_bytes(inv.total_bytes)} stored ({len(inv.valid_files)} valid PSTs)")

        if inv.quota and inv.quota.total_bytes > 0:
            self.kpi_quota_val.configure(text=format_bytes(inv.quota.free_bytes))
            trash_s = f" • Trash {format_bytes(inv.quota.trashed_bytes)}" if inv.quota.trashed_bytes else ""
            self.kpi_quota_sub.configure(
                text=f"of {format_bytes(inv.quota.total_bytes)} ({format_bytes(inv.quota.used_bytes)} used{trash_s})"
            )
        else:
            self.kpi_quota_val.configure(text="—")
            self.kpi_quota_sub.configure(text="Refresh Drive to check quota")

        dup_n = len(inv.duplicate_files)
        bad_n = len(inv.bad_files)
        self.kpi_issues_val.configure(text=f"{dup_n + bad_n}")
        self.kpi_issues_sub.configure(
            text=f"{dup_n} duplicate(s) • {bad_n} stub/bad" if (dup_n + bad_n) else "Drive folder clean ✓"
        )

        self.kpi_local_val.configure(text=f"{len(scan.ready_entries)}")
        disk_f = format_bytes(scan.free_bytes) if scan.total_bytes else "—"
        self.kpi_local_sub.configure(
            text=f"{format_bytes(scan.ready_bytes)} ready • Disk {disk_f} free"
        )

        on_drv = sum(1 for r in self._last_audit if r.status in ("on_drive", "both_match", "both_mismatch"))
        both_m = sum(1 for r in self._last_audit if r.status == "both_match")
        tot_accts = len(self._last_audit)
        self.kpi_cov_val.configure(text=f"{on_drv} / {tot_accts}" if tot_accts else "—")
        self.kpi_cov_sub.configure(
            text=f"{both_m} duplicate local(s) freeable • Session freed {format_bytes(stats.freed_bytes)}"
        )

        if scan.has_active_export:
            bw = self.var_bwlimit.get() if self.var_auto_throttle.get() else "Unlimited"
            self.lbl_export_notice.configure(
                text=f"● Downloader active — uploads paced ({bw})", text_color=WARN_AMBER
            )
        else:
            self.lbl_export_notice.configure(
                text="● No active Downloader export — full upload bandwidth available", text_color=SUCCESS_GREEN
            )

    def _render_drive_table(self) -> None:
        self.drive_tree.delete(*self.drive_tree.get_children())
        q = self.var_drive_search.get().strip().lower()
        labels = {
            "valid": "VALID ✓",
            "duplicate": "DUPLICATE",
            "stub_265kb": "265KB STUB",
            "inprogress": ".INPROGRESS",
            "tiny": "TINY/BAD",
            "foreign": "FOREIGN",
        }
        shown = 0
        for f in self._last_remote.files:
            if self._drive_filter == "valid" and f.health != "valid":
                continue
            if self._drive_filter == "duplicate" and f.health != "duplicate":
                continue
            if self._drive_filter == "bad" and f.health not in ("stub_265kb", "inprogress", "tiny"):
                continue
            if self._drive_filter == "foreign" and f.health != "foreign":
                continue
            if q and q not in f.name.lower() and q not in f.mailbox.lower():
                continue
            self.drive_tree.insert(
                "",
                "end",
                values=(
                    f.name,
                    f.mailbox,
                    format_bytes(f.size_bytes),
                    f.md5[:12] + "..." if len(f.md5) > 12 else f.md5,
                    labels.get(f.health, f.health.upper()),
                    f.mod_time,
                    f.detail,
                ),
                tags=(f.health,),
            )
            shown += 1
        sub_note = f" • Subfolders: {', '.join(self._last_remote.subfolders[:4])}" if self._last_remote.subfolders else ""
        self.lbl_drive_count.configure(
            text=f"Showing {shown} of {len(self._last_remote.files)} Drive file(s) ({format_bytes(self._last_remote.total_bytes)}){sub_note}"
        )

    def _render_local_table(self) -> None:
        self.local_tree.delete(*self.local_tree.get_children())
        labels = {
            "ready": "READY",
            "exporting": "EXPORTING",
            "locked": "LOCKED",
            "invalid_stub": "265KB STUB",
            "corrupt": "CORRUPT",
            "inprogress": ".INPROGRESS",
            "probe": "PROBE",
            "foreign": "FOREIGN",
        }
        shown = 0
        for e in self._last_scan.entries:
            if self._local_filter == "ready" and e.state != "ready":
                continue
            if self._local_filter == "locked" and e.state not in ("exporting", "locked"):
                continue
            if self._local_filter == "invalid" and e.state not in ("invalid_stub", "corrupt", "probe", "inprogress"):
                continue
            if self._local_filter == "foreign" and e.state != "foreign":
                continue
            self.local_tree.insert(
                "",
                "end",
                values=(
                    e.filename,
                    e.mailbox,
                    format_bytes(e.size_bytes),
                    e.header_info,
                    labels.get(e.state, e.state.upper()),
                    e.modified_iso,
                    e.detail,
                ),
                tags=(e.state,),
            )
            shown += 1
        self.lbl_local_count.configure(text=f"Showing {shown} of {len(self._last_scan.entries)} local file(s)")

    def _render_audit_table(self) -> None:
        self.audit_tree.delete(*self.audit_tree.get_children())
        q = self.var_audit_search.get().strip().lower()
        labels = {
            "on_drive": "ON DRIVE ✓",
            "both_match": "BOTH (FREEABLE)",
            "both_mismatch": "SIZE MISMATCH",
            "local_only": "LOCAL ONLY",
            "missing": "MISSING",
        }
        counts = {"on_drive": 0, "both_match": 0, "both_mismatch": 0, "local_only": 0, "missing": 0}
        for r in self._last_audit:
            counts[r.status] = counts.get(r.status, 0) + 1
            if self._audit_filter != "all" and r.status != self._audit_filter:
                continue
            if q and q not in r.mailbox.lower() and q not in r.display_name.lower():
                continue
            self.audit_tree.insert(
                "",
                "end",
                values=(
                    r.mailbox,
                    r.display_name,
                    labels.get(r.status, r.status.upper()),
                    format_bytes(r.drive_bytes) if r.drive_bytes else "—",
                    format_bytes(r.local_bytes) if r.local_bytes else "—",
                    r.drive_md5[:10] + "..." if len(r.drive_md5) > 10 else r.drive_md5,
                    r.detail,
                ),
                tags=(r.status,),
            )
        self.lbl_audit_summary.configure(
            text=(
                f"On Drive: {counts['on_drive'] + counts['both_match'] + counts['both_mismatch']}  |  "
                f"Both (Freeable): {counts['both_match']}  |  "
                f"Local Only: {counts['local_only']}  |  "
                f"Missing: {counts['missing']}"
            )
        )

    # ------------------------------------------------------------------
    # Background UI Queue Pump
    # ------------------------------------------------------------------
    def _poll_ui_queue(self) -> None:
        try:
            while True:
                kind, payload = self._ui_queue.get_nowait()
                if kind == "log":
                    self._append_log(str(payload))
                elif kind == "conn_check":
                    prov, ok, msg, do_refresh = payload  # type: ignore[misc]
                    lbl = "OneDrive" if prov == PROVIDER_ONEDRIVE else "Google Drive"
                    if ok:
                        self.lbl_conn_badge.configure(text=f"{lbl}: Connected ✓", text_color="#86efac")
                        self.btn_connect.configure(
                            state="normal",
                            text=f"{lbl} Ready ✓",
                            fg_color=SUCCESS_GREEN,
                            hover_color=SUCCESS_GREEN_HOVER,
                        )
                        if do_refresh:
                            self._refresh_remote_async()
                    else:
                        self.lbl_conn_badge.configure(text=f"{lbl}: Not signed in", text_color="#fca5a5")
                        self.btn_connect.configure(
                            state="normal",
                            text=f"Connect {lbl}",
                            fg_color=TEAL_ACCENT,
                            hover_color=TEAL_ACCENT_HOVER,
                        )
                elif kind == "conn_done":
                    prov, ok, msg = payload  # type: ignore[misc]
                    self._check_provider_connection_async(refresh_remote_if_connected=ok)
                    if ok:
                        messagebox.showinfo("Connected", str(msg))
                    else:
                        messagebox.showwarning("Connection Incomplete", str(msg))
                elif kind == "local_scan":
                    self._last_scan = payload  # type: ignore[assignment]
                    self._rebuild_audit_and_kpis()
                elif kind == "remote_inv":
                    self.btn_refresh_all.configure(state="normal", text="Refresh Drive & Local")
                    inv: RemoteDriveInventory = payload  # type: ignore[assignment]
                    self._last_remote = inv
                    if inv.error:
                        self._append_log(f"[Drive ERROR] {inv.error}")
                        self.lbl_drive_count.configure(text=f"Error loading Drive: {inv.error[:90]}")
                    else:
                        q_txt = f" | Quota: {inv.quota.format_summary()}" if inv.quota else ""
                        self._append_log(
                            f"[Google Drive ✓] Loaded {len(inv.files)} file(s) ({format_bytes(inv.total_bytes)})"
                            f"{q_txt}."
                        )
                    self._rebuild_audit_and_kpis()
                elif kind == "stats":
                    self._last_stats = payload  # type: ignore[assignment]
                    self._render_kpis()
                    if not self._last_stats.running:
                        self._set_running_buttons(False)
                        self._server_guard.stop()
                        self._refresh_remote_async()
                elif kind == "progress":
                    p: TransferProgress = payload  # type: ignore[assignment]
                    if p.active:
                        self.lbl_prog_title.configure(text=f"{p.filename} — {p.phase}")
                        spd_txt = (
                            f"{p.transferred_str} / {p.total_str} • {p.speed_str} • ETA {p.eta_str} • {p.bwlimit_active}"
                            if p.speed_str
                            else f"{p.total_str} • {p.bwlimit_active}"
                        )
                        self.lbl_prog_speed.configure(text=spd_txt)
                        self.prog_bar.set(max(0.0, min(1.0, p.percent / 100.0)))
                    else:
                        self.lbl_prog_title.configure(text=p.phase or "Idle")
                        self.lbl_prog_speed.configure(text="")
                        self.prog_bar.set(0.0)
                elif kind == "sanitize_done":
                    rep, scan = payload  # type: ignore[misc]
                    self.btn_sanitize.configure(state="normal", text="Sanitize Local Folder")
                    self._last_scan = scan
                    self._rebuild_audit_and_kpis()
                    messagebox.showinfo("Local Folder Sanitized", rep.format_summary())
                elif kind == "remote_op_done":
                    ok, msg = payload  # type: ignore[misc]
                    self._remote_op_busy = False
                    self.lbl_prog_title.configure(text="Idle")
                    self.lbl_prog_speed.configure(text="")
                    self.prog_bar.set(0.0)
                    self._refresh_remote_async()
                    self._refresh_local_async()
                    if ok:
                        messagebox.showinfo("Google Drive Operation Complete", str(msg))
                    else:
                        messagebox.showwarning("Google Drive Operation Failed", str(msg))
        except queue.Empty:
            pass
        self.after(120, self._poll_ui_queue)

    def _on_close(self) -> None:
        if self._engine and self._engine.is_running:
            if not messagebox.askyesno("Upload Active", "Stop the active upload/watch cleanly and exit?"):
                return
            self._engine.stop()
        if self._remote_op_busy:
            self._remote_cancel.set()
        self._server_guard.stop()
        self.destroy()


def run_cloud_manager() -> int:
    app = CloudManagerWindow()
    app.mainloop()
    return 0
