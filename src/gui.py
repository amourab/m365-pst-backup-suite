"""Windows desktop GUI for M365 Mailbox PST Downloader (CustomTkinter + ttk).

Operator UI featuring:
- Always-visible sign-in header bar (Classic Outlook Profile zero-Graph mode OR MSAL browser sign-in)
- Built-in Exchange Online Full Access Delegation dialog (-AutoMapping $false / wave delegation)
- Top KPI dashboard cards: Total Accounts, Done, Pending, Failed, and Batch Downloaded / Cap
- Tenant mailbox panel with All / Pending / Done / Failed filter pills, search, color-coded status,
  one-click 'Target CSV', 'Select Pending', Select all/none/invert, Refresh, and Import CSV
- Configurable Batch Stop Limit so the operator can archive PSTs, free space,
  and resume seamlessly with remaining PENDING accounts
- Dual live progress bars (Overall Mailboxes + Batch GB Cap) and instant per-mailbox progress cards
- Persistent Live Log tab (with Open Log File & Open Logs Folder), Errors tab with Retry failed,
  Done/Pending Checkpoint tab, Settings dialog, post-run Summary dialog, and Help -> User Guide
"""

from __future__ import annotations

import csv
import logging
import os
import queue
import shutil
import socket
import subprocess
import threading
import time
import tkinter as tk
from datetime import datetime, timedelta, timezone
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Optional

import customtkinter as ctk

from src.auth import AuthManager, GraphPermissionError, SignedInAccount
from src.config import (
    APP_NAME,
    APP_VERSION,
    DEFAULT_AUTO_RETRY_PASSES,
    DEFAULT_BATCH_LIMIT_GB,
    DEFAULT_CLIENT_ID,
    DEFAULT_GDRIVE_FOLDER_URL,
    DEFAULT_OPERATOR_EMAIL,
    DEFAULT_STATUS_EMAIL_INTERVAL_MINUTES,
    DEFAULT_STATUS_EMAIL_TO,
    DEFAULT_TENANT,
    ENGINE_GRAPH_EML,
    ENGINE_LABELS,
    ENGINE_OUTLOOK_PST,
    MODE_FULL,
    MODE_INCREMENTAL,
    MODE_RECENT,
    RETRY_MODE_AUTO,
    RETRY_MODE_MANUAL,
    AppSettings,
    format_bytes,
    format_duration,
    get_app_data_dir,
    get_logs_dir,
    redact_secrets,
    resource_path,
)
from src.delegation import (
    DelegationProgress,
    DelegationSummary,
    check_exo_module_installed,
    fetch_exo_mailboxes,
    install_exo_module,
    run_delegation_job,
)
from src.target_list import load_target_accounts_file
from src.gdrive_uploader import (
    GoogleDriveUploader,
    GoogleDriveUploadQueue,
    UploadQueueStats,
    connect_gdrive_interactive,
    is_gdrive_connected,
    parse_gdrive_folder_id,
)
from src.graph_client import GraphClient, MailboxInfo, MailboxProgress
from src.job_engine import (
    CheckpointInfo,
    JobEngine,
    OverallProgress,
    RunSummary,
    preflight_disk_check,
    write_done_pending_inventory,
)
from src.outlook_export import (
    OutlookPSTExporter,
    check_outlook_availability,
    launch_classic_outlook,
)
from src.resource_manager import ResourceManager
from src.server_guard import ServerKeepAwakeGuard, diagnose_server_restart_risks
from src.state_store import MailboxState, SanitizationReport, StateStore
from src.status_mailer import (
    HourlyStatusReporter,
    StatusSnapshot,
    get_disk_usage_safe,
)

logger = logging.getLogger("m365_pst.gui")

CHECKED_SYMBOL = "\u2611"    # ☑
UNCHECKED_SYMBOL = "\u2610"  # ☐

# Cohesive professional palette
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

USER_GUIDE_TEXT = f"""{APP_NAME} v{APP_VERSION} — Operator User Guide

1. SIGNING IN (CLASSIC OUTLOOK PROFILE OR PASSKEY / MFA)
   • No Microsoft Graph permissions? Click "Use Signed-In Classic Outlook Profile
     (No Graph Permissions Needed)". It connects read-only to your already-signed-in Classic
     Outlook profile, loads your mailboxes from Outlook, and exports genuine .pst files with
     Engine A — zero Graph API consent required.
   • With Microsoft Graph permissions: Click "Sign in with Microsoft 365". Your default web
     browser opens to Microsoft's sign-in page (login.microsoftonline.com), where passkeys,
     Windows Hello, and MFA work.
   • This app NEVER asks for, stores, or logs your password.

2. GRANTING FULL ACCESS DELEGATION TO ALL ACCOUNTS
   • Click "Grant Delegation" in the top bar (or File → Grant Full Access Delegation).
   • Uses Exchange Online PowerShell (Connect-ExchangeOnline) with interactive browser
     passkey/MFA sign-in — no password stored and no Graph consent required.
   • Grants ONLY FullAccess (-AutoMapping $false so Outlook stays responsive across large
     tenants; NEVER grants Send As or Send on Behalf) and skips accounts already delegated.
   • Use "Audit Delegation (Read-Only)" first if you want to check which accounts are missing.

3. 600 GB BATCH STOP LIMIT & DONE / PENDING WORKFLOW
   • Set "Stop after (GB)" (default 600 GB; set 0 for unlimited) in Export Options.
   • When total downloaded data in a run reaches the stop limit, the app finishes the active
     mailbox cleanly, marks remaining queued mailboxes as PENDING, and writes a checkpoint
     file (batch_checkpoint_*.txt) listing all DONE and PENDING accounts.
   • Archive your completed .pst files to external/NAS storage, delete them locally to free
     disk space, then click "Select Pending" and "Start Export" to continue right where you
     left off.

4. TWO EXPORT ENGINES — HONEST LIMITS
   • Engine A — PST via Outlook (real .pst):
     Uses Classic Outlook for Windows (COM automation) to produce genuine, openable Unicode
     .pst files (<mailbox>.pst). Note: The web-based "New Outlook for Windows" does not
     support COM PST export; Classic Outlook must be installed and signed in.
   • Engine B — Message files via Graph (.eml):
     Downloads RFC 822 .eml message files preserving folder hierarchy plus metadata.json.
     IMPORTANT: .eml files are NOT a .pst file. Output folders are always clearly labelled
     "<mailbox> - messages (EML, not PST)".

5. DOWNLOAD MODES
   • Full: Exports all folders and messages.
   • Recent: Uses a server-side date filter (7 / 30 / 90 days or custom From–To dates).
   • Incremental:
     - First-ever run behaves like Full and records a watermark in SQLite.
     - Engine B (Graph .eml): Uses Graph delta queries (deltaLink) + internetMessageId dedup.
     - Engine A (Outlook .pst): Exports new messages since the previous watermark into a NEW
       separate dated .pst file (not an in-place update to the first .pst).

6. READ-ONLY & PRIVACY GUARANTEE
   • Both engines are strictly read-only against source mailboxes: mail is never deleted,
     moved, or altered, and read/unread state is never modified.
   • All processing is local. Zero telemetry. Network calls go only to Microsoft endpoints.
"""


def _open_in_explorer(path_str: str) -> None:
    if not path_str:
        return
    p = Path(path_str)
    if not p.exists():
        messagebox.showwarning("Not Found", f"The path does not exist:\n{path_str}")
        return
    try:
        if os.name == "nt":
            os.startfile(str(p))  # type: ignore[attr-defined]
        else:
            subprocess.Popen(["xdg-open", str(p)])
    except Exception as exc:
        messagebox.showerror("Open Failed", f"Could not open '{path_str}':\n{exc}")


class DelegationDialog(ctk.CTkToplevel):
    """Exchange Online Full Access delegation & audit tool."""

    def __init__(
        self,
        parent: "MainWindow",
        default_operator: str,
        selected_mailboxes: list[str],
    ) -> None:
        super().__init__(parent)
        self.parent_win = parent
        self.selected_mailboxes = selected_mailboxes
        self._cancel_event = threading.Event()
        self._running = False
        self._queue: queue.Queue = queue.Queue()
        self._last_log_file = ""

        self.title("Exchange Online Full Access Delegation")
        self.geometry("860x680")
        self.minsize(740, 560)
        self.transient(parent)
        self.grab_set()

        self._cnt_granted = 0
        self._cnt_already = 0
        self._cnt_missing = 0
        self._cnt_failed = 0
        self._row_seq = 0

        root = ctk.CTkFrame(self, fg_color="transparent")
        root.pack(fill="both", expand=True, padx=18, pady=14)

        ctk.CTkLabel(
            root,
            text="Grant or Audit Full Access Delegation (Exchange Online)",
            font=ctk.CTkFont(size=17, weight="bold"),
        ).pack(anchor="w")

        ctk.CTkLabel(
            root,
            text=(
                "Uses Exchange Online PowerShell (browser passkey/MFA sign-in — no password stored, "
                "no Graph permissions required). Grants ONLY FullAccess (never Send As / Send on Behalf) "
                "and skips mailboxes already delegated."
            ),
            font=ctk.CTkFont(size=11),
            text_color="gray55",
            wraplength=710,
            justify="left",
        ).pack(anchor="w", pady=(4, 10))

        # Module status bar
        mod_row = ctk.CTkFrame(root, corner_radius=6)
        mod_row.pack(fill="x", pady=(0, 10))
        self.lbl_mod = ctk.CTkLabel(
            mod_row, text="Checking ExchangeOnlineManagement module...", font=ctk.CTkFont(size=12)
        )
        self.lbl_mod.pack(side="left", padx=12, pady=8)
        self.btn_install_mod = ctk.CTkButton(
            mod_row,
            text="Install EXO Module",
            width=140,
            height=28,
            command=self._install_module_clicked,
        )

        # Form card
        form = ctk.CTkFrame(root, corner_radius=8)
        form.pack(fill="x", pady=(0, 10))
        form.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(form, text="Operator account:", font=ctk.CTkFont(weight="bold")).grid(
            row=0, column=0, sticky="w", padx=12, pady=8
        )
        self.var_operator = tk.StringVar(value=default_operator or DEFAULT_OPERATOR_EMAIL)
        ctk.CTkEntry(form, textvariable=self.var_operator, placeholder_text="admin@yourdomain.com").grid(
            row=0, column=1, sticky="ew", padx=12, pady=8
        )

        ctk.CTkLabel(form, text="Target scope:", font=ctk.CTkFont(weight="bold")).grid(
            row=1, column=0, sticky="w", padx=12, pady=6
        )
        scope_bar = ctk.CTkFrame(form, fg_color="transparent")
        scope_bar.grid(row=1, column=1, sticky="w", padx=8, pady=6)
        self.var_scope = tk.StringVar(value="all")
        ctk.CTkRadioButton(
            scope_bar,
            text="All mailboxes in Exchange Online",
            variable=self.var_scope,
            value="all",
        ).pack(side="left", padx=(0, 14))
        sel_text = f"Selected in list ({len(selected_mailboxes)})"
        rb_sel = ctk.CTkRadioButton(
            scope_bar,
            text=sel_text,
            variable=self.var_scope,
            value="selected",
            state="normal" if selected_mailboxes else "disabled",
        )
        rb_sel.pack(side="left")

        self.var_disable_automap = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            form,
            text="Disable AutoMapping (-AutoMapping $false — recommended so Outlook stays fast across large tenants)",
            variable=self.var_disable_automap,
        ).grid(row=2, column=0, columnspan=2, sticky="w", padx=12, pady=(4, 10))

        # Action buttons
        btn_row = ctk.CTkFrame(root, fg_color="transparent")
        btn_row.pack(fill="x", pady=(0, 8))

        self.btn_grant = ctk.CTkButton(
            btn_row,
            text="Grant Full Access Delegation",
            width=210,
            height=34,
            fg_color=SUCCESS_GREEN,
            hover_color=SUCCESS_GREEN_HOVER,
            font=ctk.CTkFont(weight="bold"),
            command=lambda: self._start_job(audit_only=False),
        )
        self.btn_grant.pack(side="left", padx=(0, 8))

        self.btn_audit = ctk.CTkButton(
            btn_row,
            text="Audit Only (Read-Only)",
            width=165,
            height=34,
            fg_color=PRIMARY_BLUE,
            hover_color=PRIMARY_BLUE_HOVER,
            command=lambda: self._start_job(audit_only=True),
        )
        self.btn_audit.pack(side="left", padx=(0, 8))

        self.btn_stop = ctk.CTkButton(
            btn_row,
            text="Cancel",
            width=90,
            height=34,
            fg_color=DANGER_RED,
            hover_color=DANGER_RED_HOVER,
            state="disabled",
            command=self._cancel_job,
        )
        self.btn_stop.pack(side="left")

        self.btn_open_log = ctk.CTkButton(
            btn_row,
            text="Open Delegation Log",
            width=150,
            height=34,
            fg_color="gray45",
            state="disabled",
            command=lambda: _open_in_explorer(self._last_log_file),
        )
        self.btn_open_log.pack(side="right")

        # Live KPI count strip showing exact numbers granted / delegated / failed
        kpi_strip = ctk.CTkFrame(root, fg_color="transparent")
        kpi_strip.pack(fill="x", pady=(0, 8))
        for col in range(4):
            kpi_strip.grid_columnconfigure(col, weight=1)
        self.kpi_del_ok = KPICard(kpi_strip, "Permission Granted (Total)", SUCCESS_GREEN)
        self.kpi_del_new = KPICard(kpi_strip, "Newly Granted", TEAL_ACCENT)
        self.kpi_del_miss = KPICard(kpi_strip, "Missing (Audit)", WARN_AMBER)
        self.kpi_del_fail = KPICard(kpi_strip, "Failed", DANGER_RED)
        self.kpi_del_ok.grid(row=0, column=0, sticky="ew", padx=(0, 6))
        self.kpi_del_new.grid(row=0, column=1, sticky="ew", padx=(0, 6))
        self.kpi_del_miss.grid(row=0, column=2, sticky="ew", padx=(0, 6))
        self.kpi_del_fail.grid(row=0, column=3, sticky="ew")

        # Progress bar + status
        self.lbl_prog = ctk.CTkLabel(root, text="Ready.", font=ctk.CTkFont(size=12, weight="bold"))
        self.lbl_prog.pack(anchor="w", pady=(2, 2))
        self.prog_bar = ctk.CTkProgressBar(root, height=12)
        self.prog_bar.pack(fill="x", pady=(0, 8))
        self.prog_bar.set(0.0)

        # Tabbed output: Account Permissions Table + Live Log
        del_tabs = ctk.CTkTabview(root, height=230)
        del_tabs.pack(fill="both", expand=True, pady=(0, 8))
        tab_tbl = del_tabs.add("Accounts & Permission Status")
        tab_dlog = del_tabs.add("Live Log")

        tbl_wrap = ctk.CTkFrame(tab_tbl, fg_color="transparent")
        tbl_wrap.pack(fill="both", expand=True)
        self.del_tree = ttk.Treeview(
            tbl_wrap,
            columns=("num", "account", "status", "detail"),
            show="headings",
            height=9,
        )
        self.del_tree.heading("num", text="#")
        self.del_tree.heading("account", text="Account")
        self.del_tree.heading("status", text="Permission Status")
        self.del_tree.heading("detail", text="Details / Failure Reason")
        self.del_tree.column("num", width=44, stretch=False, anchor="center")
        self.del_tree.column("account", width=220, anchor="w")
        self.del_tree.column("status", width=145, anchor="w")
        self.del_tree.column("detail", width=360, anchor="w")
        self.del_tree.tag_configure("ok", foreground="#166534")
        self.del_tree.tag_configure("missing", foreground="#b45309")
        self.del_tree.tag_configure("failed", foreground="#b91c1c")
        d_vsb = ttk.Scrollbar(tbl_wrap, orient="vertical", command=self.del_tree.yview)
        self.del_tree.configure(yscrollcommand=d_vsb.set)
        self.del_tree.pack(side="left", fill="both", expand=True)
        d_vsb.pack(side="right", fill="y")

        self.txt_log = ctk.CTkTextbox(
            tab_dlog, wrap="word", font=ctk.CTkFont(family="Consolas", size=11)
        )
        self.txt_log.pack(fill="both", expand=True)
        self.txt_log.configure(state="disabled")

        ctk.CTkButton(root, text="Close", width=96, command=self._on_close).pack(side="right")

        self.after(80, self._drain_queue)
        self._check_module_async()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    def _check_module_async(self) -> None:
        def _worker() -> None:
            ok, msg = check_exo_module_installed()
            self._queue.put(("mod_status", (ok, msg)))

        threading.Thread(target=_worker, daemon=True).start()

    def _install_module_clicked(self) -> None:
        self.btn_install_mod.configure(state="disabled", text="Installing...")

        def _worker() -> None:
            ok, msg = install_exo_module(on_log=lambda m: self._queue.put(("log", m)))
            self._queue.put(("mod_installed", (ok, msg)))

        threading.Thread(target=_worker, daemon=True).start()

    def _start_job(self, audit_only: bool) -> None:
        if self._running:
            return
        operator = self.var_operator.get().strip()
        if not operator or "@" not in operator:
            messagebox.showwarning(
                "Operator Email Required",
                "Enter a valid operator email address (e.g. admin@yourdomain.com).",
                parent=self,
            )
            return

        targets = self.selected_mailboxes if self.var_scope.get() == "selected" else None
        if not audit_only:
            scope_txt = f"{len(targets)} selected mailbox(es)" if targets else "ALL Exchange Online mailboxes"
            if not messagebox.askyesno(
                "Confirm Full Access Delegation",
                f"Grant Full Access (Read and manage) to '{operator}' on {scope_txt}?\n\n"
                "• Already-delegated mailboxes are skipped automatically.\n"
                "• Send As and Send on Behalf are NEVER granted.\n"
                "• Your browser will open for Exchange Online passkey / MFA sign-in.",
                parent=self,
            ):
                return

        self._running = True
        self._cancel_event.clear()
        self._cnt_granted = 0
        self._cnt_already = 0
        self._cnt_missing = 0
        self._cnt_failed = 0
        self._row_seq = 0
        self.del_tree.delete(*self.del_tree.get_children())
        self.kpi_del_ok.set_value("0")
        self.kpi_del_new.set_value("0")
        self.kpi_del_miss.set_value("0")
        self.kpi_del_fail.set_value("0")
        self.btn_grant.configure(state="disabled")
        self.btn_audit.configure(state="disabled")
        self.btn_stop.configure(state="normal")
        self.prog_bar.set(0.0)
        self.lbl_prog.configure(text="Launching Exchange Online browser sign-in...")

        def _worker() -> None:
            summary = run_delegation_job(
                operator_email=operator,
                target_mailboxes=targets,
                audit_only=audit_only,
                auto_mapping=(not self.var_disable_automap.get()),
                on_progress=lambda p: self._queue.put(("prog", p)),
                on_log=lambda m: self._queue.put(("log", m)),
                cancel_event=self._cancel_event,
            )
            self._queue.put(("done", summary))

        threading.Thread(target=_worker, daemon=True).start()

    def _cancel_job(self) -> None:
        self._cancel_event.set()
        self.btn_stop.configure(state="disabled")
        self._append_log("Cancelling delegation job...")

    def _append_log(self, msg: str) -> None:
        ts = datetime.now().strftime("%H:%M:%S")
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", f"[{ts}] {redact_secrets(msg)}\n")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")

    def _drain_queue(self) -> None:
        try:
            for _ in range(40):
                kind, payload = self._queue.get_nowait()
                if kind == "mod_status":
                    ok, msg = payload
                    self.lbl_mod.configure(text=msg)
                    if not ok:
                        self.btn_install_mod.pack(side="right", padx=10, pady=6)
                    else:
                        self.btn_install_mod.pack_forget()
                elif kind == "mod_installed":
                    ok, msg = payload
                    self.lbl_mod.configure(text=msg)
                    if ok:
                        self.btn_install_mod.pack_forget()
                    else:
                        self.btn_install_mod.configure(state="normal", text="Retry Install")
                        messagebox.showerror("Install Failed", msg, parent=self)
                elif kind == "log":
                    self._append_log(str(payload))
                    self.parent_win._append_log(f"[Delegation] {payload}")
                elif kind == "prog":
                    p: DelegationProgress = payload
                    if p.total > 0:
                        self.prog_bar.set(min(1.0, p.done / p.total))
                        self.lbl_prog.configure(
                            text=f"{p.done} / {p.total}  •  {p.mailbox or p.status}: {p.detail}"
                        )
                    else:
                        self.lbl_prog.configure(text=p.detail or p.status)

                    if p.mailbox and p.status in ("granted", "already_delegated", "missing", "failed", "skipped_self"):
                        self._row_seq += 1
                        tag = "ok"
                        lbl = p.status.upper()
                        if p.status == "granted":
                            self._cnt_granted += 1
                            lbl = "GRANTED (NEW)"
                        elif p.status == "already_delegated":
                            self._cnt_already += 1
                            lbl = "ALREADY GRANTED"
                        elif p.status == "skipped_self":
                            lbl = "OWN MAILBOX"
                        elif p.status == "missing":
                            self._cnt_missing += 1
                            lbl = "MISSING"
                            tag = "missing"
                        elif p.status == "failed":
                            self._cnt_failed += 1
                            lbl = "FAILED"
                            tag = "failed"
                        self.kpi_del_ok.set_value(str(self._cnt_granted + self._cnt_already))
                        self.kpi_del_new.set_value(str(self._cnt_granted))
                        self.kpi_del_miss.set_value(str(self._cnt_missing))
                        self.kpi_del_fail.set_value(str(self._cnt_failed))
                        self.del_tree.insert(
                            "",
                            "end",
                            values=(self._row_seq, p.mailbox, lbl, p.detail),
                            tags=(tag,),
                        )
                        self.del_tree.yview_moveto(1.0)
                elif kind == "done":
                    s: DelegationSummary = payload
                    self._running = False
                    self._last_log_file = s.log_file
                    self.btn_grant.configure(state="normal")
                    self.btn_audit.configure(state="normal")
                    self.btn_stop.configure(state="disabled")
                    if s.log_file:
                        self.btn_open_log.configure(state="normal")
                    if s.error_banner:
                        self.lbl_prog.configure(text="Failed — see log below.")
                        messagebox.showerror("Delegation Failed", s.error_banner, parent=self)
                    else:
                        self.prog_bar.set(1.0)
                        summary_msg = (
                            f"Completed in {format_duration(s.duration_seconds)}:\n"
                            f"• Total checked: {s.total_mailboxes}\n"
                            f"• Already delegated: {s.already_delegated}\n"
                            f"• Newly granted: {s.newly_granted}\n"
                            f"• Missing (audit): {s.missing_delegation}\n"
                            f"• Failed: {s.failed}\n\n"
                            "Note: Newly granted Full Access permissions in Exchange Online may take "
                            "15–60 minutes to propagate before Classic Outlook can open those mailboxes."
                        )
                        self.lbl_prog.configure(
                            text=f"Done: {s.already_delegated} already delegated, {s.newly_granted} newly granted, {s.failed} failed."
                        )
                        messagebox.showinfo("Delegation Complete", summary_msg, parent=self)
        except queue.Empty:
            pass
        finally:
            if self.winfo_exists():
                self.after(80, self._drain_queue)

    def _on_close(self) -> None:
        if self._running:
            if not messagebox.askyesno(
                "Delegation Running",
                "Cancel the running delegation job and close?",
                parent=self,
            ):
                return
            self._cancel_event.set()
        self.destroy()


class SettingsDialog(ctk.CTkToplevel):
    """Modal Settings dialog (concurrency, page size, retries, 600 GB cap, operator, auth)."""

    def __init__(self, parent: "MainWindow", settings: AppSettings) -> None:
        super().__init__(parent)
        self.parent_win = parent
        self.settings = settings
        self.result: Optional[AppSettings] = None

        self.title("Settings — M365 Mailbox PST Downloader")
        self.geometry("580x570")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        frame = ctk.CTkFrame(self, fg_color="transparent")
        frame.pack(fill="both", expand=True, padx=20, pady=16)

        ctk.CTkLabel(
            frame,
            text="Export, Batch Cap & Delegation Settings",
            font=ctk.CTkFont(size=15, weight="bold"),
        ).pack(anchor="w", pady=(0, 8))

        grid = ctk.CTkFrame(frame)
        grid.pack(fill="x", pady=(0, 12))
        grid.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(grid, text="Concurrent mailboxes (1–10):").grid(
            row=0, column=0, sticky="w", padx=12, pady=7
        )
        self.var_conc = tk.StringVar(value=str(settings.concurrent_mailboxes))
        ctk.CTkEntry(grid, textvariable=self.var_conc, width=110).grid(
            row=0, column=1, sticky="w", padx=12, pady=7
        )

        ctk.CTkLabel(grid, text="Batch stop limit in GB (0 = unlimited):").grid(
            row=1, column=0, sticky="w", padx=12, pady=7
        )
        self.var_cap_gb = tk.StringVar(value=f"{settings.batch_limit_gb:g}")
        ctk.CTkEntry(grid, textvariable=self.var_cap_gb, width=110).grid(
            row=1, column=1, sticky="w", padx=12, pady=7
        )

        ctk.CTkLabel(grid, text="Default operator email (for Delegation):").grid(
            row=2, column=0, sticky="w", padx=12, pady=7
        )
        self.var_operator = tk.StringVar(value=settings.operator_email)
        ctk.CTkEntry(grid, textvariable=self.var_operator, placeholder_text="admin@yourdomain.com (auto-detected from Outlook)").grid(
            row=2, column=1, sticky="ew", padx=12, pady=7
        )

        ctk.CTkLabel(grid, text="Graph page size (25–999):").grid(
            row=3, column=0, sticky="w", padx=12, pady=7
        )
        self.var_page = tk.StringVar(value=str(settings.page_size))
        ctk.CTkEntry(grid, textvariable=self.var_page, width=110).grid(
            row=3, column=1, sticky="w", padx=12, pady=7
        )

        ctk.CTkLabel(grid, text="Retry count on transient errors (1–10):").grid(
            row=4, column=0, sticky="w", padx=12, pady=7
        )
        self.var_retry = tk.StringVar(value=str(settings.retry_count))
        ctk.CTkEntry(grid, textvariable=self.var_retry, width=110).grid(
            row=4, column=1, sticky="w", padx=12, pady=7
        )

        self.var_auto_fallback = tk.BooleanVar(value=settings.auto_fallback_to_outlook)
        ctk.CTkCheckBox(
            grid,
            text="Auto-fall back to Engine A (Outlook PST) if Graph returns HTTP 403",
            variable=self.var_auto_fallback,
        ).grid(row=5, column=0, columnspan=2, sticky="w", padx=12, pady=(4, 10))

        ctk.CTkLabel(
            frame,
            text="Microsoft Graph Sign-In (Optional — Only Needed for Engine B .eml)",
            font=ctk.CTkFont(size=14, weight="bold"),
        ).pack(anchor="w", pady=(6, 8))

        auth_grid = ctk.CTkFrame(frame)
        auth_grid.pack(fill="x", pady=(0, 14))
        auth_grid.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(auth_grid, text="Tenant domain / ID:").grid(
            row=0, column=0, sticky="w", padx=12, pady=7
        )
        self.var_tenant = tk.StringVar(value=settings.tenant_id)
        ctk.CTkEntry(auth_grid, textvariable=self.var_tenant).grid(
            row=0, column=1, sticky="ew", padx=12, pady=7
        )

        ctk.CTkLabel(auth_grid, text="App Registration Client ID:").grid(
            row=1, column=0, sticky="w", padx=12, pady=7
        )
        self.var_client = tk.StringVar(value=settings.client_id)
        ctk.CTkEntry(auth_grid, textvariable=self.var_client).grid(
            row=1, column=1, sticky="ew", padx=12, pady=7
        )

        self.var_ext_scopes = tk.BooleanVar(value=settings.request_extended_graph_scopes)
        ctk.CTkCheckBox(
            auth_grid,
            text="Request Mail.Read.Shared & User.ReadBasic.All (steps down if blocked)",
            variable=self.var_ext_scopes,
        ).grid(row=2, column=0, columnspan=2, sticky="w", padx=12, pady=(4, 10))

        btns = ctk.CTkFrame(frame, fg_color="transparent")
        btns.pack(fill="x", side="bottom")
        ctk.CTkButton(btns, text="Cancel", width=100, fg_color="gray45", command=self.destroy).pack(
            side="right", padx=(8, 0)
        )
        ctk.CTkButton(
            btns,
            text="Save Settings",
            width=130,
            fg_color=PRIMARY_BLUE,
            hover_color=PRIMARY_BLUE_HOVER,
            command=self._save,
        ).pack(side="right")

    def _save(self) -> None:
        try:
            conc = int(self.var_conc.get().strip())
            page = int(self.var_page.get().strip())
            retry = int(self.var_retry.get().strip())
            cap_gb = float(self.var_cap_gb.get().strip() or "0")
        except ValueError:
            messagebox.showerror(
                "Invalid Number",
                "Concurrent mailboxes, page size, retry count, and batch cap (GB) must be valid numbers.",
                parent=self,
            )
            return

        updated = AppSettings(
            tenant_id=self.var_tenant.get().strip() or DEFAULT_TENANT,
            client_id=self.var_client.get().strip() or DEFAULT_CLIENT_ID,
            concurrent_mailboxes=conc,
            page_size=page,
            retry_count=retry,
            last_destination=self.settings.last_destination,
            default_engine=self.settings.default_engine,
            auto_fallback_to_outlook=self.var_auto_fallback.get(),
            request_extended_graph_scopes=self.var_ext_scopes.get(),
            batch_limit_gb=cap_gb,
            operator_email=self.var_operator.get().strip() or DEFAULT_OPERATOR_EMAIL,
        ).clamp()
        self.result = updated
        self.destroy()


class SummaryDialog(ctk.CTkToplevel):
    """After-run summary screen with Done/Pending checkpoint actions."""

    def __init__(
        self,
        parent: "MainWindow",
        summary: RunSummary,
        on_retry_failed: Optional[callable] = None,
        on_select_pending: Optional[callable] = None,
    ) -> None:
        super().__init__(parent)
        self.summary = summary
        self.on_retry_failed = on_retry_failed
        self.on_select_pending = on_select_pending

        self.title(f"Export Summary — Run {summary.run_id}")
        self.geometry("920x600")
        self.minsize(760, 480)
        self.transient(parent)
        self.grab_set()

        root = ctk.CTkFrame(self, fg_color="transparent")
        root.pack(fill="both", expand=True, padx=18, pady=14)

        status_label = {
            "completed": "Export Completed Successfully",
            "completed_with_errors": "Export Completed with Some Errors",
            "cancelled": "Export Cancelled Cleanly",
            "batch_limit_reached": f"Batch Cap Reached ({format_bytes(summary.batch_limit_bytes)}) — Stopped Cleanly for Space Cleanup",
        }.get(summary.status, summary.status)

        title_color = WARN_AMBER if summary.status == "batch_limit_reached" else (SUCCESS_GREEN if summary.status == "completed" else None)
        ctk.CTkLabel(
            root,
            text=status_label,
            font=ctk.CTkFont(size=18, weight="bold"),
            text_color=title_color,
        ).pack(anchor="w")

        if summary.batch_limit_reached:
            banner = ctk.CTkFrame(root, fg_color=("#fef3c7", "#451a03"), corner_radius=6)
            banner.pack(fill="x", pady=(6, 8))
            ctk.CTkLabel(
                banner,
                text=(
                    f"Downloaded {format_bytes(summary.total_bytes)} across {len(summary.succeeded)} DONE account(s). "
                    f"{len(summary.pending_list)} account(s) are marked PENDING in SQLite and saved in the checkpoint file.\n"
                    "Next steps: Copy/archive the completed .pst files to external/NAS storage, clear disk space, "
                    "then click 'Select Pending' and 'Start Export' to continue."
                ),
                font=ctk.CTkFont(size=12),
                text_color=("#78350f", "#fde68a"),
                justify="left",
                wraplength=850,
            ).pack(anchor="w", padx=12, pady=8)

        metrics = (
            f"DONE: {len(summary.succeeded)}  |  PENDING: {len(summary.pending_list)}  |  "
            f"FAILED: {len(summary.failed)}  |  CANCELLED: {len(summary.cancelled_list)}  (of {summary.total_mailboxes})    •    "
            f"Total Items: {summary.total_items:,}    •    "
            f"Total Size: {format_bytes(summary.total_bytes)}    •    "
            f"Duration: {format_duration(summary.duration_seconds)}"
        )
        ctk.CTkLabel(root, text=metrics, font=ctk.CTkFont(size=12, weight="bold")).pack(
            anchor="w", pady=(4, 10)
        )

        # Per-mailbox result table
        table_frame = ctk.CTkFrame(root)
        table_frame.pack(fill="both", expand=True, pady=(0, 10))

        cols = ("mailbox", "status", "engine", "items", "size", "duration", "details")
        tree = ttk.Treeview(table_frame, columns=cols, show="headings", height=12)
        headings = {
            "mailbox": ("Mailbox", 210),
            "status": ("Status", 90),
            "engine": ("Format", 90),
            "items": ("Items", 70),
            "size": ("Size", 85),
            "duration": ("Time", 70),
            "details": ("Output / Status Note", 260),
        }
        for key, (label, width) in headings.items():
            tree.heading(key, text=label)
            tree.column(key, width=width, anchor="w")

        vsb = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        tree.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        for r in summary.results:
            fmt = "PST" if r.engine == ENGINE_OUTLOOK_PST else "EML (not PST)"
            if r.status == "pending":
                status_txt = "PENDING"
                detail = "Deferred — batch download limit reached"
            elif r.status == "skipped_done":
                status_txt = "SKIPPED (DONE)"
                detail = f"Already backed up previously: {r.output_path}"
            elif r.status == "completed":
                status_txt = "DONE"
                detail = r.output_path
            else:
                status_txt = r.status.upper()
                detail = r.error if r.error else r.output_path
            tree.insert(
                "",
                "end",
                values=(
                    r.mailbox,
                    status_txt,
                    fmt,
                    f"{r.items_exported:,}",
                    format_bytes(r.bytes_written),
                    format_duration(r.duration_seconds),
                    detail,
                ),
            )

        if summary.failed:
            ctk.CTkLabel(
                root,
                text=f"Failed Mailboxes ({len(summary.failed)}) — Actionable Reasons:",
                font=ctk.CTkFont(size=12, weight="bold"),
                text_color=DANGER_RED,
            ).pack(anchor="w", pady=(2, 4))
            err_box = ctk.CTkTextbox(root, height=100)
            err_box.pack(fill="x", pady=(0, 10))
            for r in summary.failed:
                err_box.insert("end", f"• {r.mailbox}: {r.error}\n\n")
            err_box.configure(state="disabled")

        btns = ctk.CTkFrame(root, fg_color="transparent")
        btns.pack(fill="x")

        ctk.CTkButton(
            btns,
            text="Open Destination Folder",
            fg_color=PRIMARY_BLUE,
            hover_color=PRIMARY_BLUE_HOVER,
            command=lambda: _open_in_explorer(summary.destination),
        ).pack(side="left", padx=(0, 6))

        if summary.checkpoint_file:
            ctk.CTkButton(
                btns,
                text="Open Done/Pending Checkpoint",
                fg_color=TEAL_ACCENT,
                hover_color=TEAL_ACCENT_HOVER,
                command=lambda: _open_in_explorer(summary.checkpoint_file),
            ).pack(side="left", padx=(0, 6))

        ctk.CTkButton(
            btns,
            text="Open Log File",
            fg_color="gray40",
            command=lambda: _open_in_explorer(summary.log_file),
        ).pack(side="left", padx=(0, 6))

        if summary.pending_list and on_select_pending:
            ctk.CTkButton(
                btns,
                text=f"Select Pending ({len(summary.pending_list)})",
                fg_color=SUCCESS_GREEN,
                hover_color=SUCCESS_GREEN_HOVER,
                command=self._select_pending_and_close,
            ).pack(side="left", padx=(6, 0))

        if summary.failed and on_retry_failed:
            ctk.CTkButton(
                btns,
                text=f"Retry Failed ({len(summary.failed)})",
                fg_color=WARN_AMBER,
                command=self._retry,
            ).pack(side="left", padx=(6, 0))

        ctk.CTkButton(btns, text="Close", width=86, command=self.destroy).pack(side="right")

    def _retry(self) -> None:
        self.destroy()
        if self.on_retry_failed:
            self.on_retry_failed()

    def _select_pending_and_close(self) -> None:
        self.destroy()
        if self.on_select_pending:
            self.on_select_pending()


class HelpGuideDialog(ctk.CTkToplevel):
    """Short user guide accessible from the GUI's Help menu."""

    def __init__(self, parent: "MainWindow") -> None:
        super().__init__(parent)
        self.title(f"User Guide — {APP_NAME}")
        self.geometry("760x600")
        self.transient(parent)

        frame = ctk.CTkFrame(self, fg_color="transparent")
        frame.pack(fill="both", expand=True, padx=16, pady=14)

        box = ctk.CTkTextbox(frame, wrap="word", font=ctk.CTkFont(size=12))
        box.pack(fill="both", expand=True, pady=(0, 10))
        box.insert("1.0", USER_GUIDE_TEXT)
        box.configure(state="disabled")

        ctk.CTkButton(frame, text="Close", width=100, command=self.destroy).pack(side="right")


class MailboxProgressRow(ctk.CTkFrame):
    """Sleek per-mailbox live progress card (instant feedback from second #1)."""

    def __init__(self, master: ctk.CTkBaseClass, mailbox: str, engine: str) -> None:
        super().__init__(master, corner_radius=8, border_width=1, border_color=("gray80", "gray30"))
        self.mailbox = mailbox
        self._is_indeterminate = False

        top = ctk.CTkFrame(self, fg_color="transparent")
        top.pack(fill="x", padx=10, pady=(6, 2))

        badge = "PST" if engine == ENGINE_OUTLOOK_PST else "EML (not PST)"
        self.lbl_name = ctk.CTkLabel(
            top,
            text=f"{mailbox}  [{badge}]",
            font=ctk.CTkFont(size=12, weight="bold"),
        )
        self.lbl_name.pack(side="left")

        self.lbl_status_pill = ctk.CTkLabel(
            top,
            text="STARTING",
            font=ctk.CTkFont(size=10, weight="bold"),
            text_color="white",
            fg_color=PRIMARY_BLUE,
            corner_radius=4,
            padx=6,
            pady=1,
        )
        self.lbl_status_pill.pack(side="right", padx=(6, 0))

        self.lbl_stats = ctk.CTkLabel(
            top,
            text="Preparing...",
            font=ctk.CTkFont(size=11),
            text_color=("gray35", "gray70"),
        )
        self.lbl_stats.pack(side="right")

        self.bar = ctk.CTkProgressBar(self, height=10)
        self.bar.pack(fill="x", padx=10, pady=(2, 4))
        self.bar.configure(mode="indeterminate")
        self.bar.start()
        self._is_indeterminate = True

        self.lbl_detail = ctk.CTkLabel(
            self,
            text="Connecting to mailbox...",
            font=ctk.CTkFont(size=11),
            text_color=("gray40", "gray65"),
            anchor="w",
        )
        self.lbl_detail.pack(fill="x", padx=10, pady=(0, 6))

    def _stop_indeterminate(self) -> None:
        if self._is_indeterminate:
            try:
                self.bar.stop()
            except Exception:
                pass
            self.bar.configure(mode="determinate")
            self._is_indeterminate = False

    def update_progress(self, prog: MailboxProgress) -> None:
        badge = "PST" if prog.engine == ENGINE_OUTLOOK_PST else "EML (not PST)"
        self.lbl_name.configure(text=f"{prog.mailbox}  [{badge}]")

        pill_colors = {
            "running": (PRIMARY_BLUE, "EXPORTING"),
            "completed": (SUCCESS_GREEN, "DONE"),
            "failed": (DANGER_RED, "FAILED"),
            "paused": (WARN_AMBER, "PAUSED"),
            "cancelled": ("gray45", "CANCELLED"),
            "pending": (WARN_AMBER, "PENDING"),
        }
        p_color, p_text = pill_colors.get(prog.status, (PRIMARY_BLUE, prog.status.upper()))
        self.lbl_status_pill.configure(fg_color=p_color, text=p_text)

        mb_written = prog.bytes_written / (1024 * 1024)
        speed_mb = prog.speed_bps / (1024 * 1024)
        speed_txt = f"{speed_mb:.2f} MB/s" if prog.speed_bps > 0 else "—"

        if prog.status == "completed":
            self._stop_indeterminate()
            self.bar.set(1.0)
            self.bar.configure(progress_color=SUCCESS_GREEN)
            items_txt = f"{prog.items_done:,} items"
        elif prog.status in ("failed", "cancelled", "pending"):
            self._stop_indeterminate()
            if prog.status == "failed":
                self.bar.configure(progress_color=DANGER_RED)
            items_txt = f"{prog.items_done:,} items"
        elif prog.items_total and prog.items_total > 0 and prog.items_done > 0:
            self._stop_indeterminate()
            ratio = min(1.0, prog.items_done / prog.items_total)
            self.bar.set(ratio)
            pct = int(ratio * 100)
            items_txt = f"{prog.items_done:,} / {prog.items_total:,} ({pct}%)"
        elif prog.items_done > 0:
            self._stop_indeterminate()
            ratio = min(0.95, ((prog.items_done % 100) / 100.0) or 0.15)
            self.bar.set(ratio)
            items_txt = f"{prog.items_done:,} items"
        else:
            # Keep smooth indeterminate animation while opening/scanning folders
            if not self._is_indeterminate:
                self.bar.configure(mode="indeterminate")
                self.bar.start()
                self._is_indeterminate = True
            items_txt = f"{prog.items_total:,} found" if prog.items_total else "Scanning..."

        self.lbl_stats.configure(text=f"{items_txt}  •  {mb_written:.1f} MB  •  {speed_txt}")
        detail = prog.message or prog.current_folder or ""
        if len(detail) > 115:
            detail = detail[:112] + "..."
        self.lbl_detail.configure(text=detail)


class LiveProgressWindow(ctk.CTkToplevel):
    """Dedicated spacious Live Progress Monitor showing which accounts are doing good vs. failed/skipped/pending."""

    def __init__(self, parent: "MainWindow") -> None:
        super().__init__(parent)
        self.parent_win = parent
        self.title(f"Live Export Progress Monitor — {APP_NAME} v{APP_VERSION}")
        self.geometry("1160x760")
        self.minsize(920, 620)
        self.transient(parent)

        self._rows: dict[str, MailboxProgressRow] = {}
        self._records: dict[str, dict[str, object]] = {}
        self._filter = "all"
        self._started_mono = datetime.now()

        # Navy top bar
        hdr = ctk.CTkFrame(self, corner_radius=0, height=48, fg_color=NAVY_HEADER)
        hdr.pack(fill="x", side="top")
        hdr.pack_propagate(False)
        ctk.CTkLabel(
            hdr,
            text="Live Export Progress Monitor",
            font=ctk.CTkFont(size=16, weight="bold"),
            text_color="white",
        ).pack(side="left", padx=16)
        self.lbl_run_badge = ctk.CTkLabel(
            hdr,
            text="Ready",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="#93c5fd",
        )
        self.lbl_run_badge.pack(side="right", padx=16)

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=14, pady=10)
        body.grid_columnconfigure(0, weight=1)
        body.grid_rowconfigure(3, weight=1)
        body.grid_rowconfigure(4, weight=2)

        # v2.0 Checkpoint Banner (hidden until 100-account checkpoint pauses for disk cleanup)
        self.checkpoint_banner = ctk.CTkFrame(
            body, corner_radius=8, fg_color=("#fef3c7", "#451a03"), border_width=2, border_color=WARN_AMBER
        )
        self.lbl_checkpoint_msg = ctk.CTkLabel(
            self.checkpoint_banner,
            text="",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color=("#78350f", "#fde68a"),
            justify="left",
            wraplength=760,
        )
        self.lbl_checkpoint_msg.pack(side="left", padx=12, pady=10, fill="x", expand=True)
        self.btn_mon_continue = ctk.CTkButton(
            self.checkpoint_banner,
            text="▶ Cut Done — Continue Next 100",
            width=230,
            height=36,
            fg_color=SUCCESS_GREEN,
            hover_color=SUCCESS_GREEN_HOVER,
            font=ctk.CTkFont(size=13, weight="bold"),
            command=parent._continue_checkpoint_clicked,
        )
        self.btn_mon_continue.pack(side="right", padx=(6, 12), pady=8)
        ctk.CTkButton(
            self.checkpoint_banner,
            text="Open Folder to Cut",
            width=142,
            height=36,
            fg_color=PRIMARY_BLUE,
            hover_color=PRIMARY_BLUE_HOVER,
            font=ctk.CTkFont(size=12, weight="bold"),
            command=lambda: _open_in_explorer(parent.var_destination.get().strip()),
        ).pack(side="right", padx=(6, 0), pady=8)

        # 5 Live status KPI cards
        kpi_row = ctk.CTkFrame(body, fg_color="transparent")
        kpi_row.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        for c in range(5):
            kpi_row.grid_columnconfigure(c, weight=1)
        self.kpi_active = KPICard(kpi_row, "Active Now", PRIMARY_BLUE)
        self.kpi_good = KPICard(kpi_row, "Doing Good (Done)", SUCCESS_GREEN)
        self.kpi_skipped = KPICard(kpi_row, "Skipped (Prev Done)", TEAL_ACCENT)
        self.kpi_pending = KPICard(kpi_row, "Pending / Waiting", WARN_AMBER)
        self.kpi_failed = KPICard(kpi_row, "Failed", DANGER_RED)
        self.kpi_active.grid(row=0, column=0, sticky="ew", padx=(0, 6))
        self.kpi_good.grid(row=0, column=1, sticky="ew", padx=(0, 6))
        self.kpi_skipped.grid(row=0, column=2, sticky="ew", padx=(0, 6))
        self.kpi_pending.grid(row=0, column=3, sticky="ew", padx=(0, 6))
        self.kpi_failed.grid(row=0, column=4, sticky="ew")

        # Dual large progress bars
        bars_card = ctk.CTkFrame(body, corner_radius=8, border_width=1, border_color=("gray80", "gray30"))
        bars_card.grid(row=2, column=0, sticky="ew", pady=(0, 8))
        bars_card.grid_columnconfigure(0, weight=1)

        row_o = ctk.CTkFrame(bars_card, fg_color="transparent")
        row_o.grid(row=0, column=0, sticky="ew", padx=12, pady=(8, 2))
        ctk.CTkLabel(row_o, text="Overall Mailboxes", font=ctk.CTkFont(size=13, weight="bold")).pack(side="left")
        self.lbl_overall = ctk.CTkLabel(row_o, text="Waiting to start...", font=ctk.CTkFont(size=12, weight="bold"))
        self.lbl_overall.pack(side="right")

        self.bar_overall = ctk.CTkProgressBar(bars_card, height=16, progress_color=PRIMARY_BLUE)
        self.bar_overall.grid(row=1, column=0, sticky="ew", padx=12, pady=(2, 8))
        self.bar_overall.set(0.0)

        row_q = ctk.CTkFrame(bars_card, fg_color="transparent")
        row_q.grid(row=2, column=0, sticky="ew", padx=12, pady=(0, 2))
        ctk.CTkLabel(row_q, text="Checkpoint Cycle / Wave", font=ctk.CTkFont(size=13, weight="bold")).pack(side="left")
        self.lbl_quota = ctk.CTkLabel(row_q, text="0 B", font=ctk.CTkFont(size=12, weight="bold"))
        self.lbl_quota.pack(side="right")

        self.bar_quota = ctk.CTkProgressBar(bars_card, height=12, progress_color=TEAL_ACCENT)
        self.bar_quota.grid(row=3, column=0, sticky="ew", padx=12, pady=(2, 10))
        self.bar_quota.set(0.0)

        # Active per-mailbox progress bars
        self.active_scroll = ctk.CTkScrollableFrame(
            body, label_text="Currently Active Mailboxes (Live Progress Bars)", height=150
        )
        self.active_scroll.grid(row=3, column=0, sticky="nsew", pady=(0, 8))

        # Full live status table: Doing Good vs Failed / Skipped / Pending
        tbl_card = ctk.CTkFrame(body, corner_radius=8, border_width=1, border_color=("gray80", "gray30"))
        tbl_card.grid(row=4, column=0, sticky="nsew", pady=(0, 8))
        tbl_card.grid_columnconfigure(0, weight=1)
        tbl_card.grid_rowconfigure(1, weight=1)

        filt_bar = ctk.CTkFrame(tbl_card, fg_color="transparent")
        filt_bar.grid(row=0, column=0, sticky="ew", padx=10, pady=(8, 4))
        ctk.CTkLabel(
            filt_bar, text="Account Status Overview:", font=ctk.CTkFont(size=13, weight="bold")
        ).pack(side="left", padx=(0, 10))
        self._filt_btns: dict[str, ctk.CTkButton] = {}
        for k, lbl in (
            ("all", "All"),
            ("running", "Running"),
            ("completed", "Doing Good"),
            ("skipped_done", "Skipped (Prev)"),
            ("failed", "Failed"),
            ("pending", "Pending"),
        ):
            b = ctk.CTkButton(
                filt_bar,
                text=lbl,
                width=96,
                height=26,
                corner_radius=13,
                font=ctk.CTkFont(size=11, weight="bold"),
                command=lambda key=k: self._set_filter(key),
            )
            b.pack(side="left", padx=3)
            self._filt_btns[k] = b
        self._refresh_filter_styles()

        tree_wrap = ctk.CTkFrame(tbl_card, fg_color="transparent")
        tree_wrap.grid(row=1, column=0, sticky="nsew", padx=10, pady=(0, 6))
        tree_wrap.grid_columnconfigure(0, weight=1)
        tree_wrap.grid_rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(
            tree_wrap,
            columns=("account", "status", "items", "size", "speed", "detail"),
            show="headings",
            height=9,
        )
        self.tree.heading("account", text="Account")
        self.tree.heading("status", text="Health / Status")
        self.tree.heading("items", text="Items")
        self.tree.heading("size", text="Size")
        self.tree.heading("speed", text="Speed")
        self.tree.heading("detail", text="Current Activity / Exact Failure Reason")
        self.tree.column("account", width=210, anchor="w")
        self.tree.column("status", width=135, anchor="w")
        self.tree.column("items", width=95, anchor="e")
        self.tree.column("size", width=85, anchor="e")
        self.tree.column("speed", width=80, anchor="e")
        self.tree.column("detail", width=460, anchor="w")

        self.tree.tag_configure("completed", foreground="#166534")
        self.tree.tag_configure("running", foreground="#1d4ed8")
        self.tree.tag_configure("retrying", foreground="#b45309")
        self.tree.tag_configure("skipped_done", foreground="#0e7490")
        self.tree.tag_configure("pending", foreground="#92400e")
        self.tree.tag_configure("failed", foreground="#b91c1c")
        self.tree.tag_configure("queued", foreground="#64748b")

        vsb = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        self.tree.bind("<<TreeviewSelect>>", self._on_select_row)

        self.lbl_selected_detail = ctk.CTkLabel(
            tbl_card,
            text="Click any row above to inspect full details or failure reason.",
            font=ctk.CTkFont(size=11),
            text_color=("gray30", "gray75"),
            anchor="w",
            wraplength=1080,
            justify="left",
        )
        self.lbl_selected_detail.grid(row=2, column=0, sticky="ew", padx=12, pady=(0, 6))

        # Live streaming log box right inside the Progress Monitor window
        self.txt_mon_log = ctk.CTkTextbox(
            tbl_card,
            height=96,
            wrap="word",
            font=ctk.CTkFont(family="Consolas", size=10),
            fg_color=("#0f172a", "#0f172a"),
            text_color=("#e2e8f0", "#e2e8f0"),
        )
        self.txt_mon_log.grid(row=3, column=0, sticky="ew", padx=10, pady=(0, 8))
        self.txt_mon_log.configure(state="disabled")

        # Footer controls
        foot = ctk.CTkFrame(body, fg_color="transparent")
        foot.grid(row=5, column=0, sticky="ew")

        self.btn_pause = ctk.CTkButton(
            foot, text="Pause", width=96, height=32, fg_color="gray45", command=parent._toggle_pause
        )
        self.btn_pause.pack(side="left", padx=(0, 6))
        self.btn_cancel = ctk.CTkButton(
            foot,
            text="Cancel",
            width=96,
            height=32,
            fg_color=DANGER_RED,
            hover_color=DANGER_RED_HOVER,
            command=parent._cancel_export,
        )
        self.btn_cancel.pack(side="left", padx=(0, 6))
        self.btn_retry = ctk.CTkButton(
            foot,
            text="Retry Failed (Manual)",
            width=155,
            height=32,
            fg_color=WARN_AMBER,
            state="disabled",
            command=parent._retry_failed_clicked,
        )
        self.btn_retry.pack(side="left", padx=(0, 6))

        ctk.CTkButton(
            foot,
            text="Copy Error / Detail",
            width=136,
            height=32,
            fg_color="gray45",
            command=self._copy_selected_detail,
        ).pack(side="left", padx=(0, 6))

        ctk.CTkButton(
            foot,
            text="Open Destination Folder",
            width=165,
            height=32,
            fg_color=PRIMARY_BLUE,
            hover_color=PRIMARY_BLUE_HOVER,
            command=lambda: _open_in_explorer(parent.var_destination.get().strip()),
        ).pack(side="right", padx=(6, 0))
        ctk.CTkButton(
            foot,
            text="Open Logs Folder",
            width=130,
            height=32,
            fg_color="gray45",
            command=lambda: _open_in_explorer(str(get_logs_dir())),
        ).pack(side="right")

        self.protocol("WM_DELETE_WINDOW", self.withdraw)

    def reset_for_run(self, mailboxes: list[MailboxInfo], retry_mode: str, cap_bytes: int) -> None:
        self._started_mono = datetime.now()
        for w in self.active_scroll.winfo_children():
            w.destroy()
        self._rows.clear()
        self._records.clear()
        for mb in mailboxes:
            self._records[mb.address] = {
                "status": "queued",
                "items": "0",
                "size": "0 B",
                "speed": "—",
                "detail": "Queued",
            }
        self.bar_overall.set(0.0)
        self.bar_quota.set(0.0)
        self.bar_quota.configure(progress_color=TEAL_ACCENT)
        cap_txt = format_bytes(cap_bytes) if cap_bytes > 0 else "Unlimited"
        mode_txt = "Auto-Retry ON" if retry_mode == RETRY_MODE_AUTO else "Manual Retry"
        self.lbl_run_badge.configure(text=f"{len(mailboxes)} accounts  •  Cap: {cap_txt}  •  {mode_txt}")
        self.lbl_overall.configure(text=f"Starting 0 / {len(mailboxes)} mailboxes...")
        self.lbl_quota.configure(text=f"0 B / {cap_txt}")
        self.checkpoint_banner.grid_forget()
        self.btn_pause.configure(state="normal", text="Pause")
        self.btn_cancel.configure(state="normal", text="Cancel")
        self.btn_retry.configure(state="disabled")
        self.lbl_selected_detail.configure(text="Click any row above to inspect full details or failure reason.")
        self.txt_mon_log.configure(state="normal")
        self.txt_mon_log.delete("1.0", "end")
        self.txt_mon_log.configure(state="disabled")
        self._render_table()
        self.deiconify()
        self.lift()

    def append_log(self, line: str) -> None:
        if not self.winfo_exists():
            return
        stamp = datetime.now().strftime("%H:%M:%S")
        self.txt_mon_log.configure(state="normal")
        self.txt_mon_log.insert("end", f"[{stamp}] {redact_secrets(line)}\n")
        self.txt_mon_log.see("end")
        self.txt_mon_log.configure(state="disabled")

    def _copy_selected_detail(self) -> None:
        txt = self.lbl_selected_detail.cget("text")
        if txt:
            self.clipboard_clear()
            self.clipboard_append(txt)
            self.append_log("Copied selected account detail/error to clipboard.")

    def _set_filter(self, key: str) -> None:
        self._filter = key
        self._refresh_filter_styles()
        self._render_table()

    def _refresh_filter_styles(self) -> None:
        colors = {
            "all": PRIMARY_BLUE,
            "running": PRIMARY_BLUE,
            "completed": SUCCESS_GREEN,
            "skipped_done": TEAL_ACCENT,
            "failed": DANGER_RED,
            "pending": WARN_AMBER,
        }
        for k, b in self._filt_btns.items():
            if k == self._filter:
                b.configure(fg_color=colors[k], text_color="white")
            else:
                b.configure(fg_color=("gray85", "gray30"), text_color=("gray20", "gray85"))

    def update_mailbox(self, prog: MailboxProgress) -> None:
        if not self.winfo_exists():
            return
        # Show/update live bar for active or recently active items (cap visible bars to avoid widget bloat)
        if prog.status in ("running", "retrying", "paused", "completed", "failed"):
            row = self._rows.get(prog.mailbox)
            if row is None:
                # Prune oldest completed bar if > 12 bars already displayed so scroll stays snappy
                if len(self._rows) >= 12:
                    for old_addr in list(self._rows.keys()):
                        old_st = str((self._records.get(old_addr) or {}).get("status", ""))
                        if old_st == "completed":
                            try:
                                self._rows[old_addr].destroy()
                            except Exception:
                                pass
                            del self._rows[old_addr]
                            break
                row = MailboxProgressRow(self.active_scroll, prog.mailbox, prog.engine)
                row.pack(fill="x", padx=4, pady=3)
                self._rows[prog.mailbox] = row
            row.update_progress(prog)

        speed_txt = f"{prog.speed_bps / (1024 * 1024):.2f} MB/s" if prog.speed_bps > 0 else "—"
        items_txt = (
            f"{prog.items_done:,} / {prog.items_total:,}"
            if (prog.items_total and prog.items_total > 0)
            else f"{prog.items_done:,}"
        )
        rec = {
            "status": prog.status,
            "items": items_txt,
            "size": format_bytes(prog.bytes_written),
            "speed": speed_txt,
            "detail": prog.message or prog.current_folder or "",
        }
        self._records[prog.mailbox] = rec
        self._update_single_row(prog.mailbox, rec)

    def _update_single_row(self, addr: str, rec: dict[str, object]) -> None:
        """O(1) in-place Treeview row update (never rebuilds all rows per progress tick)."""
        if not self.winfo_exists():
            return
        status_labels = {
            "completed": "DONE (GOOD)",
            "running": "EXPORTING",
            "retrying": "AUTO-RETRYING",
            "skipped_done": "SKIPPED (PREV DONE)",
            "pending": "PENDING (CAP)",
            "failed": "FAILED",
            "cancelled": "CANCELLED",
            "queued": "QUEUED",
        }
        st = str(rec["status"])
        visible = (
            self._filter == "all"
            or (self._filter == "running" and st in ("running", "retrying", "paused"))
            or (self._filter != "running" and st == self._filter)
        )
        exists = self.tree.exists(addr)
        vals = (
            addr,
            status_labels.get(st, st.upper()),
            rec["items"],
            rec["size"],
            rec["speed"],
            rec["detail"],
        )
        tag = st if st in status_labels else "queued"
        if visible:
            if exists:
                self.tree.item(addr, values=vals, tags=(tag,))
            else:
                self.tree.insert("", "end", iid=addr, values=vals, tags=(tag,))
        elif exists:
            self.tree.delete(addr)

    def update_overall(self, ov: OverallProgress) -> None:
        if not self.winfo_exists():
            return
        self.kpi_active.set_value(str(ov.active_mailboxes))
        self.kpi_good.set_value(str(ov.succeeded_mailboxes))
        self.kpi_skipped.set_value(str(ov.skipped_done_mailboxes))
        self.kpi_pending.set_value(str(ov.pending_mailboxes))
        self.kpi_failed.set_value(str(ov.failed_mailboxes))

        ratio = (ov.completed_mailboxes / ov.total_mailboxes) if ov.total_mailboxes > 0 else 0.0
        self.bar_overall.set(min(1.0, ratio))
        elapsed = format_duration((datetime.now() - self._started_mono).total_seconds())
        prefix = (
            "WAITING FOR CONTINUE — "
            if ov.waiting_for_continue
            else (
                f"AUTO-RETRY PASS {ov.retry_pass} — "
                if ov.retry_pass > 0
                else ("BATCH CAP REACHED — " if ov.batch_limit_reached else ("PAUSED — " if ov.paused else ""))
            )
        )
        wave_txt = (
            f"Batch {ov.current_batch}/{ov.total_batches}  •  "
            if ov.total_batches > 0
            else ""
        )
        self.lbl_overall.configure(
            text=(
                f"{prefix}{wave_txt}{ov.completed_mailboxes} / {ov.total_mailboxes} ({int(ratio * 100)}%)  •  "
                f"{ov.total_items_exported:,} items  •  Elapsed {elapsed}"
            )
        )
        if ov.phase_label:
            self.lbl_run_badge.configure(text=ov.phase_label)
        if ov.checkpoint_accounts > 0:
            cp_ratio = min(1.0, ov.cycle_backed_up / ov.checkpoint_accounts)
            self.bar_quota.set(cp_ratio)
            self.bar_quota.configure(progress_color=WARN_AMBER if cp_ratio >= 0.9 else TEAL_ACCENT)
            self.lbl_quota.configure(
                text=(
                    f"Cycle {ov.cycle_number}: {ov.cycle_backed_up} / {ov.checkpoint_accounts} accounts backed up  •  "
                    f"{format_bytes(ov.total_bytes_written)} total"
                )
            )
        elif ov.batch_limit_bytes > 0:
            q_ratio = min(1.0, ov.total_bytes_written / ov.batch_limit_bytes)
            self.bar_quota.set(q_ratio)
            if q_ratio >= 0.9:
                self.bar_quota.configure(progress_color=WARN_AMBER)
            self.lbl_quota.configure(
                text=f"{format_bytes(ov.total_bytes_written)} / {format_bytes(ov.batch_limit_bytes)} ({q_ratio * 100:.1f}%)"
            )
        else:
            self.lbl_quota.configure(text=f"{format_bytes(ov.total_bytes_written)} downloaded (Unlimited)")

    def show_checkpoint(self, cp: CheckpointInfo) -> None:
        if not self.winfo_exists():
            return
        self.lbl_checkpoint_msg.configure(
            text=(
                f"CHECKPOINT REACHED (Cycle {cp.cycle_number}): {cp.backed_up_in_cycle} accounts backed up "
                f"({format_bytes(cp.cycle_bytes_written)}) • {cp.remaining_pending} remaining.\n"
                f"Cut/move completed .pst files from '{cp.destination_dir}' to free disk space, then click Continue."
            )
        )
        self.btn_mon_continue.configure(
            state="normal",
            text=f"▶ Cut Done — Continue Next {cp.checkpoint_limit or 100}",
        )
        self.checkpoint_banner.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        self.deiconify()
        self.lift()

    def hide_checkpoint(self) -> None:
        if not self.winfo_exists():
            return
        self.checkpoint_banner.grid_forget()

    def mark_finished(self, summary: RunSummary) -> None:
        if not self.winfo_exists():
            return
        self.checkpoint_banner.grid_forget()
        self.btn_pause.configure(state="disabled")
        self.btn_cancel.configure(state="disabled")
        if summary.failed:
            self.btn_retry.configure(
                state="normal", text=f"Retry Failed ({len(summary.failed)})"
            )
        else:
            self.btn_retry.configure(state="disabled", text="Retry Failed (0)")
        self.lbl_run_badge.configure(
            text=(
                f"FINISHED ({summary.status.upper()})  •  "
                f"Done: {len(summary.succeeded)}  •  Skipped: {len(summary.skipped_done)}  •  "
                f"Pending: {len(summary.pending_list)}  •  Failed: {len(summary.failed)}"
            )
        )

    def _render_table(self) -> None:
        if not self.winfo_exists():
            return
        status_labels = {
            "completed": "DONE (GOOD)",
            "running": "EXPORTING",
            "retrying": "AUTO-RETRYING",
            "skipped_done": "SKIPPED (PREV DONE)",
            "pending": "PENDING (CAP)",
            "failed": "FAILED",
            "cancelled": "CANCELLED",
            "queued": "QUEUED",
        }
        self.tree.delete(*self.tree.get_children())
        for addr, rec in self._records.items():
            st = str(rec["status"])
            if self._filter != "all":
                if self._filter == "running" and st not in ("running", "retrying", "paused"):
                    continue
                elif self._filter != "running" and st != self._filter:
                    continue
            self.tree.insert(
                "",
                "end",
                iid=addr,
                values=(
                    addr,
                    status_labels.get(st, st.upper()),
                    rec["items"],
                    rec["size"],
                    rec["speed"],
                    rec["detail"],
                ),
                tags=(st if st in status_labels else "queued",),
            )

    def _on_select_row(self, _event: tk.Event) -> None:
        sel = self.tree.selection()
        if not sel:
            return
        addr = sel[0]
        rec = self._records.get(addr)
        if rec:
            self.lbl_selected_detail.configure(
                text=f"{addr} [{str(rec['status']).upper()}]: {rec['detail']}"
            )


class KPICard(ctk.CTkFrame):
    """Compact metric card for the top workspace dashboard."""

    def __init__(self, master: ctk.CTkBaseClass, title: str, accent: str) -> None:
        super().__init__(master, corner_radius=8, border_width=1, border_color=("gray82", "gray28"))
        self.lbl_title = ctk.CTkLabel(
            self,
            text=title.upper(),
            font=ctk.CTkFont(size=10, weight="bold"),
            text_color=("gray45", "gray65"),
        )
        self.lbl_title.pack(anchor="w", padx=12, pady=(6, 0))

        self.lbl_val = ctk.CTkLabel(
            self,
            text="0",
            font=ctk.CTkFont(size=18, weight="bold"),
            text_color=accent,
        )
        self.lbl_val.pack(anchor="w", padx=12, pady=(0, 6))

    def set_value(self, text: str) -> None:
        self.lbl_val.configure(text=text)


class MainWindow(ctk.CTk):
    """Primary application window."""

    def __init__(self) -> None:
        super().__init__()
        ctk.set_appearance_mode("Light")
        ctk.set_default_color_theme("blue")

        self.title(f"{APP_NAME} v{APP_VERSION}")
        self.geometry("1320x860")
        self.minsize(1080, 720)

        ico = resource_path("assets/app_icon.ico")
        if ico.exists():
            try:
                self.iconbitmap(str(ico))
            except Exception:
                pass

        # Core services
        self.settings = AppSettings.load()
        self.state_store = StateStore()
        self.auth = AuthManager(
            tenant_id=self.settings.tenant_id,
            client_id=self.settings.client_id,
            request_extended_scopes=self.settings.request_extended_graph_scopes,
            on_sign_in_expired=self._on_sign_in_expired_from_worker,
        )
        self.graph_client = GraphClient(
            auth=self.auth,
            state_store=self.state_store,
            page_size=self.settings.page_size,
            max_retries=self.settings.retry_count,
        )
        self.outlook_exporter = OutlookPSTExporter(
            state_store=self.state_store,
            max_retries=self.settings.retry_count,
        )
        self.job_engine: Optional[JobEngine] = None

        # UI state
        self._ui_queue: queue.Queue = queue.Queue()
        self._all_mailboxes: list[MailboxInfo] = []
        self._filtered_mailboxes: list[MailboxInfo] = []
        self._selected_addresses: set[str] = set()
        self._failed_mailboxes: list[MailboxInfo] = []
        self._error_records: list[tuple[str, str]] = []
        self._mb_progress_rows: dict[str, MailboxProgressRow] = {}
        self._last_summary: Optional[RunSummary] = None
        self._current_run_log: str = ""
        self._outlook_available: Optional[bool] = None
        self._outlook_status_msg: str = "Checking Classic Outlook availability..."
        self._outlook_only_mode: bool = False
        self._outlook_operator: Optional[tuple[str, str]] = None
        self._outlook_connect_token: int = 0
        self._outlook_connect_started: float = 0.0
        self._mb_load_token: int = 0
        self._mb_load_started: float = 0.0
        self._exo_loading: bool = False
        self._prompted_exo_fallback: bool = False
        self._focus_mode_active: bool = False  # Set to True when operator loads a focused Target CSV list
        self._status_filter: str = "all"  # all, pending, done, failed
        self._progress_win: Optional[LiveProgressWindow] = None

        # Variables
        self.var_search = tk.StringVar()
        self.var_mode = tk.StringVar(value=MODE_FULL)
        self.var_engine = tk.StringVar(value=self.settings.default_engine)
        self.var_batch_cap_gb = tk.StringVar(value=f"{self.settings.batch_limit_gb:g}")
        self.var_retry_mode = tk.StringVar(value=self.settings.retry_mode)
        # Always default ON at startup so already-backed-up accounts are never accidentally re-downloaded
        self.var_skip_done = tk.BooleanVar(value=True)
        self.var_open_monitor = tk.BooleanVar(value=self.settings.open_progress_window)
        # Wave Pipeline defaults: delegate 10 -> download 10 lowest-to-highest -> no artificial pause
        self.var_auto_delegate = tk.BooleanVar(value=self.settings.auto_delegate_batches)
        self.var_delegate_batch_size = tk.StringVar(value=str(self.settings.delegate_batch_size))
        self.var_checkpoint_accounts = tk.StringVar(value="0")
        # Always default ON at startup for maximum speed & stability (even if upgrading from an older config.json):
        # Revoke completed batches to stay under Outlook's 32-store limit + Turbo CopyTo for 10x speed.
        self.var_revoke_after_batch = tk.BooleanVar(value=True)
        self.var_turbo_copy = tk.BooleanVar(value=True)
        # Anti-shutdown / Modern Standby lock ALWAYS ON at startup; Google Drive upload OFF by default for max speed
        self.var_keep_awake = tk.BooleanVar(value=True)
        self.var_gdrive_enabled = tk.BooleanVar(value=False)
        self.var_gdrive_folder = tk.StringVar(value=self.settings.gdrive_folder_url or DEFAULT_GDRIVE_FOLDER_URL)
        self.var_gdrive_delete_local = tk.BooleanVar(value=self.settings.gdrive_delete_local_after_upload)
        self.var_email_enabled = tk.BooleanVar(value=self.settings.status_email_enabled)
        self.var_email_to = tk.StringVar(value=self.settings.status_email_to or DEFAULT_STATUS_EMAIL_TO)
        self.var_email_interval = tk.StringVar(value=str(self.settings.status_email_interval_minutes or DEFAULT_STATUS_EMAIL_INTERVAL_MINUTES))

        self._server_guard = ServerKeepAwakeGuard(
            on_log=lambda m: self._ui_queue.put(("log", m))
        )
        self._resource_manager = ResourceManager(
            boost_enabled=self.settings.resource_boost_enabled,
            gdrive_bwlimit_during_export=self.settings.gdrive_bwlimit_during_export,
            outlook_recycle_ram_mb=max(2800.0, float(self.settings.outlook_recycle_ram_mb)),
            min_free_disk_gb=self.settings.min_free_disk_gb,
            high_power_mode=self.settings.high_power_mode,
            on_log=lambda m: self._ui_queue.put(("log", m)),
        )
        self._server_notes: list[str] = []
        self._upload_queue: Optional[GoogleDriveUploadQueue] = None
        self._hourly_reporter: Optional[HourlyStatusReporter] = None
        self._run_started_mono: float = 0.0
        self._active_checkpoint: Optional[CheckpointInfo] = None
        # Default destination OUTSIDE OneDrive (Outlook refuses/corrupts PSTs inside OneDrive folders)
        default_dest = self.settings.last_destination or r"C:\MailboxBackups"
        self.var_destination = tk.StringVar(value=default_dest)
        today = datetime.now().date()
        self.var_date_from = tk.StringVar(value=(today - timedelta(days=30)).isoformat())
        self.var_date_to = tk.StringVar(value=today.isoformat())

        self._build_menubar()
        self._build_header_bar()
        self._build_outlook_banner()

        self.body_container = ctk.CTkFrame(self, fg_color="transparent")
        self.body_container.pack(fill="both", expand=True, padx=14, pady=(6, 12))

        self._build_login_view()
        self._build_workspace_view()

        # Start UI queue pump and async checks
        self.after(80, self._drain_ui_queue)
        self._check_outlook_async()
        self._check_gdrive_status_async()
        self._try_restore_session_async()

        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ------------------------------------------------------------------
    # Menu & Header
    # ------------------------------------------------------------------
    def _build_menubar(self) -> None:
        menubar = tk.Menu(self)

        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(
            label="Grant / Audit Full Access Delegation...", command=self._open_delegation_dialog
        )
        file_menu.add_command(
            label="Export Done / Pending Account Inventory...", command=self._export_inventory_report
        )
        file_menu.add_command(
            label="Mark Done from Another / Archive Folder...", command=self._scan_archive_folder_clicked
        )
        file_menu.add_command(
            label="Reset All Accounts to Pending (New Cycle)...", command=self._reset_done_statuses
        )
        file_menu.add_separator()
        file_menu.add_command(label="Settings...", command=self._open_settings)
        file_menu.add_command(label="Import Mailbox List (CSV / TXT)...", command=self._import_mailbox_list)
        file_menu.add_command(label="Open Local Data Folder", command=lambda: _open_in_explorer(str(get_app_data_dir())))
        file_menu.add_command(label="Open Logs Folder", command=lambda: _open_in_explorer(str(get_logs_dir())))
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self._on_close)
        menubar.add_cascade(label="File", menu=file_menu)

        help_menu = tk.Menu(menubar, tearoff=0)
        help_menu.add_command(label="User Guide", command=lambda: HelpGuideDialog(self))
        help_menu.add_separator()
        help_menu.add_command(label="About", command=self._show_about)
        menubar.add_cascade(label="Help", menu=help_menu)

        self.configure(menu=menubar)

    def _build_header_bar(self) -> None:
        header = ctk.CTkFrame(self, corner_radius=0, height=56, fg_color=NAVY_HEADER)
        header.pack(fill="x", side="top")
        header.pack_propagate(False)

        left = ctk.CTkFrame(header, fg_color="transparent")
        left.pack(side="left", padx=(14, 8))
        ctk.CTkLabel(
            left,
            text=APP_NAME,
            font=ctk.CTkFont(size=16, weight="bold"),
            text_color="white",
        ).pack(side="left")
        ctk.CTkLabel(
            left,
            text=f"  v{APP_VERSION}",
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color="#93c5fd",
        ).pack(side="left", padx=(4, 0))

        right = ctk.CTkFrame(header, fg_color="transparent")
        right.pack(side="right", padx=(6, 14))

        self.lbl_auth_status = ctk.CTkLabel(
            right,
            text="Not signed in",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="#e2e8f0",
        )
        self.lbl_auth_status.pack(side="left", padx=(0, 8))

        self.btn_header_signout = ctk.CTkButton(
            right,
            text="Switch",
            width=66,
            height=28,
            fg_color="#334155",
            hover_color="#475569",
            font=ctk.CTkFont(size=11),
            command=self._sign_out,
        )
        self.btn_header_selftest = ctk.CTkButton(
            right,
            text="Test PST",
            width=82,
            height=28,
            fg_color=SUCCESS_GREEN,
            hover_color=SUCCESS_GREEN_HOVER,
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._run_pst_self_test,
        )
        self.btn_header_delegation = ctk.CTkButton(
            right,
            text="Delegation",
            width=90,
            height=28,
            fg_color=TEAL_ACCENT,
            hover_color=TEAL_ACCENT_HOVER,
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._open_delegation_dialog,
        )
        self.btn_header_inventory = ctk.CTkButton(
            right,
            text="Export CSV",
            width=88,
            height=28,
            fg_color="#334155",
            hover_color="#475569",
            font=ctk.CTkFont(size=11),
            command=self._export_inventory_report,
        )
        self.btn_header_settings = ctk.CTkButton(
            right,
            text="Settings",
            width=66,
            height=28,
            fg_color="#334155",
            hover_color="#475569",
            font=ctk.CTkFont(size=11),
            command=self._open_settings,
        )
        self.btn_header_help = ctk.CTkButton(
            right,
            text="Help",
            width=50,
            height=28,
            fg_color="#334155",
            hover_color="#475569",
            font=ctk.CTkFont(size=11),
            command=lambda: HelpGuideDialog(self),
        )
        self.btn_header_help.pack(side="right", padx=(4, 0))
        self.btn_header_settings.pack(side="right", padx=(4, 0))
        self.btn_header_inventory.pack(side="right", padx=(4, 0))
        self.btn_header_delegation.pack(side="right", padx=(4, 0))
        self.btn_header_selftest.pack(side="right", padx=(4, 0))

    def _build_outlook_banner(self) -> None:
        self.outlook_banner = ctk.CTkFrame(
            self, fg_color=("#fef3c7", "#4a3800"), corner_radius=6
        )
        self.lbl_outlook_banner = ctk.CTkLabel(
            self.outlook_banner,
            text="",
            text_color=("#78350f", "#ffe58f"),
            font=ctk.CTkFont(size=12),
            justify="left",
            wraplength=960,
        )
        self.lbl_outlook_banner.pack(side="left", padx=12, pady=8, fill="x", expand=True)

        self.btn_switch_to_eml = ctk.CTkButton(
            self.outlook_banner,
            text="Use Graph .eml Fallback",
            width=170,
            height=28,
            command=self._switch_to_graph_fallback,
        )
        self.btn_switch_to_eml.pack(side="right", padx=12, pady=8)

    # ------------------------------------------------------------------
    # Login View
    # ------------------------------------------------------------------
    def _build_login_view(self) -> None:
        self.login_frame = ctk.CTkFrame(self.body_container, fg_color="transparent")

        card = ctk.CTkFrame(
            self.login_frame, width=580, corner_radius=14, border_width=1, border_color=("gray80", "gray30")
        )
        card.place(relx=0.5, rely=0.47, anchor="center")

        inner = ctk.CTkFrame(card, fg_color="transparent")
        inner.pack(padx=36, pady=30)

        ctk.CTkLabel(
            inner,
            text="Connect to Microsoft 365 Mailboxes",
            font=ctk.CTkFont(size=23, weight="bold"),
        ).pack(anchor="w")

        ctk.CTkLabel(
            inner,
            text=(
                "Choose Classic Outlook Profile (recommended — zero Microsoft Graph consent needed)\n"
                "or Microsoft 365 browser sign-in (passkey / MFA). Passwords are NEVER asked for or stored."
            ),
            font=ctk.CTkFont(size=12),
            justify="left",
            text_color=("gray35", "gray65"),
        ).pack(anchor="w", pady=(8, 16))

        op_disp = self.settings.operator_email or "Auto-detect from Classic Outlook"
        self.lbl_login_tenant = ctk.CTkLabel(
            inner,
            text=f"Tenant: {self.settings.tenant_id}   •   Operator: {op_disp}",
            font=ctk.CTkFont(size=12, weight="bold"),
        )
        self.lbl_login_tenant.pack(anchor="w", pady=(0, 14))

        # Primary recommended button for operators without Graph admin consent
        self.btn_outlook_only = ctk.CTkButton(
            inner,
            text="Use Signed-In Classic Outlook Profile (No Graph Permissions Needed)",
            height=44,
            width=500,
            fg_color=SUCCESS_GREEN,
            hover_color=SUCCESS_GREEN_HOVER,
            font=ctk.CTkFont(size=13, weight="bold"),
            command=self._use_outlook_profile_clicked,
        )
        self.btn_outlook_only.pack(pady=(0, 10))

        self.btn_signin = ctk.CTkButton(
            inner,
            text="Sign in with Microsoft 365 Graph (Browser / Passkey / MFA)",
            height=40,
            width=500,
            fg_color=PRIMARY_BLUE,
            hover_color=PRIMARY_BLUE_HOVER,
            font=ctk.CTkFont(size=12, weight="bold"),
            command=self._sign_in_clicked,
        )
        self.btn_signin.pack(pady=(0, 10))

        self.lbl_login_status = ctk.CTkLabel(
            inner,
            text=(
                "Tip: Click the green button to use your open Classic Outlook profile + Exchange Full Access "
                "delegation immediately. Need to grant delegation across your tenant? Use 'Delegation' in the top bar."
            ),
            font=ctk.CTkFont(size=11),
            text_color=("gray40", "gray60"),
            wraplength=500,
            justify="left",
        )
        self.lbl_login_status.pack(anchor="w", pady=(2, 14))

        bottom_links = ctk.CTkFrame(inner, fg_color="transparent")
        bottom_links.pack(fill="x")
        ctk.CTkButton(
            bottom_links,
            text="Launch Classic Outlook",
            fg_color="#475569",
            hover_color="#334155",
            width=164,
            height=32,
            command=self._launch_classic_outlook_clicked,
        ).pack(side="left", padx=(0, 8))
        ctk.CTkButton(
            bottom_links,
            text="Test PST Setup",
            fg_color=TEAL_ACCENT,
            hover_color=TEAL_ACCENT_HOVER,
            width=136,
            height=32,
            command=self._run_pst_self_test,
        ).pack(side="left", padx=(0, 8))
        ctk.CTkButton(
            bottom_links,
            text="Configure Tenant / Client ID...",
            fg_color="transparent",
            border_width=1,
            text_color=("gray20", "gray85"),
            width=184,
            height=32,
            command=self._open_settings,
        ).pack(side="left")

    # ------------------------------------------------------------------
    # Main Workspace View (KPI Strip + 2-Column Responsive Layout)
    # ------------------------------------------------------------------
    def _build_workspace_view(self) -> None:
        self.workspace_frame = ctk.CTkFrame(self.body_container, fg_color="transparent")
        self.workspace_frame.grid_columnconfigure(0, weight=4, minsize=440)
        self.workspace_frame.grid_columnconfigure(1, weight=6, minsize=580)
        self.workspace_frame.grid_rowconfigure(1, weight=1)

        # ---- TOP KPI DASHBOARD STRIP ----
        kpi_bar = ctk.CTkFrame(self.workspace_frame, fg_color="transparent")
        kpi_bar.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 10))
        for col in range(5):
            kpi_bar.grid_columnconfigure(col, weight=1)

        self.kpi_total = KPICard(kpi_bar, "Total Mailboxes", NAVY_HEADER)
        self.kpi_done = KPICard(kpi_bar, "Done (Backed Up)", SUCCESS_GREEN)
        self.kpi_pending = KPICard(kpi_bar, "Pending", WARN_AMBER)
        self.kpi_failed = KPICard(kpi_bar, "Failed", DANGER_RED)
        self.kpi_quota = KPICard(kpi_bar, "Batch Downloaded / Cap", TEAL_ACCENT)

        self.kpi_total.grid(row=0, column=0, sticky="ew", padx=(0, 8))
        self.kpi_done.grid(row=0, column=1, sticky="ew", padx=(0, 8))
        self.kpi_pending.grid(row=0, column=2, sticky="ew", padx=(0, 8))
        self.kpi_failed.grid(row=0, column=3, sticky="ew", padx=(0, 8))
        self.kpi_quota.grid(row=0, column=4, sticky="ew")

        # ---- LEFT: Mailbox list ----
        left_card = ctk.CTkFrame(
            self.workspace_frame, corner_radius=10, border_width=1, border_color=("gray82", "gray28")
        )
        left_card.grid(row=1, column=0, sticky="nsew", padx=(0, 10))
        left_card.grid_rowconfigure(4, weight=1)
        left_card.grid_columnconfigure(0, weight=1)

        title_row = ctk.CTkFrame(left_card, fg_color="transparent")
        title_row.grid(row=0, column=0, sticky="ew", padx=12, pady=(10, 6))
        ctk.CTkLabel(
            title_row,
            text="Tenant Mailboxes",
            font=ctk.CTkFont(size=15, weight="bold"),
        ).pack(side="left")
        self.lbl_selected_count = ctk.CTkLabel(
            title_row,
            text="Selected: 0 / 0",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color=PRIMARY_BLUE,
        )
        self.lbl_selected_count.pack(side="right")

        # Filter pills: All | Pending | Done | Failed
        filter_row = ctk.CTkFrame(left_card, fg_color="transparent")
        filter_row.grid(row=1, column=0, sticky="ew", padx=12, pady=(0, 6))
        self._filter_buttons: dict[str, ctk.CTkButton] = {}
        for f_key, f_lbl in (("all", "All"), ("pending", "Pending"), ("done", "Done"), ("failed", "Failed")):
            btn = ctk.CTkButton(
                filter_row,
                text=f_lbl,
                width=78,
                height=26,
                corner_radius=13,
                font=ctk.CTkFont(size=11, weight="bold"),
                command=lambda k=f_key: self._set_status_filter(k),
            )
            btn.pack(side="left", padx=(0, 6))
            self._filter_buttons[f_key] = btn
        self._update_filter_button_styles()

        search_row = ctk.CTkFrame(left_card, fg_color="transparent")
        search_row.grid(row=2, column=0, sticky="ew", padx=12, pady=(0, 6))
        self.entry_search = ctk.CTkEntry(
            search_row,
            textvariable=self.var_search,
            placeholder_text="Search by name or email address...",
        )
        self.entry_search.pack(side="left", fill="x", expand=True, padx=(0, 6))
        self.var_search.trace_add("write", lambda *_: self._apply_mailbox_filter())

        self.btn_load_exo = ctk.CTkButton(
            search_row,
            text="Load Exchange",
            width=106,
            fg_color=TEAL_ACCENT,
            hover_color=TEAL_ACCENT_HOVER,
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._load_mailboxes_from_exo_async,
        )
        self.btn_load_exo.pack(side="right", padx=(4, 0))

        self.btn_refresh_mb = ctk.CTkButton(
            search_row,
            text="Refresh",
            width=72,
            fg_color=PRIMARY_BLUE,
            hover_color=PRIMARY_BLUE_HOVER,
            font=ctk.CTkFont(size=11),
            command=self._load_mailboxes_async,
        )
        self.btn_refresh_mb.pack(side="right")

        sel_row = ctk.CTkFrame(left_card, fg_color="transparent")
        sel_row.grid(row=3, column=0, sticky="ew", padx=12, pady=(0, 6))
        ctk.CTkButton(
            sel_row,
            text="Target CSV",
            width=82,
            height=28,
            fg_color=WARN_AMBER,
            hover_color="#92400e",
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._load_target_csv_focused,
        ).pack(side="left", padx=(0, 4))
        ctk.CTkButton(
            sel_row,
            text="Select Pending",
            width=108,
            height=28,
            fg_color=SUCCESS_GREEN,
            hover_color=SUCCESS_GREEN_HOVER,
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._select_pending,
        ).pack(side="left", padx=(0, 4))
        ctk.CTkButton(
            sel_row,
            text="All",
            width=46,
            height=28,
            fg_color=PRIMARY_BLUE,
            hover_color=PRIMARY_BLUE_HOVER,
            command=self._select_all,
        ).pack(side="left", padx=(0, 4))
        ctk.CTkButton(
            sel_row, text="None", width=54, height=28, fg_color="gray45", command=self._select_none
        ).pack(side="left", padx=(0, 4))
        ctk.CTkButton(
            sel_row, text="Invert", width=56, height=28, fg_color="gray45", command=self._invert_selection
        ).pack(side="left", padx=(0, 4))
        ctk.CTkButton(
            sel_row,
            text="Import CSV",
            width=82,
            height=28,
            fg_color="gray40",
            command=self._import_mailbox_list,
        ).pack(side="right")

        # Fast Treeview with checkbox column & color-coded status tags
        tree_wrap = ctk.CTkFrame(left_card, fg_color="transparent")
        tree_wrap.grid(row=4, column=0, sticky="nsew", padx=12, pady=(0, 10))
        tree_wrap.grid_rowconfigure(0, weight=1)
        tree_wrap.grid_columnconfigure(0, weight=1)

        style = ttk.Style()
        style.configure("Mailbox.Treeview", rowheight=27, font=("Segoe UI", 9))
        style.configure("Mailbox.Treeview.Heading", font=("Segoe UI", 9, "bold"))

        self.mb_tree = ttk.Treeview(
            tree_wrap,
            columns=("sel", "name", "address", "status"),
            show="headings",
            selectmode="none",
            style="Mailbox.Treeview",
        )
        self.mb_tree.heading("sel", text="✓")
        self.mb_tree.heading("name", text="Name")
        self.mb_tree.heading("address", text="Email Address")
        self.mb_tree.heading("status", text="Backup Status")

        self.mb_tree.column("sel", width=34, minwidth=30, stretch=False, anchor="center")
        self.mb_tree.column("name", width=130, minwidth=90, anchor="w")
        self.mb_tree.column("address", width=170, minwidth=120, anchor="w")
        self.mb_tree.column("status", width=175, minwidth=120, anchor="w")

        self.mb_tree.tag_configure("done", foreground="#166534")
        self.mb_tree.tag_configure("pending", foreground="#334155")
        self.mb_tree.tag_configure("failed", foreground="#b91c1c")

        vsb = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.mb_tree.yview)
        self.mb_tree.configure(yscrollcommand=vsb.set)
        self.mb_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        self.mb_tree.bind("<Button-1>", self._on_mailbox_row_click)

        # ---- RIGHT: Options + Dual Progress + Logs/Errors/Checkpoint ----
        right_col = ctk.CTkFrame(self.workspace_frame, fg_color="transparent")
        right_col.grid(row=1, column=1, sticky="nsew")
        right_col.grid_columnconfigure(0, weight=1)
        right_col.grid_rowconfigure(1, weight=1)
        right_col.grid_rowconfigure(2, weight=1)

        # 1. Export options card
        opt_card = ctk.CTkFrame(
            right_col, corner_radius=10, border_width=1, border_color=("gray82", "gray28")
        )
        opt_card.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        opt_card.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            opt_card,
            text="Export Options & Batch Stop Limit",
            font=ctk.CTkFont(size=15, weight="bold"),
        ).grid(row=0, column=0, columnspan=3, sticky="w", padx=12, pady=(10, 6))

        # Mode row
        ctk.CTkLabel(opt_card, text="Mode:", font=ctk.CTkFont(weight="bold")).grid(
            row=1, column=0, sticky="w", padx=12, pady=3
        )
        mode_bar = ctk.CTkFrame(opt_card, fg_color="transparent")
        mode_bar.grid(row=1, column=1, columnspan=2, sticky="w", padx=6, pady=3)
        for m_val, m_lbl in (
            (MODE_FULL, "Full"),
            (MODE_RECENT, "Recent (date range)"),
            (MODE_INCREMENTAL, "Incremental"),
        ):
            ctk.CTkRadioButton(
                mode_bar,
                text=m_lbl,
                variable=self.var_mode,
                value=m_val,
                command=self._refresh_option_callouts,
            ).pack(side="left", padx=(0, 14))

        # Recent date-range picker (hidden unless Recent mode selected)
        self.recent_frame = ctk.CTkFrame(opt_card, fg_color="transparent")
        ctk.CTkLabel(self.recent_frame, text="Presets:").pack(side="left", padx=(0, 6))
        ctk.CTkButton(
            self.recent_frame, text="7d", width=44, height=26, command=lambda: self._set_recent_preset(7)
        ).pack(side="left", padx=2)
        ctk.CTkButton(
            self.recent_frame, text="30d", width=48, height=26, command=lambda: self._set_recent_preset(30)
        ).pack(side="left", padx=2)
        ctk.CTkButton(
            self.recent_frame, text="90d", width=48, height=26, command=lambda: self._set_recent_preset(90)
        ).pack(side="left", padx=(2, 10))
        ctk.CTkLabel(self.recent_frame, text="From:").pack(side="left", padx=(0, 4))
        ctk.CTkEntry(self.recent_frame, textvariable=self.var_date_from, width=96, height=26).pack(
            side="left", padx=(0, 8)
        )
        ctk.CTkLabel(self.recent_frame, text="To:").pack(side="left", padx=(0, 4))
        ctk.CTkEntry(self.recent_frame, textvariable=self.var_date_to, width=96, height=26).pack(side="left")

        # Engine selector
        ctk.CTkLabel(opt_card, text="Engine:", font=ctk.CTkFont(weight="bold")).grid(
            row=3, column=0, sticky="w", padx=12, pady=3
        )
        engine_bar = ctk.CTkFrame(opt_card, fg_color="transparent")
        engine_bar.grid(row=3, column=1, columnspan=2, sticky="w", padx=6, pady=3)
        ctk.CTkRadioButton(
            engine_bar,
            text=ENGINE_LABELS[ENGINE_OUTLOOK_PST],
            variable=self.var_engine,
            value=ENGINE_OUTLOOK_PST,
            command=self._refresh_option_callouts,
        ).pack(side="left", padx=(0, 14))
        ctk.CTkRadioButton(
            engine_bar,
            text=ENGINE_LABELS[ENGINE_GRAPH_EML],
            variable=self.var_engine,
            value=ENGINE_GRAPH_EML,
            command=self._refresh_option_callouts,
        ).pack(side="left", padx=(0, 14))
        ctk.CTkCheckBox(
            engine_bar,
            text="Turbo CopyTo (10x faster; needs Trust Center)",
            variable=self.var_turbo_copy,
            command=self._refresh_option_callouts,
        ).pack(side="left")

        # Batch stop limit (600 GB default)
        ctk.CTkLabel(opt_card, text="Stop after (GB):", font=ctk.CTkFont(weight="bold")).grid(
            row=4, column=0, sticky="w", padx=12, pady=3
        )
        cap_bar = ctk.CTkFrame(opt_card, fg_color="transparent")
        cap_bar.grid(row=4, column=1, columnspan=2, sticky="w", padx=6, pady=3)
        ctk.CTkEntry(cap_bar, textvariable=self.var_batch_cap_gb, width=74, height=28).pack(
            side="left", padx=(0, 6)
        )
        self.var_batch_cap_gb.trace_add("write", lambda *_: self._refresh_kpi_cards())
        for preset_val, preset_lbl in (("100", "100 GB"), ("300", "300 GB"), ("600", "600 GB"), ("0", "Unlimited")):
            ctk.CTkButton(
                cap_bar,
                text=preset_lbl,
                width=68,
                height=24,
                fg_color="gray45" if preset_val != "600" else TEAL_ACCENT,
                hover_color="gray35" if preset_val != "600" else TEAL_ACCENT_HOVER,
                font=ctk.CTkFont(size=11),
                command=lambda v=preset_val: self.var_batch_cap_gb.set(v),
            ).pack(side="left", padx=2)
        ctk.CTkLabel(
            cap_bar,
            text="(stops cleanly & logs Done/Pending so you can clear space)",
            font=ctk.CTkFont(size=11),
            text_color="gray45",
        ).pack(side="left", padx=(6, 0))

        # Retry mode & Skip already-done (previous versions) row
        ctk.CTkLabel(opt_card, text="On Failure / Done:", font=ctk.CTkFont(weight="bold")).grid(
            row=5, column=0, sticky="w", padx=12, pady=3
        )
        policy_bar = ctk.CTkFrame(opt_card, fg_color="transparent")
        policy_bar.grid(row=5, column=1, columnspan=2, sticky="w", padx=6, pady=3)
        ctk.CTkRadioButton(
            policy_bar,
            text=f"Auto retry ({self.settings.auto_retry_passes} passes)",
            variable=self.var_retry_mode,
            value=RETRY_MODE_AUTO,
        ).pack(side="left", padx=(0, 12))
        ctk.CTkRadioButton(
            policy_bar,
            text="Manual retry",
            variable=self.var_retry_mode,
            value=RETRY_MODE_MANUAL,
        ).pack(side="left", padx=(0, 16))
        ctk.CTkCheckBox(
            policy_bar,
            text="Skip accounts already DONE (incl. previous version / cut files)",
            variable=self.var_skip_done,
        ).pack(side="left")

        # v2.0 Wave Pipeline row: Delegate 10 at a time -> download those 10 -> pause every 100 accounts
        ctk.CTkLabel(opt_card, text="Wave Pipeline:", font=ctk.CTkFont(weight="bold")).grid(
            row=6, column=0, sticky="w", padx=12, pady=3
        )
        wave_bar = ctk.CTkFrame(opt_card, fg_color="transparent")
        wave_bar.grid(row=6, column=1, columnspan=2, sticky="w", padx=6, pady=3)
        ctk.CTkCheckBox(
            wave_bar,
            text="Auto-delegate batch:",
            variable=self.var_auto_delegate,
            width=152,
        ).pack(side="left", padx=(0, 4))
        ctk.CTkEntry(wave_bar, textvariable=self.var_delegate_batch_size, width=42, height=26).pack(
            side="left", padx=(0, 10)
        )
        ctk.CTkLabel(wave_bar, text="Pause every:", font=ctk.CTkFont(weight="bold")).pack(side="left", padx=(0, 4))
        ctk.CTkEntry(wave_bar, textvariable=self.var_checkpoint_accounts, width=50, height=26).pack(
            side="left", padx=(0, 4)
        )
        ctk.CTkLabel(wave_bar, text="accts", font=ctk.CTkFont(size=11), text_color="gray45").pack(
            side="left", padx=(0, 10)
        )
        ctk.CTkCheckBox(
            wave_bar,
            text="Revoke after",
            variable=self.var_revoke_after_batch,
            width=104,
        ).pack(side="left")

        # v2.2 Google Drive Auto-Upload + Verified Local Delete row
        ctk.CTkLabel(opt_card, text="Google Drive:", font=ctk.CTkFont(weight="bold")).grid(
            row=7, column=0, sticky="w", padx=12, pady=3
        )
        gd_bar = ctk.CTkFrame(opt_card, fg_color="transparent")
        gd_bar.grid(row=7, column=1, columnspan=2, sticky="ew", padx=6, pady=3)
        ctk.CTkCheckBox(
            gd_bar,
            text="Upload 100% PST",
            variable=self.var_gdrive_enabled,
            width=126,
        ).pack(side="left", padx=(0, 6))
        ctk.CTkCheckBox(
            gd_bar,
            text="Delete local after verify",
            variable=self.var_gdrive_delete_local,
            width=154,
        ).pack(side="left", padx=(0, 6))
        ctk.CTkEntry(
            gd_bar,
            textvariable=self.var_gdrive_folder,
            height=26,
            placeholder_text="Google Drive folder URL or ID",
        ).pack(side="left", fill="x", expand=True, padx=(0, 6))
        self.btn_sync_gdrive_online = ctk.CTkButton(
            gd_bar,
            text="Sync Online",
            width=84,
            height=26,
            fg_color=SUCCESS_GREEN,
            hover_color=SUCCESS_GREEN_HOVER,
            font=ctk.CTkFont(size=11, weight="bold"),
            command=lambda: self._sync_online_gdrive_records_clicked(interactive=True),
        )
        self.btn_sync_gdrive_online.pack(side="right", padx=(4, 0))
        self.btn_upload_existing = ctk.CTkButton(
            gd_bar,
            text="Upload Now",
            width=82,
            height=26,
            fg_color=PRIMARY_BLUE,
            hover_color=PRIMARY_BLUE_HOVER,
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._upload_existing_psts_clicked,
        )
        self.btn_upload_existing.pack(side="right", padx=(4, 0))
        self.btn_connect_gdrive = ctk.CTkButton(
            gd_bar,
            text="Connect GDrive",
            width=104,
            height=26,
            fg_color=TEAL_ACCENT,
            hover_color=TEAL_ACCENT_HOVER,
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._connect_gdrive_clicked,
        )
        self.btn_connect_gdrive.pack(side="right")

        # v2.2 Hourly Outlook Status Email + Keep Server Awake row
        ctk.CTkLabel(opt_card, text="Server & Email:", font=ctk.CTkFont(weight="bold")).grid(
            row=8, column=0, sticky="w", padx=12, pady=3
        )
        srv_bar = ctk.CTkFrame(opt_card, fg_color="transparent")
        srv_bar.grid(row=8, column=1, columnspan=2, sticky="ew", padx=6, pady=3)
        ctk.CTkCheckBox(
            srv_bar,
            text="Email every",
            variable=self.var_email_enabled,
            width=92,
        ).pack(side="left", padx=(0, 4))
        ctk.CTkEntry(srv_bar, textvariable=self.var_email_interval, width=40, height=26).pack(
            side="left", padx=(0, 4)
        )
        ctk.CTkLabel(srv_bar, text="min to:", font=ctk.CTkFont(size=11)).pack(side="left", padx=(0, 4))
        ctk.CTkEntry(
            srv_bar,
            textvariable=self.var_email_to,
            width=165,
            height=26,
            placeholder_text="alerts@yourdomain.com",
        ).pack(
            side="left", padx=(0, 6)
        )
        self.btn_test_email = ctk.CTkButton(
            srv_bar,
            text="Test Email",
            width=74,
            height=26,
            fg_color="gray40",
            hover_color="gray30",
            font=ctk.CTkFont(size=11),
            command=self._send_test_status_email_clicked,
        )
        self.btn_test_email.pack(side="left", padx=(0, 10))
        ctk.CTkCheckBox(
            srv_bar,
            text="Keep Server Awake (block idle/restart)",
            variable=self.var_keep_awake,
        ).pack(side="left")

        # Honest mode/engine callout note
        self.lbl_mode_note = ctk.CTkLabel(
            opt_card,
            text="",
            font=ctk.CTkFont(size=11),
            text_color=PRIMARY_BLUE,
            wraplength=700,
            justify="left",
        )
        self.lbl_mode_note.grid(row=9, column=0, columnspan=3, sticky="w", padx=12, pady=(2, 3))

        # Destination folder picker + Scan Folder + free space display
        ctk.CTkLabel(opt_card, text="Destination:", font=ctk.CTkFont(weight="bold")).grid(
            row=10, column=0, sticky="w", padx=12, pady=3
        )
        dest_row = ctk.CTkFrame(opt_card, fg_color="transparent")
        dest_row.grid(row=10, column=1, columnspan=2, sticky="ew", padx=6, pady=3)
        self.entry_dest = ctk.CTkEntry(dest_row, textvariable=self.var_destination)
        self.entry_dest.pack(side="left", fill="x", expand=True, padx=(0, 6))
        self.var_destination.trace_add("write", lambda *_: self._update_free_space_label())
        self.btn_sanitize_dest = ctk.CTkButton(
            dest_row,
            text="Sanitize",
            width=74,
            fg_color=WARN_AMBER,
            hover_color="#92400e",
            font=ctk.CTkFont(size=11, weight="bold"),
            command=self._sanitize_workspace_clicked,
        )
        self.btn_sanitize_dest.pack(side="right", padx=(4, 0))
        ctk.CTkButton(
            dest_row,
            text="Scan Archive...",
            width=98,
            fg_color="gray40",
            hover_color="gray30",
            font=ctk.CTkFont(size=11),
            command=self._scan_archive_folder_clicked,
        ).pack(side="right", padx=(4, 0))
        ctk.CTkButton(
            dest_row,
            text="Scan Folder",
            width=84,
            fg_color=TEAL_ACCENT,
            hover_color=TEAL_ACCENT_HOVER,
            font=ctk.CTkFont(size=11),
            command=self._scan_destination_clicked,
        ).pack(side="right", padx=(4, 0))
        ctk.CTkButton(
            dest_row,
            text="Browse...",
            width=76,
            fg_color=PRIMARY_BLUE,
            hover_color=PRIMARY_BLUE_HOVER,
            font=ctk.CTkFont(size=11),
            command=self._browse_destination,
        ).pack(side="right")

        space_row = ctk.CTkFrame(opt_card, fg_color="transparent")
        space_row.grid(row=11, column=1, columnspan=2, sticky="ew", padx=8, pady=(0, 5))
        self.lbl_free_space = ctk.CTkLabel(
            space_row, text="Free space: —", font=ctk.CTkFont(size=11, weight="bold"), text_color="gray45"
        )
        self.lbl_free_space.pack(side="left")
        self.lbl_gdrive_status = ctk.CTkLabel(
            space_row, text="", font=ctk.CTkFont(size=11, weight="bold"), text_color=TEAL_ACCENT
        )
        self.lbl_gdrive_status.pack(side="right")

        # Control buttons row
        ctrl_row = ctk.CTkFrame(opt_card, fg_color="transparent")
        ctrl_row.grid(row=12, column=0, columnspan=3, sticky="ew", padx=12, pady=(4, 10))

        self.btn_start = ctk.CTkButton(
            ctrl_row,
            text="Start Export",
            width=126,
            height=34,
            fg_color=SUCCESS_GREEN,
            hover_color=SUCCESS_GREEN_HOVER,
            font=ctk.CTkFont(weight="bold"),
            command=self._start_export_clicked,
        )
        self.btn_start.pack(side="left", padx=(0, 6))

        self.btn_pause = ctk.CTkButton(
            ctrl_row,
            text="Pause",
            width=82,
            height=34,
            fg_color="gray45",
            state="disabled",
            command=self._toggle_pause,
        )
        self.btn_pause.pack(side="left", padx=(0, 6))

        self.btn_cancel = ctk.CTkButton(
            ctrl_row,
            text="Cancel",
            width=82,
            height=34,
            fg_color=DANGER_RED,
            hover_color=DANGER_RED_HOVER,
            state="disabled",
            command=self._cancel_export,
        )
        self.btn_cancel.pack(side="left", padx=(0, 6))

        self.btn_continue_cp = ctk.CTkButton(
            ctrl_row,
            text="▶ Continue Next 100",
            width=155,
            height=34,
            fg_color=WARN_AMBER,
            hover_color="#b45309",
            font=ctk.CTkFont(weight="bold"),
            state="disabled",
            command=self._continue_checkpoint_clicked,
        )
        self.btn_continue_cp.pack(side="left", padx=(0, 6))

        self.btn_open_monitor = ctk.CTkButton(
            ctrl_row,
            text="Progress Monitor",
            width=132,
            height=34,
            fg_color=PRIMARY_BLUE,
            hover_color=PRIMARY_BLUE_HOVER,
            font=ctk.CTkFont(weight="bold"),
            command=self._open_progress_monitor,
        )
        self.btn_open_monitor.pack(side="left", padx=(0, 6))

        self.btn_open_dest = ctk.CTkButton(
            ctrl_row,
            text="Open Folder",
            width=96,
            height=34,
            fg_color="gray40",
            command=lambda: _open_in_explorer(self.var_destination.get().strip()),
        )
        self.btn_open_dest.pack(side="right", padx=(6, 0))

        self.btn_view_summary = ctk.CTkButton(
            ctrl_row,
            text="Last Summary",
            width=104,
            height=34,
            fg_color="gray40",
            state="disabled",
            command=self._open_last_summary,
        )
        self.btn_view_summary.pack(side="right")

        # 2. Progress card (Dual bars: Overall Mailboxes + 600 GB Cap + Per-mailbox cards)
        prog_card = ctk.CTkFrame(
            right_col, corner_radius=10, border_width=1, border_color=("gray82", "gray28")
        )
        prog_card.grid(row=1, column=0, sticky="nsew", pady=(0, 8))
        prog_card.grid_rowconfigure(4, weight=1)
        prog_card.grid_columnconfigure(0, weight=1)

        overall_top = ctk.CTkFrame(prog_card, fg_color="transparent")
        overall_top.grid(row=0, column=0, sticky="ew", padx=12, pady=(8, 2))
        ctk.CTkLabel(
            overall_top, text="Overall Mailboxes", font=ctk.CTkFont(size=12, weight="bold")
        ).pack(side="left")
        self.lbl_overall = ctk.CTkLabel(
            overall_top, text="Idle — click 'Select Pending' and 'Start Export'", font=ctk.CTkFont(size=12)
        )
        self.lbl_overall.pack(side="right")

        self.overall_bar = ctk.CTkProgressBar(prog_card, height=12, progress_color=PRIMARY_BLUE)
        self.overall_bar.grid(row=1, column=0, sticky="ew", padx=12, pady=(2, 6))
        self.overall_bar.set(0.0)

        quota_top = ctk.CTkFrame(prog_card, fg_color="transparent")
        quota_top.grid(row=2, column=0, sticky="ew", padx=12, pady=(0, 2))
        ctk.CTkLabel(
            quota_top, text="Batch Size Cap", font=ctk.CTkFont(size=12, weight="bold")
        ).pack(side="left")
        self.lbl_quota_bar = ctk.CTkLabel(
            quota_top, text=f"0 B / {self.settings.batch_limit_gb:g} GB", font=ctk.CTkFont(size=12)
        )
        self.lbl_quota_bar.pack(side="right")

        self.quota_bar = ctk.CTkProgressBar(prog_card, height=10, progress_color=TEAL_ACCENT)
        self.quota_bar.grid(row=3, column=0, sticky="ew", padx=12, pady=(2, 6))
        self.quota_bar.set(0.0)

        self.per_mb_scroll = ctk.CTkScrollableFrame(
            prog_card, label_text="Active / Recent Mailboxes", height=145
        )
        self.per_mb_scroll.grid(row=4, column=0, sticky="nsew", padx=12, pady=(0, 10))

        # 3. Tabs: Live Log | Errors | Done / Pending Checkpoint
        self.tabs = ctk.CTkTabview(right_col, height=205)
        self.tabs.grid(row=2, column=0, sticky="nsew")
        tab_log = self.tabs.add("Live Log")
        tab_err = self.tabs.add("Errors")
        tab_cp = self.tabs.add("Done / Pending")

        # Live Log tab toolbar + console
        log_bar = ctk.CTkFrame(tab_log, fg_color="transparent")
        log_bar.pack(fill="x", pady=(0, 4))
        self.lbl_log_file = ctk.CTkLabel(
            log_bar,
            text=f"Logs saved automatically in: {get_logs_dir()}",
            font=ctk.CTkFont(size=11),
            text_color="gray45",
        )
        self.lbl_log_file.pack(side="left")
        ctk.CTkButton(
            log_bar,
            text="Open Logs Folder",
            width=116,
            height=24,
            fg_color="gray45",
            font=ctk.CTkFont(size=11),
            command=lambda: _open_in_explorer(str(get_logs_dir())),
        ).pack(side="right", padx=(4, 0))
        self.btn_open_run_log = ctk.CTkButton(
            log_bar,
            text="Open Run Log",
            width=102,
            height=24,
            fg_color=PRIMARY_BLUE,
            hover_color=PRIMARY_BLUE_HOVER,
            font=ctk.CTkFont(size=11),
            state="disabled",
            command=lambda: _open_in_explorer(self._current_run_log),
        )
        self.btn_open_run_log.pack(side="right", padx=(4, 0))

        self.txt_log = ctk.CTkTextbox(
            tab_log,
            wrap="word",
            font=ctk.CTkFont(family="Consolas", size=11),
            fg_color=("#0f172a", "#0f172a"),
            text_color=("#e2e8f0", "#e2e8f0"),
        )
        self.txt_log.pack(fill="both", expand=True)
        self.txt_log.configure(state="disabled")

        # Errors tab
        err_top = ctk.CTkFrame(tab_err, fg_color="transparent")
        err_top.pack(fill="x", pady=(0, 6))
        self.lbl_err_summary = ctk.CTkLabel(
            err_top, text="No errors recorded.", font=ctk.CTkFont(size=12)
        )
        self.lbl_err_summary.pack(side="left")
        self.btn_retry_failed = ctk.CTkButton(
            err_top,
            text="Retry failed",
            width=116,
            height=28,
            fg_color=WARN_AMBER,
            state="disabled",
            command=self._retry_failed_clicked,
        )
        self.btn_retry_failed.pack(side="right")

        self.txt_errors = ctk.CTkTextbox(tab_err, wrap="word", font=ctk.CTkFont(size=11))
        self.txt_errors.pack(fill="both", expand=True)
        self.txt_errors.configure(state="disabled")

        # Done / Pending Checkpoint tab
        cp_top = ctk.CTkFrame(tab_cp, fg_color="transparent")
        cp_top.pack(fill="x", pady=(0, 6))
        self.lbl_cp_summary = ctk.CTkLabel(
            cp_top, text="Tracks all DONE vs PENDING accounts across restarts.", font=ctk.CTkFont(size=12)
        )
        self.lbl_cp_summary.pack(side="left")
        ctk.CTkButton(
            cp_top,
            text="Export Full Done/Pending CSV",
            width=185,
            height=26,
            fg_color=TEAL_ACCENT,
            hover_color=TEAL_ACCENT_HOVER,
            font=ctk.CTkFont(size=11),
            command=self._export_inventory_report,
        ).pack(side="right")

        self.txt_checkpoint = ctk.CTkTextbox(
            tab_cp, wrap="word", font=ctk.CTkFont(family="Consolas", size=11)
        )
        self.txt_checkpoint.pack(fill="both", expand=True)
        self.txt_checkpoint.configure(state="disabled")

        self._refresh_option_callouts()
        self._update_free_space_label()
        self._refresh_kpi_cards()

    # ------------------------------------------------------------------
    # View switching & startup checks
    # ------------------------------------------------------------------
    def _show_login_view(self) -> None:
        self.workspace_frame.pack_forget()
        self.login_frame.pack(fill="both", expand=True)
        self.lbl_auth_status.configure(text="Not signed in")
        self.btn_header_signout.pack_forget()
        self.lbl_login_tenant.configure(
            text=f"Tenant: {self.settings.tenant_id}   •   Operator: {self.settings.operator_email}"
        )

    def _show_workspace_view(self, acct: SignedInAccount) -> None:
        self._outlook_only_mode = False
        self._outlook_operator = None
        self.login_frame.pack_forget()
        self.workspace_frame.pack(fill="both", expand=True)
        self.lbl_auth_status.configure(text=f"Signed in: {acct.username}")
        self.btn_header_signout.configure(text="Sign out")
        self.btn_header_signout.pack(side="left", padx=(0, 6))

    def _show_workspace_outlook_only(self, display_name: str, smtp: str) -> None:
        self._outlook_only_mode = True
        self._outlook_operator = (display_name, smtp)
        self.var_engine.set(ENGINE_OUTLOOK_PST)
        self._refresh_option_callouts()
        self.login_frame.pack_forget()
        self.workspace_frame.pack(fill="both", expand=True)
        self.lbl_auth_status.configure(text=f"Outlook: {smtp}")
        self.btn_header_signout.configure(text="Switch")
        self.btn_header_signout.pack(side="left", padx=(0, 6))

    def _check_outlook_async(self) -> None:
        def _worker() -> None:
            ok, msg = check_outlook_availability()
            self._ui_queue.put(("outlook_status", (ok, msg)))

        threading.Thread(target=_worker, daemon=True).start()

    def _try_restore_session_async(self) -> None:
        self._show_login_view()

        def _worker() -> None:
            acct = self.auth.try_restore_session()
            self._ui_queue.put(("session_restored", acct))

        threading.Thread(target=_worker, daemon=True).start()

    def _switch_to_graph_fallback(self) -> None:
        self.var_engine.set(ENGINE_GRAPH_EML)
        self._refresh_option_callouts()
        self._append_log("Switched export engine to Engine B: Message files via Graph (.eml, NOT .pst).")

    # ------------------------------------------------------------------
    # Auth actions
    # ------------------------------------------------------------------
    def _sign_in_clicked(self) -> None:
        self.btn_signin.configure(state="disabled", text="Waiting for browser sign-in...")
        self.btn_outlook_only.configure(state="disabled")
        self.lbl_login_status.configure(
            text="A Microsoft sign-in tab has opened in your browser. Complete passkey / MFA there..."
        )

        def _worker() -> None:
            try:
                acct = self.auth.sign_in_interactive()
                self._ui_queue.put(("signin_ok", acct))
            except Exception as exc:
                self._ui_queue.put(("signin_err", str(exc)))

        threading.Thread(target=_worker, daemon=True).start()

    def _use_outlook_profile_clicked(self) -> None:
        self._outlook_connect_token += 1
        token = self._outlook_connect_token
        self._outlook_connect_started = datetime.now().timestamp()

        self.btn_outlook_only.configure(
            state="disabled", text="Connecting to Classic Outlook profile... (0s)"
        )
        self.btn_signin.configure(state="disabled")
        self.lbl_login_status.configure(
            text="Connecting to your open Classic Outlook window (zero Graph permissions required)..."
        )

        def _worker() -> None:
            try:
                display_name, smtp = self.outlook_exporter.get_operator_identity()
                self._ui_queue.put(("outlook_only_ok", (token, display_name, smtp)))
            except Exception as exc:
                self._ui_queue.put(("outlook_only_err", (token, str(exc))))

        threading.Thread(target=_worker, daemon=True).start()
        self.after(1000, lambda: self._tick_outlook_connect_watchdog(token))

    def _tick_outlook_connect_watchdog(self, token: int) -> None:
        if token != self._outlook_connect_token or self._outlook_only_mode:
            return
        elapsed = int(datetime.now().timestamp() - self._outlook_connect_started)
        if elapsed >= 25:
            # Invalidate stalled worker & unlock UI with actionable checklist
            self._outlook_connect_token += 1
            self.btn_signin.configure(
                state="normal",
                text="Sign in with Microsoft 365 Graph (Browser / Passkey / MFA)",
            )
            self.btn_outlook_only.configure(
                state="normal",
                text="Use Signed-In Classic Outlook Profile (No Graph Permissions Needed)",
            )
            msg = (
                "Classic Outlook did not respond within 25 seconds.\n\n"
                "Please check these 3 things and try again:\n"
                "1. Open Classic Outlook for Windows (NOT 'New Outlook') and make sure your Inbox is loaded.\n"
                "2. Check behind this window for any Outlook popup or 'Allow access' security dialog.\n"
                "3. Make sure NEITHER Outlook nor M365-PST-Downloader is running 'As Administrator' "
                "(both must run at the same normal user level)."
            )
            self.lbl_login_status.configure(text="Classic Outlook timed out after 25s. See checklist.")
            messagebox.showwarning("Classic Outlook Not Responding", msg)
            return

        self.btn_outlook_only.configure(
            text=f"Connecting to Classic Outlook profile... ({elapsed}s)"
        )
        if elapsed >= 6:
            self.lbl_login_status.configure(
                text=f"Waiting for Classic Outlook ({elapsed}s / 25s)... Check if Outlook has a popup or is still loading."
            )
        self.after(1000, lambda: self._tick_outlook_connect_watchdog(token))

    def _sign_out(self) -> None:
        if self.job_engine and self.job_engine.is_running:
            messagebox.showwarning(
                "Export Running",
                "Cancel or wait for the current export to finish before signing out.",
            )
            return
        self.auth.sign_out()
        self._outlook_only_mode = False
        self._outlook_operator = None
        self._all_mailboxes.clear()
        self._selected_addresses.clear()
        self._show_login_view()
        self.lbl_login_status.configure(
            text="Signed out. Cached DPAPI tokens have been removed from this PC."
        )

    def _on_sign_in_expired_from_worker(self) -> None:
        self._ui_queue.put(("signin_expired", None))

    # ------------------------------------------------------------------
    # Mailbox loading, filtering, selection, KPI & checkpoint updates
    # ------------------------------------------------------------------
    def _merge_and_cache_mailboxes(
        self, incoming: list[MailboxInfo], source: str = "directory"
    ) -> int:
        """Merge incoming mailboxes into self._all_mailboxes (preserving richer names) and cache in SQLite."""
        by_addr: dict[str, MailboxInfo] = {m.address.lower(): m for m in self._all_mailboxes}
        for mb in incoming:
            addr = (mb.address or "").strip()
            if not addr or "@" not in addr:
                continue
            key = addr.lower()
            dn = (mb.display_name or "").strip() or addr
            if key in by_addr:
                existing = by_addr[key]
                if existing.display_name.lower() == key and dn.lower() != key:
                    existing.display_name = dn
            else:
                by_addr[key] = MailboxInfo(address=addr, display_name=dn, user_id=mb.user_id)
        merged = list(by_addr.values())
        merged.sort(key=lambda m: (m.display_name.lower(), m.address.lower()))
        self._all_mailboxes = merged
        if incoming:
            try:
                self.state_store.save_mailbox_directory(
                    [(m.address, m.display_name) for m in merged], source=source
                )
            except Exception as exc:
                logger.warning("Could not save mailbox directory cache: %s", exc)
        return len(self._all_mailboxes)

    def _preload_cached_mailboxes(self) -> int:
        """Load cached mailbox directory from SQLite immediately so restarts show accounts in <50ms."""
        try:
            cached = self.state_store.load_mailbox_directory()
        except Exception:
            cached = []
        if cached:
            mbs = [MailboxInfo(address=addr, display_name=dn) for addr, dn in cached]
            self._merge_and_cache_mailboxes(mbs, source="cache")
            dest_raw = self.var_destination.get().strip()
            if dest_raw:
                self._scan_destination_silent(Path(dest_raw))
            self._apply_mailbox_filter()
            self._append_log(
                f"Restored {len(self._all_mailboxes)} cached Microsoft 365 mailbox(es) from local database."
            )
            return len(self._all_mailboxes)
        return 0

    def _load_target_csv_focused(self) -> int:
        """Load a custom focused CSV/TXT list of target accounts (ordered lowest -> highest when sizes are cached)."""
        file_path = filedialog.askopenfilename(
            title="Select Target Accounts CSV or TXT (Name,Email or one email per line)",
            filetypes=[("CSV or Text files", "*.csv *.txt"), ("All files", "*.*")],
        )
        if not file_path:
            return 0
        focus_mbs = load_target_accounts_file(Path(file_path))
        if not focus_mbs:
            messagebox.showwarning(
                "No Accounts Found",
                f"No valid email addresses were found in '{Path(file_path).name}'.\n\n"
                "Expected a CSV with an 'Email' column (e.g. Name,Email) or one email address per line.",
            )
            return 0
        self._focus_mode_active = True
        cached_sizes = self.state_store.load_mailbox_sizes()
        for mb in focus_mbs:
            sb, _ = cached_sizes.get(mb.address.lower(), (-1, -1))
            if sb >= 0:
                mb.estimated_bytes = sb
        # Order lowest -> highest by cached size (unknowns preserve CSV order)
        focus_mbs.sort(
            key=lambda m: (
                0 if (m.estimated_bytes is not None and m.estimated_bytes >= 0) else 1,
                m.estimated_bytes if (m.estimated_bytes is not None and m.estimated_bytes >= 0) else 0,
            )
        )
        self._all_mailboxes = focus_mbs
        dest_raw = self.var_destination.get().strip()
        if dest_raw:
            self._scan_destination_silent(Path(dest_raw))
        self._select_pending(silent=True)
        self._append_log(
            f"[Target CSV Ready ✓] Loaded {len(focus_mbs)} target account(s) from '{Path(file_path).name}' "
            f"({len(self._selected_addresses)} pending selected). Downloads will run strictly LOWEST -> HIGHEST size "
            "with High-Power CPU & Anti-Shutdown protection active."
        )
        return len(focus_mbs)

    def _load_mailboxes_async(self) -> None:
        # Show cached accounts immediately (instant startup even before Outlook responds)
        if not self._all_mailboxes:
            self._preload_cached_mailboxes()

        # Avoid touching Outlook's Address Book (GAL) when we already have a cached directory
        # (>= 2 accounts from Load Exchange / CSV) so we never trigger Outlook's Address Book popup!
        scan_gal = len(self._all_mailboxes) <= 1

        self._mb_load_token += 1
        token = self._mb_load_token
        self._mb_load_started = datetime.now().timestamp()

        self.btn_refresh_mb.configure(state="disabled", text="Load 0s")
        if self._outlook_only_mode:
            if scan_gal:
                self._append_log(
                    "Loading mailboxes from Classic Outlook (mounted stores + Offline GAL, 15s limit)..."
                )
            else:
                self._append_log(
                    f"Checking mounted Classic Outlook stores (using {len(self._all_mailboxes)} cached Microsoft 365 accounts; "
                    "skipping Outlook Address Book scan — use 'Load Exchange' to refresh directory)."
                )
        else:
            self._append_log("Loading tenant mailbox list...")

        def _worker() -> None:
            mailboxes: list[MailboxInfo] = []
            notice = ""
            if self._outlook_only_mode:
                try:
                    mailboxes = self.outlook_exporter.list_gal_mailboxes(
                        include_gal=scan_gal,
                        timeout_seconds=15.0,
                        on_log=lambda m: self._ui_queue.put(("log", m)),
                    )
                    if scan_gal and len(mailboxes) <= 1:
                        notice = (
                            f"Classic Outlook returned only {len(mailboxes)} mailbox(es). "
                            "Click 'Load Exchange' (teal button) to pull all Microsoft 365 accounts directly from Exchange Online."
                        )
                except Exception as exc:
                    notice = (
                        f"Could not read Classic Outlook stores ({exc}). "
                        "Click 'Load Exchange' to load all Microsoft 365 accounts directly from Exchange Online."
                    )
                self._ui_queue.put(("mailboxes_loaded", (token, mailboxes, notice)))
                return

            try:
                mailboxes = self.graph_client.list_tenant_mailboxes()
            except GraphPermissionError as perm_err:
                notice = str(perm_err)
                gal = self.outlook_exporter.list_gal_mailboxes(
                    include_gal=True, timeout_seconds=15.0
                )
                if gal:
                    mailboxes = gal
                    notice += "\n\nLoaded mailbox list from Classic Outlook instead (zero Graph permissions needed for Engine A PST export)."
                else:
                    me = self.graph_client.get_signed_in_mailbox()
                    if me:
                        mailboxes = [me]
            except Exception as exc:
                notice = f"Could not load tenant mailboxes from Graph: {exc}"
                gal = self.outlook_exporter.list_gal_mailboxes(
                    include_gal=True, timeout_seconds=15.0
                )
                if gal:
                    mailboxes = gal
                    notice += " Loaded from Classic Outlook instead."
                else:
                    me = self.graph_client.get_signed_in_mailbox()
                    if me:
                        mailboxes = [me]
            self._ui_queue.put(("mailboxes_loaded", (token, mailboxes, notice)))

        threading.Thread(target=_worker, daemon=True).start()
        self.after(1000, lambda: self._tick_mailbox_load_watchdog(token))

    def _tick_mailbox_load_watchdog(self, token: int) -> None:
        if token != self._mb_load_token:
            return
        elapsed = int(datetime.now().timestamp() - self._mb_load_started)
        if elapsed >= 20:
            self._mb_load_token += 1
            self.btn_refresh_mb.configure(state="normal", text="Refresh")
            self._append_log(
                "[Directory Timeout] Classic Outlook GAL did not respond within 20s "
                "(common when Outlook has a security popup or Offline Address Book is not downloaded). "
                "Use 'Load Exchange' to fetch all Microsoft 365 accounts directly from Exchange Online!"
            )
            if len(self._all_mailboxes) <= 1 and not self._prompted_exo_fallback:
                self._prompted_exo_fallback = True
                if messagebox.askyesno(
                    "Load Accounts from Exchange Online?",
                    "Classic Outlook did not return the Microsoft 365 mailbox directory within 20 seconds.\n\n"
                    "Would you like to load all Microsoft 365 accounts directly from Exchange Online "
                    f"as {self._resolve_operator_email()} now?\n\n"
                    "(Opens Microsoft 365 browser sign-in once, then caches all accounts locally so future launches are instant.)",
                ):
                    self._load_mailboxes_from_exo_async()
            return

        self.btn_refresh_mb.configure(text=f"Load {elapsed}s")
        self.after(1000, lambda: self._tick_mailbox_load_watchdog(token))

    def _resolve_operator_email(self) -> str:
        if self._outlook_operator and self._outlook_operator[1]:
            return self._outlook_operator[1]
        if self.auth.current_account and self.auth.current_account.username:
            return self.auth.current_account.username
        return self.settings.operator_email or DEFAULT_OPERATOR_EMAIL

    def _load_mailboxes_from_exo_async(self) -> None:
        """Fetch all User & Shared mailboxes directly from Exchange Online PowerShell (immune to Outlook GAL hangs)."""
        if self._exo_loading:
            return
        self._focus_mode_active = False
        op = self._resolve_operator_email()
        if not op or "@" not in op:
            messagebox.showwarning(
                "Operator Email Required",
                "Sign into Classic Outlook or set your Exchange Admin email under Settings -> Default operator email first.",
            )
            return
        self._exo_loading = True
        self.btn_load_exo.configure(state="disabled", text="Loading EXO...")
        self._append_log(
            f"[EXO Directory] Checking ExchangeOnlineManagement module & signing in as {op}..."
        )

        def _worker() -> None:
            ok_mod, mod_msg = check_exo_module_installed()
            if not ok_mod:
                self._ui_queue.put(("exo_module_missing_for_list", (op, mod_msg)))
                return
            pairs, err = fetch_exo_mailboxes(
                operator_email=op,
                on_log=lambda m: self._ui_queue.put(("log", m)),
            )
            self._ui_queue.put(("exo_mailboxes_loaded", (pairs, err)))

        threading.Thread(target=_worker, daemon=True).start()

    def _install_exo_and_load_mailboxes(self, op: str) -> None:
        self._exo_loading = True
        self.btn_load_exo.configure(state="disabled", text="Installing EXO...")

        def _worker() -> None:
            ok, msg = install_exo_module(on_log=lambda m: self._ui_queue.put(("log", m)))
            if not ok:
                self._ui_queue.put(("exo_mailboxes_loaded", ([], msg)))
                return
            pairs, err = fetch_exo_mailboxes(
                operator_email=op,
                on_log=lambda m: self._ui_queue.put(("log", m)),
            )
            self._ui_queue.put(("exo_mailboxes_loaded", (pairs, err)))

        threading.Thread(target=_worker, daemon=True).start()

    def _import_mailbox_list(self) -> None:
        file_path = filedialog.askopenfilename(
            title="Import Mailbox List (CSV or TXT — one email address per line)",
            filetypes=[("CSV or Text files", "*.csv *.txt"), ("All files", "*.*")],
        )
        if not file_path:
            return
        imported: list[MailboxInfo] = []
        seen = {m.address.lower() for m in self._all_mailboxes}
        try:
            with open(file_path, "r", encoding="utf-8-sig") as fh:
                if file_path.lower().endswith(".csv"):
                    reader = csv.reader(fh)
                    for row in reader:
                        if not row:
                            continue
                        addr = ""
                        for cell in row:
                            if "@" in cell:
                                addr = cell.strip()
                                break
                        if not addr:
                            continue
                        name = row[0].strip() if row[0].strip() != addr else addr
                        if addr.lower() not in seen:
                            seen.add(addr.lower())
                            imported.append(MailboxInfo(address=addr, display_name=name))
                else:
                    for line in fh:
                        addr = line.strip()
                        if "@" in addr and addr.lower() not in seen:
                            seen.add(addr.lower())
                            imported.append(MailboxInfo(address=addr, display_name=addr))
            self._focus_mode_active = False
            self._merge_and_cache_mailboxes(imported, source="csv")
            self._apply_mailbox_filter()
            self._append_log(
                f"Imported {len(imported)} mailbox address(es) from {Path(file_path).name} (saved to local cache)."
            )
        except Exception as exc:
            messagebox.showerror("Import Failed", f"Could not read '{file_path}':\n{exc}")

    def _set_status_filter(self, key: str) -> None:
        self._status_filter = key
        self._update_filter_button_styles()
        self._apply_mailbox_filter()

    def _update_filter_button_styles(self) -> None:
        colors = {
            "all": PRIMARY_BLUE,
            "pending": WARN_AMBER,
            "done": SUCCESS_GREEN,
            "failed": DANGER_RED,
        }
        for key, btn in self._filter_buttons.items():
            if key == self._status_filter:
                btn.configure(fg_color=colors[key], text_color="white")
            else:
                btn.configure(fg_color=("gray85", "gray30"), text_color=("gray20", "gray85"))

    def _apply_mailbox_filter(self) -> None:
        query = self.var_search.get().strip().lower()
        states = self.state_store.get_all_mailbox_states()
        out: list[MailboxInfo] = []
        for m in self._all_mailboxes:
            if query and (query not in m.display_name.lower() and query not in m.address.lower()):
                continue
            st = states.get(m.address.lower())
            tag = st.status_tag if st else "pending"
            if self._status_filter != "all" and tag != self._status_filter:
                continue
            out.append(m)
        self._filtered_mailboxes = out
        self._render_mailbox_tree(states)

    def _render_mailbox_tree(self, states: Optional[dict[str, MailboxState]] = None) -> None:
        if states is None:
            states = self.state_store.get_all_mailbox_states()
        cached_sizes = self.state_store.load_mailbox_sizes()
        self.mb_tree.delete(*self.mb_tree.get_children())
        for mb in self._filtered_mailboxes:
            key = mb.address.lower()
            checked = CHECKED_SYMBOL if key in self._selected_addresses else UNCHECKED_SYMBOL
            st = states.get(key)
            tag = st.status_tag if st else "pending"
            sb, _ = cached_sizes.get(key, (-1, -1))
            est_part = f" • Est. {format_bytes(sb)}" if sb >= 0 else ""
            if st:
                status_txt = st.summary_label()
                if tag != "done" and est_part and "Est." not in status_txt:
                    status_txt += est_part
            else:
                status_txt = f"PENDING{est_part}" if est_part else "PENDING (ready — lowest -> highest)"
            self.mb_tree.insert(
                "",
                "end",
                iid=key,
                values=(checked, mb.display_name, mb.address, status_txt),
                tags=(tag,),
            )
        self._update_selected_counter()
        self._refresh_kpi_cards(states)
        self._refresh_checkpoint_tab(states)

    def _on_mailbox_row_click(self, event: tk.Event) -> None:
        row_id = self.mb_tree.identify_row(event.y)
        if not row_id:
            return
        if row_id in self._selected_addresses:
            self._selected_addresses.remove(row_id)
            symbol = UNCHECKED_SYMBOL
        else:
            self._selected_addresses.add(row_id)
            symbol = CHECKED_SYMBOL
        vals = list(self.mb_tree.item(row_id, "values"))
        if vals:
            vals[0] = symbol
            self.mb_tree.item(row_id, values=vals)
        self._update_selected_counter()

    def _select_pending(self, silent: bool = False) -> None:
        """Select every account NOT yet marked DONE in SQLite (1-click resume after clearing space)."""
        states = self.state_store.get_all_mailbox_states()
        self._selected_addresses.clear()
        done_skipped = 0
        for mb in self._all_mailboxes:
            st = states.get(mb.address.lower())
            tag = st.status_tag if st else "pending"
            if tag != "done":
                self._selected_addresses.add(mb.address.lower())
            else:
                done_skipped += 1
        self._set_status_filter("all")
        if not silent:
            self._append_log(
                f"Selected {len(self._selected_addresses)} PENDING / non-done mailbox(es) "
                f"(avoiding {done_skipped} already-DONE account(s))."
            )

    def _select_all(self) -> None:
        for mb in self._filtered_mailboxes:
            self._selected_addresses.add(mb.address.lower())
        self._render_mailbox_tree()

    def _select_none(self) -> None:
        for mb in self._filtered_mailboxes:
            self._selected_addresses.discard(mb.address.lower())
        self._render_mailbox_tree()

    def _invert_selection(self) -> None:
        for mb in self._filtered_mailboxes:
            key = mb.address.lower()
            if key in self._selected_addresses:
                self._selected_addresses.remove(key)
            else:
                self._selected_addresses.add(key)
        self._render_mailbox_tree()

    def _update_selected_counter(self) -> None:
        self.lbl_selected_count.configure(
            text=f"Selected: {len(self._selected_addresses)} / {len(self._all_mailboxes)}"
        )

    def _get_batch_cap_bytes(self) -> int:
        try:
            gb = float(self.var_batch_cap_gb.get().strip() or "0")
            return int(max(0.0, gb) * (1024 ** 3))
        except ValueError:
            return int(DEFAULT_BATCH_LIMIT_GB * (1024 ** 3))

    def _refresh_kpi_cards(
        self,
        states: Optional[dict[str, MailboxState]] = None,
        live_batch_bytes: int = 0,
    ) -> None:
        if states is None:
            states = self.state_store.get_all_mailbox_states()
        done = 0
        pending = 0
        failed = 0
        for mb in self._all_mailboxes:
            st = states.get(mb.address.lower())
            tag = st.status_tag if st else "pending"
            if tag == "done":
                done += 1
            elif tag == "failed":
                failed += 1
            else:
                pending += 1

        self.kpi_total.set_value(str(len(self._all_mailboxes)))
        self.kpi_done.set_value(str(done))
        self.kpi_pending.set_value(str(pending))
        self.kpi_failed.set_value(str(failed))

        cap_bytes = self._get_batch_cap_bytes()
        if cap_bytes > 0:
            self.kpi_quota.set_value(f"{format_bytes(live_batch_bytes)} / {format_bytes(cap_bytes)}")
            if not (self.job_engine and self.job_engine.is_running):
                self.lbl_quota_bar.configure(
                    text=f"{format_bytes(live_batch_bytes)} / {format_bytes(cap_bytes)}"
                )
        else:
            self.kpi_quota.set_value(f"{format_bytes(live_batch_bytes)} / Unlimited")
            if not (self.job_engine and self.job_engine.is_running):
                self.lbl_quota_bar.configure(text=f"{format_bytes(live_batch_bytes)} (No limit)")

    def _refresh_checkpoint_tab(self, states: dict[str, MailboxState]) -> None:
        done_list: list[str] = []
        pending_list: list[str] = []
        failed_list: list[str] = []

        for mb in self._all_mailboxes:
            st = states.get(mb.address.lower())
            tag = st.status_tag if st else "pending"
            if tag == "done" and st:
                done_list.append(
                    f"  [DONE]    {mb.address:<38} ({st.items_exported:,} items, {format_bytes(st.total_bytes)})"
                )
            elif tag == "failed" and st:
                failed_list.append(f"  [FAILED]  {mb.address:<38} — {(st.last_error or '')[:70]}")
            else:
                pending_list.append(f"  [PENDING] {mb.address:<38} ({mb.display_name})")

        self.lbl_cp_summary.configure(
            text=f"DONE: {len(done_list)}   •   PENDING: {len(pending_list)}   •   FAILED: {len(failed_list)}"
        )
        self.txt_checkpoint.configure(state="normal")
        self.txt_checkpoint.delete("1.0", "end")
        self.txt_checkpoint.insert("end", f"=== DONE ACCOUNTS ({len(done_list)}) ===\n")
        if done_list:
            self.txt_checkpoint.insert("end", "\n".join(done_list) + "\n")
        else:
            self.txt_checkpoint.insert("end", "  (none yet)\n")
        self.txt_checkpoint.insert("end", f"\n=== PENDING ACCOUNTS ({len(pending_list)}) ===\n")
        if pending_list:
            self.txt_checkpoint.insert("end", "\n".join(pending_list[:250]) + "\n")
        else:
            self.txt_checkpoint.insert("end", "  (all accounts completed!)\n")
        if failed_list:
            self.txt_checkpoint.insert("end", f"\n=== FAILED ACCOUNTS ({len(failed_list)}) ===\n")
            self.txt_checkpoint.insert("end", "\n".join(failed_list) + "\n")
        self.txt_checkpoint.configure(state="disabled")

    def _export_inventory_report(self) -> None:
        dest = Path(self.var_destination.get().strip() or str(get_logs_dir()))
        try:
            txt_p, csv_p = write_done_pending_inventory(
                self._all_mailboxes, self.state_store, dest
            )
            self._append_log(f"Exported Done/Pending inventory: {csv_p.name} & {txt_p.name}")
            if messagebox.askyesno(
                "Inventory Exported",
                f"Saved complete DONE vs PENDING account inventory to:\n• {txt_p}\n• {csv_p}\n\n"
                "Open the text report now?",
            ):
                _open_in_explorer(str(txt_p))
        except Exception as exc:
            messagebox.showerror("Export Failed", f"Could not write inventory report:\n{exc}")

    def _reset_done_statuses(self) -> None:
        if self.job_engine and self.job_engine.is_running:
            messagebox.showwarning("Export Active", "Stop the running export first.")
            return
        if not messagebox.askyesno(
            "Reset All Accounts to Pending",
            "Mark all mailboxes as PENDING so you can start a fresh full backup cycle?\n\n"
            "(This does not delete any existing .pst files on disk.)",
        ):
            return
        count = self.state_store.reset_batch_statuses()
        self._apply_mailbox_filter()
        self._append_log(f"Reset {count} account(s) back to PENDING for a new backup cycle.")

    # ------------------------------------------------------------------
    # Export options helpers
    # ------------------------------------------------------------------
    def _set_recent_preset(self, days: int) -> None:
        today = datetime.now().date()
        self.var_date_from.set((today - timedelta(days=days)).isoformat())
        self.var_date_to.set(today.isoformat())

    def _refresh_option_callouts(self) -> None:
        mode = self.var_mode.get()
        engine = self.var_engine.get()

        if mode == MODE_RECENT:
            self.recent_frame.grid(row=2, column=0, columnspan=3, sticky="w", padx=12, pady=(2, 4))
        else:
            self.recent_frame.grid_forget()

        notes: list[str] = []
        if engine == ENGINE_GRAPH_EML:
            notes.append(
                "Engine B downloads RFC 822 .eml message files (NOT a .pst file), "
                "preserving folder structure + metadata.json in folders labelled '(EML, not PST)'."
            )
        else:
            notes.append(
                "Engine A produces genuine Unicode .pst files via local Classic Outlook COM "
                "(strictly read-only against source mailboxes; preserves Mail, Calendar, Contacts & Tasks)."
            )

        if mode == MODE_INCREMENTAL and engine == ENGINE_OUTLOOK_PST:
            notes.append(
                "Incremental PST note: Each incremental run creates a NEW separate dated .pst "
                "(e.g. user@example.com_YYYY-MM-DD_to_YYYY-MM-DD.pst) starting from the previous watermark."
            )
        elif mode == MODE_INCREMENTAL and engine == ENGINE_GRAPH_EML:
            notes.append(
                "Incremental Graph note: Uses Microsoft Graph delta queries (deltaLink) with "
                "timestamp + internetMessageId deduplication fallback."
            )
        elif mode == MODE_RECENT:
            notes.append(
                "Recent mode uses a server-side date filter; output filenames include the date range."
            )

        self.lbl_mode_note.configure(text=" ".join(notes))

    def _browse_destination(self) -> None:
        chosen = filedialog.askdirectory(
            title="Select Destination Folder for Mailbox Backups",
            initialdir=self.var_destination.get() or str(Path.home()),
        )
        if chosen:
            self.var_destination.set(chosen)
            self.settings.last_destination = chosen
            self.settings.save()
            self._update_free_space_label()
            self._scan_destination_silent(Path(chosen))

    def _scan_destination_silent(self, dest_dir: Path) -> int:
        found = self.state_store.scan_destination_for_existing_backups(dest_dir, recursive=True)
        if found:
            # Remove newly discovered DONE accounts from active selection so they are never re-exported
            for addr, _, _ in found:
                self._selected_addresses.discard(addr.lower())
            self._apply_mailbox_filter()
            self._append_log(
                f"Detected {len(found)} already-backed-up account(s) in '{dest_dir}' (files + ledger) — marked DONE & avoided."
            )
        return len(found)

    def _scan_destination_clicked(self) -> None:
        dest = Path(self.var_destination.get().strip())
        if not dest.exists():
            messagebox.showinfo(
                "Folder Not Created Yet",
                f"'{dest}' does not exist yet — no previous backups found.",
            )
            return
        count = self._scan_destination_silent(dest)
        messagebox.showinfo(
            "Previous Backup Scan Complete",
            f"Found {count} completed backup(s) in '{dest}' (including subfolders & ledger).\n\n"
            "All detected accounts are marked DONE and will be skipped automatically.\n"
            "(Incomplete '*.inprogress.pst' files are ignored so they still get backed up.)",
        )

    def _scan_archive_folder_clicked(self) -> None:
        """Let operator pick any external/archive folder containing previously cut .pst files to mark them DONE."""
        chosen = filedialog.askdirectory(
            title="Select Archive / External Drive Folder Containing Already-Downloaded .pst Files",
            initialdir=self.var_destination.get() or str(Path.home()),
        )
        if not chosen:
            return
        arch_dir = Path(chosen)
        found = self.state_store.scan_destination_for_existing_backups(arch_dir, recursive=True)
        # Also mirror every discovered account into the active destination's portable ledger!
        dest_raw = self.var_destination.get().strip()
        if dest_raw and found:
            dest_p = Path(dest_raw)
            states = self.state_store.get_all_mailbox_states()
            for addr, out_path, sz in found:
                st = states.get(addr.lower())
                self.state_store.record_completed_in_ledger(
                    destination_dir=dest_p,
                    mailbox_address=addr,
                    display_name=(st.display_name if st else ""),
                    items_exported=(st.items_exported if st else 0),
                    total_bytes=sz,
                    filename=Path(out_path).name,
                )
                self._selected_addresses.discard(addr.lower())
        self._apply_mailbox_filter()
        self._append_log(
            f"[Archive Scan] Found {len(found)} completed backup(s) in '{arch_dir}' — marked DONE and saved to ledger."
        )
        messagebox.showinfo(
            "Archive Folder Scanned",
            f"Found and marked {len(found)} already-backed-up account(s) as DONE from:\n{arch_dir}\n\n"
            "These accounts are now permanently recorded in your database and portable ledger "
            "and will be automatically skipped.",
        )

    def _open_progress_monitor(self) -> LiveProgressWindow:
        if self._progress_win is None or not self._progress_win.winfo_exists():
            self._progress_win = LiveProgressWindow(self)
        else:
            self._progress_win.deiconify()
            self._progress_win.lift()
        return self._progress_win

    def _update_free_space_label(self) -> None:
        raw = self.var_destination.get().strip()
        if not raw:
            self.lbl_free_space.configure(text="Free space: choose a destination folder", text_color="gray45")
            return
        p = Path(raw)
        probe = p
        while not probe.exists() and probe.parent != probe:
            probe = probe.parent
        try:
            usage = shutil.disk_usage(str(probe))
            drive = probe.anchor or str(probe)
            cap = self._get_batch_cap_bytes()
            low = usage.free < (30 * 1024 ** 3) or (cap > 0 and usage.free < cap)
            color = WARN_AMBER if low else SUCCESS_GREEN
            warn_hint = "  (Tip: pick a larger / external drive for big batches)" if low else ""
            self.lbl_free_space.configure(
                text=f"Free space on {drive}: {format_bytes(usage.free)} available of {format_bytes(usage.total)}{warn_hint}",
                text_color=color,
            )
        except OSError:
            self.lbl_free_space.configure(text="Free space: unable to inspect drive", text_color="gray45")

    # ------------------------------------------------------------------
    # Export Execution Lifecycle
    # ------------------------------------------------------------------
    def _parse_recent_dates(self) -> tuple[Optional[datetime], Optional[datetime]]:
        if self.var_mode.get() != MODE_RECENT:
            return None, None
        try:
            d_from = datetime.strptime(self.var_date_from.get().strip(), "%Y-%m-%d").replace(
                tzinfo=timezone.utc
            )
            d_to = datetime.strptime(self.var_date_to.get().strip(), "%Y-%m-%d").replace(
                hour=23, minute=59, second=59, tzinfo=timezone.utc
            )
        except ValueError:
            messagebox.showerror(
                "Invalid Date Range",
                "Enter From and To dates in YYYY-MM-DD format (for example, 2026-11-08).",
            )
            raise
        if d_from > d_to:
            messagebox.showerror("Invalid Date Range", "'From' date must be on or before 'To' date.")
            raise ValueError("Invalid date range")
        return d_from, d_to

    def _start_export_clicked(self) -> None:
        # Always auto-scan destination folder + portable ledger right before starting so any
        # existing or previously-cut completed PSTs are detected and avoided automatically!
        dest_raw = self.var_destination.get().strip()
        if dest_raw:
            self._scan_destination_silent(Path(dest_raw))

        selected = [
            mb for mb in self._all_mailboxes if mb.address.lower() in self._selected_addresses
        ]
        if not selected:
            states = self.state_store.get_all_mailbox_states()
            pending_mbs = [
                mb
                for mb in self._all_mailboxes
                if (states.get(mb.address.lower()).status_tag if states.get(mb.address.lower()) else "pending") != "done"
            ]
            done_cnt = len(self._all_mailboxes) - len(pending_mbs)
            if pending_mbs:
                if messagebox.askyesno(
                    "Select Pending Mailboxes?",
                    f"No mailboxes are checked yet.\n\n"
                    f"Automatically select all {len(pending_mbs)} PENDING account(s) "
                    f"(avoiding {done_cnt} already-DONE account(s)) and start export now?",
                ):
                    self._select_pending()
                    selected = pending_mbs
                else:
                    return
            else:
                messagebox.showinfo(
                    "All Accounts Already Done",
                    f"All {len(self._all_mailboxes)} account(s) are already marked DONE!\n\n"
                    "Nothing left to download. (Use File -> Reset All Accounts to Pending only if you want a fresh full cycle.)",
                )
                return

        if self.var_mode.get() == MODE_FULL and not self.var_skip_done.get():
            states = self.state_store.get_all_mailbox_states()
            done_in_sel = [
                mb for mb in selected
                if (states.get(mb.address.lower()) and states[mb.address.lower()].status_tag == "done")
            ]
            if done_in_sel:
                if messagebox.askyesno(
                    "Avoid Re-Downloading Already DONE Accounts?",
                    f"'Skip accounts already DONE' is currently unchecked, and {len(done_in_sel)} of your "
                    f"selected account(s) are already backed up.\n\n"
                    "Click YES to turn Skip DONE back ON and avoid re-downloading them (recommended).\n"
                    "Click NO to re-download them anyway.",
                ):
                    self.var_skip_done.set(True)

        self._launch_export(selected)

    def _retry_failed_clicked(self) -> None:
        if not self._failed_mailboxes:
            return
        self._launch_export(list(self._failed_mailboxes))

    def _launch_export(self, target_mailboxes: list[MailboxInfo]) -> None:
        if self.job_engine and self.job_engine.is_running:
            messagebox.showwarning("Export Active", "An export job is already running.")
            return

        dest_str = self.var_destination.get().strip()
        if not dest_str:
            messagebox.showwarning("Destination Required", "Choose a destination folder first.")
            return
        dest_dir = Path(dest_str)

        try:
            date_from, date_to = self._parse_recent_dates()
        except ValueError:
            return

        try:
            cap_gb = float(self.var_batch_cap_gb.get().strip() or "0")
            if cap_gb < 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("Invalid Stop Limit", "Enter a valid number of GB (e.g. 600, or 0 for unlimited).")
            return
        batch_cap_bytes = int(cap_gb * (1024 ** 3))

        engine = self.var_engine.get()
        mode = self.var_mode.get()

        if engine == ENGINE_GRAPH_EML and not self.auth.is_signed_in:
            messagebox.showwarning(
                "Microsoft Graph Sign-In Required for Engine B",
                "Engine B ('Message files via Graph (.eml)') requires Microsoft Graph permissions.\n\n"
                "Select 'PST via Outlook (real .pst)' — which uses your signed-in Classic Outlook "
                "profile + Exchange Full Access delegation — or click 'Switch Sign-in' if Graph is approved.",
            )
            return

        if engine == ENGINE_OUTLOOK_PST and self._outlook_available is False:
            proceed = messagebox.askyesno(
                "Classic Outlook Unavailable",
                f"{self._outlook_status_msg}\n\n"
                "Do you want to switch to Engine B ('Message files via Graph (.eml)') instead?",
            )
            if proceed:
                engine = ENGINE_GRAPH_EML
                self.var_engine.set(engine)
                self._refresh_option_callouts()
            else:
                return

        if "onedrive" in str(dest_dir).lower() and engine == ENGINE_OUTLOOK_PST:
            if not messagebox.askyesno(
                "OneDrive Folder Warning",
                f"Your destination folder appears to be inside OneDrive:\n{dest_dir}\n\n"
                "Classic Outlook often fails or corrupts .pst files stored inside OneDrive-synced folders. "
                "We strongly recommend choosing a local or external drive folder such as C:\\MailboxBackups or D:\\MailboxBackups.\n\n"
                "Continue with this folder anyway?",
            ):
                return

        disk_check = preflight_disk_check(
            destination_dir=dest_dir,
            mailboxes=target_mailboxes,
            mode=mode,
            engine=engine,
            state_store=self.state_store,
            graph_client=None,
        )
        if disk_check.is_low_space:
            cap_note = (
                f"\n\n(Note: Your batch stop limit is set to {cap_gb:g} GB — export will stop cleanly once that size is reached.)"
                if cap_gb > 0
                else ""
            )
            proceed = messagebox.askyesno(
                "Low Disk Space Warning",
                f"{disk_check.message}{cap_note}\n\nDo you still want to start the export?",
            )
            if not proceed:
                return

        try:
            del_batch_sz = int(self.var_delegate_batch_size.get().strip() or "10")
            if del_batch_sz < 1 or del_batch_sz > 50:
                raise ValueError
        except ValueError:
            messagebox.showerror("Invalid Batch Size", "Enter a batch size between 1 and 50 (recommended: 10).")
            return

        try:
            cp_accts = int(self.var_checkpoint_accounts.get().strip() or "0")
            if cp_accts < 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("Invalid Checkpoint Count", "Enter a valid number of accounts (e.g. 100, or 0 for unlimited).")
            return

        self.settings.last_destination = str(dest_dir)
        self.settings.default_engine = engine
        self.settings.batch_limit_gb = cap_gb
        self.settings.retry_mode = self.var_retry_mode.get()
        self.settings.skip_already_done = self.var_skip_done.get()
        self.settings.auto_delegate_batches = self.var_auto_delegate.get()
        self.settings.delegate_batch_size = del_batch_sz
        self.settings.checkpoint_accounts = cp_accts
        self.settings.revoke_after_batch = self.var_revoke_after_batch.get()
        self.settings.turbo_folder_copy = self.var_turbo_copy.get()
        self.settings.keep_server_awake = self.var_keep_awake.get()
        self.settings.gdrive_upload_enabled = self.var_gdrive_enabled.get()
        self.settings.gdrive_folder_url = self.var_gdrive_folder.get().strip() or DEFAULT_GDRIVE_FOLDER_URL
        self.settings.gdrive_delete_local_after_upload = self.var_gdrive_delete_local.get()
        self.settings.status_email_enabled = self.var_email_enabled.get()
        self.settings.status_email_to = self.var_email_to.get().strip() or DEFAULT_STATUS_EMAIL_TO
        try:
            self.settings.status_email_interval_minutes = max(
                5, int(self.var_email_interval.get().strip() or str(DEFAULT_STATUS_EMAIL_INTERVAL_MINUTES))
            )
        except ValueError:
            self.settings.status_email_interval_minutes = DEFAULT_STATUS_EMAIL_INTERVAL_MINUTES
        self.settings.save()
        self._active_checkpoint = None
        self.btn_continue_cp.configure(state="disabled", fg_color="gray45", text=f"▶ Continue Next {cp_accts or 100}")

        # Verify Google Drive connection before starting if auto-upload is enabled
        active_upload_queue: Optional[GoogleDriveUploadQueue] = None
        if self.settings.gdrive_upload_enabled:
            gd_ok, gd_msg = is_gdrive_connected()
            if not gd_ok:
                choice = messagebox.askyesnocancel(
                    "Connect Google Drive First?",
                    f"{gd_msg}\n\n"
                    f"Target folder ID: {parse_gdrive_folder_id(self.settings.gdrive_folder_url)}\n\n"
                    "• Click YES to sign into Google Drive in your browser right now.\n"
                    "• Click NO to start exporting locally without Google Drive upload.\n"
                    "• Click CANCEL to stop.",
                )
                if choice is None:
                    return
                if choice is True:
                    self._connect_gdrive_clicked()
                    return
            else:
                self._resource_manager.boost_enabled = self.settings.resource_boost_enabled
                self._resource_manager.gdrive_bwlimit_during_export = self.settings.gdrive_bwlimit_during_export
                self._resource_manager.outlook_recycle_ram_mb = self.settings.outlook_recycle_ram_mb
                self._resource_manager.min_free_disk_gb = self.settings.min_free_disk_gb
                uploader = GoogleDriveUploader(
                    state_store=self.state_store,
                    folder_url_or_id=self.settings.gdrive_folder_url,
                    resource_manager=self._resource_manager,
                )
                active_upload_queue = GoogleDriveUploadQueue(
                    uploader=uploader,
                    destination_dir=dest_dir,
                    delete_after_verify=self.settings.gdrive_delete_local_after_upload,
                    on_log=lambda m: self._ui_queue.put(("log", m)),
                    on_stats=lambda st: self._ui_queue.put(("gdrive_stats", st)),
                )
                self._upload_queue = active_upload_queue
                if self.settings.gdrive_delete_local_after_upload:
                    self._append_log(
                        f"[Google Drive] Verified auto-upload & local cleanup enabled -> folder {uploader.folder_id}. "
                        "(Tip: set 'Pause every' to 0 for non-stop unattended backup across all accounts.)"
                    )

        # Activate Server Keep-Awake & Windows Shutdown Blocker + run restart diagnostics
        if self.settings.keep_server_awake:
            try:
                hwnd = int(self.winfo_id())
            except Exception:
                hwnd = None
            self._server_guard.start(hwnd=hwnd)
            threading.Thread(target=self._run_server_diagnostics_bg, daemon=True).start()

        # Reset active progress UI + open dedicated Live Progress Monitor window
        for widget in self.per_mb_scroll.winfo_children():
            widget.destroy()
        self._mb_progress_rows.clear()
        self._error_records.clear()
        self._failed_mailboxes.clear()
        self._refresh_error_tab()
        self.overall_bar.set(0.0)
        self.quota_bar.set(0.0)
        self.quota_bar.configure(progress_color=TEAL_ACCENT)
        self.lbl_overall.configure(text=f"Starting 0 / {len(target_mailboxes)} mailboxes...")
        self.lbl_quota_bar.configure(
            text=f"0 B / {format_bytes(batch_cap_bytes)}" if batch_cap_bytes > 0 else "0 B (No limit)"
        )

        if self.var_open_monitor.get():
            mon = self._open_progress_monitor()
            mon.reset_for_run(target_mailboxes, self.settings.retry_mode, batch_cap_bytes)

        self._set_running_ui_state(True)

        self.graph_client.page_size = self.settings.page_size
        self.graph_client.max_retries = self.settings.retry_count
        self.outlook_exporter.max_retries = self.settings.retry_count
        self.outlook_exporter.turbo_folder_copy = self.settings.turbo_folder_copy
        self._run_started_mono = time.monotonic()

        resolved_operator = self._resolve_operator_email()
        if self.settings.auto_delegate_batches and (not resolved_operator or "@" not in resolved_operator):
            messagebox.showwarning(
                "Operator Email Required for Auto-Delegation",
                "Auto-delegate batch is enabled, but no operator email was detected.\n\n"
                "Sign in via Classic Outlook, enter your Exchange Admin email in Settings, "
                "or uncheck 'Auto-delegate batch' if mailboxes are already delegated.",
            )
            return

        self.job_engine = JobEngine(
            state_store=self.state_store,
            graph_client=self.graph_client,
            outlook_exporter=self.outlook_exporter,
            concurrent_mailboxes=self.settings.concurrent_mailboxes,
            auto_fallback_to_outlook=self.settings.auto_fallback_to_outlook,
            batch_limit_bytes=batch_cap_bytes,
            skip_already_done=self.settings.skip_already_done,
            retry_mode=self.settings.retry_mode,
            auto_retry_passes=self.settings.auto_retry_passes,
            auto_delegate_batches=self.settings.auto_delegate_batches,
            operator_email=resolved_operator,
            delegate_batch_size=self.settings.delegate_batch_size,
            checkpoint_accounts=self.settings.checkpoint_accounts,
            revoke_after_batch=self.settings.revoke_after_batch,
            delegation_settle_seconds=self.settings.delegation_settle_seconds,
            upload_queue=active_upload_queue,
            resource_manager=self._resource_manager,
            auto_sanitize=self.settings.auto_sanitize,
            sync_online_gdrive_records=self.settings.sync_online_gdrive_records,
            gdrive_folder_url=self.settings.gdrive_folder_url,
            sort_smallest_first=self.settings.sort_smallest_first,
        )

        # Start Hourly Outlook Status Heartbeat Email (when enabled & recipient configured)
        if self._hourly_reporter is not None:
            self._hourly_reporter.stop(send_final_report=False)
            self._hourly_reporter = None
        if self.settings.status_email_enabled and "@" in self.settings.status_email_to:
            self._hourly_reporter = HourlyStatusReporter(
                to_email=self.settings.status_email_to,
                interval_minutes=self.settings.status_email_interval_minutes,
                snapshot_provider=self._build_status_snapshot,
                on_log=lambda m: self._ui_queue.put(("log", m)),
            )
            self._hourly_reporter.start(send_startup_report=True)
            self._append_log(
                f"[Hourly Email] Heartbeat monitor active -> sending status via Outlook to "
                f"{self.settings.status_email_to} every {self.settings.status_email_interval_minutes} min."
            )

        self.job_engine.start_async(
            mailboxes=target_mailboxes,
            destination_dir=dest_dir,
            mode=mode,
            engine=engine,
            date_from=date_from,
            date_to=date_to,
            on_mailbox_progress=lambda p: self._ui_queue.put(("mb_progress", p)),
            on_overall_progress=lambda o: self._ui_queue.put(("overall_progress", o)),
            on_log=lambda m: self._ui_queue.put(("log", m)),
            on_error=lambda mb, err: self._ui_queue.put(("error", (mb, err))),
            on_checkpoint=lambda cp: self._ui_queue.put(("checkpoint", cp)),
            on_complete=lambda s: self._ui_queue.put(("complete", s)),
        )

    def _continue_checkpoint_clicked(self) -> None:
        if not self.job_engine or not self.job_engine.is_running:
            return
        if not self.job_engine.is_waiting_for_continue:
            return
        self._update_free_space_label()
        self._active_checkpoint = None
        self.btn_continue_cp.configure(state="disabled", fg_color="gray45")
        if self._progress_win is not None and self._progress_win.winfo_exists():
            self._progress_win.hide_checkpoint()
        self._append_log("Operator clicked Continue — starting next cycle of batches...")
        self.job_engine.continue_after_checkpoint()

    def _toggle_pause(self) -> None:
        if not self.job_engine or not self.job_engine.is_running:
            return
        if self.job_engine.is_paused:
            self.job_engine.resume()
            self.btn_pause.configure(text="Pause")
            self._append_log("Resumed export batch.")
        else:
            self.job_engine.pause()
            self.btn_pause.configure(text="Resume")
            self._append_log("Paused export batch (active items will pause cleanly).")

    def _cancel_export(self) -> None:
        if not self.job_engine or not self.job_engine.is_running:
            return
        if messagebox.askyesno(
            "Cancel Export",
            "Stop the current export cleanly? Completed items are saved so you can resume without duplicates.",
        ):
            self.job_engine.cancel()
            self.btn_cancel.configure(state="disabled", text="Cancelling...")
            self._append_log("Cancel requested — waiting for active items to stop cleanly...")

    def _set_running_ui_state(self, running: bool) -> None:
        if running:
            self.btn_start.configure(state="disabled")
            self.btn_pause.configure(state="normal", text="Pause")
            self.btn_cancel.configure(state="normal", text="Cancel")
            self.btn_retry_failed.configure(state="disabled")
        else:
            self.btn_start.configure(state="normal")
            self.btn_pause.configure(state="disabled", text="Pause")
            self.btn_cancel.configure(state="disabled", text="Cancel")
            if self._failed_mailboxes:
                self.btn_retry_failed.configure(state="normal")

    # ------------------------------------------------------------------
    # Thread-safe UI Event Queue Pump
    # ------------------------------------------------------------------
    def _drain_ui_queue(self) -> None:
        try:
            for _ in range(60):
                kind, payload = self._ui_queue.get_nowait()
                self._handle_ui_event(kind, payload)
        except queue.Empty:
            pass
        finally:
            self.after(80, self._drain_ui_queue)

    def _handle_ui_event(self, kind: str, payload: object) -> None:
        if kind == "outlook_status":
            ok, msg = payload  # type: ignore[misc]
            self._outlook_available = bool(ok)
            self._outlook_status_msg = str(msg)
            if not ok:
                self.lbl_outlook_banner.configure(
                    text=f"Outlook PST engine unavailable: {msg}"
                )
                self.outlook_banner.pack(fill="x", padx=14, pady=(6, 0), before=self.body_container)
            else:
                self.outlook_banner.pack_forget()
            self._append_log(f"[Outlook Check] {msg}")

        elif kind == "session_restored":
            acct = payload
            if isinstance(acct, SignedInAccount):
                self._show_workspace_view(acct)
                self._load_mailboxes_async()

        elif kind == "signin_ok":
            acct = payload
            self.btn_signin.configure(
                state="normal",
                text="Sign in with Microsoft 365 Graph (Browser / Passkey / MFA)",
            )
            self.btn_outlook_only.configure(
                state="normal",
                text="Use Signed-In Classic Outlook Profile (No Graph Permissions Needed)",
            )
            if isinstance(acct, SignedInAccount):
                self._show_workspace_view(acct)
                self._append_log(f"Signed in interactively as {acct.display_name} ({acct.username}).")
                self._load_mailboxes_async()

        elif kind == "signin_err":
            self.btn_signin.configure(
                state="normal",
                text="Sign in with Microsoft 365 Graph (Browser / Passkey / MFA)",
            )
            self.btn_outlook_only.configure(
                state="normal",
                text="Use Signed-In Classic Outlook Profile (No Graph Permissions Needed)",
            )
            self.lbl_login_status.configure(
                text="Graph sign-in did not complete. Click the green Classic Outlook Profile button instead."
            )
            messagebox.showerror("Sign-In Failed", str(payload))

        elif kind == "outlook_only_ok":
            token, display_name, smtp = payload  # type: ignore[misc]
            if token != self._outlook_connect_token:
                return
            self._outlook_connect_token += 1
            self.btn_signin.configure(
                state="normal",
                text="Sign in with Microsoft 365 Graph (Browser / Passkey / MFA)",
            )
            self.btn_outlook_only.configure(
                state="normal",
                text="Use Signed-In Classic Outlook Profile (No Graph Permissions Needed)",
            )
            self._show_workspace_outlook_only(str(display_name), str(smtp))
            self._append_log(
                f"Connected using Classic Outlook profile: {display_name} ({smtp}). "
                "Engine A (PST via Outlook) is ready — zero Graph permissions required."
            )
            self._load_mailboxes_async()

        elif kind == "outlook_only_err":
            token, err_msg = payload  # type: ignore[misc]
            if token != self._outlook_connect_token:
                return
            self._outlook_connect_token += 1
            self.btn_signin.configure(
                state="normal",
                text="Sign in with Microsoft 365 Graph (Browser / Passkey / MFA)",
            )
            self.btn_outlook_only.configure(
                state="normal",
                text="Use Signed-In Classic Outlook Profile (No Graph Permissions Needed)",
            )
            self.lbl_login_status.configure(text="Could not connect to Classic Outlook profile.")
            messagebox.showerror("Classic Outlook Connection Failed", str(err_msg))

        elif kind == "signin_expired":
            messagebox.showwarning(
                "Sign-In Expired",
                "Your Microsoft 365 session expired. Sign in again, then click 'Retry failed'.",
            )

        elif kind == "mailboxes_loaded":
            token, mailboxes, notice = payload  # type: ignore[misc]
            if token == self._mb_load_token:
                self._mb_load_token += 1
            self.btn_refresh_mb.configure(state="normal", text="Refresh")
            self._merge_and_cache_mailboxes(list(mailboxes), source="outlook_gal")
            # Auto-scan current destination folder so previous-version PSTs show as DONE immediately
            dest_raw = self.var_destination.get().strip()
            if dest_raw:
                self._scan_destination_silent(Path(dest_raw))
            if not self._selected_addresses and self._all_mailboxes:
                self._select_pending(silent=True)
            else:
                self._apply_mailbox_filter()
            self._append_log(f"Directory ready: {len(self._all_mailboxes)} mailbox(es) visible.")
            if notice:
                self._append_log(f"[Directory Note] {notice}")
            # If Outlook GAL returned 0 or only the operator's own mailbox, offer 1-click EXO directory load
            if (
                self._outlook_only_mode
                and len(self._all_mailboxes) <= 1
                and not self._prompted_exo_fallback
                and not self._exo_loading
            ):
                self._prompted_exo_fallback = True
                if messagebox.askyesno(
                    "Load All Microsoft 365 Accounts from Exchange Online?",
                    f"Classic Outlook only showed {len(self._all_mailboxes)} account(s) "
                    "(this happens when the Outlook Offline Address Book isn't cached yet).\n\n"
                    f"Load all Microsoft 365 mailboxes directly from Exchange Online as {self._resolve_operator_email()} now?\n\n"
                    "(Opens Microsoft 365 sign-in in your browser once, then caches every Microsoft 365 account locally.)",
                ):
                    self._load_mailboxes_from_exo_async()

        elif kind == "exo_module_missing_for_list":
            op, mod_msg = payload  # type: ignore[misc]
            self._exo_loading = False
            self.btn_load_exo.configure(state="normal", text="Load Exchange")
            if messagebox.askyesno(
                "Install Exchange Online Module?",
                f"{mod_msg}\n\n"
                "Install the official Microsoft ExchangeOnlineManagement module automatically now "
                "(CurrentUser scope, no Windows admin password needed) and load all Microsoft 365 accounts?",
            ):
                self._install_exo_and_load_mailboxes(str(op))

        elif kind == "exo_mailboxes_loaded":
            pairs, err_msg = payload  # type: ignore[misc]
            self._exo_loading = False
            self.btn_load_exo.configure(state="normal", text="Load Exchange")
            if pairs:
                mbs = [MailboxInfo(address=addr, display_name=dn) for addr, dn in pairs]
                total = self._merge_and_cache_mailboxes(mbs, source="exchange_online")
                dest_raw = self.var_destination.get().strip()
                if dest_raw:
                    self._scan_destination_silent(Path(dest_raw))
                if not self._selected_addresses and self._all_mailboxes:
                    self._select_pending(silent=True)
                else:
                    self._apply_mailbox_filter()
                self._append_log(
                    f"[EXO Directory] Loaded & cached {len(mbs)} Microsoft 365 mailbox(es) from Exchange Online "
                    f"(total visible: {total})."
                )
            elif err_msg:
                self._append_log(f"[EXO Directory Error] {err_msg}")
                messagebox.showerror(
                    "Could Not Load Exchange Online Mailboxes",
                    f"{err_msg}\n\n"
                    "Make sure you complete the Microsoft 365 browser sign-in as an Exchange Admin "
                    f"({self._resolve_operator_email()}), or use 'Import CSV' to load a mailbox list.",
                )

        elif kind == "mb_progress":
            prog: MailboxProgress = payload  # type: ignore[assignment]
            if prog.status == "completed":
                # If an auto-retried mailbox succeeded, remove its earlier failure from Errors tab
                before = len(self._error_records)
                self._error_records = [
                    (m, e) for m, e in self._error_records if m.lower() != prog.mailbox.lower()
                ]
                if len(self._error_records) != before:
                    self._refresh_error_tab()
            if prog.status in ("running", "retrying", "paused", "completed", "failed"):
                row = self._mb_progress_rows.get(prog.mailbox)
                if row is None:
                    row = MailboxProgressRow(self.per_mb_scroll, prog.mailbox, prog.engine)
                    row.pack(fill="x", padx=4, pady=3)
                    self._mb_progress_rows[prog.mailbox] = row
                row.update_progress(prog)
            if self._progress_win is not None and self._progress_win.winfo_exists():
                self._progress_win.update_mailbox(prog)

        elif kind == "overall_progress":
            ov: OverallProgress = payload  # type: ignore[assignment]
            ratio = (
                ov.completed_mailboxes / ov.total_mailboxes
                if ov.total_mailboxes > 0
                else 0.0
            )
            self.overall_bar.set(min(1.0, ratio))
            state_txt = (
                "WAITING FOR CONTINUE — "
                if ov.waiting_for_continue
                else (
                    f"AUTO-RETRY PASS {ov.retry_pass} — "
                    if ov.retry_pass > 0
                    else (
                        "BATCH CAP REACHED — "
                        if ov.batch_limit_reached
                        else ("PAUSED — " if ov.paused else ("CANCELLING — " if ov.cancelled else ""))
                    )
                )
            )
            wave_prefix = f"Batch {ov.current_batch}/{ov.total_batches} • " if ov.total_batches > 0 else ""
            self.lbl_overall.configure(
                text=(
                    f"{state_txt}{wave_prefix}{ov.completed_mailboxes} / {ov.total_mailboxes} mailboxes  "
                    f"(Done: {ov.succeeded_mailboxes} • Skipped: {ov.skipped_done_mailboxes} • "
                    f"Pending: {ov.pending_mailboxes} • Failed: {ov.failed_mailboxes})"
                )
            )
            if ov.checkpoint_accounts > 0:
                cp_ratio = min(1.0, ov.cycle_backed_up / ov.checkpoint_accounts)
                self.quota_bar.set(cp_ratio)
                self.quota_bar.configure(progress_color=WARN_AMBER if cp_ratio >= 0.9 else TEAL_ACCENT)
                self.lbl_quota_bar.configure(
                    text=(
                        f"Cycle {ov.cycle_number}: {ov.cycle_backed_up} / {ov.checkpoint_accounts} accounts  •  "
                        f"{format_bytes(ov.total_bytes_written)} total"
                    )
                )
                self.kpi_quota.set_value(f"{ov.cycle_backed_up} / {ov.checkpoint_accounts} accts")
            elif ov.batch_limit_bytes > 0:
                q_ratio = min(1.0, ov.total_bytes_written / ov.batch_limit_bytes)
                self.quota_bar.set(q_ratio)
                pct = q_ratio * 100.0
                if q_ratio >= 0.9:
                    self.quota_bar.configure(progress_color=WARN_AMBER)
                self.lbl_quota_bar.configure(
                    text=f"{format_bytes(ov.total_bytes_written)} / {format_bytes(ov.batch_limit_bytes)} ({pct:.1f}%)"
                )
                self.kpi_quota.set_value(
                    f"{format_bytes(ov.total_bytes_written)} / {format_bytes(ov.batch_limit_bytes)}"
                )
            else:
                self.lbl_quota_bar.configure(
                    text=f"{format_bytes(ov.total_bytes_written)} downloaded (No limit)"
                )
                self.kpi_quota.set_value(f"{format_bytes(ov.total_bytes_written)} / Unlimited")
            if self._progress_win is not None and self._progress_win.winfo_exists():
                self._progress_win.update_overall(ov)

        elif kind == "log":
            msg_s = str(payload)
            self._append_log(msg_s)
            if self._progress_win is not None and self._progress_win.winfo_exists():
                self._progress_win.append_log(msg_s)

        elif kind == "selftest_done":
            ok, checks = payload  # type: ignore[misc]
            self.btn_header_selftest.configure(state="normal", text="Test PST")
            report = "\n".join(f"• {c}" for c in checks)
            self._append_log("[Self-Test] " + ("ALL CHECKS PASSED" if ok else "ISSUES DETECTED"))
            for c in checks:
                self._append_log(f"  {c}")
            if ok:
                messagebox.showinfo(
                    "PST Setup Self-Test Passed",
                    f"Everything is ready to export real .pst files on this PC:\n\n{report}",
                )
            else:
                messagebox.showwarning(
                    "PST Setup Self-Test Found an Issue",
                    f"Resolve the issue(s) below before exporting:\n\n{report}",
                )

        elif kind == "error":
            mb, err = payload  # type: ignore[misc]
            mb_s, err_s = str(mb), str(err)
            self._error_records = [
                (m, e) for m, e in self._error_records if m.lower() != mb_s.lower()
            ]
            self._error_records.append((mb_s, err_s))
            self._refresh_error_tab()

        elif kind == "gdrive_status_check":
            ok, msg = payload  # type: ignore[misc]
            if ok:
                self.btn_connect_gdrive.configure(
                    state="normal", text="GDrive Ready ✓", fg_color=SUCCESS_GREEN, hover_color=SUCCESS_GREEN_HOVER
                )
                self.lbl_gdrive_status.configure(text="Google Drive: Connected ✓ (syncing online records...)", text_color=SUCCESS_GREEN)
                # Silently import online Google Drive backup records so DONE vs PENDING skips already-uploaded accounts!
                self._sync_online_gdrive_records_clicked(interactive=False)
            else:
                self.btn_connect_gdrive.configure(
                    state="normal", text="Connect GDrive", fg_color=TEAL_ACCENT, hover_color=TEAL_ACCENT_HOVER
                )
                self.lbl_gdrive_status.configure(text="Google Drive: Not connected", text_color=WARN_AMBER)

        elif kind == "gdrive_online_sync_done":
            interactive, synced_n, total_online, total_bytes, err_msg = payload  # type: ignore[misc]
            self.btn_sync_gdrive_online.configure(state="normal", text="Sync Online")
            if err_msg:
                self.lbl_gdrive_status.configure(text="Google Drive: Connected ✓", text_color=SUCCESS_GREEN)
                if interactive:
                    messagebox.showwarning("Online Drive Sync Failed", str(err_msg))
            else:
                self.lbl_gdrive_status.configure(
                    text=f"Google Drive: Connected ✓ ({total_online} online • {format_bytes(total_bytes)})",
                    text_color=SUCCESS_GREEN,
                )
                if self._focus_mode_active and not (self.job_engine and self.job_engine.is_running):
                    self._select_pending(silent=True)
                else:
                    self._apply_mailbox_filter()
                if interactive:
                    messagebox.showinfo(
                        "Online Google Drive Records Synced",
                        f"Found {total_online} valid PST file(s) online in Google Drive ({format_bytes(total_bytes)}).\n"
                        f"Updated {synced_n} account(s) as DONE [GDrive ✓] in SQLite & _completed_accounts.json.\n\n"
                        "All already-uploaded accounts will be skipped automatically!",
                    )

        elif kind == "gdrive_connect_done":
            ok, msg = payload  # type: ignore[misc]
            if ok:
                self.btn_connect_gdrive.configure(
                    state="normal", text="GDrive Ready ✓", fg_color=SUCCESS_GREEN, hover_color=SUCCESS_GREEN_HOVER
                )
                self.lbl_gdrive_status.configure(text="Google Drive: Connected ✓", text_color=SUCCESS_GREEN)
                messagebox.showinfo("Google Drive Connected", str(msg))
            else:
                self.btn_connect_gdrive.configure(
                    state="normal", text="Connect GDrive", fg_color=TEAL_ACCENT, hover_color=TEAL_ACCENT_HOVER
                )
                self.lbl_gdrive_status.configure(text="Google Drive: Not connected", text_color=DANGER_RED)
                messagebox.showwarning("Google Drive Setup Incomplete", str(msg))

        elif kind == "gdrive_stats":
            st: UploadQueueStats = payload  # type: ignore[assignment]
            active_part = f" • Uploading: {st.active_file}" if st.active_file else ""
            lock_part = f" • {st.locked_count} awaiting unlock" if st.locked_count else ""
            err_part = f" • {st.failed_count} err" if st.failed_count else ""
            self.lbl_gdrive_status.configure(
                text=f"GDrive: {st.uploaded_count} uploaded ({format_bytes(st.freed_bytes)} freed) • {st.pending_count} queued{lock_part}{active_part}{err_part}",
                text_color=SUCCESS_GREEN if not st.failed_count else WARN_AMBER,
            )
            self._update_free_space_label()
            self._apply_mailbox_filter()

        elif kind == "sanitize_done":
            rep: SanitizationReport = payload  # type: ignore[assignment]
            self.btn_sanitize_dest.configure(state="normal", text="Sanitize")
            self._update_free_space_label()
            self._apply_mailbox_filter()
            extra = ""
            if rep.foreign_files_found:
                extra = (
                    f"\n\nNote: {len(rep.foreign_files_found)} unrecognized PST file(s) found "
                    "(left untouched — make sure no second tool is exporting simultaneously)."
                )
            messagebox.showinfo(
                "Workspace Sanitization Complete",
                rep.format_summary() + extra,
            )

        elif kind == "gdrive_manual_upload_done":
            st: UploadQueueStats = payload  # type: ignore[assignment]
            self.btn_upload_existing.configure(state="normal", text="Upload Now")
            self._server_guard.stop()
            self._update_free_space_label()
            self._apply_mailbox_filter()
            messagebox.showinfo(
                "Google Drive Upload Complete",
                f"Uploaded & verified: {st.uploaded_count} PST file(s) ({format_bytes(st.uploaded_bytes)})\n"
                f"Local disk space freed: {format_bytes(st.freed_bytes)}\n"
                f"Failed uploads (kept safe locally): {st.failed_count}"
                + (f"\nLast error: {st.last_error}" if st.last_error else ""),
            )

        elif kind == "test_email_done":
            ok, msg = payload  # type: ignore[misc]
            self.btn_test_email.configure(state="normal", text="Test Email")
            if ok:
                messagebox.showinfo("Test Status Email Sent", str(msg))
            else:
                messagebox.showwarning("Could Not Send Status Email", str(msg))

        elif kind == "checkpoint":
            cp: CheckpointInfo = payload  # type: ignore[assignment]
            self._active_checkpoint = cp
            self._apply_mailbox_filter()
            self._update_free_space_label()
            if self._hourly_reporter is not None:
                threading.Thread(
                    target=lambda: self._hourly_reporter.send_now("CHECKPOINT PAUSED"),  # type: ignore[union-attr]
                    daemon=True,
                ).start()
            self.btn_continue_cp.configure(
                state="normal",
                fg_color=SUCCESS_GREEN,
                hover_color=SUCCESS_GREEN_HOVER,
                text=f"▶ Cut Done — Continue Next {cp.checkpoint_limit or 100}",
            )
            self.lbl_overall.configure(
                text=(
                    f"CHECKPOINT (Cycle {cp.cycle_number}): {cp.backed_up_in_cycle} accounts backed up "
                    f"({format_bytes(cp.cycle_bytes_written)}) — Cut files & click Continue ({cp.remaining_pending} left)"
                )
            )
            if self._progress_win is not None and self._progress_win.winfo_exists():
                self._progress_win.show_checkpoint(cp)
            messagebox.showinfo(
                f"Checkpoint Reached — {cp.backed_up_in_cycle} Accounts Backed Up",
                f"Cycle {cp.cycle_number} complete!\n\n"
                f"• Accounts backed up in this cycle: {cp.backed_up_in_cycle}\n"
                f"• Size written in this cycle: {format_bytes(cp.cycle_bytes_written)}\n"
                f"• Total DONE overall: {cp.total_done_overall}\n"
                f"• Remaining PENDING: {cp.remaining_pending}\n\n"
                f"Next steps:\n"
                f"1. Cut/move the completed .pst files out of:\n   {cp.destination_dir}\n"
                f"   (All {cp.total_done_overall} completed accounts are safely saved in the database so they will NOT be re-downloaded.)\n"
                f"2. Click '▶ Cut Done — Continue Next {cp.checkpoint_limit or 100}' to resume the next batch of 10!",
            )

        elif kind == "complete":
            summary: RunSummary = payload  # type: ignore[assignment]
            self._active_checkpoint = None
            self.btn_continue_cp.configure(state="disabled", fg_color="gray45")
            self._server_guard.stop()
            if self._hourly_reporter is not None:
                rep = self._hourly_reporter
                self._hourly_reporter = None
                threading.Thread(
                    target=lambda: rep.stop(send_final_report=True, final_label=summary.status.upper()),
                    daemon=True,
                ).start()
            self._last_summary = summary
            self._current_run_log = summary.log_file
            if self._current_run_log:
                self.btn_open_run_log.configure(state="normal")
                self.lbl_log_file.configure(text=f"Latest run log: {Path(self._current_run_log).name}")

            failed_addrs = {r.mailbox.lower() for r in summary.failed}
            self._failed_mailboxes = [
                m for m in self._all_mailboxes if m.address.lower() in failed_addrs
            ]
            known = {m.address.lower() for m in self._failed_mailboxes}
            for r in summary.failed:
                if r.mailbox.lower() not in known:
                    self._failed_mailboxes.append(
                        MailboxInfo(address=r.mailbox, display_name=r.display_name)
                    )

            self._set_running_ui_state(False)
            self.btn_view_summary.configure(state="normal")
            self._apply_mailbox_filter()
            self._update_free_space_label()
            self._refresh_error_tab()
            self._refresh_kpi_cards(live_batch_bytes=summary.total_bytes)
            if self._progress_win is not None and self._progress_win.winfo_exists():
                self._progress_win.mark_finished(summary)

            SummaryDialog(
                self,
                summary,
                on_retry_failed=self._retry_failed_clicked,
                on_select_pending=self._select_pending,
            )

    # ------------------------------------------------------------------
    # Logging & Error Tab Helpers
    # ------------------------------------------------------------------
    def _append_log(self, message: str) -> None:
        stamp = datetime.now().strftime("%H:%M:%S")
        line = f"[{stamp}] {redact_secrets(message)}\n"
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", line)
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")

    def _refresh_error_tab(self) -> None:
        count = len(self._error_records)
        self.lbl_err_summary.configure(
            text=f"{count} mailbox error(s) recorded." if count else "No errors recorded."
        )
        self.txt_errors.configure(state="normal")
        self.txt_errors.delete("1.0", "end")
        for mb, err in self._error_records:
            self.txt_errors.insert("end", f"• {mb}\n  {err}\n\n")
        self.txt_errors.configure(state="disabled")
        if count > 0 and not (self.job_engine and self.job_engine.is_running):
            self.btn_retry_failed.configure(state="normal")
        else:
            self.btn_retry_failed.configure(state="disabled")

    # ------------------------------------------------------------------
    # Dialogs & Close
    # ------------------------------------------------------------------
    def _launch_classic_outlook_clicked(self) -> None:
        ok, msg = launch_classic_outlook()
        self._append_log(f"[Outlook] {msg}")
        if ok:
            self.lbl_login_status.configure(text=msg)
            messagebox.showinfo("Classic Outlook Launched", msg)
        else:
            messagebox.showwarning("Classic Outlook Not Found", msg)

    def _run_pst_self_test(self) -> None:
        dest_dir = Path(self.var_destination.get().strip() or r"C:\MailboxBackups")
        self.btn_header_selftest.configure(state="disabled", text="Testing...")
        self._append_log(f"Running PST Setup Self-Test (destination: {dest_dir})...")

        def _worker() -> None:
            ok, checks = self.outlook_exporter.run_self_test(dest_dir)
            self._ui_queue.put(("selftest_done", (ok, checks)))

        threading.Thread(target=_worker, daemon=True).start()

    def _open_delegation_dialog(self) -> None:
        op = (
            self._outlook_operator[1]
            if self._outlook_operator
            else (
                self.auth.current_account.username
                if self.auth.current_account
                else self.settings.operator_email
            )
        )
        selected = [
            mb.address
            for mb in self._all_mailboxes
            if mb.address.lower() in self._selected_addresses
        ]
        DelegationDialog(self, default_operator=op, selected_mailboxes=selected)

    def _open_settings(self) -> None:
        dlg = SettingsDialog(self, self.settings)
        self.wait_window(dlg)
        if dlg.result is not None:
            self.settings = dlg.result
            self.settings.save()
            self.var_batch_cap_gb.set(f"{self.settings.batch_limit_gb:g}")
            self.auth.reconfigure(
                tenant_id=self.settings.tenant_id,
                client_id=self.settings.client_id,
                request_extended_scopes=self.settings.request_extended_graph_scopes,
            )
            op_disp = self.settings.operator_email or "Auto-detect from Classic Outlook"
            self.lbl_login_tenant.configure(
                text=f"Tenant: {self.settings.tenant_id}   •   Operator: {op_disp}"
            )
            self._append_log(
                f"Saved settings (concurrency={self.settings.concurrent_mailboxes}, "
                f"batch_limit={self.settings.batch_limit_gb:g} GB, "
                f"page_size={self.settings.page_size}, retries={self.settings.retry_count})."
            )

    def _open_last_summary(self) -> None:
        if self._last_summary:
            SummaryDialog(
                self,
                self._last_summary,
                on_retry_failed=self._retry_failed_clicked,
                on_select_pending=self._select_pending,
            )

    def _show_about(self) -> None:
        messagebox.showinfo(
            f"About {APP_NAME}",
            f"{APP_NAME} v{APP_VERSION}\n\n"
            "Local, read-only Microsoft 365 mailbox backup tool for Microsoft 365 organizations.\n"
            "• Engine A: Genuine .pst export via Classic Outlook COM\n"
            "• Engine B: Direct RFC 822 .eml download via Microsoft Graph\n"
            "• Built-in Exchange Online Full Access Delegation tool\n"
            "• Configurable 600 GB batch stop limit with Done/Pending checkpoints\n"
            "• Zero telemetry — Microsoft endpoints only",
        )

    # ------------------------------------------------------------------
    # v2.2 Unattended Server Edition: Google Drive, Hourly Email & Server Guard
    # ------------------------------------------------------------------
    def _check_gdrive_status_async(self) -> None:
        def _worker() -> None:
            ok, msg = is_gdrive_connected()
            self._ui_queue.put(("gdrive_status_check", (ok, msg)))

        threading.Thread(target=_worker, daemon=True).start()

    def _connect_gdrive_clicked(self) -> None:
        folder_url = self.var_gdrive_folder.get().strip() or DEFAULT_GDRIVE_FOLDER_URL
        folder_id = parse_gdrive_folder_id(folder_url)
        if not folder_id:
            messagebox.showwarning(
                "Google Drive Folder Required",
                "Paste your Google Drive destination folder URL or Folder ID into the Google Drive box first.\n\n"
                "Example: https://drive.google.com/drive/folders/<FOLDER_ID>",
            )
            return
        self.btn_connect_gdrive.configure(state="disabled", text="Signing in...")
        self._append_log(
            f"[Google Drive] Starting setup for folder ID {folder_id} "
            "(browser sign-in will open)..."
        )

        def _worker() -> None:
            ok, msg = connect_gdrive_interactive(
                folder_url, on_log=lambda m: self._ui_queue.put(("log", m))
            )
            self._ui_queue.put(("gdrive_connect_done", (ok, msg)))

        threading.Thread(target=_worker, daemon=True).start()

    def _upload_existing_psts_clicked(self) -> None:
        dest_raw = self.var_destination.get().strip()
        if not dest_raw or not Path(dest_raw).exists():
            messagebox.showwarning("Folder Missing", "Choose an existing Destination folder first.")
            return
        gd_ok, gd_msg = is_gdrive_connected()
        if not gd_ok:
            if messagebox.askyesno(
                "Connect Google Drive First",
                f"{gd_msg}\n\nOpen Google Drive browser sign-in now?",
            ):
                self._connect_gdrive_clicked()
            return
        folder_url = self.var_gdrive_folder.get().strip() or DEFAULT_GDRIVE_FOLDER_URL
        if not parse_gdrive_folder_id(folder_url):
            messagebox.showwarning(
                "Google Drive Folder Required",
                "Paste your Google Drive destination folder URL or Folder ID first.",
            )
            return
        delete_local = self.var_gdrive_delete_local.get()
        self.btn_upload_existing.configure(state="disabled", text="Uploading...")
        if self.var_keep_awake.get():
            try:
                self._server_guard.start(hwnd=int(self.winfo_id()))
            except Exception:
                self._server_guard.start()

        def _worker() -> None:
            uploader = GoogleDriveUploader(
                state_store=self.state_store, folder_url_or_id=folder_url
            )
            q = GoogleDriveUploadQueue(
                uploader=uploader,
                destination_dir=Path(dest_raw),
                delete_after_verify=delete_local,
                on_log=lambda m: self._ui_queue.put(("log", m)),
                on_stats=lambda st: self._ui_queue.put(("gdrive_stats", st)),
            )
            self._upload_queue = q
            q.start()
            queued = q.enqueue_existing_completed_psts()
            if queued == 0:
                self._ui_queue.put(
                    ("log", f"[Google Drive] No 100%-complete .pst files waiting in '{dest_raw}'.")
                )
            q.stop_and_wait(drain=True)
            self._ui_queue.put(("gdrive_manual_upload_done", q.get_stats()))

        threading.Thread(target=_worker, daemon=True).start()

    def _sync_online_gdrive_records_clicked(self, interactive: bool = True) -> None:
        dest_str = self.var_destination.get().strip() or self.settings.last_destination or r"C:\MailboxBackups"
        dest_dir = Path(dest_str)
        folder_url = self.var_gdrive_folder.get().strip() or self.settings.gdrive_folder_url or DEFAULT_GDRIVE_FOLDER_URL
        if not parse_gdrive_folder_id(folder_url):
            if interactive:
                messagebox.showwarning(
                    "Google Drive Folder Required",
                    "Paste your Google Drive destination folder URL or Folder ID first.",
                )
            else:
                self.lbl_gdrive_status.configure(
                    text="Google Drive: Connected ✓ (enter folder URL to sync)",
                    text_color=SUCCESS_GREEN,
                )
            return
        self.btn_sync_gdrive_online.configure(state="disabled", text="Syncing...")
        if interactive:
            self._append_log("[Google Drive Online] Reading uploaded PST records from Google Drive to avoid duplicates...")

        def _worker() -> None:
            try:
                from src.cloud_manager_core import (
                    PROVIDER_GDRIVE,
                    CloudStorageClient,
                    sync_ledger_from_drive,
                )

                ok_conn, conn_msg = is_gdrive_connected()
                if not ok_conn:
                    self._ui_queue.put(("gdrive_online_sync_done", (interactive, 0, 0, 0, conn_msg)))
                    return
                client = CloudStorageClient(
                    state_store=self.state_store,
                    provider=PROVIDER_GDRIVE,
                    gdrive_folder_url=folder_url,
                )
                inv = client.inspect_remote_inventory(include_quota=False)
                if inv.error:
                    self._ui_queue.put(("gdrive_online_sync_done", (interactive, 0, 0, 0, inv.error)))
                    return
                synced = sync_ledger_from_drive(
                    inv,
                    dest_dir,
                    self.state_store,
                    on_log=lambda m: self._ui_queue.put(("log", m)),
                )
                valid_cnt = len(inv.valid_files) + len(inv.duplicate_files)
                self._ui_queue.put(("gdrive_online_sync_done", (interactive, synced, valid_cnt, inv.total_bytes, "")))
            except Exception as exc:
                self._ui_queue.put(("gdrive_online_sync_done", (interactive, 0, 0, 0, str(exc))))

        threading.Thread(target=_worker, daemon=True).start()

    def _run_server_diagnostics_bg(self) -> None:
        notes = diagnose_server_restart_risks()
        self._server_notes = notes
        for note in notes:
            self._ui_queue.put(("log", f"[Server Health] {note}"))

    def _build_status_snapshot(self, event_type: str) -> StatusSnapshot:
        states = self.state_store.get_all_mailbox_states()
        total = max(len(self._all_mailboxes), len(states))
        done = sum(1 for st in states.values() if st.status_tag == "done")
        failed = sum(1 for st in states.values() if st.status_tag == "failed")
        uploaded_db = sum(1 for st in states.values() if st.gdrive_uploaded)
        pending = max(0, total - done - failed)

        dest_str = self.var_destination.get().strip() or self.settings.last_destination or ""
        free_b, total_b = get_disk_usage_safe(dest_str) if dest_str else (0, 0)

        telem = self.job_engine.get_live_telemetry() if self.job_engine else {}
        u_stats = self._upload_queue.get_stats() if self._upload_queue else UploadQueueStats()
        elapsed = (
            max(0.0, time.monotonic() - self._run_started_mono)
            if self._run_started_mono > 0
            else 0.0
        )

        recent_comp = list(telem.get("recent_completed") or [])
        if u_stats.recent_uploaded:
            recent_comp = recent_comp[-5:] + [f"[GDrive ✓] {x}" for x in u_stats.recent_uploaded[-5:]]

        res_summary = ""
        try:
            snap_res = self._resource_manager.sample_snapshot(
                destination_dir=Path(dest_str) if dest_str else None,
                probe_network=False,
            )
            res_summary = snap_res.format_compact()
        except Exception:
            res_summary = ""

        return StatusSnapshot(
            event_type=event_type,
            server_name=socket.gethostname(),
            operator_email=self._resolve_operator_email(),
            destination_dir=dest_str,
            total_mailboxes=total,
            done_total=done,
            pending_total=pending,
            failed_total=failed,
            uploaded_gdrive_total=max(uploaded_db, u_stats.uploaded_count),
            upload_queue_pending=u_stats.pending_count + u_stats.locked_count,
            upload_active_file=u_stats.active_file,
            upload_freed_bytes=u_stats.freed_bytes,
            upload_failed_count=u_stats.failed_count,
            current_batch=int(telem.get("current_batch") or 0),
            total_batches=int(telem.get("total_batches") or 0),
            active_mailbox=str(telem.get("active_mailbox") or ""),
            phase_label=str(telem.get("phase_label") or ("Active" if (self.job_engine and self.job_engine.is_running) else "Idle")),
            elapsed_seconds=elapsed,
            free_disk_bytes=free_b,
            total_disk_bytes=total_b,
            resource_summary=res_summary,
            recent_completed=recent_comp,
            recent_errors=list(telem.get("recent_errors") or [f"{m}: {e[:120]}" for m, e in self._error_records[-8:]]),
            server_notes=list(self._server_notes),
        )

    def _sanitize_workspace_clicked(self) -> None:
        if self.job_engine and self.job_engine.is_running:
            messagebox.showinfo(
                "Export Active",
                "Wait for or pause/stop the active export before running manual folder sanitization.",
            )
            return
        dest_str = self.var_destination.get().strip() or self.settings.last_destination
        if not dest_str:
            messagebox.showwarning("Choose Destination", "Select a destination backup folder first.")
            return
        dest_dir = Path(dest_str)
        self.btn_sanitize_dest.configure(state="disabled", text="Cleaning...")
        self._append_log(f"[Sanitize] Running destination, temp & Outlook PST mount sanitization on '{dest_dir}'...")

        def _worker() -> None:
            detached = 0
            try:
                detached = self.outlook_exporter.sanitize_outlook_mounted_psts(
                    dest_dir, on_log=lambda m: self._ui_queue.put(("log", m))
                )
            except Exception:
                detached = 0
            rep = self.state_store.sanitize_destination_folder(
                dest_dir, on_log=lambda m: self._ui_queue.put(("log", m))
            )
            rep.outlook_psts_detached = detached
            try:
                self.state_store.scan_destination_for_existing_backups(dest_dir, recursive=True)
            except Exception:
                pass
            self._ui_queue.put(("sanitize_done", rep))

        threading.Thread(target=_worker, daemon=True).start()

    def _send_test_status_email_clicked(self) -> None:
        to_addr = self.var_email_to.get().strip() or DEFAULT_STATUS_EMAIL_TO
        if not to_addr or "@" not in to_addr:
            messagebox.showwarning(
                "Recipient Email Required",
                "Enter a destination email address for status reports first (e.g. alerts@yourdomain.com).",
            )
            return
        self.btn_test_email.configure(state="disabled", text="Sending...")
        self._append_log(f"[Hourly Email] Sending test status report via Outlook to {to_addr}...")

        def _worker() -> None:
            rep = HourlyStatusReporter(
                to_email=to_addr,
                interval_minutes=self.settings.status_email_interval_minutes,
                snapshot_provider=self._build_status_snapshot,
                on_log=lambda m: self._ui_queue.put(("log", m)),
            )
            ok, msg = rep.send_now("TEST REPORT")
            self._ui_queue.put(("test_email_done", (ok, msg)))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_close(self) -> None:
        if self.job_engine and self.job_engine.is_running:
            if not messagebox.askyesno(
                "Export Still Running",
                "An export is still running. Cancel cleanly and exit?",
            ):
                return
            self.job_engine.cancel()
        if self._hourly_reporter is not None:
            self._hourly_reporter.stop(send_final_report=False)
            self._hourly_reporter = None
        self._resource_manager.restore_normal_priorities()
        self._server_guard.stop()
        self.destroy()


def run_app() -> int:
    app = MainWindow()
    app.mainloop()
    return 0
