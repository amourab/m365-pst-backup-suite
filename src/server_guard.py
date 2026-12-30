"""Windows Server keep-awake, shutdown-deferral guard, and unexpected-restart diagnostics.

While PST exports or Google Drive uploads are running:
1. Calls kernel32.SetThreadExecutionState(ES_CONTINUOUS | ES_SYSTEM_REQUIRED | ES_AWAYMODE_REQUIRED)
   and refreshes it every 60s so Windows never sleeps, hibernates, or suspends idle background work.
2. Registers an official Windows ShutdownBlockReasonCreate() on the main application HWND so
   Windows defers non-forced Windows Update / idle restarts and displays why the backup is active.
3. Inspects Windows Update pending-reboot flags, Windows Server Evaluation edition status, and
   recent System Event Log restart events (1074 / 6008 / 41) so the operator sees *why* the server
   restarted previously.
"""

from __future__ import annotations

import logging
import os
import socket
import subprocess
import threading
from typing import Callable, Optional

logger = logging.getLogger("m365_pst.server_guard")

# Win32 SetThreadExecutionState flags
ES_CONTINUOUS = 0x80000000
ES_SYSTEM_REQUIRED = 0x00000001
ES_DISPLAY_REQUIRED = 0x00000002
ES_AWAYMODE_REQUIRED = 0x00000040

# Win32 Kernel PowerRequestType values (supports Windows 10/11 Modern Standby S0ix!)
POWER_REQUEST_SYSTEM_REQUIRED = 1
POWER_REQUEST_AWAYMODE_REQUIRED = 2
POWER_REQUEST_EXECUTION_REQUIRED = 3

_CREATE_NO_WINDOW = 0x08000000 if os.name == "nt" else 0


def check_ac_power_status() -> tuple[Optional[bool], int, bool]:
    """Return (on_ac_power_or_None, battery_percent, battery_saver_on) via Win32 GetSystemPowerStatus."""
    if os.name != "nt":
        return None, -1, False
    try:
        import ctypes
        from ctypes import wintypes

        class SYSTEM_POWER_STATUS(ctypes.Structure):
            _fields_ = [
                ("ACLineStatus", ctypes.c_ubyte),
                ("BatteryFlag", ctypes.c_ubyte),
                ("BatteryLifePercent", ctypes.c_ubyte),
                ("SystemStatusFlag", ctypes.c_ubyte),
                ("BatteryLifeTime", wintypes.DWORD),
                ("BatteryFullLifeTime", wintypes.DWORD),
            ]

        st = SYSTEM_POWER_STATUS()
        if ctypes.windll.kernel32.GetSystemPowerStatus(ctypes.byref(st)):
            ac = True if st.ACLineStatus == 1 else (False if st.ACLineStatus == 0 else None)
            pct = int(st.BatteryLifePercent) if st.BatteryLifePercent <= 100 else -1
            saver = bool(st.SystemStatusFlag == 1)
            return ac, pct, saver
    except Exception:
        pass
    return None, -1, False


class ServerKeepAwakeGuard:
    """Prevents Windows sleep/Modern Standby/hibernate and registers an official Windows shutdown block."""

    def __init__(
        self,
        reason: str = "Microsoft 365 Mailbox PST backup in progress — do not shut down, sleep, or restart until complete.",
        on_log: Optional[Callable[[str], None]] = None,
    ) -> None:
        self.reason = reason
        self._on_log = on_log
        self._active = False
        self._hwnd: Optional[int] = None
        self._power_req_handle: Optional[int] = None
        self._power_req_types: list[int] = []
        self._stop_event = threading.Event()
        self._thread: Optional[threading.Thread] = None
        self._lock = threading.RLock()

    def _log(self, msg: str) -> None:
        logger.info(msg)
        if self._on_log:
            self._on_log(msg)

    @property
    def is_active(self) -> bool:
        return self._active

    def _apply_execution_state(self, prevent_sleep: bool) -> bool:
        if os.name != "nt":
            return False
        try:
            import ctypes

            flags = (
                ES_CONTINUOUS | ES_SYSTEM_REQUIRED | ES_AWAYMODE_REQUIRED
                if prevent_sleep
                else ES_CONTINUOUS
            )
            res = ctypes.windll.kernel32.SetThreadExecutionState(flags)
            if res == 0 and prevent_sleep:
                # Some Windows Server SKUs don't support ES_AWAYMODE_REQUIRED; fall back cleanly
                res = ctypes.windll.kernel32.SetThreadExecutionState(
                    ES_CONTINUOUS | ES_SYSTEM_REQUIRED
                )
            return bool(res)
        except Exception as exc:
            logger.debug("SetThreadExecutionState failed: %s", exc)
            return False

    def _set_shutdown_block(self, hwnd: Optional[int], enable: bool) -> bool:
        if os.name != "nt" or not hwnd:
            return False
        try:
            import ctypes

            user32 = ctypes.windll.user32
            kernel32 = ctypes.windll.kernel32
            if enable:
                try:
                    kernel32.SetProcessShutdownParameters(0x3FF, 0)
                except Exception:
                    pass
                user32.ShutdownBlockReasonCreate.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p]
                user32.ShutdownBlockReasonCreate.restype = ctypes.c_bool
                return bool(user32.ShutdownBlockReasonCreate(ctypes.c_void_p(hwnd), self.reason))
            else:
                user32.ShutdownBlockReasonDestroy.argtypes = [ctypes.c_void_p]
                user32.ShutdownBlockReasonDestroy.restype = ctypes.c_bool
                return bool(user32.ShutdownBlockReasonDestroy(ctypes.c_void_p(hwnd)))
        except Exception as exc:
            logger.debug("ShutdownBlockReason call failed: %s", exc)
            return False

    def _acquire_kernel_power_requests(self) -> list[int]:
        """Register official Windows Kernel Power Requests (works on Windows 10/11 Modern Standby S0ix!)."""
        if os.name != "nt":
            return []
        try:
            import ctypes
            from ctypes import wintypes

            class REASON_CONTEXT(ctypes.Structure):
                _fields_ = [
                    ("Version", wintypes.DWORD),
                    ("Flags", wintypes.DWORD),
                    ("SimpleReasonString", wintypes.LPWSTR),
                ]

            kernel32 = ctypes.windll.kernel32
            kernel32.PowerCreateRequest.argtypes = [ctypes.POINTER(REASON_CONTEXT)]
            kernel32.PowerCreateRequest.restype = ctypes.c_void_p
            kernel32.PowerSetRequest.argtypes = [ctypes.c_void_p, wintypes.DWORD]
            kernel32.PowerSetRequest.restype = wintypes.BOOL

            ctx = REASON_CONTEXT(Version=0, Flags=1, SimpleReasonString=self.reason)
            handle = kernel32.PowerCreateRequest(ctypes.byref(ctx))
            invalid_val = ctypes.c_void_p(-1).value
            if not handle or handle == invalid_val:
                return []

            acquired: list[int] = []
            for req_type in (
                POWER_REQUEST_SYSTEM_REQUIRED,
                POWER_REQUEST_EXECUTION_REQUIRED,
                POWER_REQUEST_AWAYMODE_REQUIRED,
            ):
                try:
                    if kernel32.PowerSetRequest(ctypes.c_void_p(handle), req_type):
                        acquired.append(req_type)
                except Exception:
                    continue
            if acquired:
                self._power_req_handle = int(handle)
                self._power_req_types = acquired
                return acquired
            try:
                kernel32.CloseHandle(ctypes.c_void_p(handle))
            except Exception:
                pass
        except Exception as exc:
            logger.debug("PowerCreateRequest/PowerSetRequest failed: %s", exc)
        return []

    def _release_kernel_power_requests(self) -> None:
        if os.name != "nt" or not self._power_req_handle:
            return
        try:
            import ctypes
            from ctypes import wintypes

            kernel32 = ctypes.windll.kernel32
            kernel32.PowerClearRequest.argtypes = [ctypes.c_void_p, wintypes.DWORD]
            kernel32.PowerClearRequest.restype = wintypes.BOOL
            h = ctypes.c_void_p(self._power_req_handle)
            for req_type in self._power_req_types:
                try:
                    kernel32.PowerClearRequest(h, req_type)
                except Exception:
                    pass
            try:
                kernel32.CloseHandle(h)
            except Exception:
                pass
        except Exception as exc:
            logger.debug("PowerClearRequest failed: %s", exc)
        finally:
            self._power_req_handle = None
            self._power_req_types = []

    def start(self, hwnd: Optional[int] = None) -> None:
        """Activate 4-layer anti-sleep, Modern Standby kernel power request & shutdown-block protection."""
        with self._lock:
            if self._active:
                return
            self._hwnd = hwnd
            self._stop_event.clear()
            self._active = True

            ok_exec = self._apply_execution_state(True)
            ok_block = self._set_shutdown_block(hwnd, True)
            pwr_reqs = self._acquire_kernel_power_requests()

            def _keepalive_loop() -> None:
                while not self._stop_event.wait(30.0):
                    self._apply_execution_state(True)

            self._thread = threading.Thread(
                target=_keepalive_loop, name="m365-keepawake", daemon=True
            )
            self._thread.start()
            self._log(
                f"[Power & Anti-Shutdown Guard] Active on '{socket.gethostname()}' "
                f"(prevent-sleep={'ON' if ok_exec else 'N/A'}, "
                f"modern-standby-lock={'ON' if pwr_reqs else 'N/A'}, "
                f"shutdown-block={'ON' if ok_block else 'N/A'})."
            )
            on_ac, batt_pct, saver = check_ac_power_status()
            if on_ac is False:
                self._log(
                    f"[Power Guard WARNING] This PC is running on BATTERY ({batt_pct}% left). "
                    "Plug in AC power immediately so low battery cannot shut down the computer mid-export!"
                )
            if saver:
                self._log(
                    "[Power Guard WARNING] Windows Battery Saver is ON (throttles CPU & background work). "
                    "Turn Battery Saver OFF for full workstation download speed."
                )

    def stop(self) -> None:
        """Release sleep prevention, kernel power requests & shutdown block cleanly."""
        with self._lock:
            if not self._active:
                return
            self._active = False
            self._stop_event.set()
            self._release_kernel_power_requests()
            self._set_shutdown_block(self._hwnd, False)
            self._apply_execution_state(False)
            self._hwnd = None
            self._log("[Power & Anti-Shutdown Guard] Released sleep prevention, Modern Standby lock & shutdown block.")


def diagnose_server_restart_risks() -> list[str]:
    """Inspect read-only Windows indicators for why a server restarts unexpectedly.

    Checks:
    1. Windows Server Evaluation edition (auto-reboots every 1 hour after 180-day trial expires!).
    2. Windows Update RebootRequired / Pending reboot flags.
    3. Recent System Event Log shutdown/restart reasons (Event IDs 1074, 6008, 41).
    """
    findings: list[str] = []
    if os.name != "nt":
        return ["Non-Windows host — server restart diagnostics skipped."]

    try:
        import winreg

        # 1. Check Windows Edition (detect Windows Server Evaluation!)
        try:
            with winreg.OpenKey(
                winreg.HKEY_LOCAL_MACHINE,
                r"SOFTWARE\Microsoft\Windows NT\CurrentVersion",
            ) as k:
                prod, _ = winreg.QueryValueEx(k, "ProductName")
                edition, _ = winreg.QueryValueEx(k, "EditionID")
                if "eval" in str(prod).lower() or "eval" in str(edition).lower():
                    findings.append(
                        f"WARNING: Running '{prod}' ({edition}). Expired Windows Server Evaluation "
                        "installations automatically force a hard reboot every 60 minutes (wlms.exe) "
                        "that no app can block. Check 'slmgr /dlv' and activate or run 'slmgr /rearm'."
                    )
        except OSError:
            pass

        # 2. Check Windows Update pending reboot flag
        reboot_keys = [
            r"SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired",
            r"SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending",
        ]
        for rk in reboot_keys:
            try:
                with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, rk):
                    findings.append(
                        "WARNING: Windows Update has a pending reboot scheduled on this server. "
                        "Pause Windows Updates (Settings -> Windows Update -> Pause for 1 week) "
                        "or set Active Hours so Windows does not force an overnight restart."
                    )
                    break
            except OSError:
                continue
    except Exception:
        pass

    # 3. Query last 3 shutdown/reboot events from System Event Log (read-only, fast)
    try:
        ps = (
            "$evts = Get-WinEvent -FilterHashtable @{LogName='System'; Id=1074,6008,41} "
            "-MaxEvents 3 -ErrorAction SilentlyContinue; "
            "foreach ($e in $evts) { "
            "$msg = ($e.Message -replace '[\\r\\n]+',' ').Trim(); "
            "if ($msg.Length -gt 160) { $msg = $msg.Substring(0,160) + '...' }; "
            "Write-Output ($e.TimeCreated.ToString('yyyy-MM-dd HH:mm') + ' [ID ' + $e.Id + '] ' + $msg) }"
        )
        res = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", ps],
            capture_output=True,
            text=True,
            timeout=12,
            creationflags=_CREATE_NO_WINDOW,
        )
        for line in (res.stdout or "").splitlines():
            clean = line.strip()
            if clean:
                findings.append(f"Recent server restart event: {clean}")
    except Exception:
        pass

    if not findings:
        findings.append("OK: No pending Windows Update reboot or Evaluation-edition warning detected.")
    return findings
