"""Network, CPU, memory, and disk resource management for high-speed unattended PST backups.

Pure stdlib + Windows Win32 API (ctypes) — zero external dependencies, 100% reversible:
1. CPU & I/O Priority Management:
   - Boosts Classic OUTLOOK.EXE and M365-PST-Downloader to ABOVE_NORMAL_PRIORITY_CLASS during
     active PST exports so MAPI/PST writes never stall behind background Windows services.
   - Runs background rclone.exe Google Drive uploads at BELOW_NORMAL_PRIORITY_CLASS so uploads
     never starve Exchange Online downloads or local disk IOPS.
   - Restores NORMAL_PRIORITY_CLASS cleanly on shutdown/completion.
2. Adaptive Network & Disk Contention Control:
   - Tracks whether Outlook is actively downloading so Google Drive uploads automatically use a
     polite bandwidth limit (default 15M) during active exports, then ramp up to UNLIMITED speed
     during idle/drain/low-disk phases.
   - Probes outlook.office365.com:443 TCP latency and pauses cleanly if network drops instead of
     burning through retries and falsely failing mailboxes.
3. Memory & Disk Space Protection:
   - Reads live system RAM and OUTLOOK.EXE working set via Win32 GlobalMemoryStatusEx /
     GetProcessMemoryInfo (sub-millisecond, zero subprocess overhead).
   - Flags when OUTLOOK.EXE exceeds memory threshold (default 1,800 MB) so JobEngine can cleanly
     recycle Outlook between mailboxes/batches, reclaiming leaked MAPI heap & releasing PST locks.
   - Detects low destination disk space (< 15 GB free) and pauses new exports while Google Drive
     flushes and deletes completed PSTs until free space recovers.
"""

from __future__ import annotations

import logging
import os
import shutil
import socket
import tempfile
import threading
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Optional

from src.config import format_bytes

logger = logging.getLogger("m365_pst.resources")

# Win32 Process Priority Classes
NORMAL_PRIORITY_CLASS = 0x00000020
BELOW_NORMAL_PRIORITY_CLASS = 0x00004000
ABOVE_NORMAL_PRIORITY_CLASS = 0x00008000
HIGH_PRIORITY_CLASS = 0x00000080

PROCESS_SET_INFORMATION = 0x0200
PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
PROCESS_VM_READ = 0x0010
TH32CS_SNAPPROCESS = 0x00000002
PROCESS_POWER_THROTTLING = 4
PROCESS_POWER_THROTTLING_EXECUTION_SPEED = 0x1
PROCESS_POWER_THROTTLING_IGNORE_TIMER_RESOLUTION = 0x4
HIGH_PERF_POWER_SCHEME_GUID = "8c5e7fda-e8bf-4a96-9a85-a6e23a8c635c"

EXCHANGE_PROBE_HOSTS = (
    ("outlook.office365.com", 443),
    ("login.microsoftonline.com", 443),
)


@dataclass
class ResourceSnapshot:
    """Point-in-time server compute, memory, disk, and Exchange network health."""

    ram_used_pct: float = 0.0
    ram_avail_mb: float = 0.0
    ram_total_mb: float = 0.0
    outlook_ram_mb: float = 0.0
    outlook_pid: int = 0
    disk_free_bytes: int = 0
    disk_total_bytes: int = 0
    exchange_reachable: bool = True
    exchange_latency_ms: float = 0.0

    def format_compact(self) -> str:
        parts: list[str] = []
        if self.ram_total_mb > 0:
            parts.append(f"RAM {self.ram_used_pct:.0f}% ({self.ram_avail_mb / 1024:.1f} GB free)")
        if self.outlook_ram_mb > 0:
            parts.append(f"Outlook {self.outlook_ram_mb:.0f} MB")
        if self.disk_total_bytes > 0:
            parts.append(f"Disk {format_bytes(self.disk_free_bytes)} free")
        if self.exchange_reachable:
            if self.exchange_latency_ms > 0:
                parts.append(f"Exchange {self.exchange_latency_ms:.0f} ms")
            else:
                parts.append("Exchange OK")
        else:
            parts.append("Exchange OFFLINE")
        return " | ".join(parts) if parts else "Resources OK"


def get_system_memory_info() -> tuple[float, float, float]:
    """Return (used_percent, available_mb, total_mb) via Win32 GlobalMemoryStatusEx."""
    if os.name != "nt":
        return 0.0, 0.0, 0.0
    try:
        import ctypes

        class MEMORYSTATUSEX(ctypes.Structure):
            _fields_ = [
                ("dwLength", ctypes.c_ulong),
                ("dwMemoryLoad", ctypes.c_ulong),
                ("ullTotalPhys", ctypes.c_ulonglong),
                ("ullAvailPhys", ctypes.c_ulonglong),
                ("ullTotalPageFile", ctypes.c_ulonglong),
                ("ullAvailPageFile", ctypes.c_ulonglong),
                ("ullTotalVirtual", ctypes.c_ulonglong),
                ("ullAvailVirtual", ctypes.c_ulonglong),
                ("ullAvailExtendedVirtual", ctypes.c_ulonglong),
            ]

        stat = MEMORYSTATUSEX()
        stat.dwLength = ctypes.sizeof(MEMORYSTATUSEX)
        if ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(stat)):
            mb = 1024.0 * 1024.0
            return (
                float(stat.dwMemoryLoad),
                float(stat.ullAvailPhys) / mb,
                float(stat.ullTotalPhys) / mb,
            )
    except Exception as exc:
        logger.debug("GlobalMemoryStatusEx failed: %s", exc)
    return 0.0, 0.0, 0.0


def find_process_pids(image_name: str) -> list[int]:
    """Return PIDs matching image_name (case-insensitive) via Win32 Toolhelp snapshot (< 2ms)."""
    if os.name != "nt":
        return []
    target = (image_name or "").strip().lower()
    if not target:
        return []
    pids: list[int] = []
    try:
        import ctypes
        from ctypes import wintypes

        class PROCESSENTRY32W(ctypes.Structure):
            _fields_ = [
                ("dwSize", wintypes.DWORD),
                ("cntUsage", wintypes.DWORD),
                ("th32ProcessID", wintypes.DWORD),
                ("th32DefaultHeapID", ctypes.c_size_t),
                ("th32ModuleID", wintypes.DWORD),
                ("cntThreads", wintypes.DWORD),
                ("th32ParentProcessID", wintypes.DWORD),
                ("pcPriClassBase", ctypes.c_long),
                ("dwFlags", wintypes.DWORD),
                ("szExeFile", wintypes.WCHAR * 260),
            ]

        kernel32 = ctypes.windll.kernel32
        snap = kernel32.CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0)
        if snap == ctypes.c_void_p(-1).value or not snap:
            return []
        try:
            entry = PROCESSENTRY32W()
            entry.dwSize = ctypes.sizeof(PROCESSENTRY32W)
            if kernel32.Process32FirstW(snap, ctypes.byref(entry)):
                while True:
                    if str(entry.szExeFile).strip().lower() == target:
                        pids.append(int(entry.th32ProcessID))
                    if not kernel32.Process32NextW(snap, ctypes.byref(entry)):
                        break
        finally:
            kernel32.CloseHandle(snap)
    except Exception as exc:
        logger.debug("find_process_pids(%s) failed: %s", image_name, exc)
    return pids


def get_process_working_set_mb(pid: int) -> float:
    """Return WorkingSetSize in MB for a Windows PID via GetProcessMemoryInfo."""
    if os.name != "nt" or pid <= 0:
        return 0.0
    try:
        import ctypes
        from ctypes import wintypes

        class PROCESS_MEMORY_COUNTERS(ctypes.Structure):
            _fields_ = [
                ("cb", wintypes.DWORD),
                ("PageFaultCount", wintypes.DWORD),
                ("PeakWorkingSetSize", ctypes.c_size_t),
                ("WorkingSetSize", ctypes.c_size_t),
                ("QuotaPeakPagedPoolUsage", ctypes.c_size_t),
                ("QuotaPagedPoolUsage", ctypes.c_size_t),
                ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t),
                ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
                ("PagefileUsage", ctypes.c_size_t),
                ("PeakPagefileUsage", ctypes.c_size_t),
            ]

        kernel32 = ctypes.windll.kernel32
        psapi = ctypes.windll.psapi
        h_proc = kernel32.OpenProcess(
            PROCESS_QUERY_LIMITED_INFORMATION | PROCESS_VM_READ, False, int(pid)
        )
        if not h_proc:
            return 0.0
        try:
            counters = PROCESS_MEMORY_COUNTERS()
            counters.cb = ctypes.sizeof(PROCESS_MEMORY_COUNTERS)
            if psapi.GetProcessMemoryInfo(h_proc, ctypes.byref(counters), counters.cb):
                return float(counters.WorkingSetSize) / (1024.0 * 1024.0)
        finally:
            kernel32.CloseHandle(h_proc)
    except Exception as exc:
        logger.debug("GetProcessMemoryInfo(%s) failed: %s", pid, exc)
    return 0.0


def set_process_priority(pid: int, priority_class: int) -> bool:
    """Set Win32 process scheduling priority class cleanly (no admin required for own-user processes)."""
    if os.name != "nt" or pid <= 0:
        return False
    try:
        import ctypes

        kernel32 = ctypes.windll.kernel32
        h_proc = kernel32.OpenProcess(PROCESS_SET_INFORMATION, False, int(pid))
        if not h_proc:
            return False
        try:
            return bool(kernel32.SetPriorityClass(h_proc, int(priority_class)))
        finally:
            kernel32.CloseHandle(h_proc)
    except Exception as exc:
        logger.debug("SetPriorityClass(%s) failed: %s", pid, exc)
        return False


def disable_process_power_throttling(pid: int, disable: bool = True) -> bool:
    """Disable Windows 11 EcoQoS / background CPU throttling so Outlook & Exporter stay on full P-cores."""
    if os.name != "nt" or pid <= 0:
        return False
    try:
        import ctypes
        from ctypes import wintypes

        class PROCESS_POWER_THROTTLING_STATE(ctypes.Structure):
            _fields_ = [
                ("Version", wintypes.DWORD),
                ("ControlMask", wintypes.DWORD),
                ("StateMask", wintypes.DWORD),
            ]

        kernel32 = ctypes.windll.kernel32
        if not hasattr(kernel32, "SetProcessInformation"):
            return False
        h_proc = kernel32.OpenProcess(PROCESS_SET_INFORMATION, False, int(pid))
        if not h_proc:
            return False
        try:
            mask = PROCESS_POWER_THROTTLING_EXECUTION_SPEED | PROCESS_POWER_THROTTLING_IGNORE_TIMER_RESOLUTION
            state = PROCESS_POWER_THROTTLING_STATE(
                Version=1,
                ControlMask=mask if disable else 0,
                StateMask=0,
            )
            return bool(
                kernel32.SetProcessInformation(
                    h_proc,
                    PROCESS_POWER_THROTTLING,
                    ctypes.byref(state),
                    ctypes.sizeof(state),
                )
            )
        finally:
            kernel32.CloseHandle(h_proc)
    except Exception as exc:
        logger.debug("SetProcessInformation(PowerThrottling, %s) failed: %s", pid, exc)
        return False


def get_outlook_memory_mb() -> tuple[int, float]:
    """Return (primary_outlook_pid, total_working_set_mb) across running OUTLOOK.EXE processes."""
    pids = find_process_pids("outlook.exe")
    if not pids:
        return 0, 0.0
    total_mb = sum(get_process_working_set_mb(p) for p in pids)
    return pids[0], total_mb


def check_exchange_network(timeout_seconds: float = 3.0) -> tuple[bool, float, str]:
    """Fast TCP probe to Microsoft 365 Exchange Online endpoints; returns (reachable, latency_ms, detail)."""
    last_err = ""
    for host, port in EXCHANGE_PROBE_HOSTS:
        t0 = time.monotonic()
        try:
            with socket.create_connection((host, port), timeout=timeout_seconds):
                rtt_ms = (time.monotonic() - t0) * 1000.0
                return True, rtt_ms, f"{host}:{port} reachable ({rtt_ms:.0f} ms)"
        except OSError as exc:
            last_err = f"{host}:{port}: {exc}"
    return False, 0.0, f"Exchange Online unreachable ({last_err})"


def clean_stale_temp_artifacts(max_age_seconds: float = 7200.0) -> tuple[int, int]:
    """Remove abandoned m365_pst_* / m365_exo_* temp items older than max_age_seconds from %TEMP%.

    Returns (items_removed, bytes_freed). Never touches active run temp directories.
    """
    removed = 0
    freed = 0
    now = time.time()
    try:
        tmp_root = Path(tempfile.gettempdir())
        for entry in tmp_root.iterdir():
            name_l = entry.name.lower()
            if not (
                name_l.startswith("m365_pst_")
                or name_l.startswith("m365_exo_bridge_")
                or name_l.startswith("m365_exo_list_")
                or name_l.startswith("m365_rclone_")
            ):
                continue
            try:
                st = entry.stat()
                if (now - st.st_mtime) < max_age_seconds:
                    continue
                if entry.is_dir():
                    dir_sz = sum(
                        f.stat().st_size for f in entry.rglob("*") if f.is_file()
                    )
                    shutil.rmtree(entry, ignore_errors=False)
                    removed += 1
                    freed += dir_sz
                elif entry.is_file():
                    sz = st.st_size
                    entry.unlink()
                    removed += 1
                    freed += sz
            except OSError:
                continue
    except OSError:
        pass
    return removed, freed


class ResourceManager:
    """Coordinates CPU priority, Outlook RAM recycling, network health, and adaptive disk/bandwidth pacing."""

    def __init__(
        self,
        boost_enabled: bool = True,
        gdrive_bwlimit_during_export: str = "15M",
        outlook_recycle_ram_mb: float = 2800.0,
        min_free_disk_gb: float = 15.0,
        high_power_mode: bool = True,
        on_log: Optional[Callable[[str], None]] = None,
        network_probe_fn: Optional[Callable[[], tuple[bool, float, str]]] = None,
        disk_usage_fn: Optional[Callable[[str], tuple[int, int, int]]] = None,
    ) -> None:
        self.boost_enabled = bool(boost_enabled)
        self.gdrive_bwlimit_during_export = (gdrive_bwlimit_during_export or "15M").strip()
        self.outlook_recycle_ram_mb = max(512.0, float(outlook_recycle_ram_mb))
        self.min_free_disk_gb = max(1.0, float(min_free_disk_gb))
        self.high_power_mode = bool(high_power_mode)
        self._on_log = on_log
        self._network_probe_fn = network_probe_fn or check_exchange_network
        self._disk_usage_fn = disk_usage_fn
        self._export_active = threading.Event()
        self._boosted = False
        self._prior_power_scheme: Optional[str] = None
        self._lock = threading.RLock()
        self._last_snapshot = ResourceSnapshot()

    def _log(self, msg: str) -> None:
        logger.info(msg)
        if self._on_log:
            self._on_log(msg)

    def set_export_active(self, active: bool) -> None:
        """Signal whether Classic Outlook is actively downloading a mailbox right now."""
        if active:
            self._export_active.set()
        else:
            self._export_active.clear()

    def is_export_active(self) -> bool:
        return self._export_active.is_set()

    def get_effective_rclone_bwlimit(self) -> Optional[str]:
        """Return polite rclone --bwlimit while Outlook exports, or None (unlimited) during idle/drain."""
        if not self.boost_enabled:
            return None
        val = self.gdrive_bwlimit_during_export.strip()
        if not val or val.lower() in ("0", "none", "unlimited", "off"):
            return None
        if self._export_active.is_set():
            return val
        return None

    def _activate_high_performance_power_plan(self) -> bool:
        """Temporarily switch Windows to High Performance power plan if installed (restored on stop)."""
        if os.name != "nt" or not self.high_power_mode or self._prior_power_scheme is not None:
            return False
        try:
            import re
            import subprocess

            cur = subprocess.run(
                ["powercfg", "/getactivescheme"],
                capture_output=True,
                text=True,
                timeout=5,
                creationflags=0x08000000,
            )
            m = re.search(r"([0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12})", cur.stdout or "")
            if not m:
                return False
            prev_guid = m.group(1).lower()
            if prev_guid == HIGH_PERF_POWER_SCHEME_GUID:
                return True
            sw = subprocess.run(
                ["powercfg", "/setactive", HIGH_PERF_POWER_SCHEME_GUID],
                capture_output=True,
                text=True,
                timeout=5,
                creationflags=0x08000000,
            )
            if sw.returncode == 0:
                self._prior_power_scheme = prev_guid
                return True
        except Exception:
            pass
        return False

    def _restore_power_plan(self) -> None:
        if os.name != "nt" or not self._prior_power_scheme:
            return
        try:
            import subprocess

            subprocess.run(
                ["powercfg", "/setactive", self._prior_power_scheme],
                capture_output=True,
                text=True,
                timeout=5,
                creationflags=0x08000000,
            )
        except Exception:
            pass
        finally:
            self._prior_power_scheme = None

    def apply_export_priorities(self) -> tuple[bool, int]:
        """Boost M365-PST-Downloader & OUTLOOK.EXE to HIGH/ABOVE_NORMAL + disable Win11 EcoQoS throttling."""
        if not self.boost_enabled or os.name != "nt":
            return False, 0
        boosted_outlook = 0
        target_prio = HIGH_PRIORITY_CLASS if self.high_power_mode else ABOVE_NORMAL_PRIORITY_CLASS
        with self._lock:
            if not set_process_priority(os.getpid(), target_prio):
                set_process_priority(os.getpid(), ABOVE_NORMAL_PRIORITY_CLASS)
            disable_process_power_throttling(os.getpid(), disable=True)
            for pid in find_process_pids("outlook.exe"):
                ok_p = set_process_priority(pid, target_prio) or set_process_priority(pid, ABOVE_NORMAL_PRIORITY_CLASS)
                disable_process_power_throttling(pid, disable=True)
                if ok_p:
                    boosted_outlook += 1
            for pid in find_process_pids("rclone.exe"):
                set_process_priority(pid, BELOW_NORMAL_PRIORITY_CLASS)
            self._activate_high_performance_power_plan()
            self._boosted = True
        return True, boosted_outlook

    def restore_normal_priorities(self) -> None:
        """Restore NORMAL_PRIORITY_CLASS, default EcoQoS, and original power plan cleanly."""
        if os.name != "nt":
            return
        with self._lock:
            if not self._boosted:
                return
            self._boosted = False
            set_process_priority(os.getpid(), NORMAL_PRIORITY_CLASS)
            disable_process_power_throttling(os.getpid(), disable=False)
            for pid in find_process_pids("outlook.exe"):
                set_process_priority(pid, NORMAL_PRIORITY_CLASS)
                disable_process_power_throttling(pid, disable=False)
            self._restore_power_plan()

    def _read_disk_usage(self, path: Path) -> tuple[int, int]:
        check_path = path
        while not check_path.exists() and check_path.parent != check_path:
            check_path = check_path.parent
        try:
            if self._disk_usage_fn is not None:
                tot, _used, free = self._disk_usage_fn(str(check_path))
                return int(free), int(tot)
            usage = shutil.disk_usage(str(check_path))
            return int(usage.free), int(usage.total)
        except OSError:
            return 0, 0

    def sample_snapshot(
        self, destination_dir: Optional[Path] = None, probe_network: bool = False
    ) -> ResourceSnapshot:
        """Collect fast (< 5ms without network probe) live compute/memory/disk/network snapshot."""
        ram_pct, ram_avail, ram_tot = get_system_memory_info()
        ol_pid, ol_mb = get_outlook_memory_mb()
        disk_free, disk_tot = (
            self._read_disk_usage(destination_dir) if destination_dir else (0, 0)
        )
        net_ok = self._last_snapshot.exchange_reachable
        net_ms = self._last_snapshot.exchange_latency_ms
        if probe_network:
            net_ok, net_ms, _ = self._network_probe_fn()
        snap = ResourceSnapshot(
            ram_used_pct=ram_pct,
            ram_avail_mb=ram_avail,
            ram_total_mb=ram_tot,
            outlook_ram_mb=ol_mb,
            outlook_pid=ol_pid,
            disk_free_bytes=disk_free,
            disk_total_bytes=disk_tot,
            exchange_reachable=net_ok,
            exchange_latency_ms=net_ms,
        )
        with self._lock:
            self._last_snapshot = snap
        return snap

    def get_last_snapshot(self) -> ResourceSnapshot:
        with self._lock:
            return self._last_snapshot

    def should_recycle_outlook(self) -> tuple[bool, float]:
        """Return (True, current_mb) when OUTLOOK.EXE working set exceeds safe MAPI heap threshold."""
        if not self.boost_enabled:
            return False, 0.0
        _, ol_mb = get_outlook_memory_mb()
        if ol_mb >= self.outlook_recycle_ram_mb:
            return True, ol_mb
        return False, ol_mb

    def wait_for_network_ready(
        self,
        cancel_event: Optional[threading.Event] = None,
        max_wait_seconds: float = 600.0,
        poll_interval: float = 10.0,
    ) -> bool:
        """Ensure Microsoft 365 Exchange Online is reachable; waits cleanly through temporary outages."""
        ok, rtt, detail = self._network_probe_fn()
        if ok:
            with self._lock:
                self._last_snapshot.exchange_reachable = True
                self._last_snapshot.exchange_latency_ms = rtt
            return True

        self._log(
            f"[Network Guard] {detail} — pausing new exports cleanly until internet/Exchange recovers..."
        )
        deadline = time.monotonic() + max(5.0, float(max_wait_seconds))
        while time.monotonic() < deadline:
            if cancel_event and cancel_event.is_set():
                return False
            slept = 0.0
            while slept < poll_interval:
                if cancel_event and cancel_event.is_set():
                    return False
                step = min(0.5, poll_interval - slept)
                time.sleep(step)
                slept += step
            ok, rtt, detail = self._network_probe_fn()
            if ok:
                with self._lock:
                    self._last_snapshot.exchange_reachable = True
                    self._last_snapshot.exchange_latency_ms = rtt
                self._log(f"[Network Guard ✓] Connection restored: {detail}. Resuming export...")
                return True
        self._log("[Network Guard] Exchange Online remained unreachable after timeout; continuing with normal retry handling.")
        return False

    def check_disk_pressure(self, destination_dir: Path) -> tuple[bool, int]:
        """Return (is_low_space, free_bytes) against min_free_disk_gb."""
        free_b, total_b = self._read_disk_usage(destination_dir)
        if total_b <= 0:
            return False, free_b
        threshold_b = int(self.min_free_disk_gb * (1024 ** 3))
        return free_b < threshold_b, free_b

    def wait_for_disk_headroom(
        self,
        destination_dir: Path,
        upload_queue: Optional[object] = None,
        cancel_event: Optional[threading.Event] = None,
        max_wait_seconds: float = 1800.0,
        poll_interval: float = 5.0,
    ) -> bool:
        """If destination disk is low while Google Drive uploads are clearing space, pause exports cleanly.

        Lifts rclone bandwidth cap (export_active=False) so Google Drive frees disk at full speed!
        Returns True when healthy headroom is available (or no uploads remain to wait for).
        """
        is_low, free_b = self.check_disk_pressure(destination_dir)
        if not is_low:
            return True

        # Only wait automatically if Google Drive uploader is active and can actually free space
        if upload_queue is None:
            self._log(
                f"[Disk Guard WARNING] Low free space on '{destination_dir}' ({format_bytes(free_b)} free < "
                f"{self.min_free_disk_gb:.0f} GB floor). Enable Google Drive auto-upload or clear old PSTs."
            )
            return False

        # Flush any unlocked pending deletes first
        if hasattr(upload_queue, "flush_pending_deletes"):
            try:
                upload_queue.flush_pending_deletes()
            except Exception:
                pass

        is_low, free_b = self.check_disk_pressure(destination_dir)
        if not is_low:
            return True

        target_bytes = int((self.min_free_disk_gb + 10.0) * (1024 ** 3))
        was_active = self.is_export_active()
        self.set_export_active(False)  # Give Google Drive 100% network & disk bandwidth!
        self._log(
            f"[Disk Guard] Destination '{destination_dir}' low ({format_bytes(free_b)} free < "
            f"{self.min_free_disk_gb:.0f} GB). Pausing new exports so Google Drive uploads & deletes "
            f"completed PSTs at FULL speed until >= {format_bytes(target_bytes)} free..."
        )

        deadline = time.monotonic() + max(10.0, float(max_wait_seconds))
        try:
            while time.monotonic() < deadline:
                if cancel_event and cancel_event.is_set():
                    return False
                if hasattr(upload_queue, "flush_pending_deletes"):
                    try:
                        upload_queue.flush_pending_deletes()
                    except Exception:
                        pass
                free_b, _ = self._read_disk_usage(destination_dir)
                if free_b >= target_bytes:
                    self._log(
                        f"[Disk Guard ✓] Free space recovered to {format_bytes(free_b)} — resuming PST exports!"
                    )
                    return True
                # Stop waiting if upload queue is completely idle & nothing left to upload/delete
                if hasattr(upload_queue, "get_stats"):
                    st = upload_queue.get_stats()
                    has_locked = (
                        upload_queue.has_locked_or_pending_deletes()
                        if hasattr(upload_queue, "has_locked_or_pending_deletes")
                        else False
                    )
                    if st.pending_count == 0 and not st.active_file and not has_locked:
                        break
                slept = 0.0
                while slept < poll_interval:
                    if cancel_event and cancel_event.is_set():
                        return False
                    step = min(0.5, poll_interval - slept)
                    time.sleep(step)
                    slept += step
            free_b, _ = self._read_disk_usage(destination_dir)
            self._log(
                f"[Disk Guard] Upload queue drained; current free space is {format_bytes(free_b)}."
            )
            return free_b >= int(self.min_free_disk_gb * (1024 ** 3))
        finally:
            if was_active:
                self.set_export_active(True)
