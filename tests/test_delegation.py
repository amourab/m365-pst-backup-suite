"""Tests for Exchange Online Full Access delegation script safety and PowerShell AST validity."""

import os
import subprocess
from pathlib import Path

import pytest

from src.delegation import (
    build_delegation_ps_script,
    build_list_mailboxes_ps_script,
    build_persistent_exo_bridge_script,
)
from src.outlook_export import OutlookExportError, OutlookPSTExporter, PR_SMTP_ADDRESS
from src.state_store import StateStore


def test_delegation_script_grants_only_full_access_and_never_send_as() -> None:
    script = build_delegation_ps_script(
        operator_email="admin@example.com",
        target_mailboxes=None,
        audit_only=False,
        auto_mapping=False,
    )
    assert "Connect-ExchangeOnline @connectParams" in script
    assert "DisableWAM" in script
    assert "-AccessRights FullAccess" in script
    assert "$autoMapping = $false" in script
    assert "Get-EXOMailboxPermission" in script
    assert "SendAs" not in script
    assert "GrantSendOnBehalf" not in script
    assert "Disconnect-ExchangeOnline" in script


def test_delegation_audit_only_flag_set_correctly() -> None:
    script = build_delegation_ps_script(
        operator_email="admin@example.com",
        target_mailboxes=["u1@example.com", "u2@example.com"],
        audit_only=True,
        auto_mapping=False,
    )
    assert "$auditOnly = $true" in script
    assert "'u1@example.com'" in script
    assert "'u2@example.com'" in script


@pytest.mark.skipif(os.name != "nt", reason="Windows PowerShell parser check")
def test_delegation_ps_script_parses_cleanly(tmp_path: Path) -> None:
    script = build_delegation_ps_script(
        operator_email="admin@example.com",
        target_mailboxes=None,
        audit_only=False,
        auto_mapping=False,
    )
    ps_file = tmp_path / "delegate.ps1"
    ps_file.write_text(script, encoding="utf-8")
    ps_cmd = (
        f"$errs = $null; $toks = $null; "
        f"[void][System.Management.Automation.Language.Parser]::ParseFile('{ps_file}', [ref]$toks, [ref]$errs); "
        f"if ($errs.Count -gt 0) {{ $errs | ForEach-Object {{ Write-Output $_.Message }}; exit 1 }} "
        f"Write-Output 'PS_SYNTAX_OK'"
    )
    res = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", ps_cmd],
        capture_output=True,
        text=True,
        timeout=60,
    )
    assert res.returncode == 0, res.stdout + res.stderr
    assert "PS_SYNTAX_OK" in res.stdout


@pytest.mark.skipif(os.name != "nt", reason="Windows PowerShell parser check")
def test_persistent_exo_bridge_script_parses_cleanly(tmp_path: Path) -> None:
    script = build_persistent_exo_bridge_script("admin@example.com")
    assert "Connect-ExchangeOnline" in script
    assert "DisableWAM" in script
    assert "DELEGATE_BATCH" in script
    assert "REVOKE_BATCH" in script
    assert "Disconnect-ExchangeOnline" in script
    assert "SendAs" not in script

    ps_file = tmp_path / "exo_bridge.ps1"
    ps_file.write_text(script, encoding="utf-8")
    ps_cmd = (
        f"$errs = $null; $toks = $null; "
        f"[void][System.Management.Automation.Language.Parser]::ParseFile('{ps_file}', [ref]$toks, [ref]$errs); "
        f"if ($errs.Count -gt 0) {{ $errs | ForEach-Object {{ Write-Output $_.Message }}; exit 1 }} "
        f"Write-Output 'BRIDGE_PS_OK'"
    )
    res = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", ps_cmd],
        capture_output=True,
        text=True,
        timeout=60,
    )
    assert res.returncode == 0, res.stdout + res.stderr
    assert "BRIDGE_PS_OK" in res.stdout


@pytest.mark.skipif(os.name != "nt", reason="Windows PowerShell parser check")
def test_list_mailboxes_ps_script_parses_cleanly(tmp_path: Path) -> None:
    script = build_list_mailboxes_ps_script("admin@example.com")
    assert "Connect-ExchangeOnline" in script
    assert "DisableWAM" in script
    assert "Get-EXOMailbox -ResultSize Unlimited" in script
    assert "Disconnect-ExchangeOnline" in script

    ps_file = tmp_path / "list_mailboxes.ps1"
    ps_file.write_text(script, encoding="utf-8")
    ps_cmd = (
        f"$errs = $null; $toks = $null; "
        f"[void][System.Management.Automation.Language.Parser]::ParseFile('{ps_file}', [ref]$toks, [ref]$errs); "
        f"if ($errs.Count -gt 0) {{ $errs | ForEach-Object {{ Write-Output $_.Message }}; exit 1 }} "
        f"Write-Output 'LIST_PS_OK'"
    )
    res = subprocess.run(
        ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", ps_cmd],
        capture_output=True,
        text=True,
        timeout=60,
    )
    assert res.returncode == 0, res.stdout + res.stderr
    assert "LIST_PS_OK" in res.stdout


def test_state_store_directory_cache_roundtrip(tmp_path: Path) -> None:
    store = StateStore(db_path=tmp_path / "state.db")
    saved = store.save_mailbox_directory(
        [
            ("admin@example.com", "Admin Operator"),
            ("user001@example.com", "User One"),
            ("ADMIN@example.com", "admin@example.com"),  # duplicate ignored
        ],
        source="exchange_online",
    )
    assert saved == 2
    loaded = store.load_mailbox_directory()
    assert loaded == [
        ("admin@example.com", "Admin Operator"),
        ("user001@example.com", "User One"),
    ]


def test_list_gal_mailboxes_fast_property_accessor_and_no_truncation_at_two_stores(tmp_path: Path) -> None:
    """Ensure fast PR_SMTP_ADDRESS + GetFirst/GetNext reads GAL even when 2 stores are mounted."""
    class _FakePA:
        def __init__(self, smtp: str) -> None:
            self._smtp = smtp
        def GetProperty(self, prop: str) -> str:
            if prop == PR_SMTP_ADDRESS:
                return self._smtp
            raise KeyError(prop)

    class _FakeEntry:
        def __init__(self, name: str, smtp: str, ut: int = 0) -> None:
            self.Name = name
            self.AddressEntryUserType = ut
            self.PropertyAccessor = _FakePA(smtp)
        def GetExchangeUser(self):
            raise AssertionError("Should NOT call slow GetExchangeUser() when PR_SMTP_ADDRESS succeeds!")

    class _FakeEntries:
        def __init__(self, items) -> None:
            self._items = items
            self._pos = -1
        @property
        def Count(self) -> int:
            return len(self._items)
        def GetFirst(self):
            self._pos = 0
            return self._items[0] if self._items else None
        def GetNext(self):
            self._pos += 1
            return self._items[self._pos] if self._pos < len(self._items) else None

    class _FakeAddrList:
        def __init__(self, name: str, entries) -> None:
            self.Name = name
            self.AddressEntries = _FakeEntries(entries)

    class _FakeCol:
        def __init__(self, items) -> None:
            self._items = items
        @property
        def Count(self) -> int:
            return len(self._items)
        def Item(self, idx: int):
            return self._items[idx - 1]

    class _FakeStore:
        def __init__(self, dn: str, fp: str = "") -> None:
            self.DisplayName = dn
            self.FilePath = fp

    class _FakeNS:
        def __init__(self) -> None:
            self.DefaultStore = _FakeStore("admin@example.com")
            self.Stores = _FakeCol([
                _FakeStore("admin@example.com"),
                _FakeStore("shared@example.com"),
            ])
            gal_entries = [
                _FakeEntry("Admin Operator", "admin@example.com"),
                _FakeEntry("Staff One", "staff1@example.com"),
                _FakeEntry("Staff Two", "staff2@example.com"),
                _FakeEntry("Dist Group", "group@example.com", ut=1),
            ]
            self.AddressLists = _FakeCol([_FakeAddrList("Offline Global Address List", gal_entries)])

    class _FakeApp:
        def GetNamespace(self, _name: str):
            return _FakeNS()

    exporter = OutlookPSTExporter(
        state_store=StateStore(db_path=tmp_path / "state.db"),
        outlook_factory=lambda: _FakeApp(),
    )
    mbs = exporter.list_gal_mailboxes(include_gal=True, fast_if_automapped=True, timeout_seconds=10.0)
    addrs = {m.address.lower(): m.display_name for m in mbs}
    assert "admin@example.com" in addrs
    assert addrs["admin@example.com"] == "Admin Operator"
    assert "shared@example.com" in addrs
    assert "staff1@example.com" in addrs
    assert "staff2@example.com" in addrs
    assert "group@example.com" not in addrs  # distribution list filtered out


def test_open_source_mailbox_matches_automapped_store_by_display_name_and_gal_name(tmp_path: Path) -> None:
    """Automapped Exchange stores display 'Alex Morgan', not email — must match mounted_store."""
    class _FakeRoot:
        def __init__(self, label: str) -> None:
            self.label = label

    class _FakeStore:
        def __init__(self, dn: str, fp: str = "") -> None:
            self.DisplayName = dn
            self.FilePath = fp
            self._root = _FakeRoot(dn)
        def GetRootFolder(self):
            return self._root

    class _FakeCol:
        def __init__(self, items) -> None:
            self._items = items
        @property
        def Count(self) -> int:
            return len(self._items)
        def Item(self, idx: int):
            return self._items[idx - 1]

    class _FakeRecip:
        def __init__(self, name: str) -> None:
            self.Name = name
        def Resolve(self) -> bool:
            return True

    class _FakeNS:
        def __init__(self) -> None:
            self.Stores = _FakeCol([
                _FakeStore("admin@example.com"),
                _FakeStore("Alex  Morgan"),
                _FakeStore("Jordan Taylor"),
            ])
        def CreateRecipient(self, addr: str):
            if "jtaylor" in addr:
                return _FakeRecip("Jordan Taylor")
            return _FakeRecip("Unknown")

    exporter = OutlookPSTExporter(state_store=StateStore(db_path=tmp_path / "state.db"))
    ns = _FakeNS()

    mode1, roots1 = exporter._open_source_mailbox_folders(
        ns, "amorgan@example.com", display_name="Alex Morgan"
    )
    assert mode1 == "mounted_store"
    assert roots1[0].label == "Alex  Morgan"

    # Even when display_name is blank, GAL recipient.Name matches the mounted store!
    mode2, roots2 = exporter._open_source_mailbox_folders(ns, "jtaylor@example.com", display_name="")
    assert mode2 == "mounted_store"
    assert roots2[0].label == "Jordan Taylor"


def test_open_source_mailbox_rejects_unreadable_shared_inbox_stub(tmp_path: Path) -> None:
    """Hollow GetSharedDefaultFolder stub throwing MAPI_E_NOT_FOUND must raise clean OutlookExportError."""
    class _HollowFolder:
        @property
        def Name(self) -> str:
            raise RuntimeError("MAPI_E_NOT_FOUND -2147221233")

    class _FakeCol:
        Count = 0

    class _FakeRecip:
        Name = "Ghost User"
        def Resolve(self) -> bool:
            return True

    class _FakeNS:
        Stores = _FakeCol()
        def CreateRecipient(self, _addr: str):
            return _FakeRecip()
        def GetSharedDefaultFolder(self, _rec, _fid: int):
            return _HollowFolder()

    exporter = OutlookPSTExporter(state_store=StateStore(db_path=tmp_path / "state.db"))
    with pytest.raises(OutlookExportError, match="not mounted yet"):
        exporter._open_source_mailbox_folders(_FakeNS(), "ghost@example.com")


def test_mounted_store_matching_avoids_address_book_and_handles_reordered_names(tmp_path: Path) -> None:
    """Matching mounted stores must NEVER call CreateRecipient or store.PropertyAccessor."""
    from src.graph_client import MailboxInfo

    class _FakeRoot:
        def __init__(self, label: str) -> None:
            self.label = label

    class _FakeStore:
        def __init__(self, dn: str, fp: str = "") -> None:
            self.DisplayName = dn
            self.FilePath = fp
            self._root = _FakeRoot(dn)
        @property
        def PropertyAccessor(self):
            raise AssertionError("Should NOT access store.PropertyAccessor!")
        def GetRootFolder(self):
            return self._root

    class _FakeCol:
        def __init__(self, items) -> None:
            self._items = items
        @property
        def Count(self) -> int:
            return len(self._items)
        def Item(self, idx: int):
            return self._items[idx - 1]

    class _FakeNS:
        def __init__(self) -> None:
            self.DefaultStore = _FakeStore("admin@example.com")
            self.Stores = _FakeCol([
                _FakeStore("admin@example.com"),
                _FakeStore("Morgan, Alex"),
            ])
        def CreateRecipient(self, _addr: str):
            raise AssertionError("Should NOT call CreateRecipient when store matches by DisplayName!")

    class _FakeApp:
        def GetNamespace(self, _name: str):
            return _FakeNS()

    exporter = OutlookPSTExporter(
        state_store=StateStore(db_path=tmp_path / "state.db"),
        outlook_factory=lambda: _FakeApp(),
    )
    mbs = [
        MailboxInfo(address="admin@example.com", display_name="Admin Operator"),
        MailboxInfo(address="amorgan@example.com", display_name="Alex Morgan"),
        MailboxInfo(address="unmounted@example.com", display_name="Not Mounted Yet"),
    ]
    mounted = exporter.get_mounted_store_addresses(mbs)
    assert "admin@example.com" in mounted
    assert "amorgan@example.com" in mounted
    assert "unmounted@example.com" not in mounted

    mode, roots = exporter._open_source_mailbox_folders(
        _FakeNS(), "amorgan@example.com", display_name="Alex Morgan"
    )
    assert mode == "mounted_store"
    assert roots[0].label == "Morgan, Alex"





