"""Tests for Engine A (Outlook COM PST export):
- Read-only guarantee: source UnRead flags and item counts are untouched; Delete/Move/Save never called on source
- Genuine PST export flow (AddStoreEx -> SaveAs -> OpenSharedItem -> Move -> RemoveStore)
- Locale-independent DASL date filter for Recent 30-day mode
- Incremental mode produces a separate dated .pst file starting from prior watermark
"""

from __future__ import annotations

import json
from datetime import datetime, timedelta, timezone
from pathlib import Path

from src.config import MODE_FULL, MODE_INCREMENTAL, MODE_RECENT
from src.outlook_export import (
    PR_INTERNET_MESSAGE_ID,
    OutlookPSTExporter,
    build_dasl_date_filter,
)
from src.state_store import StateStore


class FakeCollection:
    def __init__(self, items=None) -> None:
        self._items = list(items or [])
        self._cursor = 0

    @property
    def Count(self) -> int:
        return len(self._items)

    def GetFirst(self):
        self._cursor = 0
        return self._items[0] if self._items else None

    def GetNext(self):
        self._cursor += 1
        return self._items[self._cursor] if self._cursor < len(self._items) else None

    def Item(self, idx_or_name):
        if isinstance(idx_or_name, int):
            return self._items[idx_or_name - 1]
        for it in self._items:
            if getattr(it, "Name", None) == idx_or_name:
                return it
        raise KeyError(idx_or_name)

    def Add(self, name: str):
        folder = FakeFolder(name)
        self._items.append(folder)
        return folder

    def Restrict(self, dasl_filter: str) -> "FakeCollection":
        # Parse UTC dates from our DASL filter to simulate Exchange/Outlook filtering
        filtered = []
        ge_dt = None
        le_dt = None
        if ">= '" in dasl_filter:
            s = dasl_filter.split(">= '")[1].split("'")[0]
            ge_dt = datetime.strptime(s, "%Y-%m-%d %H:%M:%S").replace(tzinfo=timezone.utc)
        if "<= '" in dasl_filter:
            s = dasl_filter.split("<= '")[1].split("'")[0]
            le_dt = datetime.strptime(s, "%Y-%m-%d %H:%M:%S").replace(tzinfo=timezone.utc)
        for item in self._items:
            dt = item.ReceivedTime
            if ge_dt and dt < ge_dt:
                continue
            if le_dt and dt > le_dt:
                continue
            filtered.append(item)
        return FakeCollection(filtered)


class FakePropertyAccessor:
    def __init__(self, props: dict[str, str]) -> None:
        self._props = props

    def GetProperty(self, tag: str) -> str:
        return self._props.get(tag, "")


class FakeSourceItem:
    """Source mailbox item that FAILS the test if any mutating method is ever called."""

    def __init__(
        self,
        entry_id: str,
        inet_id: str,
        subject: str,
        received: datetime,
        unread: bool,
        size: int = 2048,
    ) -> None:
        self.EntryID = entry_id
        self.Subject = subject
        self.ReceivedTime = received
        self._unread = unread
        self.Size = size
        self.PropertyAccessor = FakePropertyAccessor({PR_INTERNET_MESSAGE_ID: inet_id})

    @property
    def UnRead(self) -> bool:
        return self._unread

    @UnRead.setter
    def UnRead(self, value: bool) -> None:
        raise AssertionError("HARD CONSTRAINT VIOLATION: Source item UnRead was modified!")

    def Delete(self) -> None:
        raise AssertionError("HARD CONSTRAINT VIOLATION: Source item Delete() was called!")

    def Move(self, dest) -> None:
        raise AssertionError("HARD CONSTRAINT VIOLATION: Source item Move() was called!")

    def Save(self) -> None:
        raise AssertionError("HARD CONSTRAINT VIOLATION: Source item Save() was called!")

    def SaveAs(self, path: str, fmt: int) -> None:
        payload = {
            "subject": self.Subject,
            "unread": self._unread,
            "received": self.ReceivedTime.isoformat(),
            "size": self.Size,
        }
        Path(path).write_text(json.dumps(payload), encoding="utf-8")


class FakeImportedItem:
    def __init__(self, data: dict) -> None:
        self.data = data
        self.UnRead = False  # Outlook OpenSharedItem defaults UnRead=False until restored
        self.saved = False

    def Move(self, dst_folder: "FakeFolder") -> "FakeImportedItem":
        dst_folder.Items._items.append(self)
        return self

    def Save(self) -> None:
        self.saved = True


class FakeFolder:
    def __init__(self, name: str, items=None, subfolders=None, parent=None) -> None:
        self.Name = name
        self.Items = FakeCollection(items)
        self.Folders = FakeCollection(subfolders)
        self.Parent = parent


class FakeStore:
    def __init__(self, display_name: str, root_folder: FakeFolder, file_path: str = "") -> None:
        self.DisplayName = display_name
        self._root = root_folder
        self.FilePath = file_path

    def GetRootFolder(self) -> FakeFolder:
        return self._root


class FakeRecipient:
    def __init__(self, address: str, valid_set: set[str]) -> None:
        self.Address = address
        self._valid = address.lower() in valid_set
        self.Resolved = False

    def Resolve(self) -> bool:
        self.Resolved = self._valid
        return self.Resolved


class FakeNamespace:
    def __init__(self, delegated_mailboxes: dict[str, FakeFolder]) -> None:
        self._delegated = delegated_mailboxes
        self.Stores = FakeCollection([])
        self.removed_stores: list[FakeFolder] = []

    def CreateRecipient(self, address: str) -> FakeRecipient:
        return FakeRecipient(address, set(self._delegated.keys()))

    def GetSharedDefaultFolder(self, recipient: FakeRecipient, folder_type: int) -> FakeFolder:
        root = self._delegated[recipient.Address.lower()]
        return root.Folders.Item("Inbox")

    def AddStoreEx(self, pst_path: str, store_type: int) -> None:
        p = Path(pst_path)
        p.write_bytes(b"!BDN" + b"\x00" * 1024)  # Simulated PST header bytes
        root = FakeFolder(p.stem)
        self.Stores._items.append(FakeStore(p.stem, root, file_path=str(p)))

    def RemoveStore(self, root_folder: FakeFolder) -> None:
        self.removed_stores.append(root_folder)
        self.Stores._items = [s for s in self.Stores._items if s.GetRootFolder() is not root_folder]

    def OpenSharedItem(self, path: str) -> FakeImportedItem:
        data = json.loads(Path(path).read_text(encoding="utf-8"))
        return FakeImportedItem(data)


class FakeOutlookApp:
    def __init__(self, ns: FakeNamespace) -> None:
        self._ns = ns

    def GetNamespace(self, kind: str) -> FakeNamespace:
        assert kind == "MAPI"
        return self._ns


def _make_sample_mailbox() -> tuple[FakeFolder, list[FakeSourceItem]]:
    now = datetime(2026, 12, 8, 12, 0, 0, tzinfo=timezone.utc)
    items = [
        FakeSourceItem("e1", "<e1@example.com>", "Unread Recent", now - timedelta(days=3), unread=True),
        FakeSourceItem("e2", "<e2@example.com>", "Read Recent", now - timedelta(days=10), unread=False),
        FakeSourceItem("e3", "<e3@example.com>", "Old 60d", now - timedelta(days=60), unread=True),
    ]
    root = FakeFolder("staff@example.com")
    inbox = FakeFolder("Inbox", items=items, parent=root)
    root.Folders._items.append(inbox)
    return root, items


def test_engine_a_full_export_is_strictly_readonly_and_detaches_pst(tmp_path: Path) -> None:
    root, src_items = _make_sample_mailbox()
    ns = FakeNamespace({"staff@example.com": root})
    store = StateStore(tmp_path / "state.db")
    exporter = OutlookPSTExporter(
        state_store=store,
        outlook_factory=lambda: FakeOutlookApp(ns),
        sleep_fn=lambda _: None,
    )

    before_unread = sum(1 for i in src_items if i.UnRead)
    before_count = root.Folders.Item("Inbox").Items.Count

    res = exporter.export_mailbox(
        mailbox_address="staff@example.com",
        display_name="Staff Member",
        destination_dir=tmp_path / "pst_out",
        mode=MODE_FULL,
    )

    assert res.status == "completed"
    assert res.items_exported == 3
    assert res.output_path.endswith("staff@example.com.pst")
    assert Path(res.output_path).exists()

    # PST must be cleanly detached after export
    assert len(ns.removed_stores) == 1
    assert ns.Stores.Count == 0

    # Source mailbox must be 100% unchanged (Acceptance Criterion 10)
    after_unread = sum(1 for i in src_items if i.UnRead)
    after_count = root.Folders.Item("Inbox").Items.Count
    assert after_unread == before_unread == 2
    assert after_count == before_count == 3


def test_engine_a_recent_30d_and_incremental_separate_dated_pst(tmp_path: Path) -> None:
    root, src_items = _make_sample_mailbox()
    ns = FakeNamespace({"staff@example.com": root})
    store = StateStore(tmp_path / "state.db")
    exporter = OutlookPSTExporter(
        state_store=store,
        outlook_factory=lambda: FakeOutlookApp(ns),
        sleep_fn=lambda _: None,
    )

    # Recent 30-day mode exports only the 2 messages within 30 days
    d_from = datetime(2026, 11, 8, 0, 0, 0, tzinfo=timezone.utc)
    d_to = datetime(2026, 12, 8, 23, 59, 59, tzinfo=timezone.utc)
    dasl = build_dasl_date_filter(d_from, d_to)
    assert dasl is not None and "2026-11-08 00:00:00" in dasl

    recent_res = exporter.export_mailbox(
        mailbox_address="staff@example.com",
        display_name="Staff Member",
        destination_dir=tmp_path / "recent_out",
        mode=MODE_RECENT,
        date_from=d_from,
        date_to=d_to,
    )
    assert recent_res.items_exported == 2
    assert "staff@example.com_2026-11-08_to_2026-12-08.pst" in recent_res.output_path

    # Incremental run #1 on fresh state store -> full run (staff2.pst)
    store2 = StateStore(tmp_path / "state2.db")
    exporter2 = OutlookPSTExporter(
        state_store=store2,
        outlook_factory=lambda: FakeOutlookApp(ns),
        sleep_fn=lambda _: None,
    )
    inc1 = exporter2.export_mailbox(
        mailbox_address="staff@example.com",
        display_name="Staff Member",
        destination_dir=tmp_path / "inc_out",
        mode=MODE_INCREMENTAL,
    )
    assert inc1.items_exported == 3
    assert inc1.output_path.endswith("staff@example.com.pst")

    # Add 1 brand-new item after watermark -> Incremental run #2 creates a SEPARATE dated .pst!
    new_item = FakeSourceItem(
        "e4",
        "<e4@example.com>",
        "New Arrival",
        datetime.now(timezone.utc) + timedelta(seconds=5),
        unread=True,
    )
    root.Folders.Item("Inbox").Items._items.append(new_item)

    inc2 = exporter2.export_mailbox(
        mailbox_address="staff@example.com",
        display_name="Staff Member",
        destination_dir=tmp_path / "inc_out",
        mode=MODE_INCREMENTAL,
    )
    assert inc2.status == "completed"
    assert inc2.items_exported == 1
    assert "_to_" in Path(inc2.output_path).name
    assert inc2.output_path != inc1.output_path


def test_outlook_only_operator_identity_and_automapped_listing(tmp_path: Path) -> None:
    root, _ = _make_sample_mailbox()
    ns = FakeNamespace({"staff@example.com": root})
    # Add two mounted Exchange stores + one local PST (which must be excluded from mailbox listing)
    ns.Stores._items.append(FakeStore("admin@example.com", FakeFolder("admin"), file_path=""))
    ns.Stores._items.append(FakeStore("finance@example.com", FakeFolder("finance"), file_path=""))
    ns.Stores._items.append(FakeStore("archive@example.com", FakeFolder("arch"), file_path="C:\\old.pst"))

    store = StateStore(tmp_path / "state.db")
    exporter = OutlookPSTExporter(
        state_store=store,
        outlook_factory=lambda: FakeOutlookApp(ns),
        sleep_fn=lambda _: None,
    )

    display_name, smtp = exporter.get_operator_identity()
    assert smtp == "admin@example.com"
    assert display_name == "admin@example.com"

    mailboxes = exporter.list_gal_mailboxes(include_gal=True, fast_if_automapped=True)
    addrs = [m.address for m in mailboxes]
    assert addrs == ["admin@example.com", "finance@example.com"]


def test_self_test_creates_and_cleans_up_probe_pst(tmp_path: Path) -> None:
    root, _ = _make_sample_mailbox()
    ns = FakeNamespace({"staff@example.com": root})
    ns.Stores._items.append(FakeStore("admin@example.com", FakeFolder("admin"), file_path=""))
    ns.DefaultStore = ns.Stores._items[0]

    store = StateStore(tmp_path / "state.db")
    exporter = OutlookPSTExporter(
        state_store=store,
        outlook_factory=lambda: FakeOutlookApp(ns),
        sleep_fn=lambda _: None,
    )

    dest = tmp_path / "dest"
    ok, checks = exporter.run_self_test(dest)
    assert ok is True
    assert any("Created & detached genuine Unicode .pst" in c for c in checks)
    assert not (dest / "_pst_selftest_probe.pst").exists()


def test_parent_namespace_guard_prevents_wrong_store_traversal(tmp_path: Path) -> None:
    # Simulate non-automapped Cached Mode where shared_inbox.Parent returns MAPI NameSpace (Class=1)
    class FakeBadParent:
        Class = 1  # olNamespace, NOT olFolder!
        Folders = FakeCollection([FakeFolder("WrongOwnerInbox")])

    root, _ = _make_sample_mailbox()
    inbox = root.Folders.Item("Inbox")
    inbox.Class = 2
    inbox.StoreID = "store-target"
    inbox.Parent = FakeBadParent()

    ns = FakeNamespace({"staff@example.com": root})
    store = StateStore(tmp_path / "state.db")
    exporter = OutlookPSTExporter(
        state_store=store,
        outlook_factory=lambda: FakeOutlookApp(ns),
        sleep_fn=lambda _: None,
    )
    res_mode, roots = exporter._open_source_mailbox_folders(ns, "staff@example.com")
    assert res_mode == "delegated_defaults"
    assert roots[0] is inbox


def test_engine_a_turbo_folder_copyto_copies_whole_folder_without_saveas(tmp_path: Path) -> None:
    """Turbo Full export uses native Folder.CopyTo() (zero per-item SaveAs) and stays strictly read-only."""
    now = datetime(2026, 12, 11, 12, 0, 0, tzinfo=timezone.utc)

    class NoSaveAsItem(FakeSourceItem):
        def SaveAs(self, path: str, fmt: int) -> None:
            raise AssertionError("Turbo Folder.CopyTo should NOT call slow per-item SaveAs!")

    class CopyToFolder(FakeFolder):
        def __init__(self, name: str, items=None, subfolders=None, parent=None, copy_calls=None) -> None:
            super().__init__(name, items=items, subfolders=subfolders, parent=parent)
            self._copy_calls = copy_calls if copy_calls is not None else []

        def CopyTo(self, dst_parent: FakeFolder) -> FakeFolder:
            self._copy_calls.append(self.Name)
            cloned_subs = [
                FakeFolder(sf.Name, items=list(sf.Items._items))
                for sf in self.Folders._items
            ]
            cloned = FakeFolder(self.Name, items=list(self.Items._items), subfolders=cloned_subs)
            dst_parent.Folders._items.append(cloned)
            return cloned

    copy_calls: list[str] = []
    sub_receipts = CopyToFolder(
        "Receipts",
        items=[NoSaveAsItem("r1", "<r1@example.com>", "Receipt", now, unread=False)],
        copy_calls=copy_calls,
    )
    inbox = CopyToFolder(
        "Inbox",
        items=[
            NoSaveAsItem("i1", "<i1@example.com>", "Hello 1", now, unread=True),
            NoSaveAsItem("i2", "<i2@example.com>", "Hello 2", now, unread=False),
        ],
        subfolders=[sub_receipts],
        copy_calls=copy_calls,
    )
    empty_notes = CopyToFolder("Notes", items=[], subfolders=[], copy_calls=copy_calls)
    # Pre-existing Deleted Items in PST should fall back cleanly instead of colliding
    del_item = FakeSourceItem("d1", "<d1@example.com>", "Trash 1", now, unread=False)
    deleted = CopyToFolder("Deleted Items", items=[del_item], copy_calls=copy_calls)

    root = FakeFolder("staff@example.com", subfolders=[inbox, empty_notes, deleted])
    inbox.Parent = root

    class PstWithDeletedNamespace(FakeNamespace):
        def AddStoreEx(self, pst_path: str, store_type: int) -> None:
            p = Path(pst_path)
            p.write_bytes(b"!BDN" + b"\x00" * 4096)
            pst_root = FakeFolder(p.stem, subfolders=[FakeFolder("Deleted Items")])
            self.Stores._items.append(FakeStore(p.stem, pst_root, file_path=str(p)))

    ns = PstWithDeletedNamespace({})
    ns.Stores._items.append(FakeStore("Staff Member", root))

    store = StateStore(tmp_path / "state.db")
    exporter = OutlookPSTExporter(
        state_store=store,
        outlook_factory=lambda: FakeOutlookApp(ns),
        sleep_fn=lambda _: None,
        turbo_folder_copy=True,
    )
    res = exporter.export_mailbox(
        mailbox_address="staff@example.com",
        display_name="Staff Member",
        destination_dir=tmp_path / "turbo_out",
        mode=MODE_FULL,
    )
    assert res.status == "completed"
    assert res.items_exported == 4  # 2 Inbox + 1 Receipts + 1 Deleted Items
    assert copy_calls == ["Inbox"]  # Inbox (+sub) copied in 1 call; Notes skipped (empty); Deleted Items fell back!

    # Default mode (turbo_folder_copy=False) MUST NOT invoke Folder.CopyTo() (avoids Outlook OOM Guard popup)
    copy_calls_default: list[str] = []
    safe_inbox = CopyToFolder(
        "Inbox",
        items=[FakeSourceItem("s1", "<s1@example.com>", "Safe Msg", now, unread=False)],
        copy_calls=copy_calls_default,
    )
    safe_root = FakeFolder("safe@example.com", subfolders=[safe_inbox])
    safe_ns = FakeNamespace({})
    safe_ns.Stores._items.append(FakeStore("safe@example.com", safe_root))
    safe_exporter = OutlookPSTExporter(
        state_store=StateStore(tmp_path / "safe_state.db"),
        outlook_factory=lambda: FakeOutlookApp(safe_ns),
        sleep_fn=lambda _: None,
    )
    assert safe_exporter.turbo_folder_copy is False
    safe_res = safe_exporter.export_mailbox(
        mailbox_address="safe@example.com",
        display_name="Safe User",
        destination_dir=tmp_path / "safe_out",
        mode=MODE_FULL,
    )
    assert safe_res.status == "completed"
    assert safe_res.items_exported == 1
    assert copy_calls_default == []


def test_engine_a_turbo_copyto_failure_cleans_partial_and_falls_back_cleanly(tmp_path: Path) -> None:
    """If Folder.CopyTo() raises (e.g. DisableCrossAccountCopy), partial PST folder is cleaned and fallback exports 100%."""
    now = datetime(2026, 12, 11, 12, 0, 0, tzinfo=timezone.utc)
    deleted_partials: list[str] = []

    class DeletableFolder(FakeFolder):
        def Delete(self) -> None:
            deleted_partials.append(self.Name)
            if self.Parent is not None:
                self.Parent.Folders._items = [
                    f for f in self.Parent.Folders._items if f is not self
                ]

    class FailingCopyToFolder(FakeFolder):
        def CopyTo(self, dst_parent: FakeFolder) -> FakeFolder:
            partial = DeletableFolder(self.Name, items=[object()], parent=dst_parent)
            dst_parent.Folders._items.append(partial)
            raise RuntimeError("DisableCrossAccountCopy policy blocked CopyTo")

    items = [
        FakeSourceItem("f1", "<f1@example.com>", "Msg 1", now, unread=True),
        FakeSourceItem("f2", "<f2@example.com>", "Msg 2", now, unread=False),
    ]
    inbox = FailingCopyToFolder("Inbox", items=items)
    root = FakeFolder("staff@example.com", subfolders=[inbox])
    inbox.Parent = root

    ns = FakeNamespace({})
    ns.Stores._items.append(FakeStore("staff@example.com", root))

    store = StateStore(tmp_path / "state.db")
    exporter = OutlookPSTExporter(
        state_store=store,
        outlook_factory=lambda: FakeOutlookApp(ns),
        sleep_fn=lambda _: None,
        turbo_folder_copy=True,
    )
    res = exporter.export_mailbox(
        mailbox_address="staff@example.com",
        display_name="Staff Member",
        destination_dir=tmp_path / "fallback_out",
        mode=MODE_FULL,
    )
    assert res.status == "completed"
    assert res.items_exported == 2
    assert deleted_partials == ["Inbox"]



