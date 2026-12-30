"""Tests for Engine B (Microsoft Graph .eml export):
- Full export (read-only, folder preservation, metadata.json, labelled EML not PST)
- Recent mode 30-day server-side $filter + date-stamped folder name
- Incremental mode (deltaLink + timestamp/internetMessageId dedup fallback)
- Cancel mid-run + resume without duplicates
- HTTP 429 Retry-After backoff & HTTP 403 no-loop permission error
- Strict Microsoft endpoint allowlist
"""

from __future__ import annotations

import json
import threading
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, urlparse

import pytest

from src.auth import GraphPermissionError
from src.config import MODE_FULL, MODE_INCREMENTAL, MODE_RECENT
from src.graph_client import GraphClient, GraphExportError
from src.state_store import StateStore


class FakeAuth:
    def __init__(self, username: str = "admin@example.com") -> None:
        self.current_account = type("Acct", (), {"username": username})()

    def get_access_token(self, scopes=None) -> str:
        return "fake-access-token"


class FakeResponse:
    def __init__(
        self,
        status_code: int = 200,
        json_data: Any = None,
        content: bytes = b"",
        headers: dict[str, str] | None = None,
    ) -> None:
        self.status_code = status_code
        self._json_data = json_data
        self._content = content
        self.headers = headers or {}
        self.reason = "OK" if status_code == 200 else f"Status {status_code}"
        self.text = content.decode("utf-8", errors="ignore")

    def json(self) -> Any:
        return self._json_data

    def iter_content(self, chunk_size: int = 65536):
        for i in range(0, len(self._content), chunk_size):
            yield self._content[i : i + chunk_size]

    def close(self) -> None:
        pass


class FakeGraphSession:
    """In-memory Microsoft Graph server stub recording every request & asserting GET-only."""

    def __init__(self) -> None:
        self.requests_log: list[tuple[str, str, dict[str, Any] | None]] = []
        self.folders = [
            {"id": "f-inbox", "displayName": "Inbox", "childFolderCount": 1, "totalItemCount": 3},
            {"id": "f-sent", "displayName": "Sent Items", "childFolderCount": 0, "totalItemCount": 1},
        ]
        self.child_folders = {
            "f-inbox": [
                {"id": "f-proj", "displayName": "Projects", "childFolderCount": 0, "totalItemCount": 1}
            ]
        }
        now = datetime(2026, 12, 8, 12, 0, 0, tzinfo=timezone.utc)
        self.messages: dict[str, list[dict[str, Any]]] = {
            "f-inbox": [
                {
                    "id": "m1",
                    "internetMessageId": "<m1@example.com>",
                    "subject": "Recent Mail 1",
                    "receivedDateTime": (now - timedelta(days=5)).strftime("%Y-%m-%dT%H:%M:%SZ"),
                    "isRead": False,
                },
                {
                    "id": "m2",
                    "internetMessageId": "<m2@example.com>",
                    "subject": "Old Mail 60d",
                    "receivedDateTime": (now - timedelta(days=60)).strftime("%Y-%m-%dT%H:%M:%SZ"),
                    "isRead": True,
                },
            ],
            "f-proj": [
                {
                    "id": "m3",
                    "internetMessageId": "<m3@example.com>",
                    "subject": "Project Plan",
                    "receivedDateTime": (now - timedelta(days=10)).strftime("%Y-%m-%dT%H:%M:%SZ"),
                    "isRead": False,
                }
            ],
            "f-sent": [
                {
                    "id": "m4",
                    "internetMessageId": "<m4@example.com>",
                    "subject": "Sent Update",
                    "receivedDateTime": (now - timedelta(days=2)).strftime("%Y-%m-%dT%H:%M:%SZ"),
                    "isRead": True,
                }
            ],
        }
        self.delta_new_messages: dict[str, list[dict[str, Any]]] = {}
        self.throttle_once_for: set[str] = set()
        self.forbid_mailbox: str | None = None
        self.expire_delta_once = False
        self.cancel_after_mime_count: int | None = None
        self.cancel_event_hook: threading.Event | None = None
        self._mime_calls = 0

    def get(self, url: str, headers=None, params=None, stream=False, timeout=None) -> FakeResponse:
        self.requests_log.append(("GET", url, params))

        if self.forbid_mailbox and self.forbid_mailbox in url:
            return FakeResponse(
                403,
                json_data={"error": {"code": "ErrorAccessDenied", "message": "Access is denied."}},
            )

        if "throttle_me" in self.throttle_once_for and "/$value" in url:
            self.throttle_once_for.remove("throttle_me")
            return FakeResponse(
                429,
                json_data={"error": {"code": "TooManyRequests", "message": "Throttled"}},
                headers={"Retry-After": "1"},
            )

        # MIME download
        if url.endswith("/$value"):
            self._mime_calls += 1
            msg_id = url.split("/messages/")[1].split("/")[0]
            mime = (
                f"From: sender@example.com\r\n"
                f"To: user@example.com\r\n"
                f"Message-ID: <{msg_id}@example.com>\r\n"
                f"Subject: Body for {msg_id}\r\n\r\n"
                f"Hello from {msg_id}.\r\n"
            ).encode("utf-8")
            if self.cancel_after_mime_count and self._mime_calls >= self.cancel_after_mime_count:
                if self.cancel_event_hook:
                    self.cancel_event_hook.set()
            return FakeResponse(200, content=mime)

        # Folder child listing
        if "/childFolders" in url:
            fid = url.split("/mailFolders/")[1].split("/")[0]
            return FakeResponse(200, json_data={"value": self.child_folders.get(fid, [])})

        # Delta token query
        if "deltatoken=" in url:
            if self.expire_delta_once:
                self.expire_delta_once = False
                return FakeResponse(410, json_data={"error": {"code": "SyncStateNotFound", "message": "Expired"}})
            qs = parse_qs(urlparse(url).query)
            fid = qs.get("fid", ["f-inbox"])[0]
            return FakeResponse(
                200,
                json_data={
                    "value": self.delta_new_messages.get(fid, []),
                    "@odata.deltaLink": f"https://graph.microsoft.com/v1.0/delta?fid={fid}&deltatoken=v2",
                },
            )

        # Folder messages / delta
        if "/mailFolders/" in url and "/messages" in url:
            fid = url.split("/mailFolders/")[1].split("/")[0]
            msgs = list(self.messages.get(fid, []))
            if params and "$filter" in params:
                flt = params["$filter"]
                # Apply server-side date filter accurately in stub
                filtered = []
                for m in msgs:
                    rd = m["receivedDateTime"]
                    keep = True
                    if "receivedDateTime ge " in flt:
                        ge = flt.split("receivedDateTime ge ")[1].split(" ")[0]
                        if rd < ge:
                            keep = False
                    if "receivedDateTime le " in flt:
                        le = flt.split("receivedDateTime le ")[1].split(" ")[0]
                        if rd > le:
                            keep = False
                    if keep:
                        filtered.append(m)
                msgs = filtered
            payload: dict[str, Any] = {"value": msgs}
            if "/delta" in url:
                payload["@odata.deltaLink"] = f"https://graph.microsoft.com/v1.0/delta?fid={fid}&deltatoken=v1"
            return FakeResponse(200, json_data=payload)

        # Root mailFolders
        if "/mailFolders" in url:
            return FakeResponse(200, json_data={"value": self.folders})

        return FakeResponse(404, json_data={"error": {"code": "NotFound", "message": "Unknown URL"}})


def test_full_export_and_incremental_delta_downloads_only_new(tmp_path: Path) -> None:
    store = StateStore(tmp_path / "state.db")
    session = FakeGraphSession()
    client = GraphClient(
        auth=FakeAuth(),
        state_store=store,
        session=session,
        sleep_fn=lambda _: None,
    )

    dest = tmp_path / "out"
    res1 = client.export_mailbox(
        mailbox_address="staff1@example.com",
        display_name="Staff One",
        destination_dir=dest,
        mode=MODE_INCREMENTAL,
    )

    # First incremental behaves like full (all 4 messages across Inbox, Inbox/Projects, Sent Items)
    assert res1.status == "completed"
    assert res1.items_exported == 4
    out_folder = Path(res1.output_path)
    assert "(EML, not PST)" in out_folder.name
    assert not res1.output_path.lower().endswith(".pst")
    assert (out_folder / "Inbox" / "Projects").is_dir()
    assert (out_folder / "metadata.json").exists()

    meta = json.loads((out_folder / "metadata.json").read_text(encoding="utf-8"))
    assert "NOT a PST" in meta["format"]
    assert meta["items_exported"] == 4

    # Verify strictly read-only: every request was GET
    assert all(method == "GET" for method, _, _ in session.requests_log)

    # Add 1 new message to delta feed for second incremental run
    session.delta_new_messages["f-inbox"] = [
        {
            "id": "m5",
            "internetMessageId": "<m5@example.com>",
            "subject": "Brand New Message",
            "receivedDateTime": "2026-12-08T15:00:00Z",
            "isRead": False,
        }
    ]
    res2 = client.export_mailbox(
        mailbox_address="staff1@example.com",
        display_name="Staff One",
        destination_dir=dest,
        mode=MODE_INCREMENTAL,
    )
    assert res2.status == "completed"
    assert res2.items_exported == 1

    # Third run with no new messages exports 0 items
    session.delta_new_messages.clear()
    res3 = client.export_mailbox(
        mailbox_address="staff1@example.com",
        display_name="Staff One",
        destination_dir=dest,
        mode=MODE_INCREMENTAL,
    )
    assert res3.items_exported == 0


def test_recent_mode_30_days_uses_server_side_filter(tmp_path: Path) -> None:
    store = StateStore(tmp_path / "state.db")
    session = FakeGraphSession()
    client = GraphClient(auth=FakeAuth(), state_store=store, session=session, sleep_fn=lambda _: None)

    d_from = datetime(2026, 11, 8, 0, 0, 0, tzinfo=timezone.utc)
    d_to = datetime(2026, 12, 8, 23, 59, 59, tzinfo=timezone.utc)

    res = client.export_mailbox(
        mailbox_address="staff2@example.com",
        display_name="Staff Two",
        destination_dir=tmp_path / "out",
        mode=MODE_RECENT,
        date_from=d_from,
        date_to=d_to,
    )
    assert res.status == "completed"
    # m2 (60 days old) must be excluded by server-side $filter -> 3 items exported
    assert res.items_exported == 3
    assert "2026-11-08_to_2026-12-08" in Path(res.output_path).name
    assert "(EML, not PST)" in Path(res.output_path).name

    # Confirm server-side $filter was actually passed
    filter_calls = [p["$filter"] for _, _, p in session.requests_log if p and "$filter" in p]
    assert len(filter_calls) >= 3
    assert all("receivedDateTime ge 2026-11-08T00:00:00Z" in f for f in filter_calls)


def test_cancel_mid_run_and_resume_without_duplicates(tmp_path: Path) -> None:
    store = StateStore(tmp_path / "state.db")
    session = FakeGraphSession()
    cancel_ev = threading.Event()
    session.cancel_after_mime_count = 2
    session.cancel_event_hook = cancel_ev

    client = GraphClient(auth=FakeAuth(), state_store=store, session=session, sleep_fn=lambda _: None)
    dest = tmp_path / "out"

    res1 = client.export_mailbox(
        mailbox_address="resume@example.com",
        display_name="Resume User",
        destination_dir=dest,
        mode=MODE_FULL,
        cancel_event=cancel_ev,
    )
    # Cancel triggered while streaming item #2: item #1 completed cleanly, item #2 tmp discarded
    assert res1.status == "cancelled"
    assert res1.items_exported == 1

    # Re-run cleanly without cancel -> exports only the remaining 3 items, skipping the 1 already done
    session.cancel_after_mime_count = None
    session.cancel_event_hook = None
    res2 = client.export_mailbox(
        mailbox_address="resume@example.com",
        display_name="Resume User",
        destination_dir=dest,
        mode=MODE_FULL,
    )
    assert res2.status == "completed"
    assert res2.items_exported == 3
    assert res2.items_skipped == 1

    eml_files = list(Path(res2.output_path).rglob("*.eml"))
    assert len(eml_files) == 4  # Exact total with zero duplicates


def test_429_retry_after_honoured_and_403_does_not_loop(tmp_path: Path) -> None:
    store = StateStore(tmp_path / "state.db")
    session = FakeGraphSession()
    session.throttle_once_for.add("throttle_me")
    sleeps: list[float] = []

    client = GraphClient(
        auth=FakeAuth(),
        state_store=store,
        session=session,
        sleep_fn=lambda s: sleeps.append(s),
    )
    res = client.export_mailbox(
        mailbox_address="throttled@example.com",
        display_name="Throttled",
        destination_dir=tmp_path / "out",
        mode=MODE_FULL,
    )
    assert res.status == "completed"
    assert 1.0 in sleeps

    # HTTP 403 must raise GraphPermissionError immediately on first call (zero retries!)
    session.forbid_mailbox = "blocked@example.com"
    before_calls = len(session.requests_log)
    with pytest.raises(GraphPermissionError) as exc_info:
        client.export_mailbox(
            mailbox_address="blocked@example.com",
            display_name="Blocked",
            destination_dir=tmp_path / "out",
            mode=MODE_FULL,
        )
    assert len(session.requests_log) - before_calls == 1
    assert "admin consent" in str(exc_info.value).lower()


def test_non_microsoft_endpoint_blocked(tmp_path: Path) -> None:
    store = StateStore(tmp_path / "state.db")
    client = GraphClient(auth=FakeAuth(), state_store=store, session=FakeGraphSession())
    with pytest.raises(GraphExportError, match="Blocked unexpected network endpoint"):
        client._request_get("https://evil.example.com/steal-token")
