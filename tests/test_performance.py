"""Deterministic request counts and correctness checks, without live network or timing thresholds."""
from concurrent.futures import ThreadPoolExecutor
from threading import Barrier, Event
from types import SimpleNamespace
from unittest.mock import patch

import pytest

from services.outlook_manager import IMAP_BATCH_QUERY, MailboxConfig, MailboxError, OutlookMailboxManager
from services.storage import MailboxStore


def test_cache_batches_and_search_keep_ids_metadata_and_out_of_range_count(tmp_path):
    store = MailboxStore(tmp_path / "messages.db")
    profile = store.create_mailbox(
        {"label": "Inbox", "email": "one@example.invalid", "client_id": "id", "refresh_token": "fixture"}
    )
    mid = profile.id
    messages = [
        {"message_id": f"uid|{i}", "subject": f"Invoice {i}", "received_at": str(i), "body_text": "contents"}
        for i in range(100)
    ]
    messages[1]["sender"] = "demo-user@example.invalid"
    messages[0]["attachments"] = [{"id": "file", "name": "one.txt", "size": 10}]
    with patch.object(store, "_connect", wraps=store._connect) as connections:
        result = store.cache_messages(mid, "graph_api", [*messages, messages[0]])
        assert connections.call_count == 2
    assert [m.message_id for m in result] == [m["message_id"] for m in [*messages, messages[0]]]
    assert result[-1].attachments[0].name == "one.txt"
    store.update_message_meta(mid, "graph_api", "uid|0", notes="Meridian", tags=["travel"])
    with patch.object(store, "_connect", wraps=store._connect) as connections:
        store.cache_messages(mid, "graph_api", [{"id": "uid|0", "subject": "Revised"}], read_back=False)
        assert connections.call_count == 1
    store.cache_message(mid, "imap_new", {"id": "uid|0", "subject": "Invoice"})
    for fts in (store._fts_enabled, False):
        store._fts_enabled = fts
        hits, count = store.search_messages("Invoice", method="graph_api", page=8, page_size=20)
        assert hits == [] and count == 99
        hits, count = store.search_messages("Meridian", page=1, page_size=5, tag="travel")
        assert count == 1 and hits[0].subject == "Revised" and hits[0].meta.notes == "Meridian"
        hits, count = store.search_messages("contents", page=1, page_size=10, sort_order="asc")
        assert count == 100 and hits[0].message_id == "uid|0"
        assert store.search_messages(None, page=1, page_size=10)[1] == 101
        assert store.search_messages("absent", page=1, page_size=10) == ([], 0)
        assert store.search_messages("demo-user@example.invalid", page=1, page_size=10)[1] == 1
        assert store.search_messages('"', page=1, page_size=10) == ([], 0)


def test_concurrent_token_miss_is_shared_and_different_keys_are_independent():
    manager = OutlookMailboxManager()
    started = Event()
    release = Event()

    def respond(url, data, **kwargs):
        if data["client_id"] == "one":
            started.set()
            assert release.wait(5)
        return SimpleNamespace(status_code=200, json=lambda: {"access_token": data["client_id"]})

    with patch("services.outlook_manager.requests.post", side_effect=respond) as provider, ThreadPoolExecutor(10) as pool:
        futures = [pool.submit(manager._get_access_token_graph, "one", "test", None) for _ in range(8)]
        assert started.wait(5)
        assert pool.submit(manager._get_access_token_graph, "two", "test", None).result(timeout=5) == "two"
        release.set()
        assert [future.result() for future in futures] == ["one"] * 8
        assert provider.call_count == 2
        assert not manager._token_requests


def test_failed_token_request_wakes_waiters_and_can_be_retried():
    manager = OutlookMailboxManager()
    barrier = Barrier(2, timeout=5)
    from concurrent.futures import Future

    class Observer(Future):
        def result(self, timeout=None):
            barrier.wait()
            return super().result(timeout=5)

    def fail(*args, **kwargs):
        barrier.wait()
        raise MailboxError("simulated error")

    with patch("services.outlook_manager.Future", Observer), patch(
        "services.outlook_manager.requests.post", side_effect=fail
    ) as provider, ThreadPoolExecutor(2) as pool:
        futures = [pool.submit(manager._get_access_token_graph, "client", "test", None) for _ in range(2)]
        for future in futures:
            with pytest.raises(MailboxError, match="simulated error"):
                future.result(timeout=6)
        assert provider.call_count == 1
    assert not manager._token_requests
    response = SimpleNamespace(status_code=200, json=lambda: {"access_token": "success"})
    with patch("services.outlook_manager.requests.post", return_value=response):
        assert manager._get_access_token_graph("client", "test", None) == "success"


class FakeImap:
    def __init__(self):
        self.fetches = []

    def select(self, folder):
        return "OK", []

    def logout(self):
        pass

    def uid(self, command, sequence, query):
        if command == "SEARCH":
            return "OK", [b" ".join(str(i).encode() for i in range(1, 42))]
        self.fetches.append(sequence)
        assert "BODY.PEEK[]" in query
        data = []
        for uid in reversed(sequence.split(b",")):
            msg = b"Subject: report " + uid + b"\r\n\r\nexample"
            data.extend([(b"1 (BODY[] {10}", msg), b" UID " + uid + b" FLAGS (\\Seen))"])
        return "OK", data


def test_imap_slices_before_fetch_and_reorders_by_uid(monkeypatch):
    manager = OutlookMailboxManager()
    connection = FakeImap()
    monkeypatch.setattr(manager, "_open_imap_connection", lambda *args: connection)
    monkeypatch.setattr(manager, "_get_access_token_for_imap", lambda *args: "fixture")
    config = MailboxConfig("test@example.invalid", "client", "test", sort_order="asc", page_size=20, page=2)
    items, total = manager.list_messages_page(config, "imap_new")
    assert total == 41 and len(connection.fetches) == 1
    assert [m["subject"] for m in items] == [f"report {i}" for i in range(21, 41)]
    assert all(m["is_read"] for m in items)
    config.sort_order, config.keyword, config.page = "desc", "report", 1
    items, total = manager.list_messages_page(config, "imap_old")
    assert total == 41 and len(connection.fetches) == 4 and items[0]["message_id"] == "41"


def test_imap_truncated_mime_and_expunged_uid():
    class Partial(FakeImap):
        def uid(self, command, sequence, query):
            self.fetches.append(sequence)
            if query == IMAP_BATCH_QUERY:
                return "OK", [
                    (b"1 (UID 1 FLAGS () RFC822.SIZE 90000 BODY[]<0> {63}", b"Content-Type: multipart/mixed; boundary=b\r\n\r\n--b"),
                    b")",
                ]
            if sequence == b"2":
                return "OK", [None]
            raw = (b"Content-Type: multipart/mixed; boundary=b\r\n\r\n--b\r\nContent-Type: text/plain\r\n\r\n"
                   b"hello\r\n--b\r\nContent-Disposition: attachment; filename=test.txt\r\n\r\nbody\r\n--b--")
            return "OK", [(b"1 (UID 1 FLAGS (\\Flagged)", raw), b")"]

    connection = Partial()
    result = OutlookMailboxManager()._imap_summaries(connection, [b"1", b"2"], "imap_old", "INBOX")
    assert len(result) == 1 and result[0]["has_attachments"] and result[0]["preview"] == "hello"
    assert result[0]["is_flagged"] and connection.fetches == [b"1,2", b"1", b"2"]
