"""Webhook delivery: signature correctness, retries, and event filtering.

Drives the asyncio loop directly with ``asyncio.run`` rather than
pytest-asyncio (not a project dependency) — ``dispatch_event`` is a sync
function that schedules background tasks via ``asyncio.create_task``, so
it just needs to run inside a coroutine with a live loop.
"""

from __future__ import annotations

import asyncio
import hashlib
import hmac
import json

import httpx2 as httpx

from outlook_classic_cli.server.webhooks import dispatcher
from outlook_classic_cli.server.webhooks.store import WebhookStore


def _patch_transport(monkeypatch, handler):
    transport = httpx.MockTransport(handler)

    class FakeAsyncClient(httpx.AsyncClient):
        def __init__(self, *args, **kwargs):
            super().__init__(transport=transport)

    monkeypatch.setattr(dispatcher.httpx, "AsyncClient", FakeAsyncClient)


def _run_dispatch(store, event, data, folders=None):
    async def run():
        dispatcher.dispatch_event(store, event, data, folders)
        pending = [t for t in asyncio.all_tasks() if t is not asyncio.current_task()]
        if pending:
            await asyncio.gather(*pending)

    asyncio.run(run())


def test_delivers_with_valid_signature(tmp_path, monkeypatch):
    received = {}

    def handler(request: httpx.Request) -> httpx.Response:
        received["body"] = request.content
        received["signature"] = request.headers.get("X-Ol-Signature")
        return httpx.Response(200)

    _patch_transport(monkeypatch, handler)

    store = WebhookStore(tmp_path / "webhooks.db")
    store.create(url="https://example.com/hook", events=["mail.received"], secret="topsecret")

    _run_dispatch(store, "mail.received", {"entry_id": "abc"})

    assert received.get("signature") is not None
    body = received["body"]
    expected_sig = "sha256=" + hmac.new(b"topsecret", body, hashlib.sha256).hexdigest()
    assert received["signature"] == expected_sig

    payload = json.loads(body)
    assert payload["event"] == "mail.received"
    assert payload["data"]["entry_id"] == "abc"


def test_retries_on_failure_then_gives_up(tmp_path, monkeypatch):
    monkeypatch.setattr(dispatcher, "_RETRY_DELAYS_SEC", (0, 0, 0))
    attempts = []

    def handler(request: httpx.Request) -> httpx.Response:
        attempts.append(1)
        return httpx.Response(500)

    _patch_transport(monkeypatch, handler)

    store = WebhookStore(tmp_path / "webhooks.db")
    store.create(url="https://example.com/hook", events=["mail.received"], secret="s")

    _run_dispatch(store, "mail.received", {"entry_id": "abc"})

    assert len(attempts) == 3


def test_succeeds_after_transient_failure(tmp_path, monkeypatch):
    monkeypatch.setattr(dispatcher, "_RETRY_DELAYS_SEC", (0, 0, 0))
    attempts = []

    def handler(request: httpx.Request) -> httpx.Response:
        attempts.append(1)
        if len(attempts) < 2:
            return httpx.Response(500)
        return httpx.Response(200)

    _patch_transport(monkeypatch, handler)

    store = WebhookStore(tmp_path / "webhooks.db")
    store.create(url="https://example.com/hook", events=["mail.received"], secret="s")

    _run_dispatch(store, "mail.received", {"entry_id": "abc"})

    assert len(attempts) == 2


def test_no_delivery_for_non_matching_event(tmp_path, monkeypatch):
    calls = []

    def handler(request: httpx.Request) -> httpx.Response:
        calls.append(1)
        return httpx.Response(200)

    _patch_transport(monkeypatch, handler)

    store = WebhookStore(tmp_path / "webhooks.db")
    store.create(url="https://example.com/hook", events=["other.event"], secret="s")

    _run_dispatch(store, "mail.received", {"entry_id": "abc"})

    assert calls == []


def test_no_delivery_for_non_matching_folder(tmp_path, monkeypatch):
    calls = []

    def handler(request: httpx.Request) -> httpx.Response:
        calls.append(1)
        return httpx.Response(200)

    _patch_transport(monkeypatch, handler)

    store = WebhookStore(tmp_path / "webhooks.db")
    store.create(
        url="https://example.com/hook",
        events=["mail.received"],
        secret="s",
        folders=["Inbox/Projects"],
    )

    _run_dispatch(store, "mail.received", {"entry_id": "abc"}, folders={"Inbox/Other"})

    assert calls == []


def test_no_delivery_to_scoped_subscription_for_unattributed_event(tmp_path, monkeypatch):
    calls = []

    def handler(request: httpx.Request) -> httpx.Response:
        calls.append(1)
        return httpx.Response(200)

    _patch_transport(monkeypatch, handler)

    store = WebhookStore(tmp_path / "webhooks.db")
    store.create(
        url="https://example.com/hook",
        events=["mail.received"],
        secret="s",
        folders=["Inbox/Projects"],
    )

    _run_dispatch(store, "mail.received", {"entry_id": "abc"})

    assert calls == []


def test_delivers_for_matching_folder(tmp_path, monkeypatch):
    calls = []

    def handler(request: httpx.Request) -> httpx.Response:
        calls.append(1)
        return httpx.Response(200)

    _patch_transport(monkeypatch, handler)

    store = WebhookStore(tmp_path / "webhooks.db")
    store.create(
        url="https://example.com/hook",
        events=["mail.received"],
        secret="s",
        folders=["Inbox/Projects"],
    )

    _run_dispatch(store, "mail.received", {"entry_id": "abc"}, folders={"Inbox/Projects"})

    assert calls == [1]
