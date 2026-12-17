"""Shared fixtures for server tests.

Stubs pywin32 (same technique as tests/test_cli.py) so the server
package imports cleanly off-Windows, and provides a synchronous
FakeWorker so route tests never spin up a real COM thread.
"""

from __future__ import annotations

import importlib
import inspect
import json
import sys
import types
from concurrent.futures import Future
from typing import Any

import pytest

for _name in ("pythoncom", "win32com", "win32com.client"):
    sys.modules.setdefault(_name, types.ModuleType(_name))
sys.modules["win32com"].client = sys.modules["win32com.client"]  # type: ignore[attr-defined]

CLIENT_MODULES = [
    "mail", "folders", "calendar", "contacts", "tasks",
    "categories", "rules", "account",
]


class FakeWorker:
    """Runs operations synchronously against fake (outlook, namespace) handles."""

    def __init__(self) -> None:
        self.outlook = "FAKE_OUTLOOK"
        self.namespace = "FAKE_NAMESPACE"
        self.mailbox_name = "test@example.com"
        self.poll_interval = 15.0
        self.connected = True
        self.on_connected = None
        self.on_poll = None

    def start(self) -> None:
        if self.on_connected is not None:
            self.on_connected()

    def stop(self) -> None:
        pass

    def submit(self, operation):
        future: "Future[Any]" = Future()
        try:
            result = operation(self.outlook, self.namespace)
        except BaseException as exc:  # noqa: BLE001
            future.set_exception(exc)
        else:
            future.set_result(result)
        return future


@pytest.fixture
def api_key(monkeypatch):
    monkeypatch.setenv("OL_API_KEY", "test-key-123")
    return "test-key-123"


@pytest.fixture
def app_and_worker(tmp_path, monkeypatch, api_key):
    from outlook_classic_cli.server.app import create_app

    app = create_app(db_path=str(tmp_path / "webhooks.db"))
    fake_worker = FakeWorker()
    app.state.worker = fake_worker
    return app, fake_worker


@pytest.fixture
def client(app_and_worker):
    from fastapi.testclient import TestClient

    app, _worker = app_and_worker
    with TestClient(app) as test_client:
        yield test_client


@pytest.fixture
def auth_headers(api_key):
    return {"X-API-Key": api_key}


@pytest.fixture
def recorded(monkeypatch):
    """Replace every public client function with a recorder; see tests/test_cli.py's twin fixture."""
    calls: dict[tuple[str, str], dict] = {}

    def make_recorder(mod_name, fn_name, signature):
        def record_call(outlook, ns, **kwargs):
            signature.bind(outlook, ns, **kwargs)
            calls[(mod_name, fn_name)] = kwargs
            safe_kwargs = json.loads(json.dumps(kwargs, default=str))
            return {"_called": f"{mod_name}.{fn_name}", **safe_kwargs}

        return record_call

    for mod_name in CLIENT_MODULES:
        mod = importlib.import_module(f"outlook_classic_cli.client.{mod_name}")
        for attr in dir(mod):
            obj = getattr(mod, attr)
            if callable(obj) and not attr.startswith("_") and getattr(obj, "__module__", None) == mod.__name__:
                recorder = make_recorder(mod_name, attr, inspect.signature(obj))
                monkeypatch.setattr(mod, attr, recorder)
    return calls
