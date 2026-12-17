"""Exception-handler -> HTTP status mapping tests (src/outlook_classic_cli/server/errors.py).

Each handler is exercised by making the underlying client call raise the
target exception; the FakeWorker (tests/server/conftest.py) runs
operations synchronously and propagates exceptions through the future,
so the route surfaces whatever register_exception_handlers maps it to.
"""

from __future__ import annotations

import pytest

from outlook_classic_cli.connection import OutlookConnectionError
from outlook_classic_cli.errors import OutlookError
from outlook_classic_cli.server.worker import WorkerStopped


@pytest.mark.parametrize(
    "exc, status",
    [
        (OutlookConnectionError("can't attach to Outlook"), 503),
        (WorkerStopped("COM worker is shutting down"), 503),
        (OutlookError("mailbox not found"), 502),
    ],
)
def test_exception_mapped_to_status(client, auth_headers, monkeypatch, exc, status):
    from outlook_classic_cli.client import account as account_client

    def raise_it(outlook, ns):
        raise exc

    monkeypatch.setattr(account_client, "whoami", raise_it)

    resp = client.get("/account/whoami", headers=auth_headers)

    assert resp.status_code == status
    assert "detail" in resp.json()


def test_unhandled_exception_mapped_to_500(app_and_worker, auth_headers, monkeypatch):
    from fastapi.testclient import TestClient

    from outlook_classic_cli.client import account as account_client

    def raise_it(outlook, ns):
        raise RuntimeError("boom")

    monkeypatch.setattr(account_client, "whoami", raise_it)

    app, _worker = app_and_worker
    # raise_server_exceptions=False so the registered Exception handler's
    # 500 response is observed instead of the exception propagating up
    # through TestClient for debugging.
    with TestClient(app, raise_server_exceptions=False) as client:
        resp = client.get("/account/whoami", headers=auth_headers)

    assert resp.status_code == 500
    assert "detail" in resp.json()
