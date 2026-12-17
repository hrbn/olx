"""API key authentication tests."""

from __future__ import annotations

import pytest
from fastapi import HTTPException

from outlook_classic_cli.server.auth import require_api_key


def test_require_api_key_missing_env(monkeypatch):
    monkeypatch.delenv("OL_API_KEY", raising=False)
    with pytest.raises(HTTPException) as exc_info:
        require_api_key(x_api_key="anything")
    assert exc_info.value.status_code == 500


def test_require_api_key_missing_header(monkeypatch):
    monkeypatch.setenv("OL_API_KEY", "secret")
    with pytest.raises(HTTPException) as exc_info:
        require_api_key(x_api_key=None)
    assert exc_info.value.status_code == 401


def test_require_api_key_wrong_value(monkeypatch):
    monkeypatch.setenv("OL_API_KEY", "secret")
    with pytest.raises(HTTPException) as exc_info:
        require_api_key(x_api_key="wrong")
    assert exc_info.value.status_code == 401


def test_require_api_key_correct_value(monkeypatch):
    monkeypatch.setenv("OL_API_KEY", "secret")
    require_api_key(x_api_key="secret")  # does not raise


def test_health_requires_no_auth(client):
    resp = client.get("/health")
    assert resp.status_code == 200
    assert resp.json()["status"] == "ok"


def test_missing_api_key_rejected(client):
    resp = client.get("/mail")
    assert resp.status_code == 401


def test_wrong_api_key_rejected(client):
    resp = client.get("/mail", headers={"X-API-Key": "wrong"})
    assert resp.status_code == 401


def test_correct_api_key_reaches_the_route(client, auth_headers, recorded):
    # recorded patches the client function so the request completes
    # cleanly; this isolates "auth passed" from "the route works".
    resp = client.get("/mail", headers=auth_headers)
    assert resp.status_code == 200
    assert ("mail", "list_mails") in recorded
