"""Live coverage for outlook_cli.client.account. Read-only."""

from __future__ import annotations

import pytest

from outlook_cli.client.account import get_out_of_office, whoami

pytestmark = pytest.mark.live


def test_whoami_returns_real_session_info(outlook_conn):
    outlook, namespace = outlook_conn
    result = whoami(outlook, namespace)

    assert result["current_user"]
    assert result["utc_offset"]
    assert isinstance(result["accounts"], list)
    assert len(result["accounts"]) >= 1
    for account in result["accounts"]:
        assert "smtp_address" in account
        assert "display_name" in account


def test_get_out_of_office_reads_real_state(outlook_conn):
    outlook, namespace = outlook_conn
    result = get_out_of_office(outlook, namespace)

    assert result["status"] in ("on", "off", "unknown")
    if result["status"] != "unknown":
        assert result["out_of_office"] is (result["status"] == "on")
