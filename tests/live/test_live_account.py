"""Live coverage for outlook_cli.client.account. Read-only."""

from __future__ import annotations

import pytest

from outlook_cli.client.account import whoami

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
