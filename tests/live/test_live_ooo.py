"""Live coverage for outlook_cli.client.ooo. Read-only."""

from __future__ import annotations

import pytest

from outlook_cli.client.ooo import get_out_of_office

pytestmark = pytest.mark.live


def test_get_out_of_office_reads_real_state(outlook_conn):
    outlook, namespace = outlook_conn
    result = get_out_of_office(outlook, namespace)

    assert result["status"] in ("on", "off", "unknown")
    if result["status"] != "unknown":
        assert result["out_of_office"] is (result["status"] == "on")
