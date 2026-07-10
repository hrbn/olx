"""Live coverage for outlook_cli.client.account.

Mostly read-only, except ``test_set_out_of_office_round_trips`` which
briefly flips the real Automatic Replies state and restores it — see
that test's docstring for the precautions taken.
"""

from __future__ import annotations

import os

import pytest

from outlook_cli.client.account import (
    get_out_of_office,
    list_mailboxes,
    open_shared_mailbox,
    set_out_of_office,
    whoami,
)
from outlook_cli.errors import OutlookError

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


def test_list_mailboxes_includes_default_store(outlook_conn):
    outlook, namespace = outlook_conn
    result = list_mailboxes(outlook, namespace)

    assert result["count"] >= 1
    assert sum(1 for item in result["items"] if item["is_default"]) == 1


@pytest.mark.skipif(
    not os.environ.get("OUTLOOK_CLI_TEST_OOO_WRITE"),
    reason="set OUTLOOK_CLI_TEST_OOO_WRITE=1 to exercise this test — it briefly "
    "flips the real Automatic Replies state",
)
def test_set_out_of_office_round_trips(outlook_conn):
    """Flip OOO on, verify, then always restore the original state.

    Skips (rather than fails) if the account was already OOO-on when the
    test started, to avoid clobbering a real out-of-office a person set
    deliberately. Skips (rather than fails) if the write isn't supported
    on this account type at all (``set_out_of_office`` raising), since
    that's a documented, expected limitation on non-Exchange stores.
    """
    outlook, namespace = outlook_conn
    before = get_out_of_office(outlook, namespace)
    if before["status"] != "off":
        pytest.skip(f"account is already OOO {before['status']!r}; refusing to touch it")

    try:
        turned_on = set_out_of_office(outlook, namespace, enabled=True)
    except OutlookError as exc:
        pytest.skip(f"OOO write not supported on this account: {exc}")
        return

    try:
        assert turned_on["status"] == "on"
    finally:
        restored = set_out_of_office(outlook, namespace, enabled=False)
        assert restored["status"] == "off"


@pytest.mark.skipif(
    not os.environ.get("OUTLOOK_CLI_TEST_SHARED_MAILBOX"),
    reason="set OUTLOOK_CLI_TEST_SHARED_MAILBOX to an SMTP address you have "
    "delegate/Full Access to, to exercise this test",
)
def test_open_shared_mailbox(outlook_conn):
    outlook, namespace = outlook_conn
    email = os.environ["OUTLOOK_CLI_TEST_SHARED_MAILBOX"]

    result = open_shared_mailbox(outlook, namespace, email=email)

    assert result["status"] == "opened"
    assert result["display_name"]

    mailboxes = list_mailboxes(outlook, namespace)
    assert any(item["display_name"] == result["display_name"] for item in mailboxes["items"])
