"""Live coverage for outlook_classic_cli.client.calendar.

``list_events``/``create_event`` have no folder-scoping — they always hit
the default Calendar folder — so every event created here has no
attendees (no real invite is ever sent) and is tagged with ``test_marker``
in its subject, then deleted in a ``finally`` block.
"""

from __future__ import annotations

import datetime as dt

import pytest

from outlook_classic_cli.client.account import whoami
from outlook_classic_cli.client.calendar import (
    create_event,
    delete_event,
    get_event,
    get_free_busy,
    list_events,
    respond_event,
    update_event,
)
from outlook_classic_cli.constants import FREE_BUSY_STATUS_MAP
from outlook_classic_cli.errors import OutlookError

pytestmark = pytest.mark.live


@pytest.fixture
def live_event(outlook_conn, test_marker):
    outlook, namespace = outlook_conn
    start = dt.datetime.now() + dt.timedelta(days=30)
    end = start + dt.timedelta(hours=1)
    result = create_event(
        outlook,
        namespace,
        subject=f"{test_marker} live test event",
        start=start.isoformat(),
        end=end.isoformat(),
        reminder_minutes=None,
    )
    yield result["entry_id"], start, end
    try:
        delete_event(outlook, namespace, entry_id=result["entry_id"])
    except OutlookError:
        pass  # test already deleted it


def test_create_event_has_no_attendees(outlook_conn, live_event):
    outlook, namespace = outlook_conn
    entry_id, start, _end = live_event

    detail = get_event(outlook, namespace, entry_id=entry_id)
    assert detail["attendees"] == []
    assert detail["is_recurring"] is False


def test_list_events_finds_it_in_range(outlook_conn, live_event, test_marker):
    outlook, namespace = outlook_conn
    entry_id, start, end = live_event

    result = list_events(
        outlook,
        namespace,
        start=(start - dt.timedelta(days=1)).isoformat(),
        end=(end + dt.timedelta(days=1)).isoformat(),
    )

    assert entry_id in {item["entry_id"] for item in result["items"]}


def test_update_event_changes_subject_and_location(outlook_conn, live_event, test_marker):
    outlook, namespace = outlook_conn
    entry_id, _start, _end = live_event

    new_subject = f"{test_marker} renamed event"
    result = update_event(outlook, namespace, entry_id=entry_id, subject=new_subject, location="Room 42")
    assert result["status"] == "updated"

    detail = get_event(outlook, namespace, entry_id=entry_id)
    assert detail["subject"] == new_subject
    assert detail["location"] == "Room 42"


def test_delete_event_removes_it(outlook_conn, test_marker):
    outlook, namespace = outlook_conn
    start = dt.datetime.now() + dt.timedelta(days=31)
    end = start + dt.timedelta(hours=1)
    created = create_event(
        outlook,
        namespace,
        subject=f"{test_marker} to be deleted",
        start=start.isoformat(),
        end=end.isoformat(),
        reminder_minutes=None,
    )

    result = delete_event(outlook, namespace, entry_id=created["entry_id"])
    assert result["status"] == "deleted"

    with pytest.raises(OutlookError):
        get_event(outlook, namespace, entry_id=created["entry_id"])


def test_respond_event_rejects_invalid_response(outlook_conn, live_event):
    outlook, namespace = outlook_conn
    entry_id, _start, _end = live_event

    with pytest.raises(OutlookError):
        respond_event(outlook, namespace, entry_id=entry_id, response="maybe-later")


def test_get_free_busy_against_own_address(outlook_conn):
    # The signed-in user's own address is always resolvable, unlike an
    # arbitrary external one — a safe, always-available live target.
    outlook, namespace = outlook_conn
    me = whoami(outlook, namespace)
    email = next(
        (acct["smtp_address"] for acct in me["accounts"] if acct["smtp_address"]), None
    )
    if not email:
        pytest.skip("no SMTP address available on the signed-in account")

    start = dt.datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    result = get_free_busy(outlook, namespace, email=email, start=start.isoformat(), days=1)

    assert result["email"] == email
    assert len(result["blocks"]) > 0
    assert all(b["status"] in set(FREE_BUSY_STATUS_MAP.values()) for b in result["blocks"])
