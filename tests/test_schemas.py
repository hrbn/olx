"""Tests for schemas — Recurrence model and the shared choice enums."""

import pytest
from pydantic import ValidationError

from outlook_classic_cli.constants import IMPORTANCE_MAP
from outlook_classic_cli.schemas import (
    Importance,
    MeetingResponse,
    Recurrence,
    RecurrenceType,
    ResponseFormat,
    SearchScope,
)


def test_recurrence_minimal():
    r = Recurrence(type="weekly")
    assert r.type == "weekly"
    assert r.interval == 1
    assert r.occurrences is None
    assert r.end_date is None


def test_recurrence_accepts_enum_and_stores_plain_str():
    # use_enum_values keeps the field a str, as the old Literal[...] did.
    r = Recurrence(type=RecurrenceType.WEEKLY)
    assert r.type == "weekly"
    assert type(r.type) is str


def test_client_maps_are_keyed_by_enum_values():
    """The CLI's choice enums and the COM maps must not drift apart."""
    from outlook_classic_cli.client.calendar import (
        _MEETING_RESPONSE_MAP,
        _RECURRENCE_TYPE_MAP,
    )

    assert set(IMPORTANCE_MAP) == {member.value for member in Importance}
    assert set(_RECURRENCE_TYPE_MAP) == {member.value for member in RecurrenceType}
    assert set(_MEETING_RESPONSE_MAP) == {member.value for member in MeetingResponse}


def test_str_enum_members_interoperate_with_plain_strings():
    # A str-mixin Enum hashes and compares by value, so client code may use
    # either form. (A bare Enum would not — hence the str mixin.)
    assert SearchScope.SENDER == "from"
    assert IMPORTANCE_MAP[Importance.HIGH] == IMPORTANCE_MAP["high"]


def test_recurrence_full():
    r = Recurrence(type="monthly", interval=2, occurrences=12)
    assert r.interval == 2
    assert r.occurrences == 12


def test_recurrence_rejects_bad_type():
    with pytest.raises(ValidationError):
        Recurrence(type="hourly")


def test_recurrence_rejects_zero_interval():
    with pytest.raises(ValidationError):
        Recurrence(type="daily", interval=0)


def test_recurrence_rejects_zero_occurrences():
    with pytest.raises(ValidationError):
        Recurrence(type="daily", occurrences=0)


def test_response_format_values():
    assert ResponseFormat("json") == ResponseFormat.JSON
    assert ResponseFormat("markdown") == ResponseFormat.MARKDOWN
    with pytest.raises(ValueError):
        ResponseFormat("xml")
