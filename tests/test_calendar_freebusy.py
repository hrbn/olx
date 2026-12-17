"""Tests for outlook_classic_cli.client.calendar — get_free_busy / _decode_free_busy."""

import datetime as dt
import sys

import pytest

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="client modules import pywin32"
)


def test_decode_free_busy_maps_status_codes():
    from outlook_classic_cli.client.calendar import _decode_free_busy
    from outlook_classic_cli.utils.formatting import to_iso

    start = dt.datetime(2026, 7, 8, 0, 0)
    raw = "01234"

    blocks = _decode_free_busy(raw, start, interval_minutes=30, days=1)

    assert len(blocks) == 5
    assert [b["status"] for b in blocks] == [
        "free",
        "tentative",
        "busy",
        "out_of_office",
        "working_elsewhere",
    ]
    assert blocks[0]["start"] == to_iso(start)
    assert blocks[0]["end"] == to_iso(start + dt.timedelta(minutes=30))


def test_decode_free_busy_starts_at_requested_time_of_day():
    from outlook_classic_cli.client.calendar import _decode_free_busy
    from outlook_classic_cli.utils.formatting import to_iso

    # raw is anchored at midnight; a 01:00 start should skip the first
    # two 30-minute blocks (00:00 and 00:30).
    start = dt.datetime(2026, 7, 8, 1, 0)
    raw = "01234567"

    blocks = _decode_free_busy(raw, start, interval_minutes=30, days=1)

    assert len(blocks) == 6
    assert blocks[0]["start"] == to_iso(start)
    assert blocks[0]["status"] == "busy"  # raw[2] == "2"


def test_decode_free_busy_trims_to_requested_days():
    from outlook_classic_cli.client.calendar import _decode_free_busy

    start = dt.datetime(2026, 7, 8, 0, 0)
    raw = "0" * 100

    blocks = _decode_free_busy(raw, start, interval_minutes=60, days=1)

    assert len(blocks) == 24


def test_decode_free_busy_stops_at_end_of_raw_string():
    from outlook_classic_cli.client.calendar import _decode_free_busy

    start = dt.datetime(2026, 7, 8, 0, 0)
    raw = "012"

    blocks = _decode_free_busy(raw, start, interval_minutes=60, days=1)

    assert len(blocks) == 3


class FakeRecipient:
    def __init__(self, resolved, raw=""):
        self.Resolved = resolved
        self._raw = raw

    def Resolve(self):
        pass

    def FreeBusy(self, _start, _interval, _complete_format):
        return self._raw


class FakeNamespace:
    def __init__(self, recipient):
        self._recipient = recipient

    def CreateRecipient(self, _email):
        return self._recipient


def test_get_free_busy_raises_when_unresolvable():
    from outlook_classic_cli.client.calendar import get_free_busy
    from outlook_classic_cli.errors import OutlookError

    namespace = FakeNamespace(FakeRecipient(resolved=False))

    with pytest.raises(OutlookError):
        get_free_busy(None, namespace, email="nobody@example.com", start="2026-07-08T00:00:00")


def test_get_free_busy_raises_when_no_data_published():
    from outlook_classic_cli.client.calendar import get_free_busy
    from outlook_classic_cli.errors import OutlookError

    namespace = FakeNamespace(FakeRecipient(resolved=True, raw=""))

    with pytest.raises(OutlookError):
        get_free_busy(None, namespace, email="a@b.com", start="2026-07-08T00:00:00")


def test_get_free_busy_returns_decoded_blocks():
    from outlook_classic_cli.client.calendar import get_free_busy

    namespace = FakeNamespace(FakeRecipient(resolved=True, raw="000022220000"))

    result = get_free_busy(
        None, namespace, email="a@b.com", start="2026-07-08T00:00:00", days=1, interval_minutes=60
    )

    assert result["email"] == "a@b.com"
    assert result["days"] == 1
    assert result["interval_minutes"] == 60
    assert len(result["blocks"]) == 12
    assert result["blocks"][4]["status"] == "busy"
