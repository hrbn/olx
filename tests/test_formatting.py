"""Tests for utils.formatting — markdown renderers + helpers."""

import datetime as dt
import json

import pytest

from outlook_classic_cli.errors import OutlookError
from outlook_classic_cli.utils.formatting import (
    format_response,
    from_iso,
    to_iso,
    truncate,
)


def test_to_iso_relabels_fake_utc_as_local():
    # pywin32 hands us Outlook's local wall-clock time tagged as UTC.
    # The wall-clock value must be preserved and get the real local offset.
    fake_utc = dt.datetime(2026, 6, 10, 16, 33, 22, tzinfo=dt.timezone.utc)
    expected = dt.datetime(2026, 6, 10, 16, 33, 22).astimezone()
    assert to_iso(fake_utc) == expected.isoformat()
    assert "16:33:22" in to_iso(fake_utc)


def test_to_iso_naive_gets_local_offset():
    naive = dt.datetime(2026, 1, 5, 9, 0, 0)
    assert to_iso(naive) == naive.astimezone().isoformat()


def test_to_iso_handles_none_and_str():
    assert to_iso(None) is None
    assert to_iso("2026-01-01") == "2026-01-01"


def test_truncate_short_passthrough():
    assert truncate("hi", 10) == "hi"


def test_truncate_long_appends_ellipsis():
    out = truncate("a" * 100, 10)
    assert out.endswith("…")
    assert len(out) <= 11


def test_truncate_handles_none():
    assert truncate(None) == ""


def test_format_json_passthrough():
    out = format_response({"a": 1}, "json")
    assert json.loads(out) == {"a": 1}


def test_format_markdown_mail_collection():
    payload = {
        "count": 1,
        "folder": "Inbox",
        "items": [
            {
                "subject": "Hello",
                "from": "Alice",
                "from_address": "alice@example.com",
                "received": "2026-04-25T10:00:00",
                "unread": True,
                "has_attachments": False,
                "preview": "body preview",
                "entry_id": "abc",
            }
        ],
    }
    out = format_response(payload, "markdown")
    assert "**Hello**" in out
    assert "Alice" in out
    assert "alice@example.com" in out
    assert "abc" in out


def test_format_markdown_categories_collection():
    payload = {
        "count": 2,
        "items": [
            {"name": "Work", "color": 1},
            {"name": "Home", "color": 7},
        ],
    }
    out = format_response(payload, "markdown")
    assert "Work" in out
    assert "Home" in out
    assert "color 1" in out


def test_format_markdown_rules_collection():
    payload = {
        "count": 1,
        "items": [{"index": 1, "name": "Move newsletters", "enabled": True}],
    }
    out = format_response(payload, "markdown")
    assert "Move newsletters" in out
    assert "ON" in out


def test_format_markdown_mail_detail():
    payload = {
        "subject": "Project update",
        "from": "Bob",
        "from_address": "bob@example.com",
        "to": "anas@example.com",
        "received": "2026-04-25T11:00:00",
        "body": "Here's the update.",
        "html_body": "<p>Here's the update.</p>",
        "attachments": [],
    }
    out = format_response(payload, "markdown")
    assert out.startswith("# Project update")
    assert "Bob" in out
    assert "Here's the update." in out


def test_format_markdown_mail_header_keys():
    payload = {
        "entry_id": "message-id",
        "header_keys": ["Message-ID", "Received"],
    }
    out = format_response(payload, "markdown")
    assert out.startswith("# Headers")
    assert "message-id" in out
    assert "`Message-ID`" in out
    assert "`Received`" in out


def test_to_iso_falls_back_when_astimezone_overflows():
    class SentinelDatetime(dt.datetime):
        def astimezone(self, tz=None):
            raise OverflowError("sentinel date out of range")

    value = SentinelDatetime(4501, 1, 1, tzinfo=dt.timezone.utc)
    assert to_iso(value) == "4501-01-01T00:00:00"


def test_from_iso_none_returns_none():
    assert from_iso(None) is None


def test_from_iso_invalid_raises_outlook_error():
    with pytest.raises(OutlookError):
        from_iso("not-a-date")


def test_from_iso_strips_tzinfo_and_converts_to_local():
    parsed = from_iso("2026-01-01T10:00:00+05:00")
    assert parsed.tzinfo is None
    expected = dt.datetime(2026, 1, 1, 10, 0, 0, tzinfo=dt.timezone(dt.timedelta(hours=5)))
    assert parsed == expected.astimezone().replace(tzinfo=None)


def test_format_markdown_non_dict_falls_back_to_json_block():
    out = format_response([1, 2, 3], "markdown")
    assert out.startswith("```json")
    assert "1" in out


def test_format_markdown_collection_includes_query_header():
    payload = {
        "query": "budget",
        "count": 1,
        "items": [{"full_name": "Alice"}],
    }
    out = format_response(payload, "markdown")
    assert "query: `budget`" in out


def test_format_markdown_events_collection():
    payload = {
        "count": 1,
        "items": [
            {
                "subject": "Standup",
                "start": "2026-01-01T09:00:00",
                "end": "2026-01-01T09:30:00",
                "location": "Room 1",
                "organizer": "Bob",
                "entry_id": "evt1",
            }
        ],
    }
    out = format_response(payload, "markdown")
    assert "**Standup**" in out
    assert "Room 1" in out
    assert "Bob" in out
    assert "evt1" in out


def test_format_markdown_contacts_collection():
    payload = {
        "count": 2,
        "items": [
            {
                "full_name": "Alice Example",
                "email": "alice@example.com",
                "company": "Acme",
                "job_title": "Engineer",
                "entry_id": "c1",
            },
            {
                "full_name": "Directory Person",
                "source": "directory",
            },
        ],
    }
    out = format_response(payload, "markdown")
    assert "Alice Example" in out
    assert "alice@example.com" in out
    assert "Engineer @ Acme" in out
    assert "c1" in out
    assert "_(directory)_" in out


def test_format_markdown_tasks_collection():
    payload = {
        "count": 2,
        "items": [
            {"subject": "Do thing", "complete": False, "due_date": "2026-01-01", "entry_id": "t1"},
            {"subject": "Done thing", "complete": True, "due_date": None, "entry_id": "t2"},
        ],
    }
    out = format_response(payload, "markdown")
    assert "[ ] **Do thing**" in out
    assert "[x] **Done thing**" in out
    assert "due: 2026-01-01" in out


def test_format_markdown_folders_collection():
    payload = {
        "count": 1,
        "items": [{"path": "Inbox/Sub", "item_count": 5, "unread_count": 2}],
    }
    out = format_response(payload, "markdown")
    assert "`Inbox/Sub`" in out
    assert "5 items" in out
    assert "2 unread" in out


def test_format_markdown_attachments_collection():
    payload = {
        "count": 1,
        "items": [{"index": 1, "filename": "report.pdf", "size_bytes": 1024}],
    }
    out = format_response(payload, "markdown")
    assert "report.pdf" in out
    assert "1024 bytes" in out


def test_format_markdown_unknown_collection_falls_back_to_json():
    payload = {"count": 1, "items": [{"weird": "shape"}]}
    out = format_response(payload, "markdown")
    assert "```json" in out
    assert "weird" in out


def test_format_markdown_collection_has_more_shows_next_offset():
    payload = {
        "count": 1,
        "has_more": True,
        "next_offset": 25,
        "items": [{"full_name": "Alice"}],
    }
    out = format_response(payload, "markdown")
    assert "offset=25" in out


def test_format_markdown_header_keys_empty():
    payload = {"entry_id": "m1", "header_keys": []}
    out = format_response(payload, "markdown")
    assert "_(no transport headers found on this item)_" in out


def test_format_markdown_mail_detail_full_fields():
    payload = {
        "subject": "Project update",
        "from": "Bob",
        "from_address": "bob@example.com",
        "to": "anas@example.com",
        "cc": "carol@example.com",
        "received": "2026-04-25T11:00:00",
        "start": "2026-04-25T14:00:00",
        "end": "2026-04-25T15:00:00",
        "location": "Room 2",
        "body": "a" * 20,
        "body_truncated": True,
        "body_total_chars": 500,
        "attachments": [{"index": 1, "filename": "a.txt", "size_bytes": 10}],
    }
    out = format_response(payload, "markdown")
    assert "**CC:** carol@example.com" in out
    assert "**When:** 2026-04-25T14:00:00 -> 2026-04-25T15:00:00" in out
    assert "**Location:** Room 2" in out
    assert "a.txt" in out
    assert "body truncated at 20 of 500 chars" in out


def test_format_markdown_selected_mail_headers():
    payload = {
        "entry_id": "message-id",
        "headers": {
            "Message-ID": ["<abc@example.com>"],
            "Received": ["by mx1.example.com", "by mx2.example.com"],
            "DKIM-Signature": [],
        },
    }
    out = format_response(payload, "markdown")
    assert "**Message-ID:**" in out
    assert "- <abc@example.com>" in out
    assert "- by mx1.example.com" in out
    assert "- by mx2.example.com" in out
    assert "- _(not found)_" in out
