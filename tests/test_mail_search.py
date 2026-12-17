"""Tests for the pure-Python parts of mail search."""

import sys

import pytest

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="client modules import pywin32"
)


def test_split_single_word():
    from outlook_classic_cli.client.mail import split_search_words

    anchor, remaining = split_search_words("Budget")
    assert anchor == "budget"
    assert remaining == []


def test_split_multi_word_picks_longest_anchor():
    from outlook_classic_cli.client.mail import split_search_words

    anchor, remaining = split_search_words("teams not working")
    assert anchor == "working"
    assert sorted(remaining) == ["not", "teams"]


def test_split_handles_duplicate_longest():
    from outlook_classic_cli.client.mail import split_search_words

    anchor, remaining = split_search_words("alpha alpha beta")
    assert anchor == "alpha"
    # only one instance of the anchor is removed
    assert sorted(remaining) == ["alpha", "beta"]


def test_split_whitespace_only_falls_back_to_raw():
    from outlook_classic_cli.client.mail import split_search_words

    anchor, remaining = split_search_words("  ")
    assert anchor == "  "
    assert remaining == []


class FakePropertyAccessor:
    def __init__(self, values_by_proptag):
        self.values_by_proptag = values_by_proptag

    def GetProperty(self, proptag):
        value = self.values_by_proptag[proptag]
        if isinstance(value, Exception):
            raise value
        return value


class FakeNamespace:
    def __init__(self, item):
        self.item = item

    def GetItemFromID(self, entry_id):
        assert entry_id == "message-id"
        return self.item


class FakeMailItem:
    EntryID = "message-id"
    Subject = "Headers"
    SenderName = "Alice"
    SenderEmailAddress = "alice@example.com"
    To = "bob@example.com"
    CC = ""
    ReceivedTime = None
    SentOn = None

    def __init__(self, values_by_proptag):
        self.PropertyAccessor = FakePropertyAccessor(values_by_proptag)


def test_get_mail_headers_without_keys_returns_available_keys_only():
    from outlook_classic_cli.client.mail import (
        TRANSPORT_HEADERS_ANSI_PROPTAG,
        TRANSPORT_HEADERS_UNICODE_PROPTAG,
        get_mail_headers,
    )

    item = FakeMailItem(
        {
            TRANSPORT_HEADERS_UNICODE_PROPTAG: RuntimeError("missing"),
            TRANSPORT_HEADERS_ANSI_PROPTAG: (
                "Message-ID: <abc@example.com>\r\n"
                "Received: by mx1.example.com\r\n"
                "Received: by mx2.example.com"
            ),
        }
    )

    result = get_mail_headers(None, FakeNamespace(item), entry_id="message-id")

    assert result == {
        "entry_id": "message-id",
        "header_keys": ["Message-ID", "Received"],
    }


def test_get_mail_headers_with_keys_returns_requested_values():
    from outlook_classic_cli.client.mail import (
        TRANSPORT_HEADERS_ANSI_PROPTAG,
        TRANSPORT_HEADERS_UNICODE_PROPTAG,
        get_mail_headers,
    )

    item = FakeMailItem(
        {
            TRANSPORT_HEADERS_UNICODE_PROPTAG: (
                "Received: by mx1.example.com\r\n"
                "Message-ID: <abc@example.com>\r\n"
                "Received: by mx2.example.com"
            ),
            TRANSPORT_HEADERS_ANSI_PROPTAG: "unused",
        }
    )

    result = get_mail_headers(
        None,
        FakeNamespace(item),
        entry_id="message-id",
        header_keys=["Received", "Message-ID", "DKIM-Signature"],
    )

    assert result == {
        "entry_id": "message-id",
        "headers": {
            "Received": ["by mx1.example.com", "by mx2.example.com"],
            "Message-ID": ["<abc@example.com>"],
            "DKIM-Signature": [],
        },
    }
