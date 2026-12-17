"""Tests for outlook_classic_cli.client.mail — get_conversation_thread."""

import datetime as dt
import sys

import pytest

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="client modules import pywin32"
)


class FakeMailItem:
    def __init__(self, entry_id, subject, received=None, conversation_id=None):
        from outlook_classic_cli.constants import OL_CLASS_MAIL

        self.EntryID = entry_id
        self.Subject = subject
        self.SenderName = "Sender"
        self.SenderEmailAddress = "sender@example.com"
        self.To = ""
        self.ReceivedTime = received
        self.SentOn = None
        self.UnRead = False
        self.FlagStatus = 0
        self.Attachments = None
        self.Importance = 1
        self.Body = ""
        self.Class = OL_CLASS_MAIL
        self.ConversationID = conversation_id
        self.Parent = None
        self._conversation = None
        self._conversation_error = None

    def GetConversation(self):
        if self._conversation_error:
            raise self._conversation_error
        return self._conversation


class FakeConversation:
    def __init__(self, roots, children_map):
        self._roots = roots
        self._children_map = children_map

    def GetRootItems(self):
        return list(self._roots)

    def GetChildren(self, item):
        return list(self._children_map.get(item.EntryID, []))


class FakeItems(list):
    def Restrict(self, query):
        return FakeItems([item for item in self if item.ConversationID and item.ConversationID in query])


class FakeFolder:
    def __init__(self, items):
        self.Items = FakeItems(items)


class FakeNamespace:
    def __init__(self, item_by_id):
        self._item_by_id = item_by_id

    def GetItemFromID(self, entry_id):
        return self._item_by_id[entry_id]


def test_get_conversation_thread_walks_tree_and_sorts_by_time():
    from outlook_classic_cli.client.mail import get_conversation_thread

    root = FakeMailItem("m1", "Root", received=dt.datetime(2026, 1, 1, 9, 0))
    child1 = FakeMailItem("m2", "Reply 1", received=dt.datetime(2026, 1, 1, 10, 0))
    child2 = FakeMailItem("m3", "Reply 2", received=dt.datetime(2026, 1, 1, 8, 0))
    grandchild = FakeMailItem("m4", "Reply to Reply 1", received=dt.datetime(2026, 1, 1, 11, 0))

    conversation = FakeConversation(
        roots=[root],
        children_map={"m1": [child1, child2], "m2": [grandchild]},
    )
    root._conversation = conversation

    namespace = FakeNamespace(item_by_id={"m1": root})

    result = get_conversation_thread(None, namespace, entry_id="m1")

    assert result["scope"] == "conversation"
    assert result["count"] == 4
    assert [item["entry_id"] for item in result["items"]] == ["m3", "m1", "m2", "m4"]


def test_get_conversation_thread_falls_back_when_conversation_returns_none():
    from outlook_classic_cli.client.mail import get_conversation_thread

    anchor = FakeMailItem("m1", "Root", received=dt.datetime(2026, 1, 1, 9, 0), conversation_id="conv-1")
    same_thread = FakeMailItem("m2", "Reply", received=dt.datetime(2026, 1, 1, 10, 0), conversation_id="conv-1")
    other_thread = FakeMailItem("m3", "Unrelated", received=dt.datetime(2026, 1, 1, 9, 30), conversation_id="conv-2")

    folder = FakeFolder([anchor, same_thread, other_thread])
    anchor.Parent = folder

    namespace = FakeNamespace(item_by_id={"m1": anchor})

    result = get_conversation_thread(None, namespace, entry_id="m1")

    assert result["scope"] == "folder"
    assert {item["entry_id"] for item in result["items"]} == {"m1", "m2"}


def test_get_conversation_thread_falls_back_when_get_conversation_raises():
    from outlook_classic_cli.client.mail import get_conversation_thread

    anchor = FakeMailItem("m1", "Root", received=dt.datetime(2026, 1, 1, 9, 0), conversation_id="conv-1")
    anchor._conversation_error = RuntimeError("conversation view unavailable")
    folder = FakeFolder([anchor])
    anchor.Parent = folder

    namespace = FakeNamespace(item_by_id={"m1": anchor})

    result = get_conversation_thread(None, namespace, entry_id="m1")

    assert result["scope"] == "folder"
    assert result["count"] == 1
