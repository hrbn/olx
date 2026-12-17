"""New-mail poller tests.

Fakes the COM object graph (Folder/Items/Restrict/Attachments) rather
than touching real Outlook — these validate the Python-side polling
logic (payload shape, high-water tracking, dedup, recursive folder
walk), not COM itself.
"""

from __future__ import annotations

import datetime as dt

from outlook_classic_cli.constants import OL_CLASS_MAIL
from outlook_classic_cli.server.events import (
    NewMailPoller,
    _folder_path,
    build_mail_event_payload,
)


class _FakeAttachments:
    def __init__(self, count: int) -> None:
        self.Count = count


class _FakeItem:
    def __init__(self, entry_id: str, received: dt.datetime, **overrides):
        self.Class = OL_CLASS_MAIL
        self.EntryID = entry_id
        self.Subject = "Hello"
        self.SenderName = "Alice"
        self.SenderEmailAddress = "alice@example.com"
        self.ReceivedTime = received
        self.Attachments = _FakeAttachments(0)
        for key, value in overrides.items():
            setattr(self, key, value)


class _FakeItems(list):
    def Sort(self, *args, **kwargs):
        pass

    def Restrict(self, clause):
        return list(self)


class _FakeFolders(list):
    pass


class _FakeFolder:
    def __init__(self, name, parent=None, items=None, subfolders=None):
        self.Name = name
        self.Parent = parent
        self.Items = _FakeItems(items or [])
        self.Folders = _FakeFolders(subfolders or [])


class _FakeNamespace:
    def __init__(self, inbox):
        self._inbox = inbox

    def GetDefaultFolder(self, folder_id):
        return self._inbox


def test_build_mail_event_payload():
    item = _FakeItem("abc123", dt.datetime(2026, 7, 22, 10, 0, 0))
    payload = build_mail_event_payload(item, "Inbox")

    assert payload["entry_id"] == "abc123"
    assert payload["subject"] == "Hello"
    assert payload["folder"] == "Inbox"
    assert payload["has_attachments"] is False


def test_build_mail_event_payload_with_attachments():
    item = _FakeItem("abc123", dt.datetime(2026, 7, 22, 10, 0, 0), Attachments=_FakeAttachments(2))
    assert build_mail_event_payload(item, "Inbox")["has_attachments"] is True


def test_poll_before_reset_is_a_noop():
    inbox = _FakeFolder("Inbox")
    namespace = _FakeNamespace(inbox)
    notified = []

    poller = NewMailPoller(notify=lambda event, payload, folders: notified.append(payload))
    poller.poll(namespace)  # no reset() called yet

    assert notified == []
    assert poller._high_water is not None  # poll() self-initializes via reset()


def test_poll_notifies_only_items_after_high_water():
    now = dt.datetime.now()
    old_item = _FakeItem("old", now - dt.timedelta(minutes=5))
    new_item = _FakeItem("new", now + dt.timedelta(seconds=5))
    inbox = _FakeFolder("Inbox", items=[old_item, new_item])
    namespace = _FakeNamespace(inbox)

    notified = []
    poller = NewMailPoller(notify=lambda event, payload, folders: notified.append(payload))
    poller.reset()
    poller.poll(namespace)

    assert len(notified) == 1
    assert notified[0]["entry_id"] == "new"


def test_poll_does_not_renotify_same_item():
    now = dt.datetime.now()
    item = _FakeItem("dup", now + dt.timedelta(seconds=5))
    inbox = _FakeFolder("Inbox", items=[item])
    namespace = _FakeNamespace(inbox)

    notified = []
    poller = NewMailPoller(notify=lambda event, payload, folders: notified.append(payload))
    poller.reset()
    poller.poll(namespace)
    poller.poll(namespace)  # item still in the Restrict lookback window

    assert len(notified) == 1


def test_poll_recurses_into_subfolders():
    now = dt.datetime.now()
    sub_item = _FakeItem("sub-item", now + dt.timedelta(seconds=5))
    sub = _FakeFolder("Archive", items=[sub_item])
    inbox = _FakeFolder("Inbox", subfolders=[sub])
    sub.Parent = inbox
    namespace = _FakeNamespace(inbox)

    notified = []
    poller = NewMailPoller(notify=lambda event, payload, folders: notified.append(payload))
    poller.reset()
    poller.poll(namespace)

    assert len(notified) == 1
    assert notified[0]["entry_id"] == "sub-item"
    assert notified[0]["folder"] == "Inbox/Archive"


def test_poll_ignores_non_mail_items():
    now = dt.datetime.now()
    item = _FakeItem("cal-item", now + dt.timedelta(seconds=5), Class=26)  # OL_CLASS_APPOINTMENT
    inbox = _FakeFolder("Inbox", items=[item])
    namespace = _FakeNamespace(inbox)

    notified = []
    poller = NewMailPoller(notify=lambda event, payload, folders: notified.append(payload))
    poller.reset()
    poller.poll(namespace)

    assert notified == []


def test_reset_clears_dedup_state():
    poller = NewMailPoller(notify=lambda event, payload, folders: None)
    poller.reset()
    poller._notified_ids.add("stale-id")
    poller.reset()

    assert poller._notified_ids == set()


def test_poll_watches_only_requested_folders_when_specified(monkeypatch):
    now = dt.datetime.now()
    inbox_item = _FakeItem("inbox-item", now + dt.timedelta(seconds=5))
    inbox = _FakeFolder("Inbox", items=[inbox_item])

    other_item = _FakeItem("other-item", now + dt.timedelta(seconds=5))
    other = _FakeFolder("Projects", items=[other_item])
    namespace = _FakeNamespace(inbox)

    from outlook_classic_cli.server import events as events_module

    monkeypatch.setattr(events_module, "resolve_folder", lambda ns, path: other)

    notified = []
    poller = NewMailPoller(
        notify=lambda event, payload, folders: notified.append(payload),
        watched_folders=lambda: {"Sent Items/Projects"},
    )
    poller.reset()
    poller.poll(namespace)

    # Once any subscription names folders, the Inbox is no longer watched
    # implicitly — only the requested folders are.
    entry_ids = {p["entry_id"] for p in notified}
    assert entry_ids == {"other-item"}


def test_folder_path_reports_the_full_ancestry():
    """resolve_folder() accepts arbitrary-depth paths, so a truncated path
    would be unusable for anyone trying to look the folder back up."""
    store_root = _FakeFolder("user@example.com")
    inbox = _FakeFolder("Inbox", parent=store_root)
    projects = _FakeFolder("Projects", parent=inbox)
    quinn = _FakeFolder("Quinn", parent=projects)

    assert _folder_path(quinn) == "user@example.com/Inbox/Projects/Quinn"


def test_scoped_event_is_attributed_to_the_subscribed_spec(monkeypatch):
    """The spec a subscriber wrote ("inbox") never equals the folder's real
    path, so the poller must report the spec it matched, not the path."""
    now = dt.datetime.now()
    store_root = _FakeFolder("user@example.com")
    inbox = _FakeFolder("Inbox", parent=store_root, items=[_FakeItem("m", now + dt.timedelta(seconds=5))])
    namespace = _FakeNamespace(inbox)

    from outlook_classic_cli.server import events as events_module

    monkeypatch.setattr(events_module, "resolve_folder", lambda ns, path: inbox)

    matched = []
    poller = NewMailPoller(
        notify=lambda event, payload, folders: matched.append(folders),
        watched_folders=lambda: {"inbox"},
    )
    poller.reset()
    poller.poll(namespace)

    assert matched == [{"inbox"}]


def test_subfolder_of_a_watched_root_inherits_the_root_spec(monkeypatch):
    """Mail landing under a watched folder still belongs to that watch;
    dropping it would mean polling the subtree and discarding the result."""
    now = dt.datetime.now()
    archive = _FakeFolder("Archive", items=[_FakeItem("deep", now + dt.timedelta(seconds=5))])
    projects = _FakeFolder("Projects", subfolders=[archive])
    archive.Parent = projects
    namespace = _FakeNamespace(_FakeFolder("Inbox"))

    from outlook_classic_cli.server import events as events_module

    monkeypatch.setattr(events_module, "resolve_folder", lambda ns, path: projects)

    notified = []
    poller = NewMailPoller(
        notify=lambda event, payload, folders: notified.append((payload, folders)),
        watched_folders=lambda: {"Inbox/Projects"},
    )
    poller.reset()
    poller.poll(namespace)

    assert len(notified) == 1
    payload, folders = notified[0]
    assert payload["entry_id"] == "deep"
    assert payload["folder"] == "Projects/Archive"
    assert folders == {"Inbox/Projects"}


def test_default_inbox_watch_attributes_no_spec():
    """With no subscription naming folders there is nothing to scope to, so
    unscoped subscriptions must still match."""
    now = dt.datetime.now()
    inbox = _FakeFolder("Inbox", items=[_FakeItem("m", now + dt.timedelta(seconds=5))])
    namespace = _FakeNamespace(inbox)

    matched = []
    poller = NewMailPoller(notify=lambda event, payload, folders: matched.append(folders))
    poller.reset()
    poller.poll(namespace)

    assert matched == [set()]


def test_two_specs_resolving_to_one_folder_both_match(monkeypatch):
    now = dt.datetime.now()
    inbox = _FakeFolder("Inbox", items=[_FakeItem("m", now + dt.timedelta(seconds=5))])
    namespace = _FakeNamespace(inbox)

    from outlook_classic_cli.server import events as events_module

    monkeypatch.setattr(events_module, "resolve_folder", lambda ns, path: inbox)

    matched = []
    poller = NewMailPoller(
        notify=lambda event, payload, folders: matched.append(folders),
        watched_folders=lambda: {"inbox", "Inbox"},
    )
    poller.reset()
    poller.poll(namespace)

    assert matched == [{"inbox", "Inbox"}]


def test_poll_skips_unresolvable_watched_folder(monkeypatch):
    now = dt.datetime.now()
    inbox_item = _FakeItem("inbox-item", now + dt.timedelta(seconds=5))
    inbox = _FakeFolder("Inbox", items=[inbox_item])
    namespace = _FakeNamespace(inbox)

    from outlook_classic_cli.server import events as events_module

    def _raise(ns, path):
        raise RuntimeError(f"not found: {path}")

    monkeypatch.setattr(events_module, "resolve_folder", _raise)

    notified = []
    poller = NewMailPoller(
        notify=lambda event, payload, folders: notified.append(payload),
        watched_folders=lambda: {"Nonexistent/Folder"},
    )
    poller.reset()
    poller.poll(namespace)  # must not raise; the folder just fails to resolve

    assert notified == []
