"""Tests for outlook_classic_cli.client.calendar — events CRUD and meeting response."""

import sys

import pytest

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="client modules import pywin32"
)


class FakeRecipient:
    def __init__(self, name="", address="", rtype=1, response=0):
        self.Name = name
        self.Address = address
        self.Type = rtype
        self.MeetingResponseStatus = response


class FakeRecipients(list):
    def Add(self, addr):
        rec = FakeRecipient(name=addr, address=addr)
        self.append(rec)
        return rec

    def ResolveAll(self):
        pass


class FakeEvent:
    def __init__(
        self,
        entry_id="e1",
        subject="Meeting",
        start=None,
        end=None,
        location="",
        organizer="",
        recur_state=0,
        all_day=False,
        body="",
        recipients=None,
        reminder_minutes=15,
        categories="",
    ):
        self.EntryID = entry_id
        self.Subject = subject
        self.Start = start
        self.End = end
        self.Location = location
        self.Organizer = organizer
        self.RecurrenceState = recur_state
        self.AllDayEvent = all_day
        self.Body = body
        self.Recipients = FakeRecipients(recipients or [])
        self.ReminderMinutesBeforeStart = reminder_minutes
        self.Categories = categories
        self.saved = False
        self.deleted = False
        self.sent = False
        self.respond_calls = []
        self.MeetingStatus = None
        self.ReminderSet = False

    def Save(self):
        self.saved = True

    def Delete(self):
        self.deleted = True

    def Send(self):
        self.sent = True

    def Respond(self, code, _confirm):
        self.respond_calls.append(code)
        return FakeResponseItem()


class FakeResponseItem:
    def __init__(self):
        self.sent = False

    def Send(self):
        self.sent = True


class FakeItems(list):
    def __init__(self, items):
        super().__init__(items)
        self.IncludeRecurrences = False
        self._restrict_filter = None

    def Sort(self, *_args, **_kwargs):
        pass

    def Restrict(self, filter_str):
        self._restrict_filter = filter_str
        return self


class FakeFolder:
    def __init__(self, items):
        self.Items = FakeItems(items)


class FakeNamespace:
    def __init__(self, events=None, item_by_id=None, recipient=None):
        self._folder = FakeFolder(events or [])
        self._item_by_id = item_by_id or {}
        self._recipient = recipient

    def GetDefaultFolder(self, _folder_id):
        return self._folder

    def GetItemFromID(self, entry_id):
        return self._item_by_id[entry_id]

    def CreateRecipient(self, _email):
        return self._recipient


class FakeOutlook:
    def __init__(self):
        self.created_items = []

    def CreateItem(self, item_type):
        appt = FakeEvent(entry_id=f"new-{len(self.created_items)}")
        self.created_items.append((item_type, appt))
        return appt


def test_list_events_returns_summaries_within_window():
    from outlook_classic_cli.client.calendar import list_events

    events = [FakeEvent(entry_id="e1"), FakeEvent(entry_id="e2")]
    namespace = FakeNamespace(events=events)

    result = list_events(None, namespace, start="2026-07-08T00:00:00", end="2026-07-20T00:00:00")

    assert result["count"] == 2
    assert {i["entry_id"] for i in result["items"]} == {"e1", "e2"}
    assert namespace._folder.Items.IncludeRecurrences is True


def test_list_events_respects_limit_and_defaults():
    from outlook_classic_cli.client.calendar import list_events

    events = [FakeEvent(entry_id=f"e{i}") for i in range(5)]
    namespace = FakeNamespace(events=events)

    result = list_events(None, namespace, limit=2, include_recurrences=False)

    assert result["count"] == 2
    assert namespace._folder.Items.IncludeRecurrences is False


def test_get_event_returns_full_detail_with_attendees():
    from outlook_classic_cli.client.calendar import get_event

    recipient = FakeRecipient(name="Alice", address="alice@example.com", rtype=1, response=3)
    event = FakeEvent(entry_id="e1", recipients=[recipient], body="agenda notes")
    namespace = FakeNamespace(item_by_id={"e1": event})

    result = get_event(None, namespace, entry_id="e1")

    assert result["body"] == "agenda notes"
    assert result["attendees"] == [
        {"name": "Alice", "address": "alice@example.com", "type": 1, "response": 3}
    ]


def test_get_event_no_recipients_yields_empty_attendees():
    from outlook_classic_cli.client.calendar import get_event

    event = FakeEvent(entry_id="e1", recipients=[])
    namespace = FakeNamespace(item_by_id={"e1": event})

    result = get_event(None, namespace, entry_id="e1")

    assert result["attendees"] == []


def test_create_event_basic():
    from outlook_classic_cli.client.calendar import create_event

    outlook = FakeOutlook()
    namespace = FakeNamespace()

    result = create_event(
        outlook,
        namespace,
        subject="Standup",
        start="2026-07-08T09:00:00",
        end="2026-07-08T09:30:00",
        location="Room A",
        body="daily sync",
    )

    assert result["status"] == "created"
    _item_type, appt = outlook.created_items[0]
    assert appt.saved is True
    assert appt.Location == "Room A"
    assert appt.Body == "daily sync"
    assert appt.sent is False


def test_create_event_with_attendees_sends_meeting_request():
    from outlook_classic_cli.client.calendar import create_event
    from outlook_classic_cli.constants import OL_MEETING

    outlook = FakeOutlook()
    namespace = FakeNamespace()

    result = create_event(
        outlook,
        namespace,
        subject="Planning",
        start="2026-07-08T09:00:00",
        end="2026-07-08T10:00:00",
        attendees=["bob@example.com", "carol@example.com"],
    )

    _item_type, appt = outlook.created_items[0]
    assert appt.MeetingStatus == OL_MEETING
    assert len(appt.Recipients) == 2
    assert appt.sent is True
    assert result["status"] == "created"


def test_create_event_with_recurrence_applies_pattern():
    from outlook_classic_cli.client.calendar import create_event
    from outlook_classic_cli.schemas import Recurrence

    outlook = FakeOutlook()
    namespace = FakeNamespace()

    class FakePattern:
        def __init__(self):
            self.RecurrenceType = None
            self.Interval = None
            self.Occurrences = None
            self.PatternEndDate = None

    class RecurringEvent(FakeEvent):
        def __init__(self, *a, **kw):
            super().__init__(*a, **kw)
            self.pattern = FakePattern()

        def GetRecurrencePattern(self):
            return self.pattern

    def create_item(item_type):
        appt = RecurringEvent(entry_id="r1")
        outlook.created_items.append((item_type, appt))
        return appt

    outlook.CreateItem = create_item

    result = create_event(
        outlook,
        namespace,
        subject="Weekly sync",
        start="2026-07-08T09:00:00",
        end="2026-07-08T09:30:00",
        recurrence=Recurrence(type="weekly", interval=2, occurrences=5),
    )

    _item_type, appt = outlook.created_items[0]
    assert appt.pattern.Interval == 2
    assert appt.pattern.Occurrences == 5
    assert result["status"] == "created"


def test_create_event_without_reminder():
    from outlook_classic_cli.client.calendar import create_event

    outlook = FakeOutlook()
    namespace = FakeNamespace()

    create_event(
        outlook,
        namespace,
        subject="No reminder",
        start="2026-07-08T09:00:00",
        end="2026-07-08T09:30:00",
        reminder_minutes=None,
    )

    _item_type, appt = outlook.created_items[0]
    assert appt.ReminderSet is False


def test_update_event_applies_only_provided_fields():
    from outlook_classic_cli.client.calendar import update_event

    event = FakeEvent(entry_id="e1", subject="Old", location="Old Room")
    namespace = FakeNamespace(item_by_id={"e1": event})

    result = update_event(None, namespace, entry_id="e1", subject="New", location="New Room")

    assert event.Subject == "New"
    assert event.Location == "New Room"
    assert event.saved is True
    assert result == {"status": "updated", "entry_id": "e1"}


def test_update_event_updates_start_end_body():
    from outlook_classic_cli.client.calendar import update_event

    event = FakeEvent(entry_id="e1")
    namespace = FakeNamespace(item_by_id={"e1": event})

    update_event(
        None,
        namespace,
        entry_id="e1",
        start="2026-07-08T09:00:00",
        end="2026-07-08T10:00:00",
        body="updated notes",
    )

    assert event.Body == "updated notes"
    assert event.Start is not None
    assert event.End is not None


def test_delete_event_removes_item():
    from outlook_classic_cli.client.calendar import delete_event

    event = FakeEvent(entry_id="e1", subject="Doomed")
    namespace = FakeNamespace(item_by_id={"e1": event})

    result = delete_event(None, namespace, entry_id="e1")

    assert event.deleted is True
    assert result == {"status": "deleted", "subject": "Doomed", "entry_id": "e1"}


def test_respond_event_accepts_and_sends_by_default():
    from outlook_classic_cli.client.calendar import respond_event
    from outlook_classic_cli.constants import OL_MEETING_ACCEPTED

    event = FakeEvent(entry_id="e1")
    namespace = FakeNamespace(item_by_id={"e1": event})

    result = respond_event(None, namespace, entry_id="e1", response="accept")

    assert event.respond_calls == [OL_MEETING_ACCEPTED]
    assert result == {"status": "responded", "response": "accept"}


def test_respond_event_without_sending_response():
    from outlook_classic_cli.client.calendar import respond_event

    event = FakeEvent(entry_id="e1")
    namespace = FakeNamespace(item_by_id={"e1": event})

    result = respond_event(None, namespace, entry_id="e1", response="tentative", send_response=False)

    assert result["status"] == "responded"


def test_respond_event_rejects_invalid_response():
    from outlook_classic_cli.client.calendar import respond_event
    from outlook_classic_cli.errors import OutlookError

    event = FakeEvent(entry_id="e1")
    namespace = FakeNamespace(item_by_id={"e1": event})

    with pytest.raises(OutlookError):
        respond_event(None, namespace, entry_id="e1", response="maybe")
