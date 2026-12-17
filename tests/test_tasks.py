"""Tests for outlook_classic_cli.client.tasks — get_task/search_tasks."""

import sys

import pytest

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="client modules import pywin32"
)


class FakeTaskItem:
    def __init__(self, entry_id, subject, body="", complete=False, klass=None):
        from outlook_classic_cli.constants import OL_CLASS_TASK

        self.EntryID = entry_id
        self.Subject = subject
        self.Body = body
        self.Complete = complete
        self.Class = OL_CLASS_TASK if klass is None else klass
        self.DueDate = None
        self.StartDate = None
        self.PercentComplete = 0
        self.Importance = 1
        self.Status = 0


class FakeItems(list):
    def Sort(self, *_args, **_kwargs):
        pass


class FakeFolder:
    def __init__(self, items):
        self.Items = FakeItems(items)


class FakeNamespace:
    def __init__(self, items=None, item_by_id=None):
        self._folder = FakeFolder(items or [])
        self._item_by_id = item_by_id or {}

    def GetDefaultFolder(self, _folder_id):
        return self._folder

    def GetItemFromID(self, entry_id):
        return self._item_by_id[entry_id]


def test_get_task_returns_full_detail():
    from outlook_classic_cli.client.tasks import get_task

    task = FakeTaskItem("t1", "Follow up", body="call back")
    namespace = FakeNamespace(item_by_id={"t1": task})

    result = get_task(None, namespace, entry_id="t1")

    assert result["entry_id"] == "t1"
    assert result["subject"] == "Follow up"
    assert result["body"] == "call back"


def test_get_task_rejects_non_task_item():
    from outlook_classic_cli.client.tasks import get_task
    from outlook_classic_cli.errors import OutlookError

    non_task = FakeTaskItem("m1", "Not a task", klass=43)  # OL_CLASS_MAIL
    namespace = FakeNamespace(item_by_id={"m1": non_task})

    with pytest.raises(OutlookError):
        get_task(None, namespace, entry_id="m1")


def test_search_tasks_matches_subject_case_insensitively():
    from outlook_classic_cli.client.tasks import search_tasks

    items = [
        FakeTaskItem("t1", "Quarterly Budget Review"),
        FakeTaskItem("t2", "Pick up dry cleaning"),
    ]
    namespace = FakeNamespace(items=items)

    result = search_tasks(None, namespace, query="budget")

    assert result["count"] == 1
    assert result["items"][0]["entry_id"] == "t1"


def test_search_tasks_matches_body():
    from outlook_classic_cli.client.tasks import search_tasks

    items = [FakeTaskItem("t1", "Follow up", body="mentions project zephyr")]
    namespace = FakeNamespace(items=items)

    result = search_tasks(None, namespace, query="zephyr")

    assert result["count"] == 1


def test_search_tasks_excludes_completed_by_default():
    from outlook_classic_cli.client.tasks import search_tasks

    items = [FakeTaskItem("t1", "Budget review", complete=True)]
    namespace = FakeNamespace(items=items)

    result = search_tasks(None, namespace, query="budget")
    assert result["count"] == 0

    result_with_completed = search_tasks(None, namespace, query="budget", include_completed=True)
    assert result_with_completed["count"] == 1


def test_search_tasks_respects_limit():
    from outlook_classic_cli.client.tasks import search_tasks

    items = [FakeTaskItem(f"t{i}", "Budget review") for i in range(5)]
    namespace = FakeNamespace(items=items)

    result = search_tasks(None, namespace, query="budget", limit=2)

    assert result["count"] == 2


def test_search_tasks_skips_non_task_items():
    from outlook_classic_cli.client.tasks import search_tasks

    items = [
        FakeTaskItem("m1", "Budget review", klass=43),  # OL_CLASS_MAIL
        FakeTaskItem("t1", "Budget review"),
    ]
    namespace = FakeNamespace(items=items)

    result = search_tasks(None, namespace, query="budget")

    assert result["count"] == 1
    assert result["items"][0]["entry_id"] == "t1"


def test_list_tasks_returns_incomplete_tasks_by_default():
    from outlook_classic_cli.client.tasks import list_tasks

    items = [
        FakeTaskItem("t1", "Task one"),
        FakeTaskItem("t2", "Task two", complete=True),
        FakeTaskItem("m1", "Not a task", klass=43),
    ]
    namespace = FakeNamespace(items=items)

    result = list_tasks(None, namespace)

    assert result["count"] == 1
    assert result["items"][0]["entry_id"] == "t1"


def test_list_tasks_includes_completed_when_requested():
    from outlook_classic_cli.client.tasks import list_tasks

    items = [
        FakeTaskItem("t1", "Task one"),
        FakeTaskItem("t2", "Task two", complete=True),
    ]
    namespace = FakeNamespace(items=items)

    result = list_tasks(None, namespace, include_completed=True)

    assert result["count"] == 2


def test_list_tasks_respects_limit():
    from outlook_classic_cli.client.tasks import list_tasks

    items = [FakeTaskItem(f"t{i}", f"Task {i}") for i in range(5)]
    namespace = FakeNamespace(items=items)

    result = list_tasks(None, namespace, limit=2)

    assert result["count"] == 2


class FakeCreatedTask:
    def __init__(self):
        self.Subject = None
        self.DueDate = None
        self.Body = None
        self.Importance = None
        self.ReminderSet = None
        self.ReminderTime = None
        self.EntryID = "new-task-id"
        self.saved = False

    def Save(self):
        self.saved = True


class FakeOutlookApp:
    def __init__(self, created_task):
        self._created_task = created_task

    def CreateItem(self, _item_type):
        return self._created_task


def test_create_task_sets_fields_and_saves():
    from outlook_classic_cli.client.tasks import create_task

    created = FakeCreatedTask()
    outlook = FakeOutlookApp(created)

    result = create_task(
        outlook,
        None,
        subject="Write report",
        due_date="2026-08-01T00:00:00",
        body="details here",
        importance="high",
        reminder="2026-07-31T09:00:00",
    )

    assert created.Subject == "Write report"
    assert created.Body == "details here"
    assert created.ReminderSet is True
    assert created.saved is True
    assert result == {"status": "created", "entry_id": "new-task-id", "subject": "Write report"}


def test_create_task_minimal_fields():
    from outlook_classic_cli.client.tasks import create_task

    created = FakeCreatedTask()
    outlook = FakeOutlookApp(created)

    result = create_task(outlook, None, subject="Quick task")

    assert created.Body is None
    assert created.ReminderSet is None
    assert result["subject"] == "Quick task"


def test_complete_task_marks_and_saves():
    from outlook_classic_cli.client.tasks import complete_task

    class FakeCompletableTask:
        def __init__(self):
            self.marked = False
            self.saved = False

        def MarkComplete(self):
            self.marked = True

        def Save(self):
            self.saved = True

    task = FakeCompletableTask()
    namespace = FakeNamespace(item_by_id={"t1": task})

    result = complete_task(None, namespace, entry_id="t1")

    assert task.marked is True
    assert task.saved is True
    assert result == {"status": "completed", "entry_id": "t1"}
