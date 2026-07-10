"""Tests for outlook_cli.client.tasks — get_task/search_tasks."""

import sys

import pytest

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="client modules import pywin32"
)


class FakeTaskItem:
    def __init__(self, entry_id, subject, body="", complete=False, klass=None):
        from outlook_cli.constants import OL_CLASS_TASK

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
    from outlook_cli.client.tasks import get_task

    task = FakeTaskItem("t1", "Follow up", body="call back")
    namespace = FakeNamespace(item_by_id={"t1": task})

    result = get_task(None, namespace, entry_id="t1")

    assert result["entry_id"] == "t1"
    assert result["subject"] == "Follow up"
    assert result["body"] == "call back"


def test_get_task_rejects_non_task_item():
    from outlook_cli.client.tasks import get_task
    from outlook_cli.errors import OutlookError

    non_task = FakeTaskItem("m1", "Not a task", klass=43)  # OL_CLASS_MAIL
    namespace = FakeNamespace(item_by_id={"m1": non_task})

    with pytest.raises(OutlookError):
        get_task(None, namespace, entry_id="m1")


def test_search_tasks_matches_subject_case_insensitively():
    from outlook_cli.client.tasks import search_tasks

    items = [
        FakeTaskItem("t1", "Quarterly Budget Review"),
        FakeTaskItem("t2", "Pick up dry cleaning"),
    ]
    namespace = FakeNamespace(items=items)

    result = search_tasks(None, namespace, query="budget")

    assert result["count"] == 1
    assert result["items"][0]["entry_id"] == "t1"


def test_search_tasks_matches_body():
    from outlook_cli.client.tasks import search_tasks

    items = [FakeTaskItem("t1", "Follow up", body="mentions project zephyr")]
    namespace = FakeNamespace(items=items)

    result = search_tasks(None, namespace, query="zephyr")

    assert result["count"] == 1


def test_search_tasks_excludes_completed_by_default():
    from outlook_cli.client.tasks import search_tasks

    items = [FakeTaskItem("t1", "Budget review", complete=True)]
    namespace = FakeNamespace(items=items)

    result = search_tasks(None, namespace, query="budget")
    assert result["count"] == 0

    result_with_completed = search_tasks(None, namespace, query="budget", include_completed=True)
    assert result_with_completed["count"] == 1


def test_search_tasks_respects_limit():
    from outlook_cli.client.tasks import search_tasks

    items = [FakeTaskItem(f"t{i}", "Budget review") for i in range(5)]
    namespace = FakeNamespace(items=items)

    result = search_tasks(None, namespace, query="budget", limit=2)

    assert result["count"] == 2
