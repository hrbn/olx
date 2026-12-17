"""Live coverage for outlook_classic_cli.client.tasks.

``list_tasks``/``create_task`` have no folder-scoping — they always hit the
default Tasks folder — so every task created here is tagged with
``test_marker`` in its subject and deleted in a ``finally`` block.
"""

from __future__ import annotations

import pytest

from outlook_classic_cli.client.folders import get_item_by_id
from outlook_classic_cli.client.tasks import complete_task, create_task, get_task, list_tasks, search_tasks

pytestmark = pytest.mark.live


@pytest.fixture
def live_task(outlook_conn, test_marker):
    outlook, namespace = outlook_conn
    result = create_task(outlook, namespace, subject=f"{test_marker} live test task")
    yield result["entry_id"]
    try:
        get_item_by_id(namespace, result["entry_id"]).Delete()
    except Exception:
        pass  # already deleted / completed-and-purged by the test


def test_create_task_appears_in_list_tasks(outlook_conn, live_task):
    outlook, namespace = outlook_conn

    result = list_tasks(outlook, namespace, limit=500)
    matches = [row for row in result["items"] if row["entry_id"] == live_task]

    assert len(matches) == 1
    assert matches[0]["complete"] is False


def test_complete_task_marks_it_done(outlook_conn, live_task):
    outlook, namespace = outlook_conn

    result = complete_task(outlook, namespace, entry_id=live_task)
    assert result["status"] == "completed"

    all_tasks = list_tasks(outlook, namespace, limit=500, include_completed=True)
    matches = [row for row in all_tasks["items"] if row["entry_id"] == live_task]
    assert len(matches) == 1
    assert matches[0]["complete"] is True

    active_only = list_tasks(outlook, namespace, limit=500, include_completed=False)
    assert live_task not in {row["entry_id"] for row in active_only["items"]}


def test_get_task_returns_full_detail(outlook_conn, live_task):
    outlook, namespace = outlook_conn

    result = get_task(outlook, namespace, entry_id=live_task)

    assert result["entry_id"] == live_task
    assert "body" in result


def test_search_tasks_finds_by_subject(outlook_conn, live_task, test_marker):
    outlook, namespace = outlook_conn

    result = search_tasks(outlook, namespace, query=test_marker, limit=500)
    matches = [row for row in result["items"] if row["entry_id"] == live_task]

    assert len(matches) == 1
