"""Fixtures for live-Outlook integration tests.

Every test module in this package exercises real COM calls against
whatever classic Outlook profile is signed in on this machine, and is
marked ``live`` (skipped unless run with ``--run-live``; see
``tests/conftest.py``).

Isolation strategy:
  * Mail gets a dedicated ``CLI-Test-<id>`` subfolder under Inbox, created
    at session start and deleted (cascading) at session end. Nothing here
    touches the real Inbox/Sent/Drafts.
  * Contacts gets a dedicated ``CLI-Test-<id>`` subfolder under the
    default Contacts folder, same lifecycle.
  * Calendar, Tasks, and Rules have no folder-scoping in the underlying
    Outlook object model (``list_events``/``list_tasks`` always read the
    default folder; rules live on the default store), so those tests tag
    every item they create with ``TEST_MARKER`` and delete it in a
    ``finally`` block. The session-scoped ``_cleanup_tagged_items`` fixture
    below is a safety net that sweeps for anything tagged with the marker
    a failed test left behind.
"""

from __future__ import annotations

import uuid
from typing import Any, Iterator, NamedTuple

import pytest

TEST_MARKER = f"[ol-test-{uuid.uuid4().hex[:8]}]"


class TestFolder(NamedTuple):
    folder: Any
    path: str


@pytest.fixture(scope="session")
def test_marker() -> str:
    return TEST_MARKER


@pytest.fixture(scope="session")
def outlook_conn() -> Iterator[tuple[Any, Any]]:
    from outlook_classic_cli.connection import OutlookConnection

    conn = OutlookConnection()
    outlook, namespace = conn.__enter__()
    try:
        yield outlook, namespace
    finally:
        conn.__exit__(None, None, None)


@pytest.fixture(scope="session")
def mail_test_folder(outlook_conn: tuple[Any, Any]) -> Iterator[TestFolder]:
    from outlook_classic_cli.client.folders import create_folder

    outlook, namespace = outlook_conn
    name = f"CLI-Test-{uuid.uuid4().hex[:8]}"
    info = create_folder(outlook, namespace, parent="inbox", name=name)
    folder = namespace.GetFolderFromID(info["entry_id"])
    try:
        yield TestFolder(folder=folder, path=f"Inbox/{name}")
    finally:
        folder.Delete()


@pytest.fixture(scope="session")
def contacts_test_folder(outlook_conn: tuple[Any, Any]) -> Iterator[Any]:
    from outlook_classic_cli.constants import OL_FOLDER_CONTACTS

    outlook, namespace = outlook_conn
    parent = namespace.GetDefaultFolder(OL_FOLDER_CONTACTS)
    # Folders.Add's Type param is an OlDefaultFolders value (what kind of
    # folder to create), not an OlItemType value (what kind of item to
    # create) — confirmed empirically after passing OL_CONTACT_ITEM (2)
    # raised "The parameter is incorrect."
    folder = parent.Folders.Add(f"CLI-Test-{uuid.uuid4().hex[:8]}", OL_FOLDER_CONTACTS)
    try:
        yield folder
    finally:
        folder.Delete()


@pytest.fixture(scope="session", autouse=True)
def _cleanup_tagged_items(outlook_conn: tuple[Any, Any]) -> Iterator[None]:
    """Safety net for calendar/task/rule items a crashed test left behind.

    Per-test fixtures already clean up in ``finally`` blocks; this only
    matters if a test process is killed mid-test rather than failing
    normally.
    """
    yield
    outlook, namespace = outlook_conn
    from outlook_classic_cli.constants import (
        OL_FOLDER_CALENDAR,
        OL_FOLDER_DELETED,
        OL_FOLDER_TASKS,
    )

    for folder_id in (OL_FOLDER_CALENDAR, OL_FOLDER_TASKS, OL_FOLDER_DELETED):
        folder = namespace.GetDefaultFolder(folder_id)
        stray = [
            item
            for item in folder.Items
            if TEST_MARKER in (getattr(item, "Subject", "") or "")
        ]
        for item in stray:
            item.Delete()

    rules = namespace.DefaultStore.GetRules()
    for i in range(rules.Count, 0, -1):
        if TEST_MARKER in rules.Item(i).Name:
            rules.Remove(i)
    rules.Save()
