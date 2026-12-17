"""Live coverage for outlook_classic_cli.client.contacts.

The client only exposes list/search/get/resolve (no create), so the test
contact is created directly via COM in ``contacts_test_folder`` rather than
through ``ol`` itself.
"""

from __future__ import annotations

import uuid

import pytest

from outlook_classic_cli.client.contacts import (
    get_contact,
    list_contacts,
    resolve_name,
    search_contacts,
)
from outlook_classic_cli.constants import OL_CONTACT_ITEM

pytestmark = pytest.mark.live


@pytest.fixture
def live_contact(outlook_conn, contacts_test_folder, test_marker):
    outlook, namespace = outlook_conn
    unique = uuid.uuid4().hex[:8]
    contact = contacts_test_folder.Items.Add(OL_CONTACT_ITEM)
    contact.FullName = f"{test_marker} Zzyzx Testperson {unique}"
    contact.Email1Address = f"zzyzx.{unique}@example.invalid"
    contact.CompanyName = "Outlook CLI Test Co"
    contact.Save()
    entry_id = contact.EntryID
    yield entry_id, contact.FullName, contact.Email1Address
    contact.Delete()


def test_list_contacts_finds_it_with_folder_path(outlook_conn, contacts_test_folder, live_contact):
    outlook, namespace = outlook_conn
    entry_id, full_name, _email = live_contact

    result = list_contacts(outlook, namespace, limit=500)
    matches = [row for row in result["items"] if row["entry_id"] == entry_id]

    assert len(matches) == 1
    assert matches[0]["full_name"] == full_name
    assert contacts_test_folder.Name in matches[0]["folder"]


def test_search_contacts_by_name_excluding_directory(outlook_conn, live_contact):
    outlook, namespace = outlook_conn
    entry_id, full_name, _email = live_contact

    result = search_contacts(outlook, namespace, query=full_name, include_directory=False)

    assert result["searched_directory"] is False
    assert entry_id in {row["entry_id"] for row in result["items"]}


def test_get_contact_returns_full_detail(outlook_conn, live_contact):
    outlook, namespace = outlook_conn
    entry_id, full_name, email = live_contact

    result = get_contact(outlook, namespace, entry_id=entry_id)

    assert result["full_name"] == full_name
    assert result["email"] == email
    assert result["company"] == "Outlook CLI Test Co"


def test_resolve_name_no_unique_match_for_garbage_input(outlook_conn):
    outlook, namespace = outlook_conn
    result = resolve_name(outlook, namespace, name=f"zzz-no-such-person-{uuid.uuid4().hex}")

    assert result["resolved"] is False
