"""Tests for outlook_classic_cli.client.contacts — list/search/get/resolve."""

import sys

import pytest

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="client modules import pywin32"
)


class FakeContact:
    def __init__(
        self,
        entry_id,
        full_name,
        email=None,
        company=None,
        job_title=None,
        mobile=None,
        klass=None,
        business_phone=None,
        home_phone=None,
        address=None,
        notes="",
    ):
        from outlook_classic_cli.constants import OL_CLASS_CONTACT

        self.EntryID = entry_id
        self.FullName = full_name
        self.Email1Address = email
        self.CompanyName = company
        self.JobTitle = job_title
        self.MobileTelephoneNumber = mobile
        self.Class = OL_CLASS_CONTACT if klass is None else klass
        self.BusinessTelephoneNumber = business_phone
        self.HomeTelephoneNumber = home_phone
        self.BusinessAddress = address
        self.Body = notes


class FakeItems(list):
    def __init__(self, items=None, sort_error=None):
        super().__init__(items or [])
        self._sort_error = sort_error

    def Sort(self, *_args, **_kwargs):
        if self._sort_error:
            raise self._sort_error


class FakeFolder:
    def __init__(self, name, items=None, subfolders=None, default_item_type=None, folders_error=None):
        self.Name = name
        self.Items = FakeItems(items)
        self._subfolders = subfolders or []
        self.DefaultItemType = default_item_type
        self._folders_error = folders_error

    @property
    def Folders(self):
        if self._folders_error:
            raise self._folders_error
        return self._subfolders


class FakeStore:
    def __init__(self, display_name, root_folder=None, root_error=None):
        self.DisplayName = display_name
        self._root = root_folder
        self._root_error = root_error

    def GetRootFolder(self):
        if self._root_error:
            raise self._root_error
        return self._root


class FakeExchangeUser:
    def __init__(self, primary_smtp=None, company=None, job_title=None, mobile=None):
        self.PrimarySmtpAddress = primary_smtp
        self.CompanyName = company
        self.JobTitle = job_title
        self.MobileTelephoneNumber = mobile


class FakeAddressEntry:
    def __init__(self, name, address=None, exu=None, exu_error=None):
        self.Name = name
        self.Address = address
        self._exu = exu
        self._exu_error = exu_error

    def GetExchangeUser(self):
        if self._exu_error:
            raise self._exu_error
        return self._exu


class FakeGAL:
    def __init__(self, entries):
        self.AddressEntries = entries


class FakeRecipient:
    def __init__(self, resolved, address_entry=None):
        self.Resolved = resolved
        self.AddressEntry = address_entry

    def Resolve(self):
        pass


class FakeNamespace:
    def __init__(self, stores=None, item_by_id=None, gal=None, gal_error=None, recipient=None):
        self.Stores = stores or []
        self._item_by_id = item_by_id or {}
        self._gal = gal
        self._gal_error = gal_error
        self._recipient = recipient

    def GetItemFromID(self, entry_id):
        return self._item_by_id[entry_id]

    def GetGlobalAddressList(self):
        if self._gal_error:
            raise self._gal_error
        return self._gal

    def CreateRecipient(self, _name):
        return self._recipient


# ---------------------------------------------------------------------------
# list_contacts / _contact_folders
# ---------------------------------------------------------------------------


def test_list_contacts_walks_nested_contact_folders():
    from outlook_classic_cli.client.contacts import list_contacts
    from outlook_classic_cli.constants import OL_CONTACT_ITEM

    contacts_folder = FakeFolder(
        "Contacts",
        items=[FakeContact("c1", "Alice Smith", email="alice@example.com")],
        default_item_type=OL_CONTACT_ITEM,
    )
    inbox_like = FakeFolder("Other", default_item_type=0, subfolders=[contacts_folder])
    root = FakeFolder("Root", default_item_type=None, subfolders=[inbox_like])
    store = FakeStore("My Mailbox", root_folder=root)
    namespace = FakeNamespace(stores=[store])

    result = list_contacts(None, namespace)

    assert result["count"] == 1
    assert result["items"][0]["full_name"] == "Alice Smith"
    assert result["items"][0]["folder"] == "My Mailbox/Other/Contacts"
    assert result["has_more"] is False


def test_list_contacts_skips_store_when_root_folder_errors():
    from outlook_classic_cli.client.contacts import list_contacts

    bad_store = FakeStore("Broken", root_error=RuntimeError("no access"))
    good_folder = FakeFolder("Contacts", items=[FakeContact("c1", "Bob")], default_item_type=2)
    good_store = FakeStore("Good", root_folder=good_folder)
    namespace = FakeNamespace(stores=[bad_store, good_store])

    result = list_contacts(None, namespace)

    assert result["count"] == 1
    assert result["items"][0]["full_name"] == "Bob"


def test_list_contacts_stops_walk_when_folders_property_errors():
    from outlook_classic_cli.client.contacts import list_contacts

    root = FakeFolder("Root", folders_error=RuntimeError("denied"))
    store = FakeStore("My Mailbox", root_folder=root)
    namespace = FakeNamespace(stores=[store])

    result = list_contacts(None, namespace)

    assert result["count"] == 0


def test_list_contacts_ignores_sort_failure_and_non_contact_items():
    from outlook_classic_cli.client.contacts import list_contacts
    from outlook_classic_cli.constants import OL_CLASS_MAIL, OL_CONTACT_ITEM

    mail_item = FakeContact("m1", "Not a contact", klass=OL_CLASS_MAIL)
    contact = FakeContact("c1", "Carol")
    folder = FakeFolder(
        "Contacts",
        items=[mail_item, contact],
        default_item_type=OL_CONTACT_ITEM,
    )
    folder.Items._sort_error = RuntimeError("cannot sort")
    store = FakeStore("My Mailbox", root_folder=folder)
    namespace = FakeNamespace(stores=[store])

    result = list_contacts(None, namespace)

    assert result["count"] == 1
    assert result["items"][0]["full_name"] == "Carol"


def test_list_contacts_respects_offset_and_limit_has_more():
    from outlook_classic_cli.client.contacts import list_contacts
    from outlook_classic_cli.constants import OL_CONTACT_ITEM

    contacts = [FakeContact(f"c{i}", f"Person {i}") for i in range(5)]
    folder = FakeFolder("Contacts", items=contacts, default_item_type=OL_CONTACT_ITEM)
    store = FakeStore("My Mailbox", root_folder=folder)
    namespace = FakeNamespace(stores=[store])

    result = list_contacts(None, namespace, limit=2, offset=1)

    assert result["count"] == 2
    assert result["offset"] == 1
    assert result["has_more"] is True
    assert result["items"][0]["full_name"] == "Person 1"


def test_list_contacts_depth_limit_stops_recursion():
    from outlook_classic_cli.client.contacts import list_contacts
    from outlook_classic_cli.constants import OL_CONTACT_ITEM

    deep_contacts = FakeFolder("TooDeep", items=[FakeContact("c1", "Deep")], default_item_type=OL_CONTACT_ITEM)
    lvl3 = FakeFolder("L3", subfolders=[deep_contacts])
    lvl2 = FakeFolder("L2", subfolders=[lvl3])
    lvl1 = FakeFolder("L1", subfolders=[lvl2])
    root = FakeFolder("Root", subfolders=[lvl1])
    store = FakeStore("My Mailbox", root_folder=root)
    namespace = FakeNamespace(stores=[store])

    result = list_contacts(None, namespace)

    assert result["count"] == 0


# ---------------------------------------------------------------------------
# search_contacts / _search_directory
# ---------------------------------------------------------------------------


def test_search_contacts_matches_local_folder_contacts():
    from outlook_classic_cli.client.contacts import search_contacts
    from outlook_classic_cli.constants import OL_CONTACT_ITEM

    contact = FakeContact("c1", "Alice Smith", email="alice@example.com", company="Acme")
    folder = FakeFolder("Contacts", items=[contact], default_item_type=OL_CONTACT_ITEM)
    store = FakeStore("My Mailbox", root_folder=folder)
    namespace = FakeNamespace(stores=[store], gal_error=RuntimeError("no directory"))

    result = search_contacts(None, namespace, query="alice acme", include_directory=False)

    assert result["count"] == 1
    assert result["items"][0]["source"] == "contacts"
    assert result["searched_directory"] is False


def test_search_contacts_includes_directory_and_dedupes_by_email():
    from outlook_classic_cli.client.contacts import search_contacts
    from outlook_classic_cli.constants import OL_CONTACT_ITEM

    contact = FakeContact("c1", "Alice Smith", email="alice@example.com")
    folder = FakeFolder("Contacts", items=[contact], default_item_type=OL_CONTACT_ITEM)
    store = FakeStore("My Mailbox", root_folder=folder)

    dup_entry = FakeAddressEntry(
        "Alice Smith", exu=FakeExchangeUser(primary_smtp="alice@example.com")
    )
    new_entry = FakeAddressEntry(
        "Alice Jones", exu=FakeExchangeUser(primary_smtp="ajones@example.com")
    )
    gal = FakeGAL([dup_entry, new_entry])
    namespace = FakeNamespace(stores=[store], gal=gal)

    result = search_contacts(None, namespace, query="alice")

    assert result["searched_directory"] is True
    emails = {item.get("email") for item in result["items"]}
    assert "ajones@example.com" in emails
    assert result["count"] == 2


def test_search_contacts_skips_directory_when_limit_already_reached():
    from outlook_classic_cli.client.contacts import search_contacts
    from outlook_classic_cli.constants import OL_CONTACT_ITEM

    contact = FakeContact("c1", "Alice Smith", email="alice@example.com")
    folder = FakeFolder("Contacts", items=[contact], default_item_type=OL_CONTACT_ITEM)
    store = FakeStore("My Mailbox", root_folder=folder)
    namespace = FakeNamespace(stores=[store], gal=FakeGAL([]))

    result = search_contacts(None, namespace, query="alice", limit=1)

    assert result["count"] == 1
    assert result["searched_directory"] is False


def test_search_directory_returns_empty_when_gal_unavailable():
    from outlook_classic_cli.client.contacts import search_contacts

    namespace = FakeNamespace(stores=[], gal_error=RuntimeError("no exchange account"))

    result = search_contacts(None, namespace, query="nobody")

    assert result["count"] == 0
    assert result["searched_directory"] is True


def test_search_directory_handles_entry_without_exchange_user():
    from outlook_classic_cli.client.contacts import search_contacts

    entry = FakeAddressEntry("Bob Public", exu_error=RuntimeError("not an exchange entry"))
    namespace = FakeNamespace(stores=[], gal=FakeGAL([entry]))

    result = search_contacts(None, namespace, query="bob")

    assert result["count"] == 1
    assert result["items"][0]["email"] is None
    assert result["items"][0]["source"] == "directory"


# ---------------------------------------------------------------------------
# get_contact
# ---------------------------------------------------------------------------


def test_get_contact_returns_full_detail():
    from outlook_classic_cli.client.contacts import get_contact

    contact = FakeContact(
        "c1",
        "Alice Smith",
        email="alice@example.com",
        business_phone="555-1000",
        home_phone="555-2000",
        address="1 Main St",
        notes="met at conference",
    )
    namespace = FakeNamespace(item_by_id={"c1": contact})

    result = get_contact(None, namespace, entry_id="c1")

    assert result["full_name"] == "Alice Smith"
    assert result["business_phone"] == "555-1000"
    assert result["home_phone"] == "555-2000"
    assert result["address"] == "1 Main St"
    assert result["notes"] == "met at conference"


# ---------------------------------------------------------------------------
# resolve_name
# ---------------------------------------------------------------------------


def test_resolve_name_returns_unresolved_note():
    from outlook_classic_cli.client.contacts import resolve_name

    namespace = FakeNamespace(recipient=FakeRecipient(resolved=False))

    result = resolve_name(None, namespace, name="ambiguous")

    assert result["resolved"] is False
    assert result["query"] == "ambiguous"
    assert "note" in result


def test_resolve_name_resolved_with_exchange_user_smtp():
    from outlook_classic_cli.client.contacts import resolve_name

    entry = FakeAddressEntry(
        "Alice Smith", address="alice-legacy", exu=FakeExchangeUser(primary_smtp="alice@example.com")
    )
    namespace = FakeNamespace(recipient=FakeRecipient(resolved=True, address_entry=entry))

    result = resolve_name(None, namespace, name="Alice")

    assert result == {
        "resolved": True,
        "query": "Alice",
        "display_name": "Alice Smith",
        "smtp_address": "alice@example.com",
    }


def test_resolve_name_resolved_without_exchange_user_falls_back_to_address():
    from outlook_classic_cli.client.contacts import resolve_name

    entry = FakeAddressEntry("External Contact", address="ext@example.com", exu_error=RuntimeError("not exchange"))
    namespace = FakeNamespace(recipient=FakeRecipient(resolved=True, address_entry=entry))

    result = resolve_name(None, namespace, name="External")

    assert result["resolved"] is True
    assert result["smtp_address"] == "ext@example.com"
