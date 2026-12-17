"""Tests for outlook_classic_cli.client.account — list_mailboxes/open_shared_mailbox."""

import sys

import pytest

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="client modules import pywin32"
)


class FakeStore:
    def __init__(self, display_name, store_id):
        self.DisplayName = display_name
        self.StoreID = store_id


class FakeRecipient:
    def __init__(self, resolved):
        self.Resolved = resolved

    def Resolve(self):
        pass


class FakeSharedFolder:
    def __init__(self, name, store):
        self.Name = name
        self.Store = store


class FakeNamespace:
    def __init__(self, stores, default_store, recipient=None, shared_folder=None, shared_error=None):
        self.Stores = stores
        self.DefaultStore = default_store
        self._recipient = recipient
        self._shared_folder = shared_folder
        self._shared_error = shared_error

    def CreateRecipient(self, _email):
        return self._recipient

    def GetSharedDefaultFolder(self, _recipient, _folder_id):
        if self._shared_error:
            raise self._shared_error
        return self._shared_folder


def test_list_mailboxes_flags_default_store():
    from outlook_classic_cli.client.account import list_mailboxes

    default_store = FakeStore("My Mailbox", "default-id")
    shared_store = FakeStore("Shared Mailbox", "shared-id")
    namespace = FakeNamespace(stores=[default_store, shared_store], default_store=default_store)

    result = list_mailboxes(None, namespace)

    assert result["count"] == 2
    by_name = {item["display_name"]: item for item in result["items"]}
    assert by_name["My Mailbox"]["is_default"] is True
    assert by_name["Shared Mailbox"]["is_default"] is False


def test_open_shared_mailbox_raises_when_unresolvable():
    from outlook_classic_cli.client.account import open_shared_mailbox
    from outlook_classic_cli.errors import OutlookError

    default_store = FakeStore("My Mailbox", "default-id")
    namespace = FakeNamespace(
        stores=[default_store], default_store=default_store, recipient=FakeRecipient(resolved=False)
    )

    with pytest.raises(OutlookError):
        open_shared_mailbox(None, namespace, email="nobody@example.com")


def test_open_shared_mailbox_wraps_permission_error():
    from outlook_classic_cli.client.account import open_shared_mailbox
    from outlook_classic_cli.errors import OutlookError

    default_store = FakeStore("My Mailbox", "default-id")
    namespace = FakeNamespace(
        stores=[default_store],
        default_store=default_store,
        recipient=FakeRecipient(resolved=True),
        shared_error=RuntimeError("no permission"),
    )

    with pytest.raises(OutlookError):
        open_shared_mailbox(None, namespace, email="shared@example.com")


class FakePropertyAccessor:
    def __init__(self, value=False, set_error=None):
        self.value = value
        self._set_error = set_error

    def GetProperty(self, _proptag):
        return self.value

    def SetProperty(self, _proptag, value):
        if self._set_error:
            raise self._set_error
        self.value = value


class FakeOooStore:
    def __init__(self, accessor):
        self.PropertyAccessor = accessor


class FakeOooNamespace:
    def __init__(self, accessor):
        self.DefaultStore = FakeOooStore(accessor)


def test_set_out_of_office_rereads_state_after_writing():
    from outlook_classic_cli.client.account import set_out_of_office

    accessor = FakePropertyAccessor(value=False)
    namespace = FakeOooNamespace(accessor)

    result = set_out_of_office(None, namespace, enabled=True)

    assert accessor.value is True
    assert result == {"out_of_office": True, "status": "on"}


def test_set_out_of_office_wraps_write_failure():
    from outlook_classic_cli.client.account import set_out_of_office
    from outlook_classic_cli.errors import OutlookError

    accessor = FakePropertyAccessor(set_error=RuntimeError("not supported on this store"))
    namespace = FakeOooNamespace(accessor)

    with pytest.raises(OutlookError):
        set_out_of_office(None, namespace, enabled=True)


def test_open_shared_mailbox_returns_summary_on_success():
    from outlook_classic_cli.client.account import open_shared_mailbox

    default_store = FakeStore("My Mailbox", "default-id")
    shared_store = FakeStore("Shared Mailbox", "shared-id")
    shared_inbox = FakeSharedFolder("Inbox", shared_store)
    namespace = FakeNamespace(
        stores=[default_store],
        default_store=default_store,
        recipient=FakeRecipient(resolved=True),
        shared_folder=shared_inbox,
    )

    result = open_shared_mailbox(None, namespace, email="shared@example.com")

    assert result == {
        "status": "opened",
        "email": "shared@example.com",
        "display_name": "Shared Mailbox",
        "inbox_path": "Shared Mailbox/Inbox",
    }
