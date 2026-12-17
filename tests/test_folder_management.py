"""Tests for outlook_classic_cli.client.folders — rename/move/delete/empty."""

import sys

import pytest

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="client modules import pywin32"
)


class FakeItem:
    def __init__(self, name):
        self.name = name
        self.deleted = False

    def Delete(self):
        self.deleted = True


class FakeItems(list):
    @property
    def Count(self):
        return len(self)

    def Item(self, i):
        return self[i - 1]


class FakeFolder:
    def __init__(self, name, entry_id, parent=None, items=None, subfolders=None):
        self.Name = name
        self.EntryID = entry_id
        self.Parent = parent
        self.Items = FakeItems(items or [])
        self.Folders = subfolders if subfolders is not None else []
        self.deleted = False

    def Delete(self):
        self.deleted = True

    def MoveTo(self, destination):
        self.Parent = destination
        return self


def _make_namespace():
    """Build a namespace with a real default-folder set plus one custom
    subfolder ("Custom") and an "Archive" folder under the mailbox root,
    matching the shape ``resolve_folder`` expects.
    """
    from outlook_classic_cli.constants import DEFAULT_FOLDER_MAP

    store_root = FakeFolder("Mailbox", "root-id")
    inbox = FakeFolder("Inbox", "inbox-id", parent=store_root)
    custom = FakeFolder("Custom", "custom-id", parent=store_root, items=[FakeItem("a"), FakeItem("b")])
    archive = FakeFolder("Archive", "archive-id", parent=store_root)
    store_root.Folders = [inbox, custom, archive]

    default_folders = {}
    for folder_id in set(DEFAULT_FOLDER_MAP.values()):
        # Every default folder maps to a distinct fake folder, except
        # Inbox which must be the real ``inbox`` object above so the
        # path-walk fallback (``GetDefaultFolder(INBOX).Parent``) works.
        from outlook_classic_cli.constants import OL_FOLDER_INBOX

        if folder_id == OL_FOLDER_INBOX:
            default_folders[folder_id] = inbox
        else:
            default_folders[folder_id] = FakeFolder(f"default-{folder_id}", f"default-{folder_id}-id")

    by_entry_id = {f.EntryID: f for f in [store_root, inbox, custom, archive, *default_folders.values()]}

    class FakeNamespace:
        Stores = []

        def GetDefaultFolder(self, folder_id):
            return default_folders[folder_id]

        def GetFolderFromID(self, entry_id):
            return by_entry_id[entry_id]

    return FakeNamespace(), custom, archive, inbox


def test_is_default_folder_true_for_inbox():
    from outlook_classic_cli.client.folders import _is_default_folder

    namespace, _custom, _archive, inbox = _make_namespace()

    assert _is_default_folder(namespace, inbox) is True


def test_is_default_folder_false_for_custom_folder():
    from outlook_classic_cli.client.folders import _is_default_folder

    namespace, custom, _archive, _inbox = _make_namespace()

    assert _is_default_folder(namespace, custom) is False


def test_rename_folder_refuses_default_folder():
    from outlook_classic_cli.client.folders import rename_folder
    from outlook_classic_cli.errors import OutlookError

    namespace, _custom, _archive, _inbox = _make_namespace()

    with pytest.raises(OutlookError):
        rename_folder(None, namespace, folder="inbox", new_name="Nope")


def test_rename_folder_renames_custom_folder():
    from outlook_classic_cli.client.folders import rename_folder

    namespace, custom, _archive, _inbox = _make_namespace()

    result = rename_folder(None, namespace, folder="Custom", new_name="Renamed")

    assert custom.Name == "Renamed"
    assert result == {
        "status": "renamed",
        "entry_id": "custom-id",
        "name": "Renamed",
        "path": "Mailbox/Renamed",
    }


def test_move_folder_refuses_default_folder():
    from outlook_classic_cli.client.folders import move_folder
    from outlook_classic_cli.errors import OutlookError

    namespace, _custom, _archive, _inbox = _make_namespace()

    with pytest.raises(OutlookError):
        move_folder(None, namespace, folder="inbox", target_parent="Archive")


def test_move_folder_moves_custom_folder():
    from outlook_classic_cli.client.folders import move_folder

    namespace, custom, archive, _inbox = _make_namespace()

    result = move_folder(None, namespace, folder="Custom", target_parent="Archive")

    assert custom.Parent is archive
    assert result["status"] == "moved"
    assert result["path"] == "Archive/Custom"


def test_delete_folder_refuses_default_folder():
    from outlook_classic_cli.client.folders import delete_folder
    from outlook_classic_cli.errors import OutlookError

    namespace, _custom, _archive, _inbox = _make_namespace()

    with pytest.raises(OutlookError):
        delete_folder(None, namespace, folder="inbox")


def test_delete_folder_deletes_custom_folder():
    from outlook_classic_cli.client.folders import delete_folder

    namespace, custom, _archive, _inbox = _make_namespace()

    result = delete_folder(None, namespace, folder="Custom")

    assert custom.deleted is True
    assert result == {"status": "deleted", "name": "Custom", "path": "Mailbox/Custom"}


def test_empty_folder_deletes_every_item():
    from outlook_classic_cli.client.folders import empty_folder

    namespace, custom, _archive, _inbox = _make_namespace()

    result = empty_folder(None, namespace, folder="Custom")

    assert all(item.deleted for item in custom.Items)
    assert result == {"status": "emptied", "path": "Custom", "deleted_count": 2}


def test_empty_folder_on_empty_folder_returns_zero():
    from outlook_classic_cli.client.folders import empty_folder

    namespace, _custom, archive, _inbox = _make_namespace()

    result = empty_folder(None, namespace, folder="Archive")

    assert result == {"status": "emptied", "path": "Archive", "deleted_count": 0}


def test_resolve_folder_defaults_to_inbox_when_none():
    from outlook_classic_cli.client.folders import resolve_folder

    namespace, _custom, _archive, inbox = _make_namespace()

    assert resolve_folder(namespace, None) is inbox


def test_resolve_folder_defaults_to_inbox_when_empty_string():
    from outlook_classic_cli.client.folders import resolve_folder

    namespace, _custom, _archive, inbox = _make_namespace()

    assert resolve_folder(namespace, "") is inbox


def test_resolve_folder_well_known_name():
    from outlook_classic_cli.client.folders import resolve_folder

    namespace, _custom, _archive, inbox = _make_namespace()

    assert resolve_folder(namespace, "Inbox") is inbox


def test_resolve_folder_path_under_mailbox_root():
    from outlook_classic_cli.client.folders import resolve_folder

    namespace, custom, _archive, _inbox = _make_namespace()

    assert resolve_folder(namespace, "Custom") is custom


def test_resolve_folder_path_with_store_prefix():
    from outlook_classic_cli.client.folders import resolve_folder

    namespace, custom, _archive, _inbox = _make_namespace()

    class FakeStore:
        DisplayName = "Mailbox"

        def GetRootFolder(self):
            return namespace.GetFolderFromID("root-id")

    namespace.Stores = [FakeStore()]

    assert resolve_folder(namespace, "Mailbox/Custom") is custom


def test_resolve_folder_raises_when_segment_missing():
    from outlook_classic_cli.client.folders import resolve_folder
    from outlook_classic_cli.errors import OutlookError

    namespace, _custom, _archive, _inbox = _make_namespace()

    with pytest.raises(OutlookError):
        resolve_folder(namespace, "NoSuchFolder")


def test_resolve_folder_raises_for_only_separators():
    from outlook_classic_cli.client.folders import resolve_folder
    from outlook_classic_cli.errors import OutlookError

    namespace, _custom, _archive, _inbox = _make_namespace()

    with pytest.raises(OutlookError):
        resolve_folder(namespace, "///")


def test_get_item_by_id_returns_item():
    from outlook_classic_cli.client.folders import get_item_by_id

    class FakeNamespace:
        def GetItemFromID(self, entry_id, store_id=None):
            return {"entry_id": entry_id, "store_id": store_id}

    assert get_item_by_id(FakeNamespace(), "abc") == {"entry_id": "abc", "store_id": None}


def test_get_item_by_id_passes_store_id():
    from outlook_classic_cli.client.folders import get_item_by_id

    class FakeNamespace:
        def GetItemFromID(self, entry_id, store_id=None):
            return {"entry_id": entry_id, "store_id": store_id}

    result = get_item_by_id(FakeNamespace(), "abc", store_id="store-1")
    assert result == {"entry_id": "abc", "store_id": "store-1"}


def test_get_item_by_id_wraps_not_found_error():
    import pythoncom

    from outlook_classic_cli.client.folders import get_item_by_id
    from outlook_classic_cli.errors import OutlookError

    class FakeNamespace:
        def GetItemFromID(self, entry_id, store_id=None):
            raise pythoncom.com_error(0x80040154, "not found", None, None)

    with pytest.raises(OutlookError):
        get_item_by_id(FakeNamespace(), "missing-id")


def test_get_item_by_id_reraises_disconnect_error():
    import pythoncom

    from outlook_classic_cli.client.folders import get_item_by_id

    class FakeNamespace:
        def GetItemFromID(self, entry_id, store_id=None):
            raise pythoncom.com_error(0x80010108, "disconnected", None, None)

    with pytest.raises(pythoncom.com_error):
        get_item_by_id(FakeNamespace(), "some-id")


def test_list_folders_walks_from_default_root_when_no_root_given():
    from outlook_classic_cli.client.folders import list_folders

    namespace, custom, archive, inbox = _make_namespace()

    result = list_folders(None, namespace)

    names = {entry["name"] for entry in result}
    assert {"Mailbox", "Inbox", "Custom", "Archive"} <= names
    mailbox_entry = next(e for e in result if e["name"] == "Mailbox")
    assert mailbox_entry["path"] == "Mailbox"
    custom_entry = next(e for e in result if e["name"] == "Custom")
    assert custom_entry["path"] == "Mailbox/Custom"
    assert custom_entry["item_count"] == 2


def test_list_folders_respects_root_and_max_depth():
    from outlook_classic_cli.client.folders import list_folders

    namespace, custom, archive, inbox = _make_namespace()

    result = list_folders(None, namespace, root="Custom", max_depth=0)

    assert len(result) == 1
    assert result[0]["name"] == "Custom"
    assert result[0]["path"] == "Custom"


def test_list_folders_handles_missing_items_collection():
    from outlook_classic_cli.client.folders import list_folders

    class BareFolder:
        Name = "Bare"
        Folders = []
        # No Items attribute at all -> _safe_get returns default None.

    class FakeInbox:
        Parent = BareFolder()

    class FakeNamespace:
        def GetDefaultFolder(self, folder_id):
            return FakeInbox()

    result = list_folders(None, FakeNamespace())

    assert result == [
        {
            "name": "Bare",
            "path": "Bare",
            "item_count": 0,
            "unread_count": 0,
            "default_item_type": -1,
        }
    ]


def test_is_default_folder_false_when_entry_id_missing():
    from outlook_classic_cli.client.folders import _is_default_folder

    namespace, _custom, _archive, _inbox = _make_namespace()

    class NoIdFolder:
        EntryID = ""

    assert _is_default_folder(namespace, NoIdFolder()) is False


def test_is_default_folder_skips_folders_that_raise_on_lookup():
    from outlook_classic_cli.client.folders import _is_default_folder

    class ExplodingNamespace:
        def GetDefaultFolder(self, folder_id):
            raise RuntimeError("no such default folder on this store")

    class TargetFolder:
        EntryID = "target-id"

    assert _is_default_folder(ExplodingNamespace(), TargetFolder()) is False


def test_create_folder_adds_subfolder_under_resolved_parent():
    from outlook_classic_cli.client.folders import create_folder

    namespace, custom, _archive, _inbox = _make_namespace()

    class FakeNewFolder:
        Name = "Sub"
        EntryID = "sub-id"

    class FakeFoldersCollection(list):
        def Add(self, name):
            return FakeNewFolder()

    custom.Folders = FakeFoldersCollection()

    result = create_folder(None, namespace, parent="Custom", name="Sub")

    assert result == {"name": "Sub", "path": "Custom/Sub", "entry_id": "sub-id"}
