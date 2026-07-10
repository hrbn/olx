"""Tests for outlook_cli.client.folders — rename/move/delete/empty."""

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
    from outlook_cli.constants import DEFAULT_FOLDER_MAP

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
        from outlook_cli.constants import OL_FOLDER_INBOX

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
    from outlook_cli.client.folders import _is_default_folder

    namespace, _custom, _archive, inbox = _make_namespace()

    assert _is_default_folder(namespace, inbox) is True


def test_is_default_folder_false_for_custom_folder():
    from outlook_cli.client.folders import _is_default_folder

    namespace, custom, _archive, _inbox = _make_namespace()

    assert _is_default_folder(namespace, custom) is False


def test_rename_folder_refuses_default_folder():
    from outlook_cli.client.folders import rename_folder
    from outlook_cli.errors import OutlookError

    namespace, _custom, _archive, _inbox = _make_namespace()

    with pytest.raises(OutlookError):
        rename_folder(None, namespace, folder="inbox", new_name="Nope")


def test_rename_folder_renames_custom_folder():
    from outlook_cli.client.folders import rename_folder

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
    from outlook_cli.client.folders import move_folder
    from outlook_cli.errors import OutlookError

    namespace, _custom, _archive, _inbox = _make_namespace()

    with pytest.raises(OutlookError):
        move_folder(None, namespace, folder="inbox", target_parent="Archive")


def test_move_folder_moves_custom_folder():
    from outlook_cli.client.folders import move_folder

    namespace, custom, archive, _inbox = _make_namespace()

    result = move_folder(None, namespace, folder="Custom", target_parent="Archive")

    assert custom.Parent is archive
    assert result["status"] == "moved"
    assert result["path"] == "Archive/Custom"


def test_delete_folder_refuses_default_folder():
    from outlook_cli.client.folders import delete_folder
    from outlook_cli.errors import OutlookError

    namespace, _custom, _archive, _inbox = _make_namespace()

    with pytest.raises(OutlookError):
        delete_folder(None, namespace, folder="inbox")


def test_delete_folder_deletes_custom_folder():
    from outlook_cli.client.folders import delete_folder

    namespace, custom, _archive, _inbox = _make_namespace()

    result = delete_folder(None, namespace, folder="Custom")

    assert custom.deleted is True
    assert result == {"status": "deleted", "name": "Custom", "path": "Mailbox/Custom"}


def test_empty_folder_deletes_every_item():
    from outlook_cli.client.folders import empty_folder

    namespace, custom, _archive, _inbox = _make_namespace()

    result = empty_folder(None, namespace, folder="Custom")

    assert all(item.deleted for item in custom.Items)
    assert result == {"status": "emptied", "path": "Custom", "deleted_count": 2}


def test_empty_folder_on_empty_folder_returns_zero():
    from outlook_cli.client.folders import empty_folder

    namespace, _custom, archive, _inbox = _make_namespace()

    result = empty_folder(None, namespace, folder="Archive")

    assert result == {"status": "emptied", "path": "Archive", "deleted_count": 0}
