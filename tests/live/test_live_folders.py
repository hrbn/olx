"""Live coverage for outlook_classic_cli.client.folders.

``mail_test_folder`` itself is created via ``create_folder`` in the
session fixture, so its existence already exercises that path once per
session; this file adds an explicit nested-folder round trip plus
``list_folders``.
"""

from __future__ import annotations

import pytest

from outlook_classic_cli.client.folders import (
    create_folder,
    delete_folder,
    empty_folder,
    list_folders,
    move_folder,
    rename_folder,
)
from outlook_classic_cli.constants import OL_MAIL_ITEM
from outlook_classic_cli.errors import OutlookError

pytestmark = pytest.mark.live


def test_create_folder_and_list_folders_see_it(outlook_conn, mail_test_folder):
    outlook, namespace = outlook_conn

    sub = create_folder(outlook, namespace, parent=mail_test_folder.path, name="Sub")
    try:
        assert sub["name"] == "Sub"
        assert sub["entry_id"]
        assert sub["path"] == f"{mail_test_folder.folder.Name}/Sub"

        listing = list_folders(outlook, namespace, root=mail_test_folder.path)
        names = {entry["name"] for entry in listing}
        assert mail_test_folder.folder.Name in names
        assert "Sub" in names
    finally:
        namespace.GetFolderFromID(sub["entry_id"]).Delete()


def test_rename_folder_updates_name(outlook_conn, mail_test_folder):
    outlook, namespace = outlook_conn

    sub = create_folder(outlook, namespace, parent=mail_test_folder.path, name="RenameMe")
    try:
        result = rename_folder(
            outlook, namespace, folder=f"{mail_test_folder.path}/RenameMe", new_name="Renamed"
        )
        assert result["status"] == "renamed"
        assert result["name"] == "Renamed"

        listing = list_folders(outlook, namespace, root=mail_test_folder.path)
        names = {entry["name"] for entry in listing}
        assert "Renamed" in names
        assert "RenameMe" not in names
    finally:
        namespace.GetFolderFromID(sub["entry_id"]).Delete()


def test_move_folder_relocates_under_new_parent(outlook_conn, mail_test_folder):
    outlook, namespace = outlook_conn

    dest = create_folder(outlook, namespace, parent=mail_test_folder.path, name="Dest")
    sub = create_folder(outlook, namespace, parent=mail_test_folder.path, name="MoveMe")
    try:
        result = move_folder(
            outlook,
            namespace,
            folder=f"{mail_test_folder.path}/MoveMe",
            target_parent=f"{mail_test_folder.path}/Dest",
        )
        assert result["status"] == "moved"
        assert result["path"] == "Dest/MoveMe"

        listing = list_folders(outlook, namespace, root=f"{mail_test_folder.path}/Dest")
        names = {entry["name"] for entry in listing}
        assert "MoveMe" in names
    finally:
        for entry_id in (sub["entry_id"], dest["entry_id"]):
            try:
                namespace.GetFolderFromID(entry_id).Delete()
            except Exception:
                pass


def test_empty_folder_removes_items(outlook_conn, mail_test_folder):
    outlook, namespace = outlook_conn

    sub = create_folder(outlook, namespace, parent=mail_test_folder.path, name="EmptyMe")
    folder = namespace.GetFolderFromID(sub["entry_id"])
    try:
        mail_item = outlook.CreateItem(OL_MAIL_ITEM)
        mail_item.Subject = "scratch"
        mail_item.Save()
        mail_item.Move(folder)

        assert folder.Items.Count == 1

        result = empty_folder(outlook, namespace, folder=f"{mail_test_folder.path}/EmptyMe")

        assert result["status"] == "emptied"
        assert result["deleted_count"] == 1
        assert folder.Items.Count == 0
    finally:
        folder.Delete()


def test_delete_folder_refuses_default_folder(outlook_conn):
    outlook, namespace = outlook_conn

    with pytest.raises(OutlookError):
        delete_folder(outlook, namespace, folder="inbox")
