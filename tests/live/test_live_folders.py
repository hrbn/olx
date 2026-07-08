"""Live coverage for outlook_cli.client.folders.

``mail_test_folder`` itself is created via ``create_folder`` in the
session fixture, so its existence already exercises that path once per
session; this file adds an explicit nested-folder round trip plus
``list_folders``.
"""

from __future__ import annotations

import pytest

from outlook_cli.client.folders import create_folder, list_folders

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
