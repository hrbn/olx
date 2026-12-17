"""Live coverage for outlook_classic_cli.client.categories."""

from __future__ import annotations

import pytest

from outlook_classic_cli.client.categories import list_categories, set_category
from outlook_classic_cli.client.folders import get_item_by_id
from outlook_classic_cli.constants import OL_MAIL_ITEM

pytestmark = pytest.mark.live


def test_list_categories_returns_real_master_list(outlook_conn):
    outlook, namespace = outlook_conn
    result = list_categories(outlook, namespace)

    assert isinstance(result["count"], int)
    assert isinstance(result["items"], list)
    if result["items"]:
        assert "name" in result["items"][0]
        assert "color" in result["items"][0]


def test_set_category_updates_a_real_item(outlook_conn, test_marker):
    outlook, namespace = outlook_conn
    item = outlook.CreateItem(OL_MAIL_ITEM)
    item.Subject = f"{test_marker} categorize me"
    item.Save()
    entry_id = item.EntryID

    try:
        result = set_category(outlook, namespace, entry_id=entry_id, categories="Red Category")
        assert result["status"] == "updated"
        assert "Red Category" in result["categories"]

        cleared = set_category(outlook, namespace, entry_id=entry_id, categories="")
        assert cleared["categories"] == ""
    finally:
        get_item_by_id(namespace, entry_id).Delete()
