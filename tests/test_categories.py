"""Tests for outlook_classic_cli.client.categories — list_categories/set_category."""

import sys

import pytest

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="client modules import pywin32"
)


class FakeCategory:
    def __init__(self, name, color):
        self.Name = name
        self.Color = color


class FakeCategories(list):
    @property
    def Count(self):
        return len(self)

    def Item(self, i):
        return self[i - 1]


class FakeNamespace:
    def __init__(self, categories):
        self.Categories = FakeCategories(categories)


def test_list_categories_returns_name_and_color():
    from outlook_classic_cli.client.categories import list_categories

    namespace = FakeNamespace([FakeCategory("Work", 1), FakeCategory("Home", 7)])

    result = list_categories(None, namespace)

    assert result == {
        "count": 2,
        "items": [
            {"name": "Work", "color": 1},
            {"name": "Home", "color": 7},
        ],
    }


def test_list_categories_empty():
    from outlook_classic_cli.client.categories import list_categories

    namespace = FakeNamespace([])

    result = list_categories(None, namespace)

    assert result == {"count": 0, "items": []}


class FakeItem:
    def __init__(self, entry_id, subject, categories=""):
        self.EntryID = entry_id
        self.Subject = subject
        self.Categories = categories
        self.saved = False

    def Save(self):
        self.saved = True


class FakeCategorizeNamespace:
    def __init__(self, item_by_id):
        self._item_by_id = item_by_id

    def GetItemFromID(self, entry_id):
        return self._item_by_id[entry_id]


def test_set_category_updates_and_saves_item():
    from outlook_classic_cli.client.categories import set_category

    item = FakeItem("e1", "Report", categories="")
    namespace = FakeCategorizeNamespace({"e1": item})

    result = set_category(None, namespace, entry_id="e1", categories="Work, Urgent")

    assert item.saved is True
    assert item.Categories == "Work, Urgent"
    assert result == {
        "status": "updated",
        "entry_id": "e1",
        "subject": "Report",
        "categories": "Work, Urgent",
    }


def test_set_category_defaults_empty_categories_to_empty_string():
    from outlook_classic_cli.client.categories import set_category

    item = FakeItem("e1", "Report", categories=None)
    namespace = FakeCategorizeNamespace({"e1": item})

    result = set_category(None, namespace, entry_id="e1", categories="")

    assert result["categories"] == ""
