"""Tests for outlook_classic_cli.client.rules — list_rules/toggle_rule."""

import sys

import pytest

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="client modules import pywin32"
)


class FakeRule:
    def __init__(self, name, enabled):
        self.Name = name
        self.Enabled = enabled


class FakeRules(list):
    def __init__(self, rules):
        super().__init__(rules)
        self.saved = False

    @property
    def Count(self):
        return len(self)

    def Item(self, i):
        return self[i - 1]

    def Save(self):
        self.saved = True


class FakeStore:
    def __init__(self, rules):
        self._rules = rules

    def GetRules(self):
        return self._rules


class FakeNamespace:
    def __init__(self, rules):
        self.DefaultStore = FakeStore(rules)


def test_list_rules_returns_index_name_enabled():
    from outlook_classic_cli.client.rules import list_rules

    rules = FakeRules([FakeRule("Move newsletters", True), FakeRule("Archive old", False)])
    namespace = FakeNamespace(rules)

    result = list_rules(None, namespace)

    assert result == {
        "count": 2,
        "items": [
            {"index": 1, "name": "Move newsletters", "enabled": True},
            {"index": 2, "name": "Archive old", "enabled": False},
        ],
    }


def test_toggle_rule_enables_matching_rule_and_saves():
    from outlook_classic_cli.client.rules import toggle_rule

    rules = FakeRules([FakeRule("Move newsletters", False)])
    namespace = FakeNamespace(rules)

    result = toggle_rule(None, namespace, rule_name="Move newsletters", enabled=True)

    assert rules[0].Enabled is True
    assert rules.saved is True
    assert result == {"status": "updated", "rule": "Move newsletters", "enabled": True}


def test_toggle_rule_raises_when_rule_not_found():
    from outlook_classic_cli.client.rules import toggle_rule
    from outlook_classic_cli.errors import OutlookError

    rules = FakeRules([FakeRule("Move newsletters", False)])
    namespace = FakeNamespace(rules)

    with pytest.raises(OutlookError):
        toggle_rule(None, namespace, rule_name="Does not exist", enabled=True)
