"""Live coverage for outlook_classic_cli.client.rules.

``ol`` doesn't expose rule creation, so the throwaway rule used to
test ``toggle_rule`` is built directly via COM: a receive rule whose only
condition is "Subject contains <random UUID>", which can never match real
mail, so it is inert even while briefly enabled. Removing a rule from the
live Rules collection is ``Rules.Remove(index)`` (there is no
``Rule.Delete()`` on the dynamic-dispatch object — confirmed empirically).
"""

from __future__ import annotations

import uuid

import pytest

from outlook_classic_cli.client.rules import list_rules, toggle_rule
from outlook_classic_cli.errors import OutlookError

pytestmark = pytest.mark.live

_OL_RULE_RECEIVE = 0


@pytest.fixture
def inert_rule(outlook_conn, test_marker):
    outlook, namespace = outlook_conn
    rules = namespace.DefaultStore.GetRules()
    name = f"{test_marker} CLI-TEST-RULE-{uuid.uuid4().hex[:8]}"
    rule = rules.Create(name, _OL_RULE_RECEIVE)
    rule.Conditions.Subject.Enabled = True
    rule.Conditions.Subject.Text = [f"zzz-never-matches-{uuid.uuid4().hex}"]
    rule.Enabled = False
    rules.Save()
    yield name
    rules = namespace.DefaultStore.GetRules()
    for i in range(rules.Count, 0, -1):
        if rules.Item(i).Name == name:
            rules.Remove(i)
    rules.Save()


def test_list_rules_includes_the_inert_rule(outlook_conn, inert_rule):
    outlook, namespace = outlook_conn
    result = list_rules(outlook, namespace)

    matches = [row for row in result["items"] if row["name"] == inert_rule]
    assert len(matches) == 1
    assert matches[0]["enabled"] is False


def test_toggle_rule_enables_and_disables(outlook_conn, inert_rule):
    outlook, namespace = outlook_conn

    result = toggle_rule(outlook, namespace, rule_name=inert_rule, enabled=True)
    assert result == {"status": "updated", "rule": inert_rule, "enabled": True}
    assert [r["enabled"] for r in list_rules(outlook, namespace)["items"] if r["name"] == inert_rule] == [True]

    result = toggle_rule(outlook, namespace, rule_name=inert_rule, enabled=False)
    assert result["enabled"] is False


def test_toggle_rule_unknown_name_raises(outlook_conn):
    outlook, namespace = outlook_conn
    with pytest.raises(OutlookError):
        toggle_rule(outlook, namespace, rule_name=f"no-such-rule-{uuid.uuid4().hex}", enabled=True)
