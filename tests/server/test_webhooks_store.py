"""SQLite-backed webhook subscription store tests."""

from __future__ import annotations

from olx.server.webhooks.store import WebhookStore


def test_create_and_list(tmp_path):
    store = WebhookStore(tmp_path / "webhooks.db")
    sub = store.create(url="https://example.com/hook", events=["mail.received"])
    assert sub.id
    assert sub.secret
    assert sub.active is True

    listed = store.list()
    assert len(listed) == 1
    assert listed[0].id == sub.id


def test_get_returns_none_for_missing(tmp_path):
    store = WebhookStore(tmp_path / "webhooks.db")
    assert store.get("nope") is None


def test_delete(tmp_path):
    store = WebhookStore(tmp_path / "webhooks.db")
    sub = store.create(url="https://example.com/hook", events=["mail.received"])
    assert store.delete(sub.id) is True
    assert store.get(sub.id) is None
    assert store.delete(sub.id) is False


def test_list_active_for_event_filters_by_event(tmp_path):
    store = WebhookStore(tmp_path / "webhooks.db")
    store.create(url="https://example.com/a", events=["mail.received"])
    store.create(url="https://example.com/b", events=["other.event"])

    matches = store.list_active_for_event("mail.received")

    assert len(matches) == 1
    assert matches[0].url == "https://example.com/a"


def test_persists_across_instances(tmp_path):
    db = tmp_path / "webhooks.db"
    store1 = WebhookStore(db)
    sub = store1.create(url="https://example.com/hook", events=["mail.received"])

    store2 = WebhookStore(db)
    listed = store2.list()

    assert len(listed) == 1
    assert listed[0].id == sub.id


def test_to_dict_omits_secret_by_default(tmp_path):
    store = WebhookStore(tmp_path / "webhooks.db")
    sub = store.create(url="https://example.com/hook", events=["mail.received"])

    assert "secret" not in sub.to_dict()
    assert sub.to_dict(include_secret=True)["secret"] == sub.secret


def test_folders_defaults_to_empty_meaning_any_folder(tmp_path):
    store = WebhookStore(tmp_path / "webhooks.db")
    sub = store.create(url="https://example.com/hook", events=["mail.received"])

    assert sub.folders == []
    assert sub.to_dict()["folders"] == []


def test_list_active_for_event_filters_by_folder(tmp_path):
    store = WebhookStore(tmp_path / "webhooks.db")
    store.create(url="https://example.com/any", events=["mail.received"])
    store.create(
        url="https://example.com/scoped",
        events=["mail.received"],
        folders=["Inbox/Projects"],
    )

    matches = store.list_active_for_event("mail.received", "Inbox/Projects")
    assert {s.url for s in matches} == {"https://example.com/any", "https://example.com/scoped"}

    matches = store.list_active_for_event("mail.received", "Inbox/Other")
    assert {s.url for s in matches} == {"https://example.com/any"}
