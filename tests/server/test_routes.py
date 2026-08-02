"""HTTP route -> client function wiring tests.

Uses the shared ``recorded`` fixture (tests/server/conftest.py, mirroring
tests/test_cli.py's approach): every public client function is replaced
with a recorder that validates the call signature, then each route is
hit via TestClient to assert it invoked the right function with the
right kwargs.
"""

from __future__ import annotations


def test_list_mails(client, auth_headers, recorded):
    resp = client.get("/mail", headers=auth_headers, params={"folder": "inbox", "limit": 10})
    assert resp.status_code == 200
    assert recorded[("mail", "list_mails")]["folder"] == "inbox"
    assert recorded[("mail", "list_mails")]["limit"] == 10


def test_search_mails(client, auth_headers, recorded):
    resp = client.get("/mail/search", headers=auth_headers, params={"query": "invoice"})
    assert resp.status_code == 200
    assert recorded[("mail", "search_mails")]["query"] == "invoice"


def test_send_mail(client, auth_headers, recorded):
    resp = client.post(
        "/mail/send",
        headers=auth_headers,
        json={"to": ["a@b.com"], "subject": "Hi", "body": "hello"},
    )
    assert resp.status_code == 200
    kwargs = recorded[("mail", "send_mail")]
    assert kwargs["to"] == ["a@b.com"]
    assert kwargs["subject"] == "Hi"
    assert kwargs["importance"] == "normal"


def test_get_mail(client, auth_headers, recorded):
    resp = client.get("/mail/abc123", headers=auth_headers)
    assert resp.status_code == 200
    assert recorded[("mail", "get_mail")]["entry_id"] == "abc123"


def test_reply_mail(client, auth_headers, recorded):
    resp = client.post("/mail/abc123/reply", headers=auth_headers, json={"body": "thanks", "reply_all": True})
    assert resp.status_code == 200
    kwargs = recorded[("mail", "reply_mail")]
    assert kwargs["entry_id"] == "abc123"
    assert kwargs["reply_all"] is True


def test_move_mail(client, auth_headers, recorded):
    resp = client.post("/mail/abc123/move", headers=auth_headers, json={"target_folder": "Archive"})
    assert resp.status_code == 200
    assert recorded[("mail", "move_mail")]["target_folder"] == "Archive"


def test_delete_mail(client, auth_headers, recorded):
    resp = client.delete("/mail/abc123", headers=auth_headers)
    assert resp.status_code == 200
    assert recorded[("mail", "delete_mail")]["entry_id"] == "abc123"


def test_mark_mail(client, auth_headers, recorded):
    resp = client.patch("/mail/abc123/mark", headers=auth_headers, json={"read": True})
    assert resp.status_code == 200
    kwargs = recorded[("mail", "mark_mail")]
    assert kwargs["read"] is True
    assert kwargs["flagged"] is None


def test_send_draft(client, auth_headers, recorded):
    resp = client.post("/mail/drafts/abc123/send", headers=auth_headers)
    assert resp.status_code == 200
    assert recorded[("mail", "send_draft")]["entry_id"] == "abc123"


def test_list_folders(client, auth_headers, recorded):
    resp = client.get("/folders", headers=auth_headers)
    assert resp.status_code == 200
    assert ("folders", "list_folders") in recorded


def test_create_folder(client, auth_headers, recorded):
    resp = client.post("/folders", headers=auth_headers, json={"parent": "Inbox", "name": "New"})
    assert resp.status_code == 200
    assert recorded[("folders", "create_folder")]["name"] == "New"


def test_delete_folder(client, auth_headers, recorded):
    resp = client.delete("/folders", headers=auth_headers, params={"folder": "Inbox/Old"})
    assert resp.status_code == 200
    assert recorded[("folders", "delete_folder")]["folder"] == "Inbox/Old"


def test_list_events(client, auth_headers, recorded):
    resp = client.get("/calendar", headers=auth_headers)
    assert resp.status_code == 200
    assert ("calendar", "list_events") in recorded


def test_create_event(client, auth_headers, recorded):
    resp = client.post(
        "/calendar",
        headers=auth_headers,
        json={"subject": "Sync", "start": "2026-08-01T10:00:00", "end": "2026-08-01T11:00:00"},
    )
    assert resp.status_code == 200
    assert recorded[("calendar", "create_event")]["subject"] == "Sync"


def test_respond_event(client, auth_headers, recorded):
    resp = client.post("/calendar/abc123/respond", headers=auth_headers, json={"response": "accept"})
    assert resp.status_code == 200
    assert recorded[("calendar", "respond_event")]["response"] == "accept"


def test_list_contacts(client, auth_headers, recorded):
    resp = client.get("/contacts", headers=auth_headers)
    assert resp.status_code == 200
    assert ("contacts", "list_contacts") in recorded


def test_search_contacts(client, auth_headers, recorded):
    resp = client.get("/contacts/search", headers=auth_headers, params={"query": "Quinn"})
    assert resp.status_code == 200
    assert recorded[("contacts", "search_contacts")]["query"] == "Quinn"


def test_list_tasks(client, auth_headers, recorded):
    resp = client.get("/tasks", headers=auth_headers)
    assert resp.status_code == 200
    assert ("tasks", "list_tasks") in recorded


def test_create_task(client, auth_headers, recorded):
    resp = client.post("/tasks", headers=auth_headers, json={"subject": "Follow up"})
    assert resp.status_code == 200
    assert recorded[("tasks", "create_task")]["subject"] == "Follow up"


def test_complete_task(client, auth_headers, recorded):
    resp = client.post("/tasks/abc123/complete", headers=auth_headers)
    assert resp.status_code == 200
    assert recorded[("tasks", "complete_task")]["entry_id"] == "abc123"


def test_list_categories(client, auth_headers, recorded):
    resp = client.get("/categories", headers=auth_headers)
    assert resp.status_code == 200
    assert ("categories", "list_categories") in recorded


def test_set_category(client, auth_headers, recorded):
    resp = client.post("/categories/set", headers=auth_headers, json={"entry_id": "abc", "categories": "Red"})
    assert resp.status_code == 200
    assert recorded[("categories", "set_category")]["entry_id"] == "abc"


def test_list_rules(client, auth_headers, recorded):
    resp = client.get("/rules", headers=auth_headers)
    assert resp.status_code == 200
    assert ("rules", "list_rules") in recorded


def test_toggle_rule(client, auth_headers, recorded):
    resp = client.patch("/rules/MyRule", headers=auth_headers, json={"enabled": False})
    assert resp.status_code == 200
    kwargs = recorded[("rules", "toggle_rule")]
    assert kwargs["rule_name"] == "MyRule"
    assert kwargs["enabled"] is False


def test_whoami(client, auth_headers, recorded):
    resp = client.get("/account/whoami", headers=auth_headers)
    assert resp.status_code == 200
    assert ("account", "whoami") in recorded


def test_list_mailboxes(client, auth_headers, recorded):
    resp = client.get("/account/mailboxes", headers=auth_headers)
    assert resp.status_code == 200
    assert ("account", "list_mailboxes") in recorded


def test_open_mailbox(client, auth_headers, recorded):
    resp = client.post("/account/open-mailbox", headers=auth_headers, json={"email": "shared@example.com"})
    assert resp.status_code == 200
    assert recorded[("account", "open_shared_mailbox")]["email"] == "shared@example.com"


def test_get_ooo(client, auth_headers, recorded):
    resp = client.get("/account/ooo", headers=auth_headers)
    assert resp.status_code == 200
    assert ("account", "get_out_of_office") in recorded


def test_set_ooo(client, auth_headers, recorded):
    resp = client.put("/account/ooo", headers=auth_headers, json={"enabled": True})
    assert resp.status_code == 200
    assert recorded[("account", "set_out_of_office")]["enabled"] is True


def test_free_busy(client, auth_headers, recorded):
    resp = client.get(
        "/calendar/freebusy",
        headers=auth_headers,
        params={"email": "a@b.com", "start": "2026-08-01T00:00:00"},
    )
    assert resp.status_code == 200
    assert recorded[("calendar", "get_free_busy")]["email"] == "a@b.com"


def test_get_event(client, auth_headers, recorded):
    resp = client.get("/calendar/abc123", headers=auth_headers)
    assert resp.status_code == 200
    assert recorded[("calendar", "get_event")]["entry_id"] == "abc123"


def test_update_event(client, auth_headers, recorded):
    resp = client.patch("/calendar/abc123", headers=auth_headers, json={"subject": "Updated"})
    assert resp.status_code == 200
    kwargs = recorded[("calendar", "update_event")]
    assert kwargs["entry_id"] == "abc123"
    assert kwargs["subject"] == "Updated"


def test_delete_event(client, auth_headers, recorded):
    resp = client.delete("/calendar/abc123", headers=auth_headers)
    assert resp.status_code == 200
    assert recorded[("calendar", "delete_event")]["entry_id"] == "abc123"


def test_create_and_list_webhook(client, auth_headers):
    resp = client.post(
        "/webhooks",
        headers=auth_headers,
        json={"url": "https://example.com/hook", "events": ["mail.received"]},
    )
    assert resp.status_code == 201
    body = resp.json()
    assert body["url"] == "https://example.com/hook"
    assert "secret" in body

    list_resp = client.get("/webhooks", headers=auth_headers)
    assert list_resp.status_code == 200
    items = list_resp.json()["items"]
    assert len(items) == 1
    assert "secret" not in items[0]


def test_delete_webhook_not_found(client, auth_headers):
    resp = client.delete("/webhooks/does-not-exist", headers=auth_headers)
    assert resp.status_code == 404


def test_create_webhook_with_folders(client, auth_headers):
    resp = client.post(
        "/webhooks",
        headers=auth_headers,
        json={
            "url": "https://example.com/hook",
            "events": ["mail.received"],
            "folders": ["Inbox/Projects"],
        },
    )
    assert resp.status_code == 201
    body = resp.json()
    assert body["folders"] == ["Inbox/Projects"]
