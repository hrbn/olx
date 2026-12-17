"""Live coverage for outlook_classic_cli.client.mail.

``reply_mail`` and ``forward_mail`` are intentionally NOT covered here.
Both call ``.Send()`` unconditionally with no draft-only mode, and Outlook's
``MailItem.Reply()`` / ``.Forward()`` require the item to have actually gone
through mail transport (been sent or received) — empirically verified: calling
``.Reply()`` on a never-sent, locally-created draft raises
``Could not send the message`` (COM error -2147352567). Testing the real path
would mean sending a real mail to self, polling for delivery, then
replying/forwarding it — slow and flaky (delivery timing is outside our
control) for what these tests are for. Left to manual verification.
"""

from __future__ import annotations

import pytest

from outlook_classic_cli.client.folders import get_item_by_id
from outlook_classic_cli.client.mail import (
    delete_mail,
    edit_draft,
    get_conversation_thread,
    get_mail,
    get_mail_headers,
    list_attachments,
    list_mails,
    mark_mail,
    move_mail,
    save_attachments,
    search_mails,
    send_mail,
)
from outlook_classic_cli.constants import OL_MAIL_ITEM
from outlook_classic_cli.errors import OutlookError

pytestmark = pytest.mark.live


def _add_mail_to_folder(folder, **fields):
    """Create a MailItem and land it in ``folder``.

    ``Folder.Items.Add(OL_MAIL_ITEM)`` + ``.Save()`` always persists to
    Drafts regardless of which folder's Items collection it was added
    through — confirmed empirically. An explicit ``.Move()`` is required
    to actually place it in the target folder (and, per the Move()
    contract, mints a new EntryID).
    """
    item = folder.Items.Add(OL_MAIL_ITEM)
    for name, value in fields.items():
        setattr(item, name, value)
    item.Save()
    return item.Move(folder)


@pytest.fixture
def draft_mail(outlook_conn, mail_test_folder, test_marker):
    outlook, namespace = outlook_conn
    item = _add_mail_to_folder(
        mail_test_folder.folder,
        Subject=f"{test_marker} live test mail",
        To=namespace.CurrentUser.Name,
        Body="live test body content",
    )
    entry_id = item.EntryID
    yield entry_id
    try:
        get_item_by_id(namespace, entry_id).Delete()
    except OutlookError:
        pass  # test already moved/deleted it


def test_list_mails_finds_it(outlook_conn, mail_test_folder, draft_mail):
    outlook, namespace = outlook_conn
    result = list_mails(outlook, namespace, folder=mail_test_folder.path, limit=10)

    assert result["folder"] == mail_test_folder.folder.Name
    assert draft_mail in {item["entry_id"] for item in result["items"]}


def test_search_mails_by_subject(outlook_conn, mail_test_folder, draft_mail, test_marker):
    outlook, namespace = outlook_conn
    result = search_mails(
        outlook,
        namespace,
        query="live test mail",
        folder=mail_test_folder.path,
        scope="subject",
    )

    assert draft_mail in {item["entry_id"] for item in result["items"]}


def test_get_mail_returns_full_detail(outlook_conn, draft_mail, test_marker):
    outlook, namespace = outlook_conn
    result = get_mail(outlook, namespace, entry_id=draft_mail)

    assert result["subject"] == f"{test_marker} live test mail"
    assert result["body"].strip() == "live test body content"
    assert result["entry_id"] == draft_mail


def test_get_mail_headers_on_unsent_draft_has_no_headers(outlook_conn, draft_mail):
    outlook, namespace = outlook_conn
    result = get_mail_headers(outlook, namespace, entry_id=draft_mail)

    # Verified empirically: TransportMessageHeaders is empty for items
    # that were locally created and never sent/received.
    assert result == {"entry_id": draft_mail, "header_keys": []}


def test_mail_thread_includes_anchor(outlook_conn, draft_mail):
    # draft_mail never went through mail transport, so real Exchange
    # conversation-view behavior isn't controllable here — this only
    # asserts the anchor itself always appears, via whichever scope
    # (conversation or folder-fallback) the account supports.
    outlook, namespace = outlook_conn
    result = get_conversation_thread(outlook, namespace, entry_id=draft_mail)

    assert result["scope"] in ("conversation", "folder")
    assert result["count"] >= 1
    assert draft_mail in {item["entry_id"] for item in result["items"]}


def test_mark_mail_toggles_read_and_flag(outlook_conn, draft_mail):
    outlook, namespace = outlook_conn

    result = mark_mail(outlook, namespace, entry_id=draft_mail, read=False, flagged=True)
    assert result["unread"] is True
    assert result["flagged"] is True

    result = mark_mail(outlook, namespace, entry_id=draft_mail, read=True, flagged=False)
    assert result["unread"] is False
    assert result["flagged"] is False


def test_move_mail_between_test_subfolders(outlook_conn, mail_test_folder, draft_mail, test_marker):
    outlook, namespace = outlook_conn
    from outlook_classic_cli.client.folders import create_folder

    target = create_folder(outlook, namespace, parent=mail_test_folder.path, name="MoveTarget")
    try:
        result = move_mail(
            outlook, namespace, entry_id=draft_mail, target_folder=f"{mail_test_folder.path}/MoveTarget"
        )
        assert result["status"] == "moved"
        assert result["folder"] == "MoveTarget"

        moved = get_item_by_id(namespace, result["new_entry_id"])
        assert moved.Subject == f"{test_marker} live test mail"

        # The pre-move entry_id no longer resolves (Outlook mints a new one).
        with pytest.raises(OutlookError):
            get_item_by_id(namespace, draft_mail)
    finally:
        namespace.GetFolderFromID(target["entry_id"]).Delete()


def test_delete_mail_soft_deletes_and_can_be_purged(outlook_conn, mail_test_folder, test_marker):
    outlook, namespace = outlook_conn
    subject = f"{test_marker} to be deleted"
    item = _add_mail_to_folder(mail_test_folder.folder, Subject=subject)
    entry_id = item.EntryID

    try:
        result = delete_mail(outlook, namespace, entry_id=entry_id)
        assert result["status"] == "deleted"
        assert result["subject"] == subject

        remaining = list_mails(outlook, namespace, folder=mail_test_folder.path, limit=50)
        assert entry_id not in {row["entry_id"] for row in remaining["items"]}
    finally:
        # Delete() soft-deletes into "Deleted Items" under a new EntryID;
        # purge it for real so it doesn't linger in the user's trash.
        purge = search_mails(outlook, namespace, query=test_marker, folder="deleted", scope="subject", limit=10)
        for row in purge["items"]:
            get_item_by_id(namespace, row["entry_id"]).Delete()


def test_send_mail_save_only_creates_draft_without_sending(outlook_conn, test_marker):
    outlook, namespace = outlook_conn
    subject = f"{test_marker} draft"
    result = send_mail(
        outlook,
        namespace,
        to=[namespace.CurrentUser.Name],
        subject=subject,
        body="draft body",
        save_only=True,
    )
    try:
        assert result["status"] == "saved_to_drafts"
        assert result["entry_id"]

        saved = get_mail(outlook, namespace, entry_id=result["entry_id"])
        assert saved["subject"] == subject
    finally:
        get_item_by_id(namespace, result["entry_id"]).Delete()
        purge = search_mails(outlook, namespace, query=test_marker, folder="deleted", scope="subject", limit=10)
        for row in purge["items"]:
            if row["subject"] == subject:
                get_item_by_id(namespace, row["entry_id"]).Delete()


def test_edit_draft_updates_only_passed_fields(outlook_conn, draft_mail, test_marker):
    outlook, namespace = outlook_conn
    new_subject = f"{test_marker} edited draft"
    result = edit_draft(
        outlook,
        namespace,
        entry_id=draft_mail,
        subject=new_subject,
        body="edited body content",
    )
    assert result["status"] == "saved_to_drafts"

    saved = get_mail(outlook, namespace, entry_id=result["entry_id"])
    assert saved["subject"] == new_subject
    assert "edited body content" in saved["body"]
    # `to` was left untouched, so it keeps the fixture's recipient.
    assert saved["to"]


def test_attachments_list_and_save(outlook_conn, tmp_path, test_marker):
    outlook, namespace = outlook_conn
    source_file = tmp_path / "attachment.txt"
    source_file.write_text("live test attachment content")

    item = outlook.CreateItem(OL_MAIL_ITEM)
    item.Subject = f"{test_marker} with attachment"
    item.Attachments.Add(str(source_file))
    item.Save()
    entry_id = item.EntryID

    try:
        listing = list_attachments(outlook, namespace, entry_id=entry_id)
        assert listing["count"] == 1
        assert listing["items"][0]["filename"] == "attachment.txt"

        out_dir = tmp_path / "saved"
        saved = save_attachments(outlook, namespace, entry_id=entry_id, output_dir=str(out_dir))
        assert saved["status"] == "saved"
        assert saved["count"] == 1
        assert (out_dir / "attachment.txt").read_text() == "live test attachment content"
    finally:
        get_item_by_id(namespace, entry_id).Delete()
        purge = search_mails(outlook, namespace, query=test_marker, folder="deleted", scope="subject", limit=10)
        for row in purge["items"]:
            if row["subject"] == f"{test_marker} with attachment":
                get_item_by_id(namespace, row["entry_id"]).Delete()
