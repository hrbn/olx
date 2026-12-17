"""Tests for outlook_classic_cli.client.mail — list/search/send/reply/forward/move/attachments."""

import os
import sys

import pytest

pytestmark = pytest.mark.skipif(
    sys.platform != "win32", reason="client modules import pywin32"
)


class FakeAttachment:
    def __init__(self, filename, size=100):
        self.FileName = filename
        self.Size = size
        self.saved_to = None

    def SaveAsFile(self, target):
        self.saved_to = target
        with open(target, "wb") as f:
            f.write(b"data")


class FakeAttachments(list):
    @property
    def Count(self):
        return len(self)

    def Add(self, path):
        att = FakeAttachment(os.path.basename(path))
        self.append(att)
        return att


class FakeMailItem:
    def __init__(
        self,
        entry_id,
        subject="Subject",
        body="",
        sender_name="Alice",
        sender_email="alice@example.com",
        to="",
        cc="",
        bcc="",
        received=None,
        sent_on=None,
        unread=False,
        flag_status=0,
        importance=1,
        klass=None,
        conversation_id=None,
        sent=False,
        attachments=None,
    ):
        from outlook_classic_cli.constants import OL_CLASS_MAIL

        self.EntryID = entry_id
        self.Subject = subject
        self.Body = body
        self.HTMLBody = ""
        self.BodyFormat = None
        self.SenderName = sender_name
        self.SenderEmailAddress = sender_email
        self.To = to
        self.CC = cc
        self.BCC = bcc
        self.ReceivedTime = received
        self.SentOn = sent_on
        self.UnRead = unread
        self.FlagStatus = flag_status
        self.Importance = importance
        self.Categories = ""
        self.Class = OL_CLASS_MAIL if klass is None else klass
        self.ConversationID = conversation_id
        self.Sent = sent
        self.Attachments = FakeAttachments(attachments or [])
        self.Parent = None
        self.saved = False
        self.sent_flag = False
        self.deleted = False
        self.moved_to = None

    def Save(self):
        self.saved = True

    def Send(self):
        self.sent_flag = True

    def Delete(self):
        self.deleted = True

    def Move(self, target):
        self.moved_to = target
        moved = FakeMailItem(self.EntryID + "-moved", subject=self.Subject)
        return moved

    def Reply(self):
        reply = FakeMailItem("reply-" + self.EntryID, subject="RE: " + self.Subject)
        return reply

    def ReplyAll(self):
        reply = FakeMailItem("replyall-" + self.EntryID, subject="RE: " + self.Subject)
        return reply

    def Forward(self):
        fwd = FakeMailItem("fwd-" + self.EntryID, subject="FW: " + self.Subject)
        return fwd


class FakeItems(list):
    def Sort(self, *_args, **_kwargs):
        pass

    def Restrict(self, _query):
        return self


class FakeFolder:
    def __init__(self, items=None, name="Inbox"):
        self.Items = FakeItems(items or [])
        self.Name = name


class FakeNamespace:
    def __init__(self, folders_by_id=None, item_by_id=None):
        self._folders_by_id = folders_by_id or {}
        self._item_by_id = item_by_id or {}

    def GetDefaultFolder(self, folder_id):
        return self._folders_by_id.get(folder_id, FakeFolder())

    def GetItemFromID(self, entry_id, store_id=None):
        return self._item_by_id[entry_id]


# ---------------------------------------------------------------------------
# list_mails
# ---------------------------------------------------------------------------


def test_list_mails_returns_summaries_and_pagination():
    from outlook_classic_cli.client.mail import list_mails
    from outlook_classic_cli.constants import OL_FOLDER_INBOX

    items = [FakeMailItem(f"m{i}", subject=f"Subject {i}") for i in range(3)]
    folder = FakeFolder(items, name="Inbox")
    namespace = FakeNamespace(folders_by_id={OL_FOLDER_INBOX: folder})

    result = list_mails(None, namespace, limit=2)

    assert result["folder"] == "Inbox"
    assert result["count"] == 2
    assert result["has_more"] is True
    assert result["next_offset"] == 2


def test_list_mails_filters_by_from_address():
    from outlook_classic_cli.client.mail import list_mails
    from outlook_classic_cli.constants import OL_FOLDER_INBOX

    items = [
        FakeMailItem("m1", sender_email="alice@example.com"),
        FakeMailItem("m2", sender_email="bob@example.com"),
    ]
    folder = FakeFolder(items)
    namespace = FakeNamespace(folders_by_id={OL_FOLDER_INBOX: folder})

    result = list_mails(None, namespace, from_address="bob")

    assert result["count"] == 1
    assert result["items"][0]["entry_id"] == "m2"


def test_list_mails_unread_and_date_filters_build_restrict_clause():
    from outlook_classic_cli.client.mail import list_mails
    from outlook_classic_cli.constants import OL_FOLDER_INBOX

    items = [FakeMailItem("m1")]
    folder = FakeFolder(items)
    namespace = FakeNamespace(folders_by_id={OL_FOLDER_INBOX: folder})

    result = list_mails(
        None,
        namespace,
        unread_only=True,
        since="2026-01-01T00:00:00",
        until="2026-12-31T00:00:00",
    )

    assert result["count"] == 1


def test_list_mails_skips_offset_and_ignores_non_mail_class():
    from outlook_classic_cli.client.mail import list_mails
    from outlook_classic_cli.constants import OL_FOLDER_INBOX

    items = [
        FakeMailItem("m1"),
        FakeMailItem("m2"),
        FakeMailItem("skip-me", klass=99),
    ]
    folder = FakeFolder(items)
    namespace = FakeNamespace(folders_by_id={OL_FOLDER_INBOX: folder})

    result = list_mails(None, namespace, offset=1)

    assert result["count"] == 1
    assert result["items"][0]["entry_id"] == "m2"
    assert result["has_more"] is False
    assert result["next_offset"] is None


def test_mail_summary_reports_has_attachments():
    from outlook_classic_cli.client.mail import list_mails
    from outlook_classic_cli.constants import OL_FOLDER_INBOX

    item = FakeMailItem("m1", attachments=[FakeAttachment("file.txt")])
    folder = FakeFolder([item])
    namespace = FakeNamespace(folders_by_id={OL_FOLDER_INBOX: folder})

    result = list_mails(None, namespace)

    assert result["items"][0]["has_attachments"] is True


# ---------------------------------------------------------------------------
# search_mails
# ---------------------------------------------------------------------------


def test_search_mails_subject_scope():
    from outlook_classic_cli.client.mail import search_mails
    from outlook_classic_cli.constants import OL_FOLDER_INBOX

    items = [FakeMailItem("m1", subject="Quarterly Budget Review")]
    folder = FakeFolder(items)
    namespace = FakeNamespace(folders_by_id={OL_FOLDER_INBOX: folder})

    result = search_mails(None, namespace, query="budget", scope="subject")

    assert result["count"] == 1
    assert result["scope"] == "subject"


def test_search_mails_sender_scope():
    from outlook_classic_cli.client.mail import search_mails
    from outlook_classic_cli.constants import OL_FOLDER_INBOX

    items = [FakeMailItem("m1", sender_name="Alice Smith")]
    folder = FakeFolder(items)
    namespace = FakeNamespace(folders_by_id={OL_FOLDER_INBOX: folder})

    result = search_mails(None, namespace, query="alice", scope="sender")

    assert result["count"] == 1


def test_search_mails_dasl_scope_passthrough():
    from outlook_classic_cli.client.mail import search_mails
    from outlook_classic_cli.constants import OL_FOLDER_INBOX

    items = [FakeMailItem("m1")]
    folder = FakeFolder(items)
    namespace = FakeNamespace(folders_by_id={OL_FOLDER_INBOX: folder})

    result = search_mails(None, namespace, query="@SQL=1=1", scope="dasl")

    assert result["count"] == 1


def test_search_mails_subject_body_multiword_requires_all_remaining():
    from outlook_classic_cli.client.mail import search_mails
    from outlook_classic_cli.constants import OL_FOLDER_INBOX

    items = [
        FakeMailItem("m1", subject="Quarterly Budget Review", body="looks good"),
        FakeMailItem("m2", subject="Budget", body="unrelated content"),
    ]
    folder = FakeFolder(items)
    namespace = FakeNamespace(folders_by_id={OL_FOLDER_INBOX: folder})

    result = search_mails(None, namespace, query="budget review")

    assert result["count"] == 1
    assert result["items"][0]["entry_id"] == "m1"


def test_search_mails_respects_limit():
    from outlook_classic_cli.client.mail import search_mails
    from outlook_classic_cli.constants import OL_FOLDER_INBOX

    items = [FakeMailItem(f"m{i}", subject="Budget") for i in range(5)]
    folder = FakeFolder(items)
    namespace = FakeNamespace(folders_by_id={OL_FOLDER_INBOX: folder})

    result = search_mails(None, namespace, query="budget", limit=2)

    assert result["count"] == 2


# ---------------------------------------------------------------------------
# get_mail
# ---------------------------------------------------------------------------


def test_get_mail_truncates_long_body():
    from outlook_classic_cli.client.mail import get_mail

    item = FakeMailItem("m1", body="x" * 100)
    namespace = FakeNamespace(item_by_id={"m1": item})

    result = get_mail(None, namespace, entry_id="m1", max_body_chars=10)

    assert result["body_truncated"] is True
    assert result["body_total_chars"] == 100
    assert len(result["body"]) == 10


def test_get_mail_includes_html_when_requested():
    from outlook_classic_cli.client.mail import get_mail

    item = FakeMailItem("m1")
    item.HTMLBody = "<p>hi</p>"
    namespace = FakeNamespace(item_by_id={"m1": item})

    result = get_mail(None, namespace, entry_id="m1", include_html=True)

    assert result["html_body"] == "<p>hi</p>"


def test_get_mail_without_body():
    from outlook_classic_cli.client.mail import get_mail

    item = FakeMailItem("m1", body="secret")
    namespace = FakeNamespace(item_by_id={"m1": item})

    result = get_mail(None, namespace, entry_id="m1", include_body=False)

    assert "body" not in result


def test_get_mail_lists_attachments():
    from outlook_classic_cli.client.mail import get_mail

    item = FakeMailItem("m1", attachments=[FakeAttachment("a.txt"), FakeAttachment("b.txt")])
    namespace = FakeNamespace(item_by_id={"m1": item})

    result = get_mail(None, namespace, entry_id="m1")

    assert len(result["attachments"]) == 2
    assert result["attachments"][0]["filename"] == "a.txt"


def test_get_mail_headers_disconnect_error_propagates():
    from outlook_classic_cli.client.mail import get_mail_headers

    class DisconnectError(Exception):
        pass

    exc = DisconnectError()
    exc.args = (0x800706BA, "RPC server unavailable", None, None)

    class RaisingAccessor:
        def GetProperty(self, _proptag):
            raise exc

    item = FakeMailItem("m1")
    item.PropertyAccessor = RaisingAccessor()
    namespace = FakeNamespace(item_by_id={"m1": item})

    with pytest.raises(DisconnectError):
        get_mail_headers(None, namespace, entry_id="m1")


# ---------------------------------------------------------------------------
# send_mail / edit_draft / send_draft
# ---------------------------------------------------------------------------


def test_send_mail_sends_with_all_fields(tmp_path):
    from outlook_classic_cli.client.mail import send_mail

    attachment_path = tmp_path / "file.txt"
    attachment_path.write_text("content")

    created = {}

    class FakeOutlook:
        def CreateItem(self, _kind):
            item = FakeMailItem("new-mail")
            created["item"] = item
            return item

    result = send_mail(
        FakeOutlook(),
        None,
        to=["bob@example.com"],
        subject="Hi",
        body="Hello",
        cc=["c@example.com"],
        bcc=["d@example.com"],
        attachments=[str(attachment_path)],
        importance="high",
    )

    assert result["status"] == "sent"
    assert created["item"].sent_flag is True
    assert created["item"].To == "bob@example.com"
    assert created["item"].CC == "c@example.com"
    assert len(created["item"].Attachments) == 1


def test_send_mail_html_save_only():
    from outlook_classic_cli.client.mail import send_mail

    class FakeOutlook:
        def CreateItem(self, _kind):
            return FakeMailItem("draft-1")

    result = send_mail(
        FakeOutlook(), None, to=["bob@example.com"], subject="Hi", body="<b>Hello</b>", html=True, save_only=True
    )

    assert result["status"] == "saved_to_drafts"


def test_edit_draft_updates_fields():
    from outlook_classic_cli.client.mail import edit_draft

    draft = FakeMailItem("d1", subject="Old")
    namespace = FakeNamespace(item_by_id={"d1": draft})

    result = edit_draft(None, namespace, entry_id="d1", subject="New", to=["x@example.com"], body="updated")

    assert result["status"] == "saved_to_drafts"
    assert draft.Subject == "New"
    assert draft.To == "x@example.com"
    assert draft.saved is True


def test_edit_draft_rejects_non_mail_item():
    from outlook_classic_cli.client.mail import edit_draft
    from outlook_classic_cli.errors import OutlookError

    draft = FakeMailItem("d1", klass=48)
    namespace = FakeNamespace(item_by_id={"d1": draft})

    with pytest.raises(OutlookError):
        edit_draft(None, namespace, entry_id="d1", subject="New")


def test_edit_draft_rejects_already_sent():
    from outlook_classic_cli.client.mail import edit_draft
    from outlook_classic_cli.errors import OutlookError

    draft = FakeMailItem("d1", sent=True)
    namespace = FakeNamespace(item_by_id={"d1": draft})

    with pytest.raises(OutlookError):
        edit_draft(None, namespace, entry_id="d1", subject="New")


def test_edit_draft_html_body():
    from outlook_classic_cli.client.mail import edit_draft

    draft = FakeMailItem("d1")
    namespace = FakeNamespace(item_by_id={"d1": draft})

    edit_draft(None, namespace, entry_id="d1", body="<p>hi</p>", html=True, importance="low")

    assert draft.HTMLBody == "<p>hi</p>"


def test_send_draft_success():
    from outlook_classic_cli.client.mail import send_draft

    draft = FakeMailItem("d1", subject="Ready")
    namespace = FakeNamespace(item_by_id={"d1": draft})

    result = send_draft(None, namespace, entry_id="d1")

    assert result == {"status": "sent", "entry_id": "d1", "subject": "Ready"}
    assert draft.sent_flag is True


def test_send_draft_rejects_non_mail():
    from outlook_classic_cli.client.mail import send_draft
    from outlook_classic_cli.errors import OutlookError

    draft = FakeMailItem("d1", klass=48)
    namespace = FakeNamespace(item_by_id={"d1": draft})

    with pytest.raises(OutlookError):
        send_draft(None, namespace, entry_id="d1")


def test_send_draft_rejects_already_sent():
    from outlook_classic_cli.client.mail import send_draft
    from outlook_classic_cli.errors import OutlookError

    draft = FakeMailItem("d1", sent=True)
    namespace = FakeNamespace(item_by_id={"d1": draft})

    with pytest.raises(OutlookError):
        send_draft(None, namespace, entry_id="d1")


# ---------------------------------------------------------------------------
# reply_mail / forward_mail
# ---------------------------------------------------------------------------


def test_reply_mail_sends_reply_to_sender():
    from outlook_classic_cli.client.mail import reply_mail

    original = FakeMailItem("m1", subject="Original")
    namespace = FakeNamespace(item_by_id={"m1": original})

    result = reply_mail(None, namespace, entry_id="m1", body="Thanks!")

    assert result["status"] == "sent"
    assert result["reply_all"] is False
    assert result["in_reply_to"] == "m1"


def test_reply_mail_reply_all_html_save_only():
    from outlook_classic_cli.client.mail import reply_mail

    original = FakeMailItem("m1", subject="Original")
    namespace = FakeNamespace(item_by_id={"m1": original})

    result = reply_mail(
        None, namespace, entry_id="m1", body="<p>Thanks!</p>", reply_all=True, html=True, save_only=True
    )

    assert result["status"] == "saved_to_drafts"
    assert result["reply_all"] is True


def test_reply_mail_with_attachments(tmp_path):
    from outlook_classic_cli.client.mail import reply_mail

    attachment_path = tmp_path / "att.txt"
    attachment_path.write_text("x")

    original = FakeMailItem("m1")
    namespace = FakeNamespace(item_by_id={"m1": original})

    result = reply_mail(None, namespace, entry_id="m1", body="ok", attachments=[str(attachment_path)])

    assert result["status"] == "sent"


def test_forward_mail_sends():
    from outlook_classic_cli.client.mail import forward_mail

    original = FakeMailItem("m1", subject="Original")
    namespace = FakeNamespace(item_by_id={"m1": original})

    result = forward_mail(None, namespace, entry_id="m1", to=["c@example.com"], body="fyi")

    assert result["status"] == "sent"
    assert result["to"] == ["c@example.com"]


def test_forward_mail_html_cc_save_only():
    from outlook_classic_cli.client.mail import forward_mail

    original = FakeMailItem("m1", subject="Original")
    namespace = FakeNamespace(item_by_id={"m1": original})

    result = forward_mail(
        None,
        namespace,
        entry_id="m1",
        to=["c@example.com"],
        cc=["d@example.com"],
        body="<p>fyi</p>",
        html=True,
        save_only=True,
    )

    assert result["status"] == "saved_to_drafts"


def test_forward_mail_no_body():
    from outlook_classic_cli.client.mail import forward_mail

    original = FakeMailItem("m1")
    namespace = FakeNamespace(item_by_id={"m1": original})

    result = forward_mail(None, namespace, entry_id="m1", to=["c@example.com"])

    assert result["status"] == "sent"


# ---------------------------------------------------------------------------
# move_mail / delete_mail / mark_mail
# ---------------------------------------------------------------------------


def test_move_mail_moves_to_target_folder():
    from outlook_classic_cli.client.mail import move_mail
    from outlook_classic_cli.constants import OL_FOLDER_SENT

    item = FakeMailItem("m1")
    target_folder = FakeFolder(name="Sent Items")
    namespace = FakeNamespace(
        item_by_id={"m1": item}, folders_by_id={OL_FOLDER_SENT: target_folder}
    )

    result = move_mail(None, namespace, entry_id="m1", target_folder="sent")

    assert result["status"] == "moved"
    assert result["folder"] == "Sent Items"
    assert item.moved_to is target_folder


def test_delete_mail_deletes_item():
    from outlook_classic_cli.client.mail import delete_mail

    item = FakeMailItem("m1", subject="Bye")
    namespace = FakeNamespace(item_by_id={"m1": item})

    result = delete_mail(None, namespace, entry_id="m1")

    assert result == {"status": "deleted", "subject": "Bye", "entry_id": "m1"}
    assert item.deleted is True


def test_mark_mail_updates_read_and_flag():
    from outlook_classic_cli.client.mail import mark_mail

    item = FakeMailItem("m1", unread=True, flag_status=0)
    namespace = FakeNamespace(item_by_id={"m1": item})

    result = mark_mail(None, namespace, entry_id="m1", read=True, flagged=True)

    assert result["unread"] is False
    assert result["flagged"] is True
    assert item.saved is True


def test_mark_mail_no_changes_when_none_passed():
    from outlook_classic_cli.client.mail import mark_mail

    item = FakeMailItem("m1", unread=True, flag_status=2)
    namespace = FakeNamespace(item_by_id={"m1": item})

    result = mark_mail(None, namespace, entry_id="m1")

    assert result["unread"] is True
    assert result["flagged"] is True


# ---------------------------------------------------------------------------
# list_attachments / save_attachments
# ---------------------------------------------------------------------------


def test_list_attachments_returns_items():
    from outlook_classic_cli.client.mail import list_attachments

    item = FakeMailItem("m1", attachments=[FakeAttachment("a.pdf", size=500)])
    namespace = FakeNamespace(item_by_id={"m1": item})

    result = list_attachments(None, namespace, entry_id="m1")

    assert result["count"] == 1
    assert result["items"][0] == {"index": 1, "filename": "a.pdf", "size_bytes": 500}


def test_list_attachments_empty():
    from outlook_classic_cli.client.mail import list_attachments

    item = FakeMailItem("m1")
    namespace = FakeNamespace(item_by_id={"m1": item})

    result = list_attachments(None, namespace, entry_id="m1")

    assert result["count"] == 0


def test_save_attachments_saves_all(tmp_path):
    from outlook_classic_cli.client.mail import save_attachments

    item = FakeMailItem("m1", attachments=[FakeAttachment("a.txt"), FakeAttachment("b.txt")])
    namespace = FakeNamespace(item_by_id={"m1": item})

    result = save_attachments(None, namespace, entry_id="m1", output_dir=str(tmp_path))

    assert result["count"] == 2
    assert result["status"] == "saved"


def test_save_attachments_selects_by_index(tmp_path):
    from outlook_classic_cli.client.mail import save_attachments

    item = FakeMailItem("m1", attachments=[FakeAttachment("a.txt"), FakeAttachment("b.txt")])
    namespace = FakeNamespace(item_by_id={"m1": item})

    result = save_attachments(None, namespace, entry_id="m1", output_dir=str(tmp_path), attachment_index=2)

    assert result["count"] == 1
    assert result["files"][0].endswith("b.txt")


def test_save_attachments_index_out_of_range(tmp_path):
    from outlook_classic_cli.client.mail import save_attachments
    from outlook_classic_cli.errors import OutlookError

    item = FakeMailItem("m1", attachments=[FakeAttachment("a.txt")])
    namespace = FakeNamespace(item_by_id={"m1": item})

    with pytest.raises(OutlookError):
        save_attachments(None, namespace, entry_id="m1", output_dir=str(tmp_path), attachment_index=5)


def test_save_attachments_uniquifies_duplicate_filenames(tmp_path):
    from outlook_classic_cli.client.mail import save_attachments

    item = FakeMailItem("m1", attachments=[FakeAttachment("image.png"), FakeAttachment("image.png")])
    namespace = FakeNamespace(item_by_id={"m1": item})

    result = save_attachments(None, namespace, entry_id="m1", output_dir=str(tmp_path))

    assert result["count"] == 2
    names = sorted(os.path.basename(f) for f in result["files"])
    assert names == ["image (1).png", "image.png"]


@pytest.mark.parametrize(
    "filename",
    [
        "",
        ".",
        "..",
        "sub\\dir.txt",
        "sub/dir.txt",
        "C:evil.txt",
        "CON.txt",
        "com1.txt",
    ],
)
def test_save_attachments_rejects_unsafe_filenames(tmp_path, filename):
    from outlook_classic_cli.client.mail import save_attachments
    from outlook_classic_cli.errors import OutlookError

    item = FakeMailItem("m1", attachments=[FakeAttachment(filename)])
    namespace = FakeNamespace(item_by_id={"m1": item})

    with pytest.raises(OutlookError):
        save_attachments(None, namespace, entry_id="m1", output_dir=str(tmp_path))
