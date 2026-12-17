"""Mail COM operations."""

from __future__ import annotations

import datetime as dt
from email.parser import Parser
from email.policy import default
import ntpath
import os
from typing import Any

from outlook_classic_cli.client.folders import _safe_get, get_item_by_id, resolve_folder
from outlook_classic_cli.constants import (
    IMPORTANCE_MAP,
    OL_CLASS_MAIL,
    OL_CLASS_MEETING_REQUEST,
    OL_FORMAT_HTML,
    OL_FORMAT_PLAIN,
    OL_IMPORTANCE_NORMAL,
    OL_MAIL_ITEM,
)
from outlook_classic_cli.errors import OutlookError, is_disconnect_error
from outlook_classic_cli.schemas import SearchScope
from outlook_classic_cli.utils.formatting import from_iso, to_iso, truncate
from outlook_classic_cli.utils.paths import validate_attachment_path, validate_output_dir
from outlook_classic_cli.utils.safety import safe_dasl

WINDOWS_RESERVED_DEVICE_NAMES = {"CON", "PRN", "AUX", "NUL", "CLOCK$"} | {
    f"COM{i}" for i in range(1, 10)
} | {f"LPT{i}" for i in range(1, 10)}

# PR_SENDER_SMTP_ADDRESS — unlike urn:schemas:httpmail:fromemail, this
# holds the real SMTP address even for Exchange senders (whose fromemail
# is an EX:/O=... distinguished name).
SMTP_PROPTAG = "http://schemas.microsoft.com/mapi/proptag/0x5D02001F"
TRANSPORT_HEADERS_UNICODE_PROPTAG = (
    "http://schemas.microsoft.com/mapi/proptag/0x007D001F"
)
TRANSPORT_HEADERS_ANSI_PROPTAG = (
    "http://schemas.microsoft.com/mapi/proptag/0x007D001E"
)


def parse_header_keys(raw_headers: str) -> list[str]:
    message = Parser(policy=default).parsestr(raw_headers, headersonly=True)
    header_keys: list[str] = []
    seen_keys: set[str] = set()
    for header_key in message.keys():
        normalized_key = header_key.lower()
        if normalized_key in seen_keys:
            continue
        seen_keys.add(normalized_key)
        header_keys.append(header_key)
    return header_keys


def parse_requested_headers(
    raw_headers: str, requested_header_keys: list[str]
) -> dict[str, list[str]]:
    message = Parser(policy=default).parsestr(raw_headers, headersonly=True)
    headers_by_key: dict[str, list[str]] = {}
    for requested_header_key in requested_header_keys:
        header_key = requested_header_key.strip()
        if not header_key:
            continue
        headers_by_key[header_key] = [
            str(header_value) for header_value in message.get_all(header_key, [])
        ]
    return headers_by_key


def split_search_words(query: str) -> tuple[str, list[str]]:
    """Split a search query into (anchor, remaining_words), lowercased.

    The anchor is the longest word — the most selective term to push
    down into the DASL Restrict. The remaining words are verified in
    Python per item, because DASL can't reliably AND two LIKEs on the
    same property (verified live: it returns zero rows).
    """
    words = [w.lower() for w in query.split() if w]
    if not words:
        return query.lower(), []
    anchor = max(words, key=len)
    remaining = list(words)
    remaining.remove(anchor)
    return anchor, remaining


def _search_haystack(item: Any, scope: str) -> str:
    if scope == SearchScope.SUBJECT:
        fields = ("Subject",)
    elif scope == SearchScope.SENDER:
        fields = ("SenderName", "SenderEmailAddress")
    else:  # subject_body
        fields = ("Subject", "Body")
    return " ".join(str(_safe_get(item, f, "") or "") for f in fields).lower()


def _mail_summary(item: Any) -> dict[str, Any]:
    attachments = _safe_get(item, "Attachments")
    return {
        "entry_id": _safe_get(item, "EntryID"),
        "subject": _safe_get(item, "Subject", ""),
        "from": _safe_get(item, "SenderName"),
        "from_address": _safe_get(item, "SenderEmailAddress"),
        "to": _safe_get(item, "To", ""),
        "received": to_iso(_safe_get(item, "ReceivedTime")),
        "unread": bool(_safe_get(item, "UnRead", False)),
        "flagged": _safe_get(item, "FlagStatus") == 2,  # olFlagMarked
        "has_attachments": attachments.Count > 0 if attachments else False,
        "importance": _safe_get(item, "Importance"),
        "preview": truncate(_safe_get(item, "Body", ""), 200),
    }


def _mail_full(
    item: Any,
    include_body: bool = True,
    include_html: bool = False,
    max_body_chars: int = 10000,
) -> dict[str, Any]:
    attachments = []
    if _safe_get(item, "Attachments"):
        for i, att in enumerate(item.Attachments, start=1):
            attachments.append(
                {
                    "index": i,
                    "filename": att.FileName,
                    "size_bytes": _safe_get(att, "Size"),
                }
            )
    result = {
        "entry_id": _safe_get(item, "EntryID"),
        "conversation_id": _safe_get(item, "ConversationID"),
        "subject": _safe_get(item, "Subject", ""),
        "from": _safe_get(item, "SenderName"),
        "from_address": _safe_get(item, "SenderEmailAddress"),
        "to": _safe_get(item, "To", ""),
        "cc": _safe_get(item, "CC", ""),
        "bcc": _safe_get(item, "BCC", ""),
        "received": to_iso(_safe_get(item, "ReceivedTime")),
        "sent": to_iso(_safe_get(item, "SentOn")),
        "unread": bool(_safe_get(item, "UnRead", False)),
        "flagged": _safe_get(item, "FlagStatus") == 2,  # olFlagMarked
        "importance": _safe_get(item, "Importance"),
        "categories": _safe_get(item, "Categories", ""),
        "attachments": attachments,
    }
    if include_body:
        body = _safe_get(item, "Body", "") or ""
        if max_body_chars and len(body) > max_body_chars:
            result["body"] = body[:max_body_chars].rstrip()
            result["body_truncated"] = True
            result["body_total_chars"] = len(body)
        else:
            result["body"] = body
    if include_html:
        # Full HTML of a styled corporate mail easily runs to tens of
        # kilobytes — only fetch when explicitly asked for.
        result["html_body"] = _safe_get(item, "HTMLBody", "")
    return result


def list_mails(
    outlook: Any,
    namespace: Any,
    *,
    folder: str | None = "inbox",
    limit: int = 25,
    offset: int = 0,
    unread_only: bool = False,
    since: str | None = None,
    until: str | None = None,
    from_address: str | None = None,
) -> dict[str, Any]:
    f = resolve_folder(namespace, folder)
    items = f.Items
    items.Sort("[ReceivedTime]", True)

    clauses: list[str] = []
    if unread_only:
        clauses.append("[UnRead] = True")
    since_dt = from_iso(since)
    until_dt = from_iso(until)
    # Jet filter dates must be 12-hour + AM/PM; %H with %p would emit
    # e.g. "14:30 PM", which Outlook misparses for afternoon times.
    if since_dt:
        clauses.append(f"[ReceivedTime] >= '{since_dt.strftime('%m/%d/%Y %I:%M %p')}'")
    if until_dt:
        clauses.append(f"[ReceivedTime] <= '{until_dt.strftime('%m/%d/%Y %I:%M %p')}'")

    if clauses:
        items = items.Restrict(" AND ".join(clauses))

    from_lower = from_address.lower() if from_address else None
    results: list[dict[str, Any]] = []
    skipped = 0
    for item in items:
        cls = _safe_get(item, "Class")
        if cls not in (OL_CLASS_MAIL, OL_CLASS_MEETING_REQUEST):
            continue
        if from_lower:
            sender = (_safe_get(item, "SenderEmailAddress") or "").lower()
            if from_lower not in sender:
                continue
        if skipped < offset:
            skipped += 1
            continue
        results.append(_mail_summary(item))
        if len(results) >= limit:
            break

    return {
        "folder": f.Name,
        "count": len(results),
        "offset": offset,
        "limit": limit,
        "items": results,
        "has_more": len(results) == limit,
        "next_offset": offset + len(results) if len(results) == limit else None,
    }


def search_mails(
    outlook: Any,
    namespace: Any,
    *,
    query: str,
    folder: str | None = "inbox",
    limit: int = 25,
    scope: str = "subject_body",
) -> dict[str, Any]:
    f = resolve_folder(namespace, folder)
    items = f.Items
    items.Sort("[ReceivedTime]", True)

    # Multi-word queries: Restrict on the most selective word, then
    # require the remaining words per item in Python (see
    # split_search_words for why DASL can't do the AND itself).
    remaining: list[str] = []
    if scope == SearchScope.DASL:
        # Caller is explicitly passing a raw DASL filter; don't mangle it.
        filtered = items.Restrict(query)
    else:
        anchor, remaining = split_search_words(query)
        esc = safe_dasl(anchor)
        if scope == SearchScope.SUBJECT:
            filtered = items.Restrict(
                f"@SQL=\"urn:schemas:httpmail:subject\" LIKE '%{esc}%'"
            )
        elif scope == SearchScope.SENDER:
            filtered = items.Restrict(
                f"@SQL=(\"urn:schemas:httpmail:fromemail\" LIKE '%{esc}%' OR "
                f"\"urn:schemas:httpmail:fromname\" LIKE '%{esc}%' OR "
                f"\"{SMTP_PROPTAG}\" LIKE '%{esc}%')"
            )
        else:  # subject_body
            filtered = items.Restrict(
                f"@SQL=(\"urn:schemas:httpmail:subject\" LIKE '%{esc}%' OR "
                f"\"urn:schemas:httpmail:textdescription\" LIKE '%{esc}%')"
            )

    results: list[dict[str, Any]] = []
    for item in filtered:
        cls = _safe_get(item, "Class")
        if cls not in (OL_CLASS_MAIL, OL_CLASS_MEETING_REQUEST):
            continue
        if remaining:
            haystack = _search_haystack(item, scope)
            if not all(word in haystack for word in remaining):
                continue
        results.append(_mail_summary(item))
        if len(results) >= limit:
            break

    return {
        "query": query,
        "scope": scope,
        "folder": f.Name,
        "count": len(results),
        "items": results,
    }


def get_mail(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    include_body: bool = True,
    include_html: bool = False,
    max_body_chars: int = 10000,
) -> dict[str, Any]:
    return _mail_full(
        get_item_by_id(namespace, entry_id),
        include_body=include_body,
        include_html=include_html,
        max_body_chars=max_body_chars,
    )


def get_mail_headers(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    header_keys: list[str] | None = None,
) -> dict[str, Any]:
    item = get_item_by_id(namespace, entry_id)
    accessor = item.PropertyAccessor
    raw_headers = ""
    for proptag in (
        TRANSPORT_HEADERS_UNICODE_PROPTAG,
        TRANSPORT_HEADERS_ANSI_PROPTAG,
    ):
        try:
            raw_headers = accessor.GetProperty(proptag) or ""
            if raw_headers:
                break
        except Exception as exc:
            if is_disconnect_error(exc):
                raise
            continue

    if header_keys is None:
        return {
            "entry_id": _safe_get(item, "EntryID"),
            "header_keys": parse_header_keys(raw_headers),
        }
    return {
        "entry_id": _safe_get(item, "EntryID"),
        "headers": parse_requested_headers(raw_headers, header_keys),
    }


def get_conversation_thread(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    folder: str | None = None,
) -> dict[str, Any]:
    """Fetch every message in the anchor mail's conversation thread.

    Uses ``MailItem.GetConversation()`` when available, which spans every
    folder in the mailbox (Inbox, Sent Items, etc.) — the actual value
    over a same-folder search. Falls back to a same-folder ConversationID
    match (``scope: "folder"``) when conversation view isn't available,
    e.g. on some non-Exchange accounts; callers should treat that result
    as narrower than the true conversation.
    """
    anchor = get_item_by_id(namespace, entry_id)

    try:
        conversation = anchor.GetConversation()
    except Exception:
        conversation = None

    items: list[Any] = []
    scope = "conversation"
    if conversation is not None:
        stack = list(conversation.GetRootItems())
        while stack:
            node = stack.pop()
            items.append(node)
            stack.extend(list(conversation.GetChildren(node)))
    else:
        scope = "folder"
        conversation_id = _safe_get(anchor, "ConversationID")
        search_folder = resolve_folder(namespace, folder) if folder else _safe_get(anchor, "Parent")
        if conversation_id and search_folder is not None:
            items = list(
                search_folder.Items.Restrict(f"[ConversationID] = '{safe_dasl(conversation_id)}'")
            )
        else:
            items = [anchor]

    items = [item for item in items if _safe_get(item, "Class") in (OL_CLASS_MAIL, OL_CLASS_MEETING_REQUEST)]

    def sort_key(item: Any) -> dt.datetime:
        value = _safe_get(item, "ReceivedTime") or _safe_get(item, "SentOn")
        if value is None:
            return dt.datetime.min
        try:
            return value.replace(tzinfo=None)
        except AttributeError:
            return dt.datetime.min

    items.sort(key=sort_key)

    return {
        "anchor_entry_id": entry_id,
        "scope": scope,
        "count": len(items),
        "items": [_mail_summary(item) for item in items],
    }


def send_mail(
    outlook: Any,
    namespace: Any,
    *,
    to: list[str],
    subject: str,
    body: str,
    cc: list[str] | None = None,
    bcc: list[str] | None = None,
    html: bool = False,
    attachments: list[str] | None = None,
    importance: str = "normal",
    save_only: bool = False,
) -> dict[str, Any]:
    mail = outlook.CreateItem(OL_MAIL_ITEM)
    mail.To = "; ".join(to)
    if cc:
        mail.CC = "; ".join(cc)
    if bcc:
        mail.BCC = "; ".join(bcc)
    mail.Subject = subject
    if html:
        mail.BodyFormat = OL_FORMAT_HTML
        mail.HTMLBody = body
    else:
        mail.BodyFormat = OL_FORMAT_PLAIN
        mail.Body = body
    mail.Importance = IMPORTANCE_MAP.get(importance.lower(), OL_IMPORTANCE_NORMAL)

    for raw_path in attachments or []:
        mail.Attachments.Add(validate_attachment_path(raw_path))

    if save_only:
        mail.Save()
        return {
            "status": "saved_to_drafts",
            "entry_id": mail.EntryID,
            "subject": mail.Subject,
        }

    mail.Send()
    return {
        "status": "sent",
        "to": to,
        "cc": cc or [],
        "bcc": bcc or [],
        "subject": subject,
    }


def edit_draft(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    to: list[str] | None = None,
    subject: str | None = None,
    body: str | None = None,
    cc: list[str] | None = None,
    bcc: list[str] | None = None,
    html: bool = False,
    attachments: list[str] | None = None,
    importance: str | None = None,
) -> dict[str, Any]:
    """Update fields on an existing draft and re-save it.

    Only the fields you pass are changed; omitted fields keep their
    current values. Recipient lists (``to``/``cc``/``bcc``) replace the
    draft's existing recipients wholesale, while ``attachments`` are
    added on top of any already present.
    """
    draft = get_item_by_id(namespace, entry_id)
    if _safe_get(draft, "Class") != OL_CLASS_MAIL:
        raise OutlookError(f"Item '{entry_id}' is not a mail draft.")
    if _safe_get(draft, "Sent", False):
        raise OutlookError(
            f"Item '{entry_id}' has already been sent and cannot be edited."
        )

    if to is not None:
        draft.To = "; ".join(to)
    if cc is not None:
        draft.CC = "; ".join(cc)
    if bcc is not None:
        draft.BCC = "; ".join(bcc)
    if subject is not None:
        draft.Subject = subject
    if body is not None:
        if html:
            draft.BodyFormat = OL_FORMAT_HTML
            draft.HTMLBody = body
        else:
            draft.BodyFormat = OL_FORMAT_PLAIN
            draft.Body = body
    if importance is not None:
        draft.Importance = IMPORTANCE_MAP.get(
            importance.lower(), OL_IMPORTANCE_NORMAL
        )
    for raw_path in attachments or []:
        draft.Attachments.Add(validate_attachment_path(raw_path))

    draft.Save()
    return {
        "status": "saved_to_drafts",
        "entry_id": draft.EntryID,
        "subject": draft.Subject,
    }


def send_draft(outlook: Any, namespace: Any, *, entry_id: str) -> dict[str, Any]:
    """Send an existing draft as-is by EntryID."""
    draft = get_item_by_id(namespace, entry_id)
    if _safe_get(draft, "Class") != OL_CLASS_MAIL:
        raise OutlookError(f"Item '{entry_id}' is not a mail draft.")
    if _safe_get(draft, "Sent", False):
        raise OutlookError(f"Item '{entry_id}' has already been sent.")

    # Cache the subject BEFORE Send(): once sent, the underlying COM object
    # has effectively moved from Drafts to Sent Items and reading any of its
    # properties raises a "item has been moved or deleted" COM error. See
    # reply_mail for the full rationale.
    draft_subject = draft.Subject
    draft.Send()
    return {"status": "sent", "entry_id": entry_id, "subject": draft_subject}


def reply_mail(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    body: str,
    reply_all: bool = False,
    html: bool = False,
    attachments: list[str] | None = None,
    save_only: bool = False,
) -> dict[str, Any]:
    original = get_item_by_id(namespace, entry_id)
    reply = original.ReplyAll() if reply_all else original.Reply()
    if html:
        reply.BodyFormat = OL_FORMAT_HTML
        reply.HTMLBody = body + (reply.HTMLBody or "")
    else:
        reply.Body = body + "\n\n" + (reply.Body or "")
    for raw_path in attachments or []:
        reply.Attachments.Add(validate_attachment_path(raw_path))

    if save_only:
        reply.Save()
        return {
            "status": "saved_to_drafts",
            "entry_id": reply.EntryID,
            "reply_all": reply_all,
            "in_reply_to": entry_id,
            "subject": reply.Subject,
        }

    # Cache properties BEFORE Send(): once the reply is sent, the underlying
    # COM object has effectively moved from Drafts to Sent Items and reading
    # any of its properties raises a "item has been moved or deleted" COM
    # error. Surfacing that as a failure causes upstream AI agents to retry
    # and send duplicates, even though the original Send() succeeded.
    reply_subject = reply.Subject
    reply.Send()
    return {
        "status": "sent",
        "reply_all": reply_all,
        "in_reply_to": entry_id,
        "subject": reply_subject,
    }


def forward_mail(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    to: list[str],
    body: str = "",
    cc: list[str] | None = None,
    html: bool = False,
    save_only: bool = False,
) -> dict[str, Any]:
    original = get_item_by_id(namespace, entry_id)
    fwd = original.Forward()
    fwd.To = "; ".join(to)
    if cc:
        fwd.CC = "; ".join(cc)
    if body:
        if html:
            fwd.BodyFormat = OL_FORMAT_HTML
            fwd.HTMLBody = body + (fwd.HTMLBody or "")
        else:
            fwd.Body = body + "\n\n" + (fwd.Body or "")

    if save_only:
        fwd.Save()
        return {
            "status": "saved_to_drafts",
            "entry_id": fwd.EntryID,
            "forwarded": entry_id,
            "to": to,
            "subject": fwd.Subject,
        }

    # Cache properties BEFORE Send(): once the forward is sent, the underlying
    # COM object has effectively moved from Drafts to Sent Items and reading
    # any of its properties raises a "item has been moved or deleted" COM
    # error. Surfacing that as a failure causes upstream AI agents to retry
    # and send duplicates, even though the original Send() succeeded.
    fwd_subject = fwd.Subject
    fwd.Send()
    return {"status": "sent", "forwarded": entry_id, "to": to, "subject": fwd_subject}


def move_mail(outlook: Any, namespace: Any, *, entry_id: str, target_folder: str) -> dict[str, Any]:
    item = get_item_by_id(namespace, entry_id)
    target = resolve_folder(namespace, target_folder)
    moved = item.Move(target)
    return {"status": "moved", "new_entry_id": moved.EntryID, "folder": target.Name}


def delete_mail(outlook: Any, namespace: Any, *, entry_id: str) -> dict[str, Any]:
    item = get_item_by_id(namespace, entry_id)
    subject = _safe_get(item, "Subject", "")
    item.Delete()
    return {"status": "deleted", "subject": subject, "entry_id": entry_id}


def mark_mail(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    read: bool | None = None,
    flagged: bool | None = None,
) -> dict[str, Any]:
    item = get_item_by_id(namespace, entry_id)
    if read is not None:
        item.UnRead = not read
    if flagged is not None:
        item.FlagStatus = 2 if flagged else 0
    item.Save()
    return {
        "status": "updated",
        "entry_id": entry_id,
        "unread": bool(item.UnRead),
        "flagged": item.FlagStatus == 2,
    }


def list_attachments(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
) -> dict[str, Any]:
    item = get_item_by_id(namespace, entry_id)
    items: list[dict[str, Any]] = []
    if _safe_get(item, "Attachments"):
        for i, att in enumerate(item.Attachments, start=1):
            items.append(
                {
                    "index": i,
                    "filename": att.FileName,
                    "size_bytes": _safe_get(att, "Size"),
                }
            )
    return {"entry_id": entry_id, "count": len(items), "items": items}


def save_attachments(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    output_dir: str,
    attachment_index: int | None = None,
) -> dict[str, Any]:
    item = get_item_by_id(namespace, entry_id)
    out_dir = validate_output_dir(output_dir)
    saved: list[str] = []
    attachments = list(item.Attachments)
    if attachment_index is not None:
        if attachment_index < 1 or attachment_index > len(attachments):
            raise OutlookError(
                f"attachment_index {attachment_index} out of range "
                f"(message has {len(attachments)} attachments, 1-indexed)."
            )
        attachments = [attachments[attachment_index - 1]]

    for att in attachments:
        # Sender-controlled filename. Reject anything containing path
        # separators, drive-letter prefixes, dot-only names, or reserved
        # Windows device names. These are signals of a path-traversal
        # attempt by the sender, not legitimate attachments.
        raw_filename = att.FileName or ""
        if not raw_filename or raw_filename in (".", ".."):
            raise OutlookError(f"Attachment has invalid filename: {raw_filename!r}")
        if "\\" in raw_filename or "/" in raw_filename:
            raise OutlookError(
                f"Attachment filename contains path separators "
                f"(rejected for safety): {raw_filename!r}"
            )
        if ":" in raw_filename:
            raise OutlookError(
                f"Attachment filename contains colon "
                f"(rejected for safety): {raw_filename!r}"
            )
        # Defense in depth: basename should be a no-op after the checks
        # above, but use it anyway in case ntpath sees something we missed.
        safe_name = ntpath.basename(raw_filename)
        if safe_name != raw_filename:
            raise OutlookError(
                f"Attachment filename did not normalize cleanly: {raw_filename!r}"
            )
        stem = safe_name.lstrip(".").split(".", 1)[0].upper()
        if stem in WINDOWS_RESERVED_DEVICE_NAMES:
            raise OutlookError(
                f"Attachment has reserved Windows device name: {safe_name!r}"
            )

        # Mails often carry several attachments with the same name (e.g.
        # multiple inline "image.png") — uniquify instead of overwriting.
        target = os.path.join(out_dir, safe_name)
        base, ext = os.path.splitext(safe_name)
        counter = 1
        while os.path.exists(target):
            target = os.path.join(out_dir, f"{base} ({counter}){ext}")
            counter += 1
        att.SaveAsFile(target)
        saved.append(target)
    return {
        "status": "saved",
        "count": len(saved),
        "files": saved,
        "output_dir": out_dir,
    }
