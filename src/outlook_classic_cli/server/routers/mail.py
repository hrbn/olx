"""Mail endpoints — mirrors the ``ol mail`` CLI command group."""

from __future__ import annotations

from typing import Optional

from fastapi import APIRouter, Depends, Query, Request

from outlook_classic_cli.client import mail as mail_client
from outlook_classic_cli.schemas import SearchScope
from outlook_classic_cli.server.auth import require_api_key
from outlook_classic_cli.server.dispatch import run_op
from outlook_classic_cli.server.schemas import (
    MailDraftEditRequest,
    MailForwardRequest,
    MailMarkRequest,
    MailMoveRequest,
    MailReplyRequest,
    MailSendRequest,
    SaveAttachmentsRequest,
)
from outlook_classic_cli.server.worker import get_worker

router = APIRouter(prefix="/mail", tags=["mail"], dependencies=[Depends(require_api_key)])


@router.get("")
async def list_mails(
    request: Request,
    folder: Optional[str] = "inbox",
    limit: int = 25,
    offset: int = 0,
    unread_only: bool = False,
    since: Optional[str] = None,
    until: Optional[str] = None,
    from_address: Optional[str] = None,
):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: mail_client.list_mails(
            outlook, ns, folder=folder, limit=limit, offset=offset,
            unread_only=unread_only, since=since, until=until, from_address=from_address,
        ),
    )


@router.get("/search")
async def search_mails(
    request: Request,
    query: str,
    folder: Optional[str] = "inbox",
    limit: int = 25,
    scope: SearchScope = SearchScope.SUBJECT_BODY,
):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: mail_client.search_mails(
            outlook, ns, query=query, folder=folder, limit=limit, scope=scope.value
        ),
    )


@router.get("/{entry_id}")
async def get_mail(
    request: Request,
    entry_id: str,
    include_body: bool = True,
    include_html: bool = False,
    max_body_chars: int = 10000,
):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: mail_client.get_mail(
            outlook, ns, entry_id=entry_id, include_body=include_body,
            include_html=include_html, max_body_chars=max_body_chars,
        ),
    )


@router.get("/{entry_id}/headers")
async def get_mail_headers(
    request: Request, entry_id: str, keys: Optional[list[str]] = Query(default=None)
):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: mail_client.get_mail_headers(outlook, ns, entry_id=entry_id, header_keys=keys),
    )


@router.get("/{entry_id}/thread")
async def get_thread(request: Request, entry_id: str, folder: Optional[str] = None):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: mail_client.get_conversation_thread(outlook, ns, entry_id=entry_id, folder=folder),
    )


@router.post("/send")
async def send_mail(request: Request, body: MailSendRequest):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: mail_client.send_mail(
            outlook, ns, to=body.to, subject=body.subject, body=body.body, cc=body.cc,
            bcc=body.bcc, html=body.html, attachments=body.attachments,
            importance=body.importance.value, save_only=body.save_only,
        ),
    )


@router.post("/{entry_id}/reply")
async def reply_mail(request: Request, entry_id: str, body: MailReplyRequest):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: mail_client.reply_mail(
            outlook, ns, entry_id=entry_id, body=body.body, reply_all=body.reply_all,
            html=body.html, attachments=body.attachments, save_only=body.save_only,
        ),
    )


@router.post("/{entry_id}/forward")
async def forward_mail(request: Request, entry_id: str, body: MailForwardRequest):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: mail_client.forward_mail(
            outlook, ns, entry_id=entry_id, to=body.to, body=body.body, cc=body.cc,
            html=body.html, save_only=body.save_only,
        ),
    )


@router.post("/{entry_id}/move")
async def move_mail(request: Request, entry_id: str, body: MailMoveRequest):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: mail_client.move_mail(outlook, ns, entry_id=entry_id, target_folder=body.target_folder),
    )


@router.delete("/{entry_id}")
async def delete_mail(request: Request, entry_id: str):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: mail_client.delete_mail(outlook, ns, entry_id=entry_id))


@router.patch("/{entry_id}/mark")
async def mark_mail(request: Request, entry_id: str, body: MailMarkRequest):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: mail_client.mark_mail(outlook, ns, entry_id=entry_id, read=body.read, flagged=body.flagged),
    )


@router.get("/{entry_id}/attachments")
async def list_attachments(request: Request, entry_id: str):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: mail_client.list_attachments(outlook, ns, entry_id=entry_id))


@router.post("/{entry_id}/attachments/save")
async def save_attachments(request: Request, entry_id: str, body: SaveAttachmentsRequest):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: mail_client.save_attachments(
            outlook, ns, entry_id=entry_id, output_dir=body.output_dir, attachment_index=body.attachment_index
        ),
    )


@router.patch("/drafts/{entry_id}")
async def edit_draft(request: Request, entry_id: str, body: MailDraftEditRequest):
    worker = get_worker(request)
    importance = body.importance.value if body.importance is not None else None
    return await run_op(
        worker,
        lambda outlook, ns: mail_client.edit_draft(
            outlook, ns, entry_id=entry_id, to=body.to, subject=body.subject, body=body.body,
            cc=body.cc, bcc=body.bcc, html=body.html, attachments=body.attachments, importance=importance,
        ),
    )


@router.post("/drafts/{entry_id}/send")
async def send_draft(request: Request, entry_id: str):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: mail_client.send_draft(outlook, ns, entry_id=entry_id))
