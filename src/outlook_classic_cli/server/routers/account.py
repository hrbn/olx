"""Account endpoints — mirrors the ``ol account`` CLI command group."""

from __future__ import annotations

from fastapi import APIRouter, Depends, Request

from outlook_classic_cli.client import account as account_client
from outlook_classic_cli.server.auth import require_api_key
from outlook_classic_cli.server.dispatch import run_op
from outlook_classic_cli.server.schemas import OpenMailboxRequest, OutOfOfficeRequest
from outlook_classic_cli.server.worker import get_worker

router = APIRouter(prefix="/account", tags=["account"], dependencies=[Depends(require_api_key)])


@router.get("/whoami")
async def whoami(request: Request):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: account_client.whoami(outlook, ns))


@router.get("/mailboxes")
async def list_mailboxes(request: Request):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: account_client.list_mailboxes(outlook, ns))


@router.post("/open-mailbox")
async def open_mailbox(request: Request, body: OpenMailboxRequest):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: account_client.open_shared_mailbox(outlook, ns, email=body.email))


@router.get("/ooo")
async def get_ooo(request: Request):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: account_client.get_out_of_office(outlook, ns))


@router.put("/ooo")
async def set_ooo(request: Request, body: OutOfOfficeRequest):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: account_client.set_out_of_office(outlook, ns, enabled=body.enabled))
