"""Contacts endpoints — mirrors the ``ol contacts`` CLI command group."""

from __future__ import annotations

from fastapi import APIRouter, Depends, Request

from outlook_classic_cli.client import contacts as contacts_client
from outlook_classic_cli.server.auth import require_api_key
from outlook_classic_cli.server.dispatch import run_op
from outlook_classic_cli.server.worker import get_worker

router = APIRouter(prefix="/contacts", tags=["contacts"], dependencies=[Depends(require_api_key)])


@router.get("")
async def list_contacts(request: Request, limit: int = 50, offset: int = 0):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: contacts_client.list_contacts(outlook, ns, limit=limit, offset=offset))


@router.get("/search")
async def search_contacts(request: Request, query: str, limit: int = 25, include_directory: bool = True):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: contacts_client.search_contacts(
            outlook, ns, query=query, limit=limit, include_directory=include_directory
        ),
    )


@router.get("/resolve")
async def resolve_name(request: Request, name: str):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: contacts_client.resolve_name(outlook, ns, name=name))


@router.get("/{entry_id}")
async def get_contact(request: Request, entry_id: str):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: contacts_client.get_contact(outlook, ns, entry_id=entry_id))
