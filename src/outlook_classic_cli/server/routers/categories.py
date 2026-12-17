"""Category endpoints — mirrors the ``ol categories`` CLI command group."""

from __future__ import annotations

from fastapi import APIRouter, Depends, Request

from outlook_classic_cli.client import categories as categories_client
from outlook_classic_cli.server.auth import require_api_key
from outlook_classic_cli.server.dispatch import run_op
from outlook_classic_cli.server.schemas import SetCategoryRequest
from outlook_classic_cli.server.worker import get_worker

router = APIRouter(prefix="/categories", tags=["categories"], dependencies=[Depends(require_api_key)])


@router.get("")
async def list_categories(request: Request):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: categories_client.list_categories(outlook, ns))


@router.post("/set")
async def set_category(request: Request, body: SetCategoryRequest):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: categories_client.set_category(outlook, ns, entry_id=body.entry_id, categories=body.categories),
    )
