"""Category endpoints — mirrors the ``olx categories`` CLI command group."""

from __future__ import annotations

from fastapi import APIRouter, Depends, Request

from olx.client import categories as categories_client
from olx.server.auth import require_api_key
from olx.server.dispatch import run_op
from olx.server.schemas import SetCategoryRequest
from olx.server.worker import get_worker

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
