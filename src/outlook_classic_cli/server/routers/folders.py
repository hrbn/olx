"""Folder endpoints — mirrors the ``ol folders`` CLI command group.

Folder identifiers are slash-delimited paths (``Inbox/Projects/Quinn``),
so they're taken as query params rather than path segments to avoid
URL-encoding ambiguity with ``/``.
"""

from __future__ import annotations

from typing import Optional

from fastapi import APIRouter, Depends, Request

from outlook_classic_cli.client import folders as folders_client
from outlook_classic_cli.server.auth import require_api_key
from outlook_classic_cli.server.dispatch import run_op
from outlook_classic_cli.server.schemas import FolderCreateRequest, FolderMoveRequest, FolderRenameRequest
from outlook_classic_cli.server.worker import get_worker

router = APIRouter(prefix="/folders", tags=["folders"], dependencies=[Depends(require_api_key)])


@router.get("")
async def list_folders(request: Request, root: Optional[str] = None, max_depth: int = 4):
    worker = get_worker(request)
    return await run_op(
        worker, lambda outlook, ns: folders_client.list_folders(outlook, ns, root=root, max_depth=max_depth)
    )


@router.post("")
async def create_folder(request: Request, body: FolderCreateRequest):
    worker = get_worker(request)
    return await run_op(
        worker, lambda outlook, ns: folders_client.create_folder(outlook, ns, parent=body.parent, name=body.name)
    )


@router.patch("/rename")
async def rename_folder(request: Request, folder: str, body: FolderRenameRequest):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: folders_client.rename_folder(outlook, ns, folder=folder, new_name=body.new_name),
    )


@router.patch("/move")
async def move_folder(request: Request, folder: str, body: FolderMoveRequest):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: folders_client.move_folder(outlook, ns, folder=folder, target_parent=body.target_parent),
    )


@router.delete("")
async def delete_folder(request: Request, folder: str):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: folders_client.delete_folder(outlook, ns, folder=folder))


@router.post("/empty")
async def empty_folder(request: Request, folder: str):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: folders_client.empty_folder(outlook, ns, folder=folder))
