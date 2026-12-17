"""Task endpoints — mirrors the ``ol tasks`` CLI command group."""

from __future__ import annotations

from fastapi import APIRouter, Depends, Request

from outlook_classic_cli.client import tasks as tasks_client
from outlook_classic_cli.server.auth import require_api_key
from outlook_classic_cli.server.dispatch import run_op
from outlook_classic_cli.server.schemas import TaskCreateRequest
from outlook_classic_cli.server.worker import get_worker

router = APIRouter(prefix="/tasks", tags=["tasks"], dependencies=[Depends(require_api_key)])


@router.get("")
async def list_tasks(request: Request, limit: int = 50, include_completed: bool = False):
    worker = get_worker(request)
    return await run_op(
        worker, lambda outlook, ns: tasks_client.list_tasks(outlook, ns, limit=limit, include_completed=include_completed)
    )


@router.get("/search")
async def search_tasks(request: Request, query: str, limit: int = 25, include_completed: bool = False):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: tasks_client.search_tasks(
            outlook, ns, query=query, limit=limit, include_completed=include_completed
        ),
    )


@router.post("")
async def create_task(request: Request, body: TaskCreateRequest):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: tasks_client.create_task(
            outlook, ns, subject=body.subject, due_date=body.due_date, body=body.body,
            importance=body.importance.value, reminder=body.reminder,
        ),
    )


@router.get("/{entry_id}")
async def get_task(request: Request, entry_id: str):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: tasks_client.get_task(outlook, ns, entry_id=entry_id))


@router.post("/{entry_id}/complete")
async def complete_task(request: Request, entry_id: str):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: tasks_client.complete_task(outlook, ns, entry_id=entry_id))
