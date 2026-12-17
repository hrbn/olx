"""Calendar endpoints — mirrors the ``ol calendar`` CLI command group."""

from __future__ import annotations

from typing import Optional

from fastapi import APIRouter, Depends, Request

from outlook_classic_cli.client import calendar as calendar_client
from outlook_classic_cli.server.auth import require_api_key
from outlook_classic_cli.server.dispatch import run_op
from outlook_classic_cli.server.schemas import EventCreateRequest, EventRespondRequest, EventUpdateRequest
from outlook_classic_cli.server.worker import get_worker

router = APIRouter(prefix="/calendar", tags=["calendar"], dependencies=[Depends(require_api_key)])


@router.get("")
async def list_events(
    request: Request,
    start: Optional[str] = None,
    end: Optional[str] = None,
    limit: int = 50,
    include_recurrences: bool = True,
):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: calendar_client.list_events(
            outlook, ns, start=start, end=end, limit=limit, include_recurrences=include_recurrences
        ),
    )


@router.get("/freebusy")
async def free_busy(request: Request, email: str, start: str, days: int = 1, interval_minutes: int = 30):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: calendar_client.get_free_busy(
            outlook, ns, email=email, start=start, days=days, interval_minutes=interval_minutes
        ),
    )


@router.get("/{entry_id}")
async def get_event(request: Request, entry_id: str):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: calendar_client.get_event(outlook, ns, entry_id=entry_id))


@router.post("")
async def create_event(request: Request, body: EventCreateRequest):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: calendar_client.create_event(
            outlook, ns, subject=body.subject, start=body.start, end=body.end, location=body.location,
            body=body.body, attendees=body.attendees, is_online_meeting=body.is_online_meeting,
            reminder_minutes=body.reminder_minutes, recurrence=body.recurrence,
        ),
    )


@router.patch("/{entry_id}")
async def update_event(request: Request, entry_id: str, body: EventUpdateRequest):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: calendar_client.update_event(
            outlook, ns, entry_id=entry_id, subject=body.subject, start=body.start, end=body.end,
            location=body.location, body=body.body,
        ),
    )


@router.delete("/{entry_id}")
async def delete_event(request: Request, entry_id: str):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: calendar_client.delete_event(outlook, ns, entry_id=entry_id))


@router.post("/{entry_id}/respond")
async def respond_event(request: Request, entry_id: str, body: EventRespondRequest):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: calendar_client.respond_event(
            outlook, ns, entry_id=entry_id, response=body.response.value, send_response=body.send_response
        ),
    )
