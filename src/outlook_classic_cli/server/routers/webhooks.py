"""Webhook subscription management endpoints.

Unlike the other routers, these don't touch Outlook/COM at all — they
read and write the SQLite-backed ``WebhookStore`` directly.
"""

from __future__ import annotations

from fastapi import APIRouter, Depends, HTTPException, Request

from outlook_classic_cli.server.auth import require_api_key
from outlook_classic_cli.server.schemas import WebhookCreateRequest
from outlook_classic_cli.server.webhooks.store import WebhookStore

router = APIRouter(prefix="/webhooks", tags=["webhooks"], dependencies=[Depends(require_api_key)])


def _store(request: Request) -> WebhookStore:
    return request.app.state.webhook_store


@router.get("")
async def list_webhooks(request: Request):
    store = _store(request)
    return {"items": [s.to_dict() for s in store.list()]}


@router.post("", status_code=201)
async def create_webhook(request: Request, body: WebhookCreateRequest):
    store = _store(request)
    sub = store.create(url=str(body.url), events=body.events, secret=body.secret, folders=body.folders)
    # The secret is only ever returned here, at creation time — callers
    # must record it to verify X-Ol-Signature on deliveries.
    return sub.to_dict(include_secret=True)


@router.get("/{sub_id}")
async def get_webhook(request: Request, sub_id: str):
    store = _store(request)
    sub = store.get(sub_id)
    if sub is None:
        raise HTTPException(status_code=404, detail="Subscription not found.")
    return sub.to_dict()


@router.delete("/{sub_id}", status_code=204)
async def delete_webhook(request: Request, sub_id: str):
    store = _store(request)
    if not store.delete(sub_id):
        raise HTTPException(status_code=404, detail="Subscription not found.")
