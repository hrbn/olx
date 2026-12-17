"""Delivers webhook events to registered subscriber URLs.

Must be called from the asyncio event loop thread (see ``server/app.py``,
which hops from the COM worker thread via ``call_soon_threadsafe``) so
``asyncio.create_task`` has a running loop to attach to. Delivery itself
runs as a fire-and-forget background task so it never blocks the COM
worker thread that detected the new mail.
"""

from __future__ import annotations

import asyncio
import hashlib
import hmac
import json
import logging
from datetime import datetime, timezone
from typing import Any

import httpx2 as httpx

from outlook_classic_cli.server.webhooks.store import WebhookStore

logger = logging.getLogger("outlook_classic_cli.server.webhooks")

_RETRY_DELAYS_SEC = (0, 2, 8)
_TIMEOUT_SEC = 10.0


def _sign(secret: str, body: bytes) -> str:
    digest = hmac.new(secret.encode("utf-8"), body, hashlib.sha256).hexdigest()
    return f"sha256={digest}"


async def _deliver_once(client: httpx.AsyncClient, url: str, body: bytes, signature: str) -> None:
    response = await client.post(
        url,
        content=body,
        headers={"Content-Type": "application/json", "X-Ol-Signature": signature},
        timeout=_TIMEOUT_SEC,
    )
    response.raise_for_status()


async def _deliver_with_retry(url: str, secret: str, body: bytes) -> None:
    signature = _sign(secret, body)
    last_exc: Exception | None = None
    async with httpx.AsyncClient() as client:
        for attempt, delay in enumerate(_RETRY_DELAYS_SEC):
            if delay:
                await asyncio.sleep(delay)
            try:
                await _deliver_once(client, url, body, signature)
                return
            except Exception as exc:  # noqa: BLE001
                last_exc = exc
                logger.warning(
                    "Webhook delivery to %s failed (attempt %d/%d): %s",
                    url, attempt + 1, len(_RETRY_DELAYS_SEC), exc,
                )
    logger.error(
        "Webhook delivery to %s abandoned after %d attempts: %s",
        url, len(_RETRY_DELAYS_SEC), last_exc,
    )


_background_tasks: set[asyncio.Task] = set()


def dispatch_event(
    store: WebhookStore,
    event: str,
    data: dict[str, Any],
    folders: set[str] | None = None,
) -> None:
    """Fan ``event`` out to every active matching subscription.

    ``folders`` carries the subscription folder specs the event was
    attributed to. It stays out of the delivered payload: it is routing
    metadata about who asked for the event, not a property of the mail.
    """
    payload = {
        "event": event,
        "timestamp": datetime.now(timezone.utc).isoformat(),
        "data": data,
    }
    body = json.dumps(payload, default=str).encode("utf-8")
    for sub in store.list_active_for_event(event, folders):
        task = asyncio.create_task(_deliver_with_retry(sub.url, sub.secret, body))
        _background_tasks.add(task)
        task.add_done_callback(_background_tasks.discard)
