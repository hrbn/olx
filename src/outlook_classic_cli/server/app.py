"""FastAPI application factory for the ol HTTP API server."""

from __future__ import annotations

import asyncio
import logging
import os
from contextlib import asynccontextmanager

from fastapi import FastAPI

from outlook_classic_cli.server.errors import register_exception_handlers
from outlook_classic_cli.server.events import NewMailPoller
from outlook_classic_cli.server.routers import (
    account,
    calendar,
    categories,
    contacts,
    folders,
    mail,
    rules,
    tasks,
    webhooks,
)
from outlook_classic_cli.server.webhooks.dispatcher import dispatch_event
from outlook_classic_cli.server.webhooks.store import WebhookStore
from outlook_classic_cli.server.worker import DEFAULT_POLL_INTERVAL_SEC, ComWorker
from outlook_classic_cli.utils.dotenv import load_dotenv

logger = logging.getLogger("outlook_classic_cli.server.app")


def _resolve_poll_interval(poll_interval: float | None) -> float:
    if poll_interval is not None:
        return poll_interval
    raw = os.environ.get("OL_POLL_INTERVAL")
    if raw:
        try:
            return float(raw)
        except ValueError:
            logger.warning(
                "Invalid OL_POLL_INTERVAL=%r, using default %.1fs", raw, DEFAULT_POLL_INTERVAL_SEC
            )
    return DEFAULT_POLL_INTERVAL_SEC


@asynccontextmanager
async def _lifespan(app: FastAPI):
    # Read from app.state (not a closed-over local) so tests can swap in a
    # fake worker/store on app.state before the lifespan runs.
    worker: ComWorker = app.state.worker
    store: WebhookStore = app.state.webhook_store
    loop = asyncio.get_running_loop()

    def notify(event: str, data: dict, folders: set[str]) -> None:
        # Hops from the COM worker thread onto the asyncio loop thread,
        # where dispatch_event's asyncio.create_task calls are valid.
        loop.call_soon_threadsafe(dispatch_event, store, event, data, folders)

    poller = NewMailPoller(notify, watched_folders=store.distinct_folders)

    def on_connected() -> None:
        # Resets the high-water mark so a (re)connect doesn't replay old
        # mail as new; the poll itself runs from the worker's idle loop.
        poller.reset()

    worker.on_connected = on_connected
    worker.on_poll = lambda outlook, namespace: poller.poll(namespace)
    worker.start()
    try:
        yield
    finally:
        worker.stop()


def create_app(db_path: str | None = None, poll_interval: float | None = None) -> FastAPI:
    load_dotenv()

    app = FastAPI(title="ol API", version="0.1.0", lifespan=_lifespan)
    register_exception_handlers(app)

    app.state.webhook_store = WebhookStore(db_path)
    app.state.worker = ComWorker(poll_interval=_resolve_poll_interval(poll_interval))

    @app.get("/health")
    async def health() -> dict:
        worker: ComWorker = app.state.worker
        return {
            "status": "ok" if worker.connected else "degraded",
            "mailbox": worker.mailbox_name,
            "poll_interval": worker.poll_interval,
        }

    app.include_router(mail.router)
    app.include_router(folders.router)
    app.include_router(calendar.router)
    app.include_router(contacts.router)
    app.include_router(tasks.router)
    app.include_router(categories.router)
    app.include_router(rules.router)
    app.include_router(account.router)
    app.include_router(webhooks.router)

    return app


def main() -> None:
    """Entry point for running the server directly (``python -m outlook_classic_cli.server.app``).

    Normal usage is ``ol serve`` (see ``cli.py``); this exists for
    running the server without going through the Typer CLI at all.
    """
    import argparse

    import uvicorn

    parser = argparse.ArgumentParser(prog="ol-server")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8742)
    parser.add_argument("--db", default=None, help="Path to the webhook subscriptions SQLite file")
    parser.add_argument(
        "--poll-interval", type=float, default=None,
        help="Seconds between new-mail polls (default 15, or $OL_POLL_INTERVAL)",
    )
    args = parser.parse_args()

    uvicorn.run(create_app(args.db, args.poll_interval), host=args.host, port=args.port)


if __name__ == "__main__":
    main()
