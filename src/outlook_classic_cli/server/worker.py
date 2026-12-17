"""Persistent COM worker thread bridging async FastAPI requests to Outlook.

FastAPI/uvicorn runs an asyncio event loop; Outlook COM objects are
STA-affine and must be created and called from the one thread that
initialized COM for them. This worker owns that thread for the life of
the server process — unlike the CLI's ``OutlookConnection``, which lives
for a single command — and serializes every Outlook call onto it via a
queue, reusing ``OutlookConnection`` itself for the actual attach logic.

Also drives the new-mail poll loop (see ``events.NewMailPoller``) from
its idle ticks, since polling needs the live ``namespace`` handle, which
is only valid on this thread.
"""

from __future__ import annotations

import logging
import queue
import threading
import time
from concurrent.futures import Future
from typing import Any, Callable

from fastapi import Request

logger = logging.getLogger("outlook_classic_cli.server.worker")

Operation = Callable[[Any, Any], Any]
PollFn = Callable[[Any, Any], None]

_ATTACH_TIMEOUT_SEC = 60
_QUEUE_IDLE_TICK_SEC = 0.2
DEFAULT_POLL_INTERVAL_SEC = 15.0


class WorkerStopped(RuntimeError):
    """Raised when work is submitted after the worker has been stopped."""


class ComWorker:
    """Owns COM init (via a persistent ``OutlookConnection``), a work queue,
    and the periodic new-mail poll tick.

    Call ``start()`` once, ``submit(operation)`` per request, and
    ``stop()`` on shutdown. Set ``on_connected``/``on_poll`` before
    ``start()``:

    - ``on_connected`` runs on the worker thread right after each
      successful attach/reconnect — used to reset the poller's
      high-water mark so a reconnect doesn't replay old mail.
    - ``on_poll`` runs on the worker thread every ``poll_interval``
      seconds while idle and connected — used to scan for new mail.
    """

    def __init__(
        self,
        attach_timeout: int = _ATTACH_TIMEOUT_SEC,
        poll_interval: float = DEFAULT_POLL_INTERVAL_SEC,
    ) -> None:
        self._attach_timeout = attach_timeout
        self.poll_interval = poll_interval
        self._queue: "queue.Queue[tuple[Operation, Future]]" = queue.Queue()
        self._thread: threading.Thread | None = None
        self._stop_event = threading.Event()
        self._connection: Any = None
        self.outlook: Any = None
        self.namespace: Any = None
        self.mailbox_name: str = "?"
        self.connected = False
        self.on_connected: Callable[[], None] | None = None
        self.on_poll: PollFn | None = None

    def start(self) -> None:
        self._thread = threading.Thread(
            target=self._run, name="ol-com-worker", daemon=True
        )
        self._thread.start()

    def stop(self) -> None:
        self._stop_event.set()
        if self._thread is not None:
            self._thread.join(timeout=15)

    def submit(self, operation: Operation) -> "Future[Any]":
        future: "Future[Any]" = Future()
        if self._stop_event.is_set():
            future.set_exception(WorkerStopped("COM worker is shutting down"))
            return future
        self._queue.put((operation, future))
        return future

    def _run(self) -> None:
        try:
            self._connect()
        except BaseException:  # noqa: BLE001
            logger.exception(
                "Initial Outlook connection failed; will retry on first request"
            )

        last_poll = time.monotonic()
        while not self._stop_event.is_set():
            try:
                operation, future = self._queue.get(timeout=_QUEUE_IDLE_TICK_SEC)
            except queue.Empty:
                last_poll = self._maybe_poll(last_poll)
                continue
            self._run_operation(operation, future)
            last_poll = self._maybe_poll(last_poll)

        self._drain_queue()

        if self._connection is not None:
            try:
                self._connection.__exit__(None, None, None)
            except Exception:
                logger.exception("Error tearing down COM connection on shutdown")
            self._connection = None
            self.connected = False

    def _drain_queue(self) -> None:
        """Fail any operations still queued (but not yet dispatched) at
        shutdown, so their callers do not hang forever awaiting the future."""
        while True:
            try:
                _, future = self._queue.get_nowait()
            except queue.Empty:
                return
            if not future.done():
                future.set_exception(WorkerStopped("COM worker is shutting down"))

    def _maybe_poll(self, last_poll: float) -> float:
        if not (self.connected and self.on_poll is not None):
            return last_poll
        now = time.monotonic()
        if now - last_poll < self.poll_interval:
            return last_poll
        try:
            self.on_poll(self.outlook, self.namespace)
        except BaseException:  # noqa: BLE001
            logger.exception("New-mail poll failed")
        return now

    def _run_operation(self, operation: Operation, future: "Future[Any]") -> None:
        from outlook_classic_cli.errors import is_disconnect_error

        if not self.connected:
            try:
                self._connect()
            except BaseException as exc:  # noqa: BLE001
                future.set_exception(exc)
                return

        try:
            result = operation(self.outlook, self.namespace)
        except BaseException as exc:  # noqa: BLE001
            if is_disconnect_error(exc):
                logger.warning("Outlook connection lost mid-call; will reconnect on next request")
                self.connected = False
            future.set_exception(exc)
            return
        future.set_result(result)

    def _connect(self) -> None:
        from outlook_classic_cli.connection import OutlookConnection

        if self._connection is not None:
            try:
                self._connection.__exit__(None, None, None)
            except Exception:
                logger.exception("Error tearing down stale COM connection before reconnect")

        self._connection = OutlookConnection(attach_timeout=self._attach_timeout)
        self.outlook, self.namespace = self._connection.__enter__()
        self.mailbox_name = self._connection.mailbox_name
        self.connected = True
        logger.info("Worker attached to Outlook (mailbox: %s)", self.mailbox_name)
        if self.on_connected is not None:
            self.on_connected()


def get_worker(request: Request) -> ComWorker:
    return request.app.state.worker
