"""Bridges async FastAPI request handlers to the persistent COM worker thread."""

from __future__ import annotations

import asyncio
from typing import Any

from olx.server.worker import ComWorker, Operation


async def run_op(worker: ComWorker, operation: Operation) -> Any:
    future = worker.submit(operation)
    return await asyncio.wrap_future(future)
