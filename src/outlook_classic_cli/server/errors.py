"""Maps domain exceptions to HTTP responses.

Mirrors ``cli.py:_execute``'s exit-code mapping (2 = connection failure,
1 = operation failure) translated to HTTP status codes.
"""

from __future__ import annotations

from fastapi import FastAPI, Request
from fastapi.responses import JSONResponse

from outlook_classic_cli.connection import OutlookConnectionError
from outlook_classic_cli.errors import OutlookError, format_com_error
from outlook_classic_cli.server.worker import WorkerStopped


def register_exception_handlers(app: FastAPI) -> None:
    @app.exception_handler(OutlookConnectionError)
    async def _connection_error(request: Request, exc: OutlookConnectionError) -> JSONResponse:
        return JSONResponse(status_code=503, content={"detail": str(exc)})

    @app.exception_handler(WorkerStopped)
    async def _worker_stopped(request: Request, exc: WorkerStopped) -> JSONResponse:
        return JSONResponse(status_code=503, content={"detail": str(exc)})

    @app.exception_handler(OutlookError)
    async def _outlook_error(request: Request, exc: OutlookError) -> JSONResponse:
        return JSONResponse(status_code=502, content={"detail": str(exc)})

    @app.exception_handler(Exception)
    async def _unhandled_error(request: Request, exc: Exception) -> JSONResponse:
        return JSONResponse(status_code=500, content={"detail": format_com_error(exc)})
