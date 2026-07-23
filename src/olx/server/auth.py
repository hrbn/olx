"""Static API key authentication for the HTTP API.

This API grants full mailbox control (read/send/delete mail, manage
calendar and contacts, register webhooks), so every route except
``/health`` requires a shared secret via the ``X-API-Key`` header.
"""

from __future__ import annotations

import os
import secrets

from fastapi import Header, HTTPException, status


def require_api_key(x_api_key: str | None = Header(default=None)) -> None:
    expected = os.environ.get("OLX_API_KEY")
    if not expected:
        raise HTTPException(
            status_code=status.HTTP_500_INTERNAL_SERVER_ERROR,
            detail="Server misconfigured: OLX_API_KEY environment variable is not set.",
        )
    if not x_api_key or not secrets.compare_digest(x_api_key, expected):
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Missing or invalid X-API-Key header.",
        )
