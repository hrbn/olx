"""HTTP API server exposing ol's functionality over FastAPI.

This subpackage is entirely additive to the CLI: every route delegates
to the same ``outlook_classic_cli.client.*`` functions the Typer commands call,
via a persistent COM worker thread (see ``worker.py``) instead of the
CLI's one-shot-per-invocation ``OutlookConnection``.
"""

from __future__ import annotations
