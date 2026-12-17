"""Mail rule endpoints — mirrors the ``ol rules`` CLI command group."""

from __future__ import annotations

from fastapi import APIRouter, Depends, Request

from outlook_classic_cli.client import rules as rules_client
from outlook_classic_cli.server.auth import require_api_key
from outlook_classic_cli.server.dispatch import run_op
from outlook_classic_cli.server.schemas import RuleToggleRequest
from outlook_classic_cli.server.worker import get_worker

router = APIRouter(prefix="/rules", tags=["rules"], dependencies=[Depends(require_api_key)])


@router.get("")
async def list_rules(request: Request):
    worker = get_worker(request)
    return await run_op(worker, lambda outlook, ns: rules_client.list_rules(outlook, ns))


@router.patch("/{rule_name}")
async def toggle_rule(request: Request, rule_name: str, body: RuleToggleRequest):
    worker = get_worker(request)
    return await run_op(
        worker,
        lambda outlook, ns: rules_client.toggle_rule(outlook, ns, rule_name=rule_name, enabled=body.enabled),
    )
