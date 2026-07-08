"""Account / metadata COM operations."""

from __future__ import annotations

import datetime as dt
from typing import Any

from outlook_cli.client.folders import _safe_get
from outlook_cli.constants import OOF_PROPTAG


def whoami(outlook: Any, namespace: Any) -> dict[str, Any]:
    accounts = []
    for acct in outlook.Session.Accounts:
        accounts.append(
            {
                "display_name": _safe_get(acct, "DisplayName"),
                "smtp_address": _safe_get(acct, "SmtpAddress"),
                "user_name": _safe_get(acct, "UserName"),
                "account_type": _safe_get(acct, "AccountType"),
            }
        )
    # All datetimes this server returns are in this (the user's) local
    # timezone with an explicit offset — surface it so agents never guess.
    now = dt.datetime.now().astimezone()
    return {
        "current_user": _safe_get(namespace.CurrentUser, "Name"),
        "accounts": accounts,
        "local_time": now.isoformat(),
        "timezone": str(now.tzinfo),
        "utc_offset": now.strftime("%z"),
    }


def get_out_of_office(outlook: Any, namespace: Any) -> dict[str, Any]:
    """Read the legacy MAPI property ``PR_OOF_STATE`` (proptag ``0x661D000B``).

    The property is read-only via PropertyAccessor on most Exchange
    profiles; toggling OOO requires EWS or Graph and isn't done here.
    """
    store = namespace.DefaultStore
    try:
        state = store.PropertyAccessor.GetProperty(OOF_PROPTAG)
    except Exception:
        return {
            "out_of_office": None,
            "status": "unknown",
            "note": "Could not read OOF property. Check Outlook File > Automatic Replies directly.",
        }
    return {"out_of_office": bool(state), "status": "on" if state else "off"}
