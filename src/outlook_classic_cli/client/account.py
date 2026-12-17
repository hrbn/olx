"""Account / metadata COM operations."""

from __future__ import annotations

import datetime as dt
from typing import Any

from outlook_classic_cli.client.folders import _safe_get
from outlook_classic_cli.constants import OL_FOLDER_INBOX, OOF_PROPTAG
from outlook_classic_cli.errors import OutlookError, is_disconnect_error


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


def set_out_of_office(outlook: Any, namespace: Any, *, enabled: bool) -> dict[str, Any]:
    """Write the legacy MAPI property ``PR_OOF_STATE``.

    This typically only works against an Exchange account; other store
    types (or Exchange profiles that don't expose the property for
    writing) will raise. The resulting state is re-read rather than
    assumed, in case the write silently no-ops.
    """
    store = namespace.DefaultStore
    try:
        store.PropertyAccessor.SetProperty(OOF_PROPTAG, enabled)
    except Exception as exc:
        if is_disconnect_error(exc):
            raise
        raise OutlookError(
            "Could not set Out-of-Office state. This typically requires an "
            "Exchange account; use Outlook's File > Automatic Replies dialog "
            "instead."
        ) from exc
    return get_out_of_office(outlook, namespace)


def list_mailboxes(outlook: Any, namespace: Any) -> dict[str, Any]:
    """List every mail store visible in this Outlook session.

    Includes the default mailbox plus any shared/delegated mailbox
    already opened (via ``account open-mailbox`` or auto-mapping). The
    ``display_name`` here is what ``--folder``/``--root`` expect as the
    leading path segment, e.g. ``--folder "Shared Mailbox/Inbox"``.
    """
    default_store_id = _safe_get(namespace.DefaultStore, "StoreID")
    stores = []
    for store in namespace.Stores:
        store_id = _safe_get(store, "StoreID")
        stores.append(
            {
                "display_name": _safe_get(store, "DisplayName"),
                "store_id": store_id,
                "is_default": store_id == default_store_id,
            }
        )
    return {"count": len(stores), "items": stores}


def open_shared_mailbox(outlook: Any, namespace: Any, *, email: str) -> dict[str, Any]:
    """Open a delegated/shared mailbox's Inbox, mounting its store.

    Requires delegate or Full Access permission on ``email``'s mailbox,
    granted by that mailbox's owner (or an Exchange admin) beforehand —
    this call cannot itself request or grant access.
    """
    recipient = namespace.CreateRecipient(email)
    recipient.Resolve()
    if not recipient.Resolved:
        raise OutlookError(f"Could not resolve '{email}' to a mailbox.")
    try:
        inbox = namespace.GetSharedDefaultFolder(recipient, OL_FOLDER_INBOX)
    except Exception as exc:
        if is_disconnect_error(exc):
            raise
        raise OutlookError(
            f"Could not open '{email}': you likely lack delegate/Full Access "
            "permission on this mailbox."
        ) from exc
    store = inbox.Store
    return {
        "status": "opened",
        "email": email,
        "display_name": _safe_get(store, "DisplayName"),
        "inbox_path": f"{_safe_get(store, 'DisplayName')}/{_safe_get(inbox, 'Name', 'Inbox')}",
    }
