"""Polls watched folders for new mail: the Inbox tree by default, or
exactly the folders named by active webhook subscriptions once any
subscription names one.

An earlier design used COM events (``Items.ItemAdd`` via
``win32com.client.WithEvents``) for instant push notification. Verified
live against a real Exchange/Cached-Exchange-Mode mailbox that this
does not fire reliably: a controlled run — pure main thread, no other
threads, a 180s patient window, the one configuration that had ever
worked in earlier trials — received zero events for a probe email that
demonstrably landed in the Inbox mid-run. Across 7 total live trials
varying threading model, only one ever fired, and it wasn't
reproducible. So this polls instead: slower (bounded by the poll
interval) but actually works.

Runs on the COM worker thread (``worker.ComWorker`` calls ``poll()``
periodically from its idle loop) since it needs the live ``namespace``
handle, which is only valid on the thread that owns the COM connection.
"""

from __future__ import annotations

import datetime as dt
import logging
from typing import Any, Callable, Iterator

from outlook_classic_cli.client.folders import _safe_get, resolve_folder
from outlook_classic_cli.constants import (
    OL_CLASS_MAIL,
    OL_CLASS_MEETING_REQUEST,
    OL_FOLDER_INBOX,
)
from outlook_classic_cli.utils.formatting import to_iso

logger = logging.getLogger("outlook_classic_cli.server.events")

NotifyFn = Callable[[str, dict[str, Any], "set[str]"], None]

# Guards against a pathological/circular folder tree; Inbox trees this
# deep are not realistic in practice.
_MAX_FOLDER_DEPTH = 8

# Restrict() dates are minute-granularity (Jet/DASL — see mail.py/
# calendar.py), so each poll queries a couple of minutes before the
# high-water mark and relies on the exact Python-side comparison (plus
# _notified_ids) for correctness, not the Restrict clause itself.
_QUERY_LOOKBACK = dt.timedelta(minutes=2)

# Cap on tracked entry IDs so a long-running server doesn't leak memory;
# far more than one poll interval's worth of mail in practice.
_MAX_NOTIFIED_IDS = 1000


def _folder_path(folder: Any) -> str:
    """Full slash-delimited path up to the store root, matching the form
    ``resolve_folder`` accepts — a truncated path would be useless to a
    subscriber trying to look the folder back up."""
    segments = [folder.Name]
    current = folder
    for _ in range(_MAX_FOLDER_DEPTH):
        current = _safe_get(current, "Parent")
        name = _safe_get(current, "Name", "") if current is not None else ""
        if not name:
            break
        segments.append(name)
    return "/".join(reversed(segments))


def build_mail_event_payload(item: Any, folder_path: str) -> dict[str, Any]:
    attachments = _safe_get(item, "Attachments")
    return {
        "entry_id": _safe_get(item, "EntryID"),
        "folder": folder_path,
        "subject": _safe_get(item, "Subject", ""),
        "from": _safe_get(item, "SenderName"),
        "from_address": _safe_get(item, "SenderEmailAddress"),
        "received": to_iso(_safe_get(item, "ReceivedTime")),
        "has_attachments": bool(attachments and attachments.Count > 0),
    }


def _iter_watched_folders(inbox: Any, depth: int = 0) -> Iterator[Any]:
    yield inbox
    if depth >= _MAX_FOLDER_DEPTH:
        return
    try:
        subfolders = list(inbox.Folders)
    except Exception:
        logger.exception(
            "Failed listing subfolders of %r; new mail under this subtree will not be detected",
            getattr(inbox, "Name", "?"),
        )
        return
    for sub in subfolders:
        yield from _iter_watched_folders(sub, depth + 1)


def _naive(value: Any) -> dt.datetime | None:
    if value is None:
        return None
    return value.replace(tzinfo=None) if hasattr(value, "tzinfo") else value


WatchedFoldersFn = Callable[[], "set[str]"]


class NewMailPoller:
    """Periodically scans watched folders for mail received since the last poll.

    By default (no subscription names any folder) it watches the Inbox +
    its subfolders. As soon as any active subscription names folders (see
    ``WebhookCreateRequest.folders``), it watches exactly the union of
    those named folders instead of the Inbox tree. Either way subfolders
    of a watched root are included, and mail found in them is attributed
    to that root's spec.
    """

    def __init__(self, notify: NotifyFn, watched_folders: WatchedFoldersFn | None = None) -> None:
        self._notify = notify
        self._watched_folders = watched_folders or (lambda: set())
        self._high_water: dt.datetime | None = None
        self._notified_ids: set[str] = set()

    def reset(self) -> None:
        """Call on (re)connect: start the high-water mark at 'now' so the
        first poll doesn't replay pre-existing mail as new."""
        self._high_water = dt.datetime.now()
        self._notified_ids.clear()

    def _watch_roots(self, namespace: Any) -> list[tuple[set[str], Any]]:
        """Each watched root paired with the subscription specs that named
        it. The specs travel with the event because they are the only
        strings a subscription can be matched against — ``inbox`` and
        ``Inbox/Projects`` are both valid specs and neither equals the
        folder's actual path. Distinct specs resolving to the same folder
        share one root, so the folder is polled once and matches both."""
        requested = self._watched_folders()
        if not requested:
            return [(set(), namespace.GetDefaultFolder(OL_FOLDER_INBOX))]

        roots: dict[Any, tuple[set[str], Any]] = {}
        for spec in requested:
            try:
                folder = resolve_folder(namespace, spec)
            except Exception:
                logger.exception("Failed resolving watched folder %r; skipping", spec)
                continue
            # Fall back to object identity rather than the spec: two specs
            # naming one folder must collapse, which is exactly the case a
            # spec-keyed dict would miss.
            key = _safe_get(folder, "EntryID") or id(folder)
            roots.setdefault(key, (set(), folder))[0].add(spec)
        return list(roots.values())

    def poll(self, namespace: Any) -> None:
        if self._high_water is None:
            self.reset()
            return

        newest_seen = self._high_water
        query_from = self._high_water - _QUERY_LOOKBACK
        restrict = f"[ReceivedTime] >= '{query_from.strftime('%m/%d/%Y %I:%M %p')}'"

        for specs, root in self._watch_roots(namespace):
            # Subfolders inherit the root's specs: mail arriving under a
            # watched folder belongs to that watch, and dropping it would
            # mean walking the subtree only to discard what it finds.
            for folder in _iter_watched_folders(root):
                try:
                    path = _folder_path(folder)
                    items = folder.Items
                    items.Sort("[ReceivedTime]", True)
                    for item in items.Restrict(restrict):
                        cls = _safe_get(item, "Class")
                        if cls not in (OL_CLASS_MAIL, OL_CLASS_MEETING_REQUEST):
                            continue
                        received = _naive(_safe_get(item, "ReceivedTime"))
                        if received is not None and received <= self._high_water:
                            continue
                        entry_id = _safe_get(item, "EntryID")
                        if entry_id in self._notified_ids:
                            continue
                        if received is not None and received > newest_seen:
                            newest_seen = received
                        self._notified_ids.add(entry_id)
                        try:
                            payload = build_mail_event_payload(item, path)
                        except Exception:
                            logger.exception("Failed building mail.received payload")
                            continue
                        self._notify("mail.received", payload, specs)
                except Exception:
                    logger.exception("Failed polling folder %r for new mail", getattr(folder, "Name", "?"))

        self._high_water = newest_seen
        if len(self._notified_ids) > _MAX_NOTIFIED_IDS:
            self._notified_ids.clear()
