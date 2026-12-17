"""SQLite-backed webhook subscription store.

A single connection guarded by a lock is enough at this write volume
(subscription management, not event delivery) and avoids SQLite's
cross-thread-connection restrictions.
"""

from __future__ import annotations

import json
import os
import sqlite3
import threading
import uuid
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any


def default_db_path() -> Path:
    env_path = os.environ.get("OL_API_DB")
    if env_path:
        return Path(env_path)
    base = os.environ.get("LOCALAPPDATA") or str(Path.home())
    return Path(base) / "outlook-classic-cli" / "webhooks.db"


@dataclass
class Subscription:
    id: str
    url: str
    secret: str
    events: list[str]
    created_at: str
    active: bool
    folders: list[str]

    def to_dict(self, include_secret: bool = False) -> dict[str, Any]:
        data = {
            "id": self.id,
            "url": self.url,
            "events": self.events,
            "created_at": self.created_at,
            "active": self.active,
            "folders": self.folders,
        }
        if include_secret:
            data["secret"] = self.secret
        return data


class WebhookStore:
    """Thread-safe CRUD over a SQLite file of webhook subscriptions."""

    def __init__(self, db_path: str | Path | None = None) -> None:
        self._path = Path(db_path) if db_path else default_db_path()
        self._path.parent.mkdir(parents=True, exist_ok=True)
        self._lock = threading.Lock()
        self._conn = sqlite3.connect(str(self._path), check_same_thread=False)
        self._conn.execute(
            """
            CREATE TABLE IF NOT EXISTS subscriptions (
                id TEXT PRIMARY KEY,
                url TEXT NOT NULL,
                secret TEXT NOT NULL,
                events TEXT NOT NULL,
                created_at TEXT NOT NULL,
                active INTEGER NOT NULL DEFAULT 1,
                folders TEXT NOT NULL DEFAULT '[]'
            )
            """
        )
        self._migrate()
        self._conn.commit()

    def _migrate(self) -> None:
        """Bring a database written by an older release up to the current
        schema. ``CREATE TABLE IF NOT EXISTS`` above is a no-op against an
        existing file, so added columns have to be applied explicitly."""
        columns = {row[1] for row in self._conn.execute("PRAGMA table_info(subscriptions)")}
        if "folders" not in columns:
            self._conn.execute(
                "ALTER TABLE subscriptions ADD COLUMN folders TEXT NOT NULL DEFAULT '[]'"
            )

    def create(
        self,
        url: str,
        events: list[str],
        secret: str | None = None,
        folders: list[str] | None = None,
    ) -> Subscription:
        sub = Subscription(
            id=str(uuid.uuid4()),
            url=url,
            secret=secret or uuid.uuid4().hex,
            events=events,
            created_at=datetime.now(timezone.utc).isoformat(),
            active=True,
            folders=folders or [],
        )
        with self._lock:
            self._conn.execute(
                "INSERT INTO subscriptions (id, url, secret, events, created_at, active, folders) "
                "VALUES (?, ?, ?, ?, ?, ?, ?)",
                (
                    sub.id,
                    sub.url,
                    sub.secret,
                    json.dumps(sub.events),
                    sub.created_at,
                    int(sub.active),
                    json.dumps(sub.folders),
                ),
            )
            self._conn.commit()
        return sub

    def list(self) -> list[Subscription]:
        with self._lock:
            rows = self._conn.execute(
                "SELECT id, url, secret, events, created_at, active, folders "
                "FROM subscriptions ORDER BY created_at"
            ).fetchall()
        return [self._row_to_sub(row) for row in rows]

    def get(self, sub_id: str) -> Subscription | None:
        with self._lock:
            row = self._conn.execute(
                "SELECT id, url, secret, events, created_at, active, folders "
                "FROM subscriptions WHERE id = ?",
                (sub_id,),
            ).fetchone()
        return self._row_to_sub(row) if row else None

    def delete(self, sub_id: str) -> bool:
        with self._lock:
            cur = self._conn.execute("DELETE FROM subscriptions WHERE id = ?", (sub_id,))
            self._conn.commit()
        return cur.rowcount > 0

    def distinct_folders(self) -> set[str]:
        """Folder specs named by any active subscription. Once this is
        non-empty the poller watches exactly these instead of the Inbox
        tree it watches by default."""
        return {folder for sub in self.list() if sub.active for folder in sub.folders}

    def list_active_for_event(
        self, event: str, folders: set[str] | None = None
    ) -> list[Subscription]:
        """``folders`` is the set of subscription specs the event was
        attributed to by the poller (see ``events.NewMailPoller``) — not the
        folder's display path, which can never be compared against a spec
        like ``inbox``. A subscription that named folders and finds no
        overlap gets nothing: scoping fails closed."""
        matched = folders or set()
        return [
            s
            for s in self.list()
            if s.active
            and event in s.events
            and (not s.folders or bool(matched & set(s.folders)))
        ]

    @staticmethod
    def _row_to_sub(row: tuple[Any, ...]) -> Subscription:
        return Subscription(
            id=row[0],
            url=row[1],
            secret=row[2],
            events=json.loads(row[3]),
            created_at=row[4],
            active=bool(row[5]),
            folders=json.loads(row[6]),
        )
