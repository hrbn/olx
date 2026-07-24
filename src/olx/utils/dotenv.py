"""Minimal ``.env`` loader.

Stdlib-only on purpose — this is the one place both the server and the
webhook registration script populate ``os.environ`` from a dotfile, without
pulling in ``python-dotenv`` as a dependency.
"""

from __future__ import annotations

import os
from pathlib import Path


def load_dotenv(path: str | Path = ".env") -> None:
    """Populate ``os.environ`` from a ``.env`` file, without overriding vars
    already set in the real environment (those always take precedence)."""
    path = Path(path)
    if not path.is_file():
        return
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, value = line.partition("=")
        key = key.strip()
        value = value.strip().strip("'\"")
        os.environ.setdefault(key, value)
