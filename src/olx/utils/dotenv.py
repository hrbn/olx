"""Minimal ``.env`` loader.

Stdlib-only on purpose — this is the one place both the server and the
webhook registration script populate ``os.environ`` from a dotfile, without
pulling in ``python-dotenv`` as a dependency.
"""

from __future__ import annotations

import os
from pathlib import Path


def _unquote(value: str) -> str:
    """Strip one matched pair of surrounding quotes. Stripping quote
    characters off each end independently would eat the trailing byte of a
    value that merely happens to end in a quote."""
    if len(value) >= 2 and value[0] == value[-1] and value[0] in "'\"":
        return value[1:-1]
    return value


def find_dotenv(name: str = ".env") -> Path | None:
    """Nearest ``name`` in the current directory or any ancestor.

    ``olx serve`` is installed globally, so its working directory is
    wherever the user launched it from; without the upward walk, whether
    ``OLX_API_KEY`` is picked up depends on that directory.
    """
    cwd = Path.cwd()
    for directory in (cwd, *cwd.parents):
        candidate = directory / name
        if candidate.is_file():
            return candidate
    return None


def load_dotenv(path: str | Path | None = None) -> None:
    """Populate ``os.environ`` from a ``.env`` file, without overriding vars
    already set in the real environment (those always take precedence).

    With no ``path``, searches upward from the working directory.
    """
    resolved = Path(path) if path is not None else find_dotenv()
    if resolved is None or not resolved.is_file():
        return
    for line in resolved.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, value = line.partition("=")
        os.environ.setdefault(key.strip(), _unquote(value.strip()))
