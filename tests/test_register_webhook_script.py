"""Tests for the standalone scripts/register_webhook.py helper.

Loaded by path rather than imported: the script is deliberately outside
the package (stdlib-only, runnable without installing outlook-classic-cli).
"""

from __future__ import annotations

import importlib.util
import os
from pathlib import Path

_SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "register_webhook.py"


def _load_script():
    spec = importlib.util.spec_from_file_location("register_webhook", _SCRIPT)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_load_dotenv_strips_only_matched_surrounding_quotes(tmp_path, monkeypatch):
    script = _load_script()
    env = tmp_path / ".env"
    env.write_text(
        'OL_SCRIPT_QUOTED="quoted value"\nOL_SCRIPT_TRAILING=ab"\n',
        encoding="utf-8",
    )
    monkeypatch.delenv("OL_SCRIPT_QUOTED", raising=False)
    monkeypatch.delenv("OL_SCRIPT_TRAILING", raising=False)

    script.load_dotenv(env)

    assert os.environ["OL_SCRIPT_QUOTED"] == "quoted value"
    assert os.environ["OL_SCRIPT_TRAILING"] == 'ab"'
