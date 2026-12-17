"""Minimal .env loader tests."""

from __future__ import annotations

import os

from outlook_classic_cli.utils.dotenv import load_dotenv


def _clear(monkeypatch, *names):
    for name in names:
        monkeypatch.delenv(name, raising=False)


def test_loads_values(tmp_path, monkeypatch):
    env = tmp_path / ".env"
    env.write_text("OL_TEST_KEY=abc123\n", encoding="utf-8")
    _clear(monkeypatch, "OL_TEST_KEY")

    load_dotenv(env)

    assert os.environ["OL_TEST_KEY"] == "abc123"


def test_real_environment_wins(tmp_path, monkeypatch):
    env = tmp_path / ".env"
    env.write_text("OL_TEST_KEY=from-file\n", encoding="utf-8")
    monkeypatch.setenv("OL_TEST_KEY", "from-env")

    load_dotenv(env)

    assert os.environ["OL_TEST_KEY"] == "from-env"


def test_strips_only_matched_surrounding_quotes(tmp_path, monkeypatch):
    env = tmp_path / ".env"
    env.write_text(
        'OL_TEST_QUOTED="quoted value"\nOL_TEST_TRAILING=ab"\nOL_TEST_APOS=it\'s\n',
        encoding="utf-8",
    )
    _clear(monkeypatch, "OL_TEST_QUOTED", "OL_TEST_TRAILING", "OL_TEST_APOS")

    load_dotenv(env)

    assert os.environ["OL_TEST_QUOTED"] == "quoted value"
    assert os.environ["OL_TEST_TRAILING"] == 'ab"'
    assert os.environ["OL_TEST_APOS"] == "it's"


def test_finds_dotenv_in_a_parent_directory(tmp_path, monkeypatch):
    """`ol serve` is installed globally, so the server's CWD is wherever the
    user happened to be — the .env must still be found from a subdirectory."""
    (tmp_path / ".env").write_text("OL_TEST_PARENT=found\n", encoding="utf-8")
    nested = tmp_path / "a" / "b"
    nested.mkdir(parents=True)
    monkeypatch.chdir(nested)
    _clear(monkeypatch, "OL_TEST_PARENT")

    load_dotenv()

    assert os.environ["OL_TEST_PARENT"] == "found"


def test_missing_file_is_a_noop(tmp_path):
    load_dotenv(tmp_path / "nope.env")
