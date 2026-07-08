"""Shared pytest configuration.

On Windows, import the real pywin32 modules before any test module runs.
``tests/test_cli.py`` stubs ``pythoncom`` / ``win32com`` with empty
placeholder modules (via ``sys.modules.setdefault``) so it can be collected
on non-Windows CI. Without importing the real modules first, that stub
would win the ``sys.modules`` race here too, and every live test in this
session would silently get the fake instead of real COM.
"""

from __future__ import annotations

import sys

import pytest

if sys.platform == "win32":
    import pythoncom  # noqa: F401
    import win32com.client  # noqa: F401


def pytest_addoption(parser: pytest.Parser) -> None:
    parser.addoption(
        "--run-live",
        action="store_true",
        default=False,
        help=(
            "Run tests marked 'live': they connect to the real, running "
            "classic Outlook and read/write real data (in a dedicated "
            "CLI-Test folder for mail/contacts; briefly, with guaranteed "
            "cleanup, in the default Calendar/Tasks folders and the rules "
            "collection). Requires Windows with classic Outlook signed in."
        ),
    )


def pytest_configure(config: pytest.Config) -> None:
    config.addinivalue_line(
        "markers",
        "live: hits real running Outlook via COM (opt-in, see --run-live)",
    )


def pytest_collection_modifyitems(config: pytest.Config, items: list[pytest.Item]) -> None:
    if config.getoption("--run-live"):
        return
    skip_live = pytest.mark.skip(reason="live Outlook test: pass --run-live to run")
    for item in items:
        if "live" in item.keywords:
            item.add_marker(skip_live)
