"""Tests for the CLI parser and command dispatch.

COM is stubbed out so these run on any platform: the client functions
are replaced with recorders, and the Outlook connection is faked. This
verifies argument parsing, flag translation, and that each command wires
to the right client call — the COM logic itself lives in ``client/`` and
only runs on Windows.
"""

from __future__ import annotations

import importlib
import io
import json
import sys
import types
from contextlib import redirect_stdout

import pytest

# Stub pywin32 so importing client modules works off-Windows.
for _name in ("pythoncom", "win32com", "win32com.client"):
    sys.modules.setdefault(_name, types.ModuleType(_name))
sys.modules["win32com"].client = sys.modules["win32com.client"]  # type: ignore[attr-defined]

from outlook_cli import cli  # noqa: E402

CLIENT_MODULES = [
    "mail", "folders", "calendar", "contacts", "tasks",
    "categories", "rules", "account",
]


@pytest.fixture
def recorded(monkeypatch):
    """Replace every public client function with a recorder; fake the connection."""
    calls: dict[tuple[str, str], dict] = {}

    def make(mod_name, fn_name):
        def rec(outlook, ns, **kwargs):
            calls[(mod_name, fn_name)] = kwargs
            return {"_called": f"{mod_name}.{fn_name}", **kwargs}
        return rec

    for mod_name in CLIENT_MODULES:
        mod = importlib.import_module(f"outlook_cli.client.{mod_name}")
        for attr in dir(mod):
            obj = getattr(mod, attr)
            if callable(obj) and not attr.startswith("_") and getattr(obj, "__module__", None) == mod.__name__:
                monkeypatch.setattr(mod, attr, make(mod_name, attr))

    class FakeConn:
        def __init__(self, *a, **k):
            pass

        def __enter__(self):
            return ("OUTLOOK", "NAMESPACE")

        def __exit__(self, *a):
            return False

    import outlook_cli.connection as connection
    monkeypatch.setattr(connection, "OutlookConnection", FakeConn)
    return calls


def run(argv):
    buf = io.StringIO()
    with redirect_stdout(buf):
        rc = cli.main(argv)
    return rc, buf.getvalue().strip()


def test_parser_builds():
    parser = cli.build_parser()
    assert parser.prog == "outlook"


def test_help_exits_zero():
    with pytest.raises(SystemExit) as e:
        cli.build_parser().parse_args(["--help"])
    assert e.value.code == 0


def test_missing_group_errors():
    with pytest.raises(SystemExit):
        cli.build_parser().parse_args([])


def test_mail_list_defaults(recorded):
    rc, out = run(["mail", "list"])
    assert rc == 0
    assert json.loads(out)["_called"] == "mail.list_mails"
    kw = recorded[("mail", "list_mails")]
    assert kw["folder"] == "inbox" and kw["limit"] == 25 and kw["unread_only"] is False


def test_mail_send_multiple_recipients(recorded):
    rc, _ = run(["mail", "send", "--to", "a@b.com", "c@d.com", "--subject", "Hi", "--body", "yo"])
    assert rc == 0
    assert recorded[("mail", "send_mail")]["to"] == ["a@b.com", "c@d.com"]


def test_mail_drafts_edit_passes_changed_fields(recorded):
    rc, _ = run([
        "mail", "drafts", "edit", "EID",
        "--to", "a@b.com", "c@d.com", "--subject", "New", "--body", "hi",
    ])
    assert rc == 0
    kw = recorded[("mail", "edit_draft")]
    assert kw["entry_id"] == "EID"
    assert kw["to"] == ["a@b.com", "c@d.com"]
    assert kw["subject"] == "New" and kw["body"] == "hi"
    # Omitted fields stay None so the client leaves them untouched.
    assert kw["cc"] is None and kw["bcc"] is None and kw["importance"] is None


def test_mail_drafts_send(recorded):
    rc, _ = run(["mail", "drafts", "send", "EID"])
    assert rc == 0
    assert recorded[("mail", "send_draft")]["entry_id"] == "EID"


def test_mark_flag_translation(recorded):
    run(["mail", "mark", "EID", "--read", "--flag"])
    kw = recorded[("mail", "mark_mail")]
    assert kw["read"] is True and kw["flagged"] is True

    run(["mail", "mark", "EID", "--unread", "--unflag"])
    kw = recorded[("mail", "mark_mail")]
    assert kw["read"] is False and kw["flagged"] is False

    run(["mail", "mark", "EID"])
    kw = recorded[("mail", "mark_mail")]
    assert kw["read"] is None and kw["flagged"] is None


def test_rules_toggle_enable_disable(recorded):
    run(["rules", "toggle", "My Rule"])
    assert recorded[("rules", "toggle_rule")]["enabled"] is True
    run(["rules", "toggle", "My Rule", "--disable"])
    assert recorded[("rules", "toggle_rule")]["enabled"] is False


def test_calendar_recurrence_built(recorded):
    run([
        "calendar", "create", "--subject", "Sync",
        "--start", "2026-07-08T10:00", "--end", "2026-07-08T11:00",
        "--recur-type", "weekly", "--recur-interval", "2",
    ])
    rec = recorded[("calendar", "create_event")]["recurrence"]
    assert rec is not None and rec.type == "weekly" and rec.interval == 2


def test_calendar_no_recurrence_by_default(recorded):
    run(["calendar", "create", "--subject", "S", "--start", "2026-07-08T10:00", "--end", "2026-07-08T11:00"])
    assert recorded[("calendar", "create_event")]["recurrence"] is None


def test_folders_list_wraps_in_items(recorded):
    # list_folders returns a list; the handler wraps it as {count, items}.
    rc, out = run(["folders", "list"])
    assert rc == 0
    payload = json.loads(out)
    assert set(payload) == {"count", "items"}


def test_headers_repeatable(recorded):
    run(["mail", "headers", "EID", "--header", "From", "--header", "Date"])
    assert recorded[("mail", "get_mail_headers")]["header_keys"] == ["From", "Date"]


def test_markdown_flag_selects_markdown(recorded):
    # A dict without a recognized shape renders as a json code block in markdown.
    rc, out = run(["--markdown", "account", "whoami"])
    assert rc == 0
    assert out.startswith("```json")


def test_default_output_is_json(recorded):
    rc, out = run(["account", "whoami"])
    assert rc == 0
    json.loads(out)  # parses as plain JSON, no code fence


def test_connection_error_exit_code(monkeypatch):
    import outlook_cli.connection as connection

    class Boom:
        def __init__(self, *a, **k):
            pass

        def __enter__(self):
            raise connection.OutlookConnectionError("no outlook")

        def __exit__(self, *a):
            return False

    monkeypatch.setattr(connection, "OutlookConnection", Boom)
    rc, _ = run(["account", "whoami"])
    assert rc == 2
