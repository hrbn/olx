"""Tests for the CLI parser and command dispatch.

COM is stubbed out so these run on any platform: the client functions
are replaced with recorders, and the Outlook connection is faked. This
verifies argument parsing, flag translation, and that each command wires
to the right client call — the COM logic itself lives in ``client/`` and
only runs on Windows.
"""

from __future__ import annotations

import importlib
import inspect
import json
import sys
import types

import pytest

# Stub pywin32 so importing client modules works off-Windows.
for _name in ("pythoncom", "win32com", "win32com.client"):
    sys.modules.setdefault(_name, types.ModuleType(_name))
sys.modules["win32com"].client = sys.modules["win32com.client"]  # type: ignore[attr-defined]

from typer.testing import CliRunner  # noqa: E402

from outlook_classic_cli import cli  # noqa: E402

CLIENT_MODULES = [
    "mail", "folders", "calendar", "contacts", "tasks",
    "categories", "rules", "account",
]

runner = CliRunner()


@pytest.fixture
def recorded(monkeypatch):
    """Replace every public client function with a recorder; fake the connection.

    The recorder re-binds the *real* function's signature before recording,
    so a misspelled keyword in cli.py fails here rather than only against
    live COM on Windows. Without that check a bare ``**kwargs`` recorder
    accepts any keyword name at all.
    """
    calls: dict[tuple[str, str], dict] = {}

    def make_recorder(mod_name, fn_name, signature):
        def record_call(outlook, ns, **kwargs):
            signature.bind(outlook, ns, **kwargs)
            calls[(mod_name, fn_name)] = kwargs
            return {"_called": f"{mod_name}.{fn_name}", **kwargs}
        return record_call

    for mod_name in CLIENT_MODULES:
        mod = importlib.import_module(f"outlook_classic_cli.client.{mod_name}")
        for attr in dir(mod):
            obj = getattr(mod, attr)
            if callable(obj) and not attr.startswith("_") and getattr(obj, "__module__", None) == mod.__name__:
                recorder = make_recorder(mod_name, attr, inspect.signature(obj))
                monkeypatch.setattr(mod, attr, recorder)

    class FakeConn:
        def __init__(self, *a, **k):
            pass

        def __enter__(self):
            return ("OUTLOOK", "NAMESPACE")

        def __exit__(self, *a):
            return False

    import outlook_classic_cli.connection as connection
    monkeypatch.setattr(connection, "OutlookConnection", FakeConn)
    return calls


def run(argv):
    result = runner.invoke(cli.app, argv)
    return result.exit_code, result.stdout.strip()


def test_help_exits_zero():
    result = runner.invoke(cli.app, ["--help"])
    assert result.exit_code == 0
    assert "mail" in result.stdout


def test_bare_invocation_errors_with_usage_on_stderr():
    # Usage on stderr with exit 2, as argparse did; only explicit --help
    # prints to stdout and exits 0.
    result = runner.invoke(cli.app, [])
    assert result.exit_code == 2
    assert "Usage" in result.stderr
    assert result.stdout == ""


def test_unknown_group_errors():
    result = runner.invoke(cli.app, ["nope"])
    assert result.exit_code != 0


def test_version_prints_version_and_repository_url():
    from importlib.metadata import version

    from outlook_classic_cli import REPOSITORY_URL

    result = runner.invoke(cli.app, ["--version"])
    assert result.exit_code == 0
    assert result.stdout.splitlines() == [f"ol {version('outlook-classic-cli')}", REPOSITORY_URL]


def test_version_is_eager_and_skips_the_command():
    # No connection is faked here: --version must exit before any command
    # body runs, so it can never reach Outlook.
    result = runner.invoke(cli.app, ["--version", "account", "whoami"])
    assert result.exit_code == 0
    assert "whoami" not in result.stdout


def test_version_is_a_root_only_flag():
    result = runner.invoke(cli.app, ["mail", "list", "--version"])
    assert result.exit_code == 2


# Every command, with the minimum arguments it accepts, and the client
# function it must reach. Paired with the signature-checking recorder this
# catches a misspelled keyword in any command, not just the ones with
# behavioural assertions below.
COMMAND_DISPATCH = [
    (["mail", "list"], "mail", "list_mails"),
    (["mail", "search", "q"], "mail", "search_mails"),
    (["mail", "get", "EID"], "mail", "get_mail"),
    (["mail", "headers", "EID"], "mail", "get_mail_headers"),
    (["mail", "thread", "EID"], "mail", "get_conversation_thread"),
    (["mail", "send", "--to", "a@b.com"], "mail", "send_mail"),
    (["mail", "reply", "EID", "--body", "hi"], "mail", "reply_mail"),
    (["mail", "forward", "EID", "--to", "a@b.com"], "mail", "forward_mail"),
    (["mail", "move", "EID", "Archive"], "mail", "move_mail"),
    (["mail", "delete", "EID"], "mail", "delete_mail"),
    (["mail", "mark", "EID", "--read"], "mail", "mark_mail"),
    (["mail", "attachments", "list", "EID"], "mail", "list_attachments"),
    (["mail", "attachments", "save", "EID", "C:/out"], "mail", "save_attachments"),
    (["mail", "drafts", "edit", "EID", "--subject", "S"], "mail", "edit_draft"),
    (["mail", "drafts", "send", "EID"], "mail", "send_draft"),
    (["folders", "list"], "folders", "list_folders"),
    (["folders", "create", "New"], "folders", "create_folder"),
    (["folders", "rename", "Old", "New"], "folders", "rename_folder"),
    (["folders", "move", "Sub", "Archive"], "folders", "move_folder"),
    (["folders", "delete", "Sub"], "folders", "delete_folder"),
    (["folders", "empty", "Sub"], "folders", "empty_folder"),
    (["calendar", "list"], "calendar", "list_events"),
    (["calendar", "get", "EID"], "calendar", "get_event"),
    (
        ["calendar", "create", "--subject", "S",
         "--start", "2026-07-08T10:00", "--end", "2026-07-08T11:00"],
        "calendar", "create_event",
    ),
    (["calendar", "update", "EID", "--subject", "S"], "calendar", "update_event"),
    (["calendar", "delete", "EID"], "calendar", "delete_event"),
    (["calendar", "respond", "EID", "accept"], "calendar", "respond_event"),
    (
        ["calendar", "freebusy", "a@b.com", "--start", "2026-07-08T00:00:00"],
        "calendar", "get_free_busy",
    ),
    (["contacts", "list"], "contacts", "list_contacts"),
    (["contacts", "search", "q"], "contacts", "search_contacts"),
    (["contacts", "get", "EID"], "contacts", "get_contact"),
    (["contacts", "resolve", "Quinn"], "contacts", "resolve_name"),
    (["tasks", "list"], "tasks", "list_tasks"),
    (["tasks", "create", "--subject", "S"], "tasks", "create_task"),
    (["tasks", "complete", "EID"], "tasks", "complete_task"),
    (["tasks", "get", "EID"], "tasks", "get_task"),
    (["tasks", "search", "q"], "tasks", "search_tasks"),
    (["categories", "list"], "categories", "list_categories"),
    (["categories", "set", "EID", "Red"], "categories", "set_category"),
    (["rules", "list"], "rules", "list_rules"),
    (["rules", "toggle", "My Rule"], "rules", "toggle_rule"),
    (["account", "whoami"], "account", "whoami"),
    (["account", "ooo"], "account", "get_out_of_office"),
    (["account", "ooo", "--on"], "account", "set_out_of_office"),
    (["account", "ooo", "--off"], "account", "set_out_of_office"),
    (["account", "mailboxes"], "account", "list_mailboxes"),
    (["account", "open-mailbox", "shared@example.com"], "account", "open_shared_mailbox"),
]


@pytest.mark.parametrize(
    "argv,module,function", COMMAND_DISPATCH, ids=lambda v: " ".join(v) if isinstance(v, list) else None
)
def test_every_command_dispatches_with_valid_kwargs(recorded, argv, module, function):
    result = runner.invoke(cli.app, argv)
    assert result.exit_code == 0, result.stdout + result.stderr
    assert (module, function) in recorded


# Commands that don't dispatch to an outlook_classic_cli.client.* function (and so
# can't use the recorder/COMMAND_DISPATCH machinery) get their own
# dedicated wiring test instead — see test_serve_command_wires_to_server_app.
NON_CLIENT_COMMANDS = {("serve",)}


def test_command_dispatch_table_covers_every_command():
    """Guard: a new command added to cli.py must gain a COMMAND_DISPATCH entry."""
    def walk(typer_app, prefix):
        for command in typer_app.registered_commands:
            yield tuple(prefix + [command.name])
        for group in typer_app.registered_groups:
            yield from walk(group.typer_instance, prefix + [group.name])

    registered = set(walk(cli.app, []))
    assert registered, "no commands discovered — the walk is broken"

    invocations = [tuple(argv) for argv, _, _ in COMMAND_DISPATCH]
    missing = {
        command
        for command in registered
        if command not in NON_CLIENT_COMMANDS
        and not any(argv[: len(command)] == command for argv in invocations)
    }
    assert not missing, f"commands with no dispatch test: {sorted(missing)}"


def test_serve_command_wires_to_server_app(monkeypatch):
    """'ol serve' has no client dispatch; verify it wires to uvicorn instead."""
    uvicorn = pytest.importorskip("uvicorn")
    pytest.importorskip("outlook_classic_cli.server.app")

    import outlook_classic_cli.server.app as server_app

    calls = {}

    def fake_create_app(db_path=None, poll_interval=None):
        calls["db_path"] = db_path
        calls["poll_interval"] = poll_interval
        return "FAKE_APP"

    def fake_run(app, host=None, port=None):
        calls["app"] = app
        calls["host"] = host
        calls["port"] = port

    monkeypatch.setattr(server_app, "create_app", fake_create_app)
    monkeypatch.setattr(uvicorn, "run", fake_run)

    result = runner.invoke(
        cli.app,
        ["serve", "--host", "0.0.0.0", "--port", "9000", "--db", "x.db", "--poll-interval", "30"],
    )

    assert result.exit_code == 0, result.stdout + result.stderr
    assert calls == {
        "db_path": "x.db", "poll_interval": 30.0, "app": "FAKE_APP", "host": "0.0.0.0", "port": 9000
    }


def test_mail_list_defaults(recorded):
    rc, out = run(["mail", "list"])
    assert rc == 0
    assert json.loads(out)["_called"] == "mail.list_mails"
    kw = recorded[("mail", "list_mails")]
    assert kw["folder"] == "inbox" and kw["limit"] == 25 and kw["unread_only"] is False


def test_mail_send_multiple_recipients(recorded):
    rc, _ = run(["mail", "send", "--to", "a@b.com", "--to", "c@d.com", "--subject", "Hi", "--body", "yo"])
    assert rc == 0
    assert recorded[("mail", "send_mail")]["to"] == ["a@b.com", "c@d.com"]


def test_mail_send_importance_passed_as_string(recorded):
    rc, _ = run(["mail", "send", "--to", "a@b.com", "--importance", "high"])
    assert rc == 0
    assert recorded[("mail", "send_mail")]["importance"] == "high"


def test_mail_drafts_edit_passes_changed_fields(recorded):
    rc, _ = run([
        "mail", "drafts", "edit", "EID",
        "--to", "a@b.com", "--to", "c@d.com", "--subject", "New", "--body", "hi",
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


def test_mail_attachments_list(recorded):
    rc, _ = run(["mail", "attachments", "list", "EID"])
    assert rc == 0
    assert recorded[("mail", "list_attachments")]["entry_id"] == "EID"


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


def test_mark_positive_flag_wins_over_negation(recorded):
    # Contradictory input resolves to read/flagged, not last-one-wins.
    run(["mail", "mark", "EID", "--read", "--unread", "--flag", "--unflag"])
    kw = recorded[("mail", "mark_mail")]
    assert kw["read"] is True and kw["flagged"] is True

    run(["mail", "mark", "EID", "--unread", "--read", "--unflag", "--flag"])
    kw = recorded[("mail", "mark_mail")]
    assert kw["read"] is True and kw["flagged"] is True


def test_rules_toggle_enable_disable(recorded):
    run(["rules", "toggle", "My Rule"])
    assert recorded[("rules", "toggle_rule")]["enabled"] is True
    run(["rules", "toggle", "My Rule", "--disable"])
    assert recorded[("rules", "toggle_rule")]["enabled"] is False


def test_ooo_with_no_flags_reads(recorded):
    rc, _ = run(["account", "ooo"])
    assert rc == 0
    assert ("account", "get_out_of_office") in recorded
    assert ("account", "set_out_of_office") not in recorded


def test_ooo_flag_translation(recorded):
    run(["account", "ooo", "--on"])
    assert recorded[("account", "set_out_of_office")]["enabled"] is True

    run(["account", "ooo", "--off"])
    assert recorded[("account", "set_out_of_office")]["enabled"] is False


def test_ooo_on_and_off_are_mutually_exclusive(recorded):
    result = runner.invoke(cli.app, ["account", "ooo", "--on", "--off"])
    assert result.exit_code == 2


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


@pytest.mark.parametrize("bad_flag", ["--recur-interval", "--recur-occurrences"])
def test_calendar_recurrence_bounds_are_usage_errors(recorded, bad_flag):
    # Below Recurrence's ge=1: rejected by the parser, not a pydantic traceback.
    result = runner.invoke(cli.app, [
        "calendar", "create", "--subject", "S",
        "--start", "2026-07-08T10:00", "--end", "2026-07-08T11:00",
        "--recur-type", "weekly", bad_flag, "0",
    ])
    assert result.exit_code == 2
    assert result.exception is None or isinstance(result.exception, SystemExit)


def test_calendar_respond_passes_response_string(recorded):
    run(["calendar", "respond", "EID", "accept"])
    kw = recorded[("calendar", "respond_event")]
    assert kw["response"] == "accept" and kw["send_response"] is True


def test_calendar_respond_rejects_bad_choice():
    result = runner.invoke(cli.app, ["calendar", "respond", "EID", "maybe"])
    assert result.exit_code != 0


def test_folders_list_wraps_in_items(recorded):
    # list_folders returns a list; the command wraps it as {count, items}.
    rc, out = run(["folders", "list"])
    assert rc == 0
    payload = json.loads(out)
    assert set(payload) == {"count", "items"}


def test_no_flags_invert_into_positive_client_kwargs(recorded):
    # Each --no-* flag maps to the client's positive keyword; check both states.
    run(["mail", "get", "EID"])
    assert recorded[("mail", "get_mail")]["include_body"] is True
    run(["mail", "get", "EID", "--no-body"])
    assert recorded[("mail", "get_mail")]["include_body"] is False

    run(["calendar", "list"])
    assert recorded[("calendar", "list_events")]["include_recurrences"] is True
    run(["calendar", "list", "--no-recurrences"])
    assert recorded[("calendar", "list_events")]["include_recurrences"] is False

    run(["contacts", "search", "q"])
    assert recorded[("contacts", "search_contacts")]["include_directory"] is True
    run(["contacts", "search", "q", "--no-directory"])
    assert recorded[("contacts", "search_contacts")]["include_directory"] is False

    run(["calendar", "respond", "EID", "accept"])
    assert recorded[("calendar", "respond_event")]["send_response"] is True
    run(["calendar", "respond", "EID", "accept", "--no-send"])
    assert recorded[("calendar", "respond_event")]["send_response"] is False


def test_headers_repeatable(recorded):
    run(["mail", "headers", "EID", "--header", "From", "--header", "Date"])
    assert recorded[("mail", "get_mail_headers")]["header_keys"] == ["From", "Date"]


def test_headers_omitted_is_none(recorded):
    run(["mail", "headers", "EID"])
    assert recorded[("mail", "get_mail_headers")]["header_keys"] is None


def test_markdown_flag_selects_markdown(recorded):
    # A dict without a recognized shape renders as a json code block in markdown.
    rc, out = run(["--markdown", "account", "whoami"])
    assert rc == 0
    assert out.startswith("```json")


def test_default_output_is_json(recorded):
    rc, out = run(["account", "whoami"])
    assert rc == 0
    json.loads(out)  # parses as plain JSON, no code fence


def test_json_flag_no_longer_exists(recorded):
    # --json was removed: it was a no-op since JSON is already the default.
    result = runner.invoke(cli.app, ["--json", "account", "whoami"])
    assert result.exit_code == 2


def _raise_on_connect(monkeypatch, exc):
    """Make entering the Outlook connection raise ``exc``."""
    import outlook_classic_cli.connection as connection

    class Boom:
        def __init__(self, *a, **k):
            pass

        def __enter__(self):
            raise exc

        def __exit__(self, *a):
            return False

    monkeypatch.setattr(connection, "OutlookConnection", Boom)


def test_connection_error_exit_code(monkeypatch):
    import outlook_classic_cli.connection as connection

    _raise_on_connect(monkeypatch, connection.OutlookConnectionError("no outlook"))
    rc, _ = run(["account", "whoami"])
    assert rc == 2


def test_outlook_error_exit_code(monkeypatch):
    from outlook_classic_cli.errors import OutlookError

    _raise_on_connect(monkeypatch, OutlookError("item not found"))
    result = runner.invoke(cli.app, ["account", "whoami"])
    assert result.exit_code == 1


def test_unexpected_error_exit_code(monkeypatch):
    _raise_on_connect(monkeypatch, RuntimeError("something odd"))
    result = runner.invoke(cli.app, ["account", "whoami"])
    assert result.exit_code == 1


def test_keyboard_interrupt_exit_code(monkeypatch):
    _raise_on_connect(monkeypatch, KeyboardInterrupt())
    result = runner.invoke(cli.app, ["account", "whoami"])
    assert result.exit_code == 130
