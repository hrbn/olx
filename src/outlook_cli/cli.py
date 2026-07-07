"""``outlook`` command-line interface for classic Outlook on Windows.

Grouped subcommands mirror the old MCP tool categories::

    outlook mail list --folder inbox --limit 10
    outlook mail send --to a@b.com --subject Hi --body "hello"
    outlook calendar list --start 2026-07-07 --end 2026-07-14
    outlook contacts search --query "Quinn"
    outlook account whoami

Output is JSON by default (script-friendly); pass ``--markdown`` for a
human-readable rendering. Each command talks to the local Outlook
desktop app over COM via :class:`OutlookConnection`; client modules are
imported lazily so ``--help`` works on any platform.
"""

from __future__ import annotations

import argparse
import sys
from typing import Any, Callable

from outlook_cli.utils.formatting import format_response

# A handler takes the parsed args plus the live COM handles and returns
# the raw payload (dict/list) to be formatted for output.
Handler = Callable[[argparse.Namespace, Any, Any], Any]


# --------------------------------------------------------------------------
# Handlers — one per command. Client modules are imported inside each so
# importing this module never pulls in pywin32 (keeps --help cross-platform).
# --------------------------------------------------------------------------

def _mail_list(a, outlook, ns):
    from outlook_cli.client import mail
    return mail.list_mails(
        outlook, ns,
        folder=a.folder, limit=a.limit, offset=a.offset,
        unread_only=a.unread_only, since=a.since, until=a.until,
        from_address=a.from_address,
    )


def _mail_search(a, outlook, ns):
    from outlook_cli.client import mail
    return mail.search_mails(
        outlook, ns, query=a.query, folder=a.folder, limit=a.limit, scope=a.scope,
    )


def _mail_get(a, outlook, ns):
    from outlook_cli.client import mail
    return mail.get_mail(
        outlook, ns, entry_id=a.entry_id, include_body=not a.no_body,
        include_html=a.html, max_body_chars=a.max_body_chars,
    )


def _mail_headers(a, outlook, ns):
    from outlook_cli.client import mail
    return mail.get_mail_headers(
        outlook, ns, entry_id=a.entry_id, header_keys=a.header or None,
    )


def _mail_send(a, outlook, ns):
    from outlook_cli.client import mail
    return mail.send_mail(
        outlook, ns, to=a.to, subject=a.subject, body=a.body, cc=a.cc, bcc=a.bcc,
        html=a.html, attachments=a.attach, importance=a.importance, save_only=a.save_only,
    )


def _mail_reply(a, outlook, ns):
    from outlook_cli.client import mail
    return mail.reply_mail(
        outlook, ns, entry_id=a.entry_id, body=a.body, reply_all=a.reply_all,
        html=a.html, attachments=a.attach,
    )


def _mail_forward(a, outlook, ns):
    from outlook_cli.client import mail
    return mail.forward_mail(
        outlook, ns, entry_id=a.entry_id, to=a.to, body=a.body, cc=a.cc, html=a.html,
    )


def _mail_move(a, outlook, ns):
    from outlook_cli.client import mail
    return mail.move_mail(outlook, ns, entry_id=a.entry_id, target_folder=a.target_folder)


def _mail_delete(a, outlook, ns):
    from outlook_cli.client import mail
    return mail.delete_mail(outlook, ns, entry_id=a.entry_id)


def _mail_mark(a, outlook, ns):
    from outlook_cli.client import mail
    read = True if a.read else (False if a.unread else None)
    flagged = True if a.flag else (False if a.unflag else None)
    return mail.mark_mail(outlook, ns, entry_id=a.entry_id, read=read, flagged=flagged)


def _mail_attachments_list(a, outlook, ns):
    from outlook_cli.client import mail
    return mail.list_attachments(outlook, ns, entry_id=a.entry_id)


def _mail_attachments_save(a, outlook, ns):
    from outlook_cli.client import mail
    return mail.save_attachments(
        outlook, ns, entry_id=a.entry_id, output_dir=a.output_dir,
        attachment_index=a.index,
    )


def _folders_list(a, outlook, ns):
    from outlook_cli.client import folders
    items = folders.list_folders(outlook, ns, root=a.root, max_depth=a.max_depth)
    return {"count": len(items), "items": items}


def _folders_create(a, outlook, ns):
    from outlook_cli.client import folders
    return folders.create_folder(outlook, ns, parent=a.parent, name=a.name)


def _calendar_list(a, outlook, ns):
    from outlook_cli.client import calendar
    return calendar.list_events(
        outlook, ns, start=a.start, end=a.end, limit=a.limit,
        include_recurrences=not a.no_recurrences,
    )


def _calendar_get(a, outlook, ns):
    from outlook_cli.client import calendar
    return calendar.get_event(outlook, ns, entry_id=a.entry_id)


def _calendar_create(a, outlook, ns):
    from outlook_cli.client import calendar
    from outlook_cli.schemas import Recurrence
    recurrence = None
    if a.recur_type:
        recurrence = Recurrence(
            type=a.recur_type, interval=a.recur_interval,
            occurrences=a.recur_occurrences, end_date=a.recur_end_date,
        )
    return calendar.create_event(
        outlook, ns, subject=a.subject, start=a.start, end=a.end, location=a.location,
        body=a.body, attendees=a.attendees, is_online_meeting=a.online,
        reminder_minutes=a.reminder_minutes, recurrence=recurrence,
    )


def _calendar_update(a, outlook, ns):
    from outlook_cli.client import calendar
    return calendar.update_event(
        outlook, ns, entry_id=a.entry_id, subject=a.subject, start=a.start,
        end=a.end, location=a.location, body=a.body,
    )


def _calendar_delete(a, outlook, ns):
    from outlook_cli.client import calendar
    return calendar.delete_event(outlook, ns, entry_id=a.entry_id)


def _calendar_respond(a, outlook, ns):
    from outlook_cli.client import calendar
    return calendar.respond_event(
        outlook, ns, entry_id=a.entry_id, response=a.response,
        send_response=not a.no_send,
    )


def _contacts_list(a, outlook, ns):
    from outlook_cli.client import contacts
    return contacts.list_contacts(outlook, ns, limit=a.limit, offset=a.offset)


def _contacts_search(a, outlook, ns):
    from outlook_cli.client import contacts
    return contacts.search_contacts(
        outlook, ns, query=a.query, limit=a.limit,
        include_directory=not a.no_directory,
    )


def _contacts_get(a, outlook, ns):
    from outlook_cli.client import contacts
    return contacts.get_contact(outlook, ns, entry_id=a.entry_id)


def _contacts_resolve(a, outlook, ns):
    from outlook_cli.client import contacts
    return contacts.resolve_name(outlook, ns, name=a.name)


def _tasks_list(a, outlook, ns):
    from outlook_cli.client import tasks
    return tasks.list_tasks(outlook, ns, limit=a.limit, include_completed=a.include_completed)


def _tasks_create(a, outlook, ns):
    from outlook_cli.client import tasks
    return tasks.create_task(
        outlook, ns, subject=a.subject, due_date=a.due_date, body=a.body,
        importance=a.importance, reminder=a.reminder,
    )


def _tasks_complete(a, outlook, ns):
    from outlook_cli.client import tasks
    return tasks.complete_task(outlook, ns, entry_id=a.entry_id)


def _categories_list(a, outlook, ns):
    from outlook_cli.client import categories
    return categories.list_categories(outlook, ns)


def _categories_set(a, outlook, ns):
    from outlook_cli.client import categories
    return categories.set_category(outlook, ns, entry_id=a.entry_id, categories=a.categories)


def _rules_list(a, outlook, ns):
    from outlook_cli.client import rules
    return rules.list_rules(outlook, ns)


def _rules_toggle(a, outlook, ns):
    from outlook_cli.client import rules
    enabled = not a.disable  # --disable off => enable
    return rules.toggle_rule(outlook, ns, rule_name=a.rule_name, enabled=enabled)


def _ooo_get(a, outlook, ns):
    from outlook_cli.client import ooo
    return ooo.get_out_of_office(outlook, ns)


def _account_whoami(a, outlook, ns):
    from outlook_cli.client import account
    return account.whoami(outlook, ns)


# --------------------------------------------------------------------------
# Parser construction
# --------------------------------------------------------------------------

def _add(sub, name, handler: Handler, help_text: str):
    p = sub.add_parser(name, help=help_text, description=help_text)
    p.set_defaults(_handler=handler)
    return p


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="outlook",
        description="Command-line control of classic Microsoft Outlook (Windows, via COM).",
    )
    fmt = parser.add_mutually_exclusive_group()
    fmt.add_argument(
        "--markdown", dest="markdown", action="store_true",
        help="Render output as human-readable markdown (default is JSON).",
    )
    fmt.add_argument(
        "--json", dest="json", action="store_true",
        help="Force JSON output (the default).",
    )

    groups = parser.add_subparsers(dest="group", metavar="<group>", required=True)

    # ---- mail ----
    mail = groups.add_parser("mail", help="Read, search and send mail.")
    m = mail.add_subparsers(dest="command", metavar="<command>", required=True)

    p = _add(m, "list", _mail_list, "List mail in a folder, newest first.")
    p.add_argument("--folder", default="inbox", help="Folder name or path (default: inbox).")
    p.add_argument("--limit", type=int, default=25, help="Max items (1-100).")
    p.add_argument("--offset", type=int, default=0, help="Pagination offset.")
    p.add_argument("--unread-only", action="store_true", help="Only unread items.")
    p.add_argument("--since", help="ISO-8601 lower bound on received time.")
    p.add_argument("--until", help="ISO-8601 upper bound on received time.")
    p.add_argument("--from-address", dest="from_address", help="Substring match on sender email.")

    p = _add(m, "search", _mail_search, "Search a mail folder by subject, body or sender.")
    p.add_argument("query", help="Search keywords or a raw DASL filter.")
    p.add_argument("--folder", default="inbox", help="Folder to search (default: inbox).")
    p.add_argument("--scope", default="subject_body",
                   choices=["subject_body", "subject", "from", "dasl"],
                   help="Where to look (default: subject_body).")
    p.add_argument("--limit", type=int, default=25, help="Max items (1-100).")

    p = _add(m, "get", _mail_get, "Fetch body, metadata and attachment list for one mail.")
    p.add_argument("entry_id", help="EntryID of the mail item.")
    p.add_argument("--no-body", action="store_true", help="Omit the plain-text body.")
    p.add_argument("--html", action="store_true", help="Also include the raw HTML body.")
    p.add_argument("--max-body-chars", dest="max_body_chars", type=int, default=10000,
                   help="Truncate body beyond N chars (0 = no limit).")

    p = _add(m, "headers", _mail_headers, "List header names, or fetch selected header values.")
    p.add_argument("entry_id", help="EntryID of the mail item.")
    p.add_argument("--header", action="append", default=[],
                   help="Header name to return (repeatable). Omit to list all names.")

    p = _add(m, "send", _mail_send, "Compose and send a new mail (or save to Drafts).")
    p.add_argument("--to", nargs="+", required=True, help="Recipient address(es).")
    p.add_argument("--subject", default="", help="Subject line.")
    p.add_argument("--body", default="", help="Message body.")
    p.add_argument("--cc", nargs="*", help="CC recipient(s).")
    p.add_argument("--bcc", nargs="*", help="BCC recipient(s).")
    p.add_argument("--html", action="store_true", help="Treat body as HTML.")
    p.add_argument("--attach", nargs="*", help="Absolute path(s) to local file(s).")
    p.add_argument("--importance", default="normal", choices=["low", "normal", "high"])
    p.add_argument("--save-only", action="store_true", help="Save to Drafts instead of sending.")

    p = _add(m, "reply", _mail_reply, "Reply (or reply-all) to an existing mail.")
    p.add_argument("entry_id", help="EntryID of the mail to reply to.")
    p.add_argument("--body", required=True, help="Reply body (quoted original appended).")
    p.add_argument("--reply-all", action="store_true", help="Reply to all recipients.")
    p.add_argument("--html", action="store_true", help="Treat body as HTML.")
    p.add_argument("--attach", nargs="*", help="Absolute path(s) to file(s).")

    p = _add(m, "forward", _mail_forward, "Forward an existing mail with an optional note.")
    p.add_argument("entry_id", help="EntryID of the mail to forward.")
    p.add_argument("--to", nargs="+", required=True, help="Forward recipient(s).")
    p.add_argument("--body", default="", help="Optional note above the forwarded mail.")
    p.add_argument("--cc", nargs="*", help="CC recipient(s).")
    p.add_argument("--html", action="store_true", help="Treat body as HTML.")

    p = _add(m, "move", _mail_move, "Move a mail to another folder.")
    p.add_argument("entry_id", help="EntryID of the mail to move.")
    p.add_argument("target_folder", help="Destination folder.")

    p = _add(m, "delete", _mail_delete, "Delete a mail (moved to Deleted Items).")
    p.add_argument("entry_id", help="EntryID of the mail to delete.")

    p = _add(m, "mark", _mail_mark, "Toggle read state and/or follow-up flag.")
    p.add_argument("entry_id", help="EntryID of the mail.")
    p.add_argument("--read", action="store_true", help="Mark as read.")
    p.add_argument("--unread", action="store_true", help="Mark as unread.")
    p.add_argument("--flag", action="store_true", help="Flag for follow-up.")
    p.add_argument("--unflag", action="store_true", help="Clear the follow-up flag.")

    attachments = m.add_parser("attachments", help="List or save mail attachments.")
    at = attachments.add_subparsers(dest="subcommand", metavar="<subcommand>", required=True)

    p = _add(at, "list", _mail_attachments_list, "List attachments on a mail.")
    p.add_argument("entry_id", help="EntryID of the mail.")

    p = _add(at, "save", _mail_attachments_save, "Save mail attachments to a directory.")
    p.add_argument("entry_id", help="EntryID of the mail.")
    p.add_argument("output_dir", help="Absolute directory under your user profile.")
    p.add_argument("--index", type=int, help="1-indexed attachment. Omit to save all.")

    # ---- folders ----
    folders = groups.add_parser("folders", help="List and create mail folders.")
    f = folders.add_subparsers(dest="command", metavar="<command>", required=True)

    p = _add(f, "list", _folders_list, "List folders as a tree.")
    p.add_argument("--root", help="Start folder (default: whole default store).")
    p.add_argument("--max-depth", dest="max_depth", type=int, default=4, help="Recursion depth.")

    p = _add(f, "create", _folders_create, "Create a new subfolder.")
    p.add_argument("name", help="New folder name.")
    p.add_argument("--parent", help="Parent folder (default: Inbox).")

    # ---- calendar ----
    calendar = groups.add_parser("calendar", help="Manage calendar events / meetings.")
    c = calendar.add_subparsers(dest="command", metavar="<command>", required=True)

    p = _add(c, "list", _calendar_list, "List events in a date range.")
    p.add_argument("--start", help="ISO-8601 start (default: now).")
    p.add_argument("--end", help="ISO-8601 end (default: start + 14 days).")
    p.add_argument("--limit", type=int, default=50, help="Max events.")
    p.add_argument("--no-recurrences", action="store_true", help="Don't expand recurring series.")

    p = _add(c, "get", _calendar_get, "Get full detail for one event.")
    p.add_argument("entry_id", help="EntryID of the event.")

    p = _add(c, "create", _calendar_create, "Create an appointment or meeting.")
    p.add_argument("--subject", required=True, help="Event subject.")
    p.add_argument("--start", required=True, help="ISO-8601 start.")
    p.add_argument("--end", required=True, help="ISO-8601 end.")
    p.add_argument("--location", help="Location.")
    p.add_argument("--body", help="Event body/notes.")
    p.add_argument("--attendees", nargs="*", help="Attendee address(es); makes it a meeting.")
    p.add_argument("--online", action="store_true", help="Mark as an online meeting.")
    p.add_argument("--reminder-minutes", dest="reminder_minutes", type=int, default=15,
                   help="Reminder minutes before start.")
    p.add_argument("--recur-type", choices=["daily", "weekly", "monthly", "yearly"],
                   help="Recurrence cadence.")
    p.add_argument("--recur-interval", type=int, default=1, help="Every N units.")
    p.add_argument("--recur-occurrences", type=int, help="End after N occurrences.")
    p.add_argument("--recur-end-date", help="ISO-8601 date to end the series.")

    p = _add(c, "update", _calendar_update, "Update fields on an existing event.")
    p.add_argument("entry_id", help="EntryID of the event.")
    p.add_argument("--subject")
    p.add_argument("--start")
    p.add_argument("--end")
    p.add_argument("--location")
    p.add_argument("--body")

    p = _add(c, "delete", _calendar_delete, "Delete an event.")
    p.add_argument("entry_id", help="EntryID of the event.")

    p = _add(c, "respond", _calendar_respond, "Accept / tentative / decline a meeting.")
    p.add_argument("entry_id", help="EntryID of the meeting.")
    p.add_argument("response", choices=["accept", "tentative", "decline"])
    p.add_argument("--no-send", action="store_true", help="Don't send a response to the organizer.")

    # ---- contacts ----
    contacts = groups.add_parser("contacts", help="List, search and resolve contacts.")
    ct = contacts.add_subparsers(dest="command", metavar="<command>", required=True)

    p = _add(ct, "list", _contacts_list, "List contacts across all contact folders.")
    p.add_argument("--limit", type=int, default=50, help="Max contacts.")
    p.add_argument("--offset", type=int, default=0, help="Pagination offset.")

    p = _add(ct, "search", _contacts_search, "Search contacts (and the org directory).")
    p.add_argument("query", help="Search words.")
    p.add_argument("--limit", type=int, default=25, help="Max results.")
    p.add_argument("--no-directory", action="store_true", help="Skip the Global Address List.")

    p = _add(ct, "get", _contacts_get, "Get full detail for one contact.")
    p.add_argument("entry_id", help="EntryID of the contact.")

    p = _add(ct, "resolve", _contacts_resolve, "Resolve a name to an SMTP address.")
    p.add_argument("name", help="Name or partial address to resolve.")

    # ---- tasks ----
    tasks = groups.add_parser("tasks", help="Manage tasks / to-dos.")
    t = tasks.add_subparsers(dest="command", metavar="<command>", required=True)

    p = _add(t, "list", _tasks_list, "List tasks, soonest due first.")
    p.add_argument("--limit", type=int, default=50, help="Max tasks.")
    p.add_argument("--include-completed", action="store_true", help="Include completed tasks.")

    p = _add(t, "create", _tasks_create, "Create a task.")
    p.add_argument("--subject", required=True, help="Task subject.")
    p.add_argument("--due-date", dest="due_date", help="ISO-8601 due date.")
    p.add_argument("--body", help="Task notes.")
    p.add_argument("--importance", default="normal", choices=["low", "normal", "high"])
    p.add_argument("--reminder", help="ISO-8601 reminder time.")

    p = _add(t, "complete", _tasks_complete, "Mark a task complete.")
    p.add_argument("entry_id", help="EntryID of the task.")

    # ---- categories ----
    categories = groups.add_parser("categories", help="List categories, set them on items.")
    cat = categories.add_subparsers(dest="command", metavar="<command>", required=True)

    _add(cat, "list", _categories_list, "List all color categories.")

    p = _add(cat, "set", _categories_set, "Set categories on an item.")
    p.add_argument("entry_id", help="EntryID of the item.")
    p.add_argument("categories", help="Comma-separated category names.")

    # ---- rules ----
    rules = groups.add_parser("rules", help="List and toggle mail rules.")
    r = rules.add_subparsers(dest="command", metavar="<command>", required=True)

    _add(r, "list", _rules_list, "List mail rules and their on/off state.")

    p = _add(r, "toggle", _rules_toggle, "Enable or disable a mail rule by name.")
    p.add_argument("rule_name", help="Exact rule name.")
    p.add_argument("--disable", action="store_true", help="Disable the rule (default: enable).")

    # ---- ooo ----
    ooo = groups.add_parser("ooo", help="Out-of-Office status.")
    o = ooo.add_subparsers(dest="command", metavar="<command>", required=True)
    _add(o, "get", _ooo_get, "Read the Out-of-Office (auto-reply) state.")

    # ---- account ----
    account = groups.add_parser("account", help="Account / mailbox info.")
    ac = account.add_subparsers(dest="command", metavar="<command>", required=True)
    _add(ac, "whoami", _account_whoami, "Show the bound mailbox, accounts and local time.")

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    fmt = "markdown" if getattr(args, "markdown", False) else "json"

    handler: Handler = args._handler

    from outlook_cli.connection import OutlookConnection, OutlookConnectionError
    from outlook_cli.errors import OutlookError, format_com_error

    try:
        with OutlookConnection() as (outlook, namespace):
            result = handler(args, outlook, namespace)
    except OutlookConnectionError as exc:
        print(str(exc), file=sys.stderr)
        return 2
    except OutlookError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1
    except KeyboardInterrupt:
        print("Interrupted.", file=sys.stderr)
        return 130
    except BaseException as exc:  # noqa: BLE001
        print(f"Error: {format_com_error(exc)}", file=sys.stderr)
        return 1

    print(format_response(result, fmt))
    return 0


if __name__ == "__main__":
    sys.exit(main())
