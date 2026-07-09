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


def _mail_list(args, outlook, ns):
    from outlook_cli.client import mail

    return mail.list_mails(
        outlook,
        ns,
        folder=args.folder,
        limit=args.limit,
        offset=args.offset,
        unread_only=args.unread_only,
        since=args.since,
        until=args.until,
        from_address=args.from_address,
    )


def _mail_search(args, outlook, ns):
    from outlook_cli.client import mail

    return mail.search_mails(
        outlook,
        ns,
        query=args.query,
        folder=args.folder,
        limit=args.limit,
        scope=args.scope,
    )


def _mail_get(args, outlook, ns):
    from outlook_cli.client import mail

    return mail.get_mail(
        outlook,
        ns,
        entry_id=args.entry_id,
        include_body=not args.no_body,
        include_html=args.html,
        max_body_chars=args.max_body_chars,
    )


def _mail_headers(args, outlook, ns):
    from outlook_cli.client import mail

    return mail.get_mail_headers(
        outlook,
        ns,
        entry_id=args.entry_id,
        header_keys=args.header or None,
    )


def _mail_send(args, outlook, ns):
    from outlook_cli.client import mail

    return mail.send_mail(
        outlook,
        ns,
        to=args.to,
        subject=args.subject,
        body=args.body,
        cc=args.cc,
        bcc=args.bcc,
        html=args.html,
        attachments=args.attach,
        importance=args.importance,
        save_only=args.save_only,
    )


def _mail_drafts_edit(args, outlook, ns):
    from outlook_cli.client import mail

    return mail.edit_draft(
        outlook,
        ns,
        entry_id=args.entry_id,
        to=args.to,
        subject=args.subject,
        body=args.body,
        cc=args.cc,
        bcc=args.bcc,
        html=args.html,
        attachments=args.attach,
        importance=args.importance,
    )


def _mail_drafts_send(args, outlook, ns):
    from outlook_cli.client import mail

    return mail.send_draft(outlook, ns, entry_id=args.entry_id)


def _mail_reply(args, outlook, ns):
    from outlook_cli.client import mail

    return mail.reply_mail(
        outlook,
        ns,
        entry_id=args.entry_id,
        body=args.body,
        reply_all=args.reply_all,
        html=args.html,
        attachments=args.attach,
        save_only=args.save_only,
    )


def _mail_forward(args, outlook, ns):
    from outlook_cli.client import mail

    return mail.forward_mail(
        outlook,
        ns,
        entry_id=args.entry_id,
        to=args.to,
        body=args.body,
        cc=args.cc,
        html=args.html,
        save_only=args.save_only,
    )


def _mail_move(args, outlook, ns):
    from outlook_cli.client import mail

    return mail.move_mail(
        outlook, ns, entry_id=args.entry_id, target_folder=args.target_folder
    )


def _mail_delete(args, outlook, ns):
    from outlook_cli.client import mail

    return mail.delete_mail(outlook, ns, entry_id=args.entry_id)


def _mail_mark(args, outlook, ns):
    from outlook_cli.client import mail

    read = True if args.read else (False if args.unread else None)
    flagged = True if args.flag else (False if args.unflag else None)
    return mail.mark_mail(
        outlook, ns, entry_id=args.entry_id, read=read, flagged=flagged
    )


def _mail_attachments_list(args, outlook, ns):
    from outlook_cli.client import mail

    return mail.list_attachments(outlook, ns, entry_id=args.entry_id)


def _mail_attachments_save(args, outlook, ns):
    from outlook_cli.client import mail

    return mail.save_attachments(
        outlook,
        ns,
        entry_id=args.entry_id,
        output_dir=args.output_dir,
        attachment_index=args.index,
    )


def _folders_list(args, outlook, ns):
    from outlook_cli.client import folders

    items = folders.list_folders(outlook, ns, root=args.root, max_depth=args.max_depth)
    return {"count": len(items), "items": items}


def _folders_create(args, outlook, ns):
    from outlook_cli.client import folders

    return folders.create_folder(outlook, ns, parent=args.parent, name=args.name)


def _calendar_list(args, outlook, ns):
    from outlook_cli.client import calendar

    return calendar.list_events(
        outlook,
        ns,
        start=args.start,
        end=args.end,
        limit=args.limit,
        include_recurrences=not args.no_recurrences,
    )


def _calendar_get(args, outlook, ns):
    from outlook_cli.client import calendar

    return calendar.get_event(outlook, ns, entry_id=args.entry_id)


def _calendar_create(args, outlook, ns):
    from outlook_cli.client import calendar
    from outlook_cli.schemas import Recurrence

    recurrence = None
    if args.recur_type:
        recurrence = Recurrence(
            type=args.recur_type,
            interval=args.recur_interval,
            occurrences=args.recur_occurrences,
            end_date=args.recur_end_date,
        )
    return calendar.create_event(
        outlook,
        ns,
        subject=args.subject,
        start=args.start,
        end=args.end,
        location=args.location,
        body=args.body,
        attendees=args.attendees,
        is_online_meeting=args.online,
        reminder_minutes=args.reminder_minutes,
        recurrence=recurrence,
    )


def _calendar_update(args, outlook, ns):
    from outlook_cli.client import calendar

    return calendar.update_event(
        outlook,
        ns,
        entry_id=args.entry_id,
        subject=args.subject,
        start=args.start,
        end=args.end,
        location=args.location,
        body=args.body,
    )


def _calendar_delete(args, outlook, ns):
    from outlook_cli.client import calendar

    return calendar.delete_event(outlook, ns, entry_id=args.entry_id)


def _calendar_respond(args, outlook, ns):
    from outlook_cli.client import calendar

    return calendar.respond_event(
        outlook,
        ns,
        entry_id=args.entry_id,
        response=args.response,
        send_response=not args.no_send,
    )


def _contacts_list(args, outlook, ns):
    from outlook_cli.client import contacts

    return contacts.list_contacts(outlook, ns, limit=args.limit, offset=args.offset)


def _contacts_search(args, outlook, ns):
    from outlook_cli.client import contacts

    return contacts.search_contacts(
        outlook,
        ns,
        query=args.query,
        limit=args.limit,
        include_directory=not args.no_directory,
    )


def _contacts_get(args, outlook, ns):
    from outlook_cli.client import contacts

    return contacts.get_contact(outlook, ns, entry_id=args.entry_id)


def _contacts_resolve(args, outlook, ns):
    from outlook_cli.client import contacts

    return contacts.resolve_name(outlook, ns, name=args.name)


def _tasks_list(args, outlook, ns):
    from outlook_cli.client import tasks

    return tasks.list_tasks(
        outlook, ns, limit=args.limit, include_completed=args.include_completed
    )


def _tasks_create(args, outlook, ns):
    from outlook_cli.client import tasks

    return tasks.create_task(
        outlook,
        ns,
        subject=args.subject,
        due_date=args.due_date,
        body=args.body,
        importance=args.importance,
        reminder=args.reminder,
    )


def _tasks_complete(args, outlook, ns):
    from outlook_cli.client import tasks

    return tasks.complete_task(outlook, ns, entry_id=args.entry_id)


def _categories_list(args, outlook, ns):
    from outlook_cli.client import categories

    return categories.list_categories(outlook, ns)


def _categories_set(args, outlook, ns):
    from outlook_cli.client import categories

    return categories.set_category(
        outlook, ns, entry_id=args.entry_id, categories=args.categories
    )


def _rules_list(args, outlook, ns):
    from outlook_cli.client import rules

    return rules.list_rules(outlook, ns)


def _rules_toggle(args, outlook, ns):
    from outlook_cli.client import rules

    enabled = not args.disable  # --disable off => enable
    return rules.toggle_rule(outlook, ns, rule_name=args.rule_name, enabled=enabled)


def _account_whoami(args, outlook, ns):
    from outlook_cli.client import account

    return account.whoami(outlook, ns)


def _account_ooo(args, outlook, ns):
    from outlook_cli.client import account

    return account.get_out_of_office(outlook, ns)


# --------------------------------------------------------------------------
# Parser construction
# --------------------------------------------------------------------------


def _add(sub, name, handler: Handler, help_text: str):
    parser = sub.add_parser(name, help=help_text, description=help_text)
    parser.set_defaults(_handler=handler)
    return parser


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="outlook",
        description="Command-line control of classic Microsoft Outlook (Windows, via COM).",
    )
    fmt = parser.add_mutually_exclusive_group()
    fmt.add_argument(
        "--markdown",
        dest="markdown",
        action="store_true",
        help="Render output as human-readable markdown (default is JSON).",
    )
    fmt.add_argument(
        "--json",
        dest="json",
        action="store_true",
        help="Force JSON output (the default).",
    )

    groups = parser.add_subparsers(dest="group", metavar="<group>", required=True)

    # ---- mail ----
    mail = groups.add_parser("mail", help="Read, search and send mail.")
    mail_cmds = mail.add_subparsers(dest="command", metavar="<command>", required=True)

    cmd = _add(mail_cmds, "list", _mail_list, "List mail in a folder, newest first.")
    cmd.add_argument(
        "--folder", default="inbox", help="Folder name or path (default: inbox)."
    )
    cmd.add_argument("--limit", type=int, default=25, help="Max items (1-100).")
    cmd.add_argument("--offset", type=int, default=0, help="Pagination offset.")
    cmd.add_argument("--unread-only", action="store_true", help="Only unread items.")
    cmd.add_argument("--since", help="ISO-8601 lower bound on received time.")
    cmd.add_argument("--until", help="ISO-8601 upper bound on received time.")
    cmd.add_argument(
        "--from-address", dest="from_address", help="Substring match on sender email."
    )

    cmd = _add(
        mail_cmds,
        "search",
        _mail_search,
        "Search a mail folder by subject, body or sender.",
    )
    cmd.add_argument("query", help="Search keywords or a raw DASL filter.")
    cmd.add_argument(
        "--folder", default="inbox", help="Folder to search (default: inbox)."
    )
    cmd.add_argument(
        "--scope",
        default="subject_body",
        choices=["subject_body", "subject", "from", "dasl"],
        help="Where to look (default: subject_body).",
    )
    cmd.add_argument("--limit", type=int, default=25, help="Max items (1-100).")

    cmd = _add(
        mail_cmds,
        "get",
        _mail_get,
        "Fetch body, metadata and attachment list for one mail.",
    )
    cmd.add_argument("entry_id", help="EntryID of the mail item.")
    cmd.add_argument("--no-body", action="store_true", help="Omit the plain-text body.")
    cmd.add_argument(
        "--html", action="store_true", help="Also include the raw HTML body."
    )
    cmd.add_argument(
        "--max-body-chars",
        dest="max_body_chars",
        type=int,
        default=10000,
        help="Truncate body beyond N chars (0 = no limit).",
    )

    cmd = _add(
        mail_cmds,
        "headers",
        _mail_headers,
        "List header names, or fetch selected header values.",
    )
    cmd.add_argument("entry_id", help="EntryID of the mail item.")
    cmd.add_argument(
        "--header",
        action="append",
        default=[],
        help="Header name to return (repeatable). Omit to list all names.",
    )

    cmd = _add(
        mail_cmds,
        "send",
        _mail_send,
        "Compose and send a new mail (or save to Drafts).",
    )
    cmd.add_argument("--to", nargs="+", required=True, help="Recipient address(es).")
    cmd.add_argument("--subject", default="", help="Subject line.")
    cmd.add_argument("--body", default="", help="Message body.")
    cmd.add_argument("--cc", nargs="*", help="CC recipient(s).")
    cmd.add_argument("--bcc", nargs="*", help="BCC recipient(s).")
    cmd.add_argument("--html", action="store_true", help="Treat body as HTML.")
    cmd.add_argument("--attach", nargs="*", help="Absolute path(s) to local file(s).")
    cmd.add_argument(
        "--importance", default="normal", choices=["low", "normal", "high"]
    )
    cmd.add_argument(
        "--save-only", action="store_true", help="Save to Drafts instead of sending."
    )

    cmd = _add(
        mail_cmds, "reply", _mail_reply, "Reply (or reply-all) to an existing mail."
    )
    cmd.add_argument("entry_id", help="EntryID of the mail to reply to.")
    cmd.add_argument(
        "--body", required=True, help="Reply body (quoted original appended)."
    )
    cmd.add_argument(
        "--reply-all", action="store_true", help="Reply to all recipients."
    )
    cmd.add_argument("--html", action="store_true", help="Treat body as HTML.")
    cmd.add_argument("--attach", nargs="*", help="Absolute path(s) to file(s).")
    cmd.add_argument(
        "--save-only", action="store_true", help="Save to Drafts instead of sending."
    )

    cmd = _add(
        mail_cmds,
        "forward",
        _mail_forward,
        "Forward an existing mail with an optional note.",
    )
    cmd.add_argument("entry_id", help="EntryID of the mail to forward.")
    cmd.add_argument("--to", nargs="+", required=True, help="Forward recipient(s).")
    cmd.add_argument(
        "--body", default="", help="Optional note above the forwarded mail."
    )
    cmd.add_argument("--cc", nargs="*", help="CC recipient(s).")
    cmd.add_argument("--html", action="store_true", help="Treat body as HTML.")
    cmd.add_argument(
        "--save-only", action="store_true", help="Save to Drafts instead of sending."
    )

    cmd = _add(mail_cmds, "move", _mail_move, "Move a mail to another folder.")
    cmd.add_argument("entry_id", help="EntryID of the mail to move.")
    cmd.add_argument("target_folder", help="Destination folder.")

    cmd = _add(
        mail_cmds, "delete", _mail_delete, "Delete a mail (moved to Deleted Items)."
    )
    cmd.add_argument("entry_id", help="EntryID of the mail to delete.")

    cmd = _add(
        mail_cmds, "mark", _mail_mark, "Toggle read state and/or follow-up flag."
    )
    cmd.add_argument("entry_id", help="EntryID of the mail.")
    cmd.add_argument("--read", action="store_true", help="Mark as read.")
    cmd.add_argument("--unread", action="store_true", help="Mark as unread.")
    cmd.add_argument("--flag", action="store_true", help="Flag for follow-up.")
    cmd.add_argument("--unflag", action="store_true", help="Clear the follow-up flag.")

    attachments = mail_cmds.add_parser(
        "attachments", help="List or save mail attachments."
    )
    attachment_cmds = attachments.add_subparsers(
        dest="subcommand", metavar="<subcommand>", required=True
    )

    cmd = _add(
        attachment_cmds, "list", _mail_attachments_list, "List attachments on a mail."
    )
    cmd.add_argument("entry_id", help="EntryID of the mail.")

    cmd = _add(
        attachment_cmds,
        "save",
        _mail_attachments_save,
        "Save mail attachments to a directory.",
    )
    cmd.add_argument("entry_id", help="EntryID of the mail.")
    cmd.add_argument("output_dir", help="Absolute directory under your user profile.")
    cmd.add_argument(
        "--index", type=int, help="1-indexed attachment. Omit to save all."
    )

    drafts = mail_cmds.add_parser("drafts", help="Edit or send saved drafts.")
    draft_cmds = drafts.add_subparsers(
        dest="subcommand", metavar="<subcommand>", required=True
    )

    cmd = _add(
        draft_cmds,
        "edit",
        _mail_drafts_edit,
        "Update fields on a saved draft (only the flags you pass change).",
    )
    cmd.add_argument("entry_id", help="EntryID of the draft.")
    cmd.add_argument("--to", nargs="+", help="Replace recipient address(es).")
    cmd.add_argument("--subject", help="Replace the subject line.")
    cmd.add_argument("--body", help="Replace the message body.")
    cmd.add_argument("--cc", nargs="*", help="Replace CC recipient(s).")
    cmd.add_argument("--bcc", nargs="*", help="Replace BCC recipient(s).")
    cmd.add_argument("--html", action="store_true", help="Treat --body as HTML.")
    cmd.add_argument(
        "--attach", nargs="*", help="Absolute path(s) to add as attachment(s)."
    )
    cmd.add_argument(
        "--importance", choices=["low", "normal", "high"], help="Set importance."
    )

    cmd = _add(draft_cmds, "send", _mail_drafts_send, "Send a saved draft as-is.")
    cmd.add_argument("entry_id", help="EntryID of the draft to send.")

    # ---- folders ----
    folders = groups.add_parser("folders", help="List and create mail folders.")
    folders_cmds = folders.add_subparsers(
        dest="command", metavar="<command>", required=True
    )

    cmd = _add(folders_cmds, "list", _folders_list, "List folders as a tree.")
    cmd.add_argument("--root", help="Start folder (default: whole default store).")
    cmd.add_argument(
        "--max-depth", dest="max_depth", type=int, default=4, help="Recursion depth."
    )

    cmd = _add(folders_cmds, "create", _folders_create, "Create a new subfolder.")
    cmd.add_argument("name", help="New folder name.")
    cmd.add_argument("--parent", help="Parent folder (default: Inbox).")

    # ---- calendar ----
    calendar = groups.add_parser("calendar", help="Manage calendar events / meetings.")
    calendar_cmds = calendar.add_subparsers(
        dest="command", metavar="<command>", required=True
    )

    cmd = _add(calendar_cmds, "list", _calendar_list, "List events in a date range.")
    cmd.add_argument("--start", help="ISO-8601 start (default: now).")
    cmd.add_argument("--end", help="ISO-8601 end (default: start + 14 days).")
    cmd.add_argument("--limit", type=int, default=50, help="Max events.")
    cmd.add_argument(
        "--no-recurrences", action="store_true", help="Don't expand recurring series."
    )

    cmd = _add(calendar_cmds, "get", _calendar_get, "Get full detail for one event.")
    cmd.add_argument("entry_id", help="EntryID of the event.")

    cmd = _add(
        calendar_cmds, "create", _calendar_create, "Create an appointment or meeting."
    )
    cmd.add_argument("--subject", required=True, help="Event subject.")
    cmd.add_argument("--start", required=True, help="ISO-8601 start.")
    cmd.add_argument("--end", required=True, help="ISO-8601 end.")
    cmd.add_argument("--location", help="Location.")
    cmd.add_argument("--body", help="Event body/notes.")
    cmd.add_argument(
        "--attendees", nargs="*", help="Attendee address(es); makes it a meeting."
    )
    cmd.add_argument("--online", action="store_true", help="Mark as an online meeting.")
    cmd.add_argument(
        "--reminder-minutes",
        dest="reminder_minutes",
        type=int,
        default=15,
        help="Reminder minutes before start.",
    )
    cmd.add_argument(
        "--recur-type",
        choices=["daily", "weekly", "monthly", "yearly"],
        help="Recurrence cadence.",
    )
    cmd.add_argument("--recur-interval", type=int, default=1, help="Every N units.")
    cmd.add_argument("--recur-occurrences", type=int, help="End after N occurrences.")
    cmd.add_argument("--recur-end-date", help="ISO-8601 date to end the series.")

    cmd = _add(
        calendar_cmds, "update", _calendar_update, "Update fields on an existing event."
    )
    cmd.add_argument("entry_id", help="EntryID of the event.")
    cmd.add_argument("--subject")
    cmd.add_argument("--start")
    cmd.add_argument("--end")
    cmd.add_argument("--location")
    cmd.add_argument("--body")

    cmd = _add(calendar_cmds, "delete", _calendar_delete, "Delete an event.")
    cmd.add_argument("entry_id", help="EntryID of the event.")

    cmd = _add(
        calendar_cmds,
        "respond",
        _calendar_respond,
        "Accept / tentative / decline a meeting.",
    )
    cmd.add_argument("entry_id", help="EntryID of the meeting.")
    cmd.add_argument("response", choices=["accept", "tentative", "decline"])
    cmd.add_argument(
        "--no-send", action="store_true", help="Don't send a response to the organizer."
    )

    # ---- contacts ----
    contacts = groups.add_parser("contacts", help="List, search and resolve contacts.")
    contacts_cmds = contacts.add_subparsers(
        dest="command", metavar="<command>", required=True
    )

    cmd = _add(
        contacts_cmds,
        "list",
        _contacts_list,
        "List contacts across all contact folders.",
    )
    cmd.add_argument("--limit", type=int, default=50, help="Max contacts.")
    cmd.add_argument("--offset", type=int, default=0, help="Pagination offset.")

    cmd = _add(
        contacts_cmds,
        "search",
        _contacts_search,
        "Search contacts (and the org directory).",
    )
    cmd.add_argument("query", help="Search words.")
    cmd.add_argument("--limit", type=int, default=25, help="Max results.")
    cmd.add_argument(
        "--no-directory", action="store_true", help="Skip the Global Address List."
    )

    cmd = _add(contacts_cmds, "get", _contacts_get, "Get full detail for one contact.")
    cmd.add_argument("entry_id", help="EntryID of the contact.")

    cmd = _add(
        contacts_cmds,
        "resolve",
        _contacts_resolve,
        "Resolve a name to an SMTP address.",
    )
    cmd.add_argument("name", help="Name or partial address to resolve.")

    # ---- tasks ----
    tasks = groups.add_parser("tasks", help="Manage tasks / to-dos.")
    tasks_cmds = tasks.add_subparsers(
        dest="command", metavar="<command>", required=True
    )

    cmd = _add(tasks_cmds, "list", _tasks_list, "List tasks, soonest due first.")
    cmd.add_argument("--limit", type=int, default=50, help="Max tasks.")
    cmd.add_argument(
        "--include-completed", action="store_true", help="Include completed tasks."
    )

    cmd = _add(tasks_cmds, "create", _tasks_create, "Create a task.")
    cmd.add_argument("--subject", required=True, help="Task subject.")
    cmd.add_argument("--due-date", dest="due_date", help="ISO-8601 due date.")
    cmd.add_argument("--body", help="Task notes.")
    cmd.add_argument(
        "--importance", default="normal", choices=["low", "normal", "high"]
    )
    cmd.add_argument("--reminder", help="ISO-8601 reminder time.")

    cmd = _add(tasks_cmds, "complete", _tasks_complete, "Mark a task complete.")
    cmd.add_argument("entry_id", help="EntryID of the task.")

    # ---- categories ----
    categories = groups.add_parser(
        "categories", help="List categories, set them on items."
    )
    categories_cmds = categories.add_subparsers(
        dest="command", metavar="<command>", required=True
    )

    _add(categories_cmds, "list", _categories_list, "List all color categories.")

    cmd = _add(categories_cmds, "set", _categories_set, "Set categories on an item.")
    cmd.add_argument("entry_id", help="EntryID of the item.")
    cmd.add_argument("categories", help="Comma-separated category names.")

    # ---- rules ----
    rules = groups.add_parser("rules", help="List and toggle mail rules.")
    rules_cmds = rules.add_subparsers(
        dest="command", metavar="<command>", required=True
    )

    _add(rules_cmds, "list", _rules_list, "List mail rules and their on/off state.")

    cmd = _add(
        rules_cmds, "toggle", _rules_toggle, "Enable or disable a mail rule by name."
    )
    cmd.add_argument("rule_name", help="Exact rule name.")
    cmd.add_argument(
        "--disable", action="store_true", help="Disable the rule (default: enable)."
    )

    # ---- account ----
    account = groups.add_parser("account", help="Account / mailbox info.")
    account_cmds = account.add_subparsers(
        dest="command", metavar="<command>", required=True
    )
    _add(
        account_cmds,
        "whoami",
        _account_whoami,
        "Show the bound mailbox, accounts and local time.",
    )
    _add(
        account_cmds, "ooo", _account_ooo, "Read the Out-of-Office (auto-reply) state."
    )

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
