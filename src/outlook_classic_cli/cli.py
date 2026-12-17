"""``ol`` command-line control of classic Outlook on Windows.

    ol mail list --folder inbox --limit 10
    ol mail send --to a@b.com --subject Hi --body "hello"
    ol calendar list --start 2026-07-07 --end 2026-07-14
    ol contacts search --query "Quinn"
    ol account whoami

Output is JSON by default. Pass ``--markdown`` for a
human-readable rendering.

Options that accept several values are repeatable, one flag per value::

    ol mail send --to a@b.com --to c@d.com --subject Hi
"""

from __future__ import annotations

from contextvars import ContextVar
from importlib.metadata import version as _package_version
from typing import Annotated, Any, Callable, Optional

import typer

from outlook_classic_cli import REPOSITORY_URL
from outlook_classic_cli.schemas import (
    Importance,
    MeetingResponse,
    RecurrenceType,
    ResponseFormat,
    SearchScope,
)
from outlook_classic_cli.utils.formatting import format_response

# The CLI output format flows from the root callback into every command body
# without threading typer.Context through ~30 signatures. Typer 0.26 vendors
# click and exposes no public get_current_context(), so we store the choice
# in a ContextVar. This keeps concurrent app() invocations (server embedding,
# parallel tests) from trampling each other.
_output_format: ContextVar[ResponseFormat] = ContextVar(
    "output_format", default=ResponseFormat.JSON
)


# An operation takes the live COM handles and returns the raw payload
# (dict/list) to be formatted for output.
Operation = Callable[[Any, Any], Any]


def _execute(operation: Operation) -> None:
    """Open Outlook, run ``operation``, print its payload, map errors to exit codes."""
    from outlook_classic_cli.connection import OutlookConnection, OutlookConnectionError
    from outlook_classic_cli.errors import OutlookError, format_com_error

    try:
        with OutlookConnection() as (outlook, namespace):
            result = operation(outlook, namespace)
    except OutlookConnectionError as exc:
        typer.echo(str(exc), err=True)
        raise typer.Exit(2) from exc
    except OutlookError as exc:
        typer.echo(f"Error: {exc}", err=True)
        raise typer.Exit(1) from exc
    except KeyboardInterrupt as exc:
        typer.echo("Interrupted.", err=True)
        raise typer.Exit(130) from exc
    except BaseException as exc:  # noqa: BLE001
        typer.echo(f"Error: {format_com_error(exc)}", err=True)
        raise typer.Exit(1) from exc

    typer.echo(format_response(result, _output_format.get()))


def _command_group(help_text: str, name: str | None = None) -> typer.Typer:
    """Build a command group.

    ``rich_markup_mode=None`` keeps ``--help`` from pulling in rich,
    markdown-it and pygments, which roughly doubles help latency for no
    gain on a script-oriented CLI.
    """
    return typer.Typer(
        name=name, help=help_text, no_args_is_help=True, rich_markup_mode=None
    )


app = _command_group(
    "Command-line control of classic Microsoft Outlook (Windows, via COM).",
    name="ol",
)
mail_app = _command_group("Read, search and send mail.")
attachments_app = _command_group("List or save mail attachments.")
drafts_app = _command_group("Edit or send saved drafts.")
folders_app = _command_group("List and create mail folders.")
calendar_app = _command_group("Manage calendar events / meetings.")
contacts_app = _command_group("List, search and resolve contacts.")
tasks_app = _command_group("Manage tasks / to-dos.")
categories_app = _command_group("List categories, set them on items.")
rules_app = _command_group("List and toggle mail rules.")
account_app = _command_group("Account / mailbox info.")

mail_app.add_typer(attachments_app, name="attachments")
mail_app.add_typer(drafts_app, name="drafts")
app.add_typer(mail_app, name="mail")
app.add_typer(folders_app, name="folders")
app.add_typer(calendar_app, name="calendar")
app.add_typer(contacts_app, name="contacts")
app.add_typer(tasks_app, name="tasks")
app.add_typer(categories_app, name="categories")
app.add_typer(rules_app, name="rules")
app.add_typer(account_app, name="account")


def _print_version(context: typer.Context, should_print: bool) -> None:
    """Eager ``--version`` handler: print and exit before a command is required."""
    if not should_print or context.resilient_parsing:
        return
    typer.echo(f"ol {_package_version('outlook-classic-cli')}")
    typer.echo(REPOSITORY_URL)
    raise typer.Exit()


@app.callback()
def select_output_format(
    markdown: Annotated[
        bool,
        typer.Option(
            "--markdown",
            help="Render output as human-readable markdown (default is JSON).",
        ),
    ] = False,
    version: Annotated[
        bool,
        typer.Option(
            "--version",
            callback=_print_version,
            is_eager=True,
            help="Show the version and repository URL, then exit.",
        ),
    ] = False,
) -> None:

    _output_format.set(ResponseFormat.MARKDOWN if markdown else ResponseFormat.JSON)


# --------------------------------------------------------------------------
# mail
# --------------------------------------------------------------------------


@mail_app.command("list")
def mail_list(
    folder: Annotated[str, typer.Option(help="Folder name or path.")] = "inbox",
    limit: Annotated[int, typer.Option(help="Max items (1-100).")] = 25,
    offset: Annotated[int, typer.Option(help="Pagination offset.")] = 0,
    unread_only: Annotated[
        bool, typer.Option("--unread-only", help="Only unread items.")
    ] = False,
    since: Annotated[
        Optional[str], typer.Option(help="ISO-8601 lower bound on received time.")
    ] = None,
    until: Annotated[
        Optional[str], typer.Option(help="ISO-8601 upper bound on received time.")
    ] = None,
    from_address: Annotated[
        Optional[str], typer.Option(help="Substring match on sender email.")
    ] = None,
) -> None:
    """List mail in a folder, newest first."""
    from outlook_classic_cli.client import mail

    _execute(
        lambda outlook, ns: mail.list_mails(
            outlook,
            ns,
            folder=folder,
            limit=limit,
            offset=offset,
            unread_only=unread_only,
            since=since,
            until=until,
            from_address=from_address,
        )
    )


@mail_app.command("search")
def mail_search(
    query: Annotated[str, typer.Argument(help="Search keywords or a raw DASL filter.")],
    folder: Annotated[str, typer.Option(help="Folder to search.")] = "inbox",
    scope: Annotated[
        SearchScope, typer.Option(help="Where to look.")
    ] = SearchScope.SUBJECT_BODY,
    limit: Annotated[int, typer.Option(help="Max items (1-100).")] = 25,
) -> None:
    """Search a mail folder by subject, body or sender."""
    from outlook_classic_cli.client import mail

    _execute(
        lambda outlook, ns: mail.search_mails(
            outlook, ns, query=query, folder=folder, limit=limit, scope=scope.value
        )
    )


@mail_app.command("get")
def mail_get(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the mail item.")],
    no_body: Annotated[
        bool, typer.Option("--no-body", help="Omit the plain-text body.")
    ] = False,
    html: Annotated[
        bool, typer.Option("--html", help="Also include the raw HTML body.")
    ] = False,
    max_body_chars: Annotated[
        int, typer.Option(help="Truncate body beyond N chars (0 = no limit).")
    ] = 10000,
) -> None:
    """Fetch body, metadata and attachment list for one mail."""
    from outlook_classic_cli.client import mail

    _execute(
        lambda outlook, ns: mail.get_mail(
            outlook,
            ns,
            entry_id=entry_id,
            include_body=not no_body,
            include_html=html,
            max_body_chars=max_body_chars,
        )
    )


@mail_app.command("headers")
def mail_headers(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the mail item.")],
    header: Annotated[
        Optional[list[str]],
        typer.Option(
            help="Header name to return (repeatable). Omit to list all names."
        ),
    ] = None,
) -> None:
    """List header names, or fetch selected header values."""
    from outlook_classic_cli.client import mail

    _execute(
        lambda outlook, ns: mail.get_mail_headers(
            outlook, ns, entry_id=entry_id, header_keys=header
        )
    )


@mail_app.command("thread")
def mail_thread(
    entry_id: Annotated[str, typer.Argument(help="EntryID of a mail in the thread.")],
    folder: Annotated[
        Optional[str],
        typer.Option(help="Folder to search if conversation view is unavailable."),
    ] = None,
) -> None:
    """Fetch every message in the mail's conversation thread."""
    from outlook_classic_cli.client import mail

    _execute(
        lambda outlook, ns: mail.get_conversation_thread(
            outlook, ns, entry_id=entry_id, folder=folder
        )
    )


@mail_app.command("send")
def mail_send(
    to: Annotated[list[str], typer.Option(help="Recipient address (repeatable).")],
    subject: Annotated[str, typer.Option(help="Subject line.")] = "",
    body: Annotated[str, typer.Option(help="Message body.")] = "",
    cc: Annotated[
        Optional[list[str]], typer.Option(help="CC recipient (repeatable).")
    ] = None,
    bcc: Annotated[
        Optional[list[str]], typer.Option(help="BCC recipient (repeatable).")
    ] = None,
    html: Annotated[bool, typer.Option("--html", help="Treat body as HTML.")] = False,
    attach: Annotated[
        Optional[list[str]],
        typer.Option(help="Absolute path to a local file (repeatable)."),
    ] = None,
    importance: Annotated[Importance, typer.Option()] = Importance.NORMAL,
    save_only: Annotated[
        bool, typer.Option("--save-only", help="Save to Drafts instead of sending.")
    ] = False,
) -> None:
    """Compose and send a new mail (or save to Drafts)."""
    from outlook_classic_cli.client import mail

    _execute(
        lambda outlook, ns: mail.send_mail(
            outlook,
            ns,
            to=to,
            subject=subject,
            body=body,
            cc=cc,
            bcc=bcc,
            html=html,
            attachments=attach,
            importance=importance.value,
            save_only=save_only,
        )
    )


@mail_app.command("reply")
def mail_reply(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the mail to reply to.")],
    body: Annotated[str, typer.Option(help="Reply body (quoted original appended).")],
    reply_all: Annotated[
        bool, typer.Option("--reply-all", help="Reply to all recipients.")
    ] = False,
    html: Annotated[bool, typer.Option("--html", help="Treat body as HTML.")] = False,
    attach: Annotated[
        Optional[list[str]], typer.Option(help="Absolute path to a file (repeatable).")
    ] = None,
    save_only: Annotated[
        bool, typer.Option("--save-only", help="Save to Drafts instead of sending.")
    ] = False,
) -> None:
    """Reply (or reply-all) to an existing mail."""
    from outlook_classic_cli.client import mail

    _execute(
        lambda outlook, ns: mail.reply_mail(
            outlook,
            ns,
            entry_id=entry_id,
            body=body,
            reply_all=reply_all,
            html=html,
            attachments=attach,
            save_only=save_only,
        )
    )


@mail_app.command("forward")
def mail_forward(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the mail to forward.")],
    to: Annotated[list[str], typer.Option(help="Forward recipient (repeatable).")],
    body: Annotated[
        str, typer.Option(help="Optional note above the forwarded mail.")
    ] = "",
    cc: Annotated[
        Optional[list[str]], typer.Option(help="CC recipient (repeatable).")
    ] = None,
    html: Annotated[bool, typer.Option("--html", help="Treat body as HTML.")] = False,
    save_only: Annotated[
        bool, typer.Option("--save-only", help="Save to Drafts instead of sending.")
    ] = False,
) -> None:
    """Forward an existing mail with an optional note."""
    from outlook_classic_cli.client import mail

    _execute(
        lambda outlook, ns: mail.forward_mail(
            outlook,
            ns,
            entry_id=entry_id,
            to=to,
            body=body,
            cc=cc,
            html=html,
            save_only=save_only,
        )
    )


@mail_app.command("move")
def mail_move(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the mail to move.")],
    target_folder: Annotated[str, typer.Argument(help="Destination folder.")],
) -> None:
    """Move a mail to another folder."""
    from outlook_classic_cli.client import mail

    _execute(
        lambda outlook, ns: mail.move_mail(
            outlook, ns, entry_id=entry_id, target_folder=target_folder
        )
    )


@mail_app.command("delete")
def mail_delete(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the mail to delete.")],
) -> None:
    """Delete a mail (moved to Deleted Items)."""
    from outlook_classic_cli.client import mail

    _execute(lambda outlook, ns: mail.delete_mail(outlook, ns, entry_id=entry_id))


@mail_app.command("mark")
def mail_mark(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the mail.")],
    read: Annotated[bool, typer.Option("--read", help="Mark as read.")] = False,
    unread: Annotated[bool, typer.Option("--unread", help="Mark as unread.")] = False,
    flag: Annotated[bool, typer.Option("--flag", help="Flag for follow-up.")] = False,
    unflag: Annotated[
        bool, typer.Option("--unflag", help="Clear the follow-up flag.")
    ] = False,
) -> None:
    """Toggle read state and/or follow-up flag.

    Four independent flags rather than ``--read/--unread`` pairs: a paired
    flag resolves conflicting input by last-one-wins, whereas ``--read``
    and ``--flag`` take precedence over their negations. Omitting both
    leaves that attribute untouched.
    """
    from outlook_classic_cli.client import mail

    read_state = True if read else (False if unread else None)
    flagged_state = True if flag else (False if unflag else None)

    _execute(
        lambda outlook, ns: mail.mark_mail(
            outlook, ns, entry_id=entry_id, read=read_state, flagged=flagged_state
        )
    )


@attachments_app.command("list")
def attachments_list(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the mail.")],
) -> None:
    """List attachments on a mail."""
    from outlook_classic_cli.client import mail

    _execute(lambda outlook, ns: mail.list_attachments(outlook, ns, entry_id=entry_id))


@attachments_app.command("save")
def attachments_save(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the mail.")],
    output_dir: Annotated[
        str, typer.Argument(help="Absolute directory under your user profile.")
    ],
    index: Annotated[
        Optional[int], typer.Option(help="1-indexed attachment. Omit to save all.")
    ] = None,
) -> None:
    """Save mail attachments to a directory."""
    from outlook_classic_cli.client import mail

    _execute(
        lambda outlook, ns: mail.save_attachments(
            outlook,
            ns,
            entry_id=entry_id,
            output_dir=output_dir,
            attachment_index=index,
        )
    )


@drafts_app.command("edit")
def drafts_edit(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the draft.")],
    to: Annotated[
        Optional[list[str]],
        typer.Option(help="Replace recipient address (repeatable)."),
    ] = None,
    subject: Annotated[
        Optional[str], typer.Option(help="Replace the subject line.")
    ] = None,
    body: Annotated[
        Optional[str], typer.Option(help="Replace the message body.")
    ] = None,
    cc: Annotated[
        Optional[list[str]], typer.Option(help="Replace CC recipient (repeatable).")
    ] = None,
    bcc: Annotated[
        Optional[list[str]], typer.Option(help="Replace BCC recipient (repeatable).")
    ] = None,
    html: Annotated[bool, typer.Option("--html", help="Treat --body as HTML.")] = False,
    attach: Annotated[
        Optional[list[str]],
        typer.Option(help="Absolute path to add as an attachment (repeatable)."),
    ] = None,
    importance: Annotated[
        Optional[Importance], typer.Option(help="Set importance.")
    ] = None,
) -> None:
    """Update fields on a saved draft (only the flags you pass change).

    A repeatable option cannot carry an empty list, so there is no way to
    clear an existing recipient list here — pass the recipients you want
    to keep, or delete and recreate the draft.
    """
    from outlook_classic_cli.client import mail

    _execute(
        lambda outlook, ns: mail.edit_draft(
            outlook,
            ns,
            entry_id=entry_id,
            to=to,
            subject=subject,
            body=body,
            cc=cc,
            bcc=bcc,
            html=html,
            attachments=attach,
            importance=importance.value if importance else None,
        )
    )


@drafts_app.command("send")
def drafts_send(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the draft to send.")],
) -> None:
    """Send a saved draft as-is."""
    from outlook_classic_cli.client import mail

    _execute(lambda outlook, ns: mail.send_draft(outlook, ns, entry_id=entry_id))


# --------------------------------------------------------------------------
# folders
# --------------------------------------------------------------------------


@folders_app.command("list")
def folders_list(
    root: Annotated[
        Optional[str], typer.Option(help="Start folder (default: whole default store).")
    ] = None,
    max_depth: Annotated[int, typer.Option(help="Recursion depth.")] = 4,
) -> None:
    """List folders as a tree."""
    from outlook_classic_cli.client import folders

    def list_as_payload(outlook: Any, ns: Any) -> dict[str, Any]:
        items = folders.list_folders(outlook, ns, root=root, max_depth=max_depth)
        return {"count": len(items), "items": items}

    _execute(list_as_payload)


@folders_app.command("create")
def folders_create(
    name: Annotated[str, typer.Argument(help="New folder name.")],
    parent: Annotated[
        Optional[str], typer.Option(help="Parent folder (default: Inbox).")
    ] = None,
) -> None:
    """Create a new subfolder."""
    from outlook_classic_cli.client import folders

    _execute(
        lambda outlook, ns: folders.create_folder(outlook, ns, parent=parent, name=name)
    )


@folders_app.command("rename")
def folders_rename(
    folder: Annotated[str, typer.Argument(help="Folder name or path.")],
    new_name: Annotated[str, typer.Argument(help="New folder name.")],
) -> None:
    """Rename a folder. Default folders cannot be renamed."""
    from outlook_classic_cli.client import folders

    _execute(
        lambda outlook, ns: folders.rename_folder(
            outlook, ns, folder=folder, new_name=new_name
        )
    )


@folders_app.command("move")
def folders_move(
    folder: Annotated[str, typer.Argument(help="Folder name or path to move.")],
    target_parent: Annotated[str, typer.Argument(help="Destination parent folder.")],
) -> None:
    """Move a folder under a new parent. Default folders cannot be moved."""
    from outlook_classic_cli.client import folders

    _execute(
        lambda outlook, ns: folders.move_folder(
            outlook, ns, folder=folder, target_parent=target_parent
        )
    )


@folders_app.command("delete")
def folders_delete(
    folder: Annotated[str, typer.Argument(help="Folder name or path.")],
) -> None:
    """Delete a folder (moved to Deleted Items). Default folders cannot be deleted."""
    from outlook_classic_cli.client import folders

    _execute(lambda outlook, ns: folders.delete_folder(outlook, ns, folder=folder))


@folders_app.command("empty")
def folders_empty(
    folder: Annotated[str, typer.Argument(help="Folder name or path.")],
) -> None:
    """Delete every item directly in a folder (subfolders are untouched)."""
    from outlook_classic_cli.client import folders

    _execute(lambda outlook, ns: folders.empty_folder(outlook, ns, folder=folder))


# --------------------------------------------------------------------------
# calendar
# --------------------------------------------------------------------------


@calendar_app.command("list")
def calendar_list(
    start: Annotated[
        Optional[str], typer.Option(help="ISO-8601 start (default: now).")
    ] = None,
    end: Annotated[
        Optional[str], typer.Option(help="ISO-8601 end (default: start + 14 days).")
    ] = None,
    limit: Annotated[int, typer.Option(help="Max events.")] = 50,
    no_recurrences: Annotated[
        bool, typer.Option("--no-recurrences", help="Don't expand recurring series.")
    ] = False,
) -> None:
    """List events in a date range."""
    from outlook_classic_cli.client import calendar

    _execute(
        lambda outlook, ns: calendar.list_events(
            outlook,
            ns,
            start=start,
            end=end,
            limit=limit,
            include_recurrences=not no_recurrences,
        )
    )


@calendar_app.command("get")
def calendar_get(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the event.")],
) -> None:
    """Get full detail for one event."""
    from outlook_classic_cli.client import calendar

    _execute(lambda outlook, ns: calendar.get_event(outlook, ns, entry_id=entry_id))


@calendar_app.command("create")
def calendar_create(
    subject: Annotated[str, typer.Option(help="Event subject.")],
    start: Annotated[str, typer.Option(help="ISO-8601 start.")],
    end: Annotated[str, typer.Option(help="ISO-8601 end.")],
    location: Annotated[Optional[str], typer.Option(help="Location.")] = None,
    body: Annotated[Optional[str], typer.Option(help="Event body/notes.")] = None,
    attendees: Annotated[
        Optional[list[str]],
        typer.Option(help="Attendee address (repeatable); makes it a meeting."),
    ] = None,
    online: Annotated[
        bool, typer.Option("--online", help="Mark as an online meeting.")
    ] = False,
    reminder_minutes: Annotated[
        int, typer.Option(help="Reminder minutes before start.")
    ] = 15,
    recur_type: Annotated[
        Optional[RecurrenceType], typer.Option(help="Recurrence cadence.")
    ] = None,
    recur_interval: Annotated[int, typer.Option(min=1, help="Every N units.")] = 1,
    recur_occurrences: Annotated[
        Optional[int], typer.Option(min=1, help="End after N occurrences.")
    ] = None,
    recur_end_date: Annotated[
        Optional[str], typer.Option(help="ISO-8601 date to end the series.")
    ] = None,
) -> None:
    """Create an appointment or meeting."""
    from outlook_classic_cli.client import calendar
    from outlook_classic_cli.schemas import Recurrence

    def create_with_recurrence(outlook: Any, ns: Any) -> dict[str, Any]:
        # Built inside _execute so a ValidationError maps to an exit code
        # rather than escaping as a traceback. The --recur-* bounds above
        # mean Recurrence's own ge=1 constraints should never fire here.
        recurrence = (
            Recurrence(
                type=recur_type,
                interval=recur_interval,
                occurrences=recur_occurrences,
                end_date=recur_end_date,
            )
            if recur_type
            else None
        )
        return calendar.create_event(
            outlook,
            ns,
            subject=subject,
            start=start,
            end=end,
            location=location,
            body=body,
            attendees=attendees,
            is_online_meeting=online,
            reminder_minutes=reminder_minutes,
            recurrence=recurrence,
        )

    _execute(create_with_recurrence)


@calendar_app.command("update")
def calendar_update(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the event.")],
    subject: Annotated[Optional[str], typer.Option()] = None,
    start: Annotated[Optional[str], typer.Option()] = None,
    end: Annotated[Optional[str], typer.Option()] = None,
    location: Annotated[Optional[str], typer.Option()] = None,
    body: Annotated[Optional[str], typer.Option()] = None,
) -> None:
    """Update fields on an existing event."""
    from outlook_classic_cli.client import calendar

    _execute(
        lambda outlook, ns: calendar.update_event(
            outlook,
            ns,
            entry_id=entry_id,
            subject=subject,
            start=start,
            end=end,
            location=location,
            body=body,
        )
    )


@calendar_app.command("delete")
def calendar_delete(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the event.")],
) -> None:
    """Delete an event."""
    from outlook_classic_cli.client import calendar

    _execute(lambda outlook, ns: calendar.delete_event(outlook, ns, entry_id=entry_id))


@calendar_app.command("respond")
def calendar_respond(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the meeting.")],
    response: Annotated[MeetingResponse, typer.Argument()],
    no_send: Annotated[
        bool, typer.Option("--no-send", help="Don't send a response to the organizer.")
    ] = False,
) -> None:
    """Accept / tentative / decline a meeting."""
    from outlook_classic_cli.client import calendar

    _execute(
        lambda outlook, ns: calendar.respond_event(
            outlook,
            ns,
            entry_id=entry_id,
            response=response.value,
            send_response=not no_send,
        )
    )


@calendar_app.command("freebusy")
def calendar_freebusy(
    email: Annotated[str, typer.Argument(help="SMTP address to look up.")],
    start: Annotated[str, typer.Option(help="ISO-8601 start.")],
    days: Annotated[int, typer.Option(help="Days to cover from start.")] = 1,
    interval_minutes: Annotated[int, typer.Option(help="Block size in minutes.")] = 30,
) -> None:
    """Look up free/busy blocks for an address."""
    from outlook_classic_cli.client import calendar

    _execute(
        lambda outlook, ns: calendar.get_free_busy(
            outlook,
            ns,
            email=email,
            start=start,
            days=days,
            interval_minutes=interval_minutes,
        )
    )


# --------------------------------------------------------------------------
# contacts
# --------------------------------------------------------------------------


@contacts_app.command("list")
def contacts_list(
    limit: Annotated[int, typer.Option(help="Max contacts.")] = 50,
    offset: Annotated[int, typer.Option(help="Pagination offset.")] = 0,
) -> None:
    """List contacts across all contact folders."""
    from outlook_classic_cli.client import contacts

    _execute(
        lambda outlook, ns: contacts.list_contacts(
            outlook, ns, limit=limit, offset=offset
        )
    )


@contacts_app.command("search")
def contacts_search(
    query: Annotated[str, typer.Argument(help="Search words.")],
    limit: Annotated[int, typer.Option(help="Max results.")] = 25,
    no_directory: Annotated[
        bool, typer.Option("--no-directory", help="Skip the Global Address List.")
    ] = False,
) -> None:
    """Search contacts (and the org directory)."""
    from outlook_classic_cli.client import contacts

    _execute(
        lambda outlook, ns: contacts.search_contacts(
            outlook, ns, query=query, limit=limit, include_directory=not no_directory
        )
    )


@contacts_app.command("get")
def contacts_get(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the contact.")],
) -> None:
    """Get full detail for one contact."""
    from outlook_classic_cli.client import contacts

    _execute(lambda outlook, ns: contacts.get_contact(outlook, ns, entry_id=entry_id))


@contacts_app.command("resolve")
def contacts_resolve(
    name: Annotated[str, typer.Argument(help="Name or partial address to resolve.")],
) -> None:
    """Resolve a name to an SMTP address."""
    from outlook_classic_cli.client import contacts

    _execute(lambda outlook, ns: contacts.resolve_name(outlook, ns, name=name))


# --------------------------------------------------------------------------
# tasks
# --------------------------------------------------------------------------


@tasks_app.command("list")
def tasks_list(
    limit: Annotated[int, typer.Option(help="Max tasks.")] = 50,
    include_completed: Annotated[
        bool, typer.Option("--include-completed", help="Include completed tasks.")
    ] = False,
) -> None:
    """List tasks, soonest due first."""
    from outlook_classic_cli.client import tasks

    _execute(
        lambda outlook, ns: tasks.list_tasks(
            outlook, ns, limit=limit, include_completed=include_completed
        )
    )


@tasks_app.command("create")
def tasks_create(
    subject: Annotated[str, typer.Option(help="Task subject.")],
    due_date: Annotated[Optional[str], typer.Option(help="ISO-8601 due date.")] = None,
    body: Annotated[Optional[str], typer.Option(help="Task notes.")] = None,
    importance: Annotated[Importance, typer.Option()] = Importance.NORMAL,
    reminder: Annotated[
        Optional[str], typer.Option(help="ISO-8601 reminder time.")
    ] = None,
) -> None:
    """Create a task."""
    from outlook_classic_cli.client import tasks

    _execute(
        lambda outlook, ns: tasks.create_task(
            outlook,
            ns,
            subject=subject,
            due_date=due_date,
            body=body,
            importance=importance.value,
            reminder=reminder,
        )
    )


@tasks_app.command("complete")
def tasks_complete(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the task.")],
) -> None:
    """Mark a task complete."""
    from outlook_classic_cli.client import tasks

    _execute(lambda outlook, ns: tasks.complete_task(outlook, ns, entry_id=entry_id))


@tasks_app.command("get")
def tasks_get(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the task.")],
) -> None:
    """Get full detail for one task."""
    from outlook_classic_cli.client import tasks

    _execute(lambda outlook, ns: tasks.get_task(outlook, ns, entry_id=entry_id))


@tasks_app.command("search")
def tasks_search(
    query: Annotated[str, typer.Argument(help="Search words.")],
    limit: Annotated[int, typer.Option(help="Max results.")] = 25,
    include_completed: Annotated[
        bool, typer.Option("--include-completed", help="Include completed tasks.")
    ] = False,
) -> None:
    """Search tasks by subject or body."""
    from outlook_classic_cli.client import tasks

    _execute(
        lambda outlook, ns: tasks.search_tasks(
            outlook, ns, query=query, limit=limit, include_completed=include_completed
        )
    )


# --------------------------------------------------------------------------
# categories
# --------------------------------------------------------------------------


@categories_app.command("list")
def categories_list() -> None:
    """List all color categories."""
    from outlook_classic_cli.client import categories

    _execute(lambda outlook, ns: categories.list_categories(outlook, ns))


@categories_app.command("set")
def categories_set(
    entry_id: Annotated[str, typer.Argument(help="EntryID of the item.")],
    category_names: Annotated[
        str, typer.Argument(help="Comma-separated category names.")
    ],
) -> None:
    """Set categories on an item."""
    from outlook_classic_cli.client import categories

    _execute(
        lambda outlook, ns: categories.set_category(
            outlook, ns, entry_id=entry_id, categories=category_names
        )
    )


# --------------------------------------------------------------------------
# rules
# --------------------------------------------------------------------------


@rules_app.command("list")
def rules_list() -> None:
    """List mail rules and their on/off state."""
    from outlook_classic_cli.client import rules

    _execute(lambda outlook, ns: rules.list_rules(outlook, ns))


@rules_app.command("toggle")
def rules_toggle(
    rule_name: Annotated[str, typer.Argument(help="Exact rule name.")],
    disable: Annotated[
        bool, typer.Option("--disable", help="Disable the rule (default: enable).")
    ] = False,
) -> None:
    """Enable or disable a mail rule by name."""
    from outlook_classic_cli.client import rules

    _execute(
        lambda outlook, ns: rules.toggle_rule(
            outlook, ns, rule_name=rule_name, enabled=not disable
        )
    )


# --------------------------------------------------------------------------
# account
# --------------------------------------------------------------------------


@account_app.command("whoami")
def account_whoami() -> None:
    """Show the bound mailbox, accounts and local time."""
    from outlook_classic_cli.client import account

    _execute(lambda outlook, ns: account.whoami(outlook, ns))


@account_app.command("ooo")
def account_ooo(
    on: Annotated[bool, typer.Option("--on", help="Turn Out-of-Office on.")] = False,
    off: Annotated[bool, typer.Option("--off", help="Turn Out-of-Office off.")] = False,
) -> None:
    """Read, or set, the Out-of-Office (auto-reply) state."""
    from outlook_classic_cli.client import account

    if on and off:
        raise typer.BadParameter("--on and --off are mutually exclusive.")
    if not on and not off:
        _execute(lambda outlook, ns: account.get_out_of_office(outlook, ns))
    else:
        _execute(lambda outlook, ns: account.set_out_of_office(outlook, ns, enabled=on))


@account_app.command("mailboxes")
def account_mailboxes() -> None:
    """List every mail store visible in this session (default + shared)."""
    from outlook_classic_cli.client import account

    _execute(lambda outlook, ns: account.list_mailboxes(outlook, ns))


@account_app.command("open-mailbox")
def account_open_mailbox(
    email: Annotated[
        str, typer.Argument(help="SMTP address of the shared/delegated mailbox.")
    ],
) -> None:
    """Open a shared/delegated mailbox (requires prior delegate access)."""
    from outlook_classic_cli.client import account

    _execute(lambda outlook, ns: account.open_shared_mailbox(outlook, ns, email=email))


@app.command("serve")
def serve(
    host: Annotated[str, typer.Option(help="Interface to bind.")] = "127.0.0.1",
    port: Annotated[int, typer.Option(help="Port to listen on.")] = 8742,
    db: Annotated[
        Optional[str],
        typer.Option(help="Path to the webhook subscriptions SQLite file."),
    ] = None,
    poll_interval: Annotated[
        Optional[float],
        typer.Option(
            "--poll-interval",
            help="Seconds between new-mail polls for webhooks (default 15, or $OL_POLL_INTERVAL).",
        ),
    ] = None,
) -> None:
    """Run the HTTP API server (install the 'server' extra: outlook-classic-cli[server])."""
    import uvicorn

    from outlook_classic_cli.server.app import create_app

    uvicorn.run(
        create_app(db_path=db, poll_interval=poll_interval), host=host, port=port
    )


def main() -> None:
    app()


if __name__ == "__main__":
    main()
