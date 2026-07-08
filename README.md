# outlook-cli

A command-line tool that drives the **classic Outlook desktop client** —
mail, folders, calendar, contacts, tasks, color categories, mail rules,
and Out-of-Office status — straight from your terminal or a script.

It talks to Outlook's COM API on Windows via `pywin32`, the same path
macros and Office add-ins use. Authentication piggybacks on whatever
account Outlook is already signed into: **no Azure / Entra app
registration, no Microsoft Graph API, no OAuth tokens.**

Output is JSON by default, so it composes well with `jq`, LLM agents,
and other tooling. Pass `--markdown` for a human-readable rendering.

---

## Contents

- [Requirements](#requirements)
- [Install](#install)
- [Usage](#usage)
- [Command reference](#command-reference)
- [Conventions](#conventions)
- [Architecture](#architecture)
- [Development](#development)
- [Notes & caveats](#notes--caveats)
- [License](#license)

---

## Requirements

- Windows 10 or 11
- **Outlook desktop (Classic)** — the `OUTLOOK.EXE` shipped with
  Microsoft 365 / Office. The "new Outlook" (`olk.exe`) is **not**
  supported (no COM surface).
- Python 3.10+

You do **not** need to open Outlook first — the CLI auto-launches it on
its first COM call (allow 15-25 s on a cold start).

---

## Install

```bat
uv tool install git+https://github.com/hrbn/outlook-cli
```

Or from a local checkout, editable:

```bat
pip install -e .[dev]
```

Any of these puts an `outlook` command on your PATH. You can also run
it as a module: `python -m outlook_cli`.

---

## Usage

```
outlook [--markdown | --json] <group> <command> [options]
```

Groups: `mail`, `folders`, `calendar`, `contacts`, `tasks`,
`categories`, `rules`, `ooo`, `account`. Run `outlook <group> --help`
for the commands in a group, and `outlook <group> <command> --help` for
its options.

### Examples

```bat
:: who am I signed in as, and what's the local time?
outlook account whoami

:: 10 newest unread inbox mails, human-readable
outlook --markdown mail list --folder inbox --limit 10 --unread-only

:: search the inbox subject+body
outlook mail search "invoice" --limit 20

:: read one mail (EntryIDs come back on every list item)
outlook mail get 00000000ABCD... --max-body-chars 4000

:: send a mail with two recipients and an attachment
outlook mail send --to alice@example.com bob@example.com ^
  --subject "Status" --body "All green." ^
  --attach C:\Users\you\Documents\report.pdf

:: this week's calendar
outlook --markdown calendar list --start 2026-07-07 --end 2026-07-14

:: create a recurring weekly meeting
outlook calendar create --subject "Team sync" ^
  --start 2026-07-08T10:00 --end 2026-07-08T11:00 ^
  --attendees team@example.com --recur-type weekly --recur-interval 1

:: resolve a name to an SMTP address (Ctrl+K style)
outlook contacts resolve "Quinn Doe"

:: pipe JSON into jq
outlook mail list --limit 50 | jq -r '.items[].subject'
```

### Command reference

| Group | Commands |
| ----- | -------- |
| `mail` | `list`, `search`, `get`, `headers`, `send`, `reply`, `forward`, `move`, `delete`, `mark`, `attachments list`, `attachments save` |
| `folders` | `list`, `create` |
| `calendar` | `list`, `get`, `create`, `update`, `delete`, `respond` |
| `contacts` | `list`, `search` (saved contacts + org directory), `get`, `resolve` |
| `tasks` | `list`, `create`, `complete` |
| `categories` | `list`, `set` |
| `rules` | `list`, `toggle` |
| `ooo` | `get` |
| `account` | `whoami` |

Exit codes: `0` success, `1` an Outlook/COM error (message on stderr),
`2` couldn't connect to Outlook, `130` interrupted.

---

## Conventions

**Folder references** can be:

- A well-known name: `inbox`, `sent`, `drafts`, `deleted` (`trash`),
  `outbox`, `junk` (`spam`), `calendar`, `contacts`, `tasks`, `notes`
- A slash path: `Inbox/Projects/Acme`
- A path qualified by store name: `Mailbox - you@example.com/Inbox/Projects/Acme`

Use `outlook folders list` to discover paths.

**Dates / times** are ISO-8601 strings. Inputs without a timezone are
treated as local time (what Outlook stores); returned timestamps carry
the user's local UTC offset explicitly (`2026-06-10T16:33:22+05:00`).

**Item IDs** are Outlook `EntryID` strings. List commands return them
on every item; pass them back to `get` / edit / `delete` commands.

**Output format** — JSON by default; add `--markdown` for a rendered
view.

**Filesystem paths** for `--attach` and `mail attachments save` may be
absolute or relative (relative paths resolve against the current
working directory).

---

## Architecture

```
   argv  --->  outlook_cli.cli  (argparse, grouped subcommands)
                      |
                      v
              OutlookConnection  (CoInitialize STA on the main thread,
                      |           one Outlook.Application handle, auto-
                      v           launches OUTLOOK.EXE if it isn't running)
              outlook_cli.client.*  (pure COM logic, returns dict/list)
                      |
                      v
              utils.formatting.format_response  ->  stdout (JSON / markdown)
```

A CLI invocation is a single-shot process: it initializes COM on the
main thread (which is STA, as Outlook requires), runs one command, and
exits. The `client/` layer is plain COM logic with no CLI or transport
knowledge, so it stays easy to test and reuse.


## Development

```bat
pip install -e .[dev]
pytest
```

`pytest` alone runs the fast unit suite (parsing, formatting, path
validation, DASL escaping, schemas, and the CLI wired up against faked
Outlook calls) — no live Outlook needed, safe on any platform.

A second suite under `tests/live/` exercises the `client/` modules against
a real, running classic Outlook instead of fakes. It's opt-in, since it
reads and writes real mailbox data:

```bat
pytest --run-live
```

**Docs.** The full command reference is generated from the argparse
definitions with [Sphinx](https://www.sphinx-doc.org/) and
[sphinx-argparse](https://sphinx-argparse.readthedocs.io/):

```bat
pip install -e .[docs]
cd docs
make html       :: or: make.bat html
make markdown   :: or: make.bat markdown
```

HTML goes to `docs/build/html/index.html`; Markdown (e.g. for a wiki or
LLM-friendly consumption) goes to `docs/build/markdown/`.

Requires Windows with classic Outlook signed in. Isolation:

- Mail and contacts get a dedicated `CLI-Test-<id>` subfolder (under Inbox
  / the default Contacts folder), created at session start and deleted at
  session end — nothing here touches your real Inbox, Sent, or Contacts.
- Calendar and Tasks have no folder-scoping in the Outlook object model
  (`list_events` / `list_tasks` always read the default folder), so those
  tests tag every item they create and delete it immediately after; a
  session-scoped sweep also cleans up anything a crashed test left behind.
- One test creates and deletes a single disabled mail rule whose only
  condition is "subject contains a random UUID" (so it's inert even while
  briefly enabled), to cover `toggle_rule`.
- `reply_mail` / `forward_mail` are not covered live: both call `.Send()`
  unconditionally, and Outlook's `Reply()` / `Forward()` require the item
  to have actually gone through mail transport — calling them on a
  never-sent local draft raises a COM error. Exercising the real path
  would mean sending real mail to yourself and polling for delivery, which
  is slow and flaky, so it's left to manual verification.

---

## Notes & caveats

- The first call after a cold start takes a few seconds while Outlook's
  COM surface boots.
- Outlook auto-launch relies on standard COM behavior. On
  tightly-locked-down machines (UAC, group policy blocking COM
  activation), open Outlook manually and try again.
- `send` / `reply` / `forward` / `delete` may trigger Outlook's
  "Programmatic Access" security prompts on some corporate machines. If
  IT policy blocks programmatic send entirely, write commands fail while
  read commands still work.
- Some properties (e.g. `SenderEmailAddress` for Exchange addresses)
  come back as `EX:/O=...` distinguished names rather than SMTP. Use
  `mail list --from-address` substring matching, or
  `mail search --scope from`, which also matches the real SMTP address.
- `rules toggle` modifies live rules immediately — there is no staging
  buffer. Confirm the name with `rules list` first.

---

## License

MIT
