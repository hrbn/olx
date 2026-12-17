---
name: use-outlook-classic-cli
description: Use the `ol` CLI to automate classic Microsoft Outlook on Windows. Use this skill when the user wants to list, search, read, send, reply to, forward, move, delete, flag, or download mail attachments; fetch a conversation thread; manage folders (including rename/move/delete/empty), calendar events (including free/busy lookups), contacts, tasks (including get/search), categories, or rules; check or set out-of-office status; inspect the connected Outlook account or open a shared/delegated mailbox; or troubleshoot `ol` commands, COM errors, exit codes, or EntryID issues.
---

# Using ol

`ol` is a command line interface for automating the classic Microsoft Outlook desktop application on Windows through COM automation.

Requirements:

- Windows with **classic Outlook** installed and configured.
- A working Outlook profile.

It does **not** work with:

- New Outlook
- Outlook.com
- Microsoft Graph
- Linux
- macOS

The CLI automatically attaches to a running Outlook instance and attempts to launch Outlook if it is not already running.

## Verify you're using the correct `ol` command

Always start here. This command never connects to Outlook.

```bash
ol --version
```

The output must include the repository URL:

```text
ol 0.4.0
https://github.com/hrbn/outlook-classic-cli
```

Interpret the result as follows:

- **Repository URL present:** you're using the correct CLI.
- **No repository URL (or `--version` behaves differently):** another executable named `ol` is earlier on your `PATH`. Do **not** run additional `ol` commands. Use the direct-run method below instead.
- **Command not found:** install the CLI or use the direct-run method.

## Direct-run (no installation)

These commands execute the CLI directly from GitHub and bypass any conflicting `ol` executable on your `PATH`.

The `--from` / `--spec` option tells uvx/pipx to resolve and run the package from that git URL rather than PyPI.

```bash
uvx --from git+https://github.com/hrbn/outlook-classic-cli ol account whoami

pipx run --spec git+https://github.com/hrbn/outlook-classic-cli ol account whoami
```

Replace `account whoami` with any command.

These methods preserve clean JSON on stdout while sending progress information to stderr. Because the package is resolved on every invocation, install the CLI if you'll use it repeatedly.

## Installation

Install with `uv` (preferred):

```bash
uv tool install git+https://github.com/hrbn/outlook-classic-cli
```

Or with `pipx`:

```bash
pipx install git+https://github.com/hrbn/outlook-classic-cli
```

Without `uv` or `pipx`, install into a virtual environment:

```bash
python -m venv .venv
.venv\Scripts\activate
pip install git+https://github.com/hrbn/outlook-classic-cli
```

When installed in a virtual environment:

- `ol` is available only while the environment is activated.
- For scripts or scheduled tasks, call `.venv\Scripts\ol.exe` directly instead of activating the environment.
- Using the executable directly also avoids `PATH` conflicts.

Activation commands vary by shell:

- PowerShell: `.venv\Scripts\Activate.ps1`
- Git Bash / WSL: `source .venv/Scripts/activate`

## Core behavior

Before issuing commands, keep these points in mind:

- Output is **JSON by default**.
- Use `--markdown` immediately after `ol` for human-readable output.

General syntax:

```text
ol [--markdown] <group> <command> [options]
```

Command groups:

- `mail`
- `folders`
- `calendar`
- `contacts`
- `tasks`
- `categories`
- `rules`
- `account`

`ol --version` is the only command that never contacts Outlook.

### Entry IDs

Most commands that operate on an existing Outlook item require an `entry_id`.

An EntryID is Outlook's unique identifier for an item. Obtain it from a previous `list`, `search`, or `get` command. Never attempt to construct or guess one.

### Exit codes

| Code  | Meaning                                                  |
| ----- | -------------------------------------------------------- |
| `0`   | Success                                                  |
| `1`   | Command or Outlook operation failed                      |
| `2`   | Invalid command line **or** failed to connect to Outlook |
| `130` | Interrupted                                              |

Exit code `2` has two possible causes:

**Command-line error**

Examples:

```text
Error: No such option: --bogus
Usage: ol ...
```

Correct the command and retry.

**Connection failure**

Example:

```text
Could not connect to Outlook.
```

Have the user open classic Outlook manually before retrying.

### Additional behavior

- Dates use ISO-8601 local time, for example `2026-07-07T14:30:00`.
- Date-only values such as `2026-07-07` are accepted where appropriate.
- Attachment paths are resolved relative to the current working directory unless absolute.
- Every command supports `-h` / `--help`.
- `--limit` accepts values from `1` through `100`. Use smaller values when exploring.

## Command groups

| Group        | Commands                                                                                                                           |
| ------------ | ---------------------------------------------------------------------------------------------------------------------------------- |
| `mail`       | list, search, get, headers, thread, send, reply, forward, move, delete, mark, drafts edit, drafts send, attachments list, attachments save |
| `folders`    | list, create, rename, move, delete, empty                                                                                          |
| `calendar`   | list, get, create, update, delete, respond, freebusy                                                                               |
| `contacts`   | list, search, get, resolve                                                                                                         |
| `tasks`      | list, create, complete, get, search                                                                                                |
| `categories` | list, set                                                                                                                          |
| `rules`      | list, toggle                                                                                                                       |
| `account`    | whoami, ooo, mailboxes, open-mailbox                                                                                               |

For complete flag documentation, see `references/full-command-reference.md`.

## Common workflows

### List unread mail

```bash
ol mail list --folder inbox --unread-only --limit 25
```

### Search and read a message

```bash
ol mail search "quarterly planning" --folder inbox --scope subject_body
ol mail get ENTRY_ID
```

Available search scopes:

- `subject_body` (default)
- `subject`
- `from`
- `dasl`

Useful options:

```bash
ol mail get ENTRY_ID --no-body
ol mail get ENTRY_ID --html
```

### Send mail

```bash
ol mail send \
  --to person@example.com \
  --subject "Hello" \
  --body "Hi from outlook_classic_cli"
```

Additional options include:

- `--cc`
- `--bcc`
- `--attach`
- `--importance {low,normal,high}`
- `--html`
- `--save-only`

Repeat multi-value options:

```bash
--to a@example.com --to b@example.com
--attach file1 --attach file2
```

### Reply or forward

```bash
ol mail reply ENTRY_ID --body "Reply text" --reply-all

ol mail forward ENTRY_ID \
  --to person@example.com \
  --body "FYI"
```

### Edit and send drafts

```bash
ol mail drafts edit ENTRY_ID \
  --subject "Revised subject" \
  --body "Updated text"

ol mail drafts send ENTRY_ID
```

Only specified fields are modified.

### Move, delete, and flag mail

```bash
ol mail move ENTRY_ID Archive

ol mail delete ENTRY_ID

ol mail mark ENTRY_ID --read --flag
```

`delete` moves the message to **Deleted Items** rather than permanently removing it.

### Attachments

```bash
ol mail attachments list ENTRY_ID

ol mail attachments save ENTRY_ID ./attachments --index 1
```

Omit `--index` to save every attachment.

### Conversation threads

```bash
ol mail thread ENTRY_ID
```

Uses Outlook's conversation view when available (spans every folder, not just the anchor's); falls back to a same-folder match otherwise, reported as `"scope": "folder"` in the result.

### Folders

```bash
ol folders list --max-depth 4

ol folders create "Project X" --parent Inbox

ol folders rename "Project X" "Project X Archive"

ol folders move "Project X Archive" "Archive"

ol folders empty "Project X Archive"

ol folders delete "Project X Archive"
```

Default folders (Inbox, Sent Items, Calendar, etc.) cannot be renamed, moved, or deleted. `delete` moves the folder to Deleted Items; `empty` only removes items directly in the folder, not subfolders.

### Calendar

```bash
ol calendar list \
  --start 2026-07-07 \
  --end 2026-07-14 \
  --limit 20

ol calendar create \
  --subject "Planning" \
  --start 2026-07-07T14:00:00 \
  --end 2026-07-07T14:30:00 \
  --attendees person@example.com \
  --online

ol calendar respond ENTRY_ID accept

ol calendar freebusy person@example.com --start 2026-07-07T09:00:00 --days 1
```

Notes:

- Supplying `--attendees` creates a meeting invitation instead of a personal appointment.
- `respond` accepts `accept`, `tentative`, or `decline`.
- Use `--no-send` to update only your own calendar.
- `freebusy` blocks are anchored to midnight of `--start`'s date and trimmed to the requested window; an address that publishes no free/busy data raises an error rather than returning an empty result.

### Contacts

```bash
ol contacts search "Jane Doe"

ol contacts resolve "Jane Doe"
```

`search` checks local contacts and, unless `--no-directory` is specified, the Global Address List.

`resolve` converts a display name into an SMTP address.

### Tasks

```bash
ol tasks list --include-completed

ol tasks create \
  --subject "Follow up" \
  --due-date 2026-07-15

ol tasks complete ENTRY_ID

ol tasks get ENTRY_ID

ol tasks search "follow up"
```

### Categories and rules

```bash
ol categories list

ol categories set ENTRY_ID "Red Category,Follow Up"

ol rules list

ol rules toggle "Move newsletters" --disable
```

### Account information

```bash
ol account whoami

ol account ooo

ol account ooo --on

ol account ooo --off
```

`account whoami` is the best first step when troubleshooting because it confirms the connected mailbox and Outlook's current environment. `ooo --on`/`--off` typically only works on Exchange accounts.

### Shared mailboxes

```bash
ol account mailboxes

ol account open-mailbox shared@example.com

ol mail list --folder "Shared Mailbox/Inbox"
```

`open-mailbox` requires delegate/Full Access permission on the target mailbox, granted beforehand by its owner or an Exchange admin — this command cannot request or grant that access itself. `account mailboxes` lists the exact display name to use as the leading path segment in `--folder`/`--root` (`"<display name>/<subfolder>"`), for both already-mapped shared mailboxes and ones just opened with `open-mailbox`.

## Troubleshooting

### Exit code 2

Outlook could not be reached.

Possible causes:

- Classic Outlook is not running.
- Outlook could not be launched.
- No usable MAPI profile exists.

Open Outlook manually, then retry.

### Exit code 1 with a COM error

Common causes include:

- A stale or invalid EntryID.
- The item was moved or deleted.
- Outlook rejected the requested operation.
- Outlook closed during the command.

If necessary, rerun `list` or `search` to obtain a fresh EntryID.

### A flag appears to be ignored

Run the built-in help for the command instead of guessing option names:

```bash
ol <group> <command> --help
```

## HTTP API server

If the caller isn't a shell (e.g. it needs to call this over HTTP rather
than spawn a process), the same functionality is available via `ol
serve`, which also supports registering webhooks for a `mail.received` event
when new mail arrives (detected by polling, not push). See README.md's API
server section for endpoints, auth, and webhook registration. Not needed for
normal shell-based CLI usage; only relevant if asked to expose or call
Outlook over HTTP.
