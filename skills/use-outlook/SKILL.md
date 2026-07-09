---
name: use-outlook
description: Use the `outlook` CLI (`outlook-cli`) to automate classic Microsoft Outlook on Windows. Use this skill when the user wants to list, search, read, send, reply to, forward, move, delete, flag, or download mail attachments; manage folders, calendar events, contacts, tasks, categories, or rules; check out-of-office status; inspect the connected Outlook account; or troubleshoot `outlook` commands, COM errors, exit codes, or EntryID issues.
---

# Using outlook-cli

`outlook` is a command line interface for automating the classic Microsoft Outlook desktop application on Windows through COM automation.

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

## Verify you're using the correct `outlook` command

Always start here. This command never connects to Outlook.

```bash
outlook --version
```

The output must include the repository URL:

```text
outlook 0.4.0
https://github.com/hrbn/outlook-cli
```

Interpret the result as follows:

- **Repository URL present:** you're using the correct CLI.
- **No repository URL (or `--version` behaves differently):** another executable named `outlook` is earlier on your `PATH`. Do **not** run additional `outlook` commands. Use the direct-run method below instead.
- **Command not found:** install the CLI or use the direct-run method.

## Direct-run (no installation)

These commands execute the CLI directly from GitHub and bypass any conflicting `outlook` executable on your `PATH`.

The `--from` / `--spec` option is required because the package is named `outlook-cli` while the executable is named `outlook`.

```bash
uvx --from git+https://github.com/hrbn/outlook-cli outlook account whoami

pipx run --spec git+https://github.com/hrbn/outlook-cli outlook account whoami
```

Replace `account whoami` with any command.

These methods preserve clean JSON on stdout while sending progress information to stderr. Because the package is resolved on every invocation, install the CLI if you'll use it repeatedly.

## Installation

Install with `uv` (preferred):

```bash
uv tool install git+https://github.com/hrbn/outlook-cli
```

Or with `pipx`:

```bash
pipx install git+https://github.com/hrbn/outlook-cli
```

Without `uv` or `pipx`, install into a virtual environment:

```bash
python -m venv .venv
.venv\Scripts\activate
pip install git+https://github.com/hrbn/outlook-cli
```

When installed in a virtual environment:

- `outlook` is available only while the environment is activated.
- For scripts or scheduled tasks, call `.venv\Scripts\outlook.exe` directly instead of activating the environment.
- Using the executable directly also avoids `PATH` conflicts.

Activation commands vary by shell:

- PowerShell: `.venv\Scripts\Activate.ps1`
- Git Bash / WSL: `source .venv/Scripts/activate`

## Core behavior

Before issuing commands, keep these points in mind:

- Output is **JSON by default**.
- Use `--markdown` immediately after `outlook` for human-readable output.
- `--json` explicitly requests JSON, although it is already the default.

General syntax:

```text
outlook [--markdown | --json] <group> <command> [options]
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

`outlook --version` is the only command that never contacts Outlook.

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
Usage: outlook ...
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
| `mail`       | list, search, get, headers, send, reply, forward, move, delete, mark, drafts edit, drafts send, attachments list, attachments save |
| `folders`    | list, create                                                                                                                       |
| `calendar`   | list, get, create, update, delete, respond                                                                                         |
| `contacts`   | list, search, get, resolve                                                                                                         |
| `tasks`      | list, create, complete                                                                                                             |
| `categories` | list, set                                                                                                                          |
| `rules`      | list, toggle                                                                                                                       |
| `account`    | whoami, ooo                                                                                                                        |

For complete flag documentation, see `references/full-command-reference.md`.

## Common workflows

### List unread mail

```bash
outlook mail list --folder inbox --unread-only --limit 25
```

### Search and read a message

```bash
outlook mail search "quarterly planning" --folder inbox --scope subject_body
outlook mail get ENTRY_ID
```

Available search scopes:

- `subject_body` (default)
- `subject`
- `from`
- `dasl`

Useful options:

```bash
outlook mail get ENTRY_ID --no-body
outlook mail get ENTRY_ID --html
```

### Send mail

```bash
outlook mail send \
  --to person@example.com \
  --subject "Hello" \
  --body "Hi from outlook-cli"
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
outlook mail reply ENTRY_ID --body "Reply text" --reply-all

outlook mail forward ENTRY_ID \
  --to person@example.com \
  --body "FYI"
```

### Edit and send drafts

```bash
outlook mail drafts edit ENTRY_ID \
  --subject "Revised subject" \
  --body "Updated text"

outlook mail drafts send ENTRY_ID
```

Only specified fields are modified.

### Move, delete, and flag mail

```bash
outlook mail move ENTRY_ID Archive

outlook mail delete ENTRY_ID

outlook mail mark ENTRY_ID --read --flag
```

`delete` moves the message to **Deleted Items** rather than permanently removing it.

### Attachments

```bash
outlook mail attachments list ENTRY_ID

outlook mail attachments save ENTRY_ID ./attachments --index 1
```

Omit `--index` to save every attachment.

### Folders

```bash
outlook folders list --max-depth 4

outlook folders create "Project X" --parent Inbox
```

### Calendar

```bash
outlook calendar list \
  --start 2026-07-07 \
  --end 2026-07-14 \
  --limit 20

outlook calendar create \
  --subject "Planning" \
  --start 2026-07-07T14:00:00 \
  --end 2026-07-07T14:30:00 \
  --attendees person@example.com \
  --online

outlook calendar respond ENTRY_ID accept
```

Notes:

- Supplying `--attendees` creates a meeting invitation instead of a personal appointment.
- `respond` accepts `accept`, `tentative`, or `decline`.
- Use `--no-send` to update only your own calendar.

### Contacts

```bash
outlook contacts search "Jane Doe"

outlook contacts resolve "Jane Doe"
```

`search` checks local contacts and, unless `--no-directory` is specified, the Global Address List.

`resolve` converts a display name into an SMTP address.

### Tasks

```bash
outlook tasks list --include-completed

outlook tasks create \
  --subject "Follow up" \
  --due-date 2026-07-15

outlook tasks complete ENTRY_ID
```

### Categories and rules

```bash
outlook categories list

outlook categories set ENTRY_ID "Red Category,Follow Up"

outlook rules list

outlook rules toggle "Move newsletters" --disable
```

### Account information

```bash
outlook account whoami

outlook account ooo
```

`account whoami` is the best first step when troubleshooting because it confirms the connected mailbox and Outlook's current environment.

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
outlook <group> <command> --help
```
