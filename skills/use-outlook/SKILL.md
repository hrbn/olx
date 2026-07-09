---
name: use-outlook
description: Guidance for driving classic Microsoft Outlook on Windows from the command line via the `outlook` CLI (outlook-cli). Use when the user wants to list, search, read, send, reply to, forward, move, delete, mark, or download attachments from mail; list or create folders; list, create, update, delete, or respond to calendar events/meetings; list, search, or resolve contacts; manage tasks; set categories; toggle mail rules; check out-of-office status; or inspect the bound Outlook account — via the `outlook` command, `outlook-cli`, or "the outlook CLI". Also use when troubleshooting `outlook` exit codes, COM errors, or EntryID-based arguments.
---

# Using outlook-cli

`outlook` is a CLI that drives the classic (desktop) Microsoft Outlook application on Windows through COM automation. It requires Windows with classic Outlook installed and a configured Outlook/MAPI profile — it does not work with the new Outlook app, Outlook.com, or Microsoft Graph, and mail/calendar operations cannot run on macOS or Linux (the CLI's `--help` can still be inspected anywhere; COM is imported lazily).

The tool auto-attaches to a running Outlook instance and will try to launch it if not already running.

## Core facts to know before running any command

- **Output is JSON by default**, for scripting. Pass `--markdown` right after `outlook` for human-readable rendering: `outlook --markdown mail list`. `--json` forces JSON explicitly (rarely needed since it's already the default).
- **Global form**: `outlook [--markdown | --json] <group> <command> [args...]`. Groups: `mail`, `folders`, `calendar`, `contacts`, `tasks`, `categories`, `rules`, `account`.
- **Almost every item-specific command takes an `entry_id` positional argument** — Outlook's EntryID string for that mail/event/contact/task. Get an EntryID from a `list`, `search`, or `get` call first; it is not something you construct or guess.
- **Exit codes**: `0` success, `1` a command or COM operation failed (e.g. bad EntryID, Outlook rejected the request), `2` the CLI could not connect to Outlook at all (Outlook not running/not launchable, no profile). On exit `2`, tell the user to open classic Outlook manually and retry — don't keep retrying the same command yourself.
- **Dates** are ISO-8601 local datetimes, e.g. `2026-07-07T14:30:00` (date-only `2026-07-07` is accepted where a command only needs a date).
- **Attachment paths** are resolved relative to the current working directory unless absolute.
- Every command supports `-h`/`--help` for its exact flags — trust that over guessing a flag name.
- `--limit` on list/search commands is capped at 1-100; pick a small limit for exploratory calls before widening.

## Command groups at a glance

| group | commands |
|---|---|
| `mail` | list, search, get, headers, send, reply, forward, move, delete, mark, drafts edit, drafts send, attachments list, attachments save |
| `folders` | list, create |
| `calendar` | list, get, create, update, delete, respond |
| `contacts` | list, search, get, resolve |
| `tasks` | list, create, complete |
| `categories` | list, set |
| `rules` | list, toggle |
| `account` | whoami, ooo |

For the full flag-by-flag reference (every argument, default, and choice for every command), read `references/full-command-reference.md`. Use the examples below for the common cases; drop into the full reference for anything not covered here or when a flag's exact name/default matters.

## Common workflows

**Read recent unread mail:**
```bash
outlook mail list --folder inbox --unread-only --limit 25
```

**Search then read one message:**
```bash
outlook mail search "quarterly planning" --folder inbox --scope subject_body
outlook mail get ENTRY_ID
```
`--scope` is one of `subject_body` (default), `subject`, `from`, or `dasl` (raw DASL filter query). Use `mail get ENTRY_ID --no-body` to skip fetching the body when you only need metadata/attachment list, or `--html` to also get the raw HTML body.

**Send mail:**
```bash
outlook mail send --to person@example.com --subject "Hello" --body "Hi from outlook-cli"
```
Add `--cc`, `--bcc`, `--attach`, `--importance {low,normal,high}`, or `--html` (treat body as HTML) as needed. Pass `--save-only` to save to Drafts instead of sending. Options that take several values are repeated once per value: `--to a@b.com --to c@d.com`, `--attach path1 --attach path2`.

**Reply / forward:**
```bash
outlook mail reply ENTRY_ID --body "Reply text" --reply-all
outlook mail forward ENTRY_ID --to person@example.com --body "FYI"
```

**Edit and send a draft:**
```bash
outlook mail drafts edit ENTRY_ID --subject "Revised subject" --body "Updated text"
outlook mail drafts send ENTRY_ID
```
`drafts edit` only changes the fields you pass; everything else on the draft is left alone.

**Move, delete, mark:**
```bash
outlook mail move ENTRY_ID "Archive"
outlook mail delete ENTRY_ID
outlook mail mark ENTRY_ID --read --flag
```
`delete` moves the mail to Deleted Items, it does not permanently purge it.

**Attachments:**
```bash
outlook mail attachments list ENTRY_ID
outlook mail attachments save ENTRY_ID ./attachments --index 1
```
Omit `--index` on `save` to save every attachment.

**Folders:**
```bash
outlook folders list --max-depth 4
outlook folders create "Project X" --parent "Inbox"
```

**Calendar:**
```bash
outlook calendar list --start 2026-07-07 --end 2026-07-14 --limit 20
outlook calendar create --subject "Planning" --start 2026-07-07T14:00:00 --end 2026-07-07T14:30:00 --attendees person@example.com --online
outlook calendar respond ENTRY_ID accept
```
Passing `--attendees` on `create` makes it a meeting invite instead of a plain appointment. `respond` takes `accept`, `tentative`, or `decline`; add `--no-send` to update your own calendar without notifying the organizer.

**Contacts:**
```bash
outlook contacts search "Jane Doe"
outlook contacts resolve "Jane Doe"
```
`search` looks at local contacts and (unless `--no-directory`) the org's Global Address List. `resolve` is the quick path from a display name to a plain SMTP address.

**Tasks:**
```bash
outlook tasks list --include-completed
outlook tasks create --subject "Follow up" --due-date 2026-07-15
outlook tasks complete ENTRY_ID
```

**Categories and rules:**
```bash
outlook categories list
outlook categories set ENTRY_ID "Red Category,Follow Up"
outlook rules list
outlook rules toggle "Move newsletters" --disable
```

**Account / diagnostics:**
```bash
outlook account whoami
outlook account ooo
```
Run `account whoami` first when troubleshooting: it confirms which mailbox is bound and what accounts/local time Outlook sees.

## Troubleshooting

- Exit code `2` (can't connect): classic Outlook isn't running or couldn't be launched, or there's no usable MAPI profile. Have the user open Outlook manually, then retry.
- Exit code `1` with a COM error message: usually a bad/stale `entry_id` (the item was moved/deleted since you fetched it — re-run `list`/`search` to get a fresh one), a rejected operation (e.g. replying to a meeting request the wrong way), or a transient COM disconnect (Outlook was closed mid-call) — retry once after confirming Outlook is still open.
- If a flag seems to do nothing, double check its exact name with `outlook <group> <command> -h` — flags are not fuzzy-matched.
