# outlook-cli

Command-line control of classic Microsoft Outlook on Windows through COM Interop.

`outlook-cli` wraps the local Outlook desktop app in single-shot CLI commands for mail, folders, calendar events, contacts, tasks, categories, rules, out-of-office status, and account information. Output is JSON by default for scripts, with an optional Markdown renderer for human-readable results.

## Features

- List, search, read, send, reply to, forward, move, delete, mark, and download attachments from mail.
- List and create Outlook folders.
- List, create, update, delete, and respond to calendar events and meetings.
- List, search, fetch, and resolve contacts.
- List, create, and complete tasks.
- List or set categories, list or toggle mail rules, read out-of-office status, and inspect the current account.
- Auto-attaches to classic Outlook, launching it when possible if it is not already running.

## Requirements

- Python 3.10 or newer.
- Windows with classic Microsoft Outlook installed and configured.
- A working Outlook/MAPI profile for the mailbox you want to control.
- `pywin32`, installed automatically on Windows by the package metadata.

This tool uses Outlook COM automation, so operational commands must run on Windows with classic Outlook. The CLI help can be inspected on other platforms because COM modules are imported lazily.

## Installation

Install from GitHub:

```bash
uv tool install git+https://github.com/hrbn/outlook-cli
```

For development, install the project and test dependency into a local `uv` environment:

```bash
uv sync --extra dev
```

You can also run the CLI from the checkout without installing the script globally:

```bash
uv run outlook --help
```

## Usage

Show top-level help:

```bash
outlook --help
```

JSON is the default output format:

```bash
outlook mail list --folder inbox --limit 10
```

Use `--markdown` for a human-readable rendering:

```bash
outlook --markdown calendar list --start 2026-07-07 --end 2026-07-14
```

### Commands

```
outlook <group> <command>
```

| group | commands |
|------|----------|
| mail | list, search, get, headers, send, reply, forward, move, delete, mark, drafts edit, drafts send, attachments list, attachments save |
| folders | list, create |
| calendar | list, get, create, update, delete, respond |
| contacts | list, search, get, resolve |
| tasks | list, create, complete |
| categories | list, set |
| rules | list, toggle |
| account | whoami, ooo |

Full usage for each command can be accessed with `--help` or [here](./docs/commands.md)

### Examples

List unread mail from the inbox:

```bash
outlook mail list --folder inbox --unread-only --limit 25
```

Search mail by subject and body:

```bash
outlook mail search "quarterly planning" --folder inbox --scope subject_body
```

Fetch one message without the body:

```bash
outlook mail get ENTRY_ID --no-body
```

Save all attachments from a message:

```bash
outlook mail attachments save ENTRY_ID ./attachments
```

Compose and send a message:

```bash
outlook mail send --to person@example.com --subject "Hello" --body "Hi from outlook-cli"
```

Save a draft instead of sending:

```bash
outlook mail send --to person@example.com --subject "Draft" --body "Not sent yet" --save-only
```

Revise a saved draft, then send it:

```bash
outlook mail drafts edit ENTRY_ID --subject "Revised subject" --body "Updated text"
outlook mail drafts send ENTRY_ID
```

List upcoming calendar events:

```bash
outlook calendar list --start 2026-07-07 --end 2026-07-14 --limit 20
```

Create a meeting:

```bash
outlook calendar create \
  --subject "Planning" \
  --start 2026-07-07T14:00:00 \
  --end 2026-07-07T14:30:00 \
  --attendees person@example.com
```

Resolve a contact or directory entry:

```bash
outlook contacts resolve "Jane Doe"
```

Check the active mailbox:

```bash
outlook account whoami
```

Check out-of-office status:

```bash
outlook account ooo
```

## Development

Install development dependencies:

```bash
uv sync --extra dev
```

Run the test suite:

```bash
uv run pytest
```

Run the CLI from source:

```bash
uv run outlook --help
```

The package entry point is `outlook_cli.cli:main`. Client modules under `src/outlook_cli/client/` are organized by Outlook domain, while `src/outlook_cli/connection.py` owns COM initialization, Outlook attachment, and shutdown.

## Notes

- Exit code `2` means the CLI could not connect to Outlook.
- Exit code `1` means a command or COM operation failed.
- If Outlook does not auto-launch, open classic Outlook manually and retry the command.
- Date and time arguments use ISO-8601-style local datetimes, for example `2026-07-07T14:30:00`.
- Attachment paths are resolved from the current working directory when relative paths are provided.

## License

`outlook-cli` is licensed under the MIT license. See [LICENSE](LICENSE) for details.
