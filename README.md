# outlook-cli

Command line control of classic Microsoft Outlook on Windows through COM automation.

`outlook-cli` exposes Outlook as a collection of CLI commands for mail, calendars, contacts, tasks, folders, rules, categories, and account settings. Commands return JSON by default for scripting, with optional Markdown output for interactive use.

## Capabilities

| Area | Supported operations |
|------|----------------------|
| **Mail** | List, search, read, send, reply, forward, move, delete, mark, edit drafts, send drafts, list attachments, save attachments, fetch a conversation thread |
| **Calendar** | List, view, create, update, delete, and respond to meetings; look up free/busy |
| **Contacts** | List, search, retrieve, and resolve contacts or directory entries |
| **Tasks** | List, create, complete, get, and search tasks |
| **Folders** | List, create, rename, move, delete, and empty folders |
| **Categories** | List and assign categories |
| **Rules** | List and enable or disable mail rules |
| **Account** | Show mailbox information, read/set out-of-office status, list and open shared/delegated mailboxes |

Additional features:

- JSON output by default, with optional Markdown rendering.
- Automatically connects to classic Outlook and launches it when possible.
- Suitable for both scripting and interactive use.

## Requirements

- Windows with classic Microsoft Outlook installed and configured.
- A working Outlook/MAPI profile.
- Python 3.10 or later.
- `pywin32` (installed automatically on Windows).

Because `outlook-cli` uses Outlook COM automation, operational commands must run on Windows with classic Outlook.

## Installation

### uv (recommended)

```bash
uv tool install git+https://github.com/hrbn/outlook-cli
```

### pipx

```bash
pipx install git+https://github.com/hrbn/outlook-cli
```

### Virtual environment

If you are not using `uv` or `pipx`:

```bash
python -m venv .venv
.venv\Scripts\activate
pip install git+https://github.com/hrbn/outlook-cli
```

Activation commands:

PowerShell:

```powershell
.venv\Scripts\Activate.ps1
```

Git Bash or WSL:

```bash
source .venv/Scripts/activate
```

Without activating the environment:

```bash
.venv\Scripts\outlook.exe --version
```

### Run without installing

Run directly with `uvx` or `pipx run`:

```bash
uvx --from git+https://github.com/hrbn/outlook-cli outlook account whoami
pipx run --spec git+https://github.com/hrbn/outlook-cli outlook account whoami
```

This is useful for occasional use or when another executable named `outlook` is already on your `PATH`. For regular use, install the package instead.

## Agent skill

`outlook-cli` includes an agent skill that teaches AI coding agents how to use the CLI. Install it with:

```bash
npx skills add https://github.com/hrbn/outlook-cli
```

By default, the skill is installed into the current project. Use `-g` to install it globally or `-a` to install it for specific agents.

Examples:

```bash
# Install globally
npx skills add -g https://github.com/hrbn/outlook-cli

# Install only for Codex
npx skills add -a codex https://github.com/hrbn/outlook-cli

# Install only for Claude Code
npx skills add -a claude-code https://github.com/hrbn/outlook-cli
```

### Development install

```bash
uv sync --extra dev
uv run outlook --help
```

Or:

```bash
pip install -e ".[dev]"
outlook --help
```

## Usage

Show help:

```bash
outlook --help
```

Show version information:

```bash
outlook --version
```

Commands return JSON by default:

```bash
outlook mail list --folder inbox --limit 10
```

Render output as Markdown:

```bash
outlook --markdown calendar list --start 2026-07-07 --end 2026-07-14
```

### Command groups

```text
outlook <group> <command>
```

| Group | Commands |
|------|----------|
| `mail` | list, search, get, headers, thread, send, reply, forward, move, delete, mark, drafts edit, drafts send, attachments list, attachments save |
| `folders` | list, create, rename, move, delete, empty |
| `calendar` | list, get, create, update, delete, respond, freebusy |
| `contacts` | list, search, get, resolve |
| `tasks` | list, create, complete, get, search |
| `categories` | list, set |
| `rules` | list, toggle |
| `account` | whoami, ooo, mailboxes, open-mailbox |

See `outlook <group> <command> --help` or [docs/commands.md](./docs/commands.md) for complete documentation.

## Examples

List unread mail:

```bash
outlook mail list --folder inbox --unread-only --limit 25
```

Search mail:

```bash
outlook mail search "quarterly planning" --folder inbox --scope subject_body
```

Fetch a message without the body:

```bash
outlook mail get ENTRY_ID --no-body
```

Save all attachments:

```bash
outlook mail attachments save ENTRY_ID ./attachments
```

Fetch a whole conversation thread:

```bash
outlook mail thread ENTRY_ID
```

Send a message:

```bash
outlook mail send \
  --to person@example.com \
  --subject "Hello" \
  --body "Hi from outlook-cli"
```

Save a draft:

```bash
outlook mail send \
  --to person@example.com \
  --subject "Draft" \
  --body "Not sent yet" \
  --save-only
```

Edit and send a draft:

```bash
outlook mail drafts edit ENTRY_ID \
  --subject "Revised subject" \
  --body "Updated text"

outlook mail drafts send ENTRY_ID
```

List upcoming events:

```bash
outlook calendar list \
  --start 2026-07-07 \
  --end 2026-07-14 \
  --limit 20
```

Create a meeting:

```bash
outlook calendar create \
  --subject "Planning" \
  --start 2026-07-07T14:00:00 \
  --end 2026-07-07T14:30:00 \
  --attendees person@example.com
```

Check free/busy before scheduling:

```bash
outlook calendar freebusy person@example.com --start 2026-07-07T09:00:00 --days 1
```

Resolve a contact:

```bash
outlook contacts resolve "Jane Doe"
```

Show the active mailbox:

```bash
outlook account whoami
```

Show or set out-of-office status:

```bash
outlook account ooo
outlook account ooo --on
outlook account ooo --off
```

List and open a shared mailbox:

```bash
outlook account mailboxes
outlook account open-mailbox shared@example.com
outlook mail list --folder "Shared Mailbox/Inbox"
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

## Notes

- Exit code `1` indicates a command or Outlook operation failed.
- Exit code `2` indicates an invalid command line or a failure to connect to Outlook. See `stderr` for details.
- Exit code `130` indicates the command was interrupted.
- If Outlook cannot be launched automatically, start classic Outlook manually and retry.
- Date and time arguments use local ISO 8601 format, for example `2026-07-07T14:30:00`.
- Relative attachment paths are resolved from the current working directory.

## License

Licensed under the MIT License. See [LICENSE](LICENSE).