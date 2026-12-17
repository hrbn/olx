# outlook-classic-cli

Command line control of classic Microsoft Outlook on Windows through COM automation.

The package installs a single command, `ol`, which exposes Outlook as a collection of CLI commands for mail, calendars, contacts, tasks, folders, rules, categories, and account settings. Commands return JSON by default for scripting, with optional Markdown output for interactive use.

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

Because `ol` uses Outlook COM automation, operational commands must run on Windows with classic Outlook.

## Installation

### uv (recommended)

```bash
uv tool install git+https://github.com/hrbn/outlook-classic-cli
```

### pipx

```bash
pipx install git+https://github.com/hrbn/outlook-classic-cli
```

### Virtual environment

If you are not using `uv` or `pipx`:

```bash
python -m venv .venv
.venv\Scripts\activate
pip install git+https://github.com/hrbn/outlook-classic-cli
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
.venv\Scripts\ol.exe --version
```

### Run without installing

Run directly with `uvx` or `pipx run`:

```bash
uvx --from git+https://github.com/hrbn/outlook-classic-cli ol account whoami
pipx run --spec git+https://github.com/hrbn/outlook-classic-cli ol account whoami
```

This is useful for occasional use or when another executable named `ol` is already on your `PATH`. For regular use, install the package instead.

## Agent skill

`ol` includes an agent skill that teaches AI coding agents how to use the CLI. Install it with:

```bash
npx skills add https://github.com/hrbn/outlook-classic-cli
```

By default, the skill is installed into the current project. Use `-g` to install it globally or `-a` to install it for specific agents.

Examples:

```bash
# Install globally
npx skills add -g https://github.com/hrbn/outlook-classic-cli

# Install only for Codex
npx skills add -a codex https://github.com/hrbn/outlook-classic-cli

# Install only for Claude Code
npx skills add -a claude-code https://github.com/hrbn/outlook-classic-cli
```

### Development install

```bash
uv sync --extra dev
uv run ol --help
```

Or:

```bash
pip install -e ".[dev]"
ol --help
```

## Usage

Show help:

```bash
ol --help
```

Show version information:

```bash
ol --version
```

Commands return JSON by default:

```bash
ol mail list --folder inbox --limit 10
```

Render output as Markdown:

```bash
ol --markdown calendar list --start 2026-07-07 --end 2026-07-14
```

### Command groups

```text
ol <group> <command>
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

See `ol <group> <command> --help` or [docs/commands.md](./docs/commands.md) for complete documentation.

## Examples

List unread mail:

```bash
ol mail list --folder inbox --unread-only --limit 25
```

Search mail:

```bash
ol mail search "quarterly planning" --folder inbox --scope subject_body
```

Fetch a message without the body:

```bash
ol mail get ENTRY_ID --no-body
```

Save all attachments:

```bash
ol mail attachments save ENTRY_ID ./attachments
```

Fetch a whole conversation thread:

```bash
ol mail thread ENTRY_ID
```

Send a message:

```bash
ol mail send \
  --to person@example.com \
  --subject "Hello" \
  --body "Hi from outlook_classic_cli"
```

Save a draft:

```bash
ol mail send \
  --to person@example.com \
  --subject "Draft" \
  --body "Not sent yet" \
  --save-only
```

Edit and send a draft:

```bash
ol mail drafts edit ENTRY_ID \
  --subject "Revised subject" \
  --body "Updated text"

ol mail drafts send ENTRY_ID
```

List upcoming events:

```bash
ol calendar list \
  --start 2026-07-07 \
  --end 2026-07-14 \
  --limit 20
```

Create a meeting:

```bash
ol calendar create \
  --subject "Planning" \
  --start 2026-07-07T14:00:00 \
  --end 2026-07-07T14:30:00 \
  --attendees person@example.com
```

Check free/busy before scheduling:

```bash
ol calendar freebusy person@example.com --start 2026-07-07T09:00:00 --days 1
```

Resolve a contact:

```bash
ol contacts resolve "Jane Doe"
```

Show the active mailbox:

```bash
ol account whoami
```

Show or set out-of-office status:

```bash
ol account ooo
ol account ooo --on
ol account ooo --off
```

List and open a shared mailbox:

```bash
ol account mailboxes
ol account open-mailbox shared@example.com
ol mail list --folder "Shared Mailbox/Inbox"
```

## API server

For programmatic/external access, the same functionality is available over
HTTP, with webhook notifications when new mail arrives.

Install the server extra and start it:

```bash
uv tool install "outlook-classic-cli[server] @ git+https://github.com/hrbn/outlook-classic-cli"
set OL_API_KEY=change-me
ol serve --host 127.0.0.1 --port 8742
```

Every CLI command has an equivalent REST endpoint (`ol mail list` ->
`GET /mail`, `ol mail send` -> `POST /mail/send`, etc.) — see the
auto-generated docs at `http://127.0.0.1:8742/docs` once the server is
running. All routes except `/health` require an `X-API-Key` header matching
`OL_API_KEY`.

```bash
curl -H "X-API-Key: change-me" "http://127.0.0.1:8742/mail?folder=inbox&limit=5"
```

### Webhooks

Register a URL to receive a `mail.received` event whenever new mail lands.
By default that's the Inbox and its subfolders:

```bash
curl -X POST http://127.0.0.1:8742/webhooks \
  -H "X-API-Key: change-me" -H "Content-Type: application/json" \
  -d '{"url": "https://example.com/hooks/ol", "events": ["mail.received"]}'
```

Pass `folders` with one or more folder paths (well-known names like
`"inbox"`/`"sent"`, or slash-delimited paths like `"Inbox/Projects"` — same
syntax as everywhere else the CLI takes a folder) to scope delivery to just
those folders instead, including folders outside the Inbox tree entirely:

```bash
curl -X POST http://127.0.0.1:8742/webhooks \
  -H "X-API-Key: change-me" -H "Content-Type: application/json" \
  -d '{"url": "https://example.com/hooks/ol", "events": ["mail.received"], "folders": ["Inbox/Projects"]}'
```

Naming a folder also covers its subfolders, so `"Inbox/Projects"` receives
mail landing in `Inbox/Projects/Quinn`. The `folder` field in the delivered
payload is the mail's own full path (`user@example.com/Inbox/Projects/Quinn`),
which may be more specific than the folder you subscribed to.

Once *any* active subscription names folders, the server polls exactly the
union of named folders instead of the Inbox tree — so an unscoped
subscription (no `folders`) alongside a scoped one will stop seeing Inbox
mail unless Inbox is also named by some subscription.

The response includes a `secret`, shown only at creation time. Each
delivery is a signed `POST` — verify it by recomputing the signature over
the raw request body:

```
X-Ol-Signature: sha256=<hmac-sha256 of the body, keyed with your secret>
```

Deliveries are retried with backoff (immediate, then +2s, then +8s) before
being dropped. Subscriptions persist in a SQLite file (`OL_API_DB`
env var, default `%LOCALAPPDATA%\outlook-classic-cli\webhooks.db`) and survive
server restarts.

New mail is detected by polling watched folders (default every 15s), not an
instant push — set OL_POLL_INTERVAL or pass
`ol serve --poll-interval <seconds>` to tune the latency/overhead
trade-off.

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
uv run ol --help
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
