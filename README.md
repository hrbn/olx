# outlook-classic-cli

`ol` is an agent-first CLI tool that controls classic Microsoft Outlook on Windows through COM automation. It works with mail, calendars, contacts, tasks, folders, categories, rules, and account settings.

## Requirements

- Windows with classic Microsoft Outlook installed and a working Outlook (MAPI) profile
- Python 3.10 or later
- pywin32, which installs automatically on Windows

`ol` connects to classic Outlook and starts it if it isn't running. If that fails, start Outlook yourself and run the command again.

## Installation

uv is the recommended option:

```bash
uv tool install git+https://github.com/hrbn/outlook-classic-cli
```

pipx also works:

```bash
pipx install git+https://github.com/hrbn/outlook-classic-cli
```

Or just install in a virtual environment:

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install git+https://github.com/hrbn/outlook-classic-cli
```

To run `ol` without installing it, use `uvx` or `pipx run`:

```bash
uvx --from git+https://github.com/hrbn/outlook-classic-cli ol account whoami
pipx run --spec git+https://github.com/hrbn/outlook-classic-cli ol account whoami
```

## Agent skill

The repo includes a skill that teaches AI coding agents to use `ol`. Install it with:

```bash
npx skills add https://github.com/hrbn/outlook-classic-cli
```

## Usage

Commands take the form `ol <group> <command>`. `ol --help` lists the groups, and `ol --version` prints the version.

Output is JSON unless you put `--markdown` before the group:

```bash
ol mail list --folder inbox --limit 10
ol --markdown calendar list --start 2026-07-07 --end 2026-07-14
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

Run `ol <group> <command> --help` for a command's options, or see [docs/commands.md](./docs/commands.md) for the full reference.

Dates and times are local ISO 8601, for example `2026-07-07T14:30:00`. Relative attachment paths resolve from the current working directory.

## Examples

List unread mail:

```bash
ol mail list --folder inbox --unread-only --limit 25
```

Search mail:

```bash
ol mail search "quarterly planning" --folder inbox --scope subject_body
```

Get a message without its body:

```bash
ol mail get ENTRY_ID --no-body
```

Save all attachments:

```bash
ol mail attachments save ENTRY_ID ./attachments
```

Get a whole conversation thread:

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

Edit a draft, then send it:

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

Check someone's free/busy time before scheduling:

```bash
ol calendar freebusy person@example.com --start 2026-07-07T09:00:00 --days 1
```

Resolve a name against your contacts and the directory:

```bash
ol contacts resolve "Jane Doe"
```

Show the active mailbox:

```bash
ol account whoami
```

Show, turn on, or turn off out-of-office:

```bash
ol account ooo
ol account ooo --on
ol account ooo --off
```

List shared and delegated mailboxes, open one, and read its Inbox:

```bash
ol account mailboxes
ol account open-mailbox shared@example.com
ol mail list --folder "Shared Mailbox/Inbox"
```

## API server

`ol serve` offers the same commands over HTTP and can send webhooks when new mail arrives. Install the server extra and start it:

```bash
uv tool install "outlook-classic-cli[server] @ git+https://github.com/hrbn/outlook-classic-cli"
set OL_API_KEY=change-me
ol serve --host 127.0.0.1 --port 8742
```

Each CLI command has a REST endpoint. For example, `ol mail list` is `GET /mail` and `ol mail send` is `POST /mail/send`. While the server runs, it lists every endpoint at `http://127.0.0.1:8742/docs`. All routes except `/health` require an `X-API-Key` header that matches `OL_API_KEY`.

```bash
curl -H "X-API-Key: change-me" "http://127.0.0.1:8742/mail?folder=inbox&limit=5"
```

### Webhooks

Register a URL to receive a `mail.received` event for each new message. Without a `folders` field, the subscription covers the Inbox and its subfolders:

```bash
curl -X POST http://127.0.0.1:8742/webhooks \
  -H "X-API-Key: change-me" -H "Content-Type: application/json" \
  -d '{"url": "https://example.com/hooks/ol", "events": ["mail.received"]}'
```

To cover other folders, pass `folders` with one or more paths. They use the same syntax as the CLI, so a well-known name like `"inbox"` or `"sent"` works, and so does a path like `"Inbox/Projects"`. The folders don't have to be under the Inbox.

```bash
curl -X POST http://127.0.0.1:8742/webhooks \
  -H "X-API-Key: change-me" -H "Content-Type: application/json" \
  -d '{"url": "https://example.com/hooks/ol", "events": ["mail.received"], "folders": ["Inbox/Projects"]}'
```

A folder's subfolders are included, so a subscription to `"Inbox/Projects"` gets mail that arrives in `Inbox/Projects/Quinn`. The `folder` field in each payload is the full path where the message arrived (`user@example.com/Inbox/Projects/Quinn`), which can be deeper than the folder you subscribed to.

Once any active subscription names folders, the server watches only the folders that subscriptions name. It stops watching the Inbox tree, so a subscription without `folders` gets no Inbox mail unless some subscription names the Inbox.

The response to a new subscription includes a `secret`, and the server never shows it again. Each delivery is a `POST` with this header:

```
X-Ol-Signature: sha256=<hmac-sha256 of the body, keyed with your secret>
```

To verify a delivery, compute the HMAC over the raw request body and compare. The server tries each delivery up to 3 times. It waits 2 seconds after the first failure and 8 seconds after the second, then drops the event.

Subscriptions are stored in a SQLite file and survive server restarts. The default path is `%LOCALAPPDATA%\outlook-classic-cli\webhooks.db`, and `OL_API_DB` overrides it.

The server finds new mail by polling the watched folders every 15 seconds, so events arrive with a delay. To change the interval, set `OL_POLL_INTERVAL` or pass `--poll-interval <seconds>` to `ol serve`. A shorter interval delivers events sooner and queries Outlook more often.

## Development

```bash
uv sync --extra dev
uv run pytest
uv run ol --help
```

With pip, install in editable mode:

```bash
pip install -e ".[dev]"
ol --help
```

## Exit codes

- `1`: a command or Outlook operation failed.
- `2`: the command line was invalid, or `ol` couldn't connect to Outlook. Details are on stderr.
- `130`: the command was interrupted.

## License

MIT. See [LICENSE](LICENSE).