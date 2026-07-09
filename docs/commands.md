# Outlook CLI Command Reference

Command-line control of classic Microsoft Outlook (Windows, via COM).

## Global usage

```bash
outlook [-h] [--markdown | --json] <group> ...
```

**Groups:** `mail` · `folders` · `calendar` · `contacts` · `tasks` · `categories` · `rules` · `account`

| Flag | Description | Default |
|---|---|---|
| `--markdown` | Render output as human-readable markdown | `False` |
| `--json` | Force JSON output (already the default) | `False` |

## Contents

- [mail](#mail)
- [folders](#folders)
- [calendar](#calendar)
- [contacts](#contacts)
- [tasks](#tasks)
- [categories](#categories)
- [rules](#rules)
- [account](#account)

---

## mail

Read, search, and send mail.

```bash
outlook mail [-h] <command> ...
```

Commands: `list` · `search` · `get` · `headers` · `send` · `reply` · `forward` · `move` · `delete` · `mark` · `drafts` · `attachments`

### list

List mail in a folder, newest first.

```bash
outlook mail list [-h] [--folder FOLDER] [--limit LIMIT] [--offset OFFSET] [--unread-only]
                   [--since SINCE] [--until UNTIL] [--from-address FROM_ADDRESS]
```

| Flag | Description | Default |
|---|---|---|
| `--folder` | Folder name or path | `inbox` |
| `--limit` | Max items (1-100) | `25` |
| `--offset` | Pagination offset | `0` |
| `--unread-only` | Only unread items | `False` |
| `--since` | ISO-8601 lower bound on received time | - |
| `--until` | ISO-8601 upper bound on received time | - |
| `--from-address` | Substring match on sender email | - |

### search

Search a mail folder by subject, body, or sender.

```bash
outlook mail search [-h] [--folder FOLDER] [--scope {subject_body,subject,from,dasl}]
                     [--limit LIMIT] query
```

**Positional**

| Argument | Description |
|---|---|
| `query` | Search keywords or a raw DASL filter |

**Options**

| Flag | Description | Default |
|---|---|---|
| `--folder` | Folder to search | `inbox` |
| `--scope` | Where to look: `subject_body`, `subject`, `from`, `dasl` | `subject_body` |
| `--limit` | Max items (1-100) | `25` |

### get

Fetch body, metadata, and attachment list for one mail.

```bash
outlook mail get [-h] [--no-body] [--html] [--max-body-chars MAX_BODY_CHARS] entry_id
```

**Positional**

| Argument | Description |
|---|---|
| `entry_id` | EntryID of the mail item |

**Options**

| Flag | Description | Default |
|---|---|---|
| `--no-body` | Omit the plain-text body | `False` |
| `--html` | Also include the raw HTML body | `False` |
| `--max-body-chars` | Truncate body beyond N chars (`0` = no limit) | `10000` |

### headers

List header names, or fetch selected header values.

```bash
outlook mail headers [-h] [--header HEADER] entry_id
```

**Positional**

| Argument | Description |
|---|---|
| `entry_id` | EntryID of the mail item |

**Options**

| Flag | Description | Default |
|---|---|---|
| `--header` | Header name to return (repeatable). Omit to list all names | `[]` |

### send

Compose and send a new mail, or save it to Drafts.

```bash
outlook mail send [-h] --to TO [TO ...] [--subject SUBJECT] [--body BODY] [--cc [CC ...]]
                   [--bcc [BCC ...]] [--html] [--attach [ATTACH ...]]
                   [--importance {low,normal,high}] [--save-only]
```

| Flag | Description | Default |
|---|---|---|
| `--to` | Recipient address(es) | *required* |
| `--subject` | Subject line | `''` |
| `--body` | Message body | `''` |
| `--cc` | CC recipient(s) | - |
| `--bcc` | BCC recipient(s) | - |
| `--html` | Treat body as HTML | `False` |
| `--attach` | Absolute path(s) to local file(s) | - |
| `--importance` | `low`, `normal`, `high` | `normal` |
| `--save-only` | Save to Drafts instead of sending | `False` |

### reply

Reply, or reply-all, to an existing mail.

```bash
outlook mail reply [-h] --body BODY [--reply-all] [--html] [--attach [ATTACH ...]] [--save-only] entry_id
```

**Positional**

| Argument | Description |
|---|---|
| `entry_id` | EntryID of the mail to reply to |

**Options**

| Flag | Description | Default |
|---|---|---|
| `--body` | Reply body (quoted original appended) | *required* |
| `--reply-all` | Reply to all recipients | `False` |
| `--html` | Treat body as HTML | `False` |
| `--attach` | Absolute path(s) to file(s) | - |
| `--save-only` | Save to Drafts instead of sending | `False` |

### forward

Forward an existing mail with an optional note.

```bash
outlook mail forward [-h] --to TO [TO ...] [--body BODY] [--cc [CC ...]] [--html] [--save-only] entry_id
```

**Positional**

| Argument | Description |
|---|---|
| `entry_id` | EntryID of the mail to forward |

**Options**

| Flag | Description | Default |
|---|---|---|
| `--to` | Forward recipient(s) | *required* |
| `--body` | Optional note above the forwarded mail | `''` |
| `--cc` | CC recipient(s) | - |
| `--html` | Treat body as HTML | `False` |
| `--save-only` | Save to Drafts instead of sending | `False` |

### move

Move a mail to another folder.

```bash
outlook mail move [-h] entry_id target_folder
```

| Argument | Description |
|---|---|
| `entry_id` | EntryID of the mail to move |
| `target_folder` | Destination folder |

### delete

Delete a mail (moved to Deleted Items).

```bash
outlook mail delete [-h] entry_id
```

| Argument | Description |
|---|---|
| `entry_id` | EntryID of the mail to delete |

### mark

Toggle read state and/or follow-up flag.

```bash
outlook mail mark [-h] [--read] [--unread] [--flag] [--unflag] entry_id
```

**Positional**

| Argument | Description |
|---|---|
| `entry_id` | EntryID of the mail |

**Options**

| Flag | Description | Default |
|---|---|---|
| `--read` | Mark as read | `False` |
| `--unread` | Mark as unread | `False` |
| `--flag` | Flag for follow-up | `False` |
| `--unflag` | Clear the follow-up flag | `False` |

### drafts

Edit or send saved drafts.

```bash
outlook mail drafts [-h] <subcommand> ...
```

Subcommands: `edit` · `send`

**`drafts edit`** — update fields on a saved draft (only the flags you pass change)

```bash
outlook mail drafts edit [-h] [--to TO [TO ...]] [--subject SUBJECT] [--body BODY]
                          [--cc [CC ...]] [--bcc [BCC ...]] [--html] [--attach [ATTACH ...]]
                          [--importance {low,normal,high}] entry_id
```

**Positional**

| Argument | Description |
|---|---|
| `entry_id` | EntryID of the draft |

**Options**

| Flag | Description | Default |
|---|---|---|
| `--to` | Replace recipient address(es) | - |
| `--subject` | Replace the subject line | - |
| `--body` | Replace the message body | - |
| `--cc` | Replace CC recipient(s) | - |
| `--bcc` | Replace BCC recipient(s) | - |
| `--html` | Treat `--body` as HTML | `False` |
| `--attach` | Absolute path(s) to add as attachment(s) | - |
| `--importance` | `low`, `normal`, `high` | - |

**`drafts send`** — send a saved draft as-is

```bash
outlook mail drafts send [-h] entry_id
```

| Argument | Description |
|---|---|
| `entry_id` | EntryID of the draft to send |

### attachments

List or save mail attachments.

```bash
outlook mail attachments [-h] <subcommand> ...
```

Subcommands: `list` · `save`

**`attachments list`** — list attachments on a mail

```bash
outlook mail attachments list [-h] entry_id
```

| Argument | Description |
|---|---|
| `entry_id` | EntryID of the mail |

**`attachments save`** — save mail attachments to a directory

```bash
outlook mail attachments save [-h] [--index INDEX] entry_id output_dir
```

| Argument | Description | Default |
|---|---|---|
| `entry_id` | EntryID of the mail | - |
| `output_dir` | Absolute directory under your user profile | - |
| `--index` | 1-indexed attachment. Omit to save all | - |

---

## folders

List and create mail folders.

```bash
outlook folders [-h] <command> ...
```

Commands: `list` · `create`

### list

List folders as a tree.

```bash
outlook folders list [-h] [--root ROOT] [--max-depth MAX_DEPTH]
```

| Flag | Description | Default |
|---|---|---|
| `--root` | Start folder | whole default store |
| `--max-depth` | Recursion depth | `4` |

### create

Create a new subfolder.

```bash
outlook folders create [-h] [--parent PARENT] name
```

| Argument | Description | Default |
|---|---|---|
| `name` | New folder name | - |
| `--parent` | Parent folder | `Inbox` |

---

## calendar

Manage calendar events and meetings.

```bash
outlook calendar [-h] <command> ...
```

Commands: `list` · `get` · `create` · `update` · `delete` · `respond`

### list

List events in a date range.

```bash
outlook calendar list [-h] [--start START] [--end END] [--limit LIMIT] [--no-recurrences]
```

| Flag | Description | Default |
|---|---|---|
| `--start` | ISO-8601 start | now |
| `--end` | ISO-8601 end | start + 14 days |
| `--limit` | Max events | `50` |
| `--no-recurrences` | Don't expand recurring series | `False` |

### get

Get full detail for one event.

```bash
outlook calendar get [-h] entry_id
```

| Argument | Description |
|---|---|
| `entry_id` | EntryID of the event |

### create

Create an appointment or meeting.

```bash
outlook calendar create [-h] --subject SUBJECT --start START --end END
                         [--location LOCATION] [--body BODY] [--attendees [ATTENDEES ...]]
                         [--online] [--reminder-minutes REMINDER_MINUTES]
                         [--recur-type {daily,weekly,monthly,yearly}]
                         [--recur-interval RECUR_INTERVAL]
                         [--recur-occurrences RECUR_OCCURRENCES]
                         [--recur-end-date RECUR_END_DATE]
```

| Flag | Description | Default |
|---|---|---|
| `--subject` | Event subject | *required* |
| `--start` | ISO-8601 start | *required* |
| `--end` | ISO-8601 end | *required* |
| `--location` | Location | - |
| `--body` | Event body/notes | - |
| `--attendees` | Attendee address(es); makes it a meeting | - |
| `--online` | Mark as an online meeting | `False` |
| `--reminder-minutes` | Reminder minutes before start | `15` |
| `--recur-type` | `daily`, `weekly`, `monthly`, `yearly` | - |
| `--recur-interval` | Every N units | `1` |
| `--recur-occurrences` | End after N occurrences | - |
| `--recur-end-date` | ISO-8601 date to end the series | - |

### update

Update fields on an existing event.

```bash
outlook calendar update [-h] [--subject SUBJECT] [--start START] [--end END]
                         [--location LOCATION] [--body BODY] entry_id
```

| Argument | Description |
|---|---|
| `entry_id` | EntryID of the event |
| `--subject` | New subject |
| `--start` | New ISO-8601 start |
| `--end` | New ISO-8601 end |
| `--location` | New location |
| `--body` | New body/notes |

### delete

Delete an event.

```bash
outlook calendar delete [-h] entry_id
```

| Argument | Description |
|---|---|
| `entry_id` | EntryID of the event |

### respond

Accept, tentatively accept, or decline a meeting.

```bash
outlook calendar respond [-h] [--no-send] entry_id {accept,tentative,decline}
```

| Argument | Description | Default |
|---|---|---|
| `entry_id` | EntryID of the meeting | - |
| `response` | `accept`, `tentative`, or `decline` | - |
| `--no-send` | Don't send a response to the organizer | `False` |

---

## contacts

List, search, and resolve contacts.

```bash
outlook contacts [-h] <command> ...
```

Commands: `list` · `search` · `get` · `resolve`

### list

List contacts across all contact folders.

```bash
outlook contacts list [-h] [--limit LIMIT] [--offset OFFSET]
```

| Flag | Description | Default |
|---|---|---|
| `--limit` | Max contacts | `50` |
| `--offset` | Pagination offset | `0` |

### search

Search contacts, including the org directory.

```bash
outlook contacts search [-h] [--limit LIMIT] [--no-directory] query
```

| Argument | Description | Default |
|---|---|---|
| `query` | Search words | - |
| `--limit` | Max results | `25` |
| `--no-directory` | Skip the Global Address List | `False` |

### get

Get full detail for one contact.

```bash
outlook contacts get [-h] entry_id
```

| Argument | Description |
|---|---|
| `entry_id` | EntryID of the contact |

### resolve

Resolve a name to an SMTP address.

```bash
outlook contacts resolve [-h] name
```

| Argument | Description |
|---|---|
| `name` | Name or partial address to resolve |

---

## tasks

Manage tasks and to-dos.

```bash
outlook tasks [-h] <command> ...
```

Commands: `list` · `create` · `complete`

### list

List tasks, soonest due first.

```bash
outlook tasks list [-h] [--limit LIMIT] [--include-completed]
```

| Flag | Description | Default |
|---|---|---|
| `--limit` | Max tasks | `50` |
| `--include-completed` | Include completed tasks | `False` |

### create

Create a task.

```bash
outlook tasks create [-h] --subject SUBJECT [--due-date DUE_DATE] [--body BODY]
                      [--importance {low,normal,high}] [--reminder REMINDER]
```

| Flag | Description | Default |
|---|---|---|
| `--subject` | Task subject | *required* |
| `--due-date` | ISO-8601 due date | - |
| `--body` | Task notes | - |
| `--importance` | `low`, `normal`, `high` | `normal` |
| `--reminder` | ISO-8601 reminder time | - |

### complete

Mark a task complete.

```bash
outlook tasks complete [-h] entry_id
```

| Argument | Description |
|---|---|
| `entry_id` | EntryID of the task |

---

## categories

List categories and set them on items.

```bash
outlook categories [-h] <command> ...
```

Commands: `list` · `set`

### list

List all color categories.

```bash
outlook categories list [-h]
```

No arguments.

### set

Set categories on an item.

```bash
outlook categories set [-h] entry_id categories
```

| Argument | Description |
|---|---|
| `entry_id` | EntryID of the item |
| `categories` | Comma-separated category names |

---

## rules

List and toggle mail rules.

```bash
outlook rules [-h] <command> ...
```

Commands: `list` · `toggle`

### list

List mail rules and their on/off state.

```bash
outlook rules list [-h]
```

No arguments.

### toggle

Enable or disable a mail rule by name.

```bash
outlook rules toggle [-h] [--disable] rule_name
```

| Argument | Description | Default |
|---|---|---|
| `rule_name` | Exact rule name | - |
| `--disable` | Disable the rule | `False` (enables by default) |

---

## account

Account and mailbox info.

```bash
outlook account [-h] <command> ...
```

Commands: `whoami` · `ooo`

### whoami

Show the bound mailbox, accounts, and local time.

```bash
outlook account whoami [-h]
```

No arguments.

### ooo

Read the Out-of-Office (auto-reply) state.

```bash
outlook account ooo [-h]
```

No arguments.
