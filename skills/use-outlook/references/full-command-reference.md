# outlook-cli full command reference

Every group, command, and flag exposed by the `outlook` CLI. Read this when a common-case example in `SKILL.md` doesn't cover the flag you need, or when you need an exact default value or choice list.

```
outlook [-h] [--markdown | --json] <group> ...
```

- `<group>`: one of `mail`, `folders`, `calendar`, `contacts`, `tasks`, `categories`, `rules`, `account`
- `--markdown`: render output as human-readable markdown (default is JSON)
- `--json`: force JSON output (the default)

---

## mail

Read, search and send mail. `outlook mail <command> ...`

Commands: `list`, `search`, `get`, `headers`, `send`, `reply`, `forward`, `move`, `delete`, `mark`, `attachments`, `drafts`

### mail list

List mail in a folder, newest first.

```
outlook mail list [-h] [--folder FOLDER] [--limit LIMIT] [--offset OFFSET] [--unread-only]
                  [--since SINCE] [--until UNTIL] [--from-address FROM_ADDRESS]
```

- `--folder`: folder name or path (default: `inbox`)
- `--limit`: max items, 1-100 (default: `25`)
- `--offset`: pagination offset (default: `0`)
- `--unread-only`: only unread items (default: `False`)
- `--since`: ISO-8601 lower bound on received time
- `--until`: ISO-8601 upper bound on received time
- `--from-address`: substring match on sender email

### mail search

Search a mail folder by subject, body or sender.

```
outlook mail search [-h] [--folder FOLDER] [--scope {subject_body,subject,from,dasl}]
                    [--limit LIMIT]
                    query
```

- `query` (positional): search keywords or a raw DASL filter
- `--folder`: folder to search (default: `inbox`)
- `--scope`: `subject_body`, `subject`, `from`, or `dasl` (default: `subject_body`)
- `--limit`: max items, 1-100 (default: `25`)

### mail get

Fetch body, metadata and attachment list for one mail.

```
outlook mail get [-h] [--no-body] [--html] [--max-body-chars MAX_BODY_CHARS] entry_id
```

- `entry_id` (positional): EntryID of the mail item
- `--no-body`: omit the plain-text body (default: `False`)
- `--html`: also include the raw HTML body (default: `False`)
- `--max-body-chars`: truncate body beyond N chars, 0 = no limit (default: `10000`)

### mail headers

List header names, or fetch selected header values.

```
outlook mail headers [-h] [--header HEADER] entry_id
```

- `entry_id` (positional): EntryID of the mail item
- `--header`: header name to return, repeatable; omit to list all names (default: `[]`)

### mail send

Compose and send a new mail (or save to Drafts).

```
outlook mail send [-h] --to TO [TO ...] [--subject SUBJECT] [--body BODY] [--cc [CC ...]]
                  [--bcc [BCC ...]] [--html] [--attach [ATTACH ...]]
                  [--importance {low,normal,high}] [--save-only]
```

- `--to`: recipient address(es), required
- `--subject`: subject line (default: `''`)
- `--body`: message body (default: `''`)
- `--cc`: CC recipient(s)
- `--bcc`: BCC recipient(s)
- `--html`: treat body as HTML (default: `False`)
- `--attach`: absolute path(s) to local file(s)
- `--importance`: `low`, `normal`, or `high` (default: `normal`)
- `--save-only`: save to Drafts instead of sending (default: `False`)

### mail reply

Reply (or reply-all) to an existing mail.

```
outlook mail reply [-h] --body BODY [--reply-all] [--html] [--attach [ATTACH ...]] [--save-only]
                   entry_id
```

- `entry_id` (positional): EntryID of the mail to reply to
- `--body`: reply body, required (quoted original appended automatically)
- `--reply-all`: reply to all recipients (default: `False`)
- `--html`: treat body as HTML (default: `False`)
- `--attach`: absolute path(s) to file(s)
- `--save-only`: save to Drafts instead of sending (default: `False`)

### mail forward

Forward an existing mail with an optional note.

```
outlook mail forward [-h] --to TO [TO ...] [--body BODY] [--cc [CC ...]] [--html] [--save-only]
                     entry_id
```

- `entry_id` (positional): EntryID of the mail to forward
- `--to`: forward recipient(s), required
- `--body`: optional note above the forwarded mail (default: `''`)
- `--cc`: CC recipient(s)
- `--html`: treat body as HTML (default: `False`)
- `--save-only`: save to Drafts instead of sending (default: `False`)

### mail move

Move a mail to another folder.

```
outlook mail move [-h] entry_id target_folder
```

- `entry_id` (positional): EntryID of the mail to move
- `target_folder` (positional): destination folder

### mail delete

Delete a mail (moved to Deleted Items, not permanently purged).

```
outlook mail delete [-h] entry_id
```

- `entry_id` (positional): EntryID of the mail to delete

### mail mark

Toggle read state and/or follow-up flag.

```
outlook mail mark [-h] [--read] [--unread] [--flag] [--unflag] entry_id
```

- `entry_id` (positional): EntryID of the mail
- `--read`: mark as read (default: `False`)
- `--unread`: mark as unread (default: `False`)
- `--flag`: flag for follow-up (default: `False`)
- `--unflag`: clear the follow-up flag (default: `False`)

### mail attachments

`outlook mail attachments <subcommand> ...` — subcommands: `list`, `save`

#### mail attachments list

List attachments on a mail.

```
outlook mail attachments list [-h] entry_id
```

- `entry_id` (positional): EntryID of the mail

#### mail attachments save

Save mail attachments to a directory.

```
outlook mail attachments save [-h] [--index INDEX] entry_id output_dir
```

- `entry_id` (positional): EntryID of the mail
- `output_dir` (positional): absolute directory under the user profile
- `--index`: 1-indexed attachment; omit to save all

### mail drafts

`outlook mail drafts <subcommand> ...` — subcommands: `edit`, `send`

#### mail drafts edit

Update fields on a saved draft (only the flags passed are changed).

```
outlook mail drafts edit [-h] [--to TO [TO ...]] [--subject SUBJECT] [--body BODY] [--cc [CC ...]]
                         [--bcc [BCC ...]] [--html] [--attach [ATTACH ...]]
                         [--importance {low,normal,high}]
                         entry_id
```

- `entry_id` (positional): EntryID of the draft
- `--to`: replace recipient address(es)
- `--subject`: replace the subject line
- `--body`: replace the message body
- `--cc`: replace CC recipient(s)
- `--bcc`: replace BCC recipient(s)
- `--html`: treat body as HTML (default: `False`)
- `--attach`: absolute path(s) to add as attachment(s)
- `--importance`: `low`, `normal`, or `high`; sets importance

#### mail drafts send

Send a saved draft as-is.

```
outlook mail drafts send [-h] entry_id
```

- `entry_id` (positional): EntryID of the draft to send

---

## folders

List and create mail folders. `outlook folders <command> ...`

Commands: `list`, `create`

### folders list

List folders as a tree.

```
outlook folders list [-h] [--root ROOT] [--max-depth MAX_DEPTH]
```

- `--root`: start folder (default: whole default store)
- `--max-depth`: recursion depth (default: `4`)

### folders create

Create a new subfolder.

```
outlook folders create [-h] [--parent PARENT] name
```

- `name` (positional): new folder name
- `--parent`: parent folder (default: `Inbox`)

---

## calendar

Manage calendar events / meetings. `outlook calendar <command> ...`

Commands: `list`, `get`, `create`, `update`, `delete`, `respond`

### calendar list

List events in a date range.

```
outlook calendar list [-h] [--start START] [--end END] [--limit LIMIT] [--no-recurrences]
```

- `--start`: ISO-8601 start (default: now)
- `--end`: ISO-8601 end (default: start + 14 days)
- `--limit`: max events (default: `50`)
- `--no-recurrences`: don't expand recurring series (default: `False`)

### calendar get

Get full detail for one event.

```
outlook calendar get [-h] entry_id
```

- `entry_id` (positional): EntryID of the event

### calendar create

Create an appointment or meeting.

```
outlook calendar create [-h] --subject SUBJECT --start START --end END [--location LOCATION]
                        [--body BODY] [--attendees [ATTENDEES ...]] [--online]
                        [--reminder-minutes REMINDER_MINUTES]
                        [--recur-type {daily,weekly,monthly,yearly}]
                        [--recur-interval RECUR_INTERVAL] [--recur-occurrences RECUR_OCCURRENCES]
                        [--recur-end-date RECUR_END_DATE]
```

- `--subject`: event subject, required
- `--start`: ISO-8601 start, required
- `--end`: ISO-8601 end, required
- `--location`: location
- `--body`: event body/notes
- `--attendees`: attendee address(es); passing any makes it a meeting invite
- `--online`: mark as an online meeting (default: `False`)
- `--reminder-minutes`: reminder minutes before start (default: `15`)
- `--recur-type`: `daily`, `weekly`, `monthly`, or `yearly`
- `--recur-interval`: every N units (default: `1`)
- `--recur-occurrences`: end after N occurrences
- `--recur-end-date`: ISO-8601 date to end the series

### calendar update

Update fields on an existing event.

```
outlook calendar update [-h] [--subject SUBJECT] [--start START] [--end END] [--location LOCATION]
                        [--body BODY]
                        entry_id
```

- `entry_id` (positional): EntryID of the event
- `--subject`, `--start`, `--end`, `--location`, `--body`: only the flags passed are changed

### calendar delete

Delete an event.

```
outlook calendar delete [-h] entry_id
```

- `entry_id` (positional): EntryID of the event

### calendar respond

Accept / tentative / decline a meeting.

```
outlook calendar respond [-h] [--no-send] entry_id {accept,tentative,decline}
```

- `entry_id` (positional): EntryID of the meeting
- `response` (positional): `accept`, `tentative`, or `decline`
- `--no-send`: don't send a response to the organizer (default: `False`)

---

## contacts

List, search and resolve contacts. `outlook contacts <command> ...`

Commands: `list`, `search`, `get`, `resolve`

### contacts list

List contacts across all contact folders.

```
outlook contacts list [-h] [--limit LIMIT] [--offset OFFSET]
```

- `--limit`: max contacts (default: `50`)
- `--offset`: pagination offset (default: `0`)

### contacts search

Search contacts (and the org directory).

```
outlook contacts search [-h] [--limit LIMIT] [--no-directory] query
```

- `query` (positional): search words
- `--limit`: max results (default: `25`)
- `--no-directory`: skip the Global Address List (default: `False`)

### contacts get

Get full detail for one contact.

```
outlook contacts get [-h] entry_id
```

- `entry_id` (positional): EntryID of the contact

### contacts resolve

Resolve a name to an SMTP address.

```
outlook contacts resolve [-h] name
```

- `name` (positional): name or partial address to resolve

---

## tasks

Manage tasks / to-dos. `outlook tasks <command> ...`

Commands: `list`, `create`, `complete`

### tasks list

List tasks, soonest due first.

```
outlook tasks list [-h] [--limit LIMIT] [--include-completed]
```

- `--limit`: max tasks (default: `50`)
- `--include-completed`: include completed tasks (default: `False`)

### tasks create

Create a task.

```
outlook tasks create [-h] --subject SUBJECT [--due-date DUE_DATE] [--body BODY]
                     [--importance {low,normal,high}] [--reminder REMINDER]
```

- `--subject`: task subject, required
- `--due-date`: ISO-8601 due date
- `--body`: task notes
- `--importance`: `low`, `normal`, or `high` (default: `normal`)
- `--reminder`: ISO-8601 reminder time

### tasks complete

Mark a task complete.

```
outlook tasks complete [-h] entry_id
```

- `entry_id` (positional): EntryID of the task

---

## categories

List categories, set them on items. `outlook categories <command> ...`

Commands: `list`, `set`

### categories list

List all color categories.

```
outlook categories list [-h]
```

### categories set

Set categories on an item.

```
outlook categories set [-h] entry_id categories
```

- `entry_id` (positional): EntryID of the item
- `categories` (positional): comma-separated category names

---

## rules

List and toggle mail rules. `outlook rules <command> ...`

Commands: `list`, `toggle`

### rules list

List mail rules and their on/off state.

```
outlook rules list [-h]
```

### rules toggle

Enable or disable a mail rule by name.

```
outlook rules toggle [-h] [--disable] rule_name
```

- `rule_name` (positional): exact rule name
- `--disable`: disable the rule (default: `False`, meaning enable)

---

## account

Account / mailbox info. `outlook account <command> ...`

Commands: `whoami`, `ooo`

### account whoami

Show the bound mailbox, accounts and local time.

```
outlook account whoami [-h]
```

### account ooo

Read the Out-of-Office (auto-reply) state.

```
outlook account ooo [-h]
```

---

## Exit codes and error shape

- `0`: success
- `1`: a command or COM operation failed (bad/stale EntryID, Outlook rejected the operation, etc.). The error message is a formatted COM error, e.g. `COM Error 0x80004005: ...`, printed to stderr.
- `2`: the CLI could not connect to Outlook at all — Outlook isn't running, couldn't be launched, or no MAPI profile is configured. Have the user open classic Outlook manually and retry.
