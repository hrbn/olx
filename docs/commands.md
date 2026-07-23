# `olx`

Command-line control of classic Microsoft Outlook (Windows, via COM).

**Usage**:

```console
$ olx [OPTIONS] COMMAND [ARGS]...
```

**Options**:

* `--markdown`: Render output as human-readable markdown (default is JSON).
* `--version`: Show the version and repository URL, then exit.
* `--install-completion`: Install completion for the current shell.
* `--show-completion`: Show completion for the current shell, to copy it or customize the installation.
* `--help`: Show this message and exit.

**Commands**:

* `serve`: Run the HTTP API server (install the...
* `mail`: Read, search and send mail.
* `folders`: List and create mail folders.
* `calendar`: Manage calendar events / meetings.
* `contacts`: List, search and resolve contacts.
* `tasks`: Manage tasks / to-dos.
* `categories`: List categories, set them on items.
* `rules`: List and toggle mail rules.
* `account`: Account / mailbox info.

## `olx serve`

Run the HTTP API server (install the 'server' extra: pip install olx[server]).

**Usage**:

```console
$ olx serve [OPTIONS]
```

**Options**:

* `--host TEXT`: Interface to bind.  [default: 127.0.0.1]
* `--port INTEGER`: Port to listen on.  [default: 8742]
* `--db TEXT`: Path to the webhook subscriptions SQLite file.
* `--poll-interval FLOAT`: Seconds between new-mail polls for webhooks (default 15, or $OLX_POLL_INTERVAL).
* `--help`: Show this message and exit.

## `olx mail`

Read, search and send mail.

**Usage**:

```console
$ olx mail [OPTIONS] COMMAND [ARGS]...
```

**Options**:

* `--help`: Show this message and exit.

**Commands**:

* `list`: List mail in a folder, newest first.
* `search`: Search a mail folder by subject, body or...
* `get`: Fetch body, metadata and attachment list...
* `headers`: List header names, or fetch selected...
* `thread`: Fetch every message in the mail's...
* `send`: Compose and send a new mail (or save to...
* `reply`: Reply (or reply-all) to an existing mail.
* `forward`: Forward an existing mail with an optional...
* `move`: Move a mail to another folder.
* `delete`: Delete a mail (moved to Deleted Items).
* `mark`: Toggle read state and/or follow-up flag.
* `attachments`: List or save mail attachments.
* `drafts`: Edit or send saved drafts.

### `olx mail list`

List mail in a folder, newest first.

**Usage**:

```console
$ olx mail list [OPTIONS]
```

**Options**:

* `--folder TEXT`: Folder name or path.  [default: inbox]
* `--limit INTEGER`: Max items (1-100).  [default: 25]
* `--offset INTEGER`: Pagination offset.  [default: 0]
* `--unread-only`: Only unread items.
* `--since TEXT`: ISO-8601 lower bound on received time.
* `--until TEXT`: ISO-8601 upper bound on received time.
* `--from-address TEXT`: Substring match on sender email.
* `--help`: Show this message and exit.

### `olx mail search`

Search a mail folder by subject, body or sender.

**Usage**:

```console
$ olx mail search [OPTIONS] QUERY
```

**Arguments**:

* `QUERY`: Search keywords or a raw DASL filter.  [required]

**Options**:

* `--folder TEXT`: Folder to search.  [default: inbox]
* `--scope [subject_body|subject|from|dasl]`: Where to look.  [default: subject_body]
* `--limit INTEGER`: Max items (1-100).  [default: 25]
* `--help`: Show this message and exit.

### `olx mail get`

Fetch body, metadata and attachment list for one mail.

**Usage**:

```console
$ olx mail get [OPTIONS] ENTRY_ID
```

**Arguments**:

* `ENTRY_ID`: EntryID of the mail item.  [required]

**Options**:

* `--no-body`: Omit the plain-text body.
* `--html`: Also include the raw HTML body.
* `--max-body-chars INTEGER`: Truncate body beyond N chars (0 = no limit).  [default: 10000]
* `--help`: Show this message and exit.

### `olx mail headers`

List header names, or fetch selected header values.

**Usage**:

```console
$ olx mail headers [OPTIONS] ENTRY_ID
```

**Arguments**:

* `ENTRY_ID`: EntryID of the mail item.  [required]

**Options**:

* `--header TEXT`: Header name to return (repeatable). Omit to list all names.
* `--help`: Show this message and exit.

### `olx mail thread`

Fetch every message in the mail's conversation thread.

**Usage**:

```console
$ olx mail thread [OPTIONS] ENTRY_ID
```

**Arguments**:

* `ENTRY_ID`: EntryID of a mail in the thread.  [required]

**Options**:

* `--folder TEXT`: Folder to search if conversation view is unavailable.
* `--help`: Show this message and exit.

### `olx mail send`

Compose and send a new mail (or save to Drafts).

**Usage**:

```console
$ olx mail send [OPTIONS]
```

**Options**:

* `--to TEXT`: Recipient address (repeatable).  [required]
* `--subject TEXT`: Subject line.
* `--body TEXT`: Message body.
* `--cc TEXT`: CC recipient (repeatable).
* `--bcc TEXT`: BCC recipient (repeatable).
* `--html`: Treat body as HTML.
* `--attach TEXT`: Absolute path to a local file (repeatable).
* `--importance [low|normal|high]`: [default: normal]
* `--save-only`: Save to Drafts instead of sending.
* `--help`: Show this message and exit.

### `olx mail reply`

Reply (or reply-all) to an existing mail.

**Usage**:

```console
$ olx mail reply [OPTIONS] ENTRY_ID
```

**Arguments**:

* `ENTRY_ID`: EntryID of the mail to reply to.  [required]

**Options**:

* `--body TEXT`: Reply body (quoted original appended).  [required]
* `--reply-all`: Reply to all recipients.
* `--html`: Treat body as HTML.
* `--attach TEXT`: Absolute path to a file (repeatable).
* `--save-only`: Save to Drafts instead of sending.
* `--help`: Show this message and exit.

### `olx mail forward`

Forward an existing mail with an optional note.

**Usage**:

```console
$ olx mail forward [OPTIONS] ENTRY_ID
```

**Arguments**:

* `ENTRY_ID`: EntryID of the mail to forward.  [required]

**Options**:

* `--to TEXT`: Forward recipient (repeatable).  [required]
* `--body TEXT`: Optional note above the forwarded mail.
* `--cc TEXT`: CC recipient (repeatable).
* `--html`: Treat body as HTML.
* `--save-only`: Save to Drafts instead of sending.
* `--help`: Show this message and exit.

### `olx mail move`

Move a mail to another folder.

**Usage**:

```console
$ olx mail move [OPTIONS] ENTRY_ID TARGET_FOLDER
```

**Arguments**:

* `ENTRY_ID`: EntryID of the mail to move.  [required]
* `TARGET_FOLDER`: Destination folder.  [required]

**Options**:

* `--help`: Show this message and exit.

### `olx mail delete`

Delete a mail (moved to Deleted Items).

**Usage**:

```console
$ olx mail delete [OPTIONS] ENTRY_ID
```

**Arguments**:

* `ENTRY_ID`: EntryID of the mail to delete.  [required]

**Options**:

* `--help`: Show this message and exit.

### `olx mail mark`

Toggle read state and/or follow-up flag.

Four independent flags rather than ``--read/--unread`` pairs: a paired
flag resolves conflicting input by last-one-wins, whereas ``--read``
and ``--flag`` take precedence over their negations. Omitting both
leaves that attribute untouched.

**Usage**:

```console
$ olx mail mark [OPTIONS] ENTRY_ID
```

**Arguments**:

* `ENTRY_ID`: EntryID of the mail.  [required]

**Options**:

* `--read`: Mark as read.
* `--unread`: Mark as unread.
* `--flag`: Flag for follow-up.
* `--unflag`: Clear the follow-up flag.
* `--help`: Show this message and exit.

### `olx mail attachments`

List or save mail attachments.

**Usage**:

```console
$ olx mail attachments [OPTIONS] COMMAND [ARGS]...
```

**Options**:

* `--help`: Show this message and exit.

**Commands**:

* `list`: List attachments on a mail.
* `save`: Save mail attachments to a directory.

#### `olx mail attachments list`

List attachments on a mail.

**Usage**:

```console
$ olx mail attachments list [OPTIONS] ENTRY_ID
```

**Arguments**:

* `ENTRY_ID`: EntryID of the mail.  [required]

**Options**:

* `--help`: Show this message and exit.

#### `olx mail attachments save`

Save mail attachments to a directory.

**Usage**:

```console
$ olx mail attachments save [OPTIONS] ENTRY_ID OUTPUT_DIR
```

**Arguments**:

* `ENTRY_ID`: EntryID of the mail.  [required]
* `OUTPUT_DIR`: Absolute directory under your user profile.  [required]

**Options**:

* `--index INTEGER`: 1-indexed attachment. Omit to save all.
* `--help`: Show this message and exit.

### `olx mail drafts`

Edit or send saved drafts.

**Usage**:

```console
$ olx mail drafts [OPTIONS] COMMAND [ARGS]...
```

**Options**:

* `--help`: Show this message and exit.

**Commands**:

* `edit`: Update fields on a saved draft (only the...
* `send`: Send a saved draft as-is.

#### `olx mail drafts edit`

Update fields on a saved draft (only the flags you pass change).

A repeatable option cannot carry an empty list, so there is no way to
clear an existing recipient list here — pass the recipients you want
to keep, or delete and recreate the draft.

**Usage**:

```console
$ olx mail drafts edit [OPTIONS] ENTRY_ID
```

**Arguments**:

* `ENTRY_ID`: EntryID of the draft.  [required]

**Options**:

* `--to TEXT`: Replace recipient address (repeatable).
* `--subject TEXT`: Replace the subject line.
* `--body TEXT`: Replace the message body.
* `--cc TEXT`: Replace CC recipient (repeatable).
* `--bcc TEXT`: Replace BCC recipient (repeatable).
* `--html`: Treat --body as HTML.
* `--attach TEXT`: Absolute path to add as an attachment (repeatable).
* `--importance [low|normal|high]`: Set importance.
* `--help`: Show this message and exit.

#### `olx mail drafts send`

Send a saved draft as-is.

**Usage**:

```console
$ olx mail drafts send [OPTIONS] ENTRY_ID
```

**Arguments**:

* `ENTRY_ID`: EntryID of the draft to send.  [required]

**Options**:

* `--help`: Show this message and exit.

## `olx folders`

List and create mail folders.

**Usage**:

```console
$ olx folders [OPTIONS] COMMAND [ARGS]...
```

**Options**:

* `--help`: Show this message and exit.

**Commands**:

* `list`: List folders as a tree.
* `create`: Create a new subfolder.
* `rename`: Rename a folder.
* `move`: Move a folder under a new parent.
* `delete`: Delete a folder (moved to Deleted Items).
* `empty`: Delete every item directly in a folder...

### `olx folders list`

List folders as a tree.

**Usage**:

```console
$ olx folders list [OPTIONS]
```

**Options**:

* `--root TEXT`: Start folder (default: whole default store).
* `--max-depth INTEGER`: Recursion depth.  [default: 4]
* `--help`: Show this message and exit.

### `olx folders create`

Create a new subfolder.

**Usage**:

```console
$ olx folders create [OPTIONS] NAME
```

**Arguments**:

* `NAME`: New folder name.  [required]

**Options**:

* `--parent TEXT`: Parent folder (default: Inbox).
* `--help`: Show this message and exit.

### `olx folders rename`

Rename a folder. Default folders cannot be renamed.

**Usage**:

```console
$ olx folders rename [OPTIONS] FOLDER NEW_NAME
```

**Arguments**:

* `FOLDER`: Folder name or path.  [required]
* `NEW_NAME`: New folder name.  [required]

**Options**:

* `--help`: Show this message and exit.

### `olx folders move`

Move a folder under a new parent. Default folders cannot be moved.

**Usage**:

```console
$ olx folders move [OPTIONS] FOLDER TARGET_PARENT
```

**Arguments**:

* `FOLDER`: Folder name or path to move.  [required]
* `TARGET_PARENT`: Destination parent folder.  [required]

**Options**:

* `--help`: Show this message and exit.

### `olx folders delete`

Delete a folder (moved to Deleted Items). Default folders cannot be deleted.

**Usage**:

```console
$ olx folders delete [OPTIONS] FOLDER
```

**Arguments**:

* `FOLDER`: Folder name or path.  [required]

**Options**:

* `--help`: Show this message and exit.

### `olx folders empty`

Delete every item directly in a folder (subfolders are untouched).

**Usage**:

```console
$ olx folders empty [OPTIONS] FOLDER
```

**Arguments**:

* `FOLDER`: Folder name or path.  [required]

**Options**:

* `--help`: Show this message and exit.

## `olx calendar`

Manage calendar events / meetings.

**Usage**:

```console
$ olx calendar [OPTIONS] COMMAND [ARGS]...
```

**Options**:

* `--help`: Show this message and exit.

**Commands**:

* `list`: List events in a date range.
* `get`: Get full detail for one event.
* `create`: Create an appointment or meeting.
* `update`: Update fields on an existing event.
* `delete`: Delete an event.
* `respond`: Accept / tentative / decline a meeting.
* `freebusy`: Look up free/busy blocks for an address.

### `olx calendar list`

List events in a date range.

**Usage**:

```console
$ olx calendar list [OPTIONS]
```

**Options**:

* `--start TEXT`: ISO-8601 start (default: now).
* `--end TEXT`: ISO-8601 end (default: start + 14 days).
* `--limit INTEGER`: Max events.  [default: 50]
* `--no-recurrences`: Don't expand recurring series.
* `--help`: Show this message and exit.

### `olx calendar get`

Get full detail for one event.

**Usage**:

```console
$ olx calendar get [OPTIONS] ENTRY_ID
```

**Arguments**:

* `ENTRY_ID`: EntryID of the event.  [required]

**Options**:

* `--help`: Show this message and exit.

### `olx calendar create`

Create an appointment or meeting.

**Usage**:

```console
$ olx calendar create [OPTIONS]
```

**Options**:

* `--subject TEXT`: Event subject.  [required]
* `--start TEXT`: ISO-8601 start.  [required]
* `--end TEXT`: ISO-8601 end.  [required]
* `--location TEXT`: Location.
* `--body TEXT`: Event body/notes.
* `--attendees TEXT`: Attendee address (repeatable); makes it a meeting.
* `--online`: Mark as an online meeting.
* `--reminder-minutes INTEGER`: Reminder minutes before start.  [default: 15]
* `--recur-type [daily|weekly|monthly|yearly]`: Recurrence cadence.
* `--recur-interval INTEGER RANGE`: Every N units.  [default: 1; x>=1]
* `--recur-occurrences INTEGER RANGE`: End after N occurrences.  [x>=1]
* `--recur-end-date TEXT`: ISO-8601 date to end the series.
* `--help`: Show this message and exit.

### `olx calendar update`

Update fields on an existing event.

**Usage**:

```console
$ olx calendar update [OPTIONS] ENTRY_ID
```

**Arguments**:

* `ENTRY_ID`: EntryID of the event.  [required]

**Options**:

* `--subject TEXT`
* `--start TEXT`
* `--end TEXT`
* `--location TEXT`
* `--body TEXT`
* `--help`: Show this message and exit.

### `olx calendar delete`

Delete an event.

**Usage**:

```console
$ olx calendar delete [OPTIONS] ENTRY_ID
```

**Arguments**:

* `ENTRY_ID`: EntryID of the event.  [required]

**Options**:

* `--help`: Show this message and exit.

### `olx calendar respond`

Accept / tentative / decline a meeting.

**Usage**:

```console
$ olx calendar respond [OPTIONS] ENTRY_ID RESPONSE:{accept|tentative|decline}
```

**Arguments**:

* `ENTRY_ID`: EntryID of the meeting.  [required]
* `RESPONSE:{accept|tentative|decline}`: [required]

**Options**:

* `--no-send`: Don't send a response to the organizer.
* `--help`: Show this message and exit.

### `olx calendar freebusy`

Look up free/busy blocks for an address.

**Usage**:

```console
$ olx calendar freebusy [OPTIONS] EMAIL
```

**Arguments**:

* `EMAIL`: SMTP address to look up.  [required]

**Options**:

* `--start TEXT`: ISO-8601 start.  [required]
* `--days INTEGER`: Days to cover from start.  [default: 1]
* `--interval-minutes INTEGER`: Block size in minutes.  [default: 30]
* `--help`: Show this message and exit.

## `olx contacts`

List, search and resolve contacts.

**Usage**:

```console
$ olx contacts [OPTIONS] COMMAND [ARGS]...
```

**Options**:

* `--help`: Show this message and exit.

**Commands**:

* `list`: List contacts across all contact folders.
* `search`: Search contacts (and the org directory).
* `get`: Get full detail for one contact.
* `resolve`: Resolve a name to an SMTP address.

### `olx contacts list`

List contacts across all contact folders.

**Usage**:

```console
$ olx contacts list [OPTIONS]
```

**Options**:

* `--limit INTEGER`: Max contacts.  [default: 50]
* `--offset INTEGER`: Pagination offset.  [default: 0]
* `--help`: Show this message and exit.

### `olx contacts search`

Search contacts (and the org directory).

**Usage**:

```console
$ olx contacts search [OPTIONS] QUERY
```

**Arguments**:

* `QUERY`: Search words.  [required]

**Options**:

* `--limit INTEGER`: Max results.  [default: 25]
* `--no-directory`: Skip the Global Address List.
* `--help`: Show this message and exit.

### `olx contacts get`

Get full detail for one contact.

**Usage**:

```console
$ olx contacts get [OPTIONS] ENTRY_ID
```

**Arguments**:

* `ENTRY_ID`: EntryID of the contact.  [required]

**Options**:

* `--help`: Show this message and exit.

### `olx contacts resolve`

Resolve a name to an SMTP address.

**Usage**:

```console
$ olx contacts resolve [OPTIONS] NAME
```

**Arguments**:

* `NAME`: Name or partial address to resolve.  [required]

**Options**:

* `--help`: Show this message and exit.

## `olx tasks`

Manage tasks / to-dos.

**Usage**:

```console
$ olx tasks [OPTIONS] COMMAND [ARGS]...
```

**Options**:

* `--help`: Show this message and exit.

**Commands**:

* `list`: List tasks, soonest due first.
* `create`: Create a task.
* `complete`: Mark a task complete.
* `get`: Get full detail for one task.
* `search`: Search tasks by subject or body.

### `olx tasks list`

List tasks, soonest due first.

**Usage**:

```console
$ olx tasks list [OPTIONS]
```

**Options**:

* `--limit INTEGER`: Max tasks.  [default: 50]
* `--include-completed`: Include completed tasks.
* `--help`: Show this message and exit.

### `olx tasks create`

Create a task.

**Usage**:

```console
$ olx tasks create [OPTIONS]
```

**Options**:

* `--subject TEXT`: Task subject.  [required]
* `--due-date TEXT`: ISO-8601 due date.
* `--body TEXT`: Task notes.
* `--importance [low|normal|high]`: [default: normal]
* `--reminder TEXT`: ISO-8601 reminder time.
* `--help`: Show this message and exit.

### `olx tasks complete`

Mark a task complete.

**Usage**:

```console
$ olx tasks complete [OPTIONS] ENTRY_ID
```

**Arguments**:

* `ENTRY_ID`: EntryID of the task.  [required]

**Options**:

* `--help`: Show this message and exit.

### `olx tasks get`

Get full detail for one task.

**Usage**:

```console
$ olx tasks get [OPTIONS] ENTRY_ID
```

**Arguments**:

* `ENTRY_ID`: EntryID of the task.  [required]

**Options**:

* `--help`: Show this message and exit.

### `olx tasks search`

Search tasks by subject or body.

**Usage**:

```console
$ olx tasks search [OPTIONS] QUERY
```

**Arguments**:

* `QUERY`: Search words.  [required]

**Options**:

* `--limit INTEGER`: Max results.  [default: 25]
* `--include-completed`: Include completed tasks.
* `--help`: Show this message and exit.

## `olx categories`

List categories, set them on items.

**Usage**:

```console
$ olx categories [OPTIONS] COMMAND [ARGS]...
```

**Options**:

* `--help`: Show this message and exit.

**Commands**:

* `list`: List all color categories.
* `set`: Set categories on an item.

### `olx categories list`

List all color categories.

**Usage**:

```console
$ olx categories list [OPTIONS]
```

**Options**:

* `--help`: Show this message and exit.

### `olx categories set`

Set categories on an item.

**Usage**:

```console
$ olx categories set [OPTIONS] ENTRY_ID CATEGORY_NAMES
```

**Arguments**:

* `ENTRY_ID`: EntryID of the item.  [required]
* `CATEGORY_NAMES`: Comma-separated category names.  [required]

**Options**:

* `--help`: Show this message and exit.

## `olx rules`

List and toggle mail rules.

**Usage**:

```console
$ olx rules [OPTIONS] COMMAND [ARGS]...
```

**Options**:

* `--help`: Show this message and exit.

**Commands**:

* `list`: List mail rules and their on/off state.
* `toggle`: Enable or disable a mail rule by name.

### `olx rules list`

List mail rules and their on/off state.

**Usage**:

```console
$ olx rules list [OPTIONS]
```

**Options**:

* `--help`: Show this message and exit.

### `olx rules toggle`

Enable or disable a mail rule by name.

**Usage**:

```console
$ olx rules toggle [OPTIONS] RULE_NAME
```

**Arguments**:

* `RULE_NAME`: Exact rule name.  [required]

**Options**:

* `--disable`: Disable the rule (default: enable).
* `--help`: Show this message and exit.

## `olx account`

Account / mailbox info.

**Usage**:

```console
$ olx account [OPTIONS] COMMAND [ARGS]...
```

**Options**:

* `--help`: Show this message and exit.

**Commands**:

* `whoami`: Show the bound mailbox, accounts and local...
* `ooo`: Read, or set, the Out-of-Office...
* `mailboxes`: List every mail store visible in this...
* `open-mailbox`: Open a shared/delegated mailbox (requires...

### `olx account whoami`

Show the bound mailbox, accounts and local time.

**Usage**:

```console
$ olx account whoami [OPTIONS]
```

**Options**:

* `--help`: Show this message and exit.

### `olx account ooo`

Read, or set, the Out-of-Office (auto-reply) state.

**Usage**:

```console
$ olx account ooo [OPTIONS]
```

**Options**:

* `--on`: Turn Out-of-Office on.
* `--off`: Turn Out-of-Office off.
* `--help`: Show this message and exit.

### `olx account mailboxes`

List every mail store visible in this session (default + shared).

**Usage**:

```console
$ olx account mailboxes [OPTIONS]
```

**Options**:

* `--help`: Show this message and exit.

### `olx account open-mailbox`

Open a shared/delegated mailbox (requires prior delegate access).

**Usage**:

```console
$ olx account open-mailbox [OPTIONS] EMAIL
```

**Arguments**:

* `EMAIL`: SMTP address of the shared/delegated mailbox.  [required]

**Options**:

* `--help`: Show this message and exit.
