# Command reference

Full option listing for every `outlook` group and command, generated
from the argparse definitions in `outlook_cli.cli`.

Command-line control of classic Microsoft Outlook (Windows, via COM).

<a id="outlook"></a>
```default
usage: outlook [-h] [--markdown | --json] <group> ...
```

## Positional Arguments

`<group>`
: Possible choices: mail, folders, calendar, contacts, tasks, categories, rules, account

## Named Arguments

`--markdown`
: Render output as human-readable markdown (default is JSON).
  <br/>
  Default: `False`

`--json`
: Force JSON output (the default).
  <br/>
  Default: `False`

## Sub-commands

### mail

Read, search and send mail.

```default
outlook mail [-h] <command> ...
```

#### Positional Arguments

`<command>`
: Possible choices: list, search, get, headers, send, reply, forward, move, delete, mark, attachments, drafts

#### Sub-commands

##### list

List mail in a folder, newest first.

```default
outlook mail list [-h] [--folder FOLDER] [--limit LIMIT] [--offset OFFSET] [--unread-only]
                  [--since SINCE] [--until UNTIL] [--from-address FROM_ADDRESS]
```

###### Named Arguments

`--folder`
: Folder name or path (default: inbox).
  <br/>
  Default: `'inbox'`

`--limit`
: Max items (1-100).
  <br/>
  Default: `25`

`--offset`
: Pagination offset.
  <br/>
  Default: `0`

`--unread-only`
: Only unread items.
  <br/>
  Default: `False`

`--since`
: ISO-8601 lower bound on received time.

`--until`
: ISO-8601 upper bound on received time.

`--from-address`
: Substring match on sender email.

##### search

Search a mail folder by subject, body or sender.

```default
outlook mail search [-h] [--folder FOLDER] [--scope {subject_body,subject,from,dasl}]
                    [--limit LIMIT]
                    query
```

###### Positional Arguments

`query`
: Search keywords or a raw DASL filter.

###### Named Arguments

`--folder`
: Folder to search (default: inbox).
  <br/>
  Default: `'inbox'`

`--scope`
: Possible choices: subject_body, subject, from, dasl
  <br/>
  Where to look (default: subject_body).
  <br/>
  Default: `'subject_body'`

`--limit`
: Max items (1-100).
  <br/>
  Default: `25`

##### get

Fetch body, metadata and attachment list for one mail.

```default
outlook mail get [-h] [--no-body] [--html] [--max-body-chars MAX_BODY_CHARS] entry_id
```

###### Positional Arguments

`entry_id`
: EntryID of the mail item.

###### Named Arguments

`--no-body`
: Omit the plain-text body.
  <br/>
  Default: `False`

`--html`
: Also include the raw HTML body.
  <br/>
  Default: `False`

`--max-body-chars`
: Truncate body beyond N chars (0 = no limit).
  <br/>
  Default: `10000`

##### headers

List header names, or fetch selected header values.

```default
outlook mail headers [-h] [--header HEADER] entry_id
```

###### Positional Arguments

`entry_id`
: EntryID of the mail item.

###### Named Arguments

`--header`
: Header name to return (repeatable). Omit to list all names.
  <br/>
  Default: `[]`

##### send

Compose and send a new mail (or save to Drafts).

```default
outlook mail send [-h] --to TO [TO ...] [--subject SUBJECT] [--body BODY] [--cc [CC ...]]
                  [--bcc [BCC ...]] [--html] [--attach [ATTACH ...]]
                  [--importance {low,normal,high}] [--save-only]
```

###### Named Arguments

`--to`
: Recipient address(es).

`--subject`
: Subject line.
  <br/>
  Default: `''`

`--body`
: Message body.
  <br/>
  Default: `''`

`--cc`
: CC recipient(s).

`--bcc`
: BCC recipient(s).

`--html`
: Treat body as HTML.
  <br/>
  Default: `False`

`--attach`
: Absolute path(s) to local file(s).

`--importance`
: Possible choices: low, normal, high
  <br/>
  Default: `'normal'`

`--save-only`
: Save to Drafts instead of sending.
  <br/>
  Default: `False`

##### reply

Reply (or reply-all) to an existing mail.

```default
outlook mail reply [-h] --body BODY [--reply-all] [--html] [--attach [ATTACH ...]] [--save-only]
                   entry_id
```

###### Positional Arguments

`entry_id`
: EntryID of the mail to reply to.

###### Named Arguments

`--body`
: Reply body (quoted original appended).

`--reply-all`
: Reply to all recipients.
  <br/>
  Default: `False`

`--html`
: Treat body as HTML.
  <br/>
  Default: `False`

`--attach`
: Absolute path(s) to file(s).

`--save-only`
: Save to Drafts instead of sending.
  <br/>
  Default: `False`

##### forward

Forward an existing mail with an optional note.

```default
outlook mail forward [-h] --to TO [TO ...] [--body BODY] [--cc [CC ...]] [--html] [--save-only]
                     entry_id
```

###### Positional Arguments

`entry_id`
: EntryID of the mail to forward.

###### Named Arguments

`--to`
: Forward recipient(s).

`--body`
: Optional note above the forwarded mail.
  <br/>
  Default: `''`

`--cc`
: CC recipient(s).

`--html`
: Treat body as HTML.
  <br/>
  Default: `False`

`--save-only`
: Save to Drafts instead of sending.
  <br/>
  Default: `False`

##### move

Move a mail to another folder.

```default
outlook mail move [-h] entry_id target_folder
```

###### Positional Arguments

`entry_id`
: EntryID of the mail to move.

`target_folder`
: Destination folder.

##### delete

Delete a mail (moved to Deleted Items).

```default
outlook mail delete [-h] entry_id
```

###### Positional Arguments

`entry_id`
: EntryID of the mail to delete.

##### mark

Toggle read state and/or follow-up flag.

```default
outlook mail mark [-h] [--read] [--unread] [--flag] [--unflag] entry_id
```

###### Positional Arguments

`entry_id`
: EntryID of the mail.

###### Named Arguments

`--read`
: Mark as read.
  <br/>
  Default: `False`

`--unread`
: Mark as unread.
  <br/>
  Default: `False`

`--flag`
: Flag for follow-up.
  <br/>
  Default: `False`

`--unflag`
: Clear the follow-up flag.
  <br/>
  Default: `False`

##### attachments

List or save mail attachments.

```default
outlook mail attachments [-h] <subcommand> ...
```

###### Positional Arguments

`<subcommand>`
: Possible choices: list, save

###### Sub-commands

####### list

List attachments on a mail.

```default
outlook mail attachments list [-h] entry_id
```

######## Positional Arguments

`entry_id`
: EntryID of the mail.

####### save

Save mail attachments to a directory.

```default
outlook mail attachments save [-h] [--index INDEX] entry_id output_dir
```

######## Positional Arguments

`entry_id`
: EntryID of the mail.

`output_dir`
: Absolute directory under your user profile.

######## Named Arguments

`--index`
: 1-indexed attachment. Omit to save all.

##### drafts

Edit or send saved drafts.

```default
outlook mail drafts [-h] <subcommand> ...
```

###### Positional Arguments

`<subcommand>`
: Possible choices: edit, send

###### Sub-commands

####### edit

Update fields on a saved draft (only the flags you pass change).

```default
outlook mail drafts edit [-h] [--to TO [TO ...]] [--subject SUBJECT] [--body BODY] [--cc [CC ...]]
                         [--bcc [BCC ...]] [--html] [--attach [ATTACH ...]]
                         [--importance {low,normal,high}]
                         entry_id
```

######## Positional Arguments

`entry_id`
: EntryID of the draft.

######## Named Arguments

`--to`
: Replace recipient address(es).

`--subject`
: Replace the subject line.

`--body`
: Replace the message body.

`--cc`
: Replace CC recipient(s).

`--bcc`
: Replace BCC recipient(s).

`--html`
: Treat –body as HTML.
  <br/>
  Default: `False`

`--attach`
: Absolute path(s) to add as attachment(s).

`--importance`
: Possible choices: low, normal, high
  <br/>
  Set importance.

####### send

Send a saved draft as-is.

```default
outlook mail drafts send [-h] entry_id
```

######## Positional Arguments

`entry_id`
: EntryID of the draft to send.

### folders

List and create mail folders.

```default
outlook folders [-h] <command> ...
```

#### Positional Arguments

`<command>`
: Possible choices: list, create

#### Sub-commands

##### list

List folders as a tree.

```default
outlook folders list [-h] [--root ROOT] [--max-depth MAX_DEPTH]
```

###### Named Arguments

`--root`
: Start folder (default: whole default store).

`--max-depth`
: Recursion depth.
  <br/>
  Default: `4`

##### create

Create a new subfolder.

```default
outlook folders create [-h] [--parent PARENT] name
```

###### Positional Arguments

`name`
: New folder name.

###### Named Arguments

`--parent`
: Parent folder (default: Inbox).

### calendar

Manage calendar events / meetings.

```default
outlook calendar [-h] <command> ...
```

#### Positional Arguments

`<command>`
: Possible choices: list, get, create, update, delete, respond

#### Sub-commands

##### list

List events in a date range.

```default
outlook calendar list [-h] [--start START] [--end END] [--limit LIMIT] [--no-recurrences]
```

###### Named Arguments

`--start`
: ISO-8601 start (default: now).

`--end`
: ISO-8601 end (default: start + 14 days).

`--limit`
: Max events.
  <br/>
  Default: `50`

`--no-recurrences`
: Don’t expand recurring series.
  <br/>
  Default: `False`

##### get

Get full detail for one event.

```default
outlook calendar get [-h] entry_id
```

###### Positional Arguments

`entry_id`
: EntryID of the event.

##### create

Create an appointment or meeting.

```default
outlook calendar create [-h] --subject SUBJECT --start START --end END [--location LOCATION]
                        [--body BODY] [--attendees [ATTENDEES ...]] [--online]
                        [--reminder-minutes REMINDER_MINUTES]
                        [--recur-type {daily,weekly,monthly,yearly}]
                        [--recur-interval RECUR_INTERVAL] [--recur-occurrences RECUR_OCCURRENCES]
                        [--recur-end-date RECUR_END_DATE]
```

###### Named Arguments

`--subject`
: Event subject.

`--start`
: ISO-8601 start.

`--end`
: ISO-8601 end.

`--location`
: Location.

`--body`
: Event body/notes.

`--attendees`
: Attendee address(es); makes it a meeting.

`--online`
: Mark as an online meeting.
  <br/>
  Default: `False`

`--reminder-minutes`
: Reminder minutes before start.
  <br/>
  Default: `15`

`--recur-type`
: Possible choices: daily, weekly, monthly, yearly
  <br/>
  Recurrence cadence.

`--recur-interval`
: Every N units.
  <br/>
  Default: `1`

`--recur-occurrences`
: End after N occurrences.

`--recur-end-date`
: ISO-8601 date to end the series.

##### update

Update fields on an existing event.

```default
outlook calendar update [-h] [--subject SUBJECT] [--start START] [--end END] [--location LOCATION]
                        [--body BODY]
                        entry_id
```

###### Positional Arguments

`entry_id`
: EntryID of the event.

###### Named Arguments

`--subject`

`--start`

`--end`

`--location`

`--body`

##### delete

Delete an event.

```default
outlook calendar delete [-h] entry_id
```

###### Positional Arguments

`entry_id`
: EntryID of the event.

##### respond

Accept / tentative / decline a meeting.

```default
outlook calendar respond [-h] [--no-send] entry_id {accept,tentative,decline}
```

###### Positional Arguments

`entry_id`
: EntryID of the meeting.

`response`
: Possible choices: accept, tentative, decline

###### Named Arguments

`--no-send`
: Don’t send a response to the organizer.
  <br/>
  Default: `False`

### contacts

List, search and resolve contacts.

```default
outlook contacts [-h] <command> ...
```

#### Positional Arguments

`<command>`
: Possible choices: list, search, get, resolve

#### Sub-commands

##### list

List contacts across all contact folders.

```default
outlook contacts list [-h] [--limit LIMIT] [--offset OFFSET]
```

###### Named Arguments

`--limit`
: Max contacts.
  <br/>
  Default: `50`

`--offset`
: Pagination offset.
  <br/>
  Default: `0`

##### search

Search contacts (and the org directory).

```default
outlook contacts search [-h] [--limit LIMIT] [--no-directory] query
```

###### Positional Arguments

`query`
: Search words.

###### Named Arguments

`--limit`
: Max results.
  <br/>
  Default: `25`

`--no-directory`
: Skip the Global Address List.
  <br/>
  Default: `False`

##### get

Get full detail for one contact.

```default
outlook contacts get [-h] entry_id
```

###### Positional Arguments

`entry_id`
: EntryID of the contact.

##### resolve

Resolve a name to an SMTP address.

```default
outlook contacts resolve [-h] name
```

###### Positional Arguments

`name`
: Name or partial address to resolve.

### tasks

Manage tasks / to-dos.

```default
outlook tasks [-h] <command> ...
```

#### Positional Arguments

`<command>`
: Possible choices: list, create, complete

#### Sub-commands

##### list

List tasks, soonest due first.

```default
outlook tasks list [-h] [--limit LIMIT] [--include-completed]
```

###### Named Arguments

`--limit`
: Max tasks.
  <br/>
  Default: `50`

`--include-completed`
: Include completed tasks.
  <br/>
  Default: `False`

##### create

Create a task.

```default
outlook tasks create [-h] --subject SUBJECT [--due-date DUE_DATE] [--body BODY]
                     [--importance {low,normal,high}] [--reminder REMINDER]
```

###### Named Arguments

`--subject`
: Task subject.

`--due-date`
: ISO-8601 due date.

`--body`
: Task notes.

`--importance`
: Possible choices: low, normal, high
  <br/>
  Default: `'normal'`

`--reminder`
: ISO-8601 reminder time.

##### complete

Mark a task complete.

```default
outlook tasks complete [-h] entry_id
```

###### Positional Arguments

`entry_id`
: EntryID of the task.

### categories

List categories, set them on items.

```default
outlook categories [-h] <command> ...
```

#### Positional Arguments

`<command>`
: Possible choices: list, set

#### Sub-commands

##### list

List all color categories.

```default
outlook categories list [-h]
```

##### set

Set categories on an item.

```default
outlook categories set [-h] entry_id categories
```

###### Positional Arguments

`entry_id`
: EntryID of the item.

`categories`
: Comma-separated category names.

### rules

List and toggle mail rules.

```default
outlook rules [-h] <command> ...
```

#### Positional Arguments

`<command>`
: Possible choices: list, toggle

#### Sub-commands

##### list

List mail rules and their on/off state.

```default
outlook rules list [-h]
```

##### toggle

Enable or disable a mail rule by name.

```default
outlook rules toggle [-h] [--disable] rule_name
```

###### Positional Arguments

`rule_name`
: Exact rule name.

###### Named Arguments

`--disable`
: Disable the rule (default: enable).
  <br/>
  Default: `False`

### account

Account / mailbox info.

```default
outlook account [-h] <command> ...
```

#### Positional Arguments

`<command>`
: Possible choices: whoami, ooo

#### Sub-commands

##### whoami

Show the bound mailbox, accounts and local time.

```default
outlook account whoami [-h]
```

##### ooo

Read the Out-of-Office (auto-reply) state.

```default
outlook account ooo [-h]
```
