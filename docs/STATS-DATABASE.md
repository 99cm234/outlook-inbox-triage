# The statistics database

One file, by default `%USERPROFILE%\OutlookTriage\triage.db` (change with `OUTLOOK_INBOX_TRIAGE_DB`; see "Paths" in [SETUP.md](SETUP.md)).
It is a standard SQLite file: open it with any SQLite viewer (e.g. "DB Browser for SQLite"), or let Claude ask
it questions with the `query_stats` tool. It contains facts *about* mail. **Never message text or attachments.**
Keep it out of any git repository (it holds subjects and addresses); `.gitignore` already excludes `*.db`.

## The tables

### `contacts` — one row per sender address
| Column | Filled by | Meaning |
|---|---|---|
| `sender_smtp` | auto | the sender's email address, lower-case (the key) |
| `display_name` | auto | name as shown on their latest message |
| `first_seen`, `last_seen`, `message_count` | auto | recomputed from `messages` |
| `notes`, `priority`, `relationship`, `tags` | **you** | free text. Automatic updates never overwrite these. |

### `threads` — one row per conversation
`conversation_id` (key), `subject`, `first_seen`, `last_seen`, `message_count` are automatic.
`notes`, `status`, `owner` are yours.

### `messages` — one row per email seen (its latest known state)
`mailbox`, `message_key` (the email's Internet Message-ID — it survives moves), `entry_id` (current Outlook ID),
`conversation_id`, `received_at` (UTC), `sender_name`, `sender_smtp`, `subject`, `folder` (where it is now),
`categories`, `has_attachments`, `size_bytes`, `first_logged_at`, `last_logged_at`, `last_run_id`.

### `events` — history of everything Claude did
`at`, `run_id`, `mailbox`, `message_key`, `action` (`move` / `copy` / `categorize`), `from_folder`, `to_folder`,
`detail`. Append-only. This is your undo list. `run_id` is empty for changes made outside a triage run.

### `runs` — one row per triage session
`run_id`, `mailbox`, `started_at`, `finished_at`, `since`, `note`.

## Adding your own notes

- Just tell Claude: *"note that billing@vendor.com is my accountant, priority high."* (`set_contact_info`)
- Or use a spreadsheet: ask Claude to `export_stats_csv` the `contacts` table, edit the **notes / priority /
  relationship / tags** columns in Excel, save as CSV, then ask Claude to `import_stats_csv`. Edits to other
  columns are ignored on import. (Close the file in Excel before importing or exporting again.)

## Example questions (for you or for skills)

```sql
-- Who emails me most?
SELECT sender_smtp, display_name, message_count, priority FROM contacts ORDER BY message_count DESC LIMIT 20;

-- What did the last triage run do?
SELECT action, COUNT(*) FROM events WHERE run_id = (SELECT MAX(run_id) FROM runs) GROUP BY action;

-- Conversations I'm waiting on
SELECT conversation_id, subject, notes FROM threads WHERE status LIKE 'waiting%';
```

## Notes for developers / LLMs

- Schema is `SCHEMA` in `src/outlook_inbox_triage/stats.py`; `PRAGMA user_version` holds the schema version (1).
- Machine columns are recomputed from `messages` in `_refresh_aggregates`; manual columns are listed in `MANUAL_COLUMNS`.
- `query_stats` opens the file read-only **and** installs a SQLite authorizer that denies everything but reads.
- Dates are ISO-8601 text in UTC, so plain string comparison and `date()` work.
