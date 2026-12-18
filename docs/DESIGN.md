# Design notes: why it is built this way

For future maintainers (human or AI). Plain language where possible.

## Goals
1. Let Claude help with a **daily, human-supervised** inbox sort through the Outlook desktop program.
2. Be **unable** to send, delete, or change rules — only read, move, copy, categorize.
3. Work with **any mailbox** in the Outlook profile; the user chooses.
4. Keep **statistics** that can be annotated by hand per contact / per conversation, and reused by future skills.

## Why Outlook's desktop automation (COM)?
It uses the Outlook the user is already signed in to. No app registration, no admin approval, no tokens.
Downsides: Windows only, classic Outlook only, Outlook must be running, and Outlook may show security
pop-ups. (If a tenant allows Microsoft Graph, Graph would be a more robust foundation — it is just not
assumed available here.)

## Fork or rewrite? — Rewrite, borrowing ideas
Two existing open-source projects were studied (they are not part of this repository):

| | [`outlook-com-mcp`](https://github.com/Astral0/outlook-com-mcp) (Astral0) | [`outlook-desktop-mcp`](https://github.com/Aanerud/outlook-desktop-mcp) (Aanerud) |
|---|---|---|
| License | MIT | AGPL-3.0 (would force our license) |
| Shape | one 2.3k-line file; sends mail (guarded), rules, calendar, contacts | 29 tools incl. send/calendar/tasks/rules, plus a full macOS version |
| Mailbox choice | by name **or** email address ✔ | partial-name match ✔/✗ |
| Searching | locale-safe "DASL" filters, reports `truncated`/`coverage`, resolves Exchange sender addresses ✔ | older bracket filters with US date format ✗, no truncation info |
| Threading | plain | dedicated Outlook thread ✔ |
| Copy, categories, conversation id, stats | none | categories only |

Decision: rewrite rather than fork. A fork would inherit mostly code that must be deleted (send, rules,
calendar, contacts, macOS). The useful helpers and Outlook pitfalls were re-written here with credit in
`NOTICE.md`; the dedicated-thread idea from the AGPL project was reimplemented from scratch. A small
codebase also makes "nothing dangerous in here" provable by search (`tests/test_safety.py`).

## Key decisions
- **Safety by absence.** No send/delete/rules code at all, plus a destination blocklist, plus tripwire tests.
- **Mailbox is always explicit.** Avoids "it went into the wrong account" mistakes.
- **Bare folder names must be unique**, otherwise the tool lists the candidates and stops, rather than guessing.
- **Message identity = Internet Message-ID** (`message_key`). Outlook's `EntryID` changes on every move, so it can't
  be a long-term key in statistics.
- **SQLite, not CSV**, for statistics: skills can ask questions (`query_stats`) without parsing files; spreadsheet
  editing is kept via `export_stats_csv` / `import_stats_csv`, applying only the hand-entered columns.
- **Hand-entered columns are sacred.** Automatic updates recompute machine columns only.
- **No message bodies stored.** Smaller privacy footprint.
- **Read-only SQL**: connection opened read-only *and* a SQLite authorizer denies everything but reads.
- **One Outlook thread** (`comworker.py`): Outlook automation must be used from the thread that started it.
- **Won't launch Outlook**: attach to a running one only.
- **"Delete" = move to a holding folder** the human empties.
- **Tool results are JSON text** with `error` keys instead of exceptions, so Claude can read and react to them.
- **Select by search, not by ID, for big groups.** `apply_to_matching` lets Claude say "everything from X" without
  handling long message IDs. It always previews first, and the real run must repeat the approved count, so the set
  cannot change between approval and action. It adds no new capability: it uses the same per-message checks.
- **MCP library compatibility**: v2 renamed `FastMCP` → `MCPServer`; `server.py` accepts either.

## Verified on a real Outlook
Checked on classic Outlook on Windows with an Exchange account. The automated tests use fakes and cannot
prove Outlook behaviour, so keep these facts in mind when changing `outlook.py`.

**Search and time**
- **Search dates use a space, not `T`.** Outlook silently drops the whole search if the date text has a `T`
  (`DASL_DATE_FORMAT` in `outlook.py`).
- **Outlook compares search dates in UTC.** `since` / `until` are local time and converted with
  `_as_outlook_utc()`; checked across a daylight-saving change.
- **`ReceivedTime` from pywin32 is the local clock value labelled as UTC.** `to_iso()` reads it as local time and
  converts to real UTC. Results are reported in UTC.
- **Sender search** matches the display name, the `fromemail` field, and the SMTP property
  (`PR_SENDER_SMTP`, 0x5D01001F). Internal Exchange senders have an `/O=...` address in `fromemail`, so only the
  SMTP property finds them by email address; external senders match as before.
- Listing about 1,000 messages takes about 5 seconds; a sender search takes under half a second.

**Moving, copying, labelling**
- Move, copy, categories, `apply_plan` and `apply_to_matching` all work within one mailbox. After a move the old
  `EntryID` fails with `ENTRY_ID_INVALID`; the returned `new_entry_id` works.
- `ConversationID` stays the same across moves and re-scans. Categorising does not change the received time.
- Reading a message does not mark it as read.
- Refusals work: moves into Deleted Items, Junk, Outbox and Drafts are refused, and there is no way to send or delete.
- A move or copy takes about 1-2 seconds, so a batch of 100 takes minutes. `apply_plan` and `apply_to_matching`
  extend their timeout with the batch size (the default is 120 seconds).

**Other**
- `CoInitialize` on the worker thread works with the MCP server's event loop.
- No security pop-ups appeared on the developer's PC. They may appear on other computers (see [SETUP.md](SETUP.md)).

## Not yet verified
These need a setup the project owner did not have. Please confirm, and move each item up to the list above when done.

1. **One refusal per batch:** `apply_to_matching` to a blocked destination should return one refusal, not one
   per message (currently unit-tested only).
2. **`Move` / `Copy` return values across mailboxes**, for shared mailboxes, and for `.pst` archives
   (`target_mailbox` is implemented and unit-tested only).
3. **Non-English Outlook.** `guard.check_target_folder` compares folder identity, not names, so refusals should
   work in any language, but this was only seen in English. Folder lookups by the names `inbox`, `sent` and
   `_ToDelete` have the same gap.
4. **`GetDefaultFolder` on shared mailboxes** (Junk or Outbox may be missing, in which case the check skips them),
   and that the `Parent` of a top-level folder is the store object, which the guard relies on to stop walking up.
5. **Cached mode**: shared mailboxes that are not cached locally may be slow.
6. **Allowed-mailbox list** (`OUTLOOK_INBOX_TRIAGE_MAILBOXES`) is only covered by the automated tests, not on a real setup.

## Ideas not built (on purpose, for now)
- Mark read/unread, flags (non-destructive; easy to add — update safety tests/docs first).
- Creating folders (a new capability; ask first).
- Attachment names are shown; saving attachments is not supported.
- Learning sort rules from the `events` history (the data is there for a future skill).
- Calendar/contacts: out of scope.
