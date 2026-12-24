# Design notes: why it is built this way

For future maintainers (human or AI). Plain language where possible.

## Goals
1. Let Claude help with a **daily, human-supervised** inbox sort through the Outlook desktop program.
2. Be **unable** to send, delete, or change rules — only read, move, copy, categorize (and, optionally, write
   *unsent* drafts in one review folder; see below).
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
- **Folders are a sandbox, not a free-for-all.** `create_folder` / `move_folder` (opt-in) work only inside the two
  holding folders and what is inside them; the holding folders themselves can never be moved, so settings and the
  user's rules never point at something Claude moved. Policy in `folder_guard.py`, the only Outlook calls
  (`Folders.Add`, `MoveTo`) in `folders.py`; tripwires enforce both. Cross-root moves are allowed; unsent drafts in the
  moved tree need the human's confirmation (`confirm_unsent`). No delete, no rename.
- **Tool results are JSON text** with `error` keys instead of exceptions, so Claude can read and react to them.
- **Select by search, not by ID, for big groups.** `apply_to_matching` lets Claude say "everything from X" without
  handling long message IDs. It always previews first, and the real run must repeat the approved count, so the set
  cannot change between approval and action. It adds no new capability: it uses the same per-message checks.
- **The review folder (`_ToReview`) is a second holding folder, like `_ToDelete`.** Claude may create and edit
  unsent mail there; the human sends or discards. Agreed with the project owner; `SAFETY.md`, `test_safety.py`
  and `CLAUDE.md` were changed together with the code. Choices worth knowing:
  - *One file may write.* Composing mail is allowed in `drafts.py` only, and `drafts.py` has **no rules**: every
    allow/deny decision is in `review_guard.py` (folder, item, recipients, text, HTML). Tripwires enforce both.
  - *Nothing is saved until every check passed*, so a refusal leaves nothing behind. Reply and forward use
    Outlook's own `Reply`/`Forward` (correct quote and threading); the recipient check runs on Outlook's own
    unsaved result before `Save()`.
  - *No Bcc, no attachments, no send, no delete*, a recipient cap, optional domain allow-list, plain-address-only
    input (so a name or list can never expand past the cap).
  - *Off by default* (`OUTLOOK_INBOX_TRIAGE_REVIEW_ENABLED`); when off the tools are not registered at all.
  - *HTML from Claude is rebuilt from an allow-list* by `review_guard.sanitize_html` (stdlib parser; refuses rather
    than strips, so Claude can fix it). No images/styles/forms: remote content is how data leaks out.
  - *Recipients are set as plain address text* (`To`/`CC`), then `Recipients.ResolveAll()`; the addresses Outlook
    resolved are read back and re-checked. (No `Recipient.Type` assignment exists anywhere; that is how a Bcc
    would be made, and a tripwire bans it.)
  - *Untrusted-text notes* (`untrusted` in `list_mail`/`read_mail`/`query_stats` results) are advice to the AI, not enforcement.
  - *Every refusal or failure of every tool is logged* (`REFUSED`/`FAILED` lines in `activity.log`); successful
    drafts write one log line and one `events` row (no `messages` row, no text, no addresses).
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

## Folders: live verification (classic Outlook, Exchange, 2026-12-24)
Tested in a scratch folder (`_TriageTest`, temporarily set as the review folder, so it was a sandbox root):
- **Verified:** `Folders.Add(name, 6)` makes a mail folder at once (also nested); mail moves into it with the normal
  `move_mail`; `MoveTo` carries the folder with its message and subfolder (within a root, and from `_TriageTest` to
  `_ToDelete`); refusals for Inbox, Deleted Items, Archive, a working folder itself, and a bad name; a folder holding
  an unsent draft is refused until `confirm_unsent` (draft seen as unsent).
- **Found live, fixed:** for a moment after `MoveTo` (which returns nothing) Outlook shows the move neither in
  `destination.Folders` nor in the moved folder's own `Parent`, though it has happened (a later call sees it). The
  code now looks, waits up to 5 seconds (0.25 s steps) and looks again, and only then reports a warning. The tests
  cover a late-appearing and a never-appearing move.
- **Verified:** a folder's EntryID does **not** change when it moves (the id after the move equals the id from
  creation). The tools still re-read it, and the fake changes it on purpose, so nothing depends on this.
- **Found live, by design:** a bare folder name that exists twice (here an empty `Deleted Items\_TriageTest` next to the
  real one) makes the working-folder lookup refuse with `FOLDER_AMBIGUOUS`, so folder tools stop until the duplicate is
  removed by hand. Fail-safe, but worth knowing when choosing folder names.
- **Not yet verified:** the `confirm_unsent=true` path and the size limits on real Outlook (unit-tested only); cached-mode counts; shared mailboxes;
  `Item.Sent` on every kind of received item.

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

## Review folder: live verification (classic Outlook, Exchange, 2026-12-23)
The feature ships **switched off** (`review_enabled` defaults to `false` in `config.py`). Checked live in `_TriageTest`
and `_ToReview`, using only the owner's own address and colleagues' addresses on items that were never sent.

**Verified, and what it changed**
- A new message saved with `Items.Add` + `Save()` lands in **Drafts**, not in the folder it was added to. `create` now
  saves and then moves it into the review folder (as reply/forward do); Drafts stays empty afterwards.
- `Reply()` / `ReplyAll()` / `Forward()` → `Save()` → `Move()` work: quote and threading intact, text above the quote,
  nothing left in Drafts. The unsaved item leaves nothing behind when refused before saving.
- Internal Exchange recipients read back as real SMTP addresses (for example `colleague@yourcompany.com`). `Sent` is false for drafts and
  true for received mail (a received copy in the review folder is refused for edit). No security pop-ups appeared.
- Assigning `To` replaces only To and `CC` only Cc; an edit that changes only one leaves the other alone.
- **A refused edit used to leave the unsaved change in Outlook's memory** (a read-back showed it, though a restart showed
  it had never been stored). Fixed: limits are judged on the requested addresses before anything is assigned, and any
  failure discards with `Close(olDiscard)` (the only `Close` the tripwires allow).
- **Outlook accepts any well-formed SMTP address**, even a nonexistent one, so `ResolveAll` does not catch typos. The
  recipient cap and the domain list are the real limits; `docs/REVIEW-FOLDER.md` says so.
- Refusals confirmed: forward with an attachment, 11 recipients (create and edit), display-name recipient, edit of a
  message outside the review folder, edit of received mail in the review folder, `replace` on a reply, `<img>`, an
  entity-obfuscated `javascript:` link.
- HTML (headings, lists, table, `mailto`/`https` links) renders; the result's `links` list reports every link.
- A forward of a message with an attachment is refused by default; with `OUTLOOK_INBOX_TRIAGE_REVIEW_ALLOW_FORWARD_ATTACHMENTS=true`
  the draft carries the attachment and the result's `attachments` list matches it (name and size checked).
- Bcc and Rich Text items are refused for edit. A review folder configured as Drafts, Inbox or Sent Items is refused
  and nothing is created in them.
- New messages follow the compose default (checked with screenshots): with **Plain Text** a `text` body is a plain item
  (literal `<b>` and `&` kept) and an `html` body switches the empty new item to HTML; with **Rich Text** a `text` body
  comes out as an editable HTML item.
- Audit: one `activity.log` line and one `events` row per success; a `REFUSED`/`FAILED` line for each refusal; no body
  text or recipient addresses in either.

- Reply-all with `ALLOWED_DOMAINS` excluding the thread's participants: refused with "Nothing was saved"; Drafts and
  `_ToReview` stayed empty.
- Discard after assignment (throwaway COM script, no Save): after setting To, CC and Subject in memory,
  `Close(olDiscard)` followed by a fresh `GetItemFromID` returned the original item. Caveat: while the caller still
  holds a reference to the first item object, Outlook hands back that same object with the changes still in it. The
  stored item is never affected, so this matters only to a caller that re-reads in the same process.

**Still to check live**
1. Sending account on a **shared mailbox** (`from_account` is always empty on a personal mailbox).
2. `Folder.DefaultItemType` on shared mailboxes.
3. A reply-all that exceeds the cap on Outlook's own result with the domain list empty (the early check normally
   catches it first; the refusal path itself is covered above).
