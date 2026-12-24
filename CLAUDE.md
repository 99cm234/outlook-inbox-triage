# Guide for Claude (and other AI assistants) working on this project

## What this project is
`outlook-inbox-triage` is an MCP server that lets Claude help a person sort their Outlook email.
It talks to **classic Outlook on Windows** through COM (via `pywin32`). It is deliberately limited:

- ALLOWED: read mail, move mail, copy mail, change categories, keep local statistics.
- ALLOWED, only when `OUTLOOK_INBOX_TRIAGE_REVIEW_ENABLED` is true (off by default): create and edit **unsent**
  messages (new, reply, forward) in the review folder (default `_ToReview`), and nowhere else. The human reads
  each item and sends or deletes it by hand. See `docs/REVIEW-FOLDER.md`.
- ALLOWED, only when `OUTLOOK_INBOX_TRIAGE_FOLDERS_ENABLED` is true (off by default): **create and move folders**, only
  inside the delete folder and the review folder (and folders within them), within size/depth limits; unsent drafts in
  a moved tree need the human's confirmation. See `docs/FOLDERS.md`.
- NEVER ALLOWED: send, delete, change rules, edit received mail or anything outside the review folder, use Bcc,
  add or change attachments (the opt-in `..._ALLOW_FORWARD_ATTACHMENTS` only lets Outlook's own forward carry the original's), delete or rename folders, create/move a folder outside the two working folders, save attachments. No code path for these may exist.
- Mail may not be moved or copied into Deleted Items, Junk, Outbox, Drafts (or inside them).
  "To delete" mail goes to a holding folder (default `_ToDelete`) which the human empties.

If a request would need a forbidden capability, say so and stop; do not add it. Changing the list above
needs the project owner's explicit agreement, plus updated `docs/SAFETY.md` and `tests/test_safety.py`.

## Current status
- Code, tests and docs are complete and have been exercised on a real classic Outlook (one mailbox).
  The automated tests use `tests/fakes.py`; they cannot prove Outlook behaviour, so check `docs/DESIGN.md`
  ("Verified on a real Outlook" and "Not yet verified") before claiming something works on real Outlook.
- The review folder feature (`drafts.py`, `review_guard.py`, the four `review_*` tools) was verified live on one classic
  Outlook / Exchange mailbox (see `docs/DESIGN.md`, "Review folder: live verification"). It still ships switched off.
  Not verified: shared mailboxes (sender account, `DefaultItemType`). Live testing found two things fakes cannot show:
  a saved new message lands in Drafts (so create moves it), and a refused edit leaves unsaved changes in Outlook's
  memory (so failures call `Close(olDiscard)`). Keep the fakes behaving like that.
- Do not connect to Outlook, or register the server, unless the user asks.

## Map
| File | Job |
|---|---|
| `src/outlook_inbox_triage/guard.py` | "Is this allowed" decisions for move/copy/categories/mailboxes. Keep it short and readable. |
| `src/outlook_inbox_triage/review_guard.py` | "Is this allowed" decisions for the review folder: folder, item, recipients, text, HTML sanitizer. |
| `src/outlook_inbox_triage/outlook.py` | Outlook's object model for **reading/finding**: mailboxes/folders/items, search filters, summaries. |
| `src/outlook_inbox_triage/drafts.py` | The ONLY file that creates or edits message content, only inside the review folder. **No policy in it**: it asks `review_guard`. |
| `src/outlook_inbox_triage/folder_guard.py` | "Is this allowed" decisions for folder create/move: the sandbox (delete + review folders), names, limits, unsent check. |
| `src/outlook_inbox_triage/folders.py` | The ONLY file that calls `Folders.Add` / `MoveTo`. **No policy in it**: it asks `folder_guard`. |
| `src/outlook_inbox_triage/actions.py` | move / copy / set categories. Calls `guard` before touching anything. |
| `src/outlook_inbox_triage/stats.py` | SQLite statistics, read-only query, CSV export/import. No Outlook code. |
| `src/outlook_inbox_triage/comworker.py` | Runs all Outlook calls on one thread. |
| `src/outlook_inbox_triage/server.py` | MCP tool definitions. Thin: validates, calls the layers above, returns JSON text. Review tools are attached only by `register_review_tools`, and only if enabled. |
| `tests/fakes.py` | Pretend Outlook used by all tests. |
| `.claude/skills/` | The user-facing skills (`inbox-triage`, `mail-stats`, `draft-for-review`). |

## Rules for changing the code
1. **Every tool takes an explicit `mailbox`.** Never fall back to a default mailbox for mail operations.
2. **Check the destination before changing anything** (e.g. copy must not leave a stray duplicate on refusal).
3. **Identity, not names**, for safety checks (compare folder EntryIDs, not the word "Deleted Items").
4. **Errors are sentences for humans**: say what happened and what to do next. Raise `TriageError`.
   Refusals start with `REFUSED:`; every refusal/failure is logged by `server._log_failure` (never message text).
5. Do not store message bodies or attachments in the database.
6. Keep language in docs and messages plain. Define Outlook jargon the first time.
7. Run the tests before and after: `.venv\Scripts\python.exe -m pytest -q`
8. Adding a tool: add it to `EXPECTED_TOOLS` in `tests/test_server.py`, document it in `docs/TOOLS.md`,
   and make sure `tests/test_safety.py` still passes without loosening it. Pass `tool=`/`mailbox=`/`context=` to `_run`
   so its refusals are logged.
9. Only `drafts.py` may write message content (subject, body, recipients, reply/forward/new item), and HTML only via
   `review_guard.sanitize_html` / `escape_text`. Allow/deny decisions live in `guard.py` and `review_guard.py`,
   never in `drafts.py`, `server.py` or `actions.py`. Only `folders.py` may create or move folders. Never add Bcc, attachments, `Send`, `Delete`, `Display`, folder delete or rename.

## Gotchas worth knowing
- An item's `EntryID` **changes when it moves**. Always use the `new_entry_id` a move returns.
  The stable name for a message is its Internet Message-ID (`message_key`).
- Outlook search text uses one syntax ("DASL", `@SQL=` with `urn:schemas:httpmail:...` names). Mixing in the
  older `[ReceivedTime]` bracket syntax silently fails.
- The MCP library renamed `FastMCP` to `MCPServer` in v2; `server.py` supports both.
- Outlook quirks found on a real machine (details in `docs/DESIGN.md`): search dates need a space, not `T`, and
  are compared in UTC; pywin32 returns Outlook's local clock time labelled as UTC; internal (Exchange) senders
  need the SMTP property in sender searches.
- Real Outlook takes about 1-2 seconds per move or copy; `apply_plan` / `apply_to_matching` scale their timeout.
- Tests clear every `OUTLOOK_INBOX_TRIAGE_*` variable (`tests/conftest.py`) and a fake-Outlook spy fails any test
  where `Send`/`Delete`/`Remove`/`Display` is called. The review and folder tools are not on the module-level server in tests;
  use `server.register_review_tools(fresh_server, server.app)` / `server.register_folder_tools(...)`.
- After changing server code, the user must reconnect the MCP server (`/mcp`) before live tests use it.
- Windows + Git Bash: use `.venv/Scripts/python.exe`.
