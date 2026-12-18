# Guide for Claude (and other AI assistants) working on this project

## What this project is
`outlook-inbox-triage` is an MCP server that lets Claude help a person sort their Outlook email.
It talks to **classic Outlook on Windows** through COM (via `pywin32`). It is deliberately limited:

- ALLOWED: read mail, move mail, copy mail, change categories, keep local statistics.
- NEVER ALLOWED: send, reply, forward, create drafts, delete, change rules, edit message contents,
  create/delete folders, save attachments. No code path for these may exist.
- Mail may not be moved or copied into Deleted Items, Junk, Outbox, Drafts (or inside them).
  "To delete" mail goes to a holding folder (default `_ToDelete`) which the human empties.

If a request would need a forbidden capability, say so and stop; do not add it. Changing the list above
needs the project owner's explicit agreement, plus updated `docs/SAFETY.md` and `tests/test_safety.py`.

## Current status
- Code, tests and docs are complete and have been exercised on a real classic Outlook (one mailbox).
  The automated tests use `tests/fakes.py`; they cannot prove Outlook behaviour, so check `docs/DESIGN.md`
  ("Verified on a real Outlook" and "Not yet verified") before claiming something works on real Outlook.
- Do not connect to Outlook, or register the server, unless the user asks.

## Map
| File | Job |
|---|---|
| `src/outlook_inbox_triage/guard.py` | All "is this allowed" decisions. Keep it short and readable. |
| `src/outlook_inbox_triage/outlook.py` | The ONLY place that knows Outlook's object model: finding mailboxes/folders/items, search filters, summaries. |
| `src/outlook_inbox_triage/actions.py` | move / copy / set categories. Calls `guard` before touching anything. |
| `src/outlook_inbox_triage/stats.py` | SQLite statistics, read-only query, CSV export/import. No Outlook code. |
| `src/outlook_inbox_triage/comworker.py` | Runs all Outlook calls on one thread. |
| `src/outlook_inbox_triage/server.py` | MCP tool definitions. Thin: validates, calls the layers above, returns JSON text. |
| `tests/fakes.py` | Pretend Outlook used by all tests. |
| `.claude/skills/` | The user-facing skills (`inbox-triage`, `mail-stats`). |

## Rules for changing the code
1. **Every tool takes an explicit `mailbox`.** Never fall back to a default mailbox for mail operations.
2. **Check the destination before changing anything** (e.g. copy must not leave a stray duplicate on refusal).
3. **Identity, not names**, for safety checks (compare folder EntryIDs, not the word "Deleted Items").
4. **Errors are sentences for humans**: say what happened and what to do next. Raise `TriageError`.
5. Do not store message bodies or attachments in the database.
6. Keep language in docs and messages plain. Define Outlook jargon the first time.
7. Run the tests before and after: `.venv\Scripts\python.exe -m pytest -q`
8. Adding a tool: add it to `EXPECTED_TOOLS` in `tests/test_server.py`, document it in `docs/TOOLS.md`,
   and make sure `tests/test_safety.py` still passes without loosening it.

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
- After changing server code, the user must reconnect the MCP server (`/mcp`) before live tests use it.
- Windows + Git Bash: use `.venv/Scripts/python.exe`.
