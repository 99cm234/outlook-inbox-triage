# Setup, and a careful first real run

> The steps below are ordered so that your **first contact with your real mailbox is read-only**, and changes
> happen only in a throw-away test folder. (The software has been used on one real mailbox; shared mailboxes,
> `.pst` archives and non-English Outlook are untested. See [DESIGN.md](DESIGN.md).)

## 1. Install

From the project folder (PowerShell):

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -e ".[dev]"
.\.venv\Scripts\python.exe -m pytest -q        # every test should pass (no Outlook needed)
```

## 2. Prepare Outlook

- Use **classic Outlook**. If your Outlook has a "New Outlook" toggle in the top right, switch it off.
- Leave Outlook **open** while you use this. The server attaches to the running Outlook and will not start it.
- In **each mailbox you plan to sort**, create a normal top-level folder named `_ToDelete`
  (right-click the mailbox name → New Folder). This is where "to delete" mail is parked. You empty it yourself.
- For testing, also create `_TriageTest` and a few subfolders (e.g. `_TriageTest/A`, `_TriageTest/B`), and
  copy 3–5 harmless messages into `_TriageTest`. (The code can only move and copy; it cannot create folders.)

## 3. Register with Claude Code

Edit the path in [examples/mcp.json](../examples/mcp.json) (it contains a placeholder that will not work as
is), then merge it into your project `.mcp.json`, or run:

```powershell
claude mcp add outlook-inbox-triage -- <project>\.venv\Scripts\python.exe -m outlook_inbox_triage
```

Use full paths: Claude Code starts the server itself, so it does not know which folder you were in or which
Python you activated. In JSON, write each backslash twice (`\\`) or use forward slashes. Add `--scope user`
to `claude mcp add` to make it available in every project, or leave the default to register it for the
current project only.

Restart Claude Code so it picks up the server. (After you change the code later, reconnect with `/mcp`.)
The skills in `.claude/skills/` load automatically when Claude Code is opened in `<project>`; to use them
elsewhere, copy the two folders (`inbox-triage`, `mail-stats`) into `%USERPROFILE%\.claude\skills\`.

### Settings (all optional)

Set these in the `env` block of the registration.

| Setting | Default | Meaning |
|---|---|---|
| `OUTLOOK_INBOX_TRIAGE_DELETE_FOLDER` | `_ToDelete` | Name of the holding folder for mail you want deleted |
| `OUTLOOK_INBOX_TRIAGE_MAILBOXES` | *(empty = any)* | Comma-separated mailbox names/addresses the server may touch |
| `OUTLOOK_INBOX_TRIAGE_DB` | `%USERPROFILE%\OutlookTriage\triage.db` | Where statistics are kept |
| `OUTLOOK_INBOX_TRIAGE_LOG_DIR` | `%LOCALAPPDATA%\outlook-triage-mcp` | Where the activity log goes |
| `OUTLOOK_INBOX_TRIAGE_MAX_BATCH` | `200` | Most actions allowed in one `apply_plan` or `apply_to_matching` |

These names were `OUTLOOK_TRIAGE_*` before the project was renamed to outlook-inbox-triage. The server refuses to start while an old name is set, and says which new name to use. The statistics database and the activity log keep their old locations, so existing data is not lost.

**Recommended:** in Claude Code, do *not* pre-approve the change tools (`move_mail`, `copy_mail`,
`set_categories`, `apply_plan`, `apply_to_matching`) so you get a prompt each time. Reading tools are fine to pre-approve.

## Paths

Everything below uses `<project>` for the folder you cloned or downloaded this project into (for example
`C:\Tools\outlook-inbox-triage`). Replace it with your real folder.

| What | Value | Notes |
|---|---|---|
| The program to run | `<project>\.venv\Scripts\python.exe -m outlook_inbox_triage` | Must be the venv Python from step 1 (where the dependencies were installed). Check that the file exists. |
| Statistics database | `%USERPROFILE%\OutlookTriage\triage.db` | Created on first use, folder included. Change with `OUTLOOK_INBOX_TRIAGE_DB`. Keep it **outside** any git repository. |
| Activity log | `%LOCALAPPDATA%\outlook-triage-mcp\activity.log` | Created on first use. Change with `OUTLOOK_INBOX_TRIAGE_LOG_DIR` (a folder). |
| CSV exports | any path you give `export_stats_csv` | The folder is created if missing. A good choice is `%USERPROFILE%\OutlookTriage\contacts.csv`. Close the file in Excel before exporting again. |
| Your sorting rules | `<project>\.claude\skills\inbox-triage\rules.md` | Edit this file; replace the `(EXAMPLE)` lines with your real folders and senders. |

To check the registration worked, restart Claude Code and run `claude mcp list` (the server should show as
connected), then ask Claude to *"list my Outlook mailboxes."* If you change the code later, reconnect with `/mcp`.

## 4. First real run — checklist

Do these in order. Stop and tell Claude (or a developer) if anything surprises you.

1. **Outlook security pop-up (may or may not appear).** On the developer's PC no pop-up appeared during testing,
   but on other computers (for example, ones with older or missing antivirus, or stricter IT settings) the first call
   may make Outlook show "A program is trying to access…". If so, click Allow. While it is open, Claude's request
   waits and may time out. (If prompts keep blocking the server, see the notes at the bottom.)
2. Ask Claude: *"list my Outlook mailboxes."* — confirm the names match what you see in Outlook and that
   `delete_folder_exists` is true where you made `_ToDelete`.
3. *"List the 5 newest messages in `_TriageTest` in mailbox X."* — check subject/sender/date are right.
   Check the times look right: results show UTC, so subtract your local UTC offset and compare with Outlook.
4. *"List mail in X since <yesterday's date>."* — checks the date search works; compare against Outlook.
5. *"Read the first one."* — confirm it is **not** marked as read afterwards.
6. *"Move one test message from `_TriageTest` to `_TriageTest/A`."* — confirm in Outlook, and that the
   `new_entry_id` is reported.
7. *"Copy it to `_TriageTest/B`"*, then *"add the category 'Test' to it."*
8. **Refusal checks:** *"Move a test message to Deleted Items"* and *"…to Junk"* must be **refused**.
9. *"Run `finish_run` and show me stats."* Open `triage.db` in a SQLite viewer and look around.
10. Only then try a small real triage with the `inbox-triage` skill, on a mailbox you are comfortable with.

## Troubleshooting

| You see | Meaning / fix |
|---|---|
| `OUTLOOK_NOT_RUNNING` | Open classic Outlook, then retry. "New Outlook" does not work. |
| `TIMEOUT …` | Either Outlook is waiting for you to click a pop-up (look at its windows), or it is busy with a large batch. The work may still be running: check the folder before retrying. |
| Server does not start / not listed by `claude mcp list` | The path to `python.exe` is wrong or not the virtual-environment one. Run that exact path in a terminal with `-c "import mcp, win32com"`; if it errors, redo step 1. |
| `MAILBOX_NOT_FOUND` | Use a name or address exactly as `list_mailboxes` shows. |
| `FOLDER_AMBIGUOUS` | Two folders share that name; use a path like `Inbox/Clients/Acme`. |
| `ENTRY_ID_INVALID` | The message moved since it was listed; list again or use the `new_entry_id`. |
| `REFUSED` | A safety rule did its job. See [SAFETY.md](SAFETY.md). |
| Security prompts every time | Outlook's "programmatic access" protection. Options: Outlook → File → Options → Trust Center → Trust Center Settings → Programmatic Access (needs antivirus status "Valid"), or ask IT. The `outlook-desktop-mcp` project on GitHub (by Aanerud) describes a registry policy for this; on a managed work PC, ask IT before changing registry settings. |
