# Setup, and a careful first real run

> The steps below are ordered so that your **first contact with your real mailbox is read-only**, and changes
> happen only in a throw-away test folder. (The software has been used on one real mailbox; shared mailboxes,
> `.pst` archives and non-English Outlook are untested. See [DESIGN.md](DESIGN.md).)

> Once it works, read the [User guide](USER-GUIDE.md): how a triage session goes, and what is saved automatically
> versus only when you ask.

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
- **Optional:** to let Claude write unsent drafts for you to review and send, also create a folder named
  `_ToReview` in each mailbox where you want that, and switch the feature on (see
  [REVIEW-FOLDER.md](REVIEW-FOLDER.md)). It is off until you do both.
- For testing, also create `_TriageTest` and a few subfolders (e.g. `_TriageTest/A`, `_TriageTest/B`), and
  copy 3–5 harmless messages into `_TriageTest`. (The code can only move and copy; it cannot create folders.)

## 3. Tell Claude Code how to start the server

Claude Code starts the server by itself, using a settings file called `.mcp.json` in the project folder
(the top folder, next to `README.md`). You create that file once. It has no list of mailboxes in it.

### 3a. Create `.mcp.json`

1. Copy [examples/mcp.json](../examples/mcp.json) to `<project>\.mcp.json`.
2. Open the copy and change **one** line: the `"command"` value. Put the full path to the `python.exe` inside
   the `.venv` folder you made in step 1. Example, with the path written in the form JSON needs:

   ```json
   {
     "mcpServers": {
       "outlook-inbox-triage": {
         "command": "C:\\path\\to\\outlook-inbox-triage\\.venv\\Scripts\\python.exe",
         "args": ["-m", "outlook_inbox_triage"],
         "env": {
           "PYTHONIOENCODING": "utf-8",
           "OUTLOOK_INBOX_TRIAGE_DELETE_FOLDER": "_ToDelete",
           "OUTLOOK_INBOX_TRIAGE_MAILBOXES": ""
         }
       }
     }
   }
   ```

   Replace `C:\\path\\to\\outlook-inbox-triage` with your real project folder. Each `\` in a Windows path is
   written as `\\` in JSON. (Forward slashes also work: `C:/path/to/outlook-inbox-triage/.venv/Scripts/python.exe`.)

   Use the full path. Claude Code does not know which folder you were in or which Python you activated.

3. Leave the rest of the file as it is. The lines inside `"env"` are optional settings (see the table below).
   The defaults are fine for a first try.

### What each line means

| Line | What it does | What to do |
|---|---|---|
| `command` | The program that runs the server | Change to your `.venv` `python.exe` (step 2) |
| `args` | Tells that program to run this project's server | Leave as is |
| `PYTHONIOENCODING` | Makes sure text such as names with accents displays correctly | Leave as is |
| `OUTLOOK_INBOX_TRIAGE_DELETE_FOLDER` | The name of the folder where "to delete" mail goes | Leave as `_ToDelete` unless you created a different folder |
| `OUTLOOK_INBOX_TRIAGE_MAILBOXES` | Optional list of mailboxes the server is allowed to touch | Leave empty to allow any mailbox in your Outlook. See below. |

### Mailboxes

**You do not set your mailbox in this file.** Each time Claude works on mail, it first asks the server for your
mailboxes (the `list_mailboxes` tool), shows you the names, and asks which one to use. Nothing is chosen for you
in advance.

If you want to *limit* the server to certain mailboxes, put their names or email addresses in
`OUTLOOK_INBOX_TRIAGE_MAILBOXES`, separated by commas, for example:

```
"OUTLOOK_INBOX_TRIAGE_MAILBOXES": "me@yourcompany.com,Team Inbox"
```

Use the names exactly as `list_mailboxes` shows them. Any mailbox not in the list is refused.

### 3b. Alternative: use the command line

Instead of creating the file by hand, you can run this in the project folder. It writes the same `.mcp.json`
file. Replace `<project>` with your real project folder:

```powershell
claude mcp add --scope project outlook-inbox-triage -- <project>\.venv\Scripts\python.exe -m outlook_inbox_triage
```

With this method you cannot set the `env` values from the table above; use the file if you need them.

### 3c. Start it

1. Restart Claude Code, so it reads the new file.
2. Run `/mcp` in Claude Code. The `outlook-inbox-triage` server should show as connected.
3. Ask Claude: *"list my Outlook mailboxes."* If your mailboxes appear, setup works.

If you change the code later, reconnect with `/mcp`.

The skills in `.claude/skills/` load automatically when Claude Code is opened in `<project>`. To use them
elsewhere, copy the three folders (`inbox-triage`, `mail-stats`, `draft-for-review`) into `%USERPROFILE%\.claude\skills\`.

### Settings (all optional)

Set these in the `env` block of the registration.

| Setting | Default | Meaning |
|---|---|---|
| `OUTLOOK_INBOX_TRIAGE_DELETE_FOLDER` | `_ToDelete` | Name of the holding folder for mail you want deleted |
| `OUTLOOK_INBOX_TRIAGE_MAILBOXES` | *(empty = any)* | Comma-separated mailbox names/addresses the server may touch |
| `OUTLOOK_INBOX_TRIAGE_DB` | `%USERPROFILE%\OutlookTriage\triage.db` | Where statistics are kept |
| `OUTLOOK_INBOX_TRIAGE_LOG_DIR` | `%LOCALAPPDATA%\outlook-triage-mcp` | Where the activity log goes |
| `OUTLOOK_INBOX_TRIAGE_MAX_BATCH` | `200` | Most actions allowed in one `apply_plan` or `apply_to_matching` |
| `OUTLOOK_INBOX_TRIAGE_REVIEW_ENABLED` | `false` | Switches on the four `review_*` tools that write unsent drafts into `_ToReview`. Off by default. |
| `OUTLOOK_INBOX_TRIAGE_REVIEW_FOLDER` | `_ToReview` | Name of the folder for drafts |
| `OUTLOOK_INBOX_TRIAGE_REVIEW_MAX_RECIPIENTS` | `10` | Most different To + Cc addresses on one draft |
| `OUTLOOK_INBOX_TRIAGE_REVIEW_MAX_BODY` | `20000` | Most characters of text Claude may supply in one call |
| `OUTLOOK_INBOX_TRIAGE_REVIEW_ALLOWED_DOMAINS` | *(empty = any)* | Comma-separated domains; if set, every draft recipient must be in one |
| `OUTLOOK_INBOX_TRIAGE_FOLDERS_ENABLED` | `false` | Switches on `create_folder` / `move_folder`, which work only inside `_ToDelete` and `_ToReview`. Off by default. |
| `OUTLOOK_INBOX_TRIAGE_FOLDERS_MAX_DEPTH` / `_MAX_CHILDREN` | `3` / `30` | Levels below the working folders; sub-folders in one folder |
| `OUTLOOK_INBOX_TRIAGE_FOLDERS_MAX_MOVE_ITEMS` / `_MAX_MOVE_SUBFOLDERS` | `200` / `5` | Most messages / sub-folders one folder move may carry |
| `OUTLOOK_INBOX_TRIAGE_REVIEW_ALLOW_FORWARD_ATTACHMENTS` | `false` | Let `review_forward` forward messages that have attachments (they travel with the forward) |

The six `REVIEW_` settings are explained, with the reasons for each default, in [REVIEW-FOLDER.md](REVIEW-FOLDER.md); the `FOLDERS_` ones in [FOLDERS.md](FOLDERS.md).
A bad value (for example `REVIEW_ENABLED=maybe`, or a non-number for a limit) stops the server from starting and names the setting.

These names were `OUTLOOK_TRIAGE_*` before the project was renamed to outlook-inbox-triage. The server refuses to start while an old name is set, and says which new name to use. The statistics database and the activity log keep their old locations, so existing data is not lost.

**Recommended:** in Claude Code, do *not* pre-approve the change tools (`move_mail`, `copy_mail`,
`set_categories`, `apply_plan`, `apply_to_matching`, and the `review_*` tools if you switch them on) so you get a prompt each time. Reading tools are fine to pre-approve.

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
| `REFUSED` | A safety rule did its job. See [SAFETY.md](SAFETY.md). Every refusal and failure is also written to `activity.log`. |
| Security prompts every time | Outlook's "programmatic access" protection. Options: Outlook → File → Options → Trust Center → Trust Center Settings → Programmatic Access (needs antivirus status "Valid"), or ask IT. The `outlook-desktop-mcp` project on GitHub (by Aanerud) describes a registry policy for this; on a managed work PC, ask IT before changing registry settings. |
