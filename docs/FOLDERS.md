# Folders: grouping sorted mail for review

Written for people first. Claude can make **sub-folders** and **move them around**, but only inside your two
holding folders, so that sorted mail can be grouped for you to review (for example `_ToReview/Invoices`,
`_ToDelete/Newsletters`). Off by default.

## What it can and cannot do

| Can | Cannot |
|---|---|
| Create a folder inside `_ToReview`, `_ToDelete`, or a folder within them | Create a folder anywhere else |
| Move a folder (with its mail) between places inside those two folders, including from one to the other | Move `_ToReview` or `_ToDelete` themselves, or any folder outside them |
| | Delete or rename a folder (you remove empty leftover folders by hand) |
| | Touch Inbox, Sent Items, Deleted Items, Junk, Outbox, Drafts, calendar, contacts or the top of a mailbox |

Moving **mail** into these folders uses the normal `move_mail` / `apply_plan` tools and their normal rules; use full
paths like `_ToReview/Invoices` (a bare name such as `Invoices` is refused if two folders share it).

## Turning it on

In `.mcp.json`, in the server's `env` block, set `"OUTLOOK_INBOX_TRIAGE_FOLDERS_ENABLED": "true"`, then reconnect the
server (`/mcp`). With `"false"` (or the line removed) the two tools do not exist at all.

## The tools

| Tool | What it does |
|---|---|
| `create_folder(mailbox, parent, name)` | Makes one new mail folder named `name` inside `parent`. |
| `move_folder(mailbox, folder, new_parent, confirm_unsent=false)` | Moves `folder` and everything in it into `new_parent`. |

## The limits (each can be changed in `.mcp.json`)

| Limit | Default | Setting (`OUTLOOK_INBOX_TRIAGE_FOLDERS_...`) |
|---|---|---|
| Levels of folders below `_ToReview` / `_ToDelete` | 3 | `MAX_DEPTH` |
| Folders directly inside one folder | 30 | `MAX_CHILDREN` |
| Messages one folder move may carry (counting its sub-folders) | 200 | `MAX_MOVE_ITEMS` |
| Sub-folders one folder move may carry | 5 | `MAX_MOVE_SUBFOLDERS` |

Folder names: 1 to 64 characters, none of `\ / : * ? " < > |`, not starting or ending with a dot, not matching
another folder in the same place (capitals ignored).

## Unsent drafts need your say-so

If a folder being moved holds **unsent drafts** (or Outlook will not say whether an item was sent), the move is
refused and Claude is told to ask you. Only if you agree does it repeat the call with `confirm_unsent=true`. This does
not skip any other limit. (The server cannot ask you itself: Claude Code's permission prompt for `move_folder`
is your lock; keep it on.)

## Why this is safe enough

- Every decision is in [`folder_guard.py`](../src/outlook_inbox_triage/folder_guard.py); the only code that touches
  Outlook folders is [`folders.py`](../src/outlook_inbox_triage/folders.py), which has no rules of its own.
  Everything is checked **before** Outlook is touched, so a refusal changes nothing.
- A folder move cannot reach Deleted Items or anywhere else outside the two holding folders, so it cannot be used to
  delete a tree of mail. Moving `_ToDelete` / `_ToReview` themselves (which would break this server's settings) is refused.
- Your Outlook rules point at your own folders, not at ones Claude made inside the holding folders.
- Both actions go to the activity log and the `events` table (`folder_create`, `folder_move`, with the folder paths
  and counts), so you can put things back by hand.

## Not verified on a real Outlook yet

See [DESIGN.md](DESIGN.md) ("Folders: not yet verified"): `Folders.Add` producing a mail folder on Exchange, the new
EntryID after `MoveTo`, and message counts in cached mode.
