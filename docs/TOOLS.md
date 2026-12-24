# Tools, in plain words

These are the only things Claude can do. (The four `review_*` tools exist only if the review folder is switched on.) Every tool that touches mail needs a **mailbox** (its name or its
email address, as shown by `list_mailboxes`).

A message is identified by its **entry_id** — Outlook's long ID for it. **It changes when the message is
moved**, so after a move always use the `new_entry_id` the tool gives back.

## Looking (never changes anything)

| Tool | What it does |
|---|---|
| `list_mailboxes` | Lists the mailboxes in your Outlook (yours, shared ones, archives) and whether each has the `_ToDelete` holding folder (and, if the review feature is on, the `_ToReview` folder). **Start here.** |
| `list_folders` | Shows a mailbox's folders with how many messages / unread. |
| `list_mail` | Lists messages in a folder, newest first. Filters: date range, unread, sender, subject. Sender text matches display name or email address, including internal colleagues. Results show UTC; `since`/`until` are local time. Says `truncated: true` and the dates covered if there are more results. Results carry an `untrusted` note: subjects and senders were written by other people. |
| `read_mail` | Shows one message: who, what, the text (shortened), who it was sent to, attachment names. Also carries the `untrusted` note. |

## Changing (only these three kinds of change)

| Tool | What it does |
|---|---|
| `move_mail` | Moves one message to a folder. Returns its new ID. |
| `copy_mail` | Puts a copy of one message in another folder; the original stays. |
| (both of the above) | Take an optional `target_mailbox` for moving or copying into a different mailbox. |
| `set_categories` | Adds, replaces, or removes category labels on one message. |
| `apply_plan` | Applies many approved actions at once. One failure does not stop the rest; each gets its own result. Limit: 200 per call (`OUTLOOK_INBOX_TRIAGE_MAX_BATCH`). Big batches take minutes on real Outlook. |
| `apply_to_matching` | Moves, copies or labels every message matching a search (sender, subject, dates, unread). Two steps: a dry run shows count and preview; the real run must repeat the approved count or nothing changes. Needs at least one filter; refuses over 200 matches. Works within one mailbox; same refusals as `move_mail`. |

Folder names: `inbox`, `sent`, a path like `Inbox/Clients/Acme`, or just a name like `Receipts` *if only one
folder has that name* (if two do, you get an error listing them rather than a guess).

Refused destinations: Deleted Items, Junk, Outbox, Drafts, and anything inside them.

## Writing drafts (only if `OUTLOOK_INBOX_TRIAGE_REVIEW_ENABLED=true`)

These write **unsent** emails into the review folder (`_ToReview`) and nowhere else. They can never send. You read
each item and send it yourself. All take `mailbox` and an optional `run_id`. Full rules and settings:
[REVIEW-FOLDER.md](REVIEW-FOLDER.md).

| Tool | What it does |
|---|---|
| `review_create` | A new unsent message: `to`, optional `cc`, `subject`, `body`, `body_format` (`text` or simple `html`). Plain addresses only; no Bcc. |
| `review_reply` | An unsent reply (or reply-all) to a message. No recipient argument: Outlook derives them and they are checked. Text goes above the quote. |
| `review_forward` | An unsent forward to the `to` addresses. Refused if the original has attachments, unless the owner allowed it (`..._ALLOW_FORWARD_ATTACHMENTS`); the result lists them. |
| `review_edit` | Changes subject, body (`body_mode` required: `replace`/`prepend`/`append`), to, cc of an unsent item in `_ToReview`. Refused for anything else. |

Every result lists the final recipients, subject, folder, sending account and any links in the text (never the body).

## Folders (only if `OUTLOOK_INBOX_TRIAGE_FOLDERS_ENABLED=true`)

These make and move **folders** inside `_ToReview` and `_ToDelete` (and folders within them) and nowhere else, to group
sorted mail for review. They cannot delete or rename folders. Both take `mailbox` and an optional `run_id`. Full rules
and limits: [FOLDERS.md](FOLDERS.md).

| Tool | What it does |
|---|---|
| `create_folder` | `parent` (e.g. `_ToReview`) and `name`: makes one new mail folder. Refused outside the two working folders, for a bad or duplicate name, or past the depth / count limits. |
| `move_folder` | `folder` and `new_parent`: moves the folder with its mail and sub-folders. Refused above the message / sub-folder / depth limits. If it holds unsent drafts it is refused until the user agrees and `confirm_unsent=true` is passed. |

## Statistics (local file; never touches Outlook mail)

| Tool | What it does |
|---|---|
| `start_run` | Begins a triage session; returns a run number and when the previous session was. |
| `finish_run` | Ends the session and shows counts: what was moved/copied/labelled, busiest folders, top senders. |
| `log_scan` | Records the mail currently in a folder in the statistics (changes nothing in Outlook). |
| `set_contact_info` | Saves **your** notes about a sender: notes, priority, relationship, tags. Creates a new record if the address was never scanned (`record_created: true`). |
| `set_thread_info` | Saves your notes about a conversation: notes, status, owner. Unknown conversation IDs are created the same way. |
| `query_stats` | Runs one read-only SELECT against the statistics database. Stored subjects and sender names came from email; the result carries the `untrusted` note. |
| `export_stats_csv` | Writes a table to CSV for editing in Excel. |
| `import_stats_csv` | Reads hand edits back; only the hand-entry columns are applied. |

Anything not listed here does not exist. (See [SAFETY.md](SAFETY.md).)
