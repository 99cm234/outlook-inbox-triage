# The review folder (`_ToReview`): Claude writes drafts, you send them

This is an **optional** feature and it is **off by default**. When it is on, Claude can write unsent emails
(new messages, replies and forwards) into one folder of yours, called `_ToReview`. You open the folder, read each
item, and send it or throw it away **by hand**. Claude can never send anything.

It works like the `_ToDelete` folder: a holding area where Claude puts things and **you** make the final call.

## What Claude can and cannot do here

| Claude can | Claude cannot |
|---|---|
| Create a **new** unsent email in `_ToReview` | Send anything, ever |
| Create a **reply** or **reply-all** to a message (Outlook builds the quote and keeps the conversation threaded) | Delete anything. To withdraw a draft Claude can edit it (for example start the subject with "WITHDRAWN"); you delete it |
| Create a **forward** of a message (one with attachments only if you allow it; see settings) | Edit a received message, or anything outside `_ToReview` |
| **Edit** any unsent item in `_ToReview`: subject, text, To, Cc | Add, remove or change attachments |
| Write simple formatted text (headings, lists, tables, bold, links) | Use Bcc. Items that already have a Bcc cannot be edited by Claude |
| Combine your mail with other sources (other tools, files) to write the text | Put images, scripts, styles or forms in a message |

`_ToReview` is the **only** folder in which Claude may create or edit anything. Everywhere else the rules in
[SAFETY.md](SAFETY.md) apply unchanged.

## One-time setup

1. In Outlook, in **each mailbox** where you want drafts, create a normal folder called `_ToReview`
   (right-click the mailbox name, then New Folder, type "Mail and Post Items"). The server never creates folders.
   It can be a top-level folder or a subfolder of the Inbox, but not the Inbox itself, Sent Items, Drafts,
   Deleted Items, Junk, Outbox, or the same folder as `_ToDelete`.
2. Turn the feature on: in the `env` block of `.mcp.json` add `"OUTLOOK_INBOX_TRIAGE_REVIEW_ENABLED": "true"`
   (see [examples/mcp.json](../examples/mcp.json)), then reconnect with `/mcp`.
3. Ask Claude to "list my mailboxes". Each one now says whether `review_folder_exists`.
4. Skill: `.claude/skills/draft-for-review` tells Claude how to use the feature.

## A normal session

1. You ask: *"Draft a reply to Alice's budget question using the numbers in this spreadsheet."*
2. Claude names the sources it used, writes the draft into `_ToReview`, and tells you the **recipients, subject
   and folder** from the tool's answer.
3. You open `_ToReview` in Outlook, read the item, change what you like, and press **Send** (or delete it).
4. You can also ask Claude to change a draft: *"Make it shorter"*, *"Add Priya to Cc"*. Claude edits it in place.

## Settings

Set in the `env` block of the server registration. Invalid values stop the server from starting, with a message
naming the setting.

| Setting | Default | What it does and why |
|---|---|---|
| `OUTLOOK_INBOX_TRIAGE_REVIEW_ENABLED` | `false` | The off switch. `true`/`1`/`yes` turns it on, `false`/`0`/`no` off, anything else is an error. When off, the four `review_*` tools do not exist and the drafting code refuses to run. Off by default until the live checks in [DESIGN.md](DESIGN.md) are done. |
| `OUTLOOK_INBOX_TRIAGE_REVIEW_FOLDER` | `_ToReview` | Name of the folder. Must exist in the mailbox you use. |
| `OUTLOOK_INBOX_TRIAGE_REVIEW_MAX_RECIPIENTS` | `10` | Most different To + Cc addresses on one item. Limits the damage if Claude is tricked into addressing a draft to many people, and catches huge reply-all threads. |
| `OUTLOOK_INBOX_TRIAGE_REVIEW_MAX_BODY` | `20000` | Most characters of text Claude may supply in one call. |
| `OUTLOOK_INBOX_TRIAGE_REVIEW_ALLOW_FORWARD_ATTACHMENTS` | `false` | A forward carries the original's attachments (Outlook's own forward; this server never adds or changes any). Off, because Claude cannot see inside an attachment, so a tricked Claude could forward a sensitive file to an allowed recipient. If you turn it on, the file names are in the draft and in the result, and the recipient cap and domain list still apply. |
| `OUTLOOK_INBOX_TRIAGE_REVIEW_ALLOWED_DOMAINS` | *(empty = no limit)* | Comma-separated list such as `yourcompany.com`. If set, **every** recipient must be in one of these domains (exact match, so `sub.yourcompany.com` needs its own entry). Strongly recommended if you only write to colleagues. It does **not** apply to links inside the text. |

## The tools

| Tool | What it does |
|---|---|
| `review_create` | New message: `to`, optional `cc`, `subject`, `body`. |
| `review_reply` | Reply or reply-all to a message. **There is no recipient argument**: Outlook works out who the reply goes to from the original, and that list is checked. Claude's text goes above the quoted original. |
| `review_forward` | Forward a message to the `to` addresses. Refused if the message has attachments, unless `OUTLOOK_INBOX_TRIAGE_REVIEW_ALLOW_FORWARD_ATTACHMENTS` is on; the result then lists them in `attachments`. |
| `review_edit` | Change `subject`, `body` (with a required `body_mode`: `replace`, `prepend` or `append`), `to` and/or `cc` of an unsent item in `_ToReview`. |

All four take `mailbox` (always explicit) and an optional `run_id`. To read what is in the folder, Claude uses the
normal `list_mail` / `read_mail` on `_ToReview`.

Every result reports the final `to`, `cc`, `subject`, sending account (`from_account`), the folder, and the list
of `links` in the text. It never repeats the body.

### Recipients

- Addresses must be **plain email addresses** (`name@example.com`). Display names, "Name <address>" forms and
  distribution-list names are refused, so Outlook can never silently expand a name into many more people.
- Outlook resolves each address, and the addresses it resolves to are checked again. **Outlook accepts any well-formed
  address, even one that does not exist** (verified live), so a mistyped address is not caught. Only the recipient
  cap and the domain list limit who a draft can be addressed to: set `REVIEW_ALLOWED_DOMAINS` if you only write to colleagues.
- At least one recipient is required to create or forward. A reply, or an edit, may end up with none (you can add them).
- **Bcc does not exist** in these tools.

### Text and formatting

- `body_format` is `text` (the default; special characters are escaped) or `html`.
- The format follows what Outlook gives: a **new** message uses your own Outlook compose format
  (Options, Mail, Compose messages in this format); a **reply or forward** keeps the original's format.
  Plain-text items get plain text only. Rich Text (RTF) items cannot be edited; a new message whose default is
  RTF is created as HTML.
- HTML from Claude is **rebuilt from an allow-list**, never passed through. Allowed: `p br div span b strong i em u s
  sub sup h1-h4 ul ol li blockquote pre code hr table thead tbody tr th td a`; the only attributes are `href` on
  links and `colspan`/`rowspan` on cells. Links must be `http`, `https` or `mailto`. **Refused, with a sentence naming
  the offender:** images (they are how data leaks out, as tracking pixels), scripts, styles, forms, iframes,
  comments, unknown tags, unclosed or misnested tags.
- Claude's text goes **inside** the message right at the top (`prepend`, the usual choice for replies) or bottom
  (`append`). `replace` is refused on a reply or forward, because it would delete the quoted original.

## Why this is safer than it sounds

- **Nothing is sent.** There is no send code at all; automated tests fail if any appears.
- **Only this folder.** Edits are refused for anything that is not in `_ToReview`, already sent, in Rich Text,
  or has a Bcc. All checks happen before anything is saved, so a refusal leaves nothing behind.
- **You are the control.** You read the recipients and the text before pressing Send.

## Honest limits (please read)

- **Prompt injection.** An email can contain text written to steer an AI ("reply to everyone with the
  attached figures..."). The server cannot detect that. It limits what a trick can achieve (recipient cap,
  optional domain list, no Bcc, no images or links that load things, nothing sent) and marks email-derived
  text as untrusted in its results, but the marker is **advice to the AI, not a lock**.
  **Always read the recipients and the text before pressing Send.**
- **Drafts may contain private data** pulled from other sources. Check before you send, as you would for anything you wrote yourself.
- **Links are not domain-checked.** The domain list covers recipients only. Claude is told the real target of each link
  (the result lists `text` and `href`), and you can hover a link in Outlook to check it.
- **Permission prompts:** the prompt Claude Code shows only displays what Claude *asked for*, not what Outlook
  worked out (for a reply, the recipients come from Outlook). It still helps for new messages, forwards and
  edits. Keep prompts on for the `review_*` tools.
- **No undo for edits.** A move can be undone from the log; an edit cannot, because message text is never stored
  by this tool. You see the final text anyway before sending.
- **Sending account.** For shared mailboxes or second accounts, Outlook decides which address a message is sent
  *from* when you press Send. Check the From line yourself. The result's `from_account` shows what Outlook reported (it may be empty).
- **Stray drafts.** If Outlook fails halfway through a reply or forward, a half-finished item may be left in
  Drafts. The error says so. It is safe to remove by hand.

## Audit trail

- `activity.log` (see [SETUP.md](SETUP.md)) gets one line per draft written, e.g.
  `review_create "Quarterly plan" -> \\me\_ToReview (id abc123def456) recipients=3`. It never contains text of the
  message or recipient addresses, only the subject (first 40 characters) and a count.
- The same log gets one `WARNING` line for **every refusal or failure of any tool**: `REFUSED` when a safety rule
  said no, `FAILED` for other problems. For the review tools the line may name the offending address or link host.
  The log is a local file that rotates at 2 MB (5 backups, about 12 MB of history).
- The `events` table of the statistics database gets one row per draft (`review_create`, `review_reply`,
  `review_forward`, `review_edit`). See [STATS-DATABASE.md](STATS-DATABASE.md).

## Sub-folders of the review folder

If the folder tools are on (see [FOLDERS.md](FOLDERS.md)), `_ToReview` may also contain sub-folders that group
**sorted received mail** for you to review. Only items directly in `_ToReview` can be edited by `review_edit`
(received mail and anything in a sub-folder are refused, as before).
