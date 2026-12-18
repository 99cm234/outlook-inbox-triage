# My sorting rules

**This file is yours to edit.** Claude reads it at the start of every triage and follows it. Write in plain
language. The examples below are *templates* — replace them with your real folders and senders. Folder names must
match real folders in your Outlook (use `Inbox/Clients/Acme`-style paths if names repeat).

> If you see "(EXAMPLE)" on a rule, it hasn't been customised yet and Claude will treat the file as unconfigured.

## How to read this file
- Rules higher up win over rules lower down.
- "Leave alone" means: don't move it, and don't label it.
- When no rule fits, Claude should propose **leave in inbox** unless it's clearly obvious, and say it's a judgment call.

## Mailboxes
- (EXAMPLE) Personal mailbox: `me@example.com` — sort with the rules below.
- (EXAMPLE) Shared mailbox `Team Inbox` — only label things; don't move anything out of the inbox.

## Always leave alone
- (EXAMPLE) Anything from my manager: `boss@example.com`
- (EXAMPLE) Anything flagged high importance
- (EXAMPLE) Meeting invitations (Claude can't handle those anyway)

## Move to a folder
| If the mail is… | Then move it to |
|---|---|
| (EXAMPLE) from `billing@vendor.com` or the subject contains "Invoice" or "Receipt" | `Receipts` |
| (EXAMPLE) from anyone at `@acme.com` | `Inbox/Clients/Acme` |
| (EXAMPLE) automatic notifications from the build system (`noreply@ci.example.com`) | `Notifications` |

## Copy (keep original in inbox too)
- (EXAMPLE) Mail with "contract" in the subject → copy to `Reference/Contracts`

## Labels (categories)
| If… | Add category |
|---|---|
| (EXAMPLE) the mail asks me a direct question or says "please reply" | `Needs reply` |
| (EXAMPLE) a deadline is mentioned | `Deadline` |

## To delete (goes to `_ToDelete`, never actually deleted by Claude)
- (EXAMPLE) Newsletters from `news@marketing.example.com`
- (EXAMPLE) Automated "out of office" replies
- (EXAMPLE) Anything older than 30 days in `Notifications` that I haven't read

## Notes about people (optional)
Longer-lived notes about people live in the statistics database (ask Claude to "note that X is …").
Put only stable, general guidance here.
- (EXAMPLE) Mail from family goes to `Personal` and is never marked for deletion.

## Special instructions
- (EXAMPLE) Show me the plan grouped by sender rather than by destination.
- (EXAMPLE) Don't look at mail older than 14 days unless I ask.
