# outlook-inbox-triage

A small, **safe** helper that lets Claude help you sort your Outlook email — under your supervision.

Claude can **read** mail, **move** it, **copy** it, and put **category labels** on it.
Claude **cannot** send, delete, or change your rules. That is not a setting; the
capability simply is not in the code, and automated tests check that it stays that way.

Optionally (off until you switch it on), Claude can also **write unsent drafts** (new mail, replies, forwards)
into one folder, `_ToReview`, for you to read and send by hand. See [docs/REVIEW-FOLDER.md](docs/REVIEW-FOLDER.md).

It also keeps a small private **statistics database** (who emails you, how much, where it went) that
you can add your own notes to — per person and per conversation.

> **Status: verified on classic Outlook on Windows.** See [docs/DESIGN.md](docs/DESIGN.md) for what has not
> been tested yet. Start with the careful first-run checklist in [docs/SETUP.md](docs/SETUP.md).

## How a typical day looks

1. You open classic Outlook and tell Claude: *"do my inbox triage."*
2. Claude asks **which mailbox**, then looks at what arrived since last time.
3. Claude shows you a **proposed plan** (a table: message → where it should go, and why).
4. You approve, or edit, the plan. **Nothing moves until you say so.**
5. Claude carries it out, records statistics, and shows a short summary.
6. Anything you want deleted is moved to a folder called `_ToDelete`. You look it over and empty it yourself.

## What you need

- Windows with **classic Outlook** (the one with File / Home / Send-Receive ribbon — *not* "New Outlook").
- Python 3.11 or newer.
- Claude Code (or another MCP-capable Claude app).

## Where to read next

| If you want to… | Read |
|---|---|
| Install it, set the right paths, and try it safely | [docs/SETUP.md](docs/SETUP.md) |
| Learn how to use it day to day, and what gets saved when | [docs/USER-GUIDE.md](docs/USER-GUIDE.md) |
| Know exactly what it can and cannot do | [docs/SAFETY.md](docs/SAFETY.md) |
| Let Claude write drafts for you to send | [docs/REVIEW-FOLDER.md](docs/REVIEW-FOLDER.md) |
| See every tool in plain words | [docs/TOOLS.md](docs/TOOLS.md) |
| Understand or query the statistics | [docs/STATS-DATABASE.md](docs/STATS-DATABASE.md) |
| Know why it was built this way | [docs/DESIGN.md](docs/DESIGN.md) |
| Edit how your mail gets sorted | [.claude/skills/inbox-triage/rules.md](.claude/skills/inbox-triage/rules.md) |
| (For Claude / developers) work on the code | [CLAUDE.md](CLAUDE.md) |

## Folder map

```
src/outlook_inbox_triage/   the program
  guard.py                the safety rules for moving/copying (short — worth reading)
  review_guard.py         the safety rules for drafts in the review folder
  outlook.py              finding and reading things in Outlook
  actions.py              move / copy / categories
  drafts.py               the only file that writes message text (review folder only)
  stats.py                the statistics database
  comworker.py            runs every Outlook call on one thread, with a timeout
  config.py, errors.py    settings, and the error type
  server.py               the list of tools Claude can use
tests/                    automated tests (use a pretend Outlook, so they are safe to run anywhere)
.claude/skills/           ready-made Claude skills: inbox-triage, mail-stats, draft-for-review
docs/                     the documentation
examples/mcp.json         example registration for Claude
```

## Credits and license

MIT licensed (see [LICENSE](LICENSE)). Some ideas adapted from `outlook-com-mcp` (MIT) — see [NOTICE.md](NOTICE.md).
