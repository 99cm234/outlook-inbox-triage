"""The MCP server: the list of tools Claude can use.

READ THIS FIRST if you are checking what the server can do. The tools are
grouped below. There is deliberately NO tool to send, reply, forward, delete,
or touch rules, and tests/test_safety.py fails if one ever appears.
"""
from __future__ import annotations

import json
import logging
import logging.handlers
import sqlite3
from contextlib import contextmanager

try:  # the MCP library renamed its server class in version 2
    from mcp.server.mcpserver import MCPServer as _Server
except ImportError:  # pragma: no cover
    from mcp.server.fastmcp import FastMCP as _Server

from outlook_inbox_triage import actions, stats
from outlook_inbox_triage.comworker import ComWorker
from outlook_inbox_triage.config import Config, load_config
from outlook_inbox_triage.errors import TriageError
from outlook_inbox_triage.guard import check_batch_size, check_mailbox_allowed, check_target_folder
from outlook_inbox_triage.outlook import (
    Session,
    build_filter,
    connect,
    parse_when,
    recipient_smtp,
    safe,
    summarize,
)

log = logging.getLogger("outlook_inbox_triage")

MAX_LIST = 500

INSTRUCTIONS = """\
Outlook triage server. It can READ mail, MOVE it, COPY it, and change CATEGORIES. It cannot send,
reply, delete, or change rules, and it will refuse to put mail in Deleted Items, Junk, Outbox or Drafts.
Every tool needs a `mailbox`: call list_mailboxes, then ask the user which one to use - never guess.
After a move, the old entry_id stops working; use the new_entry_id returned.
Mail to be deleted goes to the user's holding folder (see list_mailboxes -> delete_folder); the user empties it.
Propose changes to the user and wait for approval before applying them.
"""


class App:
    """Holds the things tools need. Tests swap these out for fakes."""

    def __init__(self):
        self.config: Config = load_config()
        self.worker = None  # created on first use (starts a thread)
        self.session_factory = lambda: Session(connect())
        self._session = None

    def get_worker(self):
        if self.worker is None:
            self.worker = ComWorker()
        return self.worker

    def session(self) -> Session:
        if self._session is None:
            self._session = self.session_factory()
        return self._session

    def reset_session(self):
        self._session = None

    @contextmanager
    def db(self):
        conn = stats.open_db(self.config.db_path)
        try:
            yield conn
        finally:
            conn.close()


app = App()
mcp = _Server("outlook-inbox-triage", instructions=INSTRUCTIONS)


# --------------------------------------------------------------------------
# Plumbing
# --------------------------------------------------------------------------

async def _run(fn, *args, timeout: float | None = None) -> str:
    """Run `fn` on the Outlook thread and turn the outcome into JSON text for Claude."""
    try:
        result = await app.get_worker().run(fn, *args, timeout=timeout)
        return json.dumps(result, ensure_ascii=False, indent=2, default=str)
    except TriageError as e:
        return json.dumps({"error": str(e)}, ensure_ascii=False)
    except Exception as e:  # anything unexpected: say so, and log the details
        log.exception("unexpected error")
        app.reset_session()  # in case Outlook was restarted
        return json.dumps({"error": f"UNEXPECTED: {type(e).__name__}: {e}"}, ensure_ascii=False)


def _store(session: Session, mailbox: str):
    store = session.resolve_store(mailbox)
    check_mailbox_allowed(app.config, session.names_for_store(store))
    return store


def _mailbox_label(store) -> str:
    return safe(lambda: store.DisplayName, "?")


def _log_to_stats(store, action: str, result: dict, run_id: int, to_folder=None, detail=None) -> str | None:
    """Remember what we did. Failure here must never hide that the mail WAS changed."""
    try:
        with app.db() as conn:
            stats.record_event(conn, _mailbox_label(store), run_id or None, action,
                               result["before"], result["after"], to_folder=to_folder, detail=detail)
        return None
    except (sqlite3.Error, OSError, TriageError) as e:
        return f"The mail was changed, but recording it in the stats database failed: {e}"


def _compact(result: dict, warning: str | None) -> dict:
    out = {k: v for k, v in result.items() if k not in ("before", "after")}
    out["subject"] = result["before"].get("subject")
    out["sender"] = result["before"].get("sender_smtp")
    if warning:
        out["stats_warning"] = warning
    return out


# --------------------------------------------------------------------------
# READ tools
# --------------------------------------------------------------------------

@mcp.tool()
async def list_mailboxes() -> str:
    """List the mailboxes in the user's Outlook (own, shared, archives). Call this first, then ask the user which to use.

    Also says whether each has the holding folder for to-be-deleted mail (delete_folder_exists).
    """
    def work():
        s = app.session()
        out = []
        for info, store in zip(s.store_infos(), safe(lambda: list(s.ns.Stores), [])):
            try:
                s.resolve_folder(app.config.delete_folder, store)
                exists = True
            except TriageError:
                exists = False
            allowed = not app.config.allowed_mailboxes or bool(
                {n.lower() for n in s.names_for_store(store)} & app.config.allowed_mailboxes)
            out.append({**info, "delete_folder_exists": exists, "allowed": allowed})
        return {"delete_folder": app.config.delete_folder, "mailboxes": out}
    return await _run(work)


@mcp.tool()
async def list_folders(mailbox: str, max_depth: int = 3) -> str:
    """Show the folder tree of one mailbox, with item and unread counts."""
    def work():
        s = app.session()
        store = _store(s, mailbox)
        return s.folder_tree(store.GetRootFolder(), max(1, min(max_depth, 6)))
    return await _run(work)


@mcp.tool()
async def list_mail(mailbox: str, folder: str = "inbox", limit: int = 50, unread_only: bool = False,
                    since: str = "", until: str = "", sender: str = "", subject: str = "") -> str:
    """List emails (newest first) with sender, subject, date, categories - no bodies.

    Args:
        mailbox: name or email address of the mailbox (from list_mailboxes).
        folder: 'inbox', another built-in name, a path like 'Inbox/Clients', or a unique folder name.
        limit: how many to return (max 500).
        since / until: dates like 2026-12-01 or 2026-12-01T08:30:00 (until is exclusive).
        sender / subject: text to look for.
    Check `truncated`: if true there are more than were returned.
    """
    def work():
        s = app.session()
        store = _store(s, mailbox)
        f = s.resolve_folder(folder, store)
        flt = build_filter(unread_only, parse_when(since, "since"), parse_when(until, "until"),
                           sender or None, subject or None)
        res = s.list_mail(f, max(1, min(limit, MAX_LIST)), flt)
        res["mailbox"] = _mailbox_label(store)
        res["filter"] = flt
        return res
    return await _run(work)


@mcp.tool()
async def read_mail(mailbox: str, entry_id: str, max_body_chars: int = 5000) -> str:
    """Read one email: details, recipients, attachment names, and the text (cut to max_body_chars; 0 = all).

    Reading does not mark the message as read.
    """
    def work():
        s = app.session()
        store = _store(s, mailbox)
        item = s.get_mail(entry_id, store)
        out = summarize(item)
        body = safe(lambda: item.Body) or ""
        out["body_truncated"] = bool(max_body_chars) and len(body) > max_body_chars
        out["body"] = body[:max_body_chars] if max_body_chars else body
        out["recipients"] = [
            {"name": safe(lambda r=r: r.Name), "smtp": recipient_smtp(r), "type": safe(lambda r=r: r.Type)}
            for r in safe(lambda: list(item.Recipients), [])
        ]
        out["attachments"] = [
            {"index": i, "filename": safe(lambda a=a: a.FileName), "size": safe(lambda a=a: a.Size)}
            for i, a in enumerate(safe(lambda: list(item.Attachments), []), start=1)
        ]
        return out
    return await _run(work)


# --------------------------------------------------------------------------
# CHANGE tools (non-destructive only)
# --------------------------------------------------------------------------

def _do_one(s: Session, store, action: str, spec: dict, run_id: int) -> dict:
    """Carry out one move / copy / categorize and record it."""
    entry_id = spec.get("entry_id", "")
    if action in ("move", "copy"):
        tm = spec.get("target_mailbox") or ""
        tstore = _store(s, tm) if tm else None
        fn = actions.move_mail if action == "move" else actions.copy_mail
        res = fn(s, store, entry_id, spec.get("folder", ""), tstore)
        if action == "move" and not res.get("moved"):
            return _compact(res, None)
        warn = _log_to_stats(store, action, res, run_id, to_folder=res["to_folder"])
        log.info("%s %s -> %s (new id %s)", action, (res["before"].get("subject") or "")[:40], res["to_folder"],
                 str(res["new_entry_id"])[:12])
        return _compact(res, warn)
    if action == "categorize":
        res = actions.set_categories(s, store, entry_id, spec.get("categories") or [], spec.get("mode", "add"))
        warn = _log_to_stats(store, "categorize", res, run_id, detail=", ".join(res["categories_after"]))
        log.info("categorize %s -> %s", (res["before"].get("subject") or "")[:40], res["categories_after"])
        return _compact(res, warn)
    raise TriageError(f"Unknown action {action!r}. Use move, copy or categorize.")


@mcp.tool()
async def move_mail(mailbox: str, entry_id: str, target_folder: str, target_mailbox: str = "", run_id: int = 0) -> str:
    """Move one email to a folder (refuses Deleted Items, Junk, Outbox, Drafts). Returns new_entry_id.

    For mail to be deleted, move it to the holding folder named by list_mailboxes -> delete_folder.
    target_mailbox: only if moving into a DIFFERENT mailbox. run_id: from start_run, to group the work.
    """
    def work():
        s = app.session()
        return _do_one(s, _store(s, mailbox), "move", {"entry_id": entry_id, "folder": target_folder,
                                                       "target_mailbox": target_mailbox}, run_id)
    return await _run(work)


@mcp.tool()
async def copy_mail(mailbox: str, entry_id: str, target_folder: str, target_mailbox: str = "", run_id: int = 0) -> str:
    """Copy one email into another folder; the original stays. Same destination rules as move_mail."""
    def work():
        s = app.session()
        return _do_one(s, _store(s, mailbox), "copy", {"entry_id": entry_id, "folder": target_folder,
                                                       "target_mailbox": target_mailbox}, run_id)
    return await _run(work)


@mcp.tool()
async def set_categories(mailbox: str, entry_id: str, categories: list[str], mode: str = "add", run_id: int = 0) -> str:
    """Add, replace or remove category labels on one email. mode: 'add' (default), 'replace' or 'remove'."""
    def work():
        s = app.session()
        return _do_one(s, _store(s, mailbox), "categorize",
                       {"entry_id": entry_id, "categories": categories, "mode": mode}, run_id)
    return await _run(work)


@mcp.tool()
async def apply_plan(mailbox: str, actions_list: list[dict], run_id: int = 0) -> str:
    """Carry out many approved actions at once. Only call this AFTER the user approved the plan.

    Each action is a dict:
      {"action": "move",       "entry_id": "...", "folder": "Inbox/Clients"}
      {"action": "copy",       "entry_id": "...", "folder": "Reference"}
      {"action": "categorize", "entry_id": "...", "categories": ["Follow up"], "mode": "add"}
    One failing action does not stop the others; each gets its own result.
    """
    def work():
        s = app.session()
        check_batch_size(app.config, len(actions_list))
        store = _store(s, mailbox)
        results = []
        for i, spec in enumerate(actions_list):
            try:
                results.append({"index": i, **_do_one(s, store, spec.get("action", ""), spec, run_id)})
            except TriageError as e:
                results.append({"index": i, "ok": False, "error": str(e), "entry_id": spec.get("entry_id")})
        ok = sum(1 for r in results if r.get("ok"))
        return {"requested": len(actions_list), "succeeded": ok, "failed": len(results) - ok, "results": results}
    # Real Outlook takes about 1-2 s per copy/move, so give big batches proportionally longer.
    return await _run(work, timeout=120 + 4 * len(actions_list))


@mcp.tool()
async def apply_to_matching(mailbox: str, folder: str, action: str, destination: str = "",
                            categories: list[str] | None = None, mode: str = "add",
                            unread_only: bool = False, since: str = "", until: str = "",
                            sender: str = "", subject: str = "",
                            dry_run: bool = True, expected_count: int = 0, run_id: int = 0) -> str:
    """Move, copy or label every email in a folder that matches a search, without handling message IDs.

    Two steps, always:
      1. dry_run=true (the default): changes nothing. Returns `matched` and a preview of the messages.
         Show it to the user and get approval.
      2. dry_run=false with expected_count=<the matched number the user approved>: carries it out. If the
         number of matches is different now, nothing is changed and you are told.
    Needs at least one filter (unread_only, since, until, sender, subject) so it can never mean "everything".
    Refuses if more than the batch limit (default 200) match: narrow the search.
    action: 'move' or 'copy' (give `destination`, same refusals as move_mail) or 'categorize' (give `categories`
    and `mode`). Each message gets its own result; one failing does not stop the others.
    """
    def work():
        s = app.session()
        if action not in ("move", "copy", "categorize"):
            raise TriageError(f"Unknown action {action!r}. Use move, copy or categorize.")
        if not (unread_only or since or until or sender or subject):
            raise TriageError("Give at least one filter (unread_only, since, until, sender or subject) so this "
                              "cannot select a whole folder by accident.")
        if action in ("move", "copy") and not destination:
            raise TriageError(f"{action} needs a destination folder.")
        if action == "categorize" and not categories:
            raise TriageError("categorize needs at least one category.")
        store = _store(s, mailbox)
        f = s.resolve_folder(folder, store)
        if action in ("move", "copy"):   # refuse a bad destination once, before looking at any mail
            check_target_folder(s.resolve_folder(destination, store), store)
        flt = build_filter(unread_only, parse_when(since, "since"), parse_when(until, "until"),
                           sender or None, subject or None)
        found = s.list_mail(f, app.config.max_batch, flt)
        if found["truncated"]:
            raise TriageError(f"More than {app.config.max_batch} messages match. Narrow the search "
                              "(for example with since/until) and do it in parts.")
        items = found["items"]
        preview = [{"received_at": m["received_at"], "sender": m["sender_smtp"], "subject": m["subject"]}
                   for m in items[:25]]
        base = {"folder": found["folder"], "filter": flt, "matched": len(items)}
        if dry_run:
            return {**base, "dry_run": True, "preview": preview, "preview_is_first": min(25, len(items)),
                    "next_step": "Show this to the user. If they approve, call again with dry_run=false and "
                                 f"expected_count={len(items)}."}
        if expected_count != len(items):
            raise TriageError(f"{len(items)} messages match now, but expected_count was {expected_count}. "
                              "Nothing was changed. Run a dry run again and show the user the new list.")
        spec_base = ({"categories": categories, "mode": mode} if action == "categorize"
                     else {"folder": destination})
        results = []
        for i, m in enumerate(items):   # IDs were all collected first: moving changes the folder's contents
            try:
                results.append({"index": i, **_do_one(s, store, action, {**spec_base, "entry_id": m["entry_id"]}, run_id)})
            except TriageError as e:
                results.append({"index": i, "ok": False, "error": str(e), "subject": m["subject"]})
        ok = sum(1 for r in results if r.get("ok"))
        return {**base, "dry_run": False, "succeeded": ok, "failed": len(results) - ok, "results": results}
    return await _run(work, timeout=120 + 4 * app.config.max_batch)


# --------------------------------------------------------------------------
# STATISTICS tools (local database; never changes Outlook)
# --------------------------------------------------------------------------

@mcp.tool()
async def start_run(mailbox: str, since: str = "", note: str = "") -> str:
    """Begin a triage session. Returns run_id (pass it to the change tools) and when the previous run was."""
    def work():
        s = app.session()
        store = _store(s, mailbox)
        with app.db() as conn:
            label = _mailbox_label(store)
            previous = stats.last_run(conn, label)
            rid = stats.start_run(conn, label, since or None, note or None)
        return {"run_id": rid, "mailbox": label, "previous_run": previous}
    return await _run(work)


@mcp.tool()
async def finish_run(run_id: int) -> str:
    """End a triage session and get its summary: counts by action, busiest destination folders, top senders."""
    def work():
        with app.db() as conn:
            return stats.finish_run(conn, run_id)
    return await _run(work)


@mcp.tool()
async def log_scan(mailbox: str, folder: str = "inbox", since: str = "", limit: int = 200, run_id: int = 0) -> str:
    """Record the mail currently in a folder in the stats database (without changing it). Use for daily statistics."""
    def work():
        s = app.session()
        store = _store(s, mailbox)
        res = s.list_mail(s.resolve_folder(folder, store), max(1, min(limit, MAX_LIST)),
                          build_filter(since=parse_when(since, "since")))
        with app.db() as conn:
            saved = stats.record_messages(conn, _mailbox_label(store), res["items"], run_id or None)
        return {**saved, "folder": res["folder"], "truncated": res["truncated"], "coverage": res["coverage"]}
    return await _run(work)


async def _db_only(fn) -> str:
    """Stats tools that never touch Outlook still go through the same error handling."""
    try:
        with app.db() as conn:
            return json.dumps(fn(conn), ensure_ascii=False, indent=2, default=str)
    except TriageError as e:
        return json.dumps({"error": str(e)}, ensure_ascii=False)
    except sqlite3.Error as e:
        return json.dumps({"error": f"DATABASE_ERROR: {e}"}, ensure_ascii=False)


@mcp.tool()
async def set_contact_info(sender_smtp: str, notes: str | None = None, priority: str | None = None,
                           relationship: str | None = None, tags: str | None = None) -> str:
    """Save the user's own notes about a sender (only the fields given are changed).

    A new record is created if there is none; `record_created: true` in the result says so. Tell the user
    when it is true, in case the address or ID was mistyped.
    """
    fields = {k: v for k, v in dict(notes=notes, priority=priority, relationship=relationship, tags=tags).items()
              if v is not None}
    return await _db_only(lambda c: stats.set_manual(c, "contacts", sender_smtp, fields))


@mcp.tool()
async def set_thread_info(conversation_id: str, notes: str | None = None, status: str | None = None,
                          owner: str | None = None) -> str:
    """Save the user's own notes about an email conversation (only the fields given are changed).

    A new record is created if there is none; `record_created: true` in the result says so. Tell the user
    when it is true, in case the address or ID was mistyped.
    """
    fields = {k: v for k, v in dict(notes=notes, status=status, owner=owner).items() if v is not None}
    return await _db_only(lambda c: stats.set_manual(c, "threads", conversation_id, fields))


@mcp.tool()
async def query_stats(sql: str, max_rows: int = 500) -> str:
    """Run ONE read-only SELECT against the stats database. See docs/STATS-DATABASE.md for the tables."""
    try:
        return json.dumps(stats.query_readonly(app.config.db_path, sql, max_rows), ensure_ascii=False, default=str)
    except TriageError as e:
        return json.dumps({"error": str(e)}, ensure_ascii=False)


@mcp.tool()
async def export_stats_csv(table: str, path: str) -> str:
    """Write a stats table (runs, messages, events, contacts, threads) to a CSV file for editing in Excel."""
    return await _db_only(lambda c: stats.export_csv(c, table, path))


@mcp.tool()
async def import_stats_csv(table: str, path: str) -> str:
    """Read hand edits back from a CSV. Only the hand-entered columns of contacts/threads are applied."""
    return await _db_only(lambda c: stats.import_csv(c, table, path))


# --------------------------------------------------------------------------

def _setup_logging() -> None:
    app.config.log_dir.mkdir(parents=True, exist_ok=True)
    handler = logging.handlers.RotatingFileHandler(app.config.log_dir / "activity.log", maxBytes=2_000_000,
                                                   backupCount=5, encoding="utf-8")
    handler.setFormatter(logging.Formatter("%(asctime)s %(message)s"))
    log.addHandler(handler)
    log.setLevel(logging.INFO)


def main() -> None:
    _setup_logging()
    mcp.run()  # talks to the MCP client over stdin/stdout
