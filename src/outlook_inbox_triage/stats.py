"""The statistics database (SQLite, a single file you can open with any SQLite viewer).

What is stored: facts ABOUT mail (sender, subject, date, folder, what we did
with it). Never message bodies or attachments.

Tables (see docs/STATS-DATABASE.md for the plain-English tour):
  runs      one row per triage session
  messages  one row per email we have seen (its latest known state)
  events    append-only history: every move / copy / category change / review draft
  contacts  one row per sender address   <- has columns YOU fill in by hand
  threads   one row per conversation     <- has columns YOU fill in by hand

"Manual" columns (notes, priority, ...) are never overwritten by automatic
updates. Only set_manual() and import_csv() change them.
"""
from __future__ import annotations

import csv
import sqlite3
from datetime import datetime, timezone
from pathlib import Path

from outlook_inbox_triage.errors import TriageError

SCHEMA_VERSION = 1

SCHEMA = """
CREATE TABLE IF NOT EXISTS runs (
    run_id INTEGER PRIMARY KEY AUTOINCREMENT,
    mailbox TEXT NOT NULL,
    started_at TEXT NOT NULL,
    finished_at TEXT,
    since TEXT,
    note TEXT
);
CREATE TABLE IF NOT EXISTS messages (
    mailbox TEXT NOT NULL,
    message_key TEXT NOT NULL,
    entry_id TEXT,
    conversation_id TEXT,
    received_at TEXT,
    sender_name TEXT,
    sender_smtp TEXT,
    subject TEXT,
    folder TEXT,
    categories TEXT,
    has_attachments INTEGER,
    size_bytes INTEGER,
    first_logged_at TEXT NOT NULL,
    last_logged_at TEXT NOT NULL,
    last_run_id INTEGER,
    PRIMARY KEY (mailbox, message_key)
);
CREATE INDEX IF NOT EXISTS idx_messages_sender ON messages(sender_smtp);
CREATE INDEX IF NOT EXISTS idx_messages_conv ON messages(conversation_id);
CREATE INDEX IF NOT EXISTS idx_messages_received ON messages(received_at);
CREATE TABLE IF NOT EXISTS events (
    event_id INTEGER PRIMARY KEY AUTOINCREMENT,
    at TEXT NOT NULL,
    run_id INTEGER,
    mailbox TEXT NOT NULL,
    message_key TEXT,
    action TEXT NOT NULL,          -- move | copy | categorize | review_create | review_reply | review_reply_all | review_forward | review_edit | folder_create | folder_move
    from_folder TEXT,
    to_folder TEXT,
    detail TEXT
);
CREATE INDEX IF NOT EXISTS idx_events_run ON events(run_id);
CREATE TABLE IF NOT EXISTS contacts (
    sender_smtp TEXT PRIMARY KEY,
    display_name TEXT,
    first_seen TEXT,
    last_seen TEXT,
    message_count INTEGER DEFAULT 0,
    notes TEXT,
    priority TEXT,
    relationship TEXT,
    tags TEXT
);
CREATE TABLE IF NOT EXISTS threads (
    conversation_id TEXT PRIMARY KEY,
    subject TEXT,
    first_seen TEXT,
    last_seen TEXT,
    message_count INTEGER DEFAULT 0,
    notes TEXT,
    status TEXT,
    owner TEXT
);
"""

# Columns a human may edit. Everything else is machine-maintained.
MANUAL_COLUMNS = {
    "contacts": ("notes", "priority", "relationship", "tags"),
    "threads": ("notes", "status", "owner"),
}
KEY_COLUMN = {"contacts": "sender_smtp", "threads": "conversation_id"}
EXPORTABLE = ("runs", "messages", "events", "contacts", "threads")


def now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def open_db(path: Path) -> sqlite3.Connection:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(path)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA journal_mode=WAL")
    conn.executescript(SCHEMA)
    conn.execute(f"PRAGMA user_version={SCHEMA_VERSION}")
    conn.commit()
    return conn


# ---- runs ---------------------------------------------------------------

def start_run(conn, mailbox: str, since: str | None = None, note: str | None = None) -> int:
    cur = conn.execute("INSERT INTO runs(mailbox, started_at, since, note) VALUES (?,?,?,?)",
                       (mailbox, now(), since, note))
    conn.commit()
    return cur.lastrowid


def finish_run(conn, run_id: int) -> dict:
    conn.execute("UPDATE runs SET finished_at=? WHERE run_id=?", (now(), run_id))
    conn.commit()
    return run_summary(conn, run_id)


def last_run(conn, mailbox: str) -> dict | None:
    row = conn.execute("SELECT * FROM runs WHERE mailbox=? ORDER BY run_id DESC LIMIT 1", (mailbox,)).fetchone()
    return dict(row) if row else None


def run_summary(conn, run_id: int) -> dict:
    run = conn.execute("SELECT * FROM runs WHERE run_id=?", (run_id,)).fetchone()
    if run is None:
        raise TriageError(f"No run with id {run_id}.")
    by_action = {r["action"]: r["n"] for r in conn.execute(
        "SELECT action, COUNT(*) n FROM events WHERE run_id=? GROUP BY action", (run_id,))}
    by_dest = [dict(r) for r in conn.execute(
        "SELECT to_folder, COUNT(*) n FROM events WHERE run_id=? AND action IN ('move','copy') "
        "GROUP BY to_folder ORDER BY n DESC LIMIT 15", (run_id,))]
    top_senders = [dict(r) for r in conn.execute(
        "SELECT m.sender_smtp, COUNT(*) n FROM events e JOIN messages m "
        "ON m.mailbox=e.mailbox AND m.message_key=e.message_key WHERE e.run_id=? "
        "GROUP BY m.sender_smtp ORDER BY n DESC LIMIT 10", (run_id,))]
    return {"run": dict(run), "actions": by_action, "top_destination_folders": by_dest, "top_senders": top_senders}


# ---- recording ----------------------------------------------------------

def _upsert_message(conn, mailbox: str, m: dict, run_id: int | None) -> None:
    t = now()
    conn.execute(
        """INSERT INTO messages(mailbox, message_key, entry_id, conversation_id, received_at, sender_name,
               sender_smtp, subject, folder, categories, has_attachments, size_bytes,
               first_logged_at, last_logged_at, last_run_id)
           VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
           ON CONFLICT(mailbox, message_key) DO UPDATE SET
               entry_id=excluded.entry_id, conversation_id=excluded.conversation_id,
               received_at=excluded.received_at, sender_name=excluded.sender_name,
               sender_smtp=excluded.sender_smtp, subject=excluded.subject, folder=excluded.folder,
               categories=excluded.categories, has_attachments=excluded.has_attachments,
               size_bytes=excluded.size_bytes, last_logged_at=excluded.last_logged_at,
               last_run_id=COALESCE(excluded.last_run_id, messages.last_run_id)""",
        (mailbox, m["message_key"], m.get("entry_id"), m.get("conversation_id"), m.get("received_at"),
         m.get("sender_name"), (m.get("sender_smtp") or None), m.get("subject"), m.get("folder"),
         ", ".join(m.get("categories") or []), int(bool(m.get("has_attachments"))), m.get("size_bytes"),
         t, t, run_id),
    )


def _refresh_aggregates(conn, senders: set[str], conversations: set[str]) -> None:
    """Recompute the machine-maintained columns. Manual columns are not touched."""
    for s in senders:
        conn.execute("INSERT OR IGNORE INTO contacts(sender_smtp) VALUES (?)", (s,))
        conn.execute(
            """UPDATE contacts SET
                 display_name=(SELECT sender_name FROM messages WHERE sender_smtp=? ORDER BY received_at DESC LIMIT 1),
                 first_seen=(SELECT MIN(received_at) FROM messages WHERE sender_smtp=?),
                 last_seen=(SELECT MAX(received_at) FROM messages WHERE sender_smtp=?),
                 message_count=(SELECT COUNT(*) FROM messages WHERE sender_smtp=?)
               WHERE sender_smtp=?""", (s, s, s, s, s))
    for c in conversations:
        conn.execute("INSERT OR IGNORE INTO threads(conversation_id) VALUES (?)", (c,))
        conn.execute(
            """UPDATE threads SET
                 subject=(SELECT subject FROM messages WHERE conversation_id=? ORDER BY received_at DESC LIMIT 1),
                 first_seen=(SELECT MIN(received_at) FROM messages WHERE conversation_id=?),
                 last_seen=(SELECT MAX(received_at) FROM messages WHERE conversation_id=?),
                 message_count=(SELECT COUNT(*) FROM messages WHERE conversation_id=?)
               WHERE conversation_id=?""", (c, c, c, c, c))


def record_messages(conn, mailbox: str, summaries: list[dict], run_id: int | None = None) -> dict:
    """Save what we know about these messages (a 'scan'). Safe to repeat: same message = same row."""
    senders, convs = set(), set()
    for m in summaries:
        _upsert_message(conn, mailbox, m, run_id)
        if m.get("sender_smtp"):
            senders.add(m["sender_smtp"])
        if m.get("conversation_id"):
            convs.add(m["conversation_id"])
    _refresh_aggregates(conn, senders, convs)
    conn.commit()
    return {"messages_recorded": len(summaries), "contacts_touched": len(senders), "threads_touched": len(convs)}


def record_event(conn, mailbox: str, run_id: int | None, action: str, before: dict, after: dict | None,
                 to_folder: str | None = None, detail: str | None = None) -> None:
    """Remember something we did, and refresh the message's row to its new state."""
    state = after or before
    _upsert_message(conn, mailbox, {**state, "message_key": before["message_key"]}, run_id)
    conn.execute(
        "INSERT INTO events(at, run_id, mailbox, message_key, action, from_folder, to_folder, detail) "
        "VALUES (?,?,?,?,?,?,?,?)",
        (now(), run_id, mailbox, before["message_key"], action, before.get("folder"),
         to_folder or (state or {}).get("folder"), detail))
    _refresh_aggregates(conn, {s for s in [state.get("sender_smtp")] if s},
                        {c for c in [state.get("conversation_id")] if c})
    conn.commit()


def record_review_event(conn, mailbox: str, run_id: int | None, action: str, folder: str | None,
                        original_message_key: str | None = None, from_folder: str | None = None,
                        detail: str | None = None) -> None:
    """Remember a draft written in the review folder. Only the events table: no messages row, no rollups.

    `detail` must be non-content text (entry-id prefix, recipient count, field NAMES) - never subject,
    body or addresses. create/edit have no original message, so their message_key is NULL."""
    conn.execute(
        "INSERT INTO events(at, run_id, mailbox, message_key, action, from_folder, to_folder, detail) "
        "VALUES (?,?,?,?,?,?,?,?)",
        (now(), run_id, mailbox, original_message_key, action, from_folder, folder, detail))
    conn.commit()


# ---- manual annotation --------------------------------------------------

def set_manual(conn, table: str, key: str, fields: dict) -> dict:
    """Set the hand-entered columns for one contact or thread.

    A key with no record yet is created. The result has "record_created": true when that happened, so the caller
    can tell the user (a typo in an address or ID would otherwise quietly make a record with no mail behind it).
    """
    if table not in MANUAL_COLUMNS:
        raise TriageError(f"Only {sorted(MANUAL_COLUMNS)} have hand-entered columns.")
    allowed = MANUAL_COLUMNS[table]
    unknown = [k for k in fields if k not in allowed]
    if unknown:
        raise TriageError(f"Unknown field(s) {unknown}. Allowed for {table}: {list(allowed)}.")
    if not key:
        raise TriageError("A key (sender address or conversation id) is required.")
    key = key.strip().lower() if table == "contacts" else key.strip()
    kc = KEY_COLUMN[table]
    created = conn.execute(f"INSERT OR IGNORE INTO {table}({kc}) VALUES (?)", (key,)).rowcount > 0
    for col, val in fields.items():
        conn.execute(f"UPDATE {table} SET {col}=? WHERE {kc}=?", (val, key))
    conn.commit()
    row = dict(conn.execute(f"SELECT * FROM {table} WHERE {kc}=?", (key,)).fetchone())
    row["record_created"] = created
    return row


# ---- read-only querying (for skills) -----------------------------------

_ALLOWED_ACTIONS = {sqlite3.SQLITE_SELECT, sqlite3.SQLITE_READ, sqlite3.SQLITE_FUNCTION}


def _authorizer(action, *_):
    return sqlite3.SQLITE_OK if action in _ALLOWED_ACTIONS else sqlite3.SQLITE_DENY


def query_readonly(path: Path, sql: str, max_rows: int = 500) -> dict:
    """Run one SELECT. Two independent locks keep it from changing anything:
    the connection is opened read-only, and SQLite is told to deny anything but reading."""
    path = Path(path)
    if not path.exists():
        raise TriageError("No statistics database yet. Nothing has been logged.")
    max_rows = max(1, min(max_rows, 5000))
    conn = sqlite3.connect(f"{path.resolve().as_uri()}?mode=ro", uri=True)
    conn.row_factory = sqlite3.Row
    conn.set_authorizer(_authorizer)
    try:
        cur = conn.execute(sql)
        rows = cur.fetchmany(max_rows + 1)
        cols = [d[0] for d in (cur.description or [])]
    except sqlite3.Error as e:
        raise TriageError(f"QUERY_REFUSED_OR_FAILED: only a single SELECT is allowed. ({e})") from e
    finally:
        conn.close()
    return {"columns": cols, "rows": [list(r) for r in rows[:max_rows]], "truncated": len(rows) > max_rows}


# ---- spreadsheet round-trip --------------------------------------------

def export_csv(conn, table: str, path: Path) -> dict:
    if table not in EXPORTABLE:
        raise TriageError(f"table must be one of {list(EXPORTABLE)}")
    rows = conn.execute(f"SELECT * FROM {table}").fetchall()
    cols = rows[0].keys() if rows else [r[1] for r in conn.execute(f"PRAGMA table_info({table})")]
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        # utf-8-sig so Excel shows accented characters correctly
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(cols)
            for r in rows:
                w.writerow(list(r))
    except OSError as e:
        raise TriageError(f"Could not write {path} (is it open in Excel?): {e}") from e
    return {"table": table, "rows": len(rows), "path": str(path)}


def import_csv(conn, table: str, path: Path) -> dict:
    """Read hand edits back in. ONLY the hand-entered columns are applied; all other columns are ignored."""
    if table not in MANUAL_COLUMNS:
        raise TriageError(f"Only {sorted(MANUAL_COLUMNS)} can be imported.")
    kc = KEY_COLUMN[table]
    manual = MANUAL_COLUMNS[table]
    try:
        with open(path, newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            if kc not in (reader.fieldnames or []):
                raise TriageError(f"The CSV must have a '{kc}' column.")
            present = [c for c in manual if c in reader.fieldnames]
            updated = 0
            for row in reader:
                key = (row.get(kc) or "").strip()
                if not key:
                    continue
                # An empty cell means "no value": store NULL, not ''.
                set_manual(conn, table, key, {c: (row[c] if row[c] not in (None, "") else None) for c in present})
                updated += 1
    except OSError as e:
        raise TriageError(f"Could not read {path}: {e}") from e
    return {"table": table, "rows_applied": updated, "columns_applied": present}
