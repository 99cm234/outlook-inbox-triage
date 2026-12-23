import sqlite3

import pytest

from outlook_inbox_triage import stats
from outlook_inbox_triage.errors import TriageError


def msg(key="<a@x>", sender="alice@example.com", conv="c1", subject="Hi", folder="\\\\Me\\Inbox", when="2026-12-01T09:00:00+00:00"):
    return dict(message_key=key, entry_id="e-" + key, conversation_id=conv, received_at=when, sender_name="Alice",
                sender_smtp=sender, subject=subject, folder=folder, categories=[], has_attachments=False, size_bytes=1)


@pytest.fixture
def db(tmp_path):
    conn = stats.open_db(tmp_path / "t.db")
    yield conn
    conn.close()


def test_recording_is_repeatable(db):
    for _ in range(3):
        stats.record_messages(db, "Me", [msg()])
    assert db.execute("SELECT COUNT(*) FROM messages").fetchone()[0] == 1
    assert db.execute("SELECT message_count FROM contacts").fetchone()[0] == 1
    assert db.execute("SELECT message_count FROM threads").fetchone()[0] == 1


def test_contact_and_thread_rollups(db):
    stats.record_messages(db, "Me", [msg("<1>", when="2026-12-01T09:00:00+00:00"), msg("<2>", when="2026-12-03T09:00:00+00:00")])
    c = dict(db.execute("SELECT * FROM contacts").fetchone())
    assert c["message_count"] == 2 and c["first_seen"].startswith("2026-12-01") and c["last_seen"].startswith("2026-12-03")


def test_hand_entered_columns_survive_automatic_updates(db):
    stats.record_messages(db, "Me", [msg()])
    stats.set_manual(db, "contacts", "Alice@Example.com", {"notes": "my boss", "priority": "high"})
    stats.set_manual(db, "threads", "c1", {"status": "waiting on them"})
    stats.record_messages(db, "Me", [msg("<2>")])  # automatic refresh
    c = dict(db.execute("SELECT * FROM contacts").fetchone())
    t = dict(db.execute("SELECT * FROM threads").fetchone())
    assert c["notes"] == "my boss" and c["priority"] == "high" and c["message_count"] == 2
    assert t["status"] == "waiting on them"


def test_set_manual_rejects_machine_columns_and_bad_tables(db):
    with pytest.raises(TriageError):
        stats.set_manual(db, "contacts", "a@b.c", {"message_count": 99})
    with pytest.raises(TriageError):
        stats.set_manual(db, "messages", "x", {"notes": "y"})


def test_set_manual_can_create_a_contact_before_any_mail_is_seen(db):
    stats.set_manual(db, "contacts", "new@person.com", {"notes": "met at conference"})
    assert db.execute("SELECT notes FROM contacts").fetchone()[0] == "met at conference"


def test_events_and_run_summary(db):
    rid = stats.start_run(db, "Me", since="2026-12-01")
    before, after = msg(), msg(folder="\\\\Me\\Receipts")
    stats.record_event(db, "Me", rid, "move", before, after, to_folder="\\\\Me\\Receipts")
    stats.record_event(db, "Me", rid, "categorize", after, after, detail="Red")
    summary = stats.finish_run(db, rid)
    assert summary["actions"] == {"move": 1, "categorize": 1}
    assert summary["top_destination_folders"][0]["to_folder"].endswith("Receipts")
    assert summary["top_senders"][0]["sender_smtp"] == "alice@example.com"
    assert db.execute("SELECT folder FROM messages").fetchone()[0].endswith("Receipts")  # row follows the mail
    assert stats.last_run(db, "Me")["run_id"] == rid and stats.last_run(db, "Other") is None


def test_query_readonly_allows_select(db, tmp_path):
    stats.record_messages(db, "Me", [msg()])
    r = stats.query_readonly(tmp_path / "t.db", "SELECT sender_smtp, COUNT(*) n FROM messages GROUP BY 1")
    assert r["columns"] == ["sender_smtp", "n"] and r["rows"] == [["alice@example.com", 1]] and not r["truncated"]


@pytest.mark.parametrize("sql", [
    "DELETE FROM messages",
    "UPDATE contacts SET notes='x'",
    "INSERT INTO contacts(sender_smtp) VALUES ('x')",
    "DROP TABLE messages",
    "PRAGMA journal_mode=DELETE",
    "ATTACH DATABASE 'x.db' AS x",
    "SELECT 1; DELETE FROM messages",
    "CREATE TABLE z(a)",
])
def test_query_readonly_refuses_everything_but_select(db, tmp_path, sql):
    stats.record_messages(db, "Me", [msg()])
    with pytest.raises(TriageError):
        stats.query_readonly(tmp_path / "t.db", sql)
    assert db.execute("SELECT COUNT(*) FROM messages").fetchone()[0] == 1


def test_query_row_cap(db, tmp_path):
    stats.record_messages(db, "Me", [msg(f"<{i}>", sender=f"s{i}@x.com", conv=f"c{i}") for i in range(10)])
    r = stats.query_readonly(tmp_path / "t.db", "SELECT * FROM messages", max_rows=4)
    assert len(r["rows"]) == 4 and r["truncated"]


def test_query_without_database(tmp_path):
    with pytest.raises(TriageError, match="No statistics database"):
        stats.query_readonly(tmp_path / "missing.db", "SELECT 1")


def test_csv_round_trip_only_applies_hand_columns(db, tmp_path):
    stats.record_messages(db, "Me", [msg()])
    path = tmp_path / "contacts.csv"
    assert stats.export_csv(db, "contacts", path)["rows"] == 1
    text = path.read_text(encoding="utf-8-sig").replace("alice@example.com,Alice", "alice@example.com,TAMPERED")
    # simulate a person editing notes in Excel and also messing with a machine column
    lines = text.splitlines()
    header = lines[0].split(",")
    row = lines[1].split(",")
    row[header.index("notes")] = "very important"
    row[header.index("message_count")] = "999"
    path.write_text("\n".join([lines[0], ",".join(row)]), encoding="utf-8-sig")
    stats.import_csv(db, "contacts", path)
    c = dict(db.execute("SELECT * FROM contacts").fetchone())
    assert c["notes"] == "very important" and c["message_count"] == 1 and c["display_name"] == "Alice"


def test_import_stores_empty_cells_as_null(db, tmp_path):
    stats.record_messages(db, "Me", [msg()])
    path = tmp_path / "contacts.csv"
    stats.export_csv(db, "contacts", path)
    stats.import_csv(db, "contacts", path)
    c = dict(db.execute("SELECT * FROM contacts").fetchone())
    assert c["notes"] is None and c["tags"] is None


def test_import_needs_key_column_and_known_table(db, tmp_path):
    p = tmp_path / "bad.csv"
    p.write_text("notes\nx\n", encoding="utf-8")
    with pytest.raises(TriageError, match="sender_smtp"):
        stats.import_csv(db, "contacts", p)
    with pytest.raises(TriageError):
        stats.import_csv(db, "messages", p)


def test_database_holds_no_message_bodies(db):
    cols = {r[1] for t in ("messages", "events") for r in db.execute(f"PRAGMA table_info({t})")}
    assert not ({"body", "html", "attachment"} & cols)


def test_review_events_are_events_only_and_counted_by_finish_run(db):
    rid = stats.start_run(db, "Me")
    stats.record_review_event(db, "Me", rid, "review_create", "\\\\Me\\_ToReview", detail="entry=abc; recipients=2")
    stats.record_review_event(db, "Me", rid, "review_reply", "\\\\Me\\_ToReview", original_message_key="<k@x>",
                              from_folder="\\\\Me\\Inbox", detail="entry=def; recipients=1")
    assert db.execute("SELECT COUNT(*) FROM messages").fetchone()[0] == 0
    assert db.execute("SELECT COUNT(*) FROM contacts").fetchone()[0] == 0
    rows = [dict(r) for r in db.execute("SELECT * FROM events ORDER BY event_id")]
    assert rows[0]["message_key"] is None and rows[1]["message_key"] == "<k@x>" and rows[1]["from_folder"].endswith("Inbox")
    summary = stats.finish_run(db, rid)
    assert summary["actions"] == {"review_create": 1, "review_reply": 1}
    assert summary["top_destination_folders"] == [] and summary["top_senders"] == []
