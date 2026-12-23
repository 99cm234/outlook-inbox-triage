"""Drives the real MCP tools end to end against the pretend Outlook."""
import asyncio
import json

import pytest

from outlook_inbox_triage import server
from outlook_inbox_triage.comworker import InlineWorker
from outlook_inbox_triage.config import Config
from outlook_inbox_triage.outlook import Session
from tests.fakes import FakeMail, days_ago

# The four review_* tools are deliberately not listed here: they exist only when review is enabled, so
# tests/test_review_server.py checks them on a fresh server via server.register_review_tools.
EXPECTED_TOOLS = {
    "list_mailboxes", "list_folders", "list_mail", "read_mail",
    "move_mail", "copy_mail", "set_categories", "apply_plan", "apply_to_matching",
    "start_run", "finish_run", "log_scan",
    "set_contact_info", "set_thread_info", "query_stats", "export_stats_csv", "import_stats_csv",
}


@pytest.fixture
def wired(world, tmp_path):
    ns, personal, shared = world
    server.app.config = Config(db_path=tmp_path / "triage.db", log_dir=tmp_path / "log")
    server.app.worker = InlineWorker()
    server.app.session_factory = lambda: Session(ns)
    server.app.reset_session()
    return ns, personal, shared


def call(name, **args):
    result = asyncio.run(server.mcp.call_tool(name, args))
    return json.loads(result.content[0].text)


def test_exact_tool_list_is_what_we_expect():
    names = {t.name for t in asyncio.run(server.mcp.list_tools())}
    assert names == EXPECTED_TOOLS


def test_every_tool_that_touches_mail_requires_a_mailbox():
    tools = {t.name: t for t in asyncio.run(server.mcp.list_tools())}
    for name in ("list_folders", "list_mail", "read_mail", "move_mail", "copy_mail", "set_categories",
                 "apply_plan", "apply_to_matching", "start_run", "log_scan"):
        assert "mailbox" in tools[name].input_schema["required"], name


def test_list_mailboxes_reports_holding_folder(wired):
    out = call("list_mailboxes")
    by_name = {m["name"]: m for m in out["mailboxes"]}
    assert by_name["Me (personal)"]["delete_folder_exists"] is True
    assert by_name["Team Inbox"]["delete_folder_exists"] is False
    assert by_name["Me (personal)"]["email"] == "me@example.com"


def test_missing_mailbox_is_an_error_not_a_default(wired):
    assert "required" in call("list_mail", mailbox="")["error"]


def test_allow_list_blocks_other_mailboxes(wired):
    server.app.config = Config(db_path=server.app.config.db_path, allowed_mailboxes=frozenset({"me@example.com"}))
    assert "allowed list" in call("list_mail", mailbox="Team Inbox")["error"]
    assert "items" in call("list_mail", mailbox="me@example.com")


def test_full_daily_flow(wired):
    ns, personal, _ = wired
    a = FakeMail(personal.inbox, subject="Invoice 7", sender_addr="billing@vendor.com", received=days_ago(1), conversation_id="cv-a")
    b = FakeMail(personal.inbox, subject="Newsletter", sender_addr="news@spam.com", received=days_ago(2), conversation_id="cv-b")
    c = FakeMail(personal.inbox, subject="Hi", sender_addr="pal@friend.com", received=days_ago(3), conversation_id="cv-c")

    listing = call("list_mail", mailbox="Me (personal)", limit=10)
    assert listing["count"] == 3 and not listing["truncated"] and listing["mailbox"] == "Me (personal)"

    run = call("start_run", mailbox="Me (personal)", note="test")
    rid = run["run_id"]
    plan = [
        {"action": "move", "entry_id": a.EntryID, "folder": "Receipts"},
        {"action": "move", "entry_id": b.EntryID, "folder": "_ToDelete"},
        {"action": "categorize", "entry_id": c.EntryID, "categories": ["Follow up"]},
        {"action": "move", "entry_id": c.EntryID, "folder": "Deleted Items"},   # must be refused
        {"action": "explode", "entry_id": c.EntryID},                           # unknown action
    ]
    res = call("apply_plan", mailbox="Me (personal)", actions_list=plan, run_id=rid)
    assert (res["requested"], res["succeeded"], res["failed"]) == (5, 3, 2)
    assert "REFUSED" in res["results"][3]["error"] and "Unknown action" in res["results"][4]["error"]
    assert a.Parent.Name == "Receipts" and b.Parent.Name == "_ToDelete" and c.Parent is personal.inbox
    assert c.Categories == "Follow up" and not personal.deleted._items

    summary = call("finish_run", run_id=rid)
    assert summary["actions"] == {"move": 2, "categorize": 1}

    q = call("query_stats", sql="SELECT sender_smtp FROM contacts ORDER BY sender_smtp")
    assert [r[0] for r in q["rows"]] == ["billing@vendor.com", "news@spam.com", "pal@friend.com"]
    assert "error" in call("query_stats", sql="DELETE FROM contacts")

    note = call("set_contact_info", sender_smtp="billing@vendor.com", notes="pays net-30", priority="low")
    assert note["notes"] == "pays net-30"
    assert note["record_created"] is False
    made = call("set_contact_info", sender_smtp="new@vendor.com", notes="x")
    assert made["notes"] == "x" and made["record_created"] is True
    again = call("start_run", mailbox="Me (personal)")
    assert again["previous_run"]["run_id"] == rid


def test_read_mail_gives_text_recipients_attachments(wired):
    _, personal, _ = wired
    m = FakeMail(personal.inbox, attachments=2)
    out = call("read_mail", mailbox="Me (personal)", entry_id=m.EntryID, max_body_chars=10)
    assert out["body_truncated"] and len(out["body"]) == 10
    assert out["recipients"][0]["smtp"] == "me@example.com" and len(out["attachments"]) == 2 and out["has_attachments"]


def test_log_scan_records_without_changing_mail(wired):
    _, personal, _ = wired
    FakeMail(personal.inbox)
    out = call("log_scan", mailbox="Me (personal)")
    assert out["messages_recorded"] == 1 and len(personal.inbox._items) == 1


def test_stats_failure_does_not_hide_a_completed_move(wired, tmp_path):
    _, personal, _ = wired
    m = FakeMail(personal.inbox)
    server.app.config = Config(db_path=tmp_path, log_dir=tmp_path)  # a folder, not a file: opening the DB fails
    out = call("move_mail", mailbox="Me (personal)", entry_id=m.EntryID, target_folder="Receipts")
    assert out["ok"] and "stats_warning" in out and m.Parent.Name == "Receipts"


def test_apply_plan_batch_limit(wired):
    server.app.config = Config(db_path=server.app.config.db_path, max_batch=2)
    out = call("apply_plan", mailbox="Me (personal)", actions_list=[{"action": "move"}] * 3)
    assert "safety limit" in out["error"]
