"""The folder tools as Claude sees them: the off switch, logging, refusals."""
import asyncio
import json
import logging

import pytest

from outlook_inbox_triage import server, stats
from outlook_inbox_triage.comworker import InlineWorker
from outlook_inbox_triage.config import Config, load_config
from outlook_inbox_triage.outlook import Session
from tests.fakes import FakeMail

LOGGER = "outlook_inbox_triage"
ME = "Me (personal)"


@pytest.fixture
def fw(world, tmp_path, monkeypatch, caplog):
    ns, personal, _shared = world
    monkeypatch.setattr(server.app, "config", Config(db_path=tmp_path / "t.db", log_dir=tmp_path / "log",
                                                     folders_enabled=True))
    monkeypatch.setattr(server.app, "worker", InlineWorker())
    monkeypatch.setattr(server.app, "session_factory", lambda: Session(ns))
    server.app.reset_session()
    fresh = server._Server("folder-test")
    server.register_folder_tools(fresh, server.app)
    caplog.set_level(logging.INFO, logger=LOGGER)
    return fresh, personal, tmp_path / "t.db"


def call(srv, tool, **args):
    return json.loads(asyncio.run(srv.call_tool(tool, args)).content[0].text)


def lines(caplog):
    return [r.getMessage() for r in caplog.records if r.name == LOGGER]


def test_tools_are_only_attached_when_enabled():
    for env, expected in (({}, set()), ({"OUTLOOK_INBOX_TRIAGE_FOLDERS_ENABLED": "false"}, set()),
                          ({"OUTLOOK_INBOX_TRIAGE_FOLDERS_ENABLED": "true"}, set(server.FOLDER_TOOLS))):
        fresh, a = server._Server("t"), server.App()
        a.config = load_config(env)
        server.register_folder_tools_if_enabled(fresh, a)
        assert {t.name for t in asyncio.run(fresh.list_tools())} == expected


def test_instructions_mention_folders_only_when_enabled():
    assert "create_folder" not in server._instructions(Config())
    assert "create_folder" in server._instructions(Config(folders_enabled=True))


def test_every_folder_tool_requires_a_mailbox(fw):
    for t in asyncio.run(fw[0].list_tools()):
        assert "mailbox" in t.input_schema["required"], t.name
        assert "_ToReview" in t.description and "delete" in t.description.lower()


def test_create_and_move_are_logged_and_recorded(fw, caplog):
    srv, personal, db = fw
    out = call(srv, "create_folder", mailbox=ME, parent="_ToReview", name="Invoices")
    assert out["created"] is True
    out = call(srv, "move_folder", mailbox=ME, folder="_ToReview/Invoices", new_parent="_ToDelete")
    assert out["moved"] is True
    text = "\n".join(lines(caplog))
    assert "folder_create" in text and "folder_move" in text
    conn = stats.open_db(db)
    try:
        rows = [dict(r) for r in conn.execute("SELECT * FROM events ORDER BY event_id")]
    finally:
        conn.close()
    assert [r["action"] for r in rows] == ["folder_create", "folder_move"]
    assert rows[1]["from_folder"].endswith("_ToReview\\Invoices") and rows[1]["to_folder"].endswith("_ToDelete\\Invoices")


def test_a_refusal_is_returned_and_logged_as_refused(fw, caplog):
    srv, personal, _db = fw
    out = call(srv, "create_folder", mailbox=ME, parent="inbox", name="X")
    assert out["error"].startswith("REFUSED:")
    assert any(l.startswith("REFUSED tool=create_folder") for l in lines(caplog))


def test_drafts_confirmation_round_trip(fw):
    srv, personal, _db = fw
    call(srv, "create_folder", mailbox=ME, parent="_ToReview", name="D")
    inner = next(f for f in personal.root._folders if f.Name == "_ToReview")._folders[-1]
    FakeMail(inner, "draft", sent=False)
    first = call(srv, "move_folder", mailbox=ME, folder="_ToReview/D", new_parent="_ToDelete")
    assert "confirm_unsent=true" in first["error"]
    second = call(srv, "move_folder", mailbox=ME, folder="_ToReview/D", new_parent="_ToDelete", confirm_unsent=True)
    assert second["moved"] is True and second["unsent_items_carried"] == 1


def test_mailbox_allow_list_still_applies(fw, monkeypatch):
    srv, _p, _db = fw
    monkeypatch.setattr(server.app, "config", Config(folders_enabled=True, allowed_mailboxes=frozenset({"team@example.com"})))
    assert "not on the allowed list" in call(srv, "create_folder", mailbox=ME, parent="_ToReview", name="X")["error"]
