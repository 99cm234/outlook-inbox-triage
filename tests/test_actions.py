import pytest

from outlook_inbox_triage import actions
from outlook_inbox_triage.errors import TriageError
from outlook_inbox_triage.outlook import Session
from tests.fakes import FakeMail


def test_move_changes_folder_and_returns_new_id(world):
    ns, personal, _ = world
    m = FakeMail(personal.inbox)
    old = m.EntryID
    r = actions.move_mail(Session(ns), personal, old, "Receipts")
    assert r["moved"] and r["new_entry_id"] != old
    assert m.Parent.Name == "Receipts" and m not in personal.inbox._items
    assert r["to_folder"].endswith("Receipts")


def test_move_to_deleted_items_is_refused_and_nothing_changes(world):
    ns, personal, _ = world
    m = FakeMail(personal.inbox)
    old = m.EntryID
    for target in ("deleted", "junk", "outbox", "drafts"):
        with pytest.raises(TriageError, match="REFUSED"):
            actions.move_mail(Session(ns), personal, old, target)
    assert m.Parent is personal.inbox and m.EntryID == old


def test_move_to_same_folder_is_a_noop(world):
    ns, personal, _ = world
    m = FakeMail(personal.inbox)
    r = actions.move_mail(Session(ns), personal, m.EntryID, "inbox")
    assert r["moved"] is False and m.Parent is personal.inbox


def test_move_between_mailboxes_needs_explicit_target_store(world):
    ns, personal, shared = world
    m = FakeMail(personal.inbox)
    r = actions.move_mail(Session(ns), personal, m.EntryID, "inbox", target_store=shared)
    assert m.Parent is shared.inbox and r["moved"]


def test_cross_mailbox_move_still_blocks_deleted_items_there(world):
    ns, personal, shared = world
    m = FakeMail(personal.inbox)
    with pytest.raises(TriageError, match="REFUSED"):
        actions.move_mail(Session(ns), personal, m.EntryID, "deleted", target_store=shared)


def test_copy_leaves_original_in_place(world):
    ns, personal, _ = world
    m = FakeMail(personal.inbox, subject="keep me")
    r = actions.copy_mail(Session(ns), personal, m.EntryID, "Receipts")
    assert m.Parent is personal.inbox
    receipts = Session(ns).resolve_folder("Receipts", personal)
    assert [i.Subject for i in receipts._items] == ["keep me"]
    assert r["new_entry_id"] != m.EntryID
    assert len(personal.inbox._items) == 1  # no stray duplicate left behind


def test_copy_to_blocked_folder_leaves_no_duplicate(world):
    ns, personal, _ = world
    FakeMail(personal.inbox)
    mid = personal.inbox._items[0].EntryID
    with pytest.raises(TriageError, match="REFUSED"):
        actions.copy_mail(Session(ns), personal, mid, "deleted")
    assert len(personal.inbox._items) == 1 and not personal.deleted._items


def test_copy_into_same_folder_refused(world):
    ns, personal, _ = world
    m = FakeMail(personal.inbox)
    with pytest.raises(TriageError, match="duplicate"):
        actions.copy_mail(Session(ns), personal, m.EntryID, "inbox")


def test_categories_add_replace_remove(world):
    ns, personal, _ = world
    m = FakeMail(personal.inbox, categories="Red")
    s = Session(ns)
    r = actions.set_categories(s, personal, m.EntryID, ["Follow up"], "add")
    assert r["categories_after"] == ["Red", "Follow up"] and m.Categories == "Red, Follow up" and m.saved == 1
    actions.set_categories(s, personal, m.EntryID, ["Blue"], "replace")
    assert m.Categories == "Blue"
    actions.set_categories(s, personal, m.EntryID, ["blue"], "remove")
    assert m.Categories == ""
    with pytest.raises(TriageError):
        actions.set_categories(s, personal, m.EntryID, ["x"], "wipe")


def test_wrong_mailbox_cannot_be_acted_on(world):
    ns, personal, shared = world
    m = FakeMail(personal.inbox)
    with pytest.raises(TriageError, match="WRONG_MAILBOX"):
        actions.move_mail(Session(ns), shared, m.EntryID, "inbox")
