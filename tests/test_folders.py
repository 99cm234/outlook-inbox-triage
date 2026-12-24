"""The folder tools: create and move folders only inside the delete and review folders, within limits."""
import pytest

from outlook_inbox_triage import actions, folders
from outlook_inbox_triage.config import Config
from outlook_inbox_triage.errors import TriageError
from outlook_inbox_triage.outlook import Session
from tests.fakes import ADDED_FOLDERS, MOVED_FOLDERS, FakeMail

CFG = Config(folders_enabled=True)


@pytest.fixture
def env(world):
    ns, personal, shared = world
    review = next(f for f in personal.root._folders if f.Name == "_ToReview")
    delete = next(f for f in personal.root._folders if f.Name == "_ToDelete")
    return Session(ns), personal, review, delete, shared


def fill(folder, n, sent=True):
    return [FakeMail(folder, f"m{i}", sent=sent) for i in range(n)]


def create(env, parent, name, cfg=CFG):
    s, store = env[0], env[1]
    return folders.create_folder(s, store, cfg, parent, name)


def move(env, folder, new_parent, cfg=CFG, confirm=False):
    s, store = env[0], env[1]
    return folders.move_folder(s, store, cfg, folder, new_parent, confirm)


def refused(excinfo, *words):
    text = str(excinfo.value)
    assert text.startswith("REFUSED:"), text
    for w in words:
        assert w.lower() in text.lower(), text


# ---- the off switch ----------------------------------------------------------

def test_off_by_default_and_nothing_is_created(env):
    with pytest.raises(TriageError) as e:
        create(env, "_ToReview", "Invoices", cfg=Config())
    refused(e, "switched off", "FOLDERS_ENABLED")
    with pytest.raises(TriageError) as e:
        move(env, "_ToReview/x", "_ToDelete", cfg=Config())
    refused(e, "switched off")
    assert not ADDED_FOLDERS and not MOVED_FOLDERS


# ---- create ------------------------------------------------------------------

def test_create_inside_review_and_delete_folders(env):
    for parent in ("_ToReview", "_ToDelete"):
        out = create(env, parent, "Invoices")
        assert out["created"] and out["path"].endswith(f"{parent}\\Invoices") and out["depth"] == 1
        assert out["entry_id"] and "warning" not in out
    assert len(ADDED_FOLDERS) == 2 and all(f.DefaultItemType == 0 for f in ADDED_FOLDERS)


def test_create_nested_by_path(env):
    create(env, "_ToReview", "Invoices")
    out = create(env, "_ToReview/Invoices", "2026")
    assert out["depth"] == 2


@pytest.mark.parametrize("parent", ["inbox", "Inbox/Clients", "Receipts", "deleted", "sent", "drafts", "junk",
                                    "outbox"])
def test_create_outside_the_sandbox_is_refused(env, parent):
    with pytest.raises(TriageError) as e:
        create(env, parent, "Sneaky")
    refused(e, "outside")
    assert not ADDED_FOLDERS


def test_create_needs_a_parent(env):
    for bad in ("", "  "):
        with pytest.raises(TriageError, match="parent is required"):
            create(env, bad, "X")
    assert not ADDED_FOLDERS


@pytest.mark.parametrize("name", ["", "   ", "a/b", "a\\b", "x:y", "q?", "a" * 65, ".hidden", "trail.", "line\nbreak",
                                  "Recoverable Items", "Deletions"])
def test_bad_names_are_refused(env, name):
    with pytest.raises(TriageError) as e:
        create(env, "_ToReview", name)
    assert "required" in str(e.value) or str(e.value).startswith("REFUSED:")
    assert not ADDED_FOLDERS


def test_duplicate_sibling_is_refused_ignoring_case(env):
    create(env, "_ToReview", "Invoices")
    with pytest.raises(TriageError) as e:
        create(env, "_ToReview", "invoices")
    refused(e, "already has a folder")
    assert len(ADDED_FOLDERS) == 1


def test_depth_limit(env):
    create(env, "_ToReview", "a")
    create(env, "_ToReview/a", "b")
    create(env, "_ToReview/a/b", "c")                 # three levels below _ToReview: allowed
    with pytest.raises(TriageError) as e:
        create(env, "_ToReview/a/b/c", "d")
    refused(e, "levels deep")
    assert len(ADDED_FOLDERS) == 3


def test_children_limit(env):
    cfg = Config(folders_enabled=True, folders_max_children=2)
    create(env, "_ToReview", "a", cfg)
    create(env, "_ToReview", "b", cfg)
    with pytest.raises(TriageError) as e:
        create(env, "_ToReview", "c", cfg)
    refused(e, "already has 2 subfolders")


def test_no_sandbox_folders_means_no_folder_powers(env):
    s, _p, _r, _d, shared = env
    with pytest.raises(TriageError) as e:
        folders.create_folder(s, shared, CFG, "Inbox", "X")
    refused(e, "neither", "_ToDelete")
    assert not ADDED_FOLDERS


def test_a_root_configured_as_a_dangerous_folder_is_refused(env):
    for bad in ("Inbox", "Deleted Items", "Sent Items"):
        cfg = Config(folders_enabled=True, delete_folder=bad)
        with pytest.raises(TriageError) as e:
            create(env, "_ToReview", "X", cfg)
        refused(e, "will not use it" if bad in ("Inbox", "Sent Items") else "cannot be used")
    assert not ADDED_FOLDERS


def test_outlook_failure_is_a_clear_error(env, monkeypatch):
    review = env[2]
    monkeypatch.setattr(type(review.Folders), "Add", lambda self, *a: (_ for _ in ()).throw(RuntimeError("boom")))
    with pytest.raises(TriageError, match="FOLDER_FAILED.*Nothing was changed"):
        create(env, "_ToReview", "X")


def test_non_mail_result_gets_a_warning(env, monkeypatch):
    real = type(env[2].Folders).Add
    monkeypatch.setattr(type(env[2].Folders), "Add", lambda self, name, kind=None: real(self, name, 99))
    assert "warning" in create(env, "_ToReview", "Odd")


# ---- move --------------------------------------------------------------------

def test_move_within_a_root_carries_the_mail(env):
    _s, _p, review, _d, _sh = env
    create(env, "_ToReview", "Invoices")
    create(env, "_ToReview", "Archive")
    inv = next(f for f in review._folders if f.Name == "Invoices")
    fill(inv, 3)
    old_id = inv.EntryID
    out = move(env, "_ToReview/Invoices", "_ToReview/Archive")
    assert out["moved"] and out["to_path"].endswith("_ToReview\\Archive\\Invoices")
    assert out["messages_carried"] == 3 and out["unsent_items_carried"] == 0
    assert out["entry_id"] and out["entry_id"] != old_id      # the new id is reported
    assert len(MOVED_FOLDERS) == 1


def test_move_across_the_two_roots(env):
    create(env, "_ToReview", "Newsletters")
    out = move(env, "_ToReview/Newsletters", "_ToDelete")
    assert out["moved"] and out["to_path"].endswith("_ToDelete\\Newsletters")


def test_mail_can_then_be_moved_into_the_new_folder_with_the_normal_rules(env):
    s, store, _r, _d, _sh = env[0], env[1], env[2], env[3], env[4]
    create(env, "_ToReview", "Invoices")
    mail = FakeMail(store.inbox, "Invoice 1")
    out = actions.move_mail(s, store, mail.EntryID, "_ToReview/Invoices")
    assert out["moved"] and out["to_folder"].endswith("_ToReview\\Invoices")


def test_moving_a_working_folder_or_anything_outside_is_refused(env):
    create(env, "_ToReview", "Invoices")
    for src in ("_ToReview", "_ToDelete", "inbox", "Inbox/Clients", "Receipts", "deleted"):
        with pytest.raises(TriageError) as e:
            move(env, src, "_ToReview/Invoices")
        refused(e)
    assert not MOVED_FOLDERS


def test_moving_into_forbidden_places_is_refused(env):
    create(env, "_ToReview", "Invoices")
    for dest in ("deleted", "junk", "outbox", "drafts", "inbox", "Receipts", "Inbox/Clients"):
        with pytest.raises(TriageError) as e:
            move(env, "_ToReview/Invoices", dest)
        refused(e, "outside")
    assert not MOVED_FOLDERS


def test_cannot_move_into_itself_or_a_descendant(env):
    create(env, "_ToReview", "a")
    create(env, "_ToReview/a", "b")
    for dest in ("_ToReview/a", "_ToReview/a/b"):
        with pytest.raises(TriageError) as e:
            move(env, "_ToReview/a", dest)
        refused(e, "itself")
    assert not MOVED_FOLDERS


def test_same_name_at_destination_is_refused(env):
    create(env, "_ToReview", "Invoices")
    create(env, "_ToDelete", "Invoices")
    with pytest.raises(TriageError) as e:
        move(env, "_ToReview/Invoices", "_ToDelete")
    refused(e, "already has a folder")
    assert not MOVED_FOLDERS


def test_already_there_is_a_no_op(env):
    create(env, "_ToReview", "Invoices")
    out = move(env, "_ToReview/Invoices", "_ToReview")
    assert out["moved"] is False and not MOVED_FOLDERS


def test_too_many_messages_is_refused_counting_subfolders(env):
    review = env[2]
    create(env, "_ToReview", "Big")
    create(env, "_ToReview/Big", "Inner")
    big = review._folders[-1]
    fill(big, 120)
    fill(big._folders[0], 81)                                   # 201 in total
    with pytest.raises(TriageError) as e:
        move(env, "_ToReview/Big", "_ToDelete")
    refused(e, "200 messages")
    fill_more = Config(folders_enabled=True, folders_max_move_items=201)
    assert move(env, "_ToReview/Big", "_ToDelete", cfg=fill_more)["messages_carried"] == 201


def test_too_many_subfolders_is_refused(env):
    create(env, "_ToReview", "Tree")
    for n in range(6):
        create(env, "_ToReview/Tree", f"k{n}")
    with pytest.raises(TriageError) as e:
        move(env, "_ToReview/Tree", "_ToDelete")
    refused(e, "5 subfolders")
    assert not MOVED_FOLDERS


def test_depth_after_the_move_is_checked(env):
    create(env, "_ToReview", "a")
    create(env, "_ToReview/a", "b")
    create(env, "_ToDelete", "x")
    create(env, "_ToDelete/x", "y")
    create(env, "_ToDelete/x/y", "z")                     # x/y/z is three deep
    with pytest.raises(TriageError) as e:
        move(env, "_ToReview/a", "_ToDelete/x/y/z")      # would be 4 + 1 deep
    refused(e, "levels deep")


def test_unsent_drafts_need_the_human_to_confirm(env):
    review = env[2]
    create(env, "_ToReview", "Drafts for Bob")
    inner = review._folders[-1]
    fill(inner, 2)
    FakeMail(inner, "my draft", unsaved=False, sent=False)
    with pytest.raises(TriageError) as e:
        move(env, "_ToReview/Drafts for Bob", "_ToDelete")
    refused(e, "1 unsent", "confirm_unsent=true", "Nothing was moved")
    assert not MOVED_FOLDERS
    out = move(env, "_ToReview/Drafts for Bob", "_ToDelete", confirm=True)
    assert out["moved"] and out["unsent_items_carried"] == 1


def test_unknown_sent_state_counts_as_unsent(env, monkeypatch):
    review = env[2]
    create(env, "_ToReview", "Odd")
    inner = review._folders[-1]
    m = FakeMail(inner, "weird")
    monkeypatch.setattr(type(m), "Sent", property(lambda self: (_ for _ in ()).throw(RuntimeError("no"))), raising=False)
    with pytest.raises(TriageError) as e:
        move(env, "_ToReview/Odd", "_ToDelete")
    refused(e, "unsent")


def test_confirm_unsent_does_not_bypass_the_other_limits(env):
    review = env[2]
    create(env, "_ToReview", "Big")
    big = review._folders[-1]
    fill(big, 201)
    FakeMail(big, "draft", sent=False)
    with pytest.raises(TriageError) as e:
        move(env, "_ToReview/Big", "_ToDelete", confirm=True)
    refused(e, "200 messages")


def test_outlook_failure_on_move_is_a_clear_error_and_mentions_nothing_changed(env):
    review = env[2]
    create(env, "_ToReview", "Stuck")
    review._folders[-1].fail_move = True
    with pytest.raises(TriageError, match="FOLDER_FAILED.*Nothing was changed"):
        move(env, "_ToReview/Stuck", "_ToDelete")


def test_unreadable_counts_refuse(env, monkeypatch):
    review = env[2]
    create(env, "_ToReview", "Mystery")
    inner = review._folders[-1]
    monkeypatch.setattr(type(inner), "Items", property(lambda self: (_ for _ in ()).throw(RuntimeError("no"))))
    with pytest.raises(TriageError) as e:
        move(env, "_ToReview/Mystery", "_ToDelete")
    refused(e, "would not say")
    assert not MOVED_FOLDERS


def test_move_result_is_found_even_if_outlook_shows_the_move_late(env, monkeypatch):
    """Seen on a real Outlook: right after MoveTo, neither dest.Folders nor the folder's own Parent showed the move."""
    monkeypatch.setattr(folders, "ARRIVAL_POLL_SECONDS", 0.001)
    create(env, "_ToReview", "Invoices")
    src = env[2]._folders[-1]
    real_move, old_parent = src.MoveTo, env[2]
    reads = {"n": 0}

    def late_move(target):
        real_move(target)
        src.Parent = old_parent                       # the folder object still reports its old parent...
        target_cls = type(target)
        listing = target_cls.Folders.fget
        def stale(self):
            reads["n"] += 1
            if reads["n"] > 3:
                src.Parent = self                     # Outlook has caught up
                return listing(self)
            return type(listing(self))(self, hide=[src])
        monkeypatch.setattr(target_cls, "Folders", property(stale))   # ...and the destination list hides it at first
    monkeypatch.setattr(src, "MoveTo", late_move)
    out = move(env, "_ToReview/Invoices", "_ToDelete")
    assert reads["n"] > 3
    assert out["moved"] and out["to_path"].endswith("_ToDelete\\Invoices") and out["entry_id"] and "warning" not in out


def test_a_move_that_never_shows_up_gives_a_warning_not_a_failure(env, monkeypatch):
    monkeypatch.setattr(folders, "ARRIVAL_WAIT_SECONDS", 0.01)
    monkeypatch.setattr(folders, "ARRIVAL_POLL_SECONDS", 0.001)
    create(env, "_ToReview", "Invoices")
    src = env[2]._folders[-1]
    real_move, old_parent = src.MoveTo, env[2]
    monkeypatch.setattr(src, "MoveTo", lambda t: (real_move(t), setattr(src, "Parent", old_parent), t._folders.remove(src)))
    out = move(env, "_ToReview/Invoices", "_ToDelete")
    assert out["moved"] is True and out["to_path"] is None and "Check in Outlook" in out["warning"]
