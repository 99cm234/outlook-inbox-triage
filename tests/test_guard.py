import pytest

from outlook_inbox_triage import guard
from outlook_inbox_triage.config import Config
from outlook_inbox_triage.errors import TriageError


def test_blocks_the_dangerous_built_in_folders(world):
    ns, personal, _ = world
    for folder in (personal.deleted, personal.junk, personal.outbox, personal.drafts):
        with pytest.raises(TriageError, match="REFUSED"):
            guard.check_target_folder(folder, personal)


def test_blocks_subfolders_of_deleted_items(world):
    _, personal, _ = world
    nested = personal.deleted.sub("old").sub("older")
    with pytest.raises(TriageError, match="REFUSED"):
        guard.check_target_folder(nested, personal)


def test_blocks_recoverable_items_by_name(world):
    _, personal, _ = world
    with pytest.raises(TriageError, match="protected"):
        guard.check_target_folder(personal.root.sub("Recoverable Items"), personal)


def test_blocking_is_by_identity_not_by_name(world):
    # A localized/renamed Deleted Items folder is still blocked.
    _, personal, _ = world
    personal.deleted.Name = "Éléments supprimés"
    with pytest.raises(TriageError, match="REFUSED"):
        guard.check_target_folder(personal.deleted, personal)


def test_allows_normal_folders(world):
    _, personal, _ = world
    for name in ("Clients", "Receipts", "_ToDelete"):
        folder = [f for f in personal.root._folders + personal.inbox._folders if f.Name == name][0]
        guard.check_target_folder(folder, personal)  # no error
    guard.check_target_folder(personal.inbox, personal)
    guard.check_target_folder(personal.sent, personal)


def test_mailbox_allow_list():
    cfg = Config(allowed_mailboxes=frozenset({"me@example.com"}))
    guard.check_mailbox_allowed(cfg, ["Me (personal)", "me@example.com"])
    with pytest.raises(TriageError, match="not on the allowed list"):
        guard.check_mailbox_allowed(cfg, ["Team Inbox"])
    guard.check_mailbox_allowed(Config(), ["anything"])  # no list = no restriction


def test_categories():
    assert guard.parse_categories("Red, Follow up;Blue") == ["Red", "Follow up", "Blue"]
    assert guard.parse_categories(None) == []
    assert guard.clean_categories(["A", "a", " B "]) == ["A", "B"]
    with pytest.raises(TriageError):
        guard.clean_categories(["a,b"])


def test_batch_limit():
    with pytest.raises(TriageError):
        guard.check_batch_size(Config(max_batch=3), 4)
    guard.check_batch_size(Config(max_batch=3), 3)
