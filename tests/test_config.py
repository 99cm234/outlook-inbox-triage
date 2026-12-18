import pytest

from outlook_inbox_triage.config import load_config
from outlook_inbox_triage.errors import TriageError


def test_old_setting_names_refuse_to_start():
    # Ignoring an old mailbox list would silently widen what the server may touch.
    with pytest.raises(TriageError, match="OUTLOOK_INBOX_TRIAGE_MAILBOXES"):
        load_config({"OUTLOOK_TRIAGE_MAILBOXES": "me@example.com"})


def test_new_setting_names_are_read():
    cfg = load_config({"OUTLOOK_INBOX_TRIAGE_MAILBOXES": "Me@Example.com", "OUTLOOK_INBOX_TRIAGE_MAX_BATCH": "5"})
    assert cfg.allowed_mailboxes == frozenset({"me@example.com"})
    assert cfg.max_batch == 5
