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


def test_review_settings_default_to_off_and_safe_limits():
    cfg = load_config({})
    assert cfg.review_enabled is False and cfg.review_folder == "_ToReview"
    assert cfg.review_max_recipients == 10 and cfg.review_max_body == 20000 and cfg.review_allowed_domains == frozenset()


def test_review_settings_are_read():
    cfg = load_config({
        "OUTLOOK_INBOX_TRIAGE_REVIEW_ENABLED": "Yes", "OUTLOOK_INBOX_TRIAGE_REVIEW_FOLDER": " Drafts4Me ",
        "OUTLOOK_INBOX_TRIAGE_REVIEW_MAX_RECIPIENTS": "3", "OUTLOOK_INBOX_TRIAGE_REVIEW_MAX_BODY": "500",
        "OUTLOOK_INBOX_TRIAGE_REVIEW_ALLOWED_DOMAINS": "Acme.Example, @example.org ,",
    })
    assert cfg.review_enabled and cfg.review_folder == "Drafts4Me"
    assert (cfg.review_max_recipients, cfg.review_max_body) == (3, 500)
    assert cfg.review_allowed_domains == frozenset({"acme.example", "example.org"})


@pytest.mark.parametrize("value", ["true", "1", "YES"])
def test_review_enabled_true_forms(value):
    assert load_config({"OUTLOOK_INBOX_TRIAGE_REVIEW_ENABLED": value}).review_enabled is True


@pytest.mark.parametrize("value", ["false", "0", "No", ""])
def test_review_enabled_false_forms(value):
    assert load_config({"OUTLOOK_INBOX_TRIAGE_REVIEW_ENABLED": value}).review_enabled is False


def test_forward_attachments_flag_defaults_off_and_parses():
    assert load_config({}).review_allow_forward_attachments is False
    assert load_config({"OUTLOOK_INBOX_TRIAGE_REVIEW_ALLOW_FORWARD_ATTACHMENTS": "true"}).review_allow_forward_attachments
    with pytest.raises(TriageError, match="ALLOW_FORWARD_ATTACHMENTS"):
        load_config({"OUTLOOK_INBOX_TRIAGE_REVIEW_ALLOW_FORWARD_ATTACHMENTS": "sure"})


@pytest.mark.parametrize("name,value", [
    ("OUTLOOK_INBOX_TRIAGE_REVIEW_ENABLED", "maybe"),
    ("OUTLOOK_INBOX_TRIAGE_REVIEW_ENABLED", "ture"),
    ("OUTLOOK_INBOX_TRIAGE_REVIEW_MAX_RECIPIENTS", "ten"),
    ("OUTLOOK_INBOX_TRIAGE_REVIEW_MAX_RECIPIENTS", "0"),
    ("OUTLOOK_INBOX_TRIAGE_REVIEW_MAX_BODY", "-5"),
    ("OUTLOOK_INBOX_TRIAGE_REVIEW_ALLOWED_DOMAINS", "bob@example.com"),
    ("OUTLOOK_INBOX_TRIAGE_REVIEW_ALLOWED_DOMAINS", "not a domain"),
    ("OUTLOOK_INBOX_TRIAGE_MAX_BATCH", "lots"),
    ("OUTLOOK_INBOX_TRIAGE_MAX_BATCH", "0"),
])
def test_bad_settings_are_plain_startup_errors_naming_the_setting(name, value):
    with pytest.raises(TriageError, match=name):
        load_config({name: value})


def test_folder_settings():
    from outlook_inbox_triage.config import load_config
    c = load_config({})
    assert c.folders_enabled is False and (c.folders_max_depth, c.folders_max_children) == (3, 30)
    assert (c.folders_max_move_items, c.folders_max_move_subfolders) == (200, 5)
    c = load_config({"OUTLOOK_INBOX_TRIAGE_FOLDERS_ENABLED": "true", "OUTLOOK_INBOX_TRIAGE_FOLDERS_MAX_MOVE_ITEMS": "50"})
    assert c.folders_enabled is True and c.folders_max_move_items == 50
