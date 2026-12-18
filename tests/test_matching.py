"""apply_to_matching: select by search, preview first, then act only on the approved count."""
from tests.fakes import FakeMail, days_ago
from tests.test_server import call, wired  # noqa: F401  (wired is a fixture)

ME = "Me (personal)"


def _mails(personal):
    a = FakeMail(personal.inbox, subject="Invoice 1", sender_addr="billing@vendor.com", received=days_ago(1))
    b = FakeMail(personal.inbox, subject="Invoice 2", sender_addr="billing@vendor.com", received=days_ago(2))
    c = FakeMail(personal.inbox, subject="Hello", sender_addr="pal@friend.com", received=days_ago(3))
    return a, b, c


def test_dry_run_changes_nothing_and_previews(wired):
    _, personal, _ = wired
    a, b, c = _mails(personal)
    out = call("apply_to_matching", mailbox=ME, folder="inbox", action="move", destination="Receipts", sender="vendor")
    assert out["dry_run"] is True and out["matched"] == 2 and len(out["preview"]) == 2
    assert a.Parent is personal.inbox and b.Parent is personal.inbox


def test_real_run_needs_the_approved_count(wired):
    _, personal, _ = wired
    a, b, c = _mails(personal)
    wrong = call("apply_to_matching", mailbox=ME, folder="inbox", action="move", destination="Receipts",
                 sender="vendor", dry_run=False, expected_count=5)
    assert "expected_count" in wrong["error"] and a.Parent is personal.inbox
    ok = call("apply_to_matching", mailbox=ME, folder="inbox", action="move", destination="Receipts",
              sender="vendor", dry_run=False, expected_count=2)
    assert ok["succeeded"] == 2 and a.Parent.Name == "Receipts" and b.Parent.Name == "Receipts"
    assert c.Parent is personal.inbox


def test_refuses_without_a_filter_and_keeps_destination_rules(wired):
    _, personal, _ = wired
    a, _, _ = _mails(personal)
    assert "at least one filter" in call("apply_to_matching", mailbox=ME, folder="inbox", action="move",
                                         destination="Receipts")["error"]
    bad = call("apply_to_matching", mailbox=ME, folder="inbox", action="move", destination="Deleted Items",
               sender="vendor", dry_run=False, expected_count=2)
    assert "REFUSED" in bad["error"] and a.Parent is personal.inbox   # refused once, up front


def test_categorize_and_batch_limit(wired):
    _, personal, _ = wired
    a, b, c = _mails(personal)
    done = call("apply_to_matching", mailbox=ME, folder="inbox", action="categorize", categories=["Billing"],
                sender="vendor", dry_run=False, expected_count=2)
    assert done["succeeded"] == 2 and a.Categories == "Billing"
    from outlook_inbox_triage import server
    from outlook_inbox_triage.config import Config
    server.app.config = Config(db_path=server.app.config.db_path, log_dir=server.app.config.log_dir, max_batch=1)
    assert "Narrow the search" in call("apply_to_matching", mailbox=ME, folder="inbox", action="move",
                                       destination="Receipts", sender="vendor")["error"]
