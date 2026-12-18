from datetime import datetime

import pytest

from outlook_inbox_triage import outlook
from outlook_inbox_triage.errors import TriageError
from outlook_inbox_triage.outlook import Session
from tests.fakes import FakeMail, days_ago


def test_build_filter_uses_search_syntax_only():
    f = outlook.build_filter(unread_only=True, since=datetime(2026, 12, 1), until=datetime(2026, 12, 2),
                             sender="o'neil", subject="invoice")
    assert f.startswith("@SQL=")
    assert "[ReceivedTime]" not in f  # the old syntax silently breaks the search
    assert "o''neil" in f  # quotes are doubled so text cannot break out of the filter
    # Outlook needs a space, not "T", and compares in UTC. A time with no zone counts as local time.
    assert f"'{outlook._as_outlook_utc(datetime(2026, 12, 1))}'" in f
    assert f"'{outlook._as_outlook_utc(datetime(2026, 12, 2))}'" in f
    assert outlook.build_filter() is None


def test_sender_search_also_checks_the_normal_address_property():
    # Internal Exchange senders have an /O=... address in "fromemail"; the SMTP property holds the real one.
    f = outlook.build_filter(sender="jane.doe")
    assert f"\"{outlook.DASL_SENDER_SMTP}\" LIKE '%jane.doe%'" in f
    assert "urn:schemas:httpmail:fromname" in f and "urn:schemas:httpmail:fromemail" in f


def test_dates_are_sent_to_outlook_in_utc():
    from datetime import timezone, timedelta
    utc_minus_5 = timezone(timedelta(hours=-5))
    # 07:00 at UTC-5 is 12:00 UTC: the filter must say 12:00 UTC, not 07:00
    f = outlook.build_filter(since=datetime(2026, 12, 16, 7, 0, tzinfo=utc_minus_5))
    assert "'2026-12-16 12:00:00'" in f
    assert outlook._as_outlook_utc(datetime(2026, 12, 16, 0, 0, tzinfo=timezone.utc)) == "2026-12-16 00:00:00"


def test_outlook_clock_value_is_read_as_local_time():
    # pywin32 labels Outlook's local clock value as GMT, so the label is ignored and the value is
    # converted from this computer's local time. In a UTC-5 timezone, 02:04:50 on 17 Dec is 07:04:50 UTC.
    from datetime import timezone as tz
    raw = datetime(2026, 12, 17, 2, 4, 50, tzinfo=tz.utc)  # what pywin32 hands back
    expected = datetime(2026, 12, 17, 2, 4, 50).astimezone().astimezone(tz.utc)
    assert outlook.to_iso(raw) == expected.isoformat()


def test_build_filter_rejects_control_characters():
    with pytest.raises(TriageError):
        outlook.build_filter(subject="a\x00b")


def test_parse_when():
    assert outlook.parse_when("2026-12-01") == datetime(2026, 12, 1)
    assert outlook.parse_when("") is None
    with pytest.raises(TriageError, match="Could not read"):
        outlook.parse_when("last tuesday")


def test_resolve_store_by_name_and_email(world):
    ns, personal, shared = world
    s = Session(ns)
    assert s.resolve_store("team inbox") is shared
    assert s.resolve_store("ME@example.com") is personal


def test_mailbox_is_required_and_unknown_is_clear(world):
    s = Session(world[0])
    with pytest.raises(TriageError, match="required"):
        s.resolve_store("")
    with pytest.raises(TriageError, match="MAILBOX_NOT_FOUND.*Team Inbox"):
        s.resolve_store("nope")


def test_resolve_folder_variants(world):
    ns, personal, _ = world
    s = Session(ns)
    assert s.resolve_folder(None, personal) is personal.inbox
    assert s.resolve_folder("Inbox/Clients/Acme", personal).Name == "Acme"
    assert s.resolve_folder("Receipts", personal).Name == "Receipts"  # unique bare name
    assert s.resolve_folder("acme", personal).Name == "Acme"  # found deeper, case-insensitive
    with pytest.raises(TriageError, match="FOLDER_NOT_FOUND"):
        s.resolve_folder("Nope", personal)
    with pytest.raises(TriageError, match="FOLDER_NOT_FOUND"):
        s.resolve_folder("Inbox/Nope", personal)


def test_ambiguous_folder_name_is_refused_not_guessed(world):
    ns, personal, _ = world
    personal.root.sub("Archive").sub("Acme")
    with pytest.raises(TriageError, match="FOLDER_AMBIGUOUS"):
        Session(ns).resolve_folder("Acme", personal)
    assert Session(ns).resolve_folder("Inbox/Clients/Acme", personal).Name == "Acme"  # a full path still works


def test_get_mail_checks_mailbox_and_type(world):
    ns, personal, shared = world
    s = Session(ns)
    m = FakeMail(personal.inbox)
    assert s.get_mail(m.EntryID, personal) is m
    with pytest.raises(TriageError, match="WRONG_MAILBOX"):
        s.get_mail(m.EntryID, shared)
    with pytest.raises(TriageError, match="ENTRY_ID_INVALID"):
        s.get_mail("bogus", personal)
    m.Class = 53  # a meeting item
    with pytest.raises(TriageError, match="NOT_AN_EMAIL"):
        s.get_mail(m.EntryID, personal)


def test_list_mail_orders_newest_first_and_reports_truncation(world):
    ns, personal, _ = world
    for i in range(5):
        FakeMail(personal.inbox, subject=f"m{i}", received=days_ago(i))
    s = Session(ns)
    res = s.list_mail(personal.inbox, 3, None)
    assert [m["subject"] for m in res["items"]] == ["m0", "m1", "m2"]
    assert res["truncated"] is True
    full = s.list_mail(personal.inbox, 10, "@SQL=x")
    assert full["truncated"] is False and full["count"] == 5
    assert personal.inbox.last_items.last_filter == "@SQL=x"
    assert full["coverage"]["newest_received"] > full["coverage"]["oldest_received"]


def test_list_mail_skips_non_email_items(world):
    ns, personal, _ = world
    FakeMail(personal.inbox, subject="real")
    odd = FakeMail(personal.inbox, subject="meeting")
    odd.Class = 53
    assert [m["subject"] for m in Session(ns).list_mail(personal.inbox, 10, None)["items"]] == ["real"]


def test_exchange_style_sender_address_is_translated(world):
    _, personal, _ = world
    m = FakeMail(personal.inbox, sender_addr="/O=EXCHANGELABS/OU=X/CN=ABC",
                 props={"http://schemas.microsoft.com/mapi/proptag/0x5D01001E": "Bob@Corp.com"})
    assert outlook.summarize(m)["sender_smtp"] == "bob@corp.com"


def test_message_key_uses_internet_id_which_survives_moves(world):
    _, personal, _ = world
    m = FakeMail(personal.inbox, message_id="<abc@x>")
    before = outlook.message_key(m)
    m.Move(personal.root._folders[-1])
    assert outlook.message_key(m) == before == "<abc@x>"
