"""The review-folder drafting code, against the pretend Outlook (tests/fakes.py)."""
import pytest

from outlook_inbox_triage import drafts
from outlook_inbox_triage.config import Config
from outlook_inbox_triage.errors import TriageError
from outlook_inbox_triage.outlook import Session
from tests.fakes import FakeMail, FakeRecipient

ON = Config(review_enabled=True)


@pytest.fixture
def env(world):
    ns, personal, _ = world
    review = next(f for f in personal.root._folders if f.Name == "_ToReview")
    return Session(ns), personal, review


def refused(fn, *a, text="REFUSED", **k):
    with pytest.raises(TriageError) as e:
        fn(*a, **k)
    assert text in str(e.value), str(e.value)
    return str(e.value)


def nothing_made(personal, review):
    """A refusal must leave nothing in the review folder or Drafts."""
    assert review._items == [] and personal.drafts._items == []


def create(env, config=ON, **kw):
    s, personal, _ = env
    args = dict(to=["bob@example.com"], cc=[], subject="Hello", body="Hi Bob")
    args.update(kw)
    return drafts.create_item(s, personal, config, **args)


# ---- off switch --------------------------------------------------------------

def test_everything_refuses_when_the_feature_is_off(env):
    s, personal, review = env
    off = Config()
    refused(drafts.create_item, s, personal, off, ["a@x.com"], [], "S", "b", text="switched off")
    refused(drafts.reply_item, s, personal, off, "x", "b", text="switched off")
    refused(drafts.forward_item, s, personal, off, "x", ["a@x.com"], "b", text="switched off")
    refused(drafts.edit_item, s, personal, off, "x", subject="S", text="switched off")
    nothing_made(personal, review)


# ---- create ----------------------------------------------------------------

def test_create_saves_one_unsent_item_in_the_review_folder_only(env):
    _, personal, review = env
    res = create(env, to="bob@example.com; carol@example.com", cc=["dave@example.com"], subject="Plan", body="Line 1\n\nLine 2")
    (item,) = review._items
    assert item.Sent is False and item.saved == 1 and item.Subject == "Plan"
    assert item.Body == "Line 1\n\nLine 2" and item.BodyFormat == 1
    assert res["to"] == ["bob@example.com", "carol@example.com"] and res["cc"] == ["dave@example.com"]
    assert res["recipient_count"] == 3 and res["entry_id"] == item.EntryID and res["folder"].endswith("_ToReview")
    assert personal.drafts._items == [] and personal.sent._items == [] and personal.outbox._items == []


@pytest.mark.parametrize("kw,text", [
    (dict(subject=""), "subject"),
    (dict(subject="a\nb"), "line breaks"),
    (dict(to=[], cc=[]), "at least 1 recipient"),
    (dict(to=["Bob Smith"]), "plain email address"),
    (dict(to=["Everyone <all@example.com>"]), "plain email address"),
    (dict(to=[f"u{i}@example.com" for i in range(11)]), "MAX_RECIPIENTS"),
    (dict(to=["nobody@unresolvable.test"]), "real address"),
    (dict(body="x" * 20001), "MAX_BODY"),
    (dict(body_format="markdown"), "body_format"),
    (dict(body="<p>unclosed", body_format="html"), "unclosed"),
    (dict(body="<img src=x>", body_format="html"), "<img>"),
])
def test_create_refusals_leave_nothing_behind(env, kw, text):
    _, personal, review = env
    refused(create, env, text=text, **kw)
    nothing_made(personal, review)


def test_create_domain_allow_list(env):
    _, personal, review = env
    cfg = Config(review_enabled=True, review_allowed_domains=frozenset({"acme.example"}))
    create(env, config=cfg, to=["a@acme.example"])
    refused(create, env, config=cfg, to=["a@acme.example", "b@gmail.com"], text="allowed domain")
    assert len(review._items) == 1


def test_create_with_html_is_rebuilt_from_the_allow_list(env):
    _, _, review = env
    res = create(env, body='<h1>Plan</h1><p>See <a href="https://example.com/x">docs</a></p>', body_format="html")
    (item,) = review._items
    assert item.BodyFormat == 2          # an empty new item is switched to HTML, never the reverse
    assert item.HTMLBody == '<html><body><h1>Plan</h1><p>See <a href="https://example.com/x">docs</a></p></body></html>'
    assert res["links"] == [{"text": "docs", "href": "https://example.com/x"}]


@pytest.mark.parametrize("default_format", [1, 2, 3])
def test_create_text_follows_the_users_compose_default(env, monkeypatch, default_format):
    s, personal, review = env
    from tests import fakes
    original_add = fakes.FakeItems.Add

    def add(self, kind="IPM.Note"):
        m = original_add(self, kind)
        m.BodyFormat = default_format
        return m
    monkeypatch.setattr(fakes.FakeItems, "Add", add)
    create(env, body="5 < 6 & <script>x</script>")
    (item,) = review._items
    if default_format == 1:
        assert item.BodyFormat == 1 and item.Body == "5 < 6 & <script>x</script>"
    else:   # HTML default is kept; Rich Text is switched to HTML on the brand-new empty item
        assert item.BodyFormat == 2
        assert item.HTMLBody == "<html><body><p>5 &lt; 6 &amp; &lt;script&gt;x&lt;/script&gt;</p></body></html>"


def test_create_moves_the_saved_item_out_of_drafts(env):
    _, personal, review = env
    create(env)
    assert len(review._items) == 1 and personal.drafts._items == []


def test_create_fails_loudly_if_the_move_does_not_land_in_the_review_folder(env, monkeypatch):
    s, personal, review = env
    from tests import fakes
    monkeypatch.setattr(fakes.FakeMail, "Move", lambda self, target: self)      # a move that does nothing
    refused(create, env, text="not in the review folder")


# ---- review folder rules -----------------------------------------------------

@pytest.mark.parametrize("name", ["inbox", "sent", "drafts", "deleted items", "junk", "outbox", "_ToDelete",
                                  "Sent Items/Archive2026"])
def test_dangerous_review_folders_are_refused(env, name):
    s, personal, review = env
    if "/" in name:
        personal.sent.sub("Archive2026")
    refused(create, env, config=Config(review_enabled=True, review_folder=name))
    assert personal.sent._items == [] and personal.drafts._items == [] and review._items == []
    assert not any(f._items for f in [personal.inbox, personal.sent, personal.deleted])


def test_review_folder_must_be_a_mail_folder_and_readable(env):
    s, personal, review = env
    review.DefaultItemType = 1                        # a calendar
    refused(create, env, text="mail folder")
    del review.DefaultItemType                         # Outlook will not say: fail closed
    refused(create, env, text="would not say")


def test_subfolder_of_inbox_is_allowed(env):
    s, personal, _ = env
    sub = personal.inbox.sub("ForReview")
    create(env, config=Config(review_enabled=True, review_folder="Inbox/ForReview"))
    assert len(sub._items) == 1


def test_missing_review_folder_explains_how_to_create_it(env):
    refused(create, env, config=Config(review_enabled=True, review_folder="Nope"), text="REVIEW_FOLDER_MISSING")


# ---- reply -------------------------------------------------------------------

def test_reply_keeps_the_quote_and_puts_text_above_it(env):
    s, personal, review = env
    orig = FakeMail(personal.inbox, subject="Question", sender_addr="alice@example.com")
    res = drafts.reply_item(s, personal, ON, orig.EntryID, "Thanks, yes.")
    (item,) = review._items
    assert item.Subject == "RE: Question" and item.Sent is False
    assert item.Body.startswith("Thanks, yes.") and "-----Original Message-----" in item.Body
    assert res["to"] == ["alice@example.com"] and res["cc"] == [] and res["reply_all"] is False
    assert personal.drafts._items == [] and orig.Parent is personal.inbox
    assert res["original_message_key"] == "<" + orig.PropertyAccessor.GetProperty(
        "http://schemas.microsoft.com/mapi/proptag/0x1035001E")[1:]


def test_reply_to_html_mail_inserts_inside_body_above_quote(env):
    s, personal, review = env
    orig = FakeMail(personal.inbox, body_format=2, html="<html><body><p>Original</p></body></html>")
    drafts.reply_item(s, personal, ON, orig.EntryID, "**Hello** <i>there</i>")
    (item,) = review._items
    assert item.HTMLBody == ('<html><body lang=EN-US><p>**Hello** &lt;i&gt;there&lt;/i&gt;</p>'
                             '<div id="divRplyFwdMsg"><html><body><p>Original</p></body></html></div></body></html>')


def test_reply_html_text_on_plain_original_is_refused(env):
    s, personal, review = env
    orig = FakeMail(personal.inbox)
    refused(drafts.reply_item, s, personal, ON, orig.EntryID, "<p>x</p>", body_format="html", text="plain text")
    nothing_made(personal, review)


def test_reply_to_rich_text_original_is_refused(env):
    s, personal, review = env
    orig = FakeMail(personal.inbox, body_format=3)
    refused(drafts.reply_item, s, personal, ON, orig.EntryID, "x", text="Rich Text")
    nothing_made(personal, review)


def test_reply_all_over_the_cap_is_refused_before_anything_is_saved(env):
    s, personal, review = env
    orig = FakeMail(personal.inbox)
    orig.reply_all_extra = [f"p{i}@example.com" for i in range(11)]     # Outlook's own result is too big
    refused(drafts.reply_item, s, personal, ON, orig.EntryID, "x", True, text="MAX_RECIPIENTS")
    nothing_made(personal, review)


def test_reply_all_early_check_uses_the_originals_recipient_count(env):
    s, personal, review = env
    orig = FakeMail(personal.inbox)
    orig.Recipients[:] = [FakeRecipient(f"p{i}", f"p{i}@example.com", 1) for i in range(11)]
    refused(drafts.reply_item, s, personal, ON, orig.EntryID, "x", True, text="MAX_RECIPIENTS")
    nothing_made(personal, review)


def test_reply_recipients_outside_allowed_domains_are_refused(env):
    s, personal, review = env
    orig = FakeMail(personal.inbox, sender_addr="stranger@gmail.com")
    cfg = Config(review_enabled=True, review_allowed_domains=frozenset({"example.com"}))
    refused(drafts.reply_item, s, personal, cfg, orig.EntryID, "x", text="gmail.com")
    nothing_made(personal, review)


def test_reply_with_unreadable_address_fails_closed(env):
    s, personal, review = env
    orig = FakeMail(personal.inbox, sender_addr="/O=EXCH/CN=BOB")
    refused(drafts.reply_item, s, personal, ON, orig.EntryID, "x", text="email address")
    nothing_made(personal, review)


def test_reply_to_exchange_user_resolves_through_the_smtp_property(env):
    s, personal, review = env

    class Exch(FakeMail):
        def Reply(self):
            d = super().Reply()
            d.Recipients[:] = [FakeRecipient("Bob", "/O=EXCH/CN=BOB", 1, smtp="Bob@Corp.com")]
            return d
    orig = Exch(personal.inbox)
    res = drafts.reply_item(s, personal, ON, orig.EntryID, "x")
    assert res["to"] == ["bob@corp.com"]


# ---- forward -----------------------------------------------------------------

def test_forward_needs_recipients_and_lands_in_review_folder(env):
    s, personal, review = env
    orig = FakeMail(personal.inbox, subject="FYI")
    res = drafts.forward_item(s, personal, ON, orig.EntryID, ["carol@example.com"], "Please see below")
    (item,) = review._items
    assert item.Subject == "FW: FYI" and item.Body.startswith("Please see below") and res["to"] == ["carol@example.com"]
    assert personal.drafts._items == []
    refused(drafts.forward_item, s, personal, ON, orig.EntryID, [], "x", text="at least 1")
    refused(drafts.forward_item, s, personal, ON, orig.EntryID, ["Carol"], "x", text="plain email address")
    refused(drafts.forward_item, s, personal, ON, orig.EntryID, ["x@unresolvable.test"], "x", text="real address")
    assert len(review._items) == 1 and personal.drafts._items == []


def test_forward_with_attachments_is_refused_by_default(env):
    s, personal, review = env
    orig = FakeMail(personal.inbox, attachments=1)
    msg = refused(drafts.forward_item, s, personal, ON, orig.EntryID, ["a@example.com"], "x", text="attachments")
    assert "ALLOW_FORWARD_ATTACHMENTS" in msg
    nothing_made(personal, review)


def test_forward_with_attachments_when_allowed_carries_and_reports_them(env):
    s, personal, review = env
    orig = FakeMail(personal.inbox, attachments=2)
    cfg = Config(review_enabled=True, review_allow_forward_attachments=True)
    res = drafts.forward_item(s, personal, cfg, orig.EntryID, ["a@example.com"], "see attached")
    assert res["attachments"] == ["file.pdf", "file.pdf"]
    (item,) = review._items
    assert len(item.Attachments) == 2 and personal.drafts._items == []
    # every other rule still applies
    refused(drafts.forward_item, s, personal, cfg, orig.EntryID, ["Bob"], "x", text="plain email address")


def test_forward_without_attachments_reports_an_empty_list(env):
    s, personal, review = env
    orig = FakeMail(personal.inbox)
    assert drafts.forward_item(s, personal, ON, orig.EntryID, ["a@example.com"], "x")["attachments"] == []


# ---- edit --------------------------------------------------------------------

def make_draft(env, **kw):
    create(env, **kw)
    return env[2]._items[-1]


def test_edit_changes_only_what_it_is_told_to(env):
    s, personal, review = env
    d = make_draft(env, body="Middle")
    res = drafts.edit_item(s, personal, ON, d.EntryID, subject="New subject", body="Top", body_mode="prepend")
    assert d.Subject == "New subject" and d.Body == "Top\r\n\r\nMiddle" and res["fields"] == ["subject", "body"]
    drafts.edit_item(s, personal, ON, d.EntryID, body="Bottom", body_mode="append")
    assert d.Body.endswith("Middle\r\n\r\nBottom")
    drafts.edit_item(s, personal, ON, d.EntryID, body="All new", body_mode="replace")
    assert d.Body == "All new" and d.Recipients[0].Address == "bob@example.com"


def test_edit_noop_is_reported_and_saves_nothing(env):
    s, personal, review = env
    d = make_draft(env)
    before = d.saved
    res = drafts.edit_item(s, personal, ON, d.EntryID, subject="Hello", to=["bob@example.com"])
    assert res["changed"] is False and res["fields"] == [] and d.saved == before


def test_edit_refuses_what_is_not_an_unsent_item_in_the_review_folder(env):
    s, personal, review = env
    inbox_mail = FakeMail(personal.inbox)
    received_in_review = FakeMail(review)                  # sent=True: it arrived from somewhere
    unreadable_sent = make_draft(env)
    unreadable_sent.Sent = None
    gone_sent = make_draft(env, subject="Other")
    del gone_sent.Sent
    for item, text in [(inbox_mail, "inside the review folder"), (received_in_review, "has been sent"),
                       (unreadable_sent, "has been sent"), (gone_sent, "has been sent")]:
        refused(drafts.edit_item, s, personal, ON, item.EntryID, subject="X", text=text)
        assert item.Subject != "X"


def test_edit_refuses_items_with_bcc_and_rich_text(env):
    s, personal, review = env
    d = make_draft(env)
    d.add_bcc("secret@example.com")
    refused(drafts.edit_item, s, personal, ON, d.EntryID, subject="X", text="Bcc")
    assert d.Subject == "Hello"
    r = make_draft(env, subject="RTF one")
    r.BodyFormat = 3
    refused(drafts.edit_item, s, personal, ON, r.EntryID, subject="X", text="Rich Text")


def test_edit_request_rules_are_enforced(env):
    s, personal, review = env
    d = make_draft(env)
    for kw in (dict(), dict(body="x"), dict(subject="S", body_mode="append"), dict(subject=""),
               dict(subject="x" * 256), dict(subject="a\nb"), dict(body="x", body_mode="sideways")):
        refused(drafts.edit_item, s, personal, ON, d.EntryID, **kw)
    assert d.Subject == "Hello"


def test_edit_recipient_rules_apply_to_recipients_the_call_sets(env):
    s, personal, review = env
    d = make_draft(env, to=["bob@example.com"], cc=["cc1@example.com"])
    cfg = Config(review_enabled=True, review_max_recipients=3, review_allowed_domains=frozenset({"example.com"}))
    refused(drafts.edit_item, s, personal, cfg, d.EntryID, to=["a@gmail.com"], text="gmail.com")
    refused(drafts.edit_item, s, personal, cfg, d.EntryID, to=["Bob"], text="plain email address")
    refused(drafts.edit_item, s, personal, cfg, d.EntryID, to=["a@example.com", "b@example.com", "c@example.com"],
            text="MAX_RECIPIENTS")        # 3 new To + 1 untouched Cc is 4: the cap counts the whole item
    refused(drafts.edit_item, s, personal, ON, d.EntryID, to=["x@unresolvable.test"], text="real address")
    assert d.saved == 1      # every refusal happened before Save(); Outlook drops unsaved changes (verify live)
    drafts.edit_item(s, personal, cfg, d.EntryID, to=["a@example.com", "b@example.com"])
    assert [r.Address for r in d.Recipients if r.Type == 1] == ["a@example.com", "b@example.com"]
    assert [r.Address for r in d.Recipients if r.Type == 2] == ["cc1@example.com"]


def test_edit_can_clear_recipients(env):
    s, personal, review = env
    d = make_draft(env, cc=["c@example.com"])
    drafts.edit_item(s, personal, ON, d.EntryID, to=[], cc="")
    assert d.Recipients == []


def test_body_only_edit_leaves_a_humans_display_name_recipients_alone(env):
    s, personal, review = env
    human = FakeMail(review, subject="Mine", sent=False)
    human.Recipients[:] = [FakeRecipient("Everyone Team", "/O=EXCH/CN=ALL", 1, smtp="all@corp.com")]
    cfg = Config(review_enabled=True, review_allowed_domains=frozenset({"acme.example"}))   # would reject all@corp.com
    drafts.edit_item(s, personal, cfg, human.EntryID, body="I added this", body_mode="prepend")
    assert human.Body.startswith("I added this") and human.Recipients[0].Name == "Everyone Team"


def test_html_edits_land_inside_the_body_tag(env):
    s, personal, review = env
    d = make_draft(env, body="<p>Existing</p>", body_format="html")
    drafts.edit_item(s, personal, ON, d.EntryID, body="<p>Top</p>", body_mode="prepend", body_format="html")
    drafts.edit_item(s, personal, ON, d.EntryID, body="end", body_mode="append")
    assert d.HTMLBody == "<html><body><p>Top</p><p>Existing</p><p>end</p></body></html>"
    drafts.edit_item(s, personal, ON, d.EntryID, body="<p>fresh</p>", body_mode="replace", body_format="html")
    assert d.HTMLBody == "<html><body><p>fresh</p></body></html>"


def test_html_edit_refuses_when_there_is_no_body_tag_or_html_into_plain(env):
    s, personal, review = env
    d = make_draft(env, body="<p>x</p>", body_format="html")
    d._html = "<p>no body tag</p>"
    refused(drafts.edit_item, s, personal, ON, d.EntryID, body="y", body_mode="prepend", text="no <body> tag")
    plain = make_draft(env, subject="plain one")
    refused(drafts.edit_item, s, personal, ON, plain.EntryID, body="<p>y</p>", body_mode="append",
            body_format="html", text="plain text")
    assert plain.Body == "Hi Bob"


def test_replace_on_an_html_reply_is_refused(env):
    s, personal, review = env
    orig = FakeMail(personal.inbox, body_format=2)
    drafts.reply_item(s, personal, ON, orig.EntryID, "Thanks")
    (reply,) = review._items
    refused(drafts.edit_item, s, personal, ON, reply.EntryID, body="gone", body_mode="replace", text="quoted original")
    assert "divRplyFwdMsg" in reply.HTMLBody
    drafts.edit_item(s, personal, ON, reply.EntryID, body="More", body_mode="prepend")
    assert reply.HTMLBody.count("divRplyFwdMsg") == 1 and "More" in reply.HTMLBody


def test_nothing_ever_calls_send_delete_or_display(env):
    """The autouse spy in conftest fails the test if the fake saw any forbidden call; this just exercises everything."""
    s, personal, review = env
    d = make_draft(env)
    orig = FakeMail(personal.inbox)
    drafts.reply_item(s, personal, ON, orig.EntryID, "x", True)
    drafts.forward_item(s, personal, ON, orig.EntryID, ["a@example.com"], "x")
    drafts.edit_item(s, personal, ON, d.EntryID, subject="Edited")
    assert len(review._items) == 3


# ---- a refusal must not leave changes in Outlook's memory (found on a real Outlook) ---------

def test_over_cap_edit_is_refused_before_the_item_is_touched(env):
    s, personal, review = env
    d = make_draft(env, to=["bob@example.com"], cc=["cc1@example.com"])
    cfg = Config(review_enabled=True, review_max_recipients=3)
    refused(drafts.edit_item, s, personal, cfg, d.EntryID, to=["a@x.com", "b@x.com", "c@x.com"], text="MAX_RECIPIENTS")
    assert d.To == "bob@example.com" and [r.Address for r in d.Recipients if r.Type == 2] == ["cc1@example.com"]


def test_a_failure_after_assigning_discards_the_unsaved_change(env):
    s, personal, review = env
    d = make_draft(env, to=["bob@example.com"])
    d.aliases["friendly@example.com"] = "stranger@gmail.com"      # Outlook resolves it to a different address
    cfg = Config(review_enabled=True, review_allowed_domains=frozenset({"example.com"}))
    refused(drafts.edit_item, s, personal, cfg, d.EntryID, to=["friendly@example.com"], text="gmail.com")
    assert d.To == "bob@example.com" and [r.Address for r in d.Recipients] == ["bob@example.com"]
    assert d.saved == 1


def test_a_refused_reply_leaves_no_unsaved_draft_behind(env):
    s, personal, review = env
    orig = FakeMail(personal.inbox, sender_addr="stranger@gmail.com")
    cfg = Config(review_enabled=True, review_allowed_domains=frozenset({"example.com"}))
    refused(drafts.reply_item, s, personal, cfg, orig.EntryID, "x", text="gmail.com")
    nothing_made(personal, review)
