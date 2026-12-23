"""The review rules, tested on plain inputs (no Outlook, no fakes)."""
import pytest

from outlook_inbox_triage import review_guard as rg
from outlook_inbox_triage.config import Config
from outlook_inbox_triage.errors import TriageError

CFG = Config(review_enabled=True, review_max_recipients=3, review_max_body=500)


def refused(fn, *a, **k):
    with pytest.raises(TriageError) as e:
        fn(*a, **k)
    assert str(e.value).startswith("REFUSED:"), str(e.value)
    return str(e.value)


# ---- off switch ----------------------------------------------------------

def test_off_switch():
    assert "switched off" in refused(rg.check_enabled, Config())
    rg.check_enabled(CFG)


# ---- addresses -------------------------------------------------------------

def test_parse_addresses_accepts_plain_addresses_in_either_shape():
    assert rg.parse_addresses(["A@x.com", "b@x.com", "a@X.com"]) == ["a@x.com", "b@x.com"]
    assert rg.parse_addresses("a@x.com; b@x.com, c@x.com") == ["a@x.com", "b@x.com", "c@x.com"]
    assert rg.parse_addresses("") == [] and rg.parse_addresses(None) == []


@pytest.mark.parametrize("bad", ["Bob Smith", "Bob <bob@x.com>", '"Bob" bob@x.com', "Everyone", "a@b@c.com",
                                 "@x.com", "a@", "a b@x.com", "(a)@x.com", "a@x.com:evil"])
def test_parse_addresses_refuses_names_and_odd_shapes(bad):
    refused(rg.parse_addresses, [bad])


def test_check_recipients_limits():
    rg.check_recipients(CFG, ["a@x.com", "b@x.com", "c@x.com"])
    assert "MAX_RECIPIENTS" in refused(rg.check_recipients, CFG, ["a@x.com", "b@x.com", "c@x.com", "d@x.com"])
    assert "MAX_RECIPIENTS" in refused(rg.check_recipients, CFG, ["a@x.com"], extra_counted=3)
    rg.check_recipients(CFG, ["a@x.com", "A@x.com"], extra_counted=1)      # same address counts once
    refused(rg.check_recipients, CFG, [], minimum=1)
    rg.check_recipients(CFG, [])                                              # zero is fine unless required


def test_domain_allow_list():
    cfg = Config(review_enabled=True, review_allowed_domains=frozenset({"acme.example"}))
    rg.check_recipients(cfg, ["a@acme.example", "B@ACME.example"])
    assert "evil.com" in refused(rg.check_recipients, cfg, ["a@acme.example", "x@evil.com"])
    refused(rg.check_recipients, cfg, ["x@sub.acme.example"])                  # exact match only


# ---- text ------------------------------------------------------------------

def test_text_and_subject_rules():
    rg.check_text(CFG, "x" * 500)
    assert "MAX_BODY" in refused(rg.check_text, CFG, "x" * 501)
    refused(rg.check_text, CFG, "a\x00b")
    assert rg.check_subject("  Hello ") == "Hello"
    for bad in ("", "   ", "x" * 256, "a\nb", "a\rb"):
        refused(rg.check_subject, bad)


def test_edit_request_rules():
    ok = rg.check_edit_request(CFG, "S", None, None, "text", None, None)
    assert ok.to is None and ok.cc is None and ok.subject == "S"
    assert rg.check_edit_request(CFG, None, None, None, "text", [], None).to == []      # [] clears, None leaves alone
    refused(rg.check_edit_request, CFG, None, None, None, "text", None, None)           # nothing to do
    refused(rg.check_edit_request, CFG, None, "b", None, "text", None, None)            # body needs a mode
    refused(rg.check_edit_request, CFG, "S", None, "append", "text", None, None)        # mode needs a body
    refused(rg.check_edit_request, CFG, None, "b", "sideways", "text", None, None)
    refused(rg.check_edit_request, CFG, None, "b", "append", "markdown", None, None)
    refused(rg.check_edit_request, CFG, "", None, None, "text", None, None)
    refused(rg.check_edit_request, CFG, None, None, None, "text", ["Bob"], None)


def test_replace_is_refused_on_replies_and_forwards():
    refused(rg.check_replace_allowed, "RE: hi", "<html><body>x</body></html>")
    refused(rg.check_replace_allowed, "FW: hi", "<html><body>x</body></html>")
    refused(rg.check_replace_allowed, "Hi", '<body><div id="divRplyFwdMsg">q</div></body>')
    rg.check_replace_allowed("Hi", "<html><body>x</body></html>")


# ---- HTML sanitizer --------------------------------------------------------

GOOD = [
    ("<p>Hello <b>there</b></p>", "<p>Hello <b>there</b></p>"),
    ("<P>Upper</P>", "<p>Upper</p>"),
    ("<h1>T</h1><ul><li>a</li><li>b</li></ul>", "<h1>T</h1><ul><li>a</li><li>b</li></ul>"),
    ('<table><tr><th>h</th><td colspan="2">x</td></tr></table>', '<table><tr><th>h</th><td colspan="2">x</td></tr></table>'),
    ("line<br/>two<hr>", "line<br>two<hr>"),
    ("<p>a &amp; b &lt;script&gt;</p>", "<p>a &amp; b &lt;script&gt;</p>"),
    ("<p>1 < 2</p>", "<p>1 &lt; 2</p>"),
    ("plain text with no tags", "plain text with no tags"),
]


@pytest.mark.parametrize("given,expected", GOOD)
def test_sanitizer_keeps_simple_formatting(given, expected):
    out = rg.sanitize_html(CFG, given)
    assert out.html == expected and isinstance(out.html, rg.SafeHtml)


BAD = [
    "<script>alert(1)</script>", "<p onclick='x'>hi</p>", "<img src='https://evil/?d=1'>",
    "<p style='color:red'>x</p>", "<p class='a'>x</p>", "<p id='a'>x</p>", "<svg><circle/></svg>", "<math></math>",
    "<iframe src='x'></iframe>", "<form></form>", "<input>", "<link rel=stylesheet href=x>", "<meta http-equiv=refresh>",
    "<base href='x'>", "<style>p{}</style>", "<video src=x></video>", "<blink>x</blink>", "<custom-tag>x</custom-tag>",
    "<!-- hidden -->", "<![CDATA[x]]>", "<!DOCTYPE html>", "<?php echo 1 ?>",
    "<p>unclosed", "<ul><li>a<li>b</ul>", "<b><i>x</b></i>", "</p>", "<p></br></p>",
    "<a href='javascript:alert(1)'>x</a>", "<A HREF='JAVASCRIPT:alert(1)'>x</A>",
    "<a href='jav&#x61;script:alert(1)'>x</a>", "<a href='java\tscript:alert(1)'>x</a>",
    "<a href='java&#9;script:alert(1)'>x</a>", "<a href=' javascript:alert(1)'>x</a>",
    "<a href='data:text/html,x'>x</a>", "<a href='vbscript:x'>x</a>", "<a href='file:///c:/x'>x</a>",
    "<a href='http://good.com@evil.com/'>x</a>", "<a href='//evil.com'>x</a>", "<a href='/relative'>x</a>",
    "<a href='http:\\\\evil.com'>x</a>", "<a href=''>x</a>", "<a href='mailto:'>x</a>",
    "<a href='https://a.com'><a href='https://b.com'>x</a></a>",
    "<td colspan='x'>1</td>", "<td colspan='1' colspan='2'>1</td>", "<p colspan='2'>x</p>",
    "<div>" * 21 + "x" + "</div>" * 21,
    "<textarea>x</textarea>", "<title>x</title>", "<object data=x></object>", "<embed src=x>",
]


@pytest.mark.parametrize("given", BAD)
def test_sanitizer_refuses_anything_not_on_the_allow_list(given):
    refused(rg.sanitize_html, CFG, given)


def test_sanitizer_refusal_names_the_offender():
    assert "<img>" in refused(rg.sanitize_html, CFG, "<p>x</p><img src=x>")
    assert "javascript" in refused(rg.sanitize_html, CFG, "<a href='JavaScript:x'>x</a>")
    assert "onclick" in refused(rg.sanitize_html, CFG, "<p onclick='x'>x</p>")


def test_sanitizer_reports_links_and_cleans_them():
    out = rg.sanitize_html(CFG, '<p><a href="https://example.com/a?x=1&amp;y=2">Docs</a> and '
                                '<a href="mailto:a@b.com">mail <b>me</b></a></p>')
    assert out.links == [{"text": "Docs", "href": "https://example.com/a?x=1&y=2"},
                         {"text": "mail me", "href": "mailto:a@b.com"}]
    assert 'href="https://example.com/a?x=1&amp;y=2"' in out.html


def test_sanitizer_length_limit_applies():
    assert "MAX_BODY" in refused(rg.sanitize_html, CFG, "<p>" + "x" * 600 + "</p>")


def test_escape_text_makes_paragraphs_and_escapes_everything():
    out = rg.escape_text(CFG, "Hi <script>alert('x')</script> & co\nsecond line\n\nNew paragraph")
    assert out == ("<p>Hi &lt;script&gt;alert('x')&lt;/script&gt; &amp; co<br>second line</p><p>New paragraph</p>")
    assert isinstance(out, rg.SafeHtml)
