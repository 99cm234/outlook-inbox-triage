"""Writing emails in the review folder. This is the ONLY file that creates or edits message content.

What it does: makes new messages, replies and forwards, and edits unsent items, all inside the review
folder (default _ToReview). A person opens the folder, reads each one, and sends or discards it by hand.
What it never does: send, delete, show windows, add attachments, or use Bcc. (tests/test_safety.py fails
if such a call ever appears in this file.)

This file has NO rules of its own. Every "is this allowed?" decision is made by review_guard.py (and
guard.py); this file asks, and only then touches Outlook. Everything is checked BEFORE the first Save, so a
refusal leaves nothing behind.
"""
from __future__ import annotations

import re
from dataclasses import dataclass

from outlook_inbox_triage import review_guard as rg
from outlook_inbox_triage.config import Config
from outlook_inbox_triage.errors import TriageError
from outlook_inbox_triage.outlook import message_key, recipient_smtp, safe

OL_TO, OL_CC = 1, 2
OL_DISCARD = 1          # Close(olDiscard): throw away unsaved changes. The only Close() this project allows.
MAIL_ITEM = "IPM.Note"

_BODY_OPEN = re.compile(r"""<body\b(?:[^>"']|"[^"]*"|'[^']*')*>""", re.IGNORECASE)
_BODY_CLOSE = re.compile(r"</body\s*>", re.IGNORECASE)


# --------------------------------------------------------------------------
# Small helpers
# --------------------------------------------------------------------------

def _failed(what: str, e: Exception, stray: bool = False) -> TriageError:
    if isinstance(e, TriageError):
        return e
    extra = (" A half-finished draft may be in Drafts; it is safe to remove by hand "
             "(this server cannot delete).") if stray else " Nothing was saved."
    return TriageError(f"REVIEW_FAILED: Outlook could not {what} ({e}).{extra}")


def _text_of(item, prop: str) -> str:
    return rg.must_read(lambda: getattr(item, prop), f"the item's {prop}") or ""


@dataclass
class _Recipient:
    smtp: str | None
    name: str
    resolved: bool
    kind: int


def _read_recipients(item, allow_bcc: bool = False) -> list[_Recipient]:
    """Everyone on the item. Refuses at once if there is a Bcc recipient (except on an original we only count)."""
    people = rg.must_read(lambda: list(item.Recipients), "who the item is addressed to")
    out = []
    for r in people:
        kind = safe(lambda r=r: r.Type)
        if kind == rg.OL_RECIPIENT_BCC and not allow_bcc:
            raise rg.refuse("the message has a Bcc recipient. This server never works with Bcc.")
        out.append(_Recipient(recipient_smtp(r), str(safe(lambda r=r: r.Name, "?")),
                              bool(safe(lambda r=r: r.Resolved, False)), kind))
    return out


def _checked_addresses(people: list[_Recipient]) -> list[str]:
    """SMTP addresses of these recipients; refuses if Outlook cannot give one (then no limit can be checked)."""
    out = []
    for p in people:
        if not p.smtp:
            raise rg.refuse(f"Outlook could not give the email address of recipient {p.name!r}, "
                            "so the recipient limits cannot be checked. Nothing was saved.")
        out.append(p.smtp)
    return out


def _assign_recipients(item, to: list[str] | None, cc: list[str] | None) -> list[_Recipient]:
    """Set To / Cc as plain address text and make Outlook look them up. Only the fields given are touched.

    Returns everyone now on the item. Refuses if any recipient this call set did not resolve."""
    if to is not None:
        item.To = "; ".join(to)
    if cc is not None:
        item.CC = "; ".join(cc)
    unresolved = "a recipient could not be matched to a real address. Nothing was saved."
    if not item.Recipients.ResolveAll():
        raise rg.refuse(unresolved)
    people = _read_recipients(item)
    set_kinds = ([OL_TO] if to is not None else []) + ([OL_CC] if cc is not None else [])
    if not all(p.resolved for p in people if p.kind in set_kinds):
        raise rg.refuse(unresolved)
    return people


def _split(people: list[_Recipient]) -> tuple[list[str], list[str]]:
    """(To, Cc) as checked SMTP addresses."""
    return (_checked_addresses([p for p in people if p.kind == OL_TO]),
            _checked_addresses([p for p in people if p.kind == OL_CC]))


def _discard(item) -> None:
    """Throw away unsaved changes after a refusal or failure.

    Verified on a real Outlook: a refused edit left the item changed in Outlook's memory (a later read showed the
    new recipients), so a refusal must explicitly discard what it touched."""
    if item is None:
        return
    try:
        item.Close(OL_DISCARD)
    except Exception:
        pass


def _from_account(item) -> str | None:
    return (safe(lambda: item.SendUsingAccount.SmtpAddress) or safe(lambda: item.SentOnBehalfOfName) or None)


def _where(item, folder) -> None:
    """After saving, prove the item really is in the review folder."""
    if safe(lambda: item.Parent.EntryID) != safe(lambda: folder.EntryID):
        raise TriageError("REVIEW_FAILED: the new item is not in the review folder, which should not happen. "
                          "Look in Outlook (Drafts and the review folder) and remove any stray item by hand.")


def _result(action: str, item, folder, to: list[str], cc: list[str], links: list[dict], **extra) -> dict:
    return {
        "ok": True, "action": action,
        "entry_id": safe(lambda: item.EntryID),
        "folder": safe(lambda: folder.FolderPath),
        "subject": safe(lambda: item.Subject) or "",
        "to": to, "cc": cc,
        "from_account": _from_account(item),
        "recipient_count": len({a.lower() for a in to + cc}),
        "links": links,
        "untrusted_note": rg.UNTRUSTED_NOTE,
        **extra,
    }


def _lists(people: list[_Recipient]) -> tuple[list[str], list[str]]:
    to = [p.smtp or p.name for p in people if p.kind == OL_TO]
    cc = [p.smtp or p.name for p in people if p.kind == OL_CC]
    return to, cc


# --------------------------------------------------------------------------
# Body text
# --------------------------------------------------------------------------

@dataclass
class _Body:
    plain: str | None           # for a plain-text item (None if Claude gave HTML)
    fragment: rg.SafeHtml       # for an HTML item (text is escaped, HTML is sanitized)
    links: list[dict]
    is_html: bool               # Claude supplied HTML

    @property
    def empty(self) -> bool:
        return not (self.plain if self.plain is not None else self.fragment).strip()


def _prepare_body(config: Config, body: str, body_format: str) -> _Body:
    rg.check_body_format(body_format)
    if body_format == "html":
        s = rg.sanitize_html(config, body)
        return _Body(None, s.html, s.links, True)
    return _Body(rg.check_text(config, body), rg.escape_text(config, body), [], False)


def _compose_html(existing: str | None, fragment: rg.SafeHtml, mode: str) -> str:
    """The ONLY way HTML reaches an item: `fragment` must come from review_guard (sanitized or escaped)."""
    if not isinstance(fragment, rg.SafeHtml):
        raise TypeError("only sanitized HTML may be written")
    if existing is None:     # a brand-new empty item
        return f"<html><body>{fragment}</body></html>"
    opened = _BODY_OPEN.search(existing)
    if opened is None:
        raise rg.refuse("this message's HTML has no <body> tag, so text cannot be placed safely. Edit it in Outlook.")
    if mode == "prepend":
        return existing[:opened.end()] + fragment + existing[opened.end():]
    closers = list(_BODY_CLOSE.finditer(existing))
    if not closers:
        raise rg.refuse("this message's HTML has no </body> tag, so text cannot be placed safely. Edit it in Outlook.")
    end = closers[-1].start()
    if mode == "append":
        return existing[:end] + fragment + existing[end:]
    return existing[:opened.end()] + fragment + existing[end:]          # replace


def _compose_plain(existing: str, text: str, mode: str) -> str:
    if mode == "replace" or not existing.strip():
        return text
    return f"{text}\r\n\r\n{existing}" if mode == "prepend" else f"{existing}\r\n\r\n{text}"


def _new_body_value(item, fmt: int, body: _Body, mode: str, subject: str | None = None) -> str:
    """Work out the item's whole new body (nothing is assigned here, so a refusal changes nothing)."""
    if fmt == rg.FORMAT_PLAIN:
        if body.is_html:
            raise rg.refuse("this message is plain text, and writing HTML into it would change the person's format. "
                            "Send body_format 'text' instead.")
        return _compose_plain(_text_of(item, "Body"), body.plain, mode)
    existing = _text_of(item, "HTMLBody")
    if mode == "replace":
        rg.check_replace_allowed(subject if subject is not None else _text_of(item, "Subject"), existing)
    return _compose_html(existing, body.fragment, mode)


def _write_body(item, fmt: int, value: str) -> None:
    if fmt == rg.FORMAT_PLAIN:
        item.Body = value
    else:
        item.HTMLBody = value


# --------------------------------------------------------------------------
# New message
# --------------------------------------------------------------------------

def create_item(session, store, config: Config, to, cc, subject: str, body: str, body_format: str = "text") -> dict:
    """A new message in the review folder."""
    rg.check_enabled(config)
    to_l, cc_l = rg.parse_addresses(to, "to list"), rg.parse_addresses(cc, "cc list")
    subject = rg.check_subject(subject)
    prepared = _prepare_body(config, body, body_format)
    rg.check_recipients(config, to_l + cc_l, minimum=1)
    folder = rg.resolve_review_folder(session, store, config)
    item = None
    try:
        # Nothing is stored until Save() below, so any failure before it leaves nothing behind.
        item = folder.Items.Add(MAIL_ITEM)
        fmt = rg.body_format_of(item)
        if fmt not in (rg.FORMAT_PLAIN, rg.FORMAT_HTML) or (fmt == rg.FORMAT_PLAIN and prepared.is_html):
            item.BodyFormat = rg.FORMAT_HTML     # safe: this item is brand new and empty
            fmt = rg.FORMAT_HTML
        item.Subject = subject
        if not prepared.empty:
            _write_body(item, fmt, prepared.plain if fmt == rg.FORMAT_PLAIN else _compose_html(None, prepared.fragment, "replace"))
        got_to, got_cc = _split(_assign_recipients(item, to_l, cc_l))
        rg.check_recipients(config, got_to + got_cc, minimum=1)
        item = _save_into(item, folder)
        if item is None:
            raise TriageError("REVIEW_FAILED: Outlook did not return the moved item. Look in Drafts and the review "
                              "folder and remove any stray item by hand.")
    except Exception as e:
        _discard(item)
        raise _failed("create the message", e) from e
    _where(item, folder)
    return _result("review_create", item, folder, got_to, got_cc, prepared.links)


# --------------------------------------------------------------------------
# Reply / forward (Outlook builds the quoted original and the threading)
# --------------------------------------------------------------------------

def _save_into(item, folder) -> object:
    """Save, then make sure the item ends up in the review folder.

    Verified on a real Outlook: a saved new message goes to Drafts, wherever it was created, so it is moved."""
    saved = False
    try:
        item.Save()
        saved = True
        if safe(lambda: item.Parent.EntryID) == safe(lambda: folder.EntryID):
            return item
        return item.Move(folder)
    except Exception as e:
        raise _failed("save the message into the review folder", e, stray=saved) from e


def _finish_draft(draft, folder, fmt: int, prepared: _Body) -> object:
    """Insert Claude's text above the quote, save, and move the result into the review folder."""
    if not prepared.empty:
        _write_body(draft, fmt, _new_body_value(draft, fmt, prepared, "prepend"))
    moved = _save_into(draft, folder)
    if moved is None:
        raise TriageError("REVIEW_FAILED: Outlook did not return the moved item. Look in Drafts and the review "
                          "folder and remove any stray item by hand.")
    return moved


def _draft_format(draft) -> int:
    fmt = rg.body_format_of(draft)
    if fmt not in (rg.FORMAT_PLAIN, rg.FORMAT_HTML):
        raise rg.refuse("the original message is in Rich Text format, so a reply or forward of it cannot be edited "
                        "safely. Nothing was saved.")
    return fmt


def reply_item(session, store, config: Config, entry_id: str, body: str, reply_all: bool = False,
               body_format: str = "text") -> dict:
    rg.check_enabled(config)
    prepared = _prepare_body(config, body, body_format)
    folder = rg.resolve_review_folder(session, store, config)
    original = session.get_mail(entry_id, store)
    if reply_all:   # cheap early limit: sender + To + Cc of the original is the most Outlook could add
        everyone = {(p.smtp or p.name).lower() for p in _read_recipients(original, allow_bcc=True)}
        everyone.add((safe(lambda: original.SenderEmailAddress) or "?").lower())
        rg.check_recipients(config, [], extra_counted=len(everyone))
    draft = None
    try:
        draft = original.ReplyAll() if reply_all else original.Reply()   # unsaved: nothing exists yet
        fmt = _draft_format(draft)
        got_to, got_cc = _split(_read_recipients(draft))
        rg.check_recipients(config, got_to + got_cc)                      # the real list, before saving
        moved = _finish_draft(draft, folder, fmt, prepared)
    except Exception as e:
        _discard(draft)
        raise _failed("create the reply", e) from e
    _where(moved, folder)
    return _result("review_reply", moved, folder, got_to, got_cc, prepared.links, reply_all=reply_all,
                   original_message_key=message_key(original),
                   original_folder=safe(lambda: original.Parent.FolderPath))


def forward_item(session, store, config: Config, entry_id: str, to, body: str = "", body_format: str = "text") -> dict:
    rg.check_enabled(config)
    to_l = rg.parse_addresses(to, "to list")
    prepared = _prepare_body(config, body, body_format)
    rg.check_recipients(config, to_l, minimum=1)
    folder = rg.resolve_review_folder(session, store, config)
    original = session.get_mail(entry_id, store)
    count = rg.must_read(lambda: original.Attachments.Count, "whether the message has attachments")
    names = [str(safe(lambda a=a: a.FileName, "?")) for a in safe(lambda: list(original.Attachments), [])] \
        if count else []
    rg.check_forward_attachments(config, names or ["?"] * int(count))
    draft = None
    try:
        draft = original.Forward()                                        # unsaved: nothing exists yet
        fmt = _draft_format(draft)
        got_to, got_cc = _split(_assign_recipients(draft, to_l, None))
        rg.check_recipients(config, got_to + got_cc, minimum=1)
        moved = _finish_draft(draft, folder, fmt, prepared)
    except Exception as e:
        _discard(draft)
        raise _failed("create the forward", e) from e
    _where(moved, folder)
    return _result("review_forward", moved, folder, got_to, got_cc, prepared.links, attachments=names,
                   original_message_key=message_key(original),
                   original_folder=safe(lambda: original.Parent.FolderPath))


# --------------------------------------------------------------------------
# Edit an unsent item that is already in the review folder
# --------------------------------------------------------------------------

def edit_item(session, store, config: Config, entry_id: str, subject=None, body=None, body_mode=None,
              body_format: str = "text", to=None, cc=None) -> dict:
    rg.check_enabled(config)
    req = rg.check_edit_request(config, subject, body, body_mode, body_format, to, cc)
    prepared = _prepare_body(config, req.body, req.body_format) if req.body is not None else None
    folder = rg.resolve_review_folder(session, store, config)
    item = session.get_mail(entry_id, store)
    fmt = rg.check_review_item(item, folder)

    # Work out every new value first; nothing is assigned until all of it is known to be acceptable.
    new_body = None
    if prepared is not None:
        new_body = _new_body_value(item, fmt, prepared, req.body_mode, req.subject)
        if new_body == _text_of(item, "Body" if fmt == rg.FORMAT_PLAIN else "HTMLBody"):
            new_body = None
    new_subject = req.subject if req.subject is not None and req.subject != _text_of(item, "Subject") else None
    before = _read_recipients(item)
    before_to, before_cc = _lists(before)
    changing_recipients = (req.to is not None and sorted(req.to) != sorted(a.lower() for a in before_to)) or \
                          (req.cc is not None and sorted(req.cc) != sorted(a.lower() for a in before_cc))

    if changing_recipients:
        # Judge the REQUESTED addresses before touching the item (limits need no Outlook lookup).
        set_kinds = ([OL_TO] if req.to is not None else []) + ([OL_CC] if req.cc is not None else [])
        wanted = (req.to or []) + (req.cc or [])
        kept = {(p.smtp or p.name).lower() for p in before if p.kind not in set_kinds}
        rg.check_recipients(config, wanted, extra_counted=len(kept))

    try:
        if changing_recipients:
            people = _assign_recipients(item, req.to, req.cc)
            set_kinds = ([OL_TO] if req.to is not None else []) + ([OL_CC] if req.cc is not None else [])
            checked = _checked_addresses([p for p in people if p.kind in set_kinds])
            untouched = {(p.smtp or p.name).lower() for p in people if p.kind not in set_kinds}
            rg.check_recipients(config, checked, extra_counted=len(untouched))
        if new_subject is not None:
            item.Subject = new_subject
        if new_body is not None:
            _write_body(item, fmt, new_body)
        fields = [n for n, v in (("subject", new_subject), ("body", new_body), ("recipients", changing_recipients or None))
                  if v is not None]
        if fields:
            item.Save()
    except Exception as e:
        _discard(item)
        raise _failed("edit the message", e) from e
    people = _read_recipients(item)
    to_now, cc_now = _lists(people)
    return _result("review_edit", item, folder, to_now, cc_now, prepared.links if prepared else [],
                   changed=bool(fields), fields=fields, body_mode=req.body_mode if new_body is not None else None)
