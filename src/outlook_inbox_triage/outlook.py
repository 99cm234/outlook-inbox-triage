"""Talking to Outlook: finding and READING mailboxes, folders and items.

(drafts.py is the one other file that uses Outlook's objects, to write unsent drafts in the review folder.)

Nothing in this file is ever run by the tests against a real Outlook; tests use
stand-in objects (see tests/fakes.py). The real connection is made only in
`connect()`.

Outlook words, in plain English:
  * "store"  = one mailbox or data file in your Outlook profile (your own
               mailbox, a shared mailbox, a .pst archive...).
  * "folder" = a folder inside a store.
  * "EntryID" = Outlook's long ID for one item. IT CHANGES WHEN AN ITEM IS
               MOVED, so after a move, use the new ID the tool returns.
"""
from __future__ import annotations

from datetime import datetime, timezone

from outlook_inbox_triage.errors import TriageError
from outlook_inbox_triage.guard import (
    OL_FOLDER_DELETED,
    OL_FOLDER_DRAFTS,
    OL_FOLDER_INBOX,
    OL_FOLDER_JUNK,
    OL_FOLDER_OUTBOX,
    OL_FOLDER_SENT,
    parse_categories,
)

OL_MAIL_CLASS = 43  # an ordinary email item

WELL_KNOWN_FOLDERS = {
    "inbox": OL_FOLDER_INBOX,
    "sent": OL_FOLDER_SENT,
    "sent items": OL_FOLDER_SENT,
    "drafts": OL_FOLDER_DRAFTS,
    "deleted": OL_FOLDER_DELETED,
    "deleted items": OL_FOLDER_DELETED,
    "junk": OL_FOLDER_JUNK,
    "junk email": OL_FOLDER_JUNK,
    "outbox": OL_FOLDER_OUTBOX,
}

# Outlook's search syntax ("DASL"). Mixing it with the older bracket syntax
# silently fails, so we only ever use these names.
DASL_RECEIVED = "urn:schemas:httpmail:datereceived"
# Outlook silently ignores a date with a "T" between date and time (the whole filter is dropped),
# so use a space. Verified on a real Outlook: the "T" form returned unfiltered mail.
DASL_DATE_FORMAT = "%Y-%m-%d %H:%M:%S"
DASL_SUBJECT = "urn:schemas:httpmail:subject"
DASL_FROM_NAME = "urn:schemas:httpmail:fromname"
DASL_FROM_EMAIL = "urn:schemas:httpmail:fromemail"
# Internal (Exchange) senders store an /O=... address in fromemail; this property holds the normal address.
# Verified on a real Outlook: finds internal senders by address; external senders match as before.
DASL_SENDER_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"
DASL_READ = "urn:schemas:httpmail:read"  # 0 means unread

_PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"
_PR_SENDER_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D01001E"
_PR_SENT_REPRESENTING_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D02001E"
_PR_INTERNET_MESSAGE_ID = "http://schemas.microsoft.com/mapi/proptag/0x1035001E"


def safe(getter, default=None):
    """Read an Outlook property, returning `default` if Outlook says it isn't there."""
    try:
        return getter()
    except Exception:
        return default


def to_iso(value) -> str | None:
    """Outlook date -> ISO text in UTC (or None).

    Outlook stores dates in this computer's local time. pywin32 returns them labelled as GMT, so the
    label is ignored and the clock value is read as local time."""
    if value is None:
        return None
    try:
        dt = value if isinstance(value, datetime) else datetime.fromisoformat(str(value))
        dt = dt.replace(tzinfo=None).astimezone()  # clock value, taken as local time
        return dt.astimezone(timezone.utc).isoformat()
    except Exception:
        return str(value)


def connect():
    """Attach to the Outlook that is ALREADY RUNNING. Returns the MAPI namespace.

    We deliberately do not start Outlook ourselves: if it is not open, the
    safest thing is to tell you, not to launch it in the background.
    """
    try:
        import win32com.client  # imported here so tests and docs work on any machine
    except ImportError as e:  # pragma: no cover
        raise TriageError("pywin32 is not installed. Run: pip install pywin32") from e
    try:
        app = win32com.client.GetActiveObject("Outlook.Application")
        return app.GetNamespace("MAPI")
    except Exception as e:  # pragma: no cover - needs a real Outlook
        raise TriageError(
            "OUTLOOK_NOT_RUNNING: could not attach to Outlook. Open classic Outlook (not 'New Outlook') "
            f"and try again. Details: {e}"
        ) from e


# --------------------------------------------------------------------------
# Search filters
# --------------------------------------------------------------------------

def _q(text: str) -> str:
    """Make user text safe inside a single-quoted Outlook filter."""
    if any(ord(c) < 32 for c in text):
        raise TriageError("Search text cannot contain control characters.")
    return text.replace("'", "''")


def parse_when(text: str | None, what: str = "date") -> datetime | None:
    """Parse '2026-12-01' or '2026-12-01T08:30:00'. Times with a zone are converted to local time."""
    if not text:
        return None
    try:
        dt = datetime.fromisoformat(text.strip().replace("Z", "+00:00"))
    except ValueError as e:
        raise TriageError(f"Could not read {what} {text!r}. Use a form like 2026-12-01 or 2026-12-01T08:30:00.") from e
    if dt.tzinfo is not None:
        dt = dt.astimezone().replace(tzinfo=None)
    return dt


def _as_outlook_utc(dt: datetime) -> str:
    """Outlook compares the date text in UTC (verified on a real Outlook: a local-time cutoff
    returned mail that was received before it). A time without a zone is taken as this computer's local time."""
    if dt.tzinfo is None:
        dt = dt.astimezone()  # attach the local zone to a naive time
    return dt.astimezone(timezone.utc).strftime(DASL_DATE_FORMAT)


def build_filter(
    unread_only: bool = False,
    since: datetime | None = None,
    until: datetime | None = None,
    sender: str | None = None,
    subject: str | None = None,
) -> str | None:
    """Build the Outlook search text for list_mail. Returns None if there are no conditions."""
    parts: list[str] = []
    if unread_only:
        parts.append(f'"{DASL_READ}" = 0')
    if since:
        parts.append(f"\"{DASL_RECEIVED}\" >= '{_as_outlook_utc(since)}'")
    if until:
        parts.append(f"\"{DASL_RECEIVED}\" < '{_as_outlook_utc(until)}'")
    if sender:
        s = _q(sender)
        parts.append(
            f"(\"{DASL_FROM_NAME}\" LIKE '%{s}%' OR \"{DASL_FROM_EMAIL}\" LIKE '%{s}%'"
            f" OR \"{DASL_SENDER_SMTP}\" LIKE '%{s}%')"
        )
    if subject:
        parts.append(f"\"{DASL_SUBJECT}\" LIKE '%{_q(subject)}%'")
    return ("@SQL=" + " AND ".join(parts)) if parts else None


# --------------------------------------------------------------------------
# Reading one message
# --------------------------------------------------------------------------

def sender_smtp(item) -> str | None:
    """The sender's normal email address (Exchange often gives an ugly /O=... address)."""
    raw = safe(lambda: item.SenderEmailAddress)
    if raw and "@" in raw and not raw.startswith("/"):
        return raw.lower()
    for tag in (_PR_SENDER_SMTP, _PR_SENT_REPRESENTING_SMTP):
        value = safe(lambda tag=tag: item.PropertyAccessor.GetProperty(tag))
        if value:
            return str(value).lower()
    return None


def recipient_smtp(recipient) -> str | None:
    addr = safe(lambda: recipient.Address)
    if addr and "@" in addr and not addr.startswith("/"):
        return addr.lower()
    value = safe(lambda: recipient.PropertyAccessor.GetProperty(_PR_SMTP_ADDRESS))
    return str(value).lower() if value else None


def message_key(item) -> str:
    """A name for the message that survives being moved.

    The Internet Message-ID is stamped on the mail when it is sent and does not
    change when you move it. (EntryID does change, so it is only the fallback.)
    """
    mid = safe(lambda: item.PropertyAccessor.GetProperty(_PR_INTERNET_MESSAGE_ID))
    if mid:
        return str(mid).strip()
    return "eid:" + str(safe(lambda: item.EntryID, ""))


def summarize(item) -> dict:
    """The facts about one message that triage needs (never the body)."""
    return {
        "entry_id": safe(lambda: item.EntryID),
        "message_key": message_key(item),
        "conversation_id": safe(lambda: item.ConversationID),
        "received_at": to_iso(safe(lambda: item.ReceivedTime)),
        "sender_name": safe(lambda: item.SenderName),
        "sender_smtp": sender_smtp(item),
        "subject": safe(lambda: item.Subject) or "",
        "to": safe(lambda: item.To),
        "cc": safe(lambda: item.CC),
        "is_read": not bool(safe(lambda: item.UnRead, False)),
        "has_attachments": bool(safe(lambda: item.Attachments.Count, 0)),
        "categories": parse_categories(safe(lambda: item.Categories)),
        "importance": safe(lambda: item.Importance),  # 0 low, 1 normal, 2 high
        "size_bytes": safe(lambda: item.Size),
        "folder": safe(lambda: item.Parent.FolderPath),
    }


# --------------------------------------------------------------------------
# Session: finding mailboxes, folders and items
# --------------------------------------------------------------------------

class Session:
    """A thin helper around Outlook's MAPI namespace."""

    def __init__(self, namespace):
        self.ns = namespace

    # ---- mailboxes ------------------------------------------------------
    def store_infos(self) -> list[dict]:
        smtp_by_store: dict[str, str] = {}
        for acc in safe(lambda: list(self.ns.Accounts), []):
            ds = safe(lambda acc=acc: acc.DeliveryStore)
            smtp = safe(lambda acc=acc: acc.SmtpAddress)
            if ds is not None and smtp:
                smtp_by_store[safe(lambda ds=ds: ds.StoreID, "")] = smtp
        infos = []
        for s in safe(lambda: list(self.ns.Stores), []):
            sid = safe(lambda s=s: s.StoreID, "")
            infos.append({
                "name": safe(lambda s=s: s.DisplayName, "?"),
                "email": smtp_by_store.get(sid),
                "is_default": sid == safe(lambda: self.ns.DefaultStore.StoreID),
            })
        return infos

    def resolve_store(self, mailbox: str):
        """Find a mailbox by its display name or email address (exact match, any capitals).

        A mailbox is always required: guessing "the default one" is how mail
        ends up in the wrong place.
        """
        if not mailbox or not mailbox.strip():
            raise TriageError("A mailbox is required. Call list_mailboxes to see the choices, then ask the user which one.")
        target = mailbox.strip().lower()
        stores = safe(lambda: list(self.ns.Stores), [])
        for s in stores:
            if safe(lambda s=s: s.DisplayName, "").lower() == target:
                return s
        for acc in safe(lambda: list(self.ns.Accounts), []):
            smtp = safe(lambda acc=acc: acc.SmtpAddress)
            if smtp and smtp.lower() == target:
                ds = safe(lambda acc=acc: acc.DeliveryStore)
                if ds is not None:
                    return ds
        names = [safe(lambda s=s: s.DisplayName, "?") for s in stores]
        raise TriageError(f"MAILBOX_NOT_FOUND: {mailbox!r}. Mailboxes in this Outlook profile: {names}.")

    def names_for_store(self, store) -> list[str]:
        """Every name this mailbox answers to (display name + email), for the allow-list check."""
        sid = safe(lambda: store.StoreID, "")
        names = [safe(lambda: store.DisplayName, "")]
        for info, s in zip(self.store_infos(), safe(lambda: list(self.ns.Stores), [])):
            if safe(lambda s=s: s.StoreID, "") == sid and info.get("email"):
                names.append(info["email"])
        return [n for n in names if n]

    # ---- folders --------------------------------------------------------
    def resolve_folder(self, spec: str | None, store):
        """Find a folder inside `store`.

        `spec` can be:
          * a built-in name: inbox, sent, drafts, deleted, junk, outbox
          * a path with slashes: "Inbox/Clients/Acme"  (first part may be a built-in name)
          * a bare folder name: "Receipts" - allowed only if exactly ONE folder has that name
            (if several do, we stop and list them rather than guess).
        """
        spec = (spec or "inbox").strip().strip("/\\")
        if not spec:
            spec = "inbox"
        if "/" in spec or "\\" in spec:
            parts = [p.strip() for p in spec.replace("\\", "/").split("/") if p.strip()]
            current = self._top_level(parts[0], store)
            for part in parts[1:]:
                current = self._child(current, part, spec)
            return current
        low = spec.lower()
        if low in WELL_KNOWN_FOLDERS:
            return self._well_known(low, store)
        matches = self._find_by_name(store.GetRootFolder(), low, depth=0)
        if len(matches) == 1:
            return matches[0]
        if not matches:
            raise TriageError(
                f"FOLDER_NOT_FOUND: no folder named {spec!r} in mailbox "
                f"{safe(lambda: store.DisplayName)!r}. Call list_folders to see what exists."
            )
        paths = [safe(lambda m=m: m.FolderPath, "?") for m in matches]
        raise TriageError(f"FOLDER_AMBIGUOUS: {len(matches)} folders are named {spec!r}: {paths}. Use a full path like 'Inbox/{spec}'.")

    def _well_known(self, low: str, store):
        try:
            return store.GetDefaultFolder(WELL_KNOWN_FOLDERS[low])
        except Exception as e:
            raise TriageError(f"FOLDER_NOT_FOUND: this mailbox has no built-in '{low}' folder ({e}).") from e

    def _top_level(self, name: str, store):
        low = name.lower()
        if low in WELL_KNOWN_FOLDERS:
            return self._well_known(low, store)
        return self._child(store.GetRootFolder(), name, name)

    def _child(self, parent, name: str, full_spec: str):
        low = name.lower()
        for sub in safe(lambda: list(parent.Folders), []):
            if safe(lambda sub=sub: sub.Name, "").lower() == low:
                return sub
        raise TriageError(f"FOLDER_NOT_FOUND: {name!r} (while looking for {full_spec!r}). Call list_folders to see what exists.")

    def _find_by_name(self, folder, low: str, depth: int) -> list:
        found = []
        if depth > 8:
            return found
        for sub in safe(lambda: list(folder.Folders), []):
            if safe(lambda sub=sub: sub.Name, "").lower() == low:
                found.append(sub)
            found.extend(self._find_by_name(sub, low, depth + 1))
        return found

    def folder_tree(self, folder, max_depth: int, depth: int = 0) -> dict:
        node = {
            "name": safe(lambda: folder.Name),
            "path": safe(lambda: folder.FolderPath),
            "items": safe(lambda: folder.Items.Count, 0),
            "unread": safe(lambda: folder.UnReadItemCount, 0),
            "children": [],
        }
        if depth < max_depth:
            for sub in safe(lambda: list(folder.Folders), []):
                node["children"].append(self.folder_tree(sub, max_depth, depth + 1))
        return node

    # ---- items ----------------------------------------------------------
    def get_mail(self, entry_id: str, store):
        """Fetch one email by its EntryID, and make sure it lives in `store`."""
        if not entry_id:
            raise TriageError("entry_id is required.")
        try:
            item = self.ns.GetItemFromID(entry_id)
        except Exception as e:
            raise TriageError(
                "ENTRY_ID_INVALID: Outlook could not find that message. If it was moved since you listed it, "
                f"its EntryID changed - use the new_entry_id the move returned. ({e})"
            ) from e
        if safe(lambda: item.Class, 0) != OL_MAIL_CLASS:
            raise TriageError("NOT_AN_EMAIL: that item is not an ordinary email (it may be a meeting request or report).")
        item_store = safe(lambda: item.Parent.Store.StoreID)
        if item_store is not None and item_store != safe(lambda: store.StoreID):
            raise TriageError(
                f"WRONG_MAILBOX: that message is not in mailbox {safe(lambda: store.DisplayName)!r}. "
                "Check that you passed the right mailbox."
            )
        return item

    def list_mail(self, folder, limit: int, filter_text: str | None) -> dict:
        """Newest-first list of emails in `folder`, with honest reporting if the list was cut short."""
        items = folder.Items
        items.Sort("[ReceivedTime]", True)
        if filter_text:
            try:
                items = items.Restrict(filter_text)
            except Exception as e:
                raise TriageError(f"SEARCH_FAILED: Outlook rejected the search ({e}). Filter was: {filter_text}") from e
        out: list[dict] = []
        item = items.GetFirst()
        while item is not None and len(out) < limit:
            if safe(lambda item=item: item.Class, 0) == OL_MAIL_CLASS:
                out.append(summarize(item))
            item = items.GetNext()
        truncated = False
        while item is not None:  # anything left that is a real email means we cut the list short
            if safe(lambda item=item: item.Class, 0) == OL_MAIL_CLASS:
                truncated = True
                break
            item = items.GetNext()
        dates = [m["received_at"] for m in out if m.get("received_at")]
        return {
            "folder": safe(lambda: folder.FolderPath),
            "count": len(out),
            "truncated": truncated,
            "coverage": {"oldest_received": min(dates) if dates else None, "newest_received": max(dates) if dates else None},
            "items": out,
        }
