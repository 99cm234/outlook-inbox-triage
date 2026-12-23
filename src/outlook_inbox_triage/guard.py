"""The safety rules. Everything that decides "is this allowed?" lives here.

Why a separate file: so a person (or Claude) can read this one short file and
know exactly what the server will refuse to do. (The rules for the review folder, where Claude may write
unsent drafts, are in review_guard.py.)

The big rule is simple: this server never destroys mail and never sends it. It has no delete tool
and no send code at all. On top of that, mail may not be moved into places where Outlook
removes it automatically or where it would be sent (Deleted Items, Junk,
Outbox, Drafts). "To delete" mail goes to an ordinary folder that you empty
yourself (default name: _ToDelete).
"""
from __future__ import annotations

from outlook_inbox_triage.config import Config
from outlook_inbox_triage.errors import TriageError

# Outlook's numbers for its built-in folders (OlDefaultFolders).
OL_FOLDER_DELETED = 3
OL_FOLDER_OUTBOX = 4
OL_FOLDER_SENT = 5
OL_FOLDER_INBOX = 6
OL_FOLDER_DRAFTS = 16
OL_FOLDER_JUNK = 23

# Mail may never be moved or copied INTO these (or anything inside them).
BLOCKED_TARGETS = {
    OL_FOLDER_DELETED: "Deleted Items",
    OL_FOLDER_JUNK: "Junk Email",
    OL_FOLDER_OUTBOX: "Outbox",
    OL_FOLDER_DRAFTS: "Drafts",
}

# Hidden Exchange folders where "deleted" mail lingers. Matched by name as a
# second line of defence.
BLOCKED_NAMES = {"recoverable items", "deletions", "purges", "versions", "audits"}

MAX_CATEGORIES = 25
MAX_CATEGORY_LENGTH = 100


def _safe_get(getter):
    try:
        return getter()
    except Exception:
        return None


def _blocked_entry_ids(store) -> dict[str, str]:
    """Map EntryID -> friendly name for the blocked built-in folders of a store."""
    found: dict[str, str] = {}
    for number, label in BLOCKED_TARGETS.items():
        folder = _safe_get(lambda number=number: store.GetDefaultFolder(number))
        eid = _safe_get(lambda folder=folder: folder.EntryID) if folder is not None else None
        if eid:
            found[eid] = label
    return found


def check_target_folder(folder, store) -> None:
    """Refuse if `folder` is, or sits inside, a place mail must not be put.

    We compare folder identity (EntryID) against the store's real built-in
    folders rather than comparing names, so it still works if Outlook is set
    to another language or if someone renamed a folder.
    """
    blocked = _blocked_entry_ids(store)
    current = folder
    for _ in range(25):  # walk up the folder tree; 25 levels is far deeper than real life
        if current is None:
            break
        eid = _safe_get(lambda current=current: current.EntryID)
        name = _safe_get(lambda current=current: current.Name) or ""
        if eid in blocked:
            raise TriageError(
                f"REFUSED: '{blocked[eid]}' is off limits as a destination. This server never puts mail "
                "where it could be auto-deleted or sent. To mark mail for deletion, move it to the "
                "holding folder instead and delete it yourself later."
            )
        if name.lower() in BLOCKED_NAMES:
            raise TriageError(f"REFUSED: '{name}' is a protected system folder and cannot be a destination.")
        current = _safe_get(lambda current=current: current.Parent)
        # The parent of a top-level folder is the store itself, which has no Folders/Name chain we care
        # about; stop once we leave real folders.
        if current is not None and not hasattr(current, "Folders"):
            break


def check_mailbox_allowed(config: Config, names: list[str]) -> None:
    """If an allow-list is configured, the mailbox must be on it."""
    if not config.allowed_mailboxes:
        return
    lowered = {n.lower() for n in names if n}
    if lowered & config.allowed_mailboxes:
        return
    raise TriageError(
        f"REFUSED: mailbox is not on the allowed list (OUTLOOK_INBOX_TRIAGE_MAILBOXES = "
        f"{sorted(config.allowed_mailboxes)}). Add it to the setting if you want to use it."
    )


def parse_categories(text: str | None) -> list[str]:
    """Outlook stores categories as one text: 'Red, Follow up'. Split it into a list."""
    if not text:
        return []
    parts = [p.strip() for p in text.replace(";", ",").split(",")]
    return [p for p in parts if p]


def clean_categories(names: list[str]) -> list[str]:
    """Validate category names; return them de-duplicated, in order."""
    out: list[str] = []
    for raw in names:
        name = (raw or "").strip()
        if not name:
            continue
        if "," in name or ";" in name:
            raise TriageError(f"Category names cannot contain commas or semicolons: {name!r}")
        if len(name) > MAX_CATEGORY_LENGTH:
            raise TriageError(f"Category name is too long (max {MAX_CATEGORY_LENGTH}): {name[:30]!r}...")
        if name.lower() not in {o.lower() for o in out}:
            out.append(name)
    if len(out) > MAX_CATEGORIES:
        raise TriageError(f"Too many categories (max {MAX_CATEGORIES}).")
    return out


def check_batch_size(config: Config, count: int) -> None:
    if count > config.max_batch:
        raise TriageError(
            f"Batch of {count} is larger than the safety limit of {config.max_batch}. "
            "Split it into smaller batches (and show the human each one)."
        )
