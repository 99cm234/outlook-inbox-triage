"""The three things this server is allowed to CHANGE in existing mail: move, copy, and categories.
(Writing unsent drafts in the review folder is separate: see drafts.py.)

Each function checks the safety rules (guard.py) BEFORE touching anything.
"""
from __future__ import annotations

from outlook_inbox_triage.errors import TriageError
from outlook_inbox_triage.guard import check_target_folder, clean_categories, parse_categories
from outlook_inbox_triage.outlook import Session, safe, summarize


def move_mail(session: Session, store, entry_id: str, folder_spec: str, target_store=None) -> dict:
    """Move one email to another folder. Returns the NEW EntryID (the old one stops working)."""
    item = session.get_mail(entry_id, store)
    dest_store = target_store or store
    target = session.resolve_folder(folder_spec, dest_store)
    check_target_folder(target, dest_store)
    before = summarize(item)
    if safe(lambda: item.Parent.EntryID) == safe(lambda: target.EntryID):
        return {"ok": True, "moved": False, "note": "Already in that folder; nothing done.",
                "new_entry_id": entry_id, "from_folder": before["folder"], "to_folder": before["folder"],
                "before": before, "after": before}
    try:
        moved = item.Move(target)
    except Exception as e:
        raise TriageError(f"MOVE_FAILED: Outlook could not move the message ({e}). Nothing was changed.") from e
    after = summarize(moved) if moved is not None else before
    return {"ok": True, "moved": True, "new_entry_id": after["entry_id"],
            "from_folder": before["folder"], "to_folder": safe(lambda: target.FolderPath),
            "before": before, "after": after}


def copy_mail(session: Session, store, entry_id: str, folder_spec: str, target_store=None) -> dict:
    """Copy one email into another folder. The original stays where it is.

    Outlook can only copy an item into its own folder first and then move the
    copy. The destination is checked BEFORE copying so a refusal leaves no trace.
    """
    item = session.get_mail(entry_id, store)
    dest_store = target_store or store
    target = session.resolve_folder(folder_spec, dest_store)
    check_target_folder(target, dest_store)
    before = summarize(item)
    if safe(lambda: item.Parent.EntryID) == safe(lambda: target.EntryID):
        raise TriageError("Copying a message into the folder it is already in would just make a duplicate. Nothing done.")
    try:
        duplicate = item.Copy()
        moved = duplicate.Move(target)
    except Exception as e:
        raise TriageError(
            f"COPY_FAILED: Outlook could not copy the message ({e}). If a stray duplicate appears in "
            f"{before['folder']!r}, it is safe to remove by hand (this server cannot delete)."
        ) from e
    after = summarize(moved) if moved is not None else before
    return {"ok": True, "copied": True, "original_entry_id": entry_id, "new_entry_id": after["entry_id"],
            "from_folder": before["folder"], "to_folder": safe(lambda: target.FolderPath),
            "before": before, "after": after}


def set_categories(session: Session, store, entry_id: str, categories: list[str], mode: str = "add") -> dict:
    """Change an email's category labels. mode: add | replace | remove."""
    if mode not in ("add", "replace", "remove"):
        raise TriageError("mode must be 'add', 'replace' or 'remove'.")
    wanted = clean_categories(categories)
    item = session.get_mail(entry_id, store)
    before = summarize(item)
    current = parse_categories(safe(lambda: item.Categories))
    if mode == "replace":
        new = wanted
    elif mode == "add":
        new = clean_categories(current + wanted)
    else:
        drop = {w.lower() for w in wanted}
        new = [c for c in current if c.lower() not in drop]
    try:
        item.Categories = ", ".join(new)
        item.Save()
    except Exception as e:
        raise TriageError(f"CATEGORY_FAILED: Outlook could not save the categories ({e}).") from e
    after = summarize(item)
    return {"ok": True, "entry_id": entry_id, "categories_before": current, "categories_after": new,
            "before": before, "after": after}
