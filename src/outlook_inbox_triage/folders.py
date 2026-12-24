"""Create and move folders, only inside the sandbox (the delete folder, the review folder, and what is inside them).

This is the ONLY file that calls Outlook's `Folders.Add` and `MoveTo`. It has NO rules of its own: every
"is this allowed?" decision is in folder_guard.py, and everything is checked BEFORE Outlook is touched, so a
refusal leaves nothing behind. There is no delete and no rename. See docs/FOLDERS.md.
"""
from __future__ import annotations

import time

from outlook_inbox_triage import folder_guard as fg
from outlook_inbox_triage.config import Config
from outlook_inbox_triage.errors import TriageError
from outlook_inbox_triage.outlook import safe

OL_FOLDER_AS_MAIL = 6   # the type argument of Folders.Add: this number makes an ordinary mail folder
ARRIVAL_WAIT_SECONDS = 5.0   # how long to wait for Outlook to show a moved folder at its destination
ARRIVAL_POLL_SECONDS = 0.25


def _find_arrival(src, dest, name):
    """The moved folder, as Outlook now reports it, or None.

    Seen on a real Outlook: for a moment after MoveTo (which returns nothing), neither dest.Folders nor the moved
    folder's own Parent shows the move, although it has happened. So look, wait a little, and look again."""
    dest_id = safe(lambda: dest.EntryID)
    deadline = time.monotonic() + ARRIVAL_WAIT_SECONDS
    while True:
        if dest_id and safe(lambda: src.Parent.EntryID) == dest_id:
            return src
        for k in safe(lambda: list(dest.Folders), []):
            if (safe(lambda k=k: k.Name, "") or "").lower() == name.lower():
                return k
        if time.monotonic() >= deadline:
            return None
        time.sleep(ARRIVAL_POLL_SECONDS)


def create_folder(session, store, config: Config, parent_spec: str, name: str) -> dict:
    """Create one mail folder inside the sandbox."""
    fg.check_enabled(config)
    roots = fg.sandbox_roots(session, store, config)
    parent, _root, depth = fg.resolve_in_sandbox(session, store, parent_spec, roots, "parent", allow_root=True)
    fg.check_mail_folder(parent, "the parent folder")
    fg.check_depth(depth + 1, config)
    clean = fg.check_new_name(name, parent, config)
    try:
        new = parent.Folders.Add(clean, OL_FOLDER_AS_MAIL)
    except Exception as e:
        raise TriageError(f"FOLDER_FAILED: Outlook could not create the folder ({e}). Nothing was changed.") from e
    result = {"ok": True, "action": "folder_create", "created": True, "name": clean,
              "path": safe(lambda: new.FolderPath), "entry_id": safe(lambda: new.EntryID),
              "parent": safe(lambda: parent.FolderPath), "depth": depth + 1}
    if safe(lambda: new.DefaultItemType, None) != fg.OL_DEFAULT_ITEM_MAIL:
        result["warning"] = ("Outlook did not report the new folder as a mail folder. Check it in Outlook "
                             "before moving mail into it.")
    return result


def move_folder(session, store, config: Config, folder_spec: str, new_parent_spec: str,
                confirm_unsent: bool = False) -> dict:
    """Move one folder (with what is inside it) to another place inside the sandbox."""
    fg.check_enabled(config)
    roots = fg.sandbox_roots(session, store, config)
    src, _src_root, _src_depth = fg.resolve_in_sandbox(session, store, folder_spec, roots, "folder", allow_root=False)
    dest, _dest_root, dest_depth = fg.resolve_in_sandbox(session, store, new_parent_spec, roots, "new_parent",
                                                         allow_root=True)
    fg.check_mail_folder(src, "the folder")
    fg.check_mail_folder(dest, "the destination")
    name = safe(lambda: src.Name, "") or ""
    from_path = safe(lambda: src.FolderPath)
    if safe(lambda: src.Parent.EntryID) == safe(lambda: dest.EntryID):
        return {"ok": True, "action": "folder_move", "moved": False, "note": "Already in that folder; nothing done.",
                "from_path": from_path, "to_path": from_path, "entry_id": safe(lambda: src.EntryID)}
    fg.check_not_into_itself(src, dest)
    fg.check_no_sibling_named(dest, name)
    fg.check_children_room(dest, config)
    items, subfolders, height = fg.measure_subtree(src, config)
    fg.check_depth(dest_depth + 1 + height, config)
    unsent = fg.unsent_in_tree(src)
    fg.check_unsent_confirmed(unsent, confirm_unsent)
    try:
        src.MoveTo(dest)            # returns nothing: the moved folder is looked up again below
    except Exception as e:
        raise TriageError(f"FOLDER_FAILED: Outlook could not move the folder ({e}). Nothing was changed.") from e
    moved = _find_arrival(src, dest, name)
    result = {"ok": True, "action": "folder_move", "moved": True, "name": name, "from_path": from_path,
              "to_path": safe(lambda: moved.FolderPath) if moved is not None else None,
              "entry_id": safe(lambda: moved.EntryID) if moved is not None else None,
              "messages_carried": items, "subfolders_carried": subfolders, "unsent_items_carried": sum(unsent.values())}
    if moved is None:
        result["warning"] = ("The move was accepted but the folder could not be found at the destination "
                             "afterwards. Check in Outlook that it arrived.")
    return result
