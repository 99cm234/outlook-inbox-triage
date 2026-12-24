"""The safety rules for the folder tools. Every "is this allowed?" decision about creating or moving a folder
lives here. folders.py has no rules of its own: it asks this file, and only touches Outlook if the answer is yes.

Plain-English summary:
  * Claude may create and move folders ONLY inside a "sandbox": the delete-holding folder (default _ToDelete),
    the review folder (default _ToReview), and whatever is inside them. Those two folders themselves can never
    be moved, and nothing outside them can be created, moved or even used as a destination.
  * That already rules out Inbox, Sent, Deleted Items, Junk, Outbox, Drafts and the top of the mailbox.
  * Limits: depth, subfolders per folder, and (for a move) messages and subfolders carried along.
  * A folder holding unsent drafts is moved only after the human has agreed (confirm_unsent).
  * There is no delete and no rename. Empty folders left behind are removed by the human.
"""
from __future__ import annotations

from outlook_inbox_triage.config import Config
from outlook_inbox_triage.errors import TriageError
from outlook_inbox_triage.guard import (
    BLOCKED_NAMES,
    OL_FOLDER_INBOX,
    OL_FOLDER_SENT,
    check_target_folder,
)
from outlook_inbox_triage.outlook import safe
from outlook_inbox_triage.review_guard import _ancestors, must_read, refuse

OL_DEFAULT_ITEM_MAIL = 0          # Folder.DefaultItemType of a mail folder
MAX_NAME = 64
BAD_NAME_CHARS = set('\\/:*?"<>|')


def check_enabled(config: Config) -> None:
    if not config.folders_enabled:
        raise refuse("the folder tools are switched off. To use them, set OUTLOOK_INBOX_TRIAGE_FOLDERS_ENABLED=true "
                     "in the MCP server settings (.mcp.json) and reconnect (see docs/FOLDERS.md).")


def _id(folder):
    return safe(lambda: folder.EntryID)


def _name(folder) -> str:
    return safe(lambda: folder.Name, "") or ""


def _path(folder) -> str:
    return safe(lambda: folder.FolderPath, None) or _name(folder)


# --------------------------------------------------------------------------
# The sandbox
# --------------------------------------------------------------------------

def _check_root(folder, store, configured_name: str) -> None:
    """A sandbox root must be an ordinary mail folder that is not somewhere mail must never go."""
    try:
        check_target_folder(folder, store)        # Deleted, Junk, Outbox, Drafts (and inside them), by identity
    except TriageError as e:
        raise refuse(f"the folder {configured_name!r} cannot be used by the folder tools: it is, or is inside, "
                     "Deleted Items, Junk Email, Outbox or Drafts.") from e
    own_id = _id(folder)
    if not own_id:
        raise refuse(f"Outlook would not identify the folder {configured_name!r}.")
    sent = safe(lambda: store.GetDefaultFolder(OL_FOLDER_SENT))
    if sent is not None and _id(sent) in _ancestors(folder):
        raise refuse(f"the folder {configured_name!r} is Sent Items or inside it, so the folder tools will not use it.")
    inbox = safe(lambda: store.GetDefaultFolder(OL_FOLDER_INBOX))
    if inbox is not None and own_id == _id(inbox):
        raise refuse(f"the folder {configured_name!r} is the Inbox itself, so the folder tools will not use it.")
    if own_id == safe(lambda: store.GetRootFolder().EntryID):
        raise refuse(f"the folder {configured_name!r} is the top of the mailbox, so the folder tools will not use it.")
    if must_read(lambda: folder.DefaultItemType, "what kind of items the folder holds") != OL_DEFAULT_ITEM_MAIL:
        raise refuse(f"the folder {configured_name!r} is not a mail folder.")


def sandbox_roots(session, store, config: Config) -> list:
    """The existing, valid roots of the sandbox in this mailbox: the delete folder and the review folder.

    A root that does not exist is skipped (the human creates those once). A root that exists but is unsafe
    to use is a refusal, so a bad setting is never silently ignored."""
    roots: list = []
    seen: set[str] = set()
    for name in (config.delete_folder, config.review_folder):
        try:
            folder = session.resolve_folder(name, store)
        except TriageError as e:
            if str(e).startswith("FOLDER_NOT_FOUND"):
                continue
            raise
        _check_root(folder, store, name)
        eid = _id(folder)
        if eid not in seen:
            seen.add(eid)
            roots.append(folder)
    if not roots:
        raise refuse(f"this mailbox has neither {config.delete_folder!r} nor {config.review_folder!r}, so there is "
                     "nowhere the folder tools may work. In Outlook, create one of them yourself first "
                     "(this server never creates folders outside them).")
    return roots


def locate(folder, roots) -> tuple[object, int] | None:
    """(root, depth) if `folder` is a sandbox root (depth 0) or inside one; None if it is outside the sandbox."""
    by_id = {_id(r): r for r in roots}
    for depth, eid in enumerate(_ancestors(folder)):
        if eid in by_id:
            return by_id[eid], depth
    return None


def resolve_in_sandbox(session, store, spec: str, roots, what: str, allow_root: bool) -> tuple[object, object, int]:
    """Find the folder `spec` names and prove it is inside the sandbox. Returns (folder, root, depth)."""
    if not (spec or "").strip():
        raise TriageError(f"{what} is required. Give a folder path such as '_ToReview/Invoices'.")
    folder = session.resolve_folder(spec, store)
    found = locate(folder, roots)
    if found is None:
        names = " or ".join(repr(_name(r)) for r in roots)
        raise refuse(f"{what} ({spec!r}) is outside the folders this tool may work in. The folder tools only work "
                     f"inside {names}, and inside folders within them.")
    root, depth = found
    if depth == 0 and not allow_root:
        raise refuse(f"{what} ({spec!r}) is one of the top-level working folders; those can never be moved. "
                     "Move a folder inside it instead.")
    return folder, root, depth


# --------------------------------------------------------------------------
# Creating
# --------------------------------------------------------------------------

def check_new_name(name: str, parent, config: Config) -> str:
    """Validate a new folder name and make sure it fits under `parent`. Returns the cleaned name."""
    clean = (name or "").strip()
    if not clean:
        raise TriageError("name is required.")
    if len(clean) > MAX_NAME:
        raise refuse(f"a folder name can be at most {MAX_NAME} characters.")
    bad = sorted({c for c in clean if c in BAD_NAME_CHARS or ord(c) < 32})
    if bad:
        shown = " ".join(repr(c) if ord(c) < 32 else c for c in bad)
        raise refuse(f"a folder name cannot contain: {shown}")
    if clean.startswith(".") or clean.endswith("."):
        raise refuse("a folder name cannot start or end with a dot.")
    if clean.lower() in BLOCKED_NAMES:
        raise refuse(f"{clean!r} is a protected system folder name.")
    check_no_sibling_named(parent, clean)
    check_children_room(parent, config)
    return clean


def check_no_sibling_named(parent, name: str) -> None:
    kids = must_read(lambda: list(parent.Folders), "what folders are inside the destination")
    if any(_name(k).lower() == name.lower() for k in kids):
        raise refuse(f"{_path(parent)} already has a folder named {name!r}.")


def check_children_room(parent, config: Config) -> None:
    kids = must_read(lambda: list(parent.Folders), "what folders are inside the destination")
    if len(kids) >= config.folders_max_children:
        raise refuse(f"{_path(parent)} already has {len(kids)} subfolders (the limit is {config.folders_max_children}). "
                     "Use an existing folder, or ask the owner to tidy up.")


def check_depth(depth: int, config: Config) -> None:
    """`depth` = levels below the working folder that the new or moved folder would end up at."""
    if depth > config.folders_max_depth:
        raise refuse(f"that would put a folder {depth} levels deep (the limit is {config.folders_max_depth}). "
                     "Keep the folder tree shallow.")


# --------------------------------------------------------------------------
# Moving
# --------------------------------------------------------------------------

def check_mail_folder(folder, what: str) -> None:
    if must_read(lambda: folder.DefaultItemType, f"what kind of items {what} holds") != OL_DEFAULT_ITEM_MAIL:
        raise refuse(f"{what} is not a mail folder.")


def check_not_into_itself(src, dest) -> None:
    if _id(src) in _ancestors(dest):
        raise refuse("a folder cannot be moved into itself or into one of its own subfolders.")


def measure_subtree(folder, config: Config) -> tuple[int, int, int]:
    """(messages, subfolders, height) of `folder` and everything below it; refuse as soon as a limit is passed.

    height = how many levels of subfolders there are under `folder` (0 if none)."""
    items = subfolders = height = 0
    stack = [(folder, 0)]
    while stack:
        current, level = stack.pop()
        items += must_read(lambda: current.Items.Count, "how many messages a folder holds")
        if items > config.folders_max_move_items:
            raise refuse(f"that folder holds more than {config.folders_max_move_items} messages (counting its "
                         "subfolders), which is more than one folder move may carry. Move the mail in smaller groups.")
        for sub in must_read(lambda: list(current.Folders), "what subfolders a folder has"):
            subfolders += 1
            if subfolders > config.folders_max_move_subfolders:
                raise refuse(f"that folder has more than {config.folders_max_move_subfolders} subfolders inside it, "
                             "which is more than one folder move may carry.")
            height = max(height, level + 1)
            stack.append((sub, level + 1))
    return items, subfolders, height


def unsent_in_tree(folder) -> dict[str, int]:
    """{folder path: number of items that are unsent or whose sent-state Outlook will not tell us} for the tree."""
    found: dict[str, int] = {}
    stack = [folder]
    while stack:
        current = stack.pop()
        items = must_read(lambda: current.Items, "what a folder holds")
        n = 0
        item = items.GetFirst()
        while item is not None:
            if safe(lambda item=item: item.Sent, None) is not True:   # unknown counts as unsent
                n += 1
            item = items.GetNext()
        if n:
            found[_path(current)] = n
        stack.extend(must_read(lambda: list(current.Folders), "what subfolders a folder has"))
    return found


def check_unsent_confirmed(unsent: dict[str, int], confirmed: bool) -> None:
    if not unsent or confirmed:
        return
    total = sum(unsent.values())
    where = "; ".join(f"{path} ({n})" for path, n in sorted(unsent.items()))
    raise refuse(f"this folder holds {total} unsent item(s) (drafts) in: {where}. Nothing was moved. Tell the user "
                 "exactly this, and only if they agree to move the drafts too, call move_folder again with "
                 "confirm_unsent=true.")
