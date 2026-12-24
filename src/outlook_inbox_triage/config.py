"""Settings, read from environment variables (set in the MCP client config).

Every setting has a safe default, so the server works with none set.
"""
from __future__ import annotations

import os
from dataclasses import dataclass, field
from pathlib import Path

from outlook_inbox_triage.errors import TriageError


@dataclass(frozen=True)
class Config:
    # Where the statistics database lives. Kept outside the code folder on
    # purpose: it holds email subjects and sender addresses (private data).
    db_path: Path = field(default_factory=lambda: Path.home() / "OutlookTriage" / "triage.db")
    # Name of the folder where "to delete" mail is parked for you to review
    # and empty by hand. The server never deletes anything itself.
    delete_folder: str = "_ToDelete"
    # If non-empty, only these mailboxes (names or email addresses) may be used.
    allowed_mailboxes: frozenset[str] = frozenset()
    # Where to write the activity log (every move/copy/category change).
    log_dir: Path = field(
        default_factory=lambda: Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "outlook-triage-mcp"
    )
    # Safety cap on how many messages one call may list or change.
    max_batch: int = 200
    # ---- the review folder (see docs/REVIEW-FOLDER.md) ----
    # Off switch. While False, the four review_* tools do not exist and drafts.py refuses to run.
    review_enabled: bool = False
    # Folder where Claude may create and edit unsent emails for you to read and send by hand.
    review_folder: str = "_ToReview"
    # Most distinct To + Cc addresses on one item.
    review_max_recipients: int = 10
    # Most characters of text Claude may supply in one call.
    review_max_body: int = 20000
    # If non-empty, every recipient must be in one of these domains (exact match, e.g. "yourcompany.com").
    review_allowed_domains: frozenset[str] = frozenset()
    # Forwarding a message that has attachments carries them along (Outlook's own forward; this server adds none).
    # Refused unless you turn this on.
    review_allow_forward_attachments: bool = False
    # ---- sandboxed folder tools (see docs/FOLDERS.md) ----
    # Off switch. While False, create_folder / move_folder do not exist and folders.py refuses to run.
    folders_enabled: bool = False
    # Limits (the folders Claude may touch are only the delete folder, the review folder, and what is inside them).
    folders_max_depth: int = 3            # levels below the delete/review folder
    folders_max_children: int = 30        # subfolders directly inside one folder
    folders_max_move_items: int = 200     # messages in a folder (and its subfolders) that one move may carry
    folders_max_move_subfolders: int = 5  # subfolders inside the folder being moved


def _int_setting(env, name: str, default: int, minimum: int = 1) -> int:
    raw = str(env.get(name, "")).strip()
    if not raw:
        return default
    try:
        value = int(raw)
    except ValueError:
        raise TriageError(f"The setting {name} must be a whole number, but it is {raw!r}.") from None
    if value < minimum:
        raise TriageError(f"The setting {name} must be at least {minimum}, but it is {value}.")
    return value


def _bool_setting(env, name: str, default: bool) -> bool:
    raw = str(env.get(name, "")).strip().lower()
    if not raw:
        return default
    if raw in ("true", "1", "yes"):
        return True
    if raw in ("false", "0", "no"):
        return False
    raise TriageError(f"The setting {name} must be true or false, but it is {raw!r}.")


def _domains_setting(env, name: str) -> frozenset[str]:
    out = set()
    for part in str(env.get(name, "")).split(","):
        d = part.strip().lower().lstrip("@")
        if not d:
            continue
        if "@" in d or any(c.isspace() for c in d) or "." not in d:
            raise TriageError(f"The setting {name} must be a comma-separated list of domains like "
                              f"'example.com', but it contains {part.strip()!r}.")
        out.add(d)
    return frozenset(out)


def load_config(env: dict | None = None) -> Config:
    env = os.environ if env is None else env
    # The settings used to start with OUTLOOK_TRIAGE_. If an old name is still
    # set, refuse to start: silently ignoring e.g. the mailbox list would widen
    # what the server may touch.
    old = sorted(k for k in env if k.startswith("OUTLOOK_TRIAGE_"))
    if old:
        new = ", ".join(k.replace("OUTLOOK_TRIAGE_", "OUTLOOK_INBOX_TRIAGE_", 1) for k in old)
        raise TriageError(
            f"These settings were renamed: {', '.join(old)}. Rename them to {new} "
            "in your MCP client config, then restart the server."
        )
    base = Config()
    allowed = frozenset(
        m.strip().lower() for m in env.get("OUTLOOK_INBOX_TRIAGE_MAILBOXES", "").split(",") if m.strip()
    )
    return Config(
        db_path=Path(env["OUTLOOK_INBOX_TRIAGE_DB"]) if env.get("OUTLOOK_INBOX_TRIAGE_DB") else base.db_path,
        delete_folder=env.get("OUTLOOK_INBOX_TRIAGE_DELETE_FOLDER", base.delete_folder).strip() or base.delete_folder,
        allowed_mailboxes=allowed,
        log_dir=Path(env["OUTLOOK_INBOX_TRIAGE_LOG_DIR"]) if env.get("OUTLOOK_INBOX_TRIAGE_LOG_DIR") else base.log_dir,
        max_batch=_int_setting(env, "OUTLOOK_INBOX_TRIAGE_MAX_BATCH", base.max_batch),
        review_enabled=_bool_setting(env, "OUTLOOK_INBOX_TRIAGE_REVIEW_ENABLED", base.review_enabled),
        review_folder=env.get("OUTLOOK_INBOX_TRIAGE_REVIEW_FOLDER", base.review_folder).strip() or base.review_folder,
        review_max_recipients=_int_setting(env, "OUTLOOK_INBOX_TRIAGE_REVIEW_MAX_RECIPIENTS", base.review_max_recipients),
        review_max_body=_int_setting(env, "OUTLOOK_INBOX_TRIAGE_REVIEW_MAX_BODY", base.review_max_body),
        review_allowed_domains=_domains_setting(env, "OUTLOOK_INBOX_TRIAGE_REVIEW_ALLOWED_DOMAINS"),
        review_allow_forward_attachments=_bool_setting(
            env, "OUTLOOK_INBOX_TRIAGE_REVIEW_ALLOW_FORWARD_ATTACHMENTS", base.review_allow_forward_attachments),
        folders_enabled=_bool_setting(env, "OUTLOOK_INBOX_TRIAGE_FOLDERS_ENABLED", base.folders_enabled),
        folders_max_depth=_int_setting(env, "OUTLOOK_INBOX_TRIAGE_FOLDERS_MAX_DEPTH", base.folders_max_depth),
        folders_max_children=_int_setting(env, "OUTLOOK_INBOX_TRIAGE_FOLDERS_MAX_CHILDREN", base.folders_max_children),
        folders_max_move_items=_int_setting(
            env, "OUTLOOK_INBOX_TRIAGE_FOLDERS_MAX_MOVE_ITEMS", base.folders_max_move_items),
        folders_max_move_subfolders=_int_setting(
            env, "OUTLOOK_INBOX_TRIAGE_FOLDERS_MAX_MOVE_SUBFOLDERS", base.folders_max_move_subfolders),
    )
