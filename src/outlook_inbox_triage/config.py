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
        max_batch=int(env.get("OUTLOOK_INBOX_TRIAGE_MAX_BATCH", base.max_batch)),
    )
