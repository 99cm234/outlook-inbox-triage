"""Tripwires. If one of these fails, someone added a capability this project promises never to have.

Do not 'fix' a failure by editing the list. First ask: is this change really safe,
and has the project owner agreed? Then update docs/SAFETY.md and this test together.

Two carve-outs: drafts.py (and only drafts.py) may compose unsent mail in the review folder, and
folders.py (and only folders.py) may create and move folders inside the delete and review folders.
"""
import re
from pathlib import Path

SRC = Path(__file__).resolve().parent.parent / "src" / "outlook_inbox_triage"

# Outlook calls that send, delete, or change rules/folders/attachments. None may appear in ANY file,
# drafts.py included.
FORBIDDEN_EVERYWHERE = [
    r"\.Send\s*\(", r"\.Delete\s*\(", r"\.Remove\s*\(",
    r"\.Rules\b", r"CreateItem", r"\.Display\s*\(", r"SaveAs", r"\.SaveAsFile", r"ClearConversationIndex",
    r"EmptyFolder", r"\.Folders\.Remove", r"\.Name\s*=(?!=)",   # no folder delete, no rename
     r"\.PermanentlyDelete", r"\.MarkAsTask",
    r"\.Attachments\.Add", r"\.Attachments\.Remove",
    r"(?i)\.bcc\s*=(?!=)",       # Bcc is never written, anywhere
    r"\.Type\s*=(?!=)",          # a recipient's type is never changed (that is how Bcc would be made)
    r"\.Close\s*\((?!OL_DISCARD\))",   # Close may only ever DISCARD unsaved changes
    r"Dispatch\s*\(",  # would start Outlook ourselves
    r"\bsmtplib\b", r"\bsubprocess\b", r"\bos\.system\b", r"\beval\s*\(", r"\bexec\s*\(",
]

# Composing mail: allowed ONLY in drafts.py (any variable name, so renaming `item` cannot bypass this).
COMPOSE_ONLY_IN_DRAFTS = [
    r"\.Reply\b", r"\.ReplyAll\b", r"\.Forward\b", r"\.Items\.Add", r"\.Recipients\.(Add|ResolveAll)",
    r"\.(To|CC|Subject|Body|HTMLBody|BodyFormat)\s*=(?!=)",
]
COMPOSE_FILES = {"drafts.py"}

# Creating and moving folders: allowed ONLY in folders.py (which has no rules; folder_guard.py decides).
FOLDER_ONLY_IN_FOLDERS = [r"\.Folders\.Add", r"\.MoveTo\b"]
FOLDER_FILES = {"folders.py"}

# Properties assigned on Outlook items: only categories anywhere; drafts.py may also write message content.
ALLOWED_ASSIGNMENTS = {"Categories"}
DRAFTS_ASSIGNMENTS = {"Subject", "Body", "HTMLBody", "BodyFormat", "To", "CC"}

# The only tools whose names may suggest writing mail.
REVIEW_TOOL_NAMES = {"review_create", "review_reply", "review_forward", "review_edit"}
FOLDER_TOOL_NAMES = {"create_folder", "move_folder"}
BANNED_NAME_PARTS = ("send", "delete", "remove", "forward", "reply", "rule", "draft", "empty", "purge", "create_folder", "move_folder", "rename")


def source_files():
    return sorted(SRC.glob("*.py"))


def code_lines(f):
    for n, line in enumerate(f.read_text(encoding="utf-8").splitlines(), 1):
        yield n, line, line.split("#")[0]


def test_no_forbidden_outlook_calls_in_source():
    hits = []
    for f in source_files():
        for n, line, code in code_lines(f):
            for pat in FORBIDDEN_EVERYWHERE:
                if re.search(pat, code):
                    hits.append(f"{f.name}:{n}: {line.strip()}")
    assert not hits, "Forbidden Outlook capability found:\n" + "\n".join(hits)


def test_compose_calls_exist_only_in_drafts_py():
    hits = []
    for f in source_files():
        if f.name in COMPOSE_FILES:
            continue
        for n, line, code in code_lines(f):
            for pat in COMPOSE_ONLY_IN_DRAFTS:
                if re.search(pat, code):
                    hits.append(f"{f.name}:{n}: {line.strip()}")
    assert not hits, "Only drafts.py may compose mail:\n" + "\n".join(hits)


def test_folder_calls_exist_only_in_folders_py():
    hits = []
    for f in source_files():
        if f.name in FOLDER_FILES:
            continue
        for n, line, code in code_lines(f):
            for pat in FOLDER_ONLY_IN_FOLDERS:
                if re.search(pat, code):
                    hits.append(f"{f.name}:{n}: {line.strip()}")
    assert not hits, "Only folders.py may create or move folders:\n" + "\n".join(hits)


def test_the_folder_tripwire_is_not_vacuous():
    text = (SRC / "folders.py").read_text(encoding="utf-8")
    for pat in FOLDER_ONLY_IN_FOLDERS:
        assert re.search(pat, text), f"folders.py no longer matches {pat!r}: update this test and docs/SAFETY.md"


def test_folders_py_assigns_no_outlook_properties_and_has_no_rules_of_its_own():
    pattern = re.compile(r"\w\.([A-Z][A-Za-z]*)\s*=(?!=)")
    for _, _, code in code_lines(SRC / "folders.py"):
        assert not pattern.search(code), code
    # policy lives in folder_guard.py: folders.py must not read config limits itself
    assert "config.folders_max" not in (SRC / "folders.py").read_text(encoding="utf-8")


def test_the_compose_tripwire_is_not_vacuous():
    text = (SRC / "drafts.py").read_text(encoding="utf-8")
    for pat in COMPOSE_ONLY_IN_DRAFTS:
        assert re.search(pat, text), f"drafts.py no longer matches {pat!r}: update this test and docs/SAFETY.md"


def test_only_expected_properties_are_ever_assigned_on_items():
    pattern = re.compile(r"\bitem\.([A-Za-z_]+)\s*=(?!=)")
    found = set()
    for f in source_files():
        if f.name in COMPOSE_FILES:
            continue
        for _, _, code in code_lines(f):
            found.update(pattern.findall(code))
    assert found <= ALLOWED_ASSIGNMENTS, f"Unexpected item properties assigned: {found - ALLOWED_ASSIGNMENTS}"


def test_drafts_py_assigns_only_message_content_properties():
    pattern = re.compile(r"\w\.([A-Z][A-Za-z]*)\s*=(?!=)")   # any variable name
    found = set()
    for _, _, code in code_lines(SRC / "drafts.py"):
        found.update(pattern.findall(code))
    assert found <= DRAFTS_ASSIGNMENTS, f"drafts.py assigns unexpected properties: {found - DRAFTS_ASSIGNMENTS}"


def test_html_is_only_written_through_the_sanitized_path():
    lines = [(n, code) for n, _, code in code_lines(SRC / "drafts.py") if re.search(r"\.HTMLBody\s*=(?!=)", code)]
    assert lines, "expected drafts.py to write HTMLBody"
    for n, code in lines:
        # one single writer; its callers get the value from _compose_html, which insists on SafeHtml
        assert code.strip() == "item.HTMLBody = value", f"drafts.py:{n}: HTMLBody written some other way"
    assert "isinstance(fragment, rg.SafeHtml)" in (SRC / "drafts.py").read_text(encoding="utf-8")


def test_tool_names_do_not_suggest_dangerous_actions():
    import asyncio

    from outlook_inbox_triage import server
    for t in asyncio.run(server.mcp.list_tools()):
        if t.name in REVIEW_TOOL_NAMES or t.name in FOLDER_TOOL_NAMES:
            continue
        assert not any(b in t.name for b in BANNED_NAME_PARTS), t.name


def test_review_tools_are_exactly_the_four_expected_names():
    import asyncio

    from outlook_inbox_triage import server
    from outlook_inbox_triage.config import Config
    fresh = server._Server("t")
    a = server.App()
    a.config = Config(review_enabled=True)
    server.register_review_tools(fresh, a)
    names = {t.name for t in asyncio.run(fresh.list_tools())}
    assert names == REVIEW_TOOL_NAMES
    assert REVIEW_TOOL_NAMES == set(server.REVIEW_TOOLS)


def test_folder_tools_are_exactly_the_two_expected_names():
    import asyncio

    from outlook_inbox_triage import server
    from outlook_inbox_triage.config import Config
    fresh = server._Server("t")
    a = server.App()
    a.config = Config(folders_enabled=True)
    server.register_folder_tools(fresh, a)
    names = {t.name for t in asyncio.run(fresh.list_tools())}
    assert names == FOLDER_TOOL_NAMES
    assert FOLDER_TOOL_NAMES == set(server.FOLDER_TOOLS)
