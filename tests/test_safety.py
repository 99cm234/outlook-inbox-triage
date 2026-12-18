"""Tripwires. If one of these fails, someone added a capability this project promises never to have.

Do not 'fix' a failure by editing the list. First ask: is this change really safe,
and has the project owner agreed? Then update docs/SAFETY.md and this test together.
"""
import re
from pathlib import Path

SRC = Path(__file__).resolve().parent.parent / "src" / "outlook_inbox_triage"

# Outlook calls that send, delete, or change rules/folders/attachments. None may appear in our code.
FORBIDDEN = [
    r"\.Send\s*\(", r"\.Delete\s*\(", r"\.Remove\s*\(", r"\.Forward\b", r"\.Reply\b", r"\.ReplyAll\b",
    r"\.Rules\b", r"CreateItem", r"\.Display\s*\(", r"SaveAs", r"\.SaveAsFile", r"ClearConversationIndex",
    r"EmptyFolder", r"\.Folders\.Add", r"\.Folders\.Remove", r"\.PermanentlyDelete", r"\.MarkAsTask",
    r"\.Subject\s*=", r"\.Body\s*=", r"\.HTMLBody\s*=",  # we never edit message content
    r"Dispatch\s*\(",  # would start Outlook ourselves
    r"\bsmtplib\b", r"\bsubprocess\b", r"\bos\.system\b", r"\beval\s*\(", r"\bexec\s*\(",
]

# The only properties we ever assign on an Outlook item.
ALLOWED_ASSIGNMENTS = {"Categories"}


def source_files():
    return sorted(SRC.glob("*.py"))


def test_no_forbidden_outlook_calls_in_source():
    hits = []
    for f in source_files():
        for n, line in enumerate(f.read_text(encoding="utf-8").splitlines(), 1):
            code = line.split("#")[0]
            for pat in FORBIDDEN:
                if re.search(pat, code):
                    hits.append(f"{f.name}:{n}: {line.strip()}")
    assert not hits, "Forbidden Outlook capability found:\n" + "\n".join(hits)


def test_only_categories_is_ever_assigned_on_items():
    pattern = re.compile(r"\bitem\.([A-Za-z_]+)\s*=(?!=)")
    found = set()
    for f in source_files():
        for line in f.read_text(encoding="utf-8").splitlines():
            found.update(pattern.findall(line.split("#")[0]))
    assert found <= ALLOWED_ASSIGNMENTS, f"Unexpected item properties assigned: {found - ALLOWED_ASSIGNMENTS}"


def test_tool_names_do_not_suggest_dangerous_actions():
    import asyncio

    from outlook_inbox_triage import server
    banned = ("send", "delete", "remove", "forward", "reply", "rule", "draft", "empty", "purge", "create_folder")
    for t in asyncio.run(server.mcp.list_tools()):
        assert not any(b in t.name for b in banned), t.name
