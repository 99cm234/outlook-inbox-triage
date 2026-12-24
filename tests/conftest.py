import os

# Settings in the developer's own environment must never change test outcomes (the server reads them at import).
for _name in [k for k in os.environ if k.startswith(("OUTLOOK_INBOX_TRIAGE_", "OUTLOOK_TRIAGE_"))]:
    del os.environ[_name]

import pytest  # noqa: E402

from tests.fakes import ADDED_FOLDERS, FORBIDDEN_CALLS, MOVED_FOLDERS, make_world  # noqa: E402


@pytest.fixture
def world():
    return make_world()


@pytest.fixture(autouse=True)
def _spy_clean():
    """Fails any test during which code called Send/Delete/Remove/Display on the pretend Outlook."""
    FORBIDDEN_CALLS.clear()
    ADDED_FOLDERS.clear()
    MOVED_FOLDERS.clear()
    yield
    assert not FORBIDDEN_CALLS, f"a forbidden Outlook call was made: {FORBIDDEN_CALLS}"
