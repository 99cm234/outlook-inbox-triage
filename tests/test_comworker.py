import asyncio
import time

import pytest

from outlook_inbox_triage.comworker import ComWorker
from outlook_inbox_triage.errors import TriageError


def test_slow_call_times_out_with_a_helpful_message():
    w = ComWorker(initializer=lambda: None, timeout=0.05)
    with pytest.raises(TriageError, match="TIMEOUT.*busy with a large batch"):
        asyncio.run(w.run(time.sleep, 0.3))


def test_a_longer_timeout_can_be_asked_for():
    w = ComWorker(initializer=lambda: None, timeout=0.05)
    assert asyncio.run(w.run(lambda: (time.sleep(0.2), "done")[1], timeout=2)) == "done"
