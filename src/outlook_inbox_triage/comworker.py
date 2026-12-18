"""Runs every Outlook call on ONE dedicated background thread.

Outlook's automation interface (COM) insists on being used from the same
thread that set it up. The MCP server itself is asynchronous and could hop
between threads, so all Outlook work is handed to this single worker instead.
It also means two requests never poke Outlook at the same time.
"""
from __future__ import annotations

import asyncio
from concurrent.futures import ThreadPoolExecutor

from outlook_inbox_triage.errors import TriageError


def _com_init() -> None:  # pragma: no cover - needs Windows + pywin32
    import pythoncom
    pythoncom.CoInitialize()


class ComWorker:
    def __init__(self, initializer=_com_init, timeout: float = 120.0):
        self._executor = ThreadPoolExecutor(max_workers=1, thread_name_prefix="outlook-com", initializer=initializer)
        self._timeout = timeout

    async def run(self, fn, *args, timeout: float | None = None):
        """timeout (seconds) overrides the default; long batches ask for more."""
        loop = asyncio.get_running_loop()
        limit = max(timeout or 0, self._timeout)
        try:
            return await asyncio.wait_for(loop.run_in_executor(self._executor, fn, *args), limit)
        except asyncio.TimeoutError as e:
            raise TriageError(
                f"TIMEOUT: Outlook did not answer within {limit:.0f}s. It may be showing a pop-up window "
                "(e.g. a security prompt) - look at Outlook and dismiss it. If not, it may just be busy with a "
                "large batch: the work can still be running, so check the folder before trying again."
            ) from e


class InlineWorker:
    """Test stand-in: runs the function right here, no thread, no COM."""

    async def run(self, fn, *args, timeout: float | None = None):
        return fn(*args)
