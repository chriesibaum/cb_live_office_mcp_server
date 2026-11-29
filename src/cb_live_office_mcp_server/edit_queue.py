"""Per-document edit queue (spec §4.1 Daemon, D6).

Edits to one document run one at a time, in arrival order, across all agent
sessions. Edits to other documents and all reads never wait here. The queue
only orders edits: every target and tracking check happens inside the
backend's transaction once the edit's turn comes, so a queued edit is judged
against the document as it is then, not as it was when the call arrived.
"""

from __future__ import annotations

import asyncio
from collections.abc import AsyncIterator
from contextlib import asynccontextmanager


class _Slot:
    __slots__ = ("lock", "pending")

    def __init__(self) -> None:
        self.lock = asyncio.Lock()  # FIFO: waiters acquire in arrival order
        self.pending = 0  # running + waiting


class EditQueue:
    def __init__(self) -> None:
        self._slots: dict[str, _Slot] = {}

    @asynccontextmanager
    async def turn(self, document: str) -> AsyncIterator[None]:
        """Wait for this document's earlier edits, then hold it until the block exits.

        `document` is the daemon id, which is never reused, so a closed and
        reopened document starts with a fresh queue. A caller cancelled while
        waiting (its shim went away) simply leaves the queue.
        """
        slot = self._slots.get(document)
        if slot is None:
            slot = self._slots[document] = _Slot()
        slot.pending += 1
        try:
            async with slot.lock:
                yield
        finally:
            slot.pending -= 1
            if slot.pending == 0:
                del self._slots[document]

    def pending(self, document: str) -> int:
        """Edits running or waiting on `document` (for status display, B10/B11)."""
        slot = self._slots.get(document)
        return 0 if slot is None else slot.pending
