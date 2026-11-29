"""Agent cursor (spec §5.2, B10): where a queued or running edit works.

Each edit tool registers an entry for its document before it waits in the
`EditQueue`, marks it running when its turn comes and removes it when it
returns. Per document the editor shows one entry: the running one, else the
oldest queued one. A background task looks the target up with ordinary reads
(heading and paragraph preview); it never delays or fails the edit. The
cursor clears when the last entry goes, or `idle` seconds (default 5) after
the shown state last changed.

Backends show it outside the document (`Backend.show_cursor`): the Word task
pane and the Writer frame's status bar. Publishing errors are logged only.
"""

from __future__ import annotations

import asyncio
import contextlib
import itertools
import logging
from collections.abc import AsyncIterator, Sequence
from dataclasses import dataclass, replace
from typing import TYPE_CHECKING, Any, Literal

from .addressing import resolve_text
from .errors import OfficeError
from .model import Capability, Para, ParagraphRangeTarget, ParagraphTarget, SelectionTarget, TextTarget
from .navigation import resolve_heading

if TYPE_CHECKING:
    from .registry import Resolved

log = logging.getLogger(__name__)

IDLE_CLEAR = 5.0  # seconds (§5.2)
PREVIEW_CHARS = 40

Action = Literal["edit", "comment"]
State = Literal["queued", "running"]

_VERBS = {
    ("edit", "running"): "is editing",
    ("edit", "queued"): "is waiting to edit",
    ("comment", "running"): "is commenting",
    ("comment", "queued"): "is waiting to comment",
}


@dataclass(frozen=True, slots=True)
class HeadingRef:
    """An insert anchored on a heading (index or text)."""

    heading: int | str


@dataclass(frozen=True, slots=True)
class CommentRef:
    """A reply to or resolution of a comment: its anchor paragraph."""

    comment_id: str


Where = TextTarget | ParagraphTarget | ParagraphRangeTarget | SelectionTarget | HeadingRef | CommentRef | None


@dataclass(frozen=True, slots=True)
class Location:
    paragraph: int
    id: str | None
    hash: str
    heading: str | None  # the section's heading (the paragraph itself if it is one)
    preview: str | None  # first words; None when the paragraph is the heading


@dataclass(frozen=True, slots=True)
class CursorState:
    """What the editor shows. No document text beyond heading and preview."""

    label: str
    action: Action
    state: State
    location: Location | None = None

    @property
    def text(self) -> str:
        head = f"{self.label} {_VERBS[(self.action, self.state)]}"
        loc = self.location
        if loc is None:
            return f"{head}…"
        parts = [p for p in (loc.heading, loc.preview) if p]
        return f"{head}: {' › '.join(parts)}" if parts else f"{head}…"

    def to_wire(self) -> dict[str, Any]:
        loc = self.location
        return {
            "text": self.text,
            "label": self.label,
            "action": self.action,
            "state": self.state,
            "paragraph": None if loc is None else loc.paragraph,
            "id": None if loc is None else loc.id,
            "hash": None if loc is None else loc.hash,
            "heading": None if loc is None else loc.heading,
            "preview": None if loc is None else loc.preview,
        }


def shorten(text: str, limit: int = PREVIEW_CHARS) -> str:
    """First words of `text`, cut at a word boundary, with "…" when cut."""
    text = " ".join(text.split())
    if len(text) <= limit:
        return text
    cut = text[:limit]
    space = cut.rfind(" ")
    if space >= limit // 2:
        cut = cut[:space]
    return cut.rstrip(" ,;:.-–—") + "…"


def location_of(paras: Sequence[Para], index: int) -> Location | None:
    """Heading and preview of paragraph `index`; `paras` start at paragraph 0."""
    if not 0 <= index < len(paras):
        return None
    p = paras[index]
    if p.level:
        return Location(index, p.id, p.hash, shorten(p.text) or None, None)
    heading = next((q.text for q in reversed(paras[:index]) if q.level), None)
    return Location(index, p.id, p.hash, shorten(heading) if heading else None, shorten(p.text) or None)


async def locate(doc: Resolved, where: Where) -> Location | None:
    """Look `where` up with reads; None if it cannot be found now (the edit decides)."""
    backend, key = doc.backend, doc.key
    index: int | None
    paras: Sequence[Para] | None = None
    if isinstance(where, ParagraphTarget):
        index = where.paragraph
    elif isinstance(where, ParagraphRangeTarget):
        index = where.start
    elif isinstance(where, SelectionTarget):
        index = (await backend.get_selection(key)).start_paragraph
    elif isinstance(where, TextTarget):
        paras = (await backend.read_paragraphs(key, 0, None)).items
        index = resolve_text(paras, where).paragraph
    elif isinstance(where, HeadingRef):
        paras = (await backend.read_paragraphs(key, 0, None)).items
        index = resolve_heading(paras, where.heading)
    elif isinstance(where, CommentRef):
        index = None
        for c in await backend.list_comments(key):
            if c.id == where.comment_id or any(r.id == where.comment_id for r in c.replies):
                index = c.paragraph
                break
    else:
        return None
    if index is None:
        return None
    if paras is None:
        paras = (await backend.read_paragraphs(key, 0, index + 1)).items
    return location_of(paras, index)


class _Entry:
    __slots__ = ("seq", "doc", "cursor", "lookup")

    def __init__(self, seq: int, doc: Resolved, cursor: CursorState) -> None:
        self.seq = seq
        self.doc = doc
        self.cursor = cursor
        self.lookup: asyncio.Task[None] | None = None


class _Shown:
    """Per document: entries, what the editor shows, and the publisher task."""

    __slots__ = ("doc", "entries", "want", "sent", "task", "timer", "expired")

    def __init__(self, doc: Resolved) -> None:
        self.doc = doc
        self.entries: list[_Entry] = []
        self.want: CursorState | None = None
        self.sent: CursorState | None = None
        self.task: asyncio.Task[None] | None = None
        self.timer: asyncio.TimerHandle | None = None
        self.expired: CursorState | None = None  # cleared by the idle timer; not shown again


class CursorBoard:
    def __init__(self, *, idle: float = IDLE_CLEAR) -> None:
        self.idle = idle
        self._docs: dict[str, _Shown] = {}
        self._seq = itertools.count()

    def shown(self, document: str) -> CursorState | None:
        """What the editor of `document` (daemon id) should show now."""
        s = self._docs.get(document)
        return None if s is None else s.want

    @contextlib.asynccontextmanager
    async def edit(self, doc: Resolved, label: str, action: Action, where: Where) -> AsyncIterator[_Entry | None]:
        """Register an edit as queued; the caller marks it running with `running()`."""
        if Capability.CURSOR_STATUS not in doc.backend.capabilities():
            yield None
            return
        s = self._docs.get(doc.id)
        if s is None:
            s = self._docs[doc.id] = _Shown(doc)
        entry = _Entry(next(self._seq), doc, CursorState(label, action, "queued"))
        s.entries.append(entry)
        if where is not None:
            entry.lookup = asyncio.create_task(self._lookup(entry, where))
        self._update(s)
        try:
            yield entry
        finally:
            if entry.lookup is not None:
                entry.lookup.cancel()
            s.entries.remove(entry)
            self._update(s)

    def running(self, entry: _Entry | None) -> None:
        if entry is None:
            return
        entry.cursor = replace(entry.cursor, state="running")
        s = self._docs.get(entry.doc.id)
        if s is not None:
            # The running edit goes first, the rest stay in arrival order.
            s.entries.sort(key=lambda e: (e.cursor.state != "running", e.seq))
            self._update(s)

    async def close(self) -> None:
        for s in list(self._docs.values()):
            if s.timer is not None:
                s.timer.cancel()
            if s.task is not None:
                s.task.cancel()
            for e in s.entries:
                if e.lookup is not None:
                    e.lookup.cancel()
        self._docs.clear()

    # --- internals -----------------------------------------------------------

    async def _lookup(self, entry: _Entry, where: Where) -> None:
        try:
            loc = await locate(entry.doc, where)
        except (OfficeError, LookupError, ValueError) as exc:
            log.debug("cursor lookup for %s failed: %s", entry.doc.id, exc)
            return
        except Exception:  # noqa: BLE001  (never disturb the edit)
            log.exception("cursor lookup for %s failed", entry.doc.id)
            return
        if loc is not None:
            entry.cursor = replace(entry.cursor, location=loc)
            s = self._docs.get(entry.doc.id)
            if s is not None:
                self._update(s)

    def _update(self, s: _Shown) -> None:
        want = s.entries[0].cursor if s.entries else None
        if want == s.expired:
            want = None
        else:
            s.expired = None
        if want == s.want:
            return
        s.want = want
        if s.timer is not None:
            s.timer.cancel()
            s.timer = None
        if want is not None:
            s.timer = asyncio.get_running_loop().call_later(self.idle, self._expire, s, want)
        if s.task is None or s.task.done():
            s.task = asyncio.create_task(self._publish(s))

    def _expire(self, s: _Shown, state: CursorState) -> None:
        s.timer = None
        if s.want == state:
            s.expired = state
            self._update(s)

    async def _publish(self, s: _Shown) -> None:
        # Latest wins: intermediate states are skipped, never queued up.
        while s.sent != s.want:
            want = s.want
            try:
                await s.doc.backend.show_cursor(s.doc.key, want)
            except Exception as exc:  # noqa: BLE001  (the cursor must never break an edit)
                log.debug("cursor for %s not shown: %s", s.doc.id, exc)
            s.sent = want
        if not s.entries and s.want is None and self._docs.get(s.doc.id) is s:
            if s.timer is not None:
                s.timer.cancel()
            del self._docs[s.doc.id]
