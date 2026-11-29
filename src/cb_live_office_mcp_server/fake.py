"""In-memory editor for tests and development without Word or LibreOffice.

`FakeBackend` implements the `Backend` protocol. The `user_*` methods play
the human at the keyboard, so tests can change the document between an
agent's read and its edit. It follows the editor behaviour observed in the
spikes where it matters for conflict handling, e.g. a paragraph id follows
the paragraph mark when Enter is pressed at the end of a paragraph (S3).

Features not built yet are left out of `capabilities()` and raise
UNSUPPORTED, exactly as a real backend without them would.
"""

from __future__ import annotations

import asyncio
import itertools
from dataclasses import dataclass, field
from typing import Literal

from .addressing import check_paragraph, check_tracking, resolve_text
from .backend import Content, EditorDocument, EditorEvents
from .errors import ErrorCode, InvalidRequest, OfficeError
from .model import (
    Capability,
    Comment,
    Editor,
    EditMarker,
    EditResult,
    Para,
    Paragraphs,
    ParagraphTarget,
    Selection,
    Target,
    TextTarget,
)

FAKE_USER = "Fake User"  # the profile name the fake editor writes on comments

FAKE_CAPABILITIES: frozenset[Capability] = frozenset(
    {
        Capability.READ,
        Capability.SELECTION,
        Capability.REPLACE,
        Capability.TRACK_CHANGES,
        Capability.PARAGRAPH_IDS,
    }
)


@dataclass
class _Para:
    text: str
    style: str
    id: str


@dataclass(frozen=True)
class Revision:
    kind: Literal["insert", "delete"]
    paragraph: int
    text: str


@dataclass
class FakeDocument:
    id: str  # backend key; the registry assigns the daemon id
    title: str
    track_changes: bool
    paras: list[_Para]
    selection: tuple[int, int, int] = (0, 0, 0)  # paragraph, start, end offsets
    revisions: list[Revision] = field(default_factory=list)
    comments: list[Comment] = field(default_factory=list)

    def snapshot(self) -> list[Para]:
        return [Para.make(i, p.text, p.style, p.id) for i, p in enumerate(self.paras)]

    @property
    def texts(self) -> list[str]:
        return [p.text for p in self.paras]


class FakeBackend:
    def __init__(
        self,
        editor: Editor = Editor.FAKE,
        capabilities: frozenset[Capability] = FAKE_CAPABILITIES,
    ) -> None:
        self.editor = editor
        self._capabilities = frozenset(capabilities)
        self.docs: dict[str, FakeDocument] = {}  # keyed by backend key
        self.connected = True
        self.busy = False
        self._ids = itertools.count(1)
        self.active: str | None = None  # key of the document window with focus
        self._listener: EditorEvents | None = None
        # Per document key: an edit waits on the event after its checks and
        # before its write, like a Word transaction between its read sync and
        # its final write sync. Lets tests hold an edit in flight.
        self.edit_gates: dict[str, asyncio.Event] = {}
        self.edits_started = 0  # edits that passed their checks

    def set_listener(self, listener: EditorEvents | None) -> None:
        """Like a real backend on connect: report what is already open and active."""
        self._listener = listener
        if listener is not None and self.connected:
            for d in self.docs.values():
                listener.document_opened(self, self._info(d), active=d.id == self.active)

    # --- test setup and simulated user ------------------------------------

    def _new_id(self) -> str:
        return f"p{next(self._ids)}"

    def add_document(
        self,
        doc_id: str,
        title: str,
        paragraphs: list[str | tuple[str, str]],
        *,
        track_changes: bool = False,
        active: bool = True,
    ) -> FakeDocument:
        """Open a document; like a real editor, a newly opened one becomes active."""
        paras = []
        for item in paragraphs:
            text, style = (item, "Normal") if isinstance(item, str) else item
            paras.append(_Para(text, style, self._new_id()))
        doc = FakeDocument(doc_id, title, track_changes, paras)
        self.docs[doc_id] = doc
        if active:
            self.active = doc_id
        if self._listener is not None and self.connected:
            self._listener.document_opened(self, self._info(doc), active=active)
        return doc

    def user_activate(self, doc_id: str | None) -> None:
        """Switch to a document window; None = no document window has focus."""
        self.active = doc_id
        if self._listener is not None:
            self._listener.document_activated(self, doc_id)

    def user_close(self, doc_id: str, *, notify: bool = True) -> None:
        """Close a document. notify=False simulates a lost event."""
        del self.docs[doc_id]
        if self.active == doc_id:
            self.active = None
        if notify and self._listener is not None:
            self._listener.document_closed(self, doc_id)

    def user_rename(self, doc_id: str, title: str) -> None:
        """Save As: the title changes, the document (and its daemon id) stays."""
        self.docs[doc_id].title = title

    def user_quit(self) -> None:
        """The editor goes away (pane closed, LibreOffice quit)."""
        self.connected = False
        self.docs.clear()
        self.active = None
        if self._listener is not None:
            self._listener.editor_disconnected(self)

    def user_set_text(self, doc_id: str, index: int, text: str) -> None:
        self.docs[doc_id].paras[index].text = text

    def user_insert_paragraph(self, doc_id: str, index: int, text: str, style: str = "Normal") -> None:
        self.docs[doc_id].paras.insert(index, _Para(text, style, self._new_id()))

    def user_enter_at_end(self, doc_id: str, index: int) -> None:
        """Enter at the end of a paragraph: its id moves to the new empty one."""
        paras = self.docs[doc_id].paras
        old = paras[index]
        paras.insert(index + 1, _Para("", old.style, old.id))
        old.id = self._new_id()

    def user_select(self, doc_id: str, paragraph: int, start: int, end: int) -> None:
        self.docs[doc_id].selection = (paragraph, start, end)

    def user_set_tracking(self, doc_id: str, on: bool) -> None:
        self.docs[doc_id].track_changes = on

    # --- Backend protocol -------------------------------------------------

    def capabilities(self) -> frozenset[Capability]:
        return self._capabilities

    def _doc(self, doc_id: str) -> FakeDocument:
        if not self.connected:
            raise OfficeError(ErrorCode.NO_EDITOR_CONNECTED, f"{self.editor} is not connected")
        if self.busy:
            raise OfficeError(
                ErrorCode.EDITOR_BUSY,
                f"{self.editor} is not responding",
                hint="Ask the user to close any open dialog, then retry.",
            )
        try:
            return self.docs[doc_id]
        except KeyError:
            raise OfficeError(ErrorCode.DOCUMENT_NOT_FOUND, f"no document {doc_id!r}") from None

    def _require(self, cap: Capability) -> None:
        if cap not in self._capabilities:
            raise OfficeError(ErrorCode.UNSUPPORTED, f"{self.editor} does not support {cap}")

    def _not_built(self, cap: Capability) -> OfficeError:
        return OfficeError(ErrorCode.UNSUPPORTED, f"fake backend does not implement {cap} yet")

    @staticmethod
    def _info(d: FakeDocument) -> EditorDocument:
        return EditorDocument(d.id, d.title, d.track_changes)

    async def list_documents(self) -> list[EditorDocument]:
        if not self.connected:
            raise OfficeError(ErrorCode.NO_EDITOR_CONNECTED, f"{self.editor} is not connected")
        return [self._info(d) for d in self.docs.values()]

    async def get_paragraphs(self, doc: str, start: int = 0, end: int | None = None) -> list[Para]:
        return list((await self.read_paragraphs(doc, start, end)).items)

    async def read_paragraphs(self, doc: str, start: int = 0, end: int | None = None) -> Paragraphs:
        self._require(Capability.READ)
        if start < 0 or (end is not None and end < start):
            raise InvalidRequest(f"bad paragraph interval {start}..{end}")
        snapshot = self._doc(doc).snapshot()
        return Paragraphs(tuple(snapshot[start:end]), len(snapshot))

    async def get_selection(self, doc: str) -> Selection:
        self._require(Capability.SELECTION)
        d = self._doc(doc)
        index, a, b = d.selection
        return Selection(d.paras[index].text[a:b], index, index)

    async def get_track_changes(self, doc: str) -> bool:
        self._require(Capability.TRACK_CHANGES)
        return self._doc(doc).track_changes

    async def replace_range(
        self,
        doc: str,
        target: Target,
        new: Content,
        *,
        track: bool = True,
        marker: EditMarker | None = None,
    ) -> EditResult:
        self._require(Capability.REPLACE)
        d = self._doc(doc)
        # Check, then write, as one editor transaction.
        check_tracking(d.id, track, d.track_changes)
        if isinstance(target, TextTarget):
            m = resolve_text(d.snapshot(), target)
            index, start, end = m.paragraph, m.start, m.end
        elif isinstance(target, ParagraphTarget):
            index = check_paragraph(d.snapshot(), target)
            start, end = 0, len(d.paras[index].text)
        else:
            # Selection: B3. Paragraph ranges: B6.
            raise OfficeError(
                ErrorCode.UNSUPPORTED,
                f"fake backend cannot replace a {target.to_dict()['type']} target yet",
            )
        self.edits_started += 1
        gate = self.edit_gates.get(doc)
        if gate is not None:
            await gate.wait()
        para = d.paras[index]
        old = para.text[start:end]
        para.text = para.text[:start] + new + para.text[end:]
        if d.track_changes:
            d.revisions += [Revision("delete", index, old), Revision("insert", index, new)]
        marker_id = None
        if marker is not None:
            # The editor assigns the author itself (F13), here always the same user.
            marker_id = f"c{next(self._ids)}"
            d.comments.append(Comment(marker_id, FAKE_USER, marker.comment, new or old))
        return EditResult(
            document=d.id,
            old_text=old,
            paragraphs=(d.snapshot()[index],),
            tracked=d.track_changes,
            marker_comment_id=marker_id,
        )

    async def insert(
        self,
        doc: str,
        anchor: Target,
        where: Literal["before", "after"],
        new: Content,
        *,
        track: bool = True,
    ) -> EditResult:
        raise self._not_built(Capability.INSERT)

    async def delete_range(self, doc: str, target: Target, *, track: bool = True) -> EditResult:
        raise self._not_built(Capability.DELETE)

    async def set_style(
        self, doc: str, target: Target, style: str, *, track: bool = True
    ) -> EditResult:
        raise self._not_built(Capability.STYLES)

    async def list_comments(self, doc: str) -> list[Comment]:
        raise self._not_built(Capability.COMMENTS)

    async def add_comment(
        self, doc: str, target: Target, text: str, reply_to: str | None = None
    ) -> Comment:
        raise self._not_built(Capability.COMMENTS)
