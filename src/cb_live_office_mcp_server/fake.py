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
from collections.abc import Sequence
from dataclasses import dataclass, field, replace
from typing import Literal

from .addressing import check_paragraph, check_target, check_tracking, resolve_text
from .cursor import CursorState
from .backend import (
    EMPTY_HINT,
    MULTI_HINT,
    Content,
    EditorDocument,
    EditorEvents,
    add_comment_params,
    comment_not_found,
    link_refusal,
    reply_not_resolvable,
    style_not_found,
)
from .errors import ErrorCode, InvalidRequest, OfficeError
from .markdown import Block, parse_content
from .model import (
    Capability,
    Comment,
    EditMarker,
    Editor,
    EditResult,
    ListInfo,
    Para,
    ParagraphRangeTarget,
    Paragraphs,
    ParagraphTarget,
    Run,
    Selection,
    SelectionTarget,
    Target,
    TextTarget,
    normalize_runs,
    plan_link,
    style_level,
)

FAKE_USER = "Fake User"  # the profile name the fake editor writes on comments

FAKE_CAPABILITIES: frozenset[Capability] = frozenset(
    {
        Capability.READ,
        Capability.SELECTION,
        Capability.REPLACE,
        Capability.INSERT,
        Capability.DELETE,
        Capability.STYLES,
        Capability.TRACK_CHANGES,
        Capability.PARAGRAPH_IDS,
        Capability.COMMENTS,
        Capability.COMMENT_REPLIES,
        Capability.COMMENT_RESOLVE,
        Capability.LINKS,
        Capability.CURSOR_STATUS,
    }
)

# Paragraph styles every fake document has, as an editor's template would (B6).
FAKE_STYLES: frozenset[str] = frozenset(
    {"Normal", "Title", "Subtitle", "Quote", "List Paragraph", *(f"Heading {n}" for n in range(1, 10))}
)


@dataclass
class _Para:
    text: str
    style: str
    id: str
    list: ListInfo | None = None
    runs: tuple[Run, ...] = ()  # () = plain

    def chars(self) -> list[Run]:
        """One run per character."""
        runs = self.runs or (Run(self.text),)
        return [Run(ch, r.bold, r.italic, r.link) for r in runs for ch in r.text]

    def splice(self, start: int, end: int, new: str) -> None:
        """Replace text[start:end]; like the editors, new text takes the format (and link) of the
        first replaced character, or of the one before when nothing is replaced."""
        if self.runs:
            chars = self.chars()
            at = chars[start] if start < end or start == 0 else chars[start - 1]
            chars[start:end] = [Run(ch, at.bold, at.italic, at.link) for ch in new]
            self.runs = normalize_runs(chars)
        self.text = self.text[:start] + new + self.text[end:]

    def set_link(self, start: int, end: int, url: str | None) -> None:
        chars = self.chars()
        chars[start:end] = [Run(c.text, c.bold, c.italic, url) for c in chars[start:end]]
        self.runs = normalize_runs(chars)


def _style_of(block: Block, body: str = "Normal") -> str:
    """Like the live editors (B5): built-in headings, a list style, else the given body style."""
    if block.level:
        return f"Heading {block.level}"
    return "List Paragraph" if block.list is not None else body


@dataclass(frozen=True)
class Revision:
    kind: Literal["insert", "delete", "format", "link"]
    paragraph: int
    text: str


@dataclass
class FakeDocument:
    id: str  # backend key; the registry assigns the daemon id
    title: str
    track_changes: bool
    paras: list[_Para]
    # start paragraph, start offset, end paragraph, end offset (visible text)
    selection: tuple[int, int, int, int] = (0, 0, 0, 0)
    revisions: list[Revision] = field(default_factory=list)
    comments: list[Comment] = field(default_factory=list)

    def snapshot(self) -> list[Para]:
        return [Para.make(i, p.text, p.style, p.id, list=p.list, runs=p.runs) for i, p in enumerate(self.paras)]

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
        # Agent cursor (B10): every show/clear per document key, in order.
        self.cursor_log: dict[str, list[CursorState | None]] = {}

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
        paragraphs: list[str | tuple[str, str] | Block] | str,
        *,
        track_changes: bool = False,
        active: bool = True,
    ) -> FakeDocument:
        """Open a document; like a real editor, a newly opened one becomes active.

        `paragraphs` is a list of texts, (text, style) pairs or blocks, or one
        string of Markdown content (B4), parsed into blocks.
        """
        if isinstance(paragraphs, str):
            paragraphs = list(parse_content(paragraphs))
        paras = []
        for item in paragraphs:
            if isinstance(item, Block):
                paras.append(_Para(item.text, _style_of(item), self._new_id(), item.list, normalize_runs(item.runs)))
                continue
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
        para = self.docs[doc_id].paras[index]
        para.splice(0, len(para.text), text)

    def user_insert_paragraph(self, doc_id: str, index: int, text: str, style: str = "Normal") -> None:
        self.docs[doc_id].paras.insert(index, _Para(text, style, self._new_id()))

    def user_move_paragraph(self, doc_id: str, index: int, to: int) -> None:
        """Ctrl+Alt+Up/Down: the paragraph keeps its id (S3)."""
        paras = self.docs[doc_id].paras
        paras.insert(to, paras.pop(index))

    def user_delete_paragraph(self, doc_id: str, index: int) -> None:
        del self.docs[doc_id].paras[index]

    def user_enter_at_end(self, doc_id: str, index: int) -> None:
        """Enter at the end of a paragraph: its id moves to the new empty one."""
        paras = self.docs[doc_id].paras
        old = paras[index]
        paras.insert(index + 1, _Para("", old.style, old.id, old.list))  # the list continues
        old.id = self._new_id()

    def user_select(
        self, doc_id: str, paragraph: int, start: int, end: int, end_paragraph: int | None = None
    ) -> None:
        """Select from (paragraph, start) to (end_paragraph or paragraph, end); start == end = cursor."""
        self.docs[doc_id].selection = (paragraph, start, paragraph if end_paragraph is None else end_paragraph, end)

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

    async def show_cursor(self, doc: str, cursor: CursorState | None) -> None:
        self._require(Capability.CURSOR_STATUS)
        self._doc(doc)  # touches nothing in the document
        self.cursor_log.setdefault(doc, []).append(cursor)

    def cursor(self, doc: str) -> CursorState | None:
        """What the fake editor shows now."""
        log = self.cursor_log.get(doc)
        return log[-1] if log else None

    async def list_documents(self) -> list[EditorDocument]:
        if not self.connected:
            raise OfficeError(ErrorCode.NO_EDITOR_CONNECTED, f"{self.editor} is not connected")
        return [self._info(d) for d in self.docs.values()]

    async def get_paragraphs(self, doc: str, start: int = 0, end: int | None = None) -> list[Para]:
        return list((await self.read_paragraphs(doc, start, end)).items)

    async def read_paragraphs(
        self, doc: str, start: int = 0, end: int | None = None, *, formats: bool = False
    ) -> Paragraphs:
        # The fake always knows lists and runs; `formats` only saves the live editors work.
        self._require(Capability.READ)
        if start < 0 or (end is not None and end < start):
            raise InvalidRequest(f"bad paragraph interval {start}..{end}")
        snapshot = self._doc(doc).snapshot()
        return Paragraphs(tuple(snapshot[start:end]), len(snapshot))

    async def get_selection(self, doc: str) -> Selection:
        self._require(Capability.SELECTION)
        d = self._doc(doc)
        sp, so, ep, eo = d.selection
        paras = d.snapshot()[sp : ep + 1]
        if sp == ep:
            text = paras[0].text[so:eo]
        else:
            text = "\n".join([paras[0].text[so:], *(p.text for p in paras[1:-1]), paras[-1].text[:eo]])
        return Selection(text, sp, ep, so, eo, tuple(paras))

    async def resolve_target(self, doc: str, target: ParagraphTarget | ParagraphRangeTarget) -> range:
        self._require(Capability.READ)
        if not isinstance(target, (ParagraphTarget, ParagraphRangeTarget)):
            raise OfficeError(ErrorCode.UNSUPPORTED, f"{target.to_dict()['type']} is not a checked paragraph target")
        return check_target(self._doc(doc).snapshot(), target)

    async def get_track_changes(self, doc: str) -> bool:
        self._require(Capability.TRACK_CHANGES)
        return self._doc(doc).track_changes

    @staticmethod
    def _selected(d: FakeDocument) -> tuple[int, int, int]:
        """The selection as (paragraph, start, end), by the live editors' rules (backend.selection_outcome)."""
        sp, so, ep, eo = d.selection
        if ep == sp + 1 and eo == 0:  # ends at the start of the next paragraph
            ep, eo = sp, len(d.paras[sp].text)
        if ep != sp:
            raise OfficeError(ErrorCode.UNSUPPORTED, "the selection spans more than one paragraph", hint=MULTI_HINT)
        eo = min(eo, len(d.paras[sp].text))
        if eo <= so:
            raise OfficeError(ErrorCode.CONFLICT_NOT_FOUND, f"nothing is selected in {d.id}", hint=EMPTY_HINT)
        return sp, so, eo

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
        elif isinstance(target, SelectionTarget):
            index, start, end = self._selected(d)
        else:
            # Paragraph ranges: B6.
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
        para.splice(start, end, new)
        if isinstance(target, SelectionTarget):
            # Like Word and Writer: the new text stays selected.
            d.selection = (index, start, index, start + len(new))
        if d.track_changes:
            d.revisions += [Revision("delete", index, old), Revision("insert", index, new)]
        marker_id = None
        if marker is not None:
            # The editor assigns the author itself (F13), here always the same user.
            marker_id = f"c{next(self._ids)}"
            d.comments.append(Comment(marker_id, FAKE_USER, marker.comment, new or old, paragraph=index))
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
        anchor: TextTarget | ParagraphTarget,
        where: Literal["before", "after"],
        new: Sequence[Block],
        *,
        track: bool = True,
        marker: EditMarker | None = None,
    ) -> EditResult:
        self._require(Capability.INSERT)
        if where not in ("before", "after"):
            raise InvalidRequest("where must be 'before' or 'after'")
        if not new:
            raise InvalidRequest("nothing to insert")
        d = self._doc(doc)
        check_tracking(d.id, track, d.track_changes)
        if isinstance(anchor, TextTarget):
            index = resolve_text(d.snapshot(), anchor).paragraph
        elif isinstance(anchor, ParagraphTarget):
            index = check_paragraph(d.snapshot(), anchor)
        else:
            raise OfficeError(ErrorCode.UNSUPPORTED, f"cannot anchor an insert on a {anchor.to_dict()['type']} target")
        self.edits_started += 1
        gate = self.edit_gates.get(doc)
        if gate is not None:
            await gate.wait()
        a = d.paras[index]
        body = a.style if a.list is None and not style_level(a.style) else "Normal"
        at = index if where == "before" else index + 1
        added = [_Para(b.text, _style_of(b, body), self._new_id(), b.list, normalize_runs(b.runs)) for b in new]
        d.paras[at:at] = added
        if d.track_changes:
            d.revisions += [Revision("insert", at + k, p.text) for k, p in enumerate(added)]
        marker_id = None
        if marker is not None:
            marker_id = f"c{next(self._ids)}"
            d.comments.append(
                Comment(marker_id, FAKE_USER, marker.comment, "\n".join(p.text for p in added), paragraph=at)
            )
        return EditResult(
            document=d.id,
            old_text="",
            paragraphs=tuple(d.snapshot()[at : at + len(added)]),
            tracked=d.track_changes,
            marker_comment_id=marker_id,
        )

    def _checked(self, d: FakeDocument, track: bool, target: Target) -> range:
        """Tracking and target checks of a paragraph edit, then the edit gate (B6)."""
        check_tracking(d.id, track, d.track_changes)
        if not isinstance(target, (ParagraphTarget, ParagraphRangeTarget)):
            raise OfficeError(ErrorCode.UNSUPPORTED, f"a {target.to_dict()['type']} target is not a checked paragraph target")
        return check_target(d.snapshot(), target)

    async def _gate(self, doc: str) -> None:
        self.edits_started += 1
        gate = self.edit_gates.get(doc)
        if gate is not None:
            await gate.wait()

    def _marker(self, d: FakeDocument, marker: EditMarker | None, anchor: str) -> str | None:
        if marker is None:
            return None
        marker_id = f"c{next(self._ids)}"
        d.comments.append(Comment(marker_id, FAKE_USER, marker.comment, anchor))
        return marker_id

    async def delete_range(
        self,
        doc: str,
        target: ParagraphTarget | ParagraphRangeTarget,
        *,
        track: bool = True,
        marker: EditMarker | None = None,
    ) -> EditResult:
        self._require(Capability.DELETE)
        d = self._doc(doc)
        rng = self._checked(d, track, target)
        await self._gate(doc)
        old = [d.paras[i].text for i in rng]
        if rng.start == 0 and rng.stop == len(d.paras):
            # Like Word and Writer: the body keeps one paragraph, emptied.
            keep = d.paras[0]
            keep.text, keep.runs, keep.list = "", (), None
            del d.paras[1:]
        else:
            del d.paras[rng.start : rng.stop]
        if d.track_changes:
            d.revisions += [Revision("delete", i, t) for i, t in zip(rng, old)]
        return EditResult(
            document=d.id,
            old_text="\n".join(old),
            paragraphs=(),
            tracked=d.track_changes,
            marker_comment_id=self._marker(d, marker, "\n".join(old)),
            deleted=len(old),
        )

    async def set_style(
        self,
        doc: str,
        target: ParagraphTarget | ParagraphRangeTarget,
        style: str,
        *,
        track: bool = True,
        marker: EditMarker | None = None,
    ) -> EditResult:
        self._require(Capability.STYLES)
        d = self._doc(doc)
        rng = self._checked(d, track, target)
        styles = FAKE_STYLES | {p.style for p in d.paras}
        if style not in styles:
            raise style_not_found(d.id, style, styles)
        await self._gate(doc)
        old = tuple(d.paras[i].style for i in rng)
        for i in rng:
            d.paras[i].style = style
            d.paras[i].list = None  # like Word: a paragraph style replaces the list membership
        if d.track_changes:
            d.revisions += [Revision("format", i, style) for i in rng]
        snapshot = d.snapshot()
        return EditResult(
            document=d.id,
            old_text="",
            paragraphs=tuple(snapshot[i] for i in rng),
            tracked=d.track_changes,
            marker_comment_id=self._marker(d, marker, "\n".join(d.paras[i].text for i in rng)),
            old_styles=old,
        )

    def user_set_link(self, doc_id: str, index: int, start: int, end: int, url: str | None) -> None:
        """The user adds, changes or removes a link on characters start..end of a paragraph."""
        self.docs[doc_id].paras[index].set_link(start, end, url)

    async def set_link(
        self,
        doc: str,
        target: TextTarget | SelectionTarget,
        url: str | None,
        expect_url: str | None = None,
        *,
        track: bool = True,
        marker: EditMarker | None = None,
    ) -> EditResult:
        self._require(Capability.LINKS)
        d = self._doc(doc)
        check_tracking(d.id, track, d.track_changes)
        if isinstance(target, TextTarget):
            m = resolve_text(d.snapshot(), target)
            index, start, end = m.paragraph, m.start, m.end
        elif isinstance(target, SelectionTarget):
            index, start, end = self._selected(d)
        else:
            raise OfficeError(ErrorCode.UNSUPPORTED, f"cannot set a link on a {target.to_dict()['type']} target")
        para = d.paras[index]
        plan = plan_link([c.link for c in para.chars()], start, end, url, expect_url)
        if isinstance(plan, dict):
            link_refusal(d.id, target, expect_url, plan)
        await self._gate(doc)
        para.set_link(start, end, url)
        old = para.text[start:end]
        if d.track_changes:
            d.revisions.append(Revision("link", index, old))
        marker_id = None
        if marker is not None:
            marker_id = f"c{next(self._ids)}"
            d.comments.append(Comment(marker_id, FAKE_USER, marker.comment, old, paragraph=index))
        return EditResult(
            document=d.id,
            old_text=old,
            paragraphs=(d.snapshot()[index],),
            tracked=d.track_changes,
            marker_comment_id=marker_id,
            old_links=tuple(plan),
        )

    def user_comment(
        self,
        doc_id: str,
        paragraph: int,
        text: str,
        *,
        author: str = FAKE_USER,
        anchor: str | None = None,
        resolved: bool = False,
        replies: Sequence[tuple[str, str]] = (),
    ) -> Comment:
        """A comment the user (or `author`) wrote, with (author, text) replies."""
        d = self.docs[doc_id]
        cid = f"c{next(self._ids)}"
        thread = tuple(
            Comment(f"c{next(self._ids)}", a, t, "", parent_id=cid, paragraph=paragraph) for a, t in replies
        )
        anchor_text = d.paras[paragraph].text if anchor is None else anchor
        c = Comment(cid, author, text, anchor_text, resolved, None, thread, paragraph)
        d.comments.append(c)
        return c

    async def list_comments(self, doc: str) -> list[Comment]:
        self._require(Capability.COMMENTS)
        d = self._doc(doc)
        # Document order, like the editors; comments outside the body last.
        return sorted(d.comments, key=lambda c: (c.paragraph is None, c.paragraph or 0))

    async def add_comment(
        self,
        doc: str,
        target: Target | None,
        text: str,
        reply_to: str | None = None,
        *,
        label: str | None = None,
    ) -> Comment:
        self._require(Capability.COMMENTS)
        if reply_to is not None:
            self._require(Capability.COMMENT_REPLIES)
        add_comment_params(target, text, reply_to, label)  # same refusals as the live editors
        d = self._doc(doc)
        if reply_to is not None:
            await self._gate(doc)
            i, root = self._thread(d, reply_to)
            # Replies join the root's thread, as list_comments shows them (B7).
            r = Comment(f"c{next(self._ids)}", FAKE_USER, text, "", parent_id=root.id, paragraph=root.paragraph)
            d.comments[i] = replace(root, replies=(*root.replies, r))
            return r
        if isinstance(target, TextTarget):
            m = resolve_text(d.snapshot(), target)
            index, anchor = m.paragraph, d.paras[m.paragraph].text[m.start : m.end]
        else:
            index = check_paragraph(d.snapshot(), target)  # type: ignore[arg-type]
            anchor = d.paras[index].text
        await self._gate(doc)
        # The editor assigns the author itself (F13), here always the same user.
        c = Comment(f"c{next(self._ids)}", FAKE_USER, text, anchor, paragraph=index)
        d.comments.append(c)
        return c

    @staticmethod
    def _thread(d: FakeDocument, cid: str) -> tuple[int, Comment]:
        """The index and top-level comment of the thread holding comment `cid`."""
        for i, c in enumerate(d.comments):
            if c.id == cid or any(r.id == cid for r in c.replies):
                return i, c
        raise comment_not_found(cid)

    async def resolve_comment(
        self, doc: str, comment_id: str, resolved: bool = True, *, label: str | None = None
    ) -> Comment:
        self._require(Capability.COMMENT_RESOLVE)
        d = self._doc(doc)
        await self._gate(doc)
        i, root = self._thread(d, comment_id)
        if root.id != comment_id:
            raise reply_not_resolvable(root.id)
        d.comments[i] = replace(root, resolved=bool(resolved))
        return replace(d.comments[i], replies=())
