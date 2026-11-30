"""Interface every editor backend implements (spec §4.2).

Backends stay thin: they read and write the live document. Addressing and
conflict rules are defined in `addressing` and run *inside* the backend's
editor transaction, so the check and the write see the same document state.

Documents are named by the backend's own *key* (a Word pane's session id, a
Writer component's RuntimeUID, ...). The daemon's `DocumentRegistry` maps
keys to the `w1`/`lo1` ids agents see (D23); backends never invent those.
Backends push document events to the registry through `EditorEvents`, and
`list_documents()` lets the registry reconcile in case an event was missed.

`marker` on an edit asks for the `[label] edited` comment (spec §5.1); it is
written in the same transaction and undo step as the edit (N4).

Edit methods take `track` (spec §5 rule 6). The backend checks it with
`addressing.check_tracking` inside the same transaction as the target check,
so both see the document as it is when the edit runs, and it never writes the
editor's tracking switch. The daemon's `EditQueue` runs at most one edit per
document at a time, so a transaction that needs several editor round trips
(Word: reads and checks, then one final write sync) cannot interleave with
another agent's edit.
"""

from __future__ import annotations

from collections.abc import Sequence
from dataclasses import dataclass, replace
from typing import TYPE_CHECKING, Any, Literal, Protocol

from .addressing import (
    TextMatch,
    check_tracking,
    paragraph_changed,
    range_changed,
    select_match,
)
from .errors import ErrorCode, OfficeError
from .markdown import Block
from .model import (
    MAX_LEVEL,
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
)
from .navigation import OUTSIDE_HINT

if TYPE_CHECKING:
    from .cursor import CursorState

# Replacement text: plain, one paragraph. Inserts take parsed blocks (B5).
Content = str


@dataclass(frozen=True, slots=True)
class EditorDocument:
    """An open document as its editor reports it."""

    key: str  # backend-native, stable while the document is open
    title: str
    track_changes: bool


class EditorEvents(Protocol):
    """What a backend reports as it happens. Called on the daemon's event loop."""

    def document_opened(self, backend: Backend, doc: EditorDocument, *, active: bool = False) -> None: ...

    def document_activated(self, backend: Backend, key: str | None) -> None:
        """The editor's active document changed; None = it has no active document."""
        ...

    def document_closed(self, backend: Backend, key: str) -> None: ...

    def editor_disconnected(self, backend: Backend) -> None:
        """The editor went away (pane closed, LibreOffice quit): drop all its documents."""
        ...


class Backend(Protocol):
    editor: Editor

    def set_listener(self, listener: EditorEvents | None) -> None: ...

    async def list_documents(self) -> list[EditorDocument]:
        """Currently open documents. Raises NO_EDITOR_CONNECTED when the editor is not connected."""
        ...

    async def get_paragraphs(self, doc: str, start: int = 0, end: int | None = None) -> list[Para]:
        """Paragraphs start..end, end exclusive; None = to the end."""
        ...

    async def read_paragraphs(
        self, doc: str, start: int = 0, end: int | None = None, *, formats: bool = False
    ) -> Paragraphs:
        """Like get_paragraphs, plus the body's total paragraph count, from the same editor call.

        formats=True also reads list membership and inline formats (`Para.list`, `Para.runs`, B5),
        which costs the live editors extra work; navigation does without.
        """
        ...

    async def get_selection(self, doc: str) -> Selection: ...

    async def resolve_target(self, doc: str, target: ParagraphTarget | ParagraphRangeTarget) -> range:
        """The paragraphs a checked target names now, from one editor read, else CONFLICT_CHANGED (B2, D36).

        Edits run the same check inside their own transaction (B5, B6).
        """
        ...

    async def replace_range(
        self,
        doc: str,
        target: Target,
        new: Content,
        *,
        track: bool = True,
        marker: EditMarker | None = None,
    ) -> EditResult: ...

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
        """Insert paragraphs before/after the paragraph `anchor` names when the edit runs (B5).

        Headings get the editor's built-in Heading N, list items its bullet or
        numbered list, body text the anchor's style when the anchor is body
        text, else the default body style. One undo step with the marker.
        """
        ...

    async def delete_range(
        self,
        doc: str,
        target: ParagraphTarget | ParagraphRangeTarget,
        *,
        track: bool = True,
        marker: EditMarker | None = None,
    ) -> EditResult:
        """Delete the paragraphs a checked target names when the edit runs (B6).

        Deleting every paragraph leaves one empty paragraph (the editors keep
        a final paragraph). One undo step with the marker.
        """
        ...

    async def set_style(
        self,
        doc: str,
        target: ParagraphTarget | ParagraphRangeTarget,
        style: str,
        *,
        track: bool = True,
        marker: EditMarker | None = None,
    ) -> EditResult:
        """Apply the document's paragraph style `style` to a checked target (B6).

        An unknown or non-paragraph style gives CONFLICT_NOT_FOUND. One undo
        step with the marker.
        """
        ...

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
        """Make the target one link to `url`, or remove every link in it (`url` None) (L1, D50).

        The target resolves when the edit runs, like replace_text or
        replace_selection. A link only partly inside it gives UNSUPPORTED; with
        `expect_url` the target must be exactly one link with that URL, else
        CONFLICT_CHANGED; a removal that finds no link gives CONFLICT_NOT_FOUND.
        One undo step with the marker. `EditResult.old_links`: the links before.
        """
        ...

    async def get_track_changes(self, doc: str) -> bool: ...

    async def list_comments(self, doc: str) -> list[Comment]:
        """Top-level comments in document order, each with its replies (B7)."""
        ...

    async def add_comment(
        self,
        doc: str,
        target: Target | None,
        text: str,
        reply_to: str | None = None,
        *,
        label: str | None = None,
    ) -> Comment:
        """Anchor comment `text` (already labelled) on a text or checked paragraph target (B7).

        The target resolves when the call runs; the comment is one undo step.
        The editor assigns the author (Word), or the helper writes the profile
        user and time (Writer, D37). `label` names the undo step.

        With `reply_to` (a comment id, B8) `target` is None and the comment is
        a reply in that comment's thread; an unknown id gives
        CONFLICT_NOT_FOUND, an editor without replies UNSUPPORTED.
        """
        ...

    async def resolve_comment(
        self, doc: str, comment_id: str, resolved: bool = True, *, label: str | None = None
    ) -> Comment:
        """Set a top-level comment's resolved state (B8); returns the comment, without replies.

        One undo step. An unknown id gives CONFLICT_NOT_FOUND, a reply's id
        UNSUPPORTED (resolve its thread), an editor without it UNSUPPORTED.
        """
        ...

    async def show_cursor(self, doc: str, cursor: CursorState | None) -> None:
        """Show the agent cursor outside the document, or clear it with None (B10, §5.2).

        Only with CURSOR_STATUS. Must not change content, formatting,
        selection, the modified flag or undo history.
        """
        ...

    def capabilities(self) -> frozenset[Capability]: ...


# --- live replace_text outcome (A10) -------------------------------------------
#
# The Word pane and the Writer helper run a text replacement as one editor
# transaction and answer with one of:
#   {"status": "ok", "paragraph", "old_text", "text", "style", "level", "id", "tracked", "marker_id"}
#   {"status": "tracking_off"}                      nothing written
#   {"status": "no_match", "matches": [[p, s, e], ...]}   nothing written
#   {"status": "unmappable", "reason": str}         nothing written
# They apply `find_text`'s rules to the visible text themselves; the errors
# are built here, from the same code the fake uses.

UNMAPPABLE_HINT = (
    "Quote text that does not span a tracked deletion, a field, a footnote or a comment anchor, "
    "or a shorter piece of it."
)


def replace_outcome(document: str, target: TextTarget, track: bool, outcome: Any) -> EditResult:
    """Turn an editor's replace_text answer into an EditResult, or raise its error."""
    if not isinstance(outcome, dict):
        raise ValueError(f"bad replace_text answer: {outcome!r}")
    status = outcome.get("status")
    if status == "tracking_off":
        check_tracking(document, track, False)
        raise ValueError("editor reported tracking off for an untracked edit")
    if status == "no_match":
        matches = [TextMatch(int(p), int(a), int(b)) for p, a, b in outcome.get("matches") or []]
        select_match(matches, target)  # raises CONFLICT_NOT_FOUND or AMBIGUOUS
        raise ValueError(f"editor found no single match, but {matches!r} names one")
    if status == "unmappable":
        raise OfficeError(
            ErrorCode.UNSUPPORTED,
            f"cannot edit {target.text!r} here: {outcome.get('reason') or 'unknown reason'}",
            hint=UNMAPPABLE_HINT,
            details={"text": target.text},
        )
    if status != "ok":
        raise ValueError(f"bad replace_text status {status!r}")
    return _ok_result(document, outcome)


def para_from_wire(p: dict[str, Any]) -> Para:
    """A paragraph as the Word pane and the Writer helper describe it.

    `list` ({kind, level}) and `runs` ([{text, bold, italic, link?}]) are
    optional (B5, L1); runs that do not add up to the text are dropped, not
    trusted.
    """
    info = None
    lst = p.get("list")
    if isinstance(lst, dict) and lst.get("kind") in ("bullet", "number"):
        level = lst.get("level")
        level = level if isinstance(level, int) and not isinstance(level, bool) else 1
        info = ListInfo(lst["kind"], min(max(level, 1), MAX_LEVEL))
    runs = tuple(
        Run(r["text"], bool(r.get("bold")), bool(r.get("italic")), r["link"] if isinstance(r.get("link"), str)
            and r["link"] else None)
        for r in p.get("runs") or ()
        if isinstance(r, dict) and isinstance(r.get("text"), str)
    )
    if "".join(r.text for r in runs) != p["text"]:
        runs = ()
    return Para.make(
        int(p["index"]), p["text"], p.get("style") or "", p.get("id") or None, p.get("level"), list=info, runs=runs
    )


def _ok_result(document: str, outcome: dict[str, Any]) -> EditResult:
    para = para_from_wire(
        {k: outcome.get(k) for k in ("text", "style", "id", "level", "list", "runs")} | {"index": outcome["paragraph"]}
    )
    return EditResult(
        document=document,
        old_text=outcome["old_text"],
        paragraphs=(para,),
        tracked=bool(outcome["tracked"]),
        marker_comment_id=outcome.get("marker_id") or None,
    )


# --- live replace_selection outcome (B3) -----------------------------------------
#
# The Word pane and the Writer helper read the selection inside the edit
# transaction, so the queued edit replaces whatever is selected when it runs.
# They answer like replace_text ("ok", "tracking_off", "unmappable"), or:
#   {"status": "empty"}                     nothing selected (a bare cursor)
#   {"status": "multi"}                     the selection spans paragraphs
#   {"status": "outside", "reason": str}    no text selection in the body
# A selection that ends at the start of the next paragraph, or takes the
# paragraph mark, ends at the end of its own paragraph; the mark is never
# replaced. Nothing is written unless the answer is "ok".

EMPTY_HINT = "Ask the user to select the text to replace, then retry."
MULTI_HINT = (
    "Ask the user to select text within one paragraph, or use replace_text for each paragraph."
)


def replace_selection_params(new: Content, track: bool, marker: EditMarker | None) -> dict[str, Any]:
    return {
        "new": new,
        "track": track,
        "marker": marker.comment if marker is not None else None,
        "label": marker.label if marker is not None else None,
    }


def replace_selection_outcome(document: str, track: bool, outcome: Any) -> EditResult:
    """Turn an editor's replace_selection answer into an EditResult, or raise its error."""
    if not isinstance(outcome, dict):
        raise ValueError(f"bad replace_selection answer: {outcome!r}")
    status = outcome.get("status")
    if status == "tracking_off":
        check_tracking(document, track, False)
        raise ValueError("editor reported tracking off for an untracked edit")
    if status == "empty":
        raise OfficeError(ErrorCode.CONFLICT_NOT_FOUND, f"nothing is selected in {document}", hint=EMPTY_HINT)
    if status == "multi":
        raise OfficeError(
            ErrorCode.UNSUPPORTED, "the selection spans more than one paragraph", hint=MULTI_HINT
        )
    if status == "outside":
        raise OfficeError(
            ErrorCode.UNSUPPORTED,
            f"no text selection in the document body: {outcome.get('reason') or 'unknown reason'}",
            hint=OUTSIDE_HINT,
        )
    if status == "unmappable":
        raise OfficeError(
            ErrorCode.UNSUPPORTED,
            f"cannot replace the selection: {outcome.get('reason') or 'unknown reason'}",
            hint="Ask the user to select text that does not span a tracked deletion, a field, "
            "a footnote or a comment anchor.",
        )
    if status != "ok":
        raise ValueError(f"bad replace_selection status {status!r}")
    return _ok_result(document, outcome)


def replace_params(target: TextTarget, new: Content, track: bool, marker: EditMarker | None) -> dict[str, Any]:
    """The request both live editors take for replace_text."""
    return {
        "text": target.text,
        "occurrence": target.occurrence,
        "within_paragraph": target.within_paragraph,
        "new": new,
        "track": track,
        "marker": marker.comment if marker is not None else None,
        "label": marker.label if marker is not None else None,
    }


# --- paragraph and range guard (B2, D36) -----------------------------------------
#
# The Word pane and the Writer helper check a paragraph or range target on
# their own snapshot (`id`, visible-text hash per paragraph), with the rules
# of `addressing.locate_paragraph`/`changed_in_range`, and answer:
#   {"status": "ok", "start": i, "end": j}          j inclusive
#   {"status": "changed", "current_hash": h|null}   paragraph target
#   {"status": "changed", "changed": [i, ...]}      range target
# Edits (B5, B6) embed the same check and answer "changed" before writing.


def target_params(target: ParagraphTarget | ParagraphRangeTarget) -> dict[str, Any]:
    if not isinstance(target, (ParagraphTarget, ParagraphRangeTarget)):
        raise OfficeError(
            ErrorCode.UNSUPPORTED, f"a {target.to_dict()['type']} target is not a checked paragraph target"
        )
    return {"target": target.to_dict()}


def target_outcome(target: ParagraphTarget | ParagraphRangeTarget, outcome: Any) -> range:
    """Turn an editor's guard answer into the paragraphs it names, or raise CONFLICT_CHANGED."""
    if not isinstance(outcome, dict):
        raise ValueError(f"bad target check answer: {outcome!r}")
    status = outcome.get("status")
    if status == "changed":
        if isinstance(target, ParagraphTarget):
            raise paragraph_changed(target, outcome.get("current_hash"))
        raise range_changed([int(i) for i in outcome.get("changed") or []])
    if status != "ok":
        raise ValueError(f"bad target check status {status!r}")
    start, end = int(outcome["start"]), int(outcome["end"])
    if isinstance(target, ParagraphTarget):
        ok = start == end
    else:
        ok = (start, end) == (target.start, target.end)
    if not ok:
        raise ValueError(f"editor resolved {target.to_dict()} to {start}..{end}")
    return range(start, end + 1)


# --- insert_paragraphs (B5) --------------------------------------------------------
#
# The Word pane and the Writer helper resolve the anchor inside the edit
# transaction (a text target like replace_text, a paragraph target like
# check_target), write every paragraph and the marker as one undo step, and
# answer:
#   {"status": "ok", "paragraphs": [para...], "tracked", "marker_id"}   the inserted paragraphs
#   {"status": "tracking_off"}                                       nothing written
#   {"status": "no_match", "matches": [[p, s, e], ...]}               text anchor, nothing written
#   {"status": "changed", "current_hash": h|null}                     paragraph anchor, nothing written
#   {"status": "unmappable", "reason": str}                           e.g. the anchor is in a table
# Blocks travel as {text, level, list: {kind, level}|null, runs: [{text, bold, italic, link?}]}.

ANCHOR_HINT = "Anchor on a body paragraph outside tables, text boxes, headers and footers."


def block_to_wire(block: Block) -> dict[str, Any]:
    runs = block.runs or ((Run(block.text),) if block.text else ())
    return {
        "text": block.text,
        "level": block.level,
        "list": block.list.to_dict() if block.list is not None else None,
        "runs": [r.to_dict() for r in runs],
    }


def insert_params(
    anchor: TextTarget | ParagraphTarget,
    where: str,
    blocks: Sequence[Block],
    track: bool,
    marker: EditMarker | None,
) -> dict[str, Any]:
    if not isinstance(anchor, (TextTarget, ParagraphTarget)):
        raise OfficeError(ErrorCode.UNSUPPORTED, f"cannot anchor an insert on a {anchor.to_dict()['type']} target")
    return {
        "anchor": anchor.to_dict(),
        "where": where,
        "blocks": [block_to_wire(b) for b in blocks],
        "track": track,
        "marker": marker.comment if marker is not None else None,
        "label": marker.label if marker is not None else None,
    }


def insert_outcome(document: str, anchor: TextTarget | ParagraphTarget, track: bool, outcome: Any) -> EditResult:
    """Turn an editor's insert_paragraphs answer into an EditResult, or raise its error."""
    if not isinstance(outcome, dict):
        raise ValueError(f"bad insert_paragraphs answer: {outcome!r}")
    status = outcome.get("status")
    if status == "tracking_off":
        check_tracking(document, track, False)
        raise ValueError("editor reported tracking off for an untracked edit")
    if status == "no_match" and isinstance(anchor, TextTarget):
        matches = [TextMatch(int(p), int(a), int(b)) for p, a, b in outcome.get("matches") or []]
        select_match(matches, anchor)
        raise ValueError(f"editor found no single match, but {matches!r} names one")
    if status == "changed" and isinstance(anchor, ParagraphTarget):
        raise paragraph_changed(anchor, outcome.get("current_hash"))
    if status == "unmappable":
        raise OfficeError(
            ErrorCode.UNSUPPORTED,
            f"cannot insert there: {outcome.get('reason') or 'unknown reason'}",
            hint=ANCHOR_HINT,
        )
    if status != "ok":
        raise ValueError(f"bad insert_paragraphs status {status!r}")
    return EditResult(
        document=document,
        old_text="",
        paragraphs=tuple(para_from_wire(p) for p in outcome["paragraphs"]),
        tracked=bool(outcome["tracked"]),
        marker_comment_id=outcome.get("marker_id") or None,
    )


# --- delete_paragraphs and set_style (B6) -------------------------------------------
#
# The Word pane and the Writer helper check the target inside the edit
# transaction (as check_target) and write the change and its marker as one
# undo step. They answer:
#   {"status": "ok", "old_text": [text...], "tracked", "marker_id"}           delete_paragraphs
#   {"status": "ok", "paragraphs": [para...], "old_styles": [style...],
#    "tracked", "marker_id"}                                                set_style
#   {"status": "tracking_off"}                                     nothing written
#   {"status": "changed", ...}                                     as check_target, nothing written
#   {"status": "no_style", "available": [name...]}                 set_style, nothing written
#   {"status": "unmappable", "reason": str}                        e.g. a paragraph in a table
#   {"status": "untracked", "reason": str}                         the editor cannot track this change
#                                                                  (Writer set_style), nothing written

TARGET_HINT = "Target body paragraphs outside tables, text boxes, headers and footers."
UNTRACKED_HINT = (
    "Ask the user whether an untracked change is fine (retry with track=false); the marker comment "
    "and one undo step still apply."
)


def paragraph_edit_params(
    target: ParagraphTarget | ParagraphRangeTarget, track: bool, marker: EditMarker | None, **extra: Any
) -> dict[str, Any]:
    return target_params(target) | extra | {
        "track": track,
        "marker": marker.comment if marker is not None else None,
        "label": marker.label if marker is not None else None,
    }


def style_not_found(document: str, style: str, available: Sequence[str]) -> OfficeError:
    names = sorted({str(n) for n in available})
    return OfficeError(
        ErrorCode.CONFLICT_NOT_FOUND,
        f"no paragraph style {style!r} in {document}",
        hint="Use one of the document's paragraph styles (exact name)"
        + (f": {', '.join(names[:40])}{', ...' if len(names) > 40 else ''}" if names else "."),
        details={"style": style, "available": names},
    )


def _paragraph_edit_refusal(
    what: str, document: str, target: ParagraphTarget | ParagraphRangeTarget, track: bool, outcome: Any
) -> dict[str, Any]:
    """Raise the error a refusing answer names; return an "ok" or "no_style" answer."""
    if not isinstance(outcome, dict):
        raise ValueError(f"bad {what} answer: {outcome!r}")
    status = outcome.get("status")
    if status == "tracking_off":
        check_tracking(document, track, False)
        raise ValueError("editor reported tracking off for an untracked edit")
    if status == "changed":
        target_outcome(target, outcome)  # raises CONFLICT_CHANGED
    if status == "unmappable":
        raise OfficeError(
            ErrorCode.UNSUPPORTED, f"cannot {what} there: {outcome.get('reason') or 'unknown reason'}", hint=TARGET_HINT
        )
    if status == "untracked":
        raise OfficeError(
            ErrorCode.UNSUPPORTED,
            f"cannot {what} as a tracked change: {outcome.get('reason') or 'unknown reason'}",
            hint=UNTRACKED_HINT,
        )
    if status not in ("ok", "no_style"):
        raise ValueError(f"bad {what} status {status!r}")
    return outcome


def delete_outcome(
    document: str, target: ParagraphTarget | ParagraphRangeTarget, track: bool, outcome: Any
) -> EditResult:
    """Turn an editor's delete_paragraphs answer into an EditResult, or raise its error."""
    out = _paragraph_edit_refusal("delete paragraphs", document, target, track, outcome)
    if out.get("status") != "ok":
        raise ValueError(f"bad delete_paragraphs status {out.get('status')!r}")
    texts = [str(t) for t in out["old_text"]]
    return EditResult(
        document=document,
        old_text="\n".join(texts),
        paragraphs=(),
        tracked=bool(out["tracked"]),
        marker_comment_id=out.get("marker_id") or None,
        deleted=len(texts),
    )


def style_outcome(
    document: str, target: ParagraphTarget | ParagraphRangeTarget, style: str, track: bool, outcome: Any
) -> EditResult:
    """Turn an editor's set_style answer into an EditResult, or raise its error."""
    out = _paragraph_edit_refusal("set the style", document, target, track, outcome)
    if out.get("status") == "no_style":
        raise style_not_found(document, style, out.get("available") or [])
    return EditResult(
        document=document,
        old_text="",
        paragraphs=tuple(para_from_wire(p) for p in out["paragraphs"]),
        tracked=bool(out["tracked"]),
        marker_comment_id=out.get("marker_id") or None,
        old_styles=tuple(str(s) for s in out.get("old_styles") or ()),
    )


# --- comments (B7) --------------------------------------------------------------------
#
# Both editors describe a comment as
#   {id, author, text, anchor_text, resolved, paragraph: i|null, date: iso|null,
#    replies: [comment...]}
# list_comments answers {"comments": [...]}, top-level comments in document order.
# add_comment resolves its anchor inside the write (a text target as replace_text,
# a paragraph target as check_target) and answers:
#   {"status": "ok", "comment": {...}}
#   {"status": "no_match", "matches": [[p, s, e], ...]}   text anchor, nothing written
#   {"status": "changed", "current_hash": h|null}         paragraph anchor, nothing written
#   {"status": "unmappable", "reason": str}               nothing written

COMMENT_ANCHOR_HINT = (
    "Anchor on text that does not span a tracked deletion, a field, a footnote or another comment's "
    "anchor, or on a whole body paragraph."
)


def comment_from_wire(c: Any, parent_id: str | None = None) -> Comment:
    if not isinstance(c, dict) or not isinstance(c.get("id"), str) or not c["id"]:
        raise ValueError(f"bad comment: {c!r}")
    paragraph = c.get("paragraph")
    if isinstance(paragraph, bool) or not isinstance(paragraph, int) or paragraph < 0:
        paragraph = None
    date = c.get("date")
    cid = c["id"]
    return Comment(
        id=cid,
        author=str(c.get("author") or ""),
        text=str(c.get("text") or ""),
        anchor_text=str(c.get("anchor_text") or ""),
        resolved=bool(c.get("resolved")),
        parent_id=parent_id,
        replies=tuple(comment_from_wire(r, cid) for r in c.get("replies") or ()),
        paragraph=paragraph,
        date=date if isinstance(date, str) and date else None,
    )


def comments_outcome(outcome: Any) -> list[Comment]:
    if not isinstance(outcome, dict) or not isinstance(outcome.get("comments"), list):
        raise ValueError(f"bad list_comments answer: {outcome!r}")
    return [comment_from_wire(c) for c in outcome["comments"]]


def require(capabilities: frozenset[Capability], cap: Capability, editor: str) -> None:
    """UNSUPPORTED unless the backend has `cap`; nothing is written (D31)."""
    if cap not in capabilities:
        raise OfficeError(ErrorCode.UNSUPPORTED, f"{editor} does not support {cap}")


def add_comment_params(
    target: Target | None, text: str, reply_to: str | None, label: str | None
) -> dict[str, Any]:
    if reply_to is not None:
        if target is not None:
            raise ValueError("a reply takes no target")
        return {"reply_to": reply_to, "text": text, "label": label}
    if not isinstance(target, (TextTarget, ParagraphTarget)):
        kind = target.to_dict()["type"] if target is not None else "missing"
        raise OfficeError(ErrorCode.UNSUPPORTED, f"cannot anchor a comment on a {kind} target")
    return {"target": target.to_dict(), "text": text, "label": label}


def add_comment_outcome(target: Target | None, outcome: Any) -> Comment:
    """Turn an editor's add_comment answer into the new Comment, or raise its error."""
    if not isinstance(outcome, dict):
        raise ValueError(f"bad add_comment answer: {outcome!r}")
    status = outcome.get("status")
    if status == "no_match" and isinstance(target, TextTarget):
        matches = [TextMatch(int(p), int(a), int(b)) for p, a, b in outcome.get("matches") or []]
        select_match(matches, target)
        raise ValueError(f"editor found no single match, but {matches!r} names one")
    if status == "changed" and isinstance(target, ParagraphTarget):
        raise paragraph_changed(target, outcome.get("current_hash"))
    if status == "unmappable":
        raise OfficeError(
            ErrorCode.UNSUPPORTED,
            f"cannot anchor a comment there: {outcome.get('reason') or 'unknown reason'}",
            hint=COMMENT_ANCHOR_HINT,
        )
    if status == "not_found" and target is None:
        raise comment_not_found(outcome.get("id"))
    if status != "ok":
        raise ValueError(f"bad add_comment status {status!r}")
    c = outcome["comment"]
    return comment_from_wire(c, c.get("parent_id") if isinstance(c, dict) else None)


# --- replies and resolution (B8) ------------------------------------------------------
#
# add_comment with params {reply_to, text, label} replies in the thread of
# comment `reply_to` (Word: Comment.reply on the thread's comment; Writer:
# ParentName = that comment's Name, S2/S3) and answers
#   {"status": "ok", "comment": {..., "parent_id": id}}   one undo step
#   {"status": "not_found", "id": id}                       nothing written
# resolve_comment {comment_id, resolved, label} answers
#   {"status": "ok", "comment": {...}}                      one undo step
#   {"status": "not_found", "id": id}                       nothing written
#   {"status": "is_reply", "root": id}                      nothing written


def comment_not_found(cid: Any) -> OfficeError:
    return OfficeError(
        ErrorCode.CONFLICT_NOT_FOUND,
        f"no comment {cid!r}",
        hint="Call list_comments for current comment ids; the comment may have been deleted.",
    )


def reply_not_resolvable(root: Any) -> OfficeError:
    return OfficeError(
        ErrorCode.UNSUPPORTED,
        "a reply cannot be resolved on its own",
        hint=f"Resolve its thread's comment {root!r} instead.",
    )


def resolve_comment_params(comment_id: str, resolved: bool, label: str | None) -> dict[str, Any]:
    return {"comment_id": comment_id, "resolved": bool(resolved), "label": label}


def resolve_comment_outcome(outcome: Any) -> Comment:
    if not isinstance(outcome, dict):
        raise ValueError(f"bad resolve_comment answer: {outcome!r}")
    status = outcome.get("status")
    if status == "not_found":
        raise comment_not_found(outcome.get("id"))
    if status == "is_reply":
        raise reply_not_resolvable(outcome.get("root"))
    if status != "ok":
        raise ValueError(f"bad resolve_comment status {status!r}")
    return comment_from_wire(outcome["comment"])


# --- set_link (L1, D50) ------------------------------------------------------------------
#
# The Word pane and the Writer helper resolve the target inside the edit
# transaction (a text target as replace_text, the selection as
# replace_selection), read which characters of its paragraph are links, run
# `model.plan_link`'s rules and write the link (or its removal) and the marker
# as one undo step. They answer like replace_text / replace_selection, with
# "ok" adding "runs" and "old_links" (the links in the target before), or:
#   {"status": "changed", "current": [url...]}   expect_url does not match, nothing written
#   {"status": "partial"}                        a link reaches across the target's edge
#   {"status": "no_link"}                        removal, but no link in the target
#   {"status": "untracked", "reason": str}       the editor cannot track a link change (track=false works)
#   {"status": "unsupported", "reason": str}     the editor cannot make this change at all now
#                                                (Word: changing or removing a link, tracking on)

LINK_UNSUPPORTED_HINT = (
    "In Word, changing or removing a link works only with track changes off: ask the user to switch it "
    "off for this edit, then retry with track=false, or to make the change by hand."
)
LINK_PARTIAL_HINT = "Target the whole link text (read shows it as [text](url)), or text outside any link."


def set_link_params(
    target: TextTarget | SelectionTarget,
    url: str | None,
    expect_url: str | None,
    track: bool,
    marker: EditMarker | None,
) -> dict[str, Any]:
    if not isinstance(target, (TextTarget, SelectionTarget)):
        raise OfficeError(ErrorCode.UNSUPPORTED, f"cannot set a link on a {target.to_dict()['type']} target")
    return {
        "target": target.to_dict(),
        "url": url,
        "expect_url": expect_url,
        "track": track,
        "marker": marker.comment if marker is not None else None,
        "label": marker.label if marker is not None else None,
    }


def link_refusal(document: str, target: TextTarget | SelectionTarget, expect_url: str | None, outcome: Any) -> None:
    """Raise the error a set_link refusal names (`model.plan_link`'s answers); return on anything else."""
    if not isinstance(outcome, dict):
        return
    status = outcome.get("status")
    what = repr(target.text) if isinstance(target, TextTarget) else "the selection"
    if status == "changed":
        current = [str(u) for u in outcome.get("current") or []]
        raise OfficeError(
            ErrorCode.CONFLICT_CHANGED,
            f"{what} is not one link to {expect_url!r}"
            + (f"; it holds links to {', '.join(map(repr, current))}" if current else "; it holds no link"),
            hint="Re-read and retry with the current URL as expect_url, or ask the user.",
            details={"current": current},
        )
    if status == "partial":
        raise OfficeError(
            ErrorCode.UNSUPPORTED, f"a link is only partly inside {what}", hint=LINK_PARTIAL_HINT
        )
    if status == "no_link":
        raise OfficeError(
            ErrorCode.CONFLICT_NOT_FOUND, f"no link in {what} in {document}", hint="Re-read: links show as [text](url)."
        )
    if status == "untracked":
        raise OfficeError(
            ErrorCode.UNSUPPORTED,
            f"cannot change a link as a tracked change: {outcome.get('reason') or 'unknown reason'}",
            hint=UNTRACKED_HINT,
        )
    if status == "unsupported":
        raise OfficeError(
            ErrorCode.UNSUPPORTED,
            f"cannot change this link: {outcome.get('reason') or 'unknown reason'}",
            hint=LINK_UNSUPPORTED_HINT,
        )


def set_link_outcome(
    document: str, target: TextTarget | SelectionTarget, expect_url: str | None, track: bool, outcome: Any
) -> EditResult:
    """Turn an editor's set_link answer into an EditResult, or raise its error."""
    link_refusal(document, target, expect_url, outcome)
    if isinstance(target, SelectionTarget):
        result = replace_selection_outcome(document, track, outcome)
    else:
        result = replace_outcome(document, target, track, outcome)
    links = outcome.get("old_links") or []
    return replace(result, old_links=tuple(str(u) for u in links))
