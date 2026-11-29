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

from dataclasses import dataclass
from typing import Any, Literal, Protocol

from .addressing import TextMatch, check_tracking, select_match
from .errors import ErrorCode, OfficeError
from .model import (
    Capability,
    Comment,
    Editor,
    EditMarker,
    EditResult,
    Para,
    Paragraphs,
    Selection,
    Target,
    TextTarget,
)

# Plain text for v0.1; the Markdown subset arrives with B4.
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

    async def read_paragraphs(self, doc: str, start: int = 0, end: int | None = None) -> Paragraphs:
        """Like get_paragraphs, plus the body's total paragraph count, from the same editor call."""
        ...

    async def get_selection(self, doc: str) -> Selection: ...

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
        anchor: Target,
        where: Literal["before", "after"],
        new: Content,
        *,
        track: bool = True,
    ) -> EditResult: ...

    async def delete_range(self, doc: str, target: Target, *, track: bool = True) -> EditResult: ...

    async def set_style(
        self, doc: str, target: Target, style: str, *, track: bool = True
    ) -> EditResult: ...

    async def get_track_changes(self, doc: str) -> bool: ...

    async def list_comments(self, doc: str) -> list[Comment]: ...

    async def add_comment(
        self, doc: str, target: Target, text: str, reply_to: str | None = None
    ) -> Comment: ...

    def capabilities(self) -> frozenset[Capability]: ...


# --- live replace_text outcome (A10) -------------------------------------------
#
# The Word pane and the Writer helper run a text replacement as one editor
# transaction and answer with one of:
#   {"status": "ok", "paragraph", "old_text", "text", "style", "id", "tracked", "marker_id"}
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
    para = Para.make(int(outcome["paragraph"]), outcome["text"], outcome.get("style") or "", outcome.get("id") or None)
    return EditResult(
        document=document,
        old_text=outcome["old_text"],
        paragraphs=(para,),
        tracked=bool(outcome["tracked"]),
        marker_comment_id=outcome.get("marker_id") or None,
    )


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
