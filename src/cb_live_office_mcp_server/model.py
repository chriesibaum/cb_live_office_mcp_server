"""Data model shared by the daemon and all backends (spec §4.2).

Every type has `to_dict()` for the daemon's JSON wire format; targets also
parse from it with `parse_target()`.
"""

from __future__ import annotations

import hashlib
from collections.abc import Mapping
from dataclasses import dataclass, field
from enum import StrEnum
from typing import Any

from .errors import InvalidRequest


def paragraph_hash(text: str) -> str:
    """Version tag of a paragraph's *visible* text (D35).

    Visible text = tracked insertions included, tracked deletions omitted.
    Style and formatting do not contribute. Same function as the S2 helper.
    """
    return hashlib.sha1(text.encode("utf-8")).hexdigest()[:8]


class Editor(StrEnum):
    WORD = "word"
    WRITER = "writer"
    FAKE = "fake"


class Capability(StrEnum):
    """Optional backend features; tools needing a missing one fail UNSUPPORTED."""

    READ = "read"
    SELECTION = "selection"
    REPLACE = "replace"
    INSERT = "insert"
    DELETE = "delete"
    STYLES = "styles"
    TRACK_CHANGES = "track_changes"  # read the switch, record edits as revisions
    COMMENTS = "comments"  # list/add
    COMMENT_REPLIES = "comment_replies"
    COMMENT_RESOLVE = "comment_resolve"
    PARAGRAPH_IDS = "paragraph_ids"  # locator only, hash still decides (D36)
    SINGLE_UNDO = "single_undo"  # one undo step per edit (N4)
    CURSOR_STATUS = "cursor_status"  # task pane / status bar (§5.2)
    CURSOR_IN_DOCUMENT = "cursor_in_document"  # optional visual, no doc change


_CORE = frozenset(
    {
        Capability.READ,
        Capability.SELECTION,
        Capability.REPLACE,
        Capability.INSERT,
        Capability.DELETE,
        Capability.STYLES,
        Capability.TRACK_CHANGES,
        Capability.COMMENTS,
        Capability.COMMENT_REPLIES,
        Capability.COMMENT_RESOLVE,
        Capability.PARAGRAPH_IDS,
        Capability.SINGLE_UNDO,
        Capability.CURSOR_STATUS,
    }
)

# Capability matrix, spec §7 (verified on macOS in S1-S3).
WORD_CAPABILITIES: frozenset[Capability] = _CORE | {Capability.CURSOR_IN_DOCUMENT}
WRITER_CAPABILITIES: frozenset[Capability] = _CORE


@dataclass(frozen=True, slots=True)
class Para:
    index: int
    text: str
    hash: str
    style: str = ""
    id: str | None = None

    @classmethod
    def make(cls, index: int, text: str, style: str = "", id: str | None = None) -> Para:
        return cls(index=index, text=text, hash=paragraph_hash(text), style=style, id=id)

    def to_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {
            "index": self.index,
            "style": self.style,
            "text": self.text,
            "hash": self.hash,
        }
        if self.id is not None:
            out["id"] = self.id
        return out


@dataclass(frozen=True, slots=True)
class Paragraphs:
    """A slice of the body as read in one editor call, plus the body's paragraph count then."""

    items: tuple[Para, ...]
    total: int


@dataclass(frozen=True, slots=True)
class DocInfo:
    id: str  # daemon-assigned: w1, lo1, ... (D23)
    title: str
    editor: Editor
    track_changes: bool
    active: bool = False  # the default target when `document` is omitted (D29)

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "title": self.title,
            "editor": str(self.editor),
            "track_changes": self.track_changes,
            "active": self.active,
        }


@dataclass(frozen=True, slots=True)
class Selection:
    text: str
    start_paragraph: int
    end_paragraph: int  # inclusive

    def to_dict(self) -> dict[str, Any]:
        return {
            "text": self.text,
            "start_paragraph": self.start_paragraph,
            "end_paragraph": self.end_paragraph,
        }


# --- Targets (typed union, §4.2) -------------------------------------------


@dataclass(frozen=True, slots=True)
class TextTarget:
    text: str
    occurrence: int | None = None  # 1-based, document order
    within_paragraph: int | None = None

    def to_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {"type": "text", "text": self.text}
        if self.occurrence is not None:
            out["occurrence"] = self.occurrence
        if self.within_paragraph is not None:
            out["within_paragraph"] = self.within_paragraph
        return out


@dataclass(frozen=True, slots=True)
class ParagraphTarget:
    paragraph: int
    expect_hash: str
    id: str | None = None

    def to_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {
            "type": "paragraph",
            "paragraph": self.paragraph,
            "expect_hash": self.expect_hash,
        }
        if self.id is not None:
            out["id"] = self.id
        return out


@dataclass(frozen=True, slots=True)
class SelectionTarget:
    def to_dict(self) -> dict[str, Any]:
        return {"type": "selection"}


@dataclass(frozen=True, slots=True)
class ParagraphRangeTarget:
    start: int
    end: int  # inclusive
    expect_hashes: Mapping[int, str] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return {
            "type": "paragraph_range",
            "start": self.start,
            "end": self.end,
            # JSON object keys are strings
            "expect_hashes": {str(k): v for k, v in sorted(self.expect_hashes.items())},
        }


Target = TextTarget | ParagraphTarget | SelectionTarget | ParagraphRangeTarget


def _int(data: Mapping[str, Any], key: str, *, minimum: int, required: bool = True) -> int | None:
    if key not in data or data[key] is None:
        if required:
            raise InvalidRequest(f"target field '{key}' is required")
        return None
    value = data[key]
    if isinstance(value, bool) or not isinstance(value, int):
        raise InvalidRequest(f"target field '{key}' must be an integer")
    if value < minimum:
        raise InvalidRequest(f"target field '{key}' must be >= {minimum}")
    return value


def _str(data: Mapping[str, Any], key: str, *, required: bool = True) -> str | None:
    if key not in data or data[key] is None:
        if required:
            raise InvalidRequest(f"target field '{key}' is required")
        return None
    value = data[key]
    if not isinstance(value, str) or not value:
        raise InvalidRequest(f"target field '{key}' must be a non-empty string")
    return value


def parse_target(data: Mapping[str, Any]) -> Target:
    """Validate a JSON target and return the typed object."""
    if not isinstance(data, Mapping):
        raise InvalidRequest("target must be an object")
    kind = data.get("type")
    match kind:
        case "text":
            return TextTarget(
                text=_str(data, "text"),  # type: ignore[arg-type]
                occurrence=_int(data, "occurrence", minimum=1, required=False),
                within_paragraph=_int(data, "within_paragraph", minimum=0, required=False),
            )
        case "paragraph":
            return ParagraphTarget(
                paragraph=_int(data, "paragraph", minimum=0),  # type: ignore[arg-type]
                expect_hash=_str(data, "expect_hash"),  # type: ignore[arg-type]
                id=_str(data, "id", required=False),
            )
        case "selection":
            return SelectionTarget()
        case "paragraph_range":
            start = _int(data, "start", minimum=0)
            end = _int(data, "end", minimum=0)
            assert start is not None and end is not None
            if end < start:
                raise InvalidRequest("paragraph_range end must be >= start")
            raw = data.get("expect_hashes")
            if not isinstance(raw, Mapping):
                raise InvalidRequest("paragraph_range needs expect_hashes")
            try:
                hashes = {int(k): v for k, v in raw.items()}
            except (TypeError, ValueError):
                raise InvalidRequest("expect_hashes keys must be paragraph indices") from None
            missing = [i for i in range(start, end + 1) if not isinstance(hashes.get(i), str)]
            if missing:
                # Every paragraph in the range is validated before mutation (B2).
                raise InvalidRequest(f"expect_hashes missing for paragraphs {missing}")
            extra = sorted(set(hashes) - set(range(start, end + 1)))
            if extra:
                raise InvalidRequest(f"expect_hashes has indices outside the range: {extra}")
            return ParagraphRangeTarget(start=start, end=end, expect_hashes=hashes)
        case _:
            raise InvalidRequest(f"unknown target type {kind!r}")


# --- Edit marker (spec §5.1, F11, D17, D26) -----------------------------------

DEFAULT_AGENT_LABEL = "Calvin & Hobbes"
MAX_AGENT_LABEL = 64


def check_agent_label(label: object) -> str:
    """A label is shown in brackets in comments: one short line of text."""
    if not isinstance(label, str) or not label.strip():
        raise InvalidRequest("agent label must be a non-empty string")
    label = label.strip()
    if len(label) > MAX_AGENT_LABEL or any(ord(c) < 32 or c in "\x7f\u2028\u2029" for c in label):
        raise InvalidRequest(f"agent label must be one line of at most {MAX_AGENT_LABEL} characters")
    return label


@dataclass(frozen=True, slots=True)
class EditMarker:
    """The `[label] edited` comment an edit gets when `mark_edits = comment`."""

    label: str = DEFAULT_AGENT_LABEL

    @property
    def comment(self) -> str:
        return f"[{self.label}] edited"


MARK_EDITS = ("comment", "none")
ENV_AGENT_LABEL = "CB_LIVE_OFFICE_AGENT_LABEL"
ENV_MARK_EDITS = "CB_LIVE_OFFICE_MARK_EDITS"


@dataclass(frozen=True, slots=True)
class AgentSettings:
    """The user's per-session choices (`serve --agent-label/--mark-edits`), not the agent's."""

    label: str = DEFAULT_AGENT_LABEL
    mark_edits: str = "comment"

    def __post_init__(self) -> None:
        object.__setattr__(self, "label", check_agent_label(self.label))
        if self.mark_edits not in MARK_EDITS:
            raise InvalidRequest(f"mark_edits must be one of {list(MARK_EDITS)}")

    @property
    def marker(self) -> EditMarker | None:
        return EditMarker(self.label) if self.mark_edits == "comment" else None

    def to_dict(self) -> dict[str, Any]:
        return {"agent_label": self.label, "mark_edits": self.mark_edits}

    @classmethod
    def from_dict(cls, data: Mapping[str, Any]) -> AgentSettings:
        return cls(data.get("agent_label") or DEFAULT_AGENT_LABEL, data.get("mark_edits") or "comment")


# --- Results ---------------------------------------------------------------


@dataclass(frozen=True, slots=True)
class EditResult:
    document: str
    old_text: str  # what the edit replaced, so the agent can confirm
    paragraphs: tuple[Para, ...]  # affected paragraphs after the edit
    tracked: bool  # recorded as a revision
    marker_comment_id: str | None = None  # `[label] edited` comment (A10)

    def to_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {
            "document": self.document,
            "old_text": self.old_text,
            "paragraphs": [p.to_dict() for p in self.paragraphs],
            "tracked": self.tracked,
        }
        if self.marker_comment_id is not None:
            out["marker_comment_id"] = self.marker_comment_id
        return out


@dataclass(frozen=True, slots=True)
class Comment:
    id: str
    author: str
    text: str
    anchor_text: str
    resolved: bool = False
    parent_id: str | None = None
    replies: tuple[Comment, ...] = ()

    def to_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {
            "id": self.id,
            "author": self.author,
            "text": self.text,
            "anchor_text": self.anchor_text,
            "resolved": self.resolved,
            "replies": [r.to_dict() for r in self.replies],
        }
        if self.parent_id is not None:
            out["parent_id"] = self.parent_id
        return out
