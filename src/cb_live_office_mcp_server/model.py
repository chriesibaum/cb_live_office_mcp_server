"""Data model shared by the daemon and all backends (spec §4.2).

Every type has `to_dict()` for the daemon's JSON wire format; targets also
parse from it with `parse_target()`.
"""

from __future__ import annotations

import hashlib
import re
from collections.abc import Iterable, Mapping, Sequence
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
    LINKS = "links"  # set_link (L1)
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
        Capability.LINKS,
        Capability.CURSOR_STATUS,
    }
)

# Capability matrix, spec §7 (verified on macOS in S1-S3).
WORD_CAPABILITIES: frozenset[Capability] = _CORE | {Capability.CURSOR_IN_DOCUMENT}
WRITER_CAPABILITIES: frozenset[Capability] = _CORE


_HEADING_STYLE = re.compile(r"^Heading ([1-9])$")
MAX_LEVEL = 9  # Word and Writer both have outline levels 1-9


def style_level(style: str) -> int:
    """1-9 for a built-in `Heading N` style name (English/programmatic), else 0."""
    m = _HEADING_STYLE.match(style)
    return int(m.group(1)) if m else 0


def check_level(value: Any) -> int:
    """An editor's outline level: 1-9 for a heading, anything else is body text (0)."""
    if isinstance(value, bool) or not isinstance(value, int) or not 1 <= value <= MAX_LEVEL:
        return 0
    return value


LIST_KINDS = ("bullet", "number")


@dataclass(frozen=True, slots=True)
class ListInfo:
    """A paragraph's list membership: bullet or numbered, nesting level 1-9 (B4)."""

    kind: str
    level: int = 1

    def __post_init__(self) -> None:
        if self.kind not in LIST_KINDS:
            raise ValueError(f"list kind must be one of {LIST_KINDS}")
        if isinstance(self.level, bool) or not isinstance(self.level, int) or not 1 <= self.level <= MAX_LEVEL:
            raise ValueError(f"list level must be 1..{MAX_LEVEL}")

    def to_dict(self) -> dict[str, Any]:
        return {"kind": self.kind, "level": self.level}


@dataclass(frozen=True, slots=True)
class Run:
    """A stretch of paragraph text with one inline format (B4) and hyperlink (L1)."""

    text: str
    bold: bool = False
    italic: bool = False
    link: str | None = None  # the hyperlink's URL; None = not a link

    @property
    def plain(self) -> bool:
        return not (self.bold or self.italic or self.link)

    @property
    def format(self) -> tuple[bool, bool, str | None]:
        return self.bold, self.italic, self.link

    def to_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {"text": self.text, "bold": self.bold, "italic": self.italic}
        if self.link:
            out["link"] = self.link
        return out


def normalize_runs(runs: Iterable[Run]) -> tuple[Run, ...]:
    """Merge neighbours with the same format, drop empty runs; all plain -> ()."""
    out: list[Run] = []
    for r in runs:
        if not r.text:
            continue
        if out and out[-1].format == r.format:
            out[-1] = Run(out[-1].text + r.text, r.bold, r.italic, r.link)
        else:
            out.append(r)
    return () if all(r.plain for r in out) else tuple(out)


# --- hyperlinks (L1, D50) ------------------------------------------------------

LINK_SCHEMES = ("http", "https", "mailto")
_SCHEME = re.compile(r"^([A-Za-z][A-Za-z0-9+.-]*):")
MAX_URL = 2048


def check_url(url: Any) -> str:
    """A URL the agent may set: http(s)://..., mailto:... or #bookmark; else INVALID_REQUEST.

    Other schemes (file:, javascript:, ...) could run something when the user clicks (D50).
    """
    if not isinstance(url, str) or not url:
        raise InvalidRequest("'url' must be a non-empty string")
    if len(url) > MAX_URL or any(c.isspace() or ord(c) < 32 or ord(c) == 0x7F for c in url):
        raise InvalidRequest(f"'url' must be at most {MAX_URL} characters without spaces or control characters")
    if url.startswith("#"):
        if len(url) == 1:
            raise InvalidRequest("'#' needs a bookmark name")
        return url
    m = _SCHEME.match(url)
    scheme = m.group(1).lower() if m else None
    if scheme not in LINK_SCHEMES:
        raise InvalidRequest(
            f"link URL {url[:80]!r}: only http, https, mailto or #bookmark links are allowed"
        )
    rest = url[m.end() :]  # type: ignore[union-attr]
    if scheme in ("http", "https") and (not rest.startswith("//") or len(rest) <= 2):
        raise InvalidRequest(f"link URL {url[:80]!r} needs a host: {scheme}://host/...")
    if not rest:
        raise InvalidRequest(f"link URL {url[:80]!r} is empty after '{scheme}:'")
    return url


def plan_link(links: Sequence[str | None], start: int, end: int, url: str | None, expect_url: str | None) -> Any:
    """Check a set_link on characters start..end of a paragraph whose characters have `links`.

    Returns the URLs of the links inside the target, in order (one per link),
    or a refusal answer: {"status": "changed", "current": [...]} when
    `expect_url` is given and the target is not exactly one link with it,
    {"status": "partial"} when a link reaches across the target's start or
    end, {"status": "no_link"} when a removal finds no link. The same rules
    run in the Word pane and the Writer helper.
    """
    inside: list[str] = []
    for k in range(start, end):
        link = links[k]
        if link and (k == start or links[k - 1] != link):
            inside.append(link)
    crosses = (start > 0 and links[start] and links[start - 1] == links[start]) or (
        end < len(links) and links[end - 1] and links[end] == links[end - 1]
    )
    if expect_url is not None and (crosses or any(links[k] != expect_url for k in range(start, end))):
        return {"status": "changed", "current": inside}
    if crosses:
        return {"status": "partial"}
    if url is None and not inside:
        return {"status": "no_link"}
    return inside


@dataclass(frozen=True, slots=True)
class Para:
    index: int
    text: str
    hash: str
    style: str = ""
    id: str | None = None
    level: int = 0  # outline level: 1-9 = heading, 0 = body text
    list: ListInfo | None = None
    runs: tuple[Run, ...] = ()  # inline formats; () = all plain. Joined they equal `text`.

    @classmethod
    def make(
        cls,
        index: int,
        text: str,
        style: str = "",
        id: str | None = None,
        level: int | None = None,
        *,
        list: ListInfo | None = None,
        runs: Iterable[Run] = (),
    ) -> Para:
        """`level` None = derive it from a `Heading N` style name (the fake, old answers)."""
        lvl = style_level(style) if level is None else check_level(level)
        runs = normalize_runs(runs)
        if runs and "".join(r.text for r in runs) != text:
            raise ValueError("runs do not add up to the paragraph text")
        return cls(
            index=index, text=text, hash=paragraph_hash(text), style=style, id=id, level=lvl, list=list, runs=runs
        )

    def to_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {
            "index": self.index,
            "style": self.style,
            "level": self.level,
            "text": self.text,
            "hash": self.hash,
        }
        if self.id is not None:
            out["id"] = self.id
        if self.list is not None:
            out["list"] = self.list.to_dict()
        if self.runs:
            out["runs"] = [r.to_dict() for r in self.runs]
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
    """The user's selection in visible text (D35), read in one editor call.

    Offsets index the paragraph's visible text (Python str positions). A
    selection over several paragraphs joins them with "\n" in `text`.
    `paragraphs` are start_paragraph..end_paragraph as read in the same call.
    """

    text: str
    start_paragraph: int
    end_paragraph: int  # inclusive
    start_offset: int = 0
    end_offset: int = 0
    paragraphs: tuple[Para, ...] = ()

    @property
    def collapsed(self) -> bool:
        return self.start_paragraph == self.end_paragraph and self.start_offset == self.end_offset

    def to_dict(self) -> dict[str, Any]:
        return {
            "text": self.text,
            "collapsed": self.collapsed,
            "start": {"paragraph": self.start_paragraph, "offset": self.start_offset},
            "end": {"paragraph": self.end_paragraph, "offset": self.end_offset},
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
    old_styles: tuple[str, ...] = ()  # set_style: each target paragraph's style before (B6)
    deleted: int = 0  # delete_paragraphs: paragraphs deleted (B6)
    old_links: tuple[str, ...] | None = None  # set_link: URLs of the links in the target before (L1)

    def to_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {
            "document": self.document,
            "old_text": self.old_text,
            "paragraphs": [p.to_dict() for p in self.paragraphs],
            "tracked": self.tracked,
        }
        if self.marker_comment_id is not None:
            out["marker_comment_id"] = self.marker_comment_id
        if self.old_styles:
            out["old_styles"] = list(self.old_styles)
        if self.deleted:
            out["deleted"] = self.deleted
        if self.old_links is not None:
            out["old_links"] = list(self.old_links)
        return out


@dataclass(frozen=True, slots=True)
class Comment:
    """A comment as the editor shows it (B7). Replies are flat, in thread order.

    `author` is whatever the editor assigned (F13); `paragraph` is the body
    paragraph its anchor starts in (None outside the body); `date` is the
    editor's timestamp as ISO 8601, if it has one.
    """

    id: str
    author: str
    text: str
    anchor_text: str
    resolved: bool = False
    parent_id: str | None = None
    replies: tuple[Comment, ...] = ()
    paragraph: int | None = None
    date: str | None = None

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
        if self.paragraph is not None:
            out["paragraph"] = self.paragraph
        if self.date is not None:
            out["date"] = self.date
        return out


def agent_comment_text(label: str, text: str) -> str:
    """The agent's comment text, starting with `[label]` (spec §5.1, F11)."""
    tag = f"[{label}]"
    if text.startswith(tag):
        return text
    return f"{tag} {text}"
