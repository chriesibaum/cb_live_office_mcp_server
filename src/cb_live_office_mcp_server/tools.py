"""MCP tool definitions. They live in the daemon; shims only discover and forward (spec §4.1).

Tools resolve their `document` argument through the `DocumentRegistry`
(A4): a daemon id, a unique title, or the most recently active document.
Edit tools wait their turn in the per-document `EditQueue` (A9); the
backend checks target and tracking only when the edit runs. With a
`CursorBoard` (B10) the editor shows where queued and running edits work.
"""

from __future__ import annotations

import asyncio
import contextlib
from collections.abc import AsyncIterator, Awaitable, Callable, Mapping
from dataclasses import dataclass
from typing import Any

from .cursor import Action, CommentRef, CursorBoard, HeadingRef, Where
from .edit_queue import EditQueue
from .errors import ErrorCode, InvalidRequest, OfficeError
from .markdown import parse_content, render_read
from .model import (
    AgentSettings,
    Comment,
    EditResult,
    ParagraphRangeTarget,
    ParagraphTarget,
    SelectionTarget,
    TextTarget,
    agent_comment_text,
    check_url,
)
from .navigation import find, outline, resolve_heading, section_end, selection_context
from .registry import DocumentRegistry, Resolved

Handler = Callable[[Mapping[str, Any], AgentSettings], Awaitable[Any]]

_DOCUMENT = {
    "type": "string",
    "description": "Daemon document id such as w1 or lo1, or a unique title (see "
    "list_documents). Omit to use the most recently active document.",
}


@dataclass(frozen=True)
class Tool:
    name: str
    description: str
    input_schema: dict[str, Any]
    handler: Handler

    def describe(self) -> dict[str, Any]:
        return {"name": self.name, "description": self.description, "inputSchema": self.input_schema}


def _schema(properties: dict[str, Any] | None = None) -> dict[str, Any]:
    return {"type": "object", "properties": properties or {}, "additionalProperties": False}


_TRACK = {
    "type": "boolean",
    "default": True,
    "description": "true (default): the edit must be a tracked change; fails with "
    "TRACKING_OFF if track changes is off. false: the user allowed an untracked edit. "
    "The agent never switches tracking on or off.",
}


def _opt_int(args: Mapping[str, Any], key: str, minimum: int = 0) -> int | None:
    value = args.get(key)
    if value is None:
        return None
    if isinstance(value, bool) or not isinstance(value, int) or value < minimum:
        raise InvalidRequest(f"'{key}' must be an integer >= {minimum}")
    return value


# Paragraph and line breaks: a replacement stays inside its paragraph.
_BREAKS = frozenset("\n\r\v\f\x1c\x1d\x1e\x85\u2028\u2029")
# Inserted paragraphs may hold line breaks (\n, \r, \v from the content's escapes), nothing else.
_INSERT_BREAKS = _BREAKS - {"\n", "\r", "\v"}
MAX_INSERT = 500  # paragraphs per insert_paragraphs call
MAX_COMMENT = 10_000  # characters of comment text
# A comment may hold line breaks, nothing that would split the editor's comment oddly.
_COMMENT_BREAKS = _BREAKS - {"\n"}


def _str_arg(args: Mapping[str, Any], key: str, *, allow_empty: bool) -> str:
    value = args.get(key)
    if not isinstance(value, str) or (not allow_empty and not value):
        raise InvalidRequest(f"'{key}' must be a {'' if allow_empty else 'non-empty '}string")
    return value


def _track(args: Mapping[str, Any]) -> bool:
    value = args.get("track", True)
    if not isinstance(value, bool):
        raise InvalidRequest("'track' must be true or false")
    return value


_PARAGRAPH_TARGET = {
    "paragraph": {"type": "integer", "minimum": 0, "description": "One paragraph: its index from read."},
    "expect_hash": {"type": "string", "description": "With 'paragraph': its hash from read."},
    "id": {"type": "string", "description": "With 'paragraph': its id from read (json), if it has one."},
    "start": {"type": "integer", "minimum": 0, "description": "A range: first paragraph index."},
    "end": {"type": "integer", "minimum": 0, "description": "A range: last paragraph index (inclusive)."},
    "expect_hashes": {
        "type": "array",
        "items": {"type": "string"},
        "description": "With 'start'/'end': the hash of every paragraph start..end, in order.",
    },
}
MAX_RANGE = 1000  # paragraphs per delete_paragraphs/set_style call


def _paragraph_target(args: Mapping[str, Any]) -> ParagraphTarget | ParagraphRangeTarget:
    """'paragraph' + 'expect_hash' (+ 'id'), or 'start' + 'end' + 'expect_hashes' (B6)."""
    single = [k for k in ("paragraph", "expect_hash", "id") if args.get(k) is not None]
    ranged = [k for k in ("start", "end", "expect_hashes") if args.get(k) is not None]
    if single and ranged:
        raise InvalidRequest("pass either 'paragraph'/'expect_hash' or 'start'/'end'/'expect_hashes', not both")
    if single:
        pid = args.get("id")
        if pid is not None and (not isinstance(pid, str) or not pid):
            raise InvalidRequest("'id' must be a non-empty string")
        index = _opt_int(args, "paragraph")
        if index is None:
            raise InvalidRequest("'paragraph' is required with 'expect_hash'")
        return ParagraphTarget(index, _str_arg(args, "expect_hash", allow_empty=False), pid)
    start, end = _opt_int(args, "start"), _opt_int(args, "end")
    if start is None or end is None:
        raise InvalidRequest("target paragraphs with 'paragraph' + 'expect_hash' or 'start' + 'end' + 'expect_hashes'")
    if end < start:
        raise InvalidRequest(f"'end' ({end}) must be >= 'start' ({start})")
    if end - start + 1 > MAX_RANGE:
        raise InvalidRequest(f"at most {MAX_RANGE} paragraphs per call")
    hashes = args.get("expect_hashes")
    if not isinstance(hashes, list) or not all(isinstance(h, str) and h for h in hashes):
        raise InvalidRequest("'expect_hashes' must be a list of hashes, one per paragraph start..end")
    if len(hashes) != end - start + 1:
        raise InvalidRequest(f"'expect_hashes' has {len(hashes)} hashes for {end - start + 1} paragraphs")
    return ParagraphRangeTarget(start, end, {start + k: h for k, h in enumerate(hashes)})


DEFAULT_WAIT = 300.0  # seconds: wait_for_comments' default timeout (spec §6)
MAX_WAIT = 3600.0
POLL_INTERVAL = 2.0  # seconds between the daemon's comment polls (B9)


def mentions(text: str, label: str) -> bool:
    """Whether comment `text` mentions `@<label>` (case-insensitive)."""
    return f"@{label}".casefold() in text.casefold()


def _mention_state(comments: list[Comment], label: str) -> dict[str, bool]:
    """Every comment and reply id with whether it mentions the agent now."""
    return {c.id: mentions(c.text, label) for top in comments for c in (top, *top.replies)}


def _new_mentions(comments: list[Comment], seen: dict[str, bool], label: str) -> list[dict[str, Any]]:
    """Comments and replies that mention the agent now but did not when the wait began:
    new ones, or edited to add the mention. The agent's own (`[label]` …) never count."""
    own = f"[{label}]"
    out: list[dict[str, Any]] = []
    for top in comments:
        for c in (top, *top.replies):
            if seen.get(c.id) or c.text.startswith(own) or not mentions(c.text, label):
                continue
            item = c.to_dict()
            if c is not top:  # a reply: where its thread is anchored
                item |= {"anchor_text": top.anchor_text, "thread_resolved": top.resolved}
                item.pop("replies", None)
                if top.paragraph is not None:
                    item["paragraph"] = top.paragraph
            out.append(item)
    return out


class ToolSet:
    def __init__(
        self,
        registry: DocumentRegistry,
        edits: EditQueue | None = None,
        *,
        poll_interval: float = POLL_INTERVAL,
        cursors: CursorBoard | None = None,
    ) -> None:
        self.registry = registry
        self.edits = edits or EditQueue()
        self.cursors = cursors
        self.poll_interval = poll_interval
        self._tools = {
            t.name: t
            for t in (
                Tool(
                    "list_documents",
                    "Open documents across connected editors: id, title, editor, "
                    "whether track changes is on, and which one is active (the default "
                    "when 'document' is omitted).",
                    _schema(),
                    self._list_documents,
                ),
                Tool(
                    "get_outline",
                    "The document's headings in order: {document, total, headings: [{index, level, "
                    "text, hash, end}]}. level 1-9 is the editor's outline level (localized and custom "
                    "heading styles count); end is where the heading's section ends (exclusive), so "
                    "read(start=index, end=end) or read(heading=index) reads the section.",
                    _schema({"document": _DOCUMENT}),
                    self._get_outline,
                ),
                Tool(
                    "read",
                    "Read the live document body as the user sees it now, unsaved typing "
                    "included and tracked deletions left out. Paragraphs start..end (end "
                    "exclusive; omit both for the whole body), or the section under 'heading' "
                    "(its paragraph index from get_outline, or its exact text): the heading and "
                    "everything up to the next heading of the same or a higher level. Default "
                    "format 'markdown': one line per paragraph, '<index> <hash> | <text>', "
                    "headings as '#'..'######', list items as '- ' or '1. ' (four spaces per "
                    "nesting level), **bold**, *italic* and [text](url) links, other non-body styles in "
                    "parentheses, line breaks inside a paragraph shown as \\n, a literal *, \\ or [ that "
                    "would read as markup escaped with \\. Text targets match the plain text, without "
                    "markup. Format 'json': {document, start, end, total, paragraphs: [{index, style, "
                    "level, text, hash, id?, list?, runs?: [{text, bold, italic, link?}]}]} with the exact "
                    "text. Use index and "
                    "hash to target paragraphs in edits.",
                    _schema(
                        {
                            "document": _DOCUMENT,
                            "start": {"type": "integer", "minimum": 0},
                            "end": {"type": "integer", "minimum": 0},
                            "heading": {
                                "type": ["integer", "string"],
                                "description": "Read only this heading's section: paragraph index or exact "
                                "heading text. Not together with start/end.",
                            },
                            "format": {"type": "string", "enum": ["markdown", "json"], "default": "markdown"},
                        }
                    ),
                    self._read,
                ),
                Tool(
                    "find",
                    "Search the live visible text for 'query' (exact; case-sensitive unless "
                    "ignore_case). Matches never span paragraphs; overlapping matches count. "
                    "Returns {query, total, truncated, matches: [{paragraph, hash, start, end, text, "
                    "occurrence, before, after, heading}]}: offsets in the paragraph's text, up to "
                    "40 characters of context on each side, the enclosing heading, and occurrence, "
                    "which replace_text(old=text, occurrence=...) accepts while the document is "
                    "unchanged.",
                    _schema(
                        {
                            "document": _DOCUMENT,
                            "query": {"type": "string", "minLength": 1},
                            "ignore_case": {"type": "boolean", "default": False},
                            "max_results": {"type": "integer", "minimum": 1, "default": 50},
                        }
                    )
                    | {"required": ["query"]},
                    self._find,
                ),
                Tool(
                    "get_selection",
                    "The user's current selection or cursor: {document, text, collapsed, start: "
                    "{paragraph, offset}, end: {paragraph, offset}, before, after, paragraphs, "
                    "headings, previous, next}. Offsets index the paragraph's visible text; a "
                    "selection over several paragraphs joins them with \\n. before/after are up to "
                    "80 characters around the selection in its paragraphs, paragraphs the selected "
                    "paragraphs with hashes, headings the enclosing headings (outermost first), "
                    "previous/next the neighbouring paragraphs. Read-only: the selection is not "
                    "moved.",
                    _schema({"document": _DOCUMENT}),
                    self._get_selection,
                ),
                Tool(
                    "get_track_changes",
                    "Whether revision tracking is on in the document. Read-only: the "
                    "agent never toggles it.",
                    _schema({"document": _DOCUMENT}),
                    self._get_track_changes,
                ),
                Tool(
                    "replace_text",
                    "Replace text 'old' with 'new', found in the live document when the edit "
                    "runs (exact, case-sensitive, within one paragraph, visible text only). "
                    "'old' must match exactly once, or pass 'occurrence' (1-based, document "
                    "order) and/or 'within_paragraph' (paragraph index) to pick one. Errors: "
                    "CONFLICT_NOT_FOUND (the text changed: re-read), AMBIGUOUS (several "
                    "matches), TRACKING_OFF. Edits to one document run one at a time across "
                    "agents. Unless the user turned marking off, the edit gets a comment '[<agent label>] "
                    "edited'; edit and comment are one undo step. Returns the replaced text, the "
                    "paragraph after the edit and the marker comment id.",
                    _schema(
                        {
                            "document": _DOCUMENT,
                            "old": {"type": "string", "minLength": 1},
                            "new": {"type": "string"},
                            "occurrence": {"type": "integer", "minimum": 1},
                            "within_paragraph": {"type": "integer", "minimum": 0},
                            "track": _TRACK,
                        }
                    )
                    | {"required": ["old", "new"]},
                    self._replace_text,
                ),
                Tool(
                    "replace_selection",
                    "Replace the text the user has selected when the edit runs (not when the call "
                    "arrives: a queued edit follows the selection) with 'new'. The selection must lie "
                    "within one paragraph; a selected paragraph mark is kept. Errors: CONFLICT_NOT_FOUND "
                    "(nothing selected), UNSUPPORTED (the selection spans paragraphs or is outside the "
                    "body), TRACKING_OFF. Marking and undo as in replace_text. Returns the replaced text "
                    "(old_text: check it is what you meant), the paragraph after the edit and the marker "
                    "comment id.",
                    _schema({"document": _DOCUMENT, "new": {"type": "string"}, "track": _TRACK})
                    | {"required": ["new"]},
                    self._replace_selection,
                ),
                Tool(
                    "insert_paragraphs",
                    "Insert 'content' (Markdown subset, one line per paragraph: '#'..'######' headings, "
                    "'- ' or '1. ' list items nested by indentation, **bold**, *italic*, [text](url) links "
                    "(http, https, mailto or #bookmark), \\ escapes, \\n for a line break; the format read "
                    "returns) before or after an anchor paragraph, found "
                    "when the edit runs. Anchor with exactly one of: 'text' (a unique piece of the "
                    "paragraph's text, or with occurrence/within_paragraph, as in replace_text), 'heading' "
                    "(paragraph index or exact heading text), or 'paragraph' + 'expect_hash' (+ 'id') from "
                    "read. Uses the document's own styles: built-in Heading 1-6, the editor's bullet and "
                    "numbered lists, body text in the anchor's style when the anchor is body text. Errors: "
                    "CONFLICT_NOT_FOUND, AMBIGUOUS, CONFLICT_CHANGED (re-read), TRACKING_OFF, UNSUPPORTED "
                    "(anchor in a table). Marking and undo as in replace_text: all paragraphs and the marker "
                    "are one undo step. Returns the inserted paragraphs with index and hash.",
                    _schema(
                        {
                            "document": _DOCUMENT,
                            "content": {"type": "string", "minLength": 1},
                            "position": {"type": "string", "enum": ["before", "after"], "default": "after"},
                            "text": {"type": "string", "minLength": 1},
                            "occurrence": {"type": "integer", "minimum": 1},
                            "within_paragraph": {"type": "integer", "minimum": 0},
                            "heading": {"type": ["integer", "string"]},
                            "paragraph": {"type": "integer", "minimum": 0},
                            "expect_hash": {"type": "string"},
                            "id": {"type": "string"},
                            "track": _TRACK,
                        }
                    )
                    | {"required": ["content"]},
                    self._insert_paragraphs,
                ),
                Tool(
                    "delete_paragraphs",
                    "Delete whole paragraphs, checked when the edit runs: one with 'paragraph' + "
                    "'expect_hash' (+ 'id'), or a range with 'start', 'end' (inclusive) and 'expect_hashes' "
                    "(every paragraph's hash from read, in order). One changed paragraph rejects the whole "
                    "call with CONFLICT_CHANGED and nothing is deleted. With tracking on, the paragraphs stay "
                    "as tracked deletions until the user accepts them, so read still lists them (empty) at "
                    "their indices; without tracking they are gone and later indices shift. Deleting every "
                    "paragraph leaves one empty paragraph. Errors: CONFLICT_CHANGED (re-read), TRACKING_OFF, "
                    "UNSUPPORTED (a paragraph in a table). Marking and undo as in replace_text. Returns the "
                    "deleted text (old_text, paragraphs joined by \\n) and 'deleted', the paragraph count.",
                    _schema({"document": _DOCUMENT, **_PARAGRAPH_TARGET, "track": _TRACK}),
                    self._delete_paragraphs,
                ),
                Tool(
                    "set_style",
                    "Apply the document's paragraph style 'style' (its exact name, e.g. 'Heading 2' or 'Quote'; "
                    "in Word also the localized name) to paragraphs, checked when the edit runs: one with "
                    "'paragraph' + 'expect_hash' (+ 'id'), or a range with 'start', 'end' (inclusive) and "
                    "'expect_hashes'. Text is unchanged, so hashes stay valid. In Word, a paragraph style "
                    "removes list membership. LibreOffice cannot record a style change as a tracked change, "
                    "so in Writer it needs track=false (ask the user first). Errors: CONFLICT_CHANGED "
                    "(re-read), CONFLICT_NOT_FOUND (no such paragraph style; the hint lists the document's), "
                    "TRACKING_OFF, UNSUPPORTED (a paragraph in a table; Writer with track=true). Marking and "
                    "undo as in replace_text. Returns the paragraphs after the edit and old_styles, each "
                    "paragraph's style before.",
                    _schema(
                        {"document": _DOCUMENT, "style": {"type": "string", "minLength": 1}, **_PARAGRAPH_TARGET,
                         "track": _TRACK}
                    )
                    | {"required": ["style"]},
                    self._set_style,
                ),
                Tool(
                    "set_link",
                    "Add, change or remove a hyperlink on existing text, found when the edit runs: 'text' (as "
                    "replace_text's 'old', with occurrence/within_paragraph) or selection=true (the user's "
                    "selection, within one paragraph). With 'url' (http://, https://, mailto: or #bookmark) "
                    "the text becomes one link: a new link, or a new URL for a link whose whole text it is. "
                    "With url=null every link inside the text is removed; the text stays. To change only a "
                    "link's text, use replace_text inside it. 'expect_url' (the URL read showed) guards a "
                    "change or removal: the text must be exactly one link with that URL. To create new "
                    "linked text, use insert_paragraphs with [text](url). Errors: CONFLICT_NOT_FOUND (text "
                    "not found, nothing selected, or no link to remove), AMBIGUOUS, CONFLICT_CHANGED "
                    "(expect_url differs: re-read), UNSUPPORTED (a link only partly inside the text; an "
                    "editor that cannot track the change: both track only adding a link; changing or "
                    "removing needs track=false in Writer and track changes off in Word, ask the user first), "
                    "TRACKING_OFF. Marking and undo as in replace_text. Returns the paragraph after the edit "
                    "and old_links, the URLs of the links in the text before.",
                    _schema(
                        {
                            "document": _DOCUMENT,
                            "text": {"type": "string", "minLength": 1},
                            "occurrence": {"type": "integer", "minimum": 1},
                            "within_paragraph": {"type": "integer", "minimum": 0},
                            "selection": {"type": "boolean", "description": "true: the user's selection."},
                            "url": {"type": ["string", "null"], "description": "The link's URL; null removes."},
                            "expect_url": {"type": "string", "minLength": 1},
                            "track": _TRACK,
                        }
                    )
                    | {"required": ["url"]},
                    self._set_link,
                ),
                Tool(
                    "list_comments",
                    "The document's comments in document order: {document, comments: [{id, author, text, "
                    "anchor_text, resolved, paragraph, date, replies: [{id, author, text, parent_id, date}]}]}. "
                    "author is what the editor shows (the agent never sets it); comments the agent wrote start "
                    "with '[<agent label>]'. paragraph is the body paragraph the anchor starts in (absent "
                    "outside the body). Read-only.",
                    _schema({"document": _DOCUMENT}),
                    self._list_comments,
                ),
                Tool(
                    "add_comment",
                    "Add a comment 'text' to the document; it is shown starting with '[<agent label>]' "
                    "(added if missing). Give exactly one of: 'anchor' (exact text, found when the call "
                    "runs, as replace_text's 'old', with occurrence/within_paragraph to pick one match), "
                    "'paragraph' + 'expect_hash' (+ 'id') from read, for the whole paragraph, or 'reply_to' "
                    "(a comment or reply id from list_comments) to reply in that comment's thread. Does not "
                    "need track changes and changes no text; one undo step. Errors: CONFLICT_NOT_FOUND (also "
                    "an unknown reply_to), AMBIGUOUS, CONFLICT_CHANGED (re-read), UNSUPPORTED (anchor spans a "
                    "tracked deletion, field, footnote or another comment's anchor; replies not supported by "
                    "this editor). Returns the new comment as list_comments shows it (a reply has parent_id).",
                    _schema(
                        {
                            "document": _DOCUMENT,
                            "text": {"type": "string", "minLength": 1},
                            "anchor": {"type": "string", "minLength": 1},
                            "occurrence": {"type": "integer", "minimum": 1},
                            "within_paragraph": {"type": "integer", "minimum": 0},
                            "paragraph": {"type": "integer", "minimum": 0},
                            "expect_hash": {"type": "string"},
                            "id": {"type": "string"},
                            "reply_to": {"type": "string", "minLength": 1},
                        }
                    )
                    | {"required": ["text"]},
                    self._add_comment,
                ),
                Tool(
                    "resolve_comment",
                    "Mark comment 'comment_id' (a top-level id from list_comments) resolved, or reopen it with "
                    "resolved=false. Changes no text and needs no track changes; one undo step. Errors: "
                    "CONFLICT_NOT_FOUND (unknown id), UNSUPPORTED (a reply's id: resolve its thread; or not "
                    "supported by this editor). Returns {document, id, resolved}.",
                    _schema(
                        {
                            "document": _DOCUMENT,
                            "comment_id": {"type": "string", "minLength": 1},
                            "resolved": {"type": "boolean", "default": True},
                        }
                    )
                    | {"required": ["comment_id"]},
                    self._resolve_comment,
                ),
                Tool(
                    "wait_for_comments",
                    "Wait until a comment or reply mentioning '@<agent label>' (case-insensitive) is added "
                    "to the document, or an existing one is edited to mention it, then return it. Mentions "
                    "present when the wait begins, other new comments and the agent's own comments do not "
                    "count. The daemon polls the editor every few seconds; edits by this or other agents "
                    "keep working meanwhile. 'timeout' in seconds (default 300, at most 3600). Returns "
                    "{document, timed_out, comments: [...]}: comments as list_comments shows them, replies "
                    "with parent_id and their thread's anchor_text; on timeout timed_out is true and "
                    "comments is empty.",
                    _schema(
                        {
                            "document": _DOCUMENT,
                            "timeout": {
                                "type": "number",
                                "exclusiveMinimum": 0,
                                "maximum": MAX_WAIT,
                                "default": DEFAULT_WAIT,
                            },
                        }
                    ),
                    self._wait_for_comments,
                ),
            )
        }

    def describe(self) -> list[dict[str, Any]]:
        return [t.describe() for t in self._tools.values()]

    def takes_document(self, name: str) -> bool:
        """Whether tool `name` works on one document (has a `document` argument)."""
        tool = self._tools.get(name)
        return tool is not None and "document" in tool.input_schema["properties"]

    async def call(
        self, name: str, arguments: Mapping[str, Any] | None, settings: AgentSettings | None = None
    ) -> Any:
        """`settings` are the calling session's (agent label, edit marking); defaults if None."""
        tool = self._tools.get(name)
        if tool is None:
            raise InvalidRequest(f"unknown tool {name!r}")
        args = dict(arguments or {})
        unknown = sorted(set(args) - set(tool.input_schema["properties"]))
        if unknown:
            raise InvalidRequest(f"unknown argument(s) for {name}: {unknown}")
        return await tool.handler(args, settings or AgentSettings())

    # --- document resolution (A4) ---------------------------------------

    async def _resolve(self, args: Mapping[str, Any]) -> Resolved:
        await self.registry.refresh()
        return self.registry.resolve(args.get("document"))

    @contextlib.asynccontextmanager
    async def _turn(self, doc: Resolved, settings: AgentSettings, action: Action, where: Where) -> AsyncIterator[None]:
        """Wait in the edit queue, showing the agent cursor while queued and running (B10)."""
        if self.cursors is None:
            async with self.edits.turn(doc.id):
                yield
            return
        async with self.cursors.edit(doc, settings.label, action, where) as entry:
            async with self.edits.turn(doc.id):
                self.cursors.running(entry)
                yield

    # --- handlers ----------------------------------------------------------

    async def _list_documents(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        await self.registry.refresh()
        self.registry.require_connected()
        return self.registry.documents()

    async def _get_outline(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        doc = await self._resolve(args)
        read = await doc.backend.read_paragraphs(doc.key, 0, None)
        return {"document": doc.id, "total": read.total, "headings": outline(read.items)}

    async def _read(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        heading = args.get("heading")
        if heading is not None:
            bad_int = isinstance(heading, int) and (isinstance(heading, bool) or heading < 0)
            if bad_int or not isinstance(heading, (int, str)) or heading == "":
                raise InvalidRequest("'heading' must be a paragraph index >= 0 or a non-empty heading text")
            if args.get("start") is not None or args.get("end") is not None:
                raise InvalidRequest("pass either 'heading' or 'start'/'end', not both")
        start = _opt_int(args, "start") or 0
        end = _opt_int(args, "end")
        if end is not None and end < start:
            raise InvalidRequest(f"'end' ({end}) must be >= 'start' ({start})")
        fmt = args.get("format", "markdown")
        if fmt not in ("markdown", "json"):
            raise InvalidRequest("'format' must be 'markdown' or 'json'")
        doc = await self._resolve(args)
        section = None
        if heading is None:
            read = await doc.backend.read_paragraphs(doc.key, start, end, formats=True)
            items = read.items
        else:
            # The whole body in one editor call, so the section bounds and its text agree.
            read = await doc.backend.read_paragraphs(doc.key, 0, None, formats=True)
            start = resolve_heading(read.items, heading)
            section = read.items[start]
            items = read.items[start : section_end(read.items, start)]
        if fmt == "markdown":
            return render_read(doc.id, items, start, read.total, section=section)
        out = {
            "document": doc.id,
            "start": start,
            "end": start + len(items),
            "total": read.total,
            "paragraphs": list(items),
        }
        if section is not None:
            out["heading"] = section.text
        return out

    async def _find(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        query = _str_arg(args, "query", allow_empty=False)
        ignore_case = args.get("ignore_case", False)
        if not isinstance(ignore_case, bool):
            raise InvalidRequest("'ignore_case' must be true or false")
        limit = _opt_int(args, "max_results", minimum=1) or 50
        doc = await self._resolve(args)
        read = await doc.backend.read_paragraphs(doc.key, 0, None)
        return {"document": doc.id} | find(read.items, query, ignore_case=ignore_case, limit=limit)

    async def _get_selection(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        doc = await self._resolve(args)
        sel = await doc.backend.get_selection(doc.key)
        # Headings and neighbours: up to the paragraph after the selection.
        context = await doc.backend.read_paragraphs(doc.key, 0, sel.end_paragraph + 2)
        return {"document": doc.id} | selection_context(sel, context.items)

    async def _get_track_changes(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        doc = await self._resolve(args)
        return {"document": doc.id, "track_changes": await doc.backend.get_track_changes(doc.key)}

    async def _replace_text(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        target = TextTarget(
            _str_arg(args, "old", allow_empty=False),
            occurrence=_opt_int(args, "occurrence", minimum=1),
            within_paragraph=_opt_int(args, "within_paragraph"),
        )
        new = _str_arg(args, "new", allow_empty=True)
        if any(c in new for c in _BREAKS):
            raise InvalidRequest("'new' must not contain line or paragraph breaks; use insert_paragraphs (B5)")
        track = _track(args)
        doc = await self._resolve(args)
        async with self._turn(doc, settings, "edit", target):
            result = await doc.backend.replace_range(doc.key, target, new, track=track, marker=settings.marker)
        return self._edit_result(doc.id, result)

    async def _replace_selection(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        new = _str_arg(args, "new", allow_empty=True)
        if any(c in new for c in _BREAKS):
            raise InvalidRequest("'new' must not contain line or paragraph breaks; use insert_paragraphs (B5)")
        track = _track(args)
        doc = await self._resolve(args)
        async with self._turn(doc, settings, "edit", SelectionTarget()):
            # The backend reads the selection inside its edit transaction (B3).
            result = await doc.backend.replace_range(
                doc.key, SelectionTarget(), new, track=track, marker=settings.marker
            )
        return self._edit_result(doc.id, result)

    async def _insert_paragraphs(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        content = _str_arg(args, "content", allow_empty=False)
        blocks = parse_content(content)
        if not blocks:
            raise InvalidRequest("'content' holds no paragraph (blank lines are skipped)")
        if len(blocks) > MAX_INSERT:
            raise InvalidRequest(f"at most {MAX_INSERT} paragraphs per call")
        if any(c in _INSERT_BREAKS for b in blocks for c in b.text):
            raise InvalidRequest("'content' must not contain page, section or Unicode paragraph breaks")
        for url in {r.link for b in blocks for r in b.runs if r.link}:
            check_url(url)
        position = args.get("position", "after")
        if position not in ("before", "after"):
            raise InvalidRequest("'position' must be 'before' or 'after'")
        given = [k for k in ("text", "heading", "paragraph") if args.get(k) is not None]
        if len(given) != 1:
            raise InvalidRequest("anchor with exactly one of 'text', 'heading' or 'paragraph'")
        kind = given[0]
        for key, owner in (("occurrence", "text"), ("within_paragraph", "text"), ("expect_hash", "paragraph"),
                           ("id", "paragraph")):
            if args.get(key) is not None and kind != owner:
                raise InvalidRequest(f"'{key}' only goes with '{owner}'")
        heading = args.get("heading")
        anchor: TextTarget | ParagraphTarget | None = None
        if kind == "text":
            anchor = TextTarget(
                _str_arg(args, "text", allow_empty=False),
                occurrence=_opt_int(args, "occurrence", minimum=1),
                within_paragraph=_opt_int(args, "within_paragraph"),
            )
        elif kind == "paragraph":
            pid = args.get("id")
            if pid is not None and (not isinstance(pid, str) or not pid):
                raise InvalidRequest("'id' must be a non-empty string")
            anchor = ParagraphTarget(
                _opt_int(args, "paragraph"),  # type: ignore[arg-type]
                _str_arg(args, "expect_hash", allow_empty=False),
                pid,
            )
        elif (isinstance(heading, int) and (isinstance(heading, bool) or heading < 0)) or not isinstance(
            heading, (int, str)
        ) or heading == "":
            raise InvalidRequest("'heading' must be a paragraph index >= 0 or a non-empty heading text")
        track = _track(args)
        doc = await self._resolve(args)
        async with self._turn(doc, settings, "edit", anchor or HeadingRef(heading)):  # type: ignore[arg-type]
            if anchor is None:
                # Name the heading by index + hash; the backend checks the hash when it writes.
                read = await doc.backend.read_paragraphs(doc.key, 0, None)
                at = resolve_heading(read.items, heading)  # type: ignore[arg-type]
                anchor = ParagraphTarget(at, read.items[at].hash, read.items[at].id)
            result = await doc.backend.insert(
                doc.key, anchor, position, blocks, track=track, marker=settings.marker
            )
        return self._edit_result(doc.id, result)

    async def _delete_paragraphs(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        target = _paragraph_target(args)
        track = _track(args)
        doc = await self._resolve(args)
        async with self._turn(doc, settings, "edit", target):
            result = await doc.backend.delete_range(doc.key, target, track=track, marker=settings.marker)
        return self._edit_result(doc.id, result)

    async def _set_style(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        style = _str_arg(args, "style", allow_empty=False)
        if style != style.strip() or any(c in style for c in _BREAKS):
            raise InvalidRequest("'style' must be a style name without surrounding spaces or line breaks")
        target = _paragraph_target(args)
        track = _track(args)
        doc = await self._resolve(args)
        async with self._turn(doc, settings, "edit", target):
            result = await doc.backend.set_style(doc.key, target, style, track=track, marker=settings.marker)
        return self._edit_result(doc.id, result)

    async def _set_link(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        if "url" not in args:
            raise InvalidRequest("'url' is required (null removes the link)")
        url = None if args["url"] is None else check_url(args["url"])
        expect = args.get("expect_url")
        if expect is not None and (not isinstance(expect, str) or not expect):
            raise InvalidRequest("'expect_url' must be a non-empty string")
        selection = args.get("selection")
        if selection is not None and not isinstance(selection, bool):
            raise InvalidRequest("'selection' must be true or false")
        target: TextTarget | SelectionTarget
        if selection:
            if any(args.get(k) is not None for k in ("text", "occurrence", "within_paragraph")):
                raise InvalidRequest("pass either 'text' or selection=true, not both")
            target = SelectionTarget()
        elif args.get("text") is None:
            raise InvalidRequest("target the link with 'text' or selection=true")
        else:
            target = TextTarget(
                _str_arg(args, "text", allow_empty=False),
                occurrence=_opt_int(args, "occurrence", minimum=1),
                within_paragraph=_opt_int(args, "within_paragraph"),
            )
        track = _track(args)
        doc = await self._resolve(args)
        async with self._turn(doc, settings, "edit", target):
            result = await doc.backend.set_link(
                doc.key, target, url, expect, track=track, marker=settings.marker
            )
        return self._edit_result(doc.id, result)

    async def _list_comments(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        doc = await self._resolve(args)
        comments = await doc.backend.list_comments(doc.key)
        return {"document": doc.id, "comments": [c.to_dict() for c in comments]}

    async def _add_comment(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        text = _str_arg(args, "text", allow_empty=False)
        if not text.strip() or len(text) > MAX_COMMENT or any(c in _COMMENT_BREAKS for c in text):
            raise InvalidRequest(
                f"'text' must be non-blank, at most {MAX_COMMENT} characters, with \\n as the only break"
            )
        given = [k for k in ("anchor", "paragraph", "reply_to") if args.get(k) is not None]
        if len(given) != 1:
            raise InvalidRequest("give exactly one of 'anchor', 'paragraph' or 'reply_to'")
        for key, owner in (("occurrence", "anchor"), ("within_paragraph", "anchor"), ("expect_hash", "paragraph"),
                           ("id", "paragraph")):
            if args.get(key) is not None and given[0] != owner:
                raise InvalidRequest(f"'{key}' only goes with '{owner}'")
        target: TextTarget | ParagraphTarget | None = None
        reply_to: str | None = None
        if given[0] == "anchor":
            target = TextTarget(
                _str_arg(args, "anchor", allow_empty=False),
                occurrence=_opt_int(args, "occurrence", minimum=1),
                within_paragraph=_opt_int(args, "within_paragraph"),
            )
        elif given[0] == "paragraph":
            target = _paragraph_target({k: args.get(k) for k in ("paragraph", "expect_hash", "id")})
        else:
            reply_to = _str_arg(args, "reply_to", allow_empty=False)
        doc = await self._resolve(args)
        where: Where = target if target is not None else CommentRef(reply_to)  # type: ignore[arg-type]
        async with self._turn(doc, settings, "comment", where):
            comment = await doc.backend.add_comment(
                doc.key, target, agent_comment_text(settings.label, text), reply_to, label=settings.label
            )
        return {"document": doc.id} | comment.to_dict()

    async def _resolve_comment(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        comment_id = _str_arg(args, "comment_id", allow_empty=False)
        resolved = args.get("resolved", True)
        if not isinstance(resolved, bool):
            raise InvalidRequest("'resolved' must be true or false")
        doc = await self._resolve(args)
        async with self._turn(doc, settings, "comment", CommentRef(comment_id)):
            comment = await doc.backend.resolve_comment(doc.key, comment_id, resolved, label=settings.label)
        return {"document": doc.id, "id": comment.id, "resolved": comment.resolved}

    async def _wait_for_comments(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        timeout = args.get("timeout", DEFAULT_WAIT)
        if isinstance(timeout, bool) or not isinstance(timeout, (int, float)) or not 0 < timeout <= MAX_WAIT:
            raise InvalidRequest(f"'timeout' must be a number of seconds > 0 and <= {MAX_WAIT:g}")
        doc = await self._resolve(args)
        # Not in the edit queue: a read, so edits to this document go on (B9).
        seen = _mention_state(await doc.backend.list_comments(doc.key), settings.label)
        loop = asyncio.get_running_loop()
        deadline = loop.time() + timeout
        while (remaining := deadline - loop.time()) > 0:
            await asyncio.sleep(min(self.poll_interval, remaining))
            try:
                comments = await doc.backend.list_comments(doc.key)
            except OfficeError as exc:
                if exc.code == ErrorCode.EDITOR_BUSY:
                    continue  # a dialog is open; try again next poll
                raise
            if new := _new_mentions(comments, seen, settings.label):
                return {"document": doc.id, "timed_out": False, "comments": new}
            seen = _mention_state(comments, settings.label)
        return {"document": doc.id, "timed_out": True, "comments": []}

    @staticmethod
    def _edit_result(doc_id: str, result: EditResult) -> dict[str, Any]:
        # Backends name documents by their own key; agents see the daemon id.
        return result.to_dict() | {"document": doc_id}
