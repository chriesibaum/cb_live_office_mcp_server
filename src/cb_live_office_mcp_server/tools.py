"""MCP tool definitions. They live in the daemon; shims only discover and forward (spec §4.1).

Tools resolve their `document` argument through the `DocumentRegistry`
(A4): a daemon id, a unique title, or the most recently active document.
Edit tools wait their turn in the per-document `EditQueue` (A9); the
backend checks target and tracking only when the edit runs.
"""

from __future__ import annotations

from collections.abc import Awaitable, Callable, Mapping
from dataclasses import dataclass
from typing import Any

from .edit_queue import EditQueue
from .errors import InvalidRequest
from .markdown import render_read
from .model import AgentSettings, EditResult, TextTarget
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


class ToolSet:
    def __init__(self, registry: DocumentRegistry, edits: EditQueue | None = None) -> None:
        self.registry = registry
        self.edits = edits or EditQueue()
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
                    "read",
                    "Read the live document body as the user sees it now, unsaved typing "
                    "included and tracked deletions left out. Paragraphs start..end (end "
                    "exclusive; omit both for the whole body). Default format 'markdown': one "
                    "line per paragraph, '<index> <hash> | <text>', headings as '#'..'######', "
                    "other non-body styles in parentheses, line breaks inside a paragraph shown "
                    "as \\n. Format 'json': {document, start, end, total, paragraphs: [{index, "
                    "style, text, hash, id?}]} with the exact text. Use index and hash to target "
                    "paragraphs in edits.",
                    _schema(
                        {
                            "document": _DOCUMENT,
                            "start": {"type": "integer", "minimum": 0},
                            "end": {"type": "integer", "minimum": 0},
                            "format": {"type": "string", "enum": ["markdown", "json"], "default": "markdown"},
                        }
                    ),
                    self._read,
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
            )
        }

    def describe(self) -> list[dict[str, Any]]:
        return [t.describe() for t in self._tools.values()]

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

    # --- handlers ----------------------------------------------------------

    async def _list_documents(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        await self.registry.refresh()
        self.registry.require_connected()
        return self.registry.documents()

    async def _read(self, args: Mapping[str, Any], settings: AgentSettings) -> Any:
        start = _opt_int(args, "start") or 0
        end = _opt_int(args, "end")
        if end is not None and end < start:
            raise InvalidRequest(f"'end' ({end}) must be >= 'start' ({start})")
        fmt = args.get("format", "markdown")
        if fmt not in ("markdown", "json"):
            raise InvalidRequest("'format' must be 'markdown' or 'json'")
        doc = await self._resolve(args)
        read = await doc.backend.read_paragraphs(doc.key, start, end)
        if fmt == "markdown":
            return render_read(doc.id, read.items, start, read.total)
        return {
            "document": doc.id,
            "start": start,
            "end": start + len(read.items),
            "total": read.total,
            "paragraphs": list(read.items),
        }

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
        async with self.edits.turn(doc.id):
            result = await doc.backend.replace_range(doc.key, target, new, track=track, marker=settings.marker)
        return self._edit_result(doc.id, result)

    @staticmethod
    def _edit_result(doc_id: str, result: EditResult) -> dict[str, Any]:
        # Backends name documents by their own key; agents see the daemon id.
        return result.to_dict() | {"document": doc_id}
