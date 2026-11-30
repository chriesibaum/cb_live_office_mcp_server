"""Writer backend: the daemon's connection to the in-process LibreOffice helper (spec §4.1; A6).

The helper (`writer_extension/cb_live_office_helper.py`, shipped as
`cb-live-office.oxt`) runs inside soffice and listens on `lo-helper.sock` in
the runtime dir. The daemon connects on start and again lazily whenever a
tool needs LibreOffice and no connection is up; it never starts or stops
LibreOffice. One connection serves all open Writer documents; each is keyed
by its `RuntimeUID`.

Protocol: line-delimited JSON-RPC 2.0. The daemon's first call is `hello`;
a helper with a different protocol or helper version, or a LibreOffice older
than `MIN_LIBREOFFICE`, is disconnected and its reason becomes the tools'
NO_EDITOR_CONNECTED hint (rerun setup / update LibreOffice). The helper
pushes `event` notifications (opened, activated, changed, closed) that are
passed to the registry.

When the connection drops (LibreOffice quit or crashed), pending calls fail
with NO_EDITOR_CONNECTED and the registry drops every Writer document. The
next tool call reconnects to a restarted LibreOffice; the daemon keeps
running. A helper that does not answer within the call timeout gives
EDITOR_BUSY; the helper answers EDITOR_BUSY itself first when soffice's main
thread is blocked (D34).

Paragraph hashes are computed here, from the visible text the helper
returns (D35).
"""

from __future__ import annotations

import asyncio
import contextlib
import itertools
import json
import logging
import re
import time
from collections.abc import Sequence
from pathlib import Path
from typing import Any, Literal

from . import __version__
from .backend import (
    add_comment_outcome,
    add_comment_params,
    require,
    resolve_comment_outcome,
    resolve_comment_params,
    comments_outcome,
    delete_outcome,
    insert_outcome,
    insert_params,
    para_from_wire,
    Content,
    EditorDocument,
    EditorEvents,
    replace_outcome,
    replace_params,
    replace_selection_outcome,
    replace_selection_params,
    set_link_params,
    set_link_outcome,
    paragraph_edit_params,
    style_outcome,
    target_outcome,
    target_params,
)
from .cursor import CursorState
from .errors import ErrorCode, InvalidRequest, OfficeError
from .ipc import RuntimePaths
from .markdown import Block
from .model import (
    Capability,
    Comment,
    EditMarker,
    Editor,
    EditResult,
    Para,
    ParagraphRangeTarget,
    Paragraphs,
    ParagraphTarget,
    Selection,
    SelectionTarget,
    Target,
    TextTarget,
)
from .navigation import selection_outcome
from .registry import CONNECT_HINT
from .word import EditorPresence

log = logging.getLogger(__name__)

PROTOCOL_VERSION = 1  # = PROTOCOL_VERSION in the helper
HELPER_VERSION = __version__  # the helper shipped in this wheel
MIN_LIBREOFFICE = (26, 2)  # N7, pinned by S2
SOCKET_NAME = "lo-helper.sock"  # = SOCKET_NAME in the helper
ENV_WRITER = "CB_LIVE_OFFICE_WRITER"  # "0" disables the Writer backend
CALL_TIMEOUT = 30.0  # the helper gives up on soffice's main thread after 20 s
CONNECT_TIMEOUT = 2.0
HELLO_TIMEOUT = 5.0
STREAM_LIMIT = 16 * 1024 * 1024
PRESENCE_KEY = "writer"

START_HINT = CONNECT_HINT[Editor.WRITER]
SETUP_HINT = "Ask the user to run `cb-live-office setup` to update the LibreOffice extension, then restart LibreOffice."
BUSY_HINT = "Ask the user to close any open dialog in LibreOffice, then retry."

WRITER_CAPABILITIES_BUILT: frozenset[Capability] = frozenset(
    {
        Capability.READ,
        Capability.SELECTION,
        Capability.REPLACE,
        Capability.INSERT,
        Capability.DELETE,
        Capability.STYLES,
        Capability.TRACK_CHANGES,
        Capability.PARAGRAPH_IDS,
        Capability.SINGLE_UNDO,
        Capability.COMMENTS,
        Capability.COMMENT_REPLIES,
        Capability.COMMENT_RESOLVE,
        Capability.LINKS,
        Capability.CURSOR_STATUS,
    }
)


class HelperError(RuntimeError):
    """The helper failed in a way that is not one of the §6 codes (a bug or a UNO exception)."""


def helper_socket(paths: RuntimePaths) -> Path:
    return paths.dir / SOCKET_NAME


def parse_version(text: str) -> tuple[int, ...]:
    """'26.2.0.3' -> (26, 2, 0, 3); non-numeric tails are ignored."""
    parts = []
    for piece in str(text).split("."):
        m = re.match(r"\d+", piece)
        if not m:
            break
        parts.append(int(m.group()))
    return tuple(parts)


def check_hello(hello: Any) -> str | None:
    """None if the helper fits this daemon, else the reason (used as the setup hint)."""
    if not isinstance(hello, dict):
        return f"The LibreOffice helper sent an invalid hello. {SETUP_HINT}"
    helper, protocol = hello.get("helper"), hello.get("protocol")
    if protocol != PROTOCOL_VERSION or helper != HELPER_VERSION:
        return (
            f"The cb-live-office LibreOffice extension is version {helper or 'unknown'} "
            f"(protocol {protocol}), but this server needs {HELPER_VERSION} (protocol {PROTOCOL_VERSION}). "
            f"{SETUP_HINT}"
        )
    lo = hello.get("libreoffice") if isinstance(hello.get("libreoffice"), dict) else {}
    version = str(lo.get("version") or "")
    if parse_version(version)[:2] < MIN_LIBREOFFICE:
        need = ".".join(map(str, MIN_LIBREOFFICE))
        return (
            f"LibreOffice {version or '(unknown version)'} is too old for cb-live-office: it needs "
            f"LibreOffice {need} or newer. Ask the user to update LibreOffice."
        )
    return None


def _document(raw: Any) -> EditorDocument:
    if not isinstance(raw, dict):
        raise ValueError("document must be an object")
    key, title, tracking = raw.get("key"), raw.get("title"), raw.get("track_changes")
    if not isinstance(key, str) or not key or not isinstance(title, str) or not isinstance(tracking, bool):
        raise ValueError("document needs key, title and track_changes")
    return EditorDocument(key, title or "Untitled", tracking)


class _Connection:
    def __init__(self, reader: asyncio.StreamReader, writer: asyncio.StreamWriter) -> None:
        self.reader, self.writer = reader, writer
        self.pending: dict[int, asyncio.Future[dict[str, Any]]] = {}
        self.task: asyncio.Task[None] | None = None
        self.ready = False  # hello accepted
        self.hello: dict[str, Any] = {}


class WriterBackend:
    editor = Editor.WRITER

    def __init__(
        self,
        socket_path: Path,
        *,
        call_timeout: float = CALL_TIMEOUT,
        connect_timeout: float = CONNECT_TIMEOUT,
        hello_timeout: float = HELLO_TIMEOUT,
    ) -> None:
        self.socket_path = Path(socket_path)
        self.call_timeout = call_timeout
        self.connect_timeout = connect_timeout
        self.hello_timeout = hello_timeout
        self._conn: _Connection | None = None
        self._connect_lock = asyncio.Lock()
        self._listener: EditorEvents | None = None
        self._presence: EditorPresence | None = None
        self._ids = itertools.count(1)
        self._docs: dict[str, EditorDocument] = {}  # last known, for set_listener replay
        self.unsupported: str | None = None  # last refused helper, until a fitting one connects
        self.last_error: str | None = None  # why the last connect failed (status only)

    # --- lifecycle -----------------------------------------------------------

    @property
    def connected(self) -> bool:
        return self._conn is not None and self._conn.ready

    async def start(self, presence: EditorPresence | None = None) -> None:
        """Try once to connect. Never raises: LibreOffice may simply not be running."""
        self._presence = presence
        with contextlib.suppress(OfficeError):
            await self._ensure_connected()

    async def close(self) -> None:
        conn = self._conn
        if conn is not None:
            conn.writer.close()
            if conn.task is not None:
                with contextlib.suppress(asyncio.CancelledError, Exception):
                    await conn.task
            self._lost(conn, "the daemon is shutting down")

    def status(self) -> dict[str, Any]:
        out: dict[str, Any] = {"socket": str(self.socket_path), "connected": self.connected}
        if self.connected:
            lo = self._conn.hello.get("libreoffice") or {}  # type: ignore[union-attr]
            out["libreoffice"] = f"{lo.get('name', 'LibreOffice')} {lo.get('version', '')}".strip()
            out["documents"] = len(self._docs)
        error = self.unsupported or self.last_error
        if error:
            out["error"] = error
        return out

    def set_listener(self, listener: EditorEvents | None) -> None:
        self._listener = listener
        if listener is not None and self.connected:
            for doc in self._docs.values():
                listener.document_opened(self, doc)

    def _hint(self) -> str:
        return self.unsupported or START_HINT

    def _not_connected(self, message: str = "LibreOffice is not connected") -> OfficeError:
        return OfficeError(ErrorCode.NO_EDITOR_CONNECTED, message, hint=self._hint())

    async def _ensure_connected(self) -> _Connection:
        if self.connected:
            return self._conn  # type: ignore[return-value]
        async with self._connect_lock:
            if self.connected:
                return self._conn  # type: ignore[return-value]
            try:
                reader, writer = await asyncio.wait_for(
                    asyncio.open_unix_connection(str(self.socket_path), limit=STREAM_LIMIT),
                    self.connect_timeout,
                )
            except (OSError, TimeoutError) as exc:
                # No socket or nobody listening: LibreOffice is not running, or runs without the helper.
                self.last_error = f"cannot connect to {self.socket_path}: {getattr(exc, 'strerror', None) or exc}"
                raise self._not_connected() from None
            conn = _Connection(reader, writer)
            self._conn = conn
            conn.task = asyncio.create_task(self._read_loop(conn))
            try:
                hello = await self._request(
                    conn, "hello",
                    {"client": "cb-live-office", "version": __version__, "protocol": PROTOCOL_VERSION},
                    self.hello_timeout,
                )
            except OfficeError as exc:
                writer.close()
                self._lost(conn, "hello failed")
                self.last_error = f"the helper did not answer hello: {exc.message}"
                raise self._not_connected() from None
            except HelperError as exc:
                writer.close()
                self._lost(conn, "hello failed")
                self.unsupported = f"The LibreOffice helper refused hello ({exc}). {SETUP_HINT}"
                raise self._not_connected() from None
            reason = check_hello(hello)
            if reason is not None:
                log.warning("refused LibreOffice helper: %s", reason)
                self.unsupported = reason
                writer.close()
                self._lost(conn, "version mismatch")
                raise self._not_connected("the LibreOffice helper does not fit this server")
            conn.hello = hello
            conn.ready = True
            self.unsupported = None
            self.last_error = None
            lo = hello.get("libreoffice") or {}
            log.info("connected to LibreOffice %s (helper %s)", lo.get("version"), hello.get("helper"))
            if self._presence is not None:
                self._presence.editor_connected(PRESENCE_KEY)
        # Register what is open right now, with LibreOffice's current document as the
        # active one; later activations arrive as focus events.
        with contextlib.suppress(OfficeError, HelperError):
            docs, active = await self._list()
            if self._listener is not None:
                for doc in docs:
                    self._listener.document_opened(self, doc, active=doc.key == active)
        if not self.connected:
            raise self._not_connected()
        return conn

    def _lost(self, conn: _Connection, why: str) -> None:
        """The connection is gone: fail its pending calls and drop its documents (once)."""
        if self._conn is not conn:
            return
        self._conn = None
        error = OfficeError(
            ErrorCode.NO_EDITOR_CONNECTED,
            "the connection to LibreOffice was lost (LibreOffice quit or crashed)",
            hint=START_HINT,
        )
        for fut in conn.pending.values():
            if not fut.done():
                fut.set_exception(error)
        conn.pending.clear()
        if conn.ready:
            log.info("LibreOffice disconnected: %s", why)
            self._docs.clear()
            if self._presence is not None:
                self._presence.editor_disconnected(PRESENCE_KEY)
            if self._listener is not None:
                self._listener.editor_disconnected(self)

    async def _read_loop(self, conn: _Connection) -> None:
        try:
            while line := await conn.reader.readline():
                try:
                    msg = json.loads(line)
                except ValueError:
                    log.warning("ignoring malformed helper message")
                    continue
                if isinstance(msg, dict):
                    self._on_message(conn, msg)
        except (ConnectionError, asyncio.LimitOverrunError, ValueError) as exc:
            log.warning("LibreOffice connection failed: %s", exc)
        finally:
            conn.writer.close()
            self._lost(conn, "connection closed")

    def _on_message(self, conn: _Connection, msg: dict[str, Any]) -> None:
        if "id" in msg and ("result" in msg or "error" in msg):
            fut = conn.pending.pop(msg["id"], None) if isinstance(msg["id"], int) else None
            if fut is not None and not fut.done():
                fut.set_result(msg)
            return
        if msg.get("method") == "event" and conn.ready and isinstance(msg.get("params"), dict):
            self._on_event(msg["params"])

    def _on_event(self, params: dict[str, Any]) -> None:
        event = params.get("event")
        try:
            match event:
                case "opened" | "changed":
                    doc = _document(params.get("document"))
                    self._docs[doc.key] = doc
                    if self._listener is not None:
                        self._listener.document_opened(self, doc, active=params.get("active") is True)
                case "activated":
                    key = params.get("key")
                    if key is not None and not isinstance(key, str):
                        raise ValueError("bad key")
                    if self._listener is not None:
                        self._listener.document_activated(self, key)
                case "closed":
                    key = params.get("key")
                    if isinstance(key, str) and self._docs.pop(key, None) is not None:
                        if self._listener is not None:
                            self._listener.document_closed(self, key)
        except ValueError as exc:
            log.warning("ignoring bad %s event from the helper: %s", event, exc)

    # --- calls ---------------------------------------------------------------

    async def _request(self, conn: _Connection, method: str, params: dict[str, Any], timeout: float) -> Any:
        rid = next(self._ids)
        fut: asyncio.Future[dict[str, Any]] = asyncio.get_running_loop().create_future()
        conn.pending[rid] = fut
        try:
            # `deadline`: the helper never starts the work after it (v0.2 gate: no late writes after EDITOR_BUSY).
            request = {"jsonrpc": "2.0", "id": rid, "method": method, "params": params,
                       "deadline": time.time() + timeout}
            conn.writer.write(json.dumps(request).encode() + b"\n")
            await conn.writer.drain()
            msg = await asyncio.wait_for(fut, timeout)
        except ConnectionError:
            self._lost(conn, "write failed")
            raise self._not_connected("the connection to LibreOffice was lost") from None
        except TimeoutError:
            raise OfficeError(
                ErrorCode.EDITOR_BUSY, f"LibreOffice did not answer {method} within {timeout:g}s", hint=BUSY_HINT
            ) from None
        finally:
            conn.pending.pop(rid, None)
        error = msg.get("error")
        if error is not None:
            data = error.get("data") if isinstance(error, dict) else None
            kind = data.get("error") if isinstance(data, dict) else None
            message = error.get("message", "") if isinstance(error, dict) else str(error)
            if kind in ErrorCode.__members__:
                hint = BUSY_HINT if kind == ErrorCode.EDITOR_BUSY else None
                raise OfficeError(ErrorCode(kind), message, hint=hint)
            if kind == "BAD_REQUEST":
                raise InvalidRequest(message)
            raise HelperError(f"LibreOffice helper: {message}")
        return msg.get("result")

    async def _call(self, method: str, params: dict[str, Any] | None = None) -> Any:
        conn = await self._ensure_connected()
        return await self._request(conn, method, params or {}, self.call_timeout)

    # --- Backend protocol ----------------------------------------------------

    def capabilities(self) -> frozenset[Capability]:
        # Only what is built; the rest of the §7 matrix arrives with A7-B10.
        return WRITER_CAPABILITIES_BUILT

    async def list_documents(self) -> list[EditorDocument]:
        docs, _ = await self._list()
        return docs

    async def _list(self) -> tuple[list[EditorDocument], str | None]:
        result = await self._call("list_documents")
        docs = [_document(d) for d in result["documents"]]
        self._docs = {d.key: d for d in docs}
        active = result.get("active")
        return docs, active if isinstance(active, str) and active in self._docs else None

    async def get_paragraphs(self, doc: str, start: int = 0, end: int | None = None) -> list[Para]:
        return list((await self.read_paragraphs(doc, start, end)).items)

    async def read_paragraphs(
        self, doc: str, start: int = 0, end: int | None = None, *, formats: bool = False
    ) -> Paragraphs:
        if start < 0 or (end is not None and end < start):
            raise InvalidRequest(f"bad paragraph interval {start}..{end}")
        result = await self._call("get_paragraphs", {"doc": doc, "start": start, "end": end} | ({"formats": True} if formats else {}))
        items = tuple(para_from_wire(p) for p in result["paragraphs"])
        return Paragraphs(items, int(result["count"]))

    async def get_track_changes(self, doc: str) -> bool:
        result = await self._call("get_track_changes", {"doc": doc})
        tracking = bool(result["track_changes"])
        if doc in self._docs:
            old = self._docs[doc]
            self._docs[doc] = EditorDocument(old.key, old.title, tracking)
        return tracking

    async def get_selection(self, doc: str) -> Selection:
        return selection_outcome(await self._call("get_selection", {"doc": doc}))

    async def resolve_target(self, doc: str, target: ParagraphTarget | ParagraphRangeTarget) -> range:
        return target_outcome(target, await self._call("check_target", {"doc": doc, **target_params(target)}))

    async def replace_range(
        self,
        doc: str,
        target: Target,
        new: Content,
        *,
        track: bool = True,
        marker: EditMarker | None = None,
    ) -> EditResult:
        if isinstance(target, SelectionTarget):
            outcome = await self._call("replace_selection", {"doc": doc, **replace_selection_params(new, track, marker)})
            result = replace_selection_outcome(doc, track, outcome)
        elif isinstance(target, TextTarget):
            outcome = await self._call("replace_text", {"doc": doc, **replace_params(target, new, track, marker)})
            result = replace_outcome(doc, target, track, outcome)
        else:
            raise OfficeError(
                ErrorCode.UNSUPPORTED,
                f"the Writer backend cannot replace a {target.to_dict()['type']} target",
            )
        return result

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
        params = insert_params(anchor, where, new, track, marker)
        return insert_outcome(doc, anchor, track, await self._call("insert_paragraphs", {"doc": doc, **params}))

    async def delete_range(
        self,
        doc: str,
        target: ParagraphTarget | ParagraphRangeTarget,
        *,
        track: bool = True,
        marker: EditMarker | None = None,
    ) -> EditResult:
        params = paragraph_edit_params(target, track, marker)
        result = delete_outcome(doc, target, track, await self._call("delete_paragraphs", {"doc": doc, **params}))
        return result

    async def set_style(
        self,
        doc: str,
        target: ParagraphTarget | ParagraphRangeTarget,
        style: str,
        *,
        track: bool = True,
        marker: EditMarker | None = None,
    ) -> EditResult:
        params = paragraph_edit_params(target, track, marker, style=style)
        result = style_outcome(doc, target, style, track, await self._call("set_style", {"doc": doc, **params}))
        return result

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
        params = set_link_params(target, url, expect_url, track, marker)
        result = set_link_outcome(doc, target, expect_url, track, await self._call("set_link", {"doc": doc, **params}))
        return result

    async def show_cursor(self, doc: str, cursor: CursorState | None) -> None:
        # The frame's status bar (XStatusIndicator); no document change (S3, B10).
        if cursor is None:
            await self._call("cursor_clear", {"doc": doc})
        else:
            await self._call("cursor_show", {"doc": doc, "text": cursor.text})

    async def list_comments(self, doc: str) -> list[Comment]:
        return comments_outcome(await self._call("list_comments", {"doc": doc}))

    async def add_comment(
        self,
        doc: str,
        target: Target | None,
        text: str,
        reply_to: str | None = None,
        *,
        label: str | None = None,
    ) -> Comment:
        if reply_to is not None:
            require(self.capabilities(), Capability.COMMENT_REPLIES, self.editor)
        params = add_comment_params(target, text, reply_to, label)
        return add_comment_outcome(target, await self._call("add_comment", {"doc": doc, **params}))

    async def resolve_comment(
        self, doc: str, comment_id: str, resolved: bool = True, *, label: str | None = None
    ) -> Comment:
        require(self.capabilities(), Capability.COMMENT_RESOLVE, self.editor)
        params = resolve_comment_params(comment_id, resolved, label)
        return resolve_comment_outcome(await self._call("resolve_comment", {"doc": doc, **params}))
