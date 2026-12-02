"""Word backend: the daemon's HTTPS + WSS bridge to the task pane (spec §4.1, §8; A5).

One port on 127.0.0.1 serves the pane's static files (HTTPS) and its
websocket (WSS). Each open task pane is one connected document; its backend
key is a random id the pane picks per page load. Closing the pane closes the
socket and unregisters the document (D19).

Pairing (D12): the daemon makes a random token at each start and embeds it
in the page it serves. A websocket without the current token is refused
with HTTP 403, and so is one whose Origin is not the page's own, so other
web pages cannot connect even if they guess the port. After a daemon
restart the pane probes `GET /check?token=…`; 403 tells it to reload the
page and pick up the new token (see addin/src/connection.mts). The pane
page does not authenticate the OS user: all local users must be trusted.

Version check: the pane reports its supported WordApi sets in `hello`. Word
without WordApi 1.6 (`REQUIRED_API`) is refused with a `rejected` message
the pane shows, and tools report the reason as the setup hint.

The pane's wire contract is in addin/src/protocol.mts. Paragraph hashes are
computed here, from the visible text the pane returns (D35).
"""

from __future__ import annotations

import asyncio
import contextlib
import itertools
import json
import logging
import secrets
import ssl
import struct
import time
import zlib
from dataclasses import dataclass, field
from http import HTTPStatus
from pathlib import Path
from collections.abc import Sequence
from typing import Any, Literal, Protocol
from urllib.parse import parse_qs, urlsplit

from websockets.asyncio.server import Server, ServerConnection, serve
from websockets.datastructures import Headers
from websockets.exceptions import ConnectionClosed
from websockets.http11 import Request, Response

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
from .certs import CertificateError, CertPaths, ensure_certs
from .cursor import CursorState
from .errors import ErrorCode, InvalidRequest, OfficeError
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

log = logging.getLogger(__name__)

PROTOCOL_VERSION = 3  # = PROTOCOL_VERSION in addin/src/protocol.mts
REQUIRED_API = "WordApi 1.6"  # = REQUIRED_API there (S1: uniqueLocalId, getTrackedChanges)
HOST = "127.0.0.1"
DEFAULT_PORT = 47830  # not the S1 spike's 47821, so both can run
ENV_WORD = "CB_LIVE_OFFICE_WORD"  # "0" disables the Word bridge
ENV_WORD_PORT = "CB_LIVE_OFFICE_WORD_PORT"
STATIC_DIR = Path(__file__).parent / "word_addin"
CALL_TIMEOUT = 30.0
INFO_TIMEOUT = 2.0  # per pane, when refreshing title and tracking state
HELLO_TIMEOUT = 10.0
MAX_MESSAGE = 16 * 1024 * 1024

# The registry's generic Word hint, so "no editor" messages do not repeat themselves.
OPEN_PANE_HINT = CONNECT_HINT[Editor.WORD]
BUSY_HINT = "Ask the user to close any open dialog in Word, then retry."
EDIT_HINT = ("Do not repeat the edit. Wait for Word to finish, then re-read the document. "
             "If Word never answers, reopen the task pane and re-read before editing.")
EDIT_METHODS = frozenset({"replace_text", "replace_selection", "insert_paragraphs", "delete_paragraphs",
                          "set_style", "set_link", "add_comment", "resolve_comment"})

WORD_CAPABILITIES_BUILT: frozenset[Capability] = frozenset(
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

_CONTENT_TYPES = {
    ".html": "text/html; charset=utf-8",
    ".mjs": "text/javascript; charset=utf-8",
    ".js": "text/javascript; charset=utf-8",
    ".css": "text/css; charset=utf-8",
    ".png": "image/png",
}
_ICON_SIZES = (16, 32, 64, 80, 128)


class EditorPresence(Protocol):
    """Who keeps the daemon alive (A3): the daemon implements this."""

    def editor_connected(self, key: str) -> None: ...

    def editor_disconnected(self, key: str) -> None: ...


class WordPaneError(RuntimeError):
    """The pane failed in a way that is not one of the §6 codes (a bug or an Office.js error)."""


def solid_png(size: int, rgb: tuple[int, int, int] = (0xB0, 0x1E, 0x2D)) -> bytes:
    """Dependency-free square PNG for the manifest icons."""
    raw = (b"\x00" + bytes(rgb) * size) * size

    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data))

    ihdr = struct.pack(">IIBBBBB", size, size, 8, 2, 0, 0, 0)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b"")


@dataclass(eq=False)
class _Pane:
    key: str
    conn: ServerConnection
    title: str
    track_changes: bool
    info: dict[str, Any]
    pending: dict[int, asyncio.Future[dict[str, Any]]] = field(default_factory=dict)
    edit_id: int | None = None

    def document(self) -> EditorDocument:
        return EditorDocument(self.key, self.title, self.track_changes)


def _document_state(raw: Any) -> tuple[str, bool]:
    if not isinstance(raw, dict):
        raise ValueError("document must be an object")
    title, tracking = raw.get("title"), raw.get("track_changes")
    if not isinstance(title, str) or not isinstance(tracking, bool):
        raise ValueError("document needs title (string) and track_changes (bool)")
    return title or "Untitled", tracking


class WordBackend:
    editor = Editor.WORD

    def __init__(
        self,
        certs: CertPaths,
        *,
        port: int = DEFAULT_PORT,
        host: str = HOST,
        token: str | None = None,
        static_dir: Path = STATIC_DIR,
        call_timeout: float = CALL_TIMEOUT,
        info_timeout: float = INFO_TIMEOUT,
        hello_timeout: float = HELLO_TIMEOUT,
    ) -> None:
        self.certs = certs
        self.host = host
        self.port = port
        self.token = token or secrets.token_urlsafe(32)  # per daemon start (D12)
        self.static_dir = static_dir
        self.call_timeout = call_timeout
        self.info_timeout = info_timeout
        self.hello_timeout = hello_timeout
        self._server: Server | None = None
        self._panes: dict[str, _Pane] = {}
        self._listener: EditorEvents | None = None
        self._presence: EditorPresence | None = None
        self._ids = itertools.count(1)
        self.unavailable: str | None = None  # why the bridge is not listening
        self.unsupported: str | None = None  # last refused Word, until a supported one connects
        self._sessions: list[dict[str, Any]] = []  # latest session overview (B11)
        self._sessions_seq = 0  # panes ignore an overview older than the last one shown
        self._sends: set[asyncio.Task[None]] = set()

    # --- lifecycle -----------------------------------------------------------

    @property
    def origin(self) -> str:
        return f"https://localhost:{self.port}"

    @property
    def allowed_origins(self) -> frozenset[str]:
        return frozenset({self.origin, f"https://127.0.0.1:{self.port}"})

    @property
    def listening(self) -> bool:
        return self._server is not None

    async def start(self, presence: EditorPresence | None = None) -> None:
        """Start the bridge. Never raises: a failure is reported through tool hints."""
        self._presence = presence
        try:
            paths = await asyncio.to_thread(ensure_certs, self.certs)
            ctx = ssl.create_default_context(ssl.Purpose.CLIENT_AUTH)
            ctx.load_cert_chain(paths.cert, paths.key)
        except (CertificateError, OSError, ssl.SSLError) as exc:
            self.unavailable = (
                f"The Word bridge could not load its localhost certificate ({exc}). "
                "Ask the user to run `cb-live-office setup`."
            )
            log.error("word bridge disabled: %s", exc)
            return
        try:
            self._server = await serve(
                self._handle,
                self.host,
                self.port,
                ssl=ctx,
                process_request=self._process_request,
                max_size=MAX_MESSAGE,
                server_header=None,
            )
        except OSError as exc:
            self.unavailable = (
                f"The Word bridge could not listen on {self.host}:{self.port} ({exc.strerror or exc}). "
                f"Another program uses the port; free it or set {ENV_WORD_PORT}, then restart the daemon."
            )
            log.error("word bridge disabled: %s", exc)
            return
        if self.port == 0:  # tests: an ephemeral port
            self.port = self._server.sockets[0].getsockname()[1]
        self.unavailable = None
        log.info("word bridge on %s (bound to %s)", self.origin, self.host)

    async def close(self) -> None:
        if self._server is None:
            return
        self._server.close()  # closes pane connections; their handlers clean up
        await self._server.wait_closed()
        self._server = None

    def status(self) -> dict[str, Any]:
        out: dict[str, Any] = {"url": f"{self.origin}/taskpane.html", "listening": self.listening,
                               "panes": len(self._panes)}
        if self.unavailable:
            out["error"] = self.unavailable
        return out

    # --- HTTP ------------------------------------------------------------------

    def _token_ok(self, request: Request) -> bool:
        token = parse_qs(urlsplit(request.path).query).get("token", [""])[0]
        return bool(token) and secrets.compare_digest(token.encode(), self.token.encode())

    def _process_request(self, connection: ServerConnection, request: Request) -> Response | None:
        path = urlsplit(request.path).path
        if path == "/ws":
            if not self._token_ok(request):
                log.warning("refused websocket: missing or stale token")
                return self._response(HTTPStatus.FORBIDDEN, b"invalid token\n", "text/plain")
            origin = request.headers.get("Origin")
            if origin not in self.allowed_origins:
                log.warning("refused websocket: origin %r", origin)
                return self._response(HTTPStatus.FORBIDDEN, b"invalid origin\n", "text/plain")
            return None  # go on with the websocket handshake
        if path == "/check":
            # The pane's recovery probe: is my token still the current one?
            ok = self._token_ok(request)
            return self._response(HTTPStatus.NO_CONTENT if ok else HTTPStatus.FORBIDDEN, b"", "text/plain")
        return self._static(path)

    def _static(self, path: str) -> Response:
        if path in ("/", ""):
            path = "/taskpane.html"
        if path.startswith("/assets/icon-") and path.endswith(".png"):
            size = path.removeprefix("/assets/icon-").removesuffix(".png")
            if size.isdigit() and int(size) in _ICON_SIZES:
                return self._response(HTTPStatus.OK, solid_png(int(size)), _CONTENT_TYPES[".png"])
        name = path.lstrip("/")
        root = self.static_dir.resolve()
        file = (root / name).resolve()
        if root not in file.parents or not file.is_file() or file.suffix not in _CONTENT_TYPES:
            return self._response(HTTPStatus.NOT_FOUND, b"not found\n", "text/plain")
        body = file.read_bytes()
        if file.name == "taskpane.html":
            config = json.dumps(
                {"wssUrl": f"wss://localhost:{self.port}/ws", "checkUrl": f"{self.origin}/check",
                 "token": self.token}
            ).replace("</", "<\\/")
            body = body.replace(b"__CONFIG__", config.encode())
        return self._response(HTTPStatus.OK, body, _CONTENT_TYPES[file.suffix])

    @staticmethod
    def _response(status: HTTPStatus, body: bytes, ctype: str) -> Response:
        headers = Headers(
            [
                ("Content-Type", ctype),
                ("Content-Length", str(len(body))),
                ("Cache-Control", "no-store"),  # the token rotates per daemon start
                ("X-Content-Type-Options", "nosniff"),
                ("Connection", "close"),
            ]
        )
        return Response(status.value, status.phrase, headers, body)

    # --- panes ---------------------------------------------------------------

    def set_listener(self, listener: EditorEvents | None) -> None:
        self._listener = listener
        if listener is not None:
            for pane in self._panes.values():
                listener.document_opened(self, pane.document())

    async def _reject(self, conn: ServerConnection, reason: str, message: str) -> None:
        with contextlib.suppress(ConnectionClosed):
            await conn.send(json.dumps({"type": "rejected", "reason": reason, "message": message}))
            await conn.close(1008, reason)

    async def _handle(self, conn: ServerConnection) -> None:
        try:
            hello = json.loads(await asyncio.wait_for(conn.recv(), self.hello_timeout))
            if not isinstance(hello, dict) or hello.get("type") != "hello":
                raise ValueError("expected hello")
            key = hello.get("key")
            if not isinstance(key, str) or not key or len(key) > 200:
                raise ValueError("hello needs a key")
            info = hello.get("info") if isinstance(hello.get("info"), dict) else {}
        except (TimeoutError, ConnectionClosed, ValueError) as exc:
            log.warning("dropping pane connection: %s", exc)
            with contextlib.suppress(ConnectionClosed):
                await conn.close(1008, "expected hello")
            return
        if hello.get("protocol") != PROTOCOL_VERSION:
            await self._reject(conn, "protocol", f"daemon speaks pane protocol {PROTOCOL_VERSION}; reload the pane")
            return
        if info.get("supported") is not True:
            version = info.get("version") or "unknown version"
            self.unsupported = (
                f"Word {version} is too old for cb-live-office: the add-in needs {REQUIRED_API}. "
                "Ask the user to update Word (Microsoft 365, current channel)."
            )
            log.warning("refused Word %s without %s", version, REQUIRED_API)
            await self._reject(conn, "unsupported", self.unsupported)
            return
        try:
            title, tracking = _document_state(hello.get("document"))
        except ValueError as exc:
            log.warning("dropping pane connection: %s", exc)
            await conn.close(1008, "bad hello")
            return
        if key in self._panes:
            log.warning("refused pane: key already connected")
            await conn.close(1008, "key in use")
            return

        pane = _Pane(key, conn, title, tracking, info)
        self._panes[key] = pane
        self.unsupported = None
        presence_key = f"word:{key}"
        try:
            await conn.send(json.dumps({"type": "welcome"}))
            await conn.send(self._sessions_message())
            if self._presence is not None:
                self._presence.editor_connected(presence_key)
            if self._listener is not None:
                self._listener.document_opened(self, pane.document(), active=hello.get("active") is True)
            log.info("word pane connected: %r (Word %s)", title, info.get("version"))
            async for raw in conn:
                self._on_message(pane, raw)
        except ConnectionClosed:
            pass
        finally:
            del self._panes[key]
            for rid, fut in pane.pending.items():
                if not fut.done():
                    fut.set_exception(self._edit_disconnected() if rid == pane.edit_id else self._pane_closed())
            if self._presence is not None:
                self._presence.editor_disconnected(presence_key)
            if self._listener is not None:
                if self._panes:
                    self._listener.document_closed(self, key)
                else:
                    self._listener.editor_disconnected(self)
            log.info("word pane disconnected: %r", pane.title)

    def _on_message(self, pane: _Pane, raw: str | bytes) -> None:
        try:
            msg = json.loads(raw)
        except ValueError:
            log.warning("ignoring malformed pane message")
            return
        if not isinstance(msg, dict):
            return
        match msg.get("type"):
            case "response":
                if pane.edit_id == msg.get("id"):
                    pane.edit_id = None
                fut = pane.pending.pop(msg.get("id"), None)  # type: ignore[arg-type]
                if fut is not None and not fut.done():
                    fut.set_result(msg)
            case "event":
                self._on_event(pane, msg)

    def _on_event(self, pane: _Pane, msg: dict[str, Any]) -> None:
        match msg.get("event"):
            case "activated":
                if self._listener is not None:
                    self._listener.document_activated(self, pane.key)
            case "changed":
                try:
                    pane.title, pane.track_changes = _document_state(msg.get("document"))
                except ValueError:
                    return
                if self._listener is not None:
                    self._listener.document_opened(self, pane.document())

    # --- calls ---------------------------------------------------------------

    def _hint(self) -> str:
        return self.unavailable or self.unsupported or OPEN_PANE_HINT

    def _pane_closed(self) -> OfficeError:
        return OfficeError(
            ErrorCode.NO_EDITOR_CONNECTED,
            "the Word task pane for this document is closed",
            hint=OPEN_PANE_HINT,
        )

    def _edit_disconnected(self) -> OfficeError:
        return OfficeError(ErrorCode.EDIT_OUTCOME_UNKNOWN, "Word disconnected before confirming the edit",
                           hint=EDIT_HINT)

    async def _call(self, key: str, method: str, params: dict[str, Any] | None = None,
                    timeout: float | None = None) -> Any:
        pane = self._panes.get(key)
        if pane is None:
            raise self._pane_closed()
        rid = next(self._ids)
        edit = method in EDIT_METHODS
        timeout = self.call_timeout if timeout is None else timeout
        call = {"type": "call", "id": rid, "method": method, "params": params or {}}
        if edit:
            if pane.edit_id is not None:
                raise OfficeError(ErrorCode.EDIT_PENDING, "Word has not answered the previous edit; "
                                 "this edit was not sent", hint=EDIT_HINT)
            call["deadline_ms"] = int((time.time() + timeout) * 1000)
            pane.edit_id = rid  # Only the pane's response releases it, not timeout/cancellation.
        fut: asyncio.Future[dict[str, Any]] = asyncio.get_running_loop().create_future()
        pane.pending[rid] = fut
        try:
            await pane.conn.send(json.dumps(call))
            msg = await asyncio.wait_for(fut, timeout)
        except ConnectionClosed:
            if edit:
                raise self._edit_disconnected() from None
            raise self._pane_closed() from None
        except TimeoutError:
            if edit:
                raise OfficeError(ErrorCode.EDIT_OUTCOME_UNKNOWN, f"Word did not confirm {method}",
                                 hint=EDIT_HINT) from None
            raise OfficeError(
                ErrorCode.EDITOR_BUSY, f"Word did not answer {method} within {timeout:g}s", hint=BUSY_HINT
            ) from None
        finally:
            pane.pending.pop(rid, None)
        error = msg.get("error")
        if error:
            code = error.get("code") if isinstance(error, dict) else None
            message = error.get("message", "") if isinstance(error, dict) else str(error)
            if code == ErrorCode.EDIT_APPLIED_RESULT_UNAVAILABLE:
                raise OfficeError(ErrorCode.EDIT_APPLIED_RESULT_UNAVAILABLE,
                                 f"Word applied {method}, but its result is unavailable: {message}",
                                 hint="Do not repeat the edit. Re-read the affected text or comments.")
            if code == ErrorCode.EDIT_OUTCOME_UNKNOWN:
                raise OfficeError(ErrorCode.EDIT_OUTCOME_UNKNOWN, f"Word could not confirm {method}: {message}",
                                 hint="Word may have applied part of the edit. Re-read before deciding what to do.")
            if code in ErrorCode.__members__:
                raise OfficeError(ErrorCode(code), message)
            if code == "BAD_REQUEST":
                raise InvalidRequest(message)
            raise WordPaneError(f"Word pane: {code}: {message}")
        return msg.get("result")

    async def _refresh_pane(self, pane: _Pane) -> None:
        try:
            state = await self._call(pane.key, "doc_info", timeout=self.info_timeout)
            pane.title, pane.track_changes = _document_state(state)
        except (OfficeError, WordPaneError, InvalidRequest, ValueError) as exc:
            log.debug("doc_info for %r failed, keeping cached state: %s", pane.title, exc)

    # --- Backend protocol ----------------------------------------------------

    def capabilities(self) -> frozenset[Capability]:
        # Only what is built; the rest of the §7 matrix arrives with A7-B10.
        return WORD_CAPABILITIES_BUILT

    async def list_documents(self) -> list[EditorDocument]:
        if not self._panes:
            raise OfficeError(ErrorCode.NO_EDITOR_CONNECTED, "no Word task pane is connected", hint=self._hint())
        panes = list(self._panes.values())
        await asyncio.gather(*(self._refresh_pane(p) for p in panes))
        return [p.document() for p in panes if p.key in self._panes]

    async def get_paragraphs(self, doc: str, start: int = 0, end: int | None = None) -> list[Para]:
        return list((await self.read_paragraphs(doc, start, end)).items)

    async def read_paragraphs(
        self, doc: str, start: int = 0, end: int | None = None, *, formats: bool = False
    ) -> Paragraphs:
        if start < 0 or (end is not None and end < start):
            raise InvalidRequest(f"bad paragraph interval {start}..{end}")
        result = await self._call(doc, "get_paragraphs", {"start": start, "end": end} | ({"formats": True} if formats else {}))
        items = tuple(para_from_wire(p) for p in result["paragraphs"])
        return Paragraphs(items, int(result["count"]))

    async def get_track_changes(self, doc: str) -> bool:
        result = await self._call(doc, "get_track_changes")
        pane = self._panes.get(doc)
        if pane is not None:
            pane.track_changes = bool(result["track_changes"])
        return bool(result["track_changes"])

    async def get_selection(self, doc: str) -> Selection:
        return selection_outcome(await self._call(doc, "get_selection"))

    async def resolve_target(self, doc: str, target: ParagraphTarget | ParagraphRangeTarget) -> range:
        return target_outcome(target, await self._call(doc, "check_target", target_params(target)))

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
            outcome = await self._call(doc, "replace_selection", replace_selection_params(new, track, marker))
            result = replace_selection_outcome(doc, track, outcome)
        elif isinstance(target, TextTarget):
            outcome = await self._call(doc, "replace_text", replace_params(target, new, track, marker))
            result = replace_outcome(doc, target, track, outcome)
        else:
            raise OfficeError(
                ErrorCode.UNSUPPORTED,
                f"the Word backend cannot replace a {target.to_dict()['type']} target",
            )
        pane = self._panes.get(doc)
        if pane is not None:
            pane.track_changes = result.tracked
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
        result = insert_outcome(doc, anchor, track, await self._call(doc, "insert_paragraphs", params))
        pane = self._panes.get(doc)
        if pane is not None:
            pane.track_changes = result.tracked
        return result

    async def delete_range(
        self,
        doc: str,
        target: ParagraphTarget | ParagraphRangeTarget,
        *,
        track: bool = True,
        marker: EditMarker | None = None,
    ) -> EditResult:
        params = paragraph_edit_params(target, track, marker)
        result = delete_outcome(doc, target, track, await self._call(doc, "delete_paragraphs", params))
        pane = self._panes.get(doc)
        if pane is not None:
            pane.track_changes = result.tracked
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
        result = style_outcome(doc, target, style, track, await self._call(doc, "set_style", params))
        pane = self._panes.get(doc)
        if pane is not None:
            pane.track_changes = result.tracked
        return result

    # --- session overview (B11) ------------------------------------------------

    def show_sessions(self, sessions: list[dict[str, Any]]) -> None:
        """Push the daemon's session overview to every pane (pane DOM only).

        One-way messages, no answer awaited: a hung pane never delays the
        daemon. Each carries a sequence number, so a late send cannot
        replace a newer overview.
        """
        self._sessions = list(sessions)
        self._sessions_seq += 1
        message = self._sessions_message()
        for pane in list(self._panes.values()):
            task = asyncio.get_running_loop().create_task(self._send_quietly(pane.conn, message))
            self._sends.add(task)
            task.add_done_callback(self._sends.discard)

    def _sessions_message(self) -> str:
        return json.dumps({"type": "sessions", "seq": self._sessions_seq, "sessions": self._sessions})

    @staticmethod
    async def _send_quietly(conn: ServerConnection, message: str) -> None:
        with contextlib.suppress(ConnectionClosed):
            await conn.send(message)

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
        result = set_link_outcome(doc, target, expect_url, track, await self._call(doc, "set_link", params))
        pane = self._panes.get(doc)
        if pane is not None:
            pane.track_changes = result.tracked
        return result

    async def show_cursor(self, doc: str, cursor: CursorState | None) -> None:
        # Task pane DOM only; the pane calls no Word API for it (S3, B10).
        if cursor is None:
            await self._call(doc, "cursor_clear", timeout=self.info_timeout)
        else:
            await self._call(doc, "cursor_show", cursor.to_wire(), timeout=self.info_timeout)

    async def list_comments(self, doc: str) -> list[Comment]:
        return comments_outcome(await self._call(doc, "list_comments"))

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
        return add_comment_outcome(target, await self._call(doc, "add_comment", params))

    async def resolve_comment(
        self, doc: str, comment_id: str, resolved: bool = True, *, label: str | None = None
    ) -> Comment:
        require(self.capabilities(), Capability.COMMENT_RESOLVE, self.editor)
        params = resolve_comment_params(comment_id, resolved, label)
        return resolve_comment_outcome(await self._call(doc, "resolve_comment", params))
