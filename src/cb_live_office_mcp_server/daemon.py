"""The shared per-user daemon (spec §4.1).

Shims connect over the user-only socket (named pipe on Windows) from `ipc`, say `hello` once with
their session UUID and name, then discover and call tools. A session lives
exactly as long as its shim connection.

Single instance: the daemon holds an exclusive lock (`flock`; `msvcrt.locking` on Windows) on `daemon.lock` for
its whole life. When two shims start at once they may both spawn a daemon;
the one that loses the lock exits immediately and both shims connect to the
winner. Holding the lock also makes it safe to remove a stale socket file.

Lifetime (A3): the daemon stays up while anything *holds* it: a shim
connection that has sent `attach` or `hello`, or a connected editor (reported
by its backend through `editor_connected`/`editor_disconnected`). Control
clients (`daemon status`, `daemon stop`) only use `ping`, `status`,
`sessions` and `stop`, so polling the status never keeps the daemon alive.
Backends that run a service (the Word bridge) are started with the daemon
and get it as their `EditorPresence`, so each task pane holds the daemon.
When nothing holds it for `idle_timeout` seconds (default ten minutes,
`CB_LIVE_OFFICE_IDLE_TIMEOUT`, 0 = never) it exits, removing its socket and
releasing the lock, so the next shim starts a fresh one.
"""

from __future__ import annotations

import asyncio
import contextlib
import json
import logging
import os
import signal
import time
import uuid
from collections.abc import Sequence
from dataclasses import dataclass, field
from typing import IO, Any

from . import __version__, protocol
from .backend import Backend
from .cursor import CursorBoard
from .errors import InvalidRequest, OfficeError
from .ipc import IS_WINDOWS, IpcServer, RuntimePaths, ensure_runtime_dir, peer_is_same_user, start_server, try_lock
from .model import AgentSettings
from .registry import DocumentRegistry
from .tools import ToolSet

log = logging.getLogger(__name__)

DEFAULT_SESSION_NAME = "Agent"
STREAM_LIMIT = 16 * 1024 * 1024  # one JSON line; a whole document read must fit
DEFAULT_IDLE_TIMEOUT = 600.0
ENV_IDLE_TIMEOUT = "CB_LIVE_OFFICE_IDLE_TIMEOUT"


@dataclass
class LastAction:
    """Status metadata of a session's last tool call (B11): never document text."""

    tool: str
    document: str | None  # daemon document id (w1, lo1, ...), never a title or text
    at: float
    result: str  # "ok" or an error code such as CONFLICT_CHANGED

    @property
    def outcome(self) -> str:
        """"success", "conflict" (CONFLICT_*) or "error"."""
        if self.result == "ok":
            return "success"
        return "conflict" if self.result.startswith("CONFLICT_") else "error"

    def to_dict(self) -> dict[str, Any]:
        return {"tool": self.tool, "document": self.document, "at": self.at,
                "result": self.result, "outcome": self.outcome}


@dataclass
class Session:
    """Status metadata only; never document content (spec §4.1)."""

    id: str
    name: str
    connected_at: float
    settings: AgentSettings = field(default_factory=AgentSettings)
    last_action: LastAction | None = None

    def to_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {
            "id": self.id,
            "name": self.name,
            "connected_at": self.connected_at,
            **self.settings.to_dict(),
        }
        if self.last_action is not None:
            out["last_action"] = self.last_action.to_dict()
        return out


@dataclass(eq=False)  # identity-hashed: kept in a set
class _Connection:
    writer: asyncio.StreamWriter
    session: Session | None = None
    holds: bool = False  # set by attach/hello; control-only clients never hold
    write_lock: asyncio.Lock = field(default_factory=asyncio.Lock)
    tasks: set[asyncio.Task[None]] = field(default_factory=set)

    async def send(self, message: dict[str, Any]) -> None:
        async with self.write_lock:
            self.writer.write(protocol.encode(message))
            await self.writer.drain()


def session_name(name: object) -> str:
    """Human-facing name; need not be unique, the UUID is authoritative."""
    return name.strip() if isinstance(name, str) and name.strip() else DEFAULT_SESSION_NAME


def idle_timeout_from_env() -> float:
    raw = os.environ.get(ENV_IDLE_TIMEOUT)
    if not raw:
        return DEFAULT_IDLE_TIMEOUT
    try:
        value = float(raw)
    except ValueError:
        log.warning("ignoring invalid %s=%r", ENV_IDLE_TIMEOUT, raw)
        return DEFAULT_IDLE_TIMEOUT
    return max(value, 0.0)


class Daemon:
    def __init__(
        self,
        paths: RuntimePaths,
        backends: Sequence[Backend] = (),
        *,
        idle_timeout: float = DEFAULT_IDLE_TIMEOUT,
    ) -> None:
        self.paths = paths
        self.registry = DocumentRegistry(backends)
        self.cursors = CursorBoard()
        self.tools = ToolSet(self.registry, cursors=self.cursors)
        self.sessions: dict[str, Session] = {}
        self.idle_timeout = idle_timeout  # seconds; 0 = never exit when idle
        self.started_at = time.time()
        self.idle_since: float | None = None  # wall clock, None while held
        self.exit_reason: str | None = None  # "idle", "stop" or "signal"
        self._editors: set[str] = set()
        self._connections: set[_Connection] = set()
        self._server: IpcServer | None = None
        self._stopped = asyncio.Event()
        self._idle_handle: asyncio.TimerHandle | None = None

    # --- session overview (B11) --------------------------------------------

    def session_overview(self) -> list[dict[str, Any]]:
        """Connected sessions and their last action; status metadata only."""
        return [s.to_dict() for s in self.sessions.values()]

    def _sessions_changed(self) -> None:
        """Push the overview to backends that show it (the Word pane)."""
        overview = self.session_overview()
        for backend in self.registry.backends:
            show = getattr(backend, "show_sessions", None)
            if show is not None:
                try:
                    show(overview)
                except Exception:  # never fail a tool call or a disconnect for it
                    log.exception("publishing the session overview failed")

    # --- lifecycle ---------------------------------------------------------

    async def start(self) -> None:
        self._server = await start_server(self.paths, self._handle, limit=STREAM_LIMIT)
        self.started_at = time.time()
        for backend in self.registry.backends:
            start = getattr(backend, "start", None)
            if start is not None:
                await start(self)
        self._sessions_changed()
        log.info(
            "daemon %s listening on %s (pid %d, idle timeout %s)",
            __version__, self.paths.address, os.getpid(),
            f"{self.idle_timeout:g}s" if self.idle_timeout else "off",
        )
        self._update_idle()

    async def serve_forever(self) -> None:
        await self.start()
        await self._stopped.wait()
        await self.close()

    def stop(self, reason: str = "stop") -> None:
        if self.exit_reason is None:
            self.exit_reason = reason
        self._stopped.set()

    @property
    def stopped(self) -> bool:
        return self._stopped.is_set()

    async def close(self) -> None:
        self._cancel_idle()
        await self.cursors.close()
        for backend in self.registry.backends:
            close = getattr(backend, "close", None)
            if close is not None:
                await close()
        if self._server is not None:
            self._server.close()
            for conn in list(self._connections):
                conn.writer.close()
            await self._server.wait_closed()  # also removes the Unix socket file
            self._server = None

    # --- idle timer --------------------------------------------------------

    def editor_connected(self, key: str) -> None:
        """A backend reports a live editor connection (Word pane, Writer helper)."""
        self._editors.add(key)
        self._update_idle()

    def editor_disconnected(self, key: str) -> None:
        self._editors.discard(key)
        self._update_idle()

    @property
    def holders(self) -> int:
        """Shim connections plus editor connections that keep the daemon alive."""
        return sum(1 for c in self._connections if c.holds) + len(self._editors)

    def _update_idle(self) -> None:
        if self._server is None or self.stopped:
            return
        if self.holders:
            self._cancel_idle()
            self.idle_since = None
        elif self.idle_since is None:
            self.idle_since = time.time()
            if self.idle_timeout > 0:
                loop = asyncio.get_running_loop()
                self._idle_handle = loop.call_later(self.idle_timeout, self._idle_expired)

    def _cancel_idle(self) -> None:
        if self._idle_handle is not None:
            self._idle_handle.cancel()
            self._idle_handle = None

    def _idle_expired(self) -> None:
        self._idle_handle = None
        if self.holders:  # defensive; holding always cancels the timer
            return
        log.info("idle for %gs with no shim or editor connected; exiting", self.idle_timeout)
        self.stop("idle")

    def status(self) -> dict[str, Any]:
        """Lifetime and session overview for `daemon status`; no document content."""
        backends = {
            str(b.editor): b.status() for b in self.registry.backends if hasattr(b, "status")
        }
        return {
            "pid": os.getpid(),
            "version": __version__,
            "protocol": protocol.PROTOCOL_VERSION,
            "socket": self.paths.address,
            "started_at": self.started_at,
            "idle_timeout": self.idle_timeout,
            "idle_since": self.idle_since,
            "shims": sum(1 for c in self._connections if c.holds),
            "editors": len(self._editors),
            "sessions": self.session_overview(),
            "documents": [d.to_dict() for d in self.registry.documents()],
            "backends": backends,
        }

    # --- connections -------------------------------------------------------

    async def _handle(self, reader: asyncio.StreamReader, writer: asyncio.StreamWriter) -> None:
        if not peer_is_same_user(writer):
            log.warning("rejected connection from another user")
            writer.close()
            return
        conn = _Connection(writer)
        self._connections.add(conn)  # holds nothing until attach/hello
        try:
            while line := await reader.readline():
                task = asyncio.create_task(self._dispatch(conn, line))
                conn.tasks.add(task)
                task.add_done_callback(conn.tasks.discard)
        except (ConnectionError, asyncio.LimitOverrunError, ValueError) as exc:
            log.warning("dropping connection: %s", exc)
        finally:
            self._connections.discard(conn)
            for task in list(conn.tasks):
                task.cancel()
            if conn.session is not None:
                self.sessions.pop(conn.session.id, None)
                log.info("session %s (%s) disconnected", conn.session.id, conn.session.name)
                self._sessions_changed()
            self._update_idle()
            writer.close()
            with contextlib.suppress(ConnectionError):
                await writer.wait_closed()

    async def _dispatch(self, conn: _Connection, line: bytes) -> None:
        request_id: Any = None
        method_name: str | None = None
        try:
            try:
                request = json.loads(line)
                request_id = request["id"]
                method = request["method"]
                params = request.get("params") or {}
                if not isinstance(params, dict) or not isinstance(method, str):
                    raise TypeError
            except (ValueError, KeyError, TypeError):
                raise InvalidRequest("malformed request") from None
            method_name = method
            result = await self._call(conn, method, params)
            response = protocol.ok(request_id, result)
        except (OfficeError, InvalidRequest) as exc:
            response = protocol.fail(request_id, exc)
        except Exception as exc:  # a bug, but never kill the connection for it
            log.exception("internal error")
            response = protocol.fail(request_id, InvalidRequest(f"internal error: {exc}"))
            response["error"]["code"] = "INTERNAL_ERROR"
        with contextlib.suppress(ConnectionError):
            await conn.send(response)
        if method_name == "stop" and response.get("ok"):
            log.info("stop requested")
            self.stop("stop")

    async def _call(self, conn: _Connection, method: str, params: dict[str, Any]) -> Any:
        match method:
            case "hello":
                return self._hello(conn, params)
            case "ping":
                return {"pid": os.getpid(), "version": __version__}
            case "status":
                return self.status()
            case "stop":
                return {"pid": os.getpid(), "stopping": True}
            case "attach":
                self._attach(conn)
                return {"pid": os.getpid(), "version": __version__}
            case "sessions":
                return self.session_overview()
            case "list_tools":
                self._require_session(conn)
                return self.tools.describe()
            case "call_tool":
                return await self._call_tool(self._require_session(conn), params)
            case _:
                raise InvalidRequest(f"unknown method {method!r}")

    def _hello(self, conn: _Connection, params: dict[str, Any]) -> dict[str, Any]:
        if conn.session is not None:
            raise InvalidRequest("hello was already sent on this connection")
        raw = params.get("session")
        try:
            sid = str(uuid.UUID(raw)) if isinstance(raw, str) else ""
        except ValueError:
            sid = ""
        if not sid:
            raise InvalidRequest("hello needs a session UUID")
        if sid in self.sessions:
            raise InvalidRequest(f"session {sid} is already connected")
        settings = AgentSettings.from_dict(params)  # InvalidRequest on a bad label or mode
        session = Session(sid, session_name(params.get("name")), time.time(), settings)
        self.sessions[sid] = session
        conn.session = session
        self._attach(conn)
        log.info("session %s (%s) connected", sid, session.name)
        self._sessions_changed()
        return {
            "session": session.to_dict(),
            "daemon": {"pid": os.getpid(), "version": __version__},
            "protocol": protocol.PROTOCOL_VERSION,
        }

    def _attach(self, conn: _Connection) -> None:
        """Mark a shim connection as keeping the daemon alive."""
        if not conn.holds:
            conn.holds = True
            self._update_idle()

    @staticmethod
    def _require_session(conn: _Connection) -> Session:
        if conn.session is None:
            raise InvalidRequest("send hello first")
        return conn.session

    async def _call_tool(self, session: Session, params: dict[str, Any]) -> Any:
        name = params.get("name")
        arguments = params.get("arguments") or {}
        if not isinstance(name, str) or not isinstance(arguments, dict):
            raise InvalidRequest("call_tool needs 'name' and object 'arguments'")
        try:
            result = await self.tools.call(name, arguments, session.settings)
        except OfficeError as exc:
            self._record(session, name, self._document_id(name, arguments), str(exc.code))
            raise
        except InvalidRequest:
            self._record(session, name, self._document_id(name, arguments), protocol.INVALID_REQUEST)
            raise
        document = result.get("document") if isinstance(result, dict) else None
        if not isinstance(document, str):  # e.g. read's Markdown answer
            document = self._document_id(name, arguments)
        self._record(session, name, document, "ok")
        return result

    def _document_id(self, tool: str, arguments: dict[str, Any]) -> str | None:
        """The daemon id a call meant, if it names an open document.

        Only ids reach the registry: an unknown `document` argument (a title
        or anything else the agent sent) is recorded as None.
        """
        if not self.tools.takes_document(tool):
            return None
        wanted = arguments.get("document")
        try:
            return self.registry.resolve(wanted if isinstance(wanted, str) else None).id
        except (OfficeError, InvalidRequest):
            return None

    def _record(self, session: Session, tool: str, document: str | None, result: str) -> None:
        if session.id not in self.sessions:  # disconnected while the call ran
            return
        session.last_action = LastAction(tool, document, time.time(), result)
        self._sessions_changed()


# --- process entry point -----------------------------------------------------


def _acquire_lock(paths: RuntimePaths, grace: float = 0.5) -> IO[str] | None:
    """Exclusive lock for this daemon's lifetime, or None if one already runs.

    Retries for `grace` seconds, because `daemon status|stop` probe the lock
    by taking it for an instant (`control.lock_holder`); a running daemon
    holds it for good, so a loser still gives up quickly.
    """
    fd = os.open(paths.lock, os.O_RDWR | os.O_CREAT, 0o600)
    handle = os.fdopen(fd, "r+")
    deadline = time.monotonic() + grace
    while True:
        if try_lock(handle):
            break
        if time.monotonic() >= deadline:
            handle.close()
            return None
        time.sleep(0.02)
    handle.truncate(0)
    handle.write(f"{os.getpid()}\n")
    handle.flush()
    return handle


def default_backends(paths: RuntimePaths) -> list[Backend]:
    """Editor backends for this daemon.

    Word: the HTTPS + WSS bridge on 127.0.0.1, port `CB_LIVE_OFFICE_WORD_PORT`
    (default 47830); `CB_LIVE_OFFICE_WORD=0` leaves it out.
    Writer: the connection to the LibreOffice helper's `lo-helper.sock` in the
    runtime dir; `CB_LIVE_OFFICE_WRITER=0` leaves it out.
    `CB_LIVE_OFFICE_FAKE=1` adds the in-memory editor with a sample document,
    for development and end-to-end tests without an office suite.
    """
    backends: list[Backend] = []
    if os.environ.get("CB_LIVE_OFFICE_WORD", "1") != "0":
        from . import word
        from .certs import default_cert_paths

        try:
            port = int(os.environ.get(word.ENV_WORD_PORT) or word.DEFAULT_PORT)
        except ValueError:
            log.warning("ignoring invalid %s", word.ENV_WORD_PORT)
            port = word.DEFAULT_PORT
        backends.append(word.WordBackend(default_cert_paths(), port=port))
    if IS_WINDOWS and os.environ.get("CB_LIVE_OFFICE_WRITER", "1") != "0":
        log.info("LibreOffice Writer on Windows is not supported yet (C3)")
    elif os.environ.get("CB_LIVE_OFFICE_WRITER", "1") != "0":
        from . import writer

        backends.append(writer.WriterBackend(writer.helper_socket(paths)))
    if os.environ.get("CB_LIVE_OFFICE_FAKE") == "1":
        from .fake import FakeBackend

        fake = FakeBackend()
        fake.add_document(
            "fake1",
            "Sample",
            [("Sample", "Heading 1"), "First paragraph.", "Second paragraph."],
            track_changes=True,
        )
        backends.append(fake)
    return backends


def _install_signal_handlers(loop: asyncio.AbstractEventLoop, daemon: Daemon) -> None:
    if not IS_WINDOWS:
        for sig in (signal.SIGTERM, signal.SIGINT):
            loop.add_signal_handler(sig, daemon.stop, "signal")
        return
    # No add_signal_handler on Windows: Ctrl+C/Ctrl+Break arrive on the main
    # thread; hand them to the loop. A detached daemon has no console, so
    # `daemon stop` uses the `stop` request (or TerminateProcess) instead.
    for sig in (signal.SIGINT, getattr(signal, "SIGBREAK", None)):
        if sig is not None:
            signal.signal(sig, lambda *_: loop.call_soon_threadsafe(daemon.stop, "signal"))


def run(
    paths: RuntimePaths,
    backends: Sequence[Backend] | None = None,
    *,
    idle_timeout: float | None = None,
) -> int:
    """Run the daemon in the foreground until stopped, signalled or idle.

    Returns 0 at once if one already runs. `idle_timeout` None reads
    `CB_LIVE_OFFICE_IDLE_TIMEOUT` (default ten minutes); 0 disables it.
    """
    ensure_runtime_dir(paths)
    lock = _acquire_lock(paths)
    if lock is None:
        log.info("another daemon already holds %s", paths.lock)
        return 0
    try:
        daemon = Daemon(
            paths,
            default_backends(paths) if backends is None else backends,
            idle_timeout=idle_timeout_from_env() if idle_timeout is None else max(idle_timeout, 0.0),
        )

        async def main() -> None:
            loop = asyncio.get_running_loop()
            _install_signal_handlers(loop, daemon)
            await daemon.serve_forever()

        asyncio.run(main())
        log.info("daemon exited (%s)", daemon.exit_reason)
        return 0
    finally:
        lock.close()
