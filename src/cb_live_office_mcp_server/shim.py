"""`cb-live-office serve`: the stdio MCP server an agent launches (spec §4.1).

It holds no document state. It connects to the shared daemon (starting one
if none runs), registers one session with a random UUID and the MCP client's
`clientInfo.name`, and forwards tool discovery and calls. If the daemon goes
away, the next request reconnects (restarting it) under the same UUID.
"""

from __future__ import annotations

import asyncio
import contextlib
import itertools
import json
import logging
import os
import subprocess
import sys
import threading
import uuid
from typing import Any

import mcp_types as types
from mcp.server.lowlevel.server import Server

from . import __version__, protocol
from .daemon import STREAM_LIMIT, session_name
from .model import AgentSettings
from .errors import InvalidRequest, OfficeError
from .ipc import IS_WINDOWS, ForeignPeer, RuntimePaths, ensure_runtime_dir, open_connection

log = logging.getLogger(__name__)

DAEMON_UNAVAILABLE = "DAEMON_UNAVAILABLE"


class DaemonUnavailable(Exception):
    """The daemon could not be reached or started, or the connection dropped."""


def spawn_daemon(paths: RuntimePaths) -> subprocess.Popen[bytes]:
    """Start a detached daemon. If another one wins the lock, this one just exits."""
    ensure_runtime_dir(paths)
    fd = os.open(paths.log, os.O_WRONLY | os.O_APPEND | os.O_CREAT, 0o600)
    args = [sys.executable, "-m", "cb_live_office_mcp_server", "daemon", "run",
            "--runtime-dir", str(paths.dir)]
    with os.fdopen(fd, "ab") as logfile:
        common: dict[str, Any] = dict(stdin=subprocess.DEVNULL, stdout=logfile, stderr=logfile, close_fds=True)
        if not IS_WINDOWS:
            # Survives the shim and the agent's process group.
            proc = subprocess.Popen(args, start_new_session=True, **common)
        else:
            # No console, own process group; leave the client's job object if
            # it allows that, so closing the agent does not kill the daemon.
            flags = subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP
            try:
                proc = subprocess.Popen(args, creationflags=flags | subprocess.CREATE_BREAKAWAY_FROM_JOB, **common)
            except PermissionError:
                proc = subprocess.Popen(args, creationflags=flags, **common)
    threading.Thread(target=proc.wait, daemon=True).start()  # reap, no zombie
    return proc


class DaemonClient:
    def __init__(
        self,
        paths: RuntimePaths,
        *,
        spawn: bool = True,
        start_timeout: float = 10.0,
        session_id: str | None = None,
        settings: AgentSettings | None = None,
    ) -> None:
        self.paths = paths
        self.settings = settings or AgentSettings()
        self.spawn = spawn
        self.start_timeout = start_timeout
        self.session_id = session_id or str(uuid.uuid4())
        self.name: str | None = None  # set once from clientInfo
        self.session: dict[str, Any] | None = None  # daemon's view, from hello
        self._writer: asyncio.StreamWriter | None = None
        self._read_task: asyncio.Task[None] | None = None
        self._pending: dict[int, asyncio.Future[dict[str, Any]]] = {}
        self._ids = itertools.count(1)
        self._lock = asyncio.Lock()
        self._said_hello = False

    @property
    def connected(self) -> bool:
        return self._writer is not None

    async def connect(self) -> None:
        """Connect (starting the daemon if needed); say hello once identified."""
        async with self._lock:
            if self._writer is None:
                reader, self._writer = await self._open()
                self._said_hello = False
                self._read_task = asyncio.create_task(self._read_loop(reader, self._writer))
                # Keep the daemon alive from now on, even before the MCP
                # client's name is known and hello can be sent (A3).
                protocol.result_of(await self._send("attach", {}))
            if self.name is not None and not self._said_hello:
                reply = await self._send(
                    "hello", {"session": self.session_id, "name": self.name, **self.settings.to_dict()}
                )
                self.session = protocol.result_of(reply)["session"]
                self._said_hello = True

    async def identify(self, client_name: str | None) -> None:
        """Register the session under the MCP client's name (first call wins)."""
        if self.name is None:
            self.name = session_name(client_name)
        await self.connect()

    async def request(self, method: str, params: dict[str, Any] | None = None) -> Any:
        await self.connect()
        return protocol.result_of(await self._send(method, params or {}))

    async def close(self) -> None:
        writer, self._writer = self._writer, None
        if writer is not None:
            writer.close()
            with contextlib.suppress(ConnectionError):
                await writer.wait_closed()
        if self._read_task is not None:
            with contextlib.suppress(asyncio.CancelledError):
                await self._read_task

    # --- internals ---------------------------------------------------------

    async def _try_open(self) -> tuple[asyncio.StreamReader, asyncio.StreamWriter] | None:
        try:
            return await open_connection(self.paths.address, limit=STREAM_LIMIT)
        except (FileNotFoundError, ConnectionRefusedError):
            return None
        except ForeignPeer as exc:
            raise DaemonUnavailable(f"refusing the daemon address: {exc}") from exc

    async def _open(self) -> tuple[asyncio.StreamReader, asyncio.StreamWriter]:
        if conn := await self._try_open():
            return conn
        if not self.spawn:
            raise DaemonUnavailable(f"no daemon is listening on {self.paths.address}")
        try:
            spawn_daemon(self.paths)
        except OSError as exc:
            raise DaemonUnavailable(f"could not start the daemon: {exc}") from exc
        loop = asyncio.get_running_loop()
        deadline = loop.time() + self.start_timeout
        while loop.time() < deadline:
            await asyncio.sleep(0.05)
            if conn := await self._try_open():
                return conn
        raise DaemonUnavailable(
            f"the daemon did not start within {self.start_timeout:g}s; see {self.paths.log}"
        )

    async def _send(self, method: str, params: dict[str, Any]) -> dict[str, Any]:
        writer = self._writer
        if writer is None:
            raise DaemonUnavailable("not connected to the daemon")
        request_id = next(self._ids)
        future: asyncio.Future[dict[str, Any]] = asyncio.get_running_loop().create_future()
        self._pending[request_id] = future
        try:
            writer.write(protocol.encode({"id": request_id, "method": method, "params": params}))
            await writer.drain()
            return await future
        except ConnectionError as exc:
            raise DaemonUnavailable(f"lost the daemon connection: {exc}") from exc
        finally:
            self._pending.pop(request_id, None)

    async def _read_loop(self, reader: asyncio.StreamReader, writer: asyncio.StreamWriter) -> None:
        try:
            while line := await reader.readline():
                try:
                    message = json.loads(line)
                    future = self._pending.get(message["id"])
                except (ValueError, KeyError, TypeError):
                    log.warning("ignoring malformed daemon message")
                    continue
                if future is not None and not future.done():
                    future.set_result(message)
        except (ConnectionError, ValueError) as exc:
            log.warning("daemon connection failed: %s", exc)
        finally:
            if self._writer is writer:
                self._writer = None  # next request reconnects
            writer.close()
            for future in self._pending.values():
                if not future.done():
                    future.set_exception(DaemonUnavailable("the daemon connection closed"))


# --- MCP side ----------------------------------------------------------------


def client_name(ctx: Any) -> str | None:
    """`clientInfo.name` from the MCP handshake, or from the per-request
    envelope (`_meta`) on 2026-07-28+ connections."""
    try:
        name = ctx.session.client_params.client_info.name
    except AttributeError:
        name = None
    if name is None:
        meta = getattr(ctx, "meta", None)
        info = meta.get(types.CLIENT_INFO_META_KEY) if isinstance(meta, dict) else None
        name = info.get("name") if isinstance(info, dict) else None
    return name if isinstance(name, str) else None


def _error_result(error: dict[str, Any]) -> types.CallToolResult:
    return types.CallToolResult(
        content=[types.TextContent(type="text", text=json.dumps(error, ensure_ascii=False))],
        is_error=True,
    )


def build_server(client: DaemonClient) -> Server[Any]:
    async def on_list_tools(ctx: Any, params: Any) -> types.ListToolsResult:
        await client.identify(client_name(ctx))
        tools = await client.request("list_tools")
        return types.ListToolsResult(
            tools=[
                types.Tool(name=t["name"], description=t.get("description"), input_schema=t["inputSchema"])
                for t in tools
            ]
        )

    async def on_call_tool(ctx: Any, params: types.CallToolRequestParams) -> types.CallToolResult:
        try:
            await client.identify(client_name(ctx))
            result = await client.request(
                "call_tool", {"name": params.name, "arguments": params.arguments or {}}
            )
        except OfficeError as exc:
            return _error_result(exc.to_dict())
        except InvalidRequest as exc:
            return _error_result({"code": protocol.INVALID_REQUEST, "message": str(exc)})
        except DaemonUnavailable as exc:
            return _error_result(
                {
                    "code": DAEMON_UNAVAILABLE,
                    "message": str(exc),
                    "hint": "Retry; the shim restarts the daemon on the next call.",
                }
            )
        # A tool that returns a string (the Markdown-ish `read`) is text for the model as is.
        text = result if isinstance(result, str) else json.dumps(result, ensure_ascii=False)
        return types.CallToolResult(content=[types.TextContent(type="text", text=text)])

    return Server(
        "cb-live-office",
        version=__version__,
        instructions="Live editing of the documents open in Word or LibreOffice Writer. "
        "Call list_documents first.",
        on_list_tools=on_list_tools,
        on_call_tool=on_call_tool,
    )


async def serve_stdio(paths: RuntimePaths, settings: AgentSettings | None = None) -> None:
    from mcp.server.stdio import stdio_server

    client = DaemonClient(paths, settings=settings)
    try:
        await client.connect()  # start the daemon now, not on the first tool call
    except (DaemonUnavailable, OSError) as exc:
        print(f"cb-live-office: {exc} (will retry on the first call)", file=sys.stderr)
    server = build_server(client)
    try:
        async with stdio_server() as (read_stream, write_stream):
            await server.run(read_stream, write_stream, server.create_initialization_options())
    finally:
        await client.close()
