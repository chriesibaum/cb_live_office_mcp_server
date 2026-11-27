"""HTTPS + WSS bridge on 127.0.0.1 for the Word task pane.

One port serves both the task pane's static files (HTTPS) and the websocket
(WSS). Two websocket roles exist:

* ``pane``    – the task pane inside Word; executes commands.
* ``control`` – a local CLI/test client; sends ``call`` messages that the
  server relays to the most recently connected pane.

Every websocket must present the per-start pairing token (spec D12). Pane
connections must additionally come from our own origin.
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
import zlib
from dataclasses import dataclass, field
from http import HTTPStatus
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, urlsplit

from websockets.asyncio.server import Server, ServerConnection, serve
from websockets.datastructures import Headers
from websockets.exceptions import ConnectionClosed
from websockets.http11 import Request, Response

log = logging.getLogger("s1spike")

STATIC_DIR = Path(__file__).parent / "static"
HOST = "127.0.0.1"
DEFAULT_PORT = 47821
CALL_TIMEOUT = 30.0

CONTENT_TYPES = {
    ".html": "text/html; charset=utf-8",
    ".js": "text/javascript; charset=utf-8",
    ".css": "text/css; charset=utf-8",
    ".png": "image/png",
}


class BridgeError(Exception):
    def __init__(self, code: str, message: str):
        super().__init__(f"{code}: {message}")
        self.code = code
        self.message = message

    def as_dict(self) -> dict[str, str]:
        return {"code": self.code, "message": self.message}


def solid_png(size: int, rgb: tuple[int, int, int] = (0xB0, 0x1E, 0x2D)) -> bytes:
    """Tiny dependency-free PNG for the manifest icons."""
    row = b"\x00" + bytes(rgb) * size
    raw = row * size

    def chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data))

    ihdr = struct.pack(">IIBBBBB", size, size, 8, 2, 0, 0, 0)
    return b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", ihdr) + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b"")


@dataclass
class Pane:
    conn: ServerConnection
    info: dict[str, Any]
    pending: dict[int, asyncio.Future] = field(default_factory=dict)


class BridgeServer:
    def __init__(
        self,
        *,
        certfile: Path,
        keyfile: Path,
        port: int = DEFAULT_PORT,
        token: str | None = None,
        host: str = HOST,
        static_dir: Path = STATIC_DIR,
        call_timeout: float = CALL_TIMEOUT,
    ):
        self.host = host
        self.port = port
        self.token = token or secrets.token_urlsafe(32)
        self.static_dir = static_dir
        self.call_timeout = call_timeout
        self._ssl = ssl.create_default_context(ssl.Purpose.CLIENT_AUTH)
        self._ssl.load_cert_chain(certfile, keyfile)
        self._server: Server | None = None
        self._panes: list[Pane] = []
        self._ids = itertools.count(1)
        self.pane_connected = asyncio.Event()

    # ---- lifecycle -------------------------------------------------------
    @property
    def origin(self) -> str:
        return f"https://localhost:{self.port}"

    @property
    def wss_url(self) -> str:
        return f"wss://localhost:{self.port}/ws"

    async def start(self) -> None:
        self._server = await serve(
            self._handle,
            self.host,
            self.port,
            ssl=self._ssl,
            process_request=self._process_request,
            max_size=8 * 1024 * 1024,
        )
        if self.port == 0:  # tests: pick a free port
            self.port = self._server.sockets[0].getsockname()[1]
        log.info("listening on %s (bound to %s)", self.origin, self.host)

    async def close(self) -> None:
        if self._server:
            self._server.close()
            await self._server.wait_closed()

    def bound_addresses(self) -> list[tuple]:
        return [s.getsockname() for s in self._server.sockets] if self._server else []

    # ---- HTTP ------------------------------------------------------------
    def _process_request(self, connection: ServerConnection, request: Request) -> Response | None:
        url = urlsplit(request.path)
        if url.path == "/ws":
            q = parse_qs(url.query)
            token = q.get("token", [""])[0]
            role = q.get("role", [""])[0]
            if not secrets.compare_digest(token, self.token):
                log.warning("rejected websocket: bad or missing token")
                return connection.respond(HTTPStatus.FORBIDDEN, "invalid token\n")
            origin = request.headers.get("Origin")
            if role == "pane":
                if origin != self.origin:
                    log.warning("rejected pane: origin %r", origin)
                    return connection.respond(HTTPStatus.FORBIDDEN, "invalid origin\n")
            elif role == "control":
                if origin is not None and origin != self.origin:
                    return connection.respond(HTTPStatus.FORBIDDEN, "invalid origin\n")
            else:
                return connection.respond(HTTPStatus.BAD_REQUEST, "unknown role\n")
            return None  # proceed with the websocket handshake
        return self._static(url.path)

    def _static(self, path: str) -> Response:
        if path in ("/", ""):
            path = "/taskpane.html"
        if path.startswith("/assets/icon-") and path.endswith(".png"):
            try:
                size = int(path.removeprefix("/assets/icon-").removesuffix(".png"))
            except ValueError:
                size = 0
            if size in (16, 32, 64, 80, 128):
                return self._response(HTTPStatus.OK, solid_png(size), CONTENT_TYPES[".png"])
        name = path.lstrip("/")
        file = (self.static_dir / name).resolve()
        if self.static_dir.resolve() not in file.parents or not file.is_file():
            return self._response(HTTPStatus.NOT_FOUND, b"not found\n", "text/plain")
        body = file.read_bytes()
        if file.name == "taskpane.html":
            body = (
                body.decode()
                .replace("__WSS_URL__", json.dumps(self.wss_url))
                .replace("__TOKEN__", json.dumps(self.token))
                .encode()
            )
        return self._response(HTTPStatus.OK, body, CONTENT_TYPES.get(file.suffix, "application/octet-stream"))

    @staticmethod
    def _response(status: HTTPStatus, body: bytes, ctype: str) -> Response:
        headers = Headers(
            [
                ("Content-Type", ctype),
                ("Content-Length", str(len(body))),
                ("Cache-Control", "no-store"),  # token rotates per start
                ("Connection", "close"),
            ]
        )
        return Response(status.value, status.phrase, headers, body)

    # ---- websocket -------------------------------------------------------
    async def _handle(self, conn: ServerConnection) -> None:
        role = parse_qs(urlsplit(conn.request.path).query)["role"][0]
        if role == "pane":
            await self._handle_pane(conn)
        else:
            await self._handle_control(conn)

    async def _handle_pane(self, conn: ServerConnection) -> None:
        try:
            hello = json.loads(await asyncio.wait_for(conn.recv(), 10))
        except (TimeoutError, ConnectionClosed, json.JSONDecodeError):
            await conn.close(1008, "expected hello")
            return
        if hello.get("type") != "hello":
            await conn.close(1008, "expected hello")
            return
        pane = Pane(conn, hello.get("info", {}))
        self._panes.append(pane)
        self.pane_connected.set()
        log.info("pane connected: %s", json.dumps(pane.info)[:400])
        await conn.send(json.dumps({"type": "welcome"}))
        try:
            async for raw in conn:
                msg = json.loads(raw)
                if msg.get("type") == "response":
                    fut = pane.pending.pop(msg.get("id"), None)
                    if fut and not fut.done():
                        fut.set_result(msg)
                elif msg.get("type") == "log":
                    log.info("pane: %s", msg.get("message"))
        except ConnectionClosed:
            pass
        finally:
            self._panes.remove(pane)
            if not self._panes:
                self.pane_connected.clear()
            for fut in pane.pending.values():
                if not fut.done():
                    fut.set_exception(BridgeError("NO_EDITOR_CONNECTED", "task pane disconnected"))
            log.info("pane disconnected")

    async def _handle_control(self, conn: ServerConnection) -> None:
        with contextlib.suppress(ConnectionClosed):
            async for raw in conn:
                try:
                    msg = json.loads(raw)
                    cid = msg.get("id")
                    result = await self.call(msg["method"], msg.get("params") or {})
                    reply = {"type": "response", "id": cid, "result": result}
                except BridgeError as e:
                    reply = {"type": "response", "id": cid, "error": e.as_dict()}
                except (KeyError, json.JSONDecodeError) as e:
                    reply = {"type": "response", "id": None, "error": {"code": "BAD_REQUEST", "message": str(e)}}
                await conn.send(json.dumps(reply))

    # ---- relay -----------------------------------------------------------
    def status(self) -> dict[str, Any]:
        return {"origin": self.origin, "panes": [p.info for p in self._panes]}

    async def call(self, method: str, params: dict[str, Any] | None = None) -> Any:
        if method == "server.status":
            return self.status()
        if not self._panes:
            raise BridgeError("NO_EDITOR_CONNECTED", "no Word task pane is connected; open the S1 spike pane")
        pane = self._panes[-1]
        rid = next(self._ids)
        fut: asyncio.Future = asyncio.get_running_loop().create_future()
        pane.pending[rid] = fut
        await pane.conn.send(json.dumps({"type": "call", "id": rid, "method": method, "params": params or {}}))
        try:
            msg = await asyncio.wait_for(fut, self.call_timeout)
        except TimeoutError:
            pane.pending.pop(rid, None)
            raise BridgeError("EDITOR_BUSY", f"{method} timed out after {self.call_timeout}s") from None
        if "error" in msg and msg["error"]:
            err = msg["error"]
            raise BridgeError(err.get("code", "PANE_ERROR"), err.get("message", ""))
        return msg.get("result")
