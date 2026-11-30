"""Current-user-only local IPC between shims and the daemon (spec §4.1, §8).

macOS/Linux: a Unix domain socket in a per-user runtime directory; the
directory is `0700`, the socket `0600`, and every accepted connection is also
checked for the peer's uid where the OS reports it.

Windows (C1): a named pipe whose DACL admits only the current user's SID
(`ipc_windows`), next to a runtime directory in `%LOCALAPPDATA%` for the lock
and log. Both ends check the peer's user SID.

Callers use `start_server`, `open_connection`, `peer_is_same_user` and the
lock helpers, which hide the difference.
"""

from __future__ import annotations

import asyncio
import hashlib
import os
import socket
import stat
import struct
import sys
import tempfile
from collections.abc import Awaitable, Callable
from dataclasses import dataclass
from pathlib import Path
from typing import IO, Any

IS_WINDOWS = sys.platform == "win32"

if IS_WINDOWS:
    import msvcrt
else:
    import fcntl

ENV_RUNTIME_DIR = "CB_LIVE_OFFICE_RUNTIME_DIR"

# sun_path is 104 bytes on macOS (108 on Linux), including the NUL.
_MAX_SOCKET_PATH = 100


@dataclass(frozen=True)
class RuntimePaths:
    dir: Path

    @property
    def socket(self) -> Path:
        return self.dir / "daemon.sock"

    @property
    def pipe(self) -> str:
        """Windows: the daemon's pipe name, derived from the runtime dir, so
        each user (and each `--runtime-dir`) gets its own daemon."""
        digest = hashlib.sha256(os.path.normcase(os.path.abspath(self.dir)).encode()).hexdigest()[:16]
        return rf"\\.\pipe\cb-live-office-{digest}"

    @property
    def address(self) -> str:
        """Where the daemon listens: the pipe name on Windows, else the socket path."""
        return self.pipe if IS_WINDOWS else str(self.socket)

    @property
    def lock(self) -> Path:
        """Held (flock) by the running daemon for its whole lifetime."""
        return self.dir / "daemon.lock"

    @property
    def log(self) -> Path:
        return self.dir / "daemon.log"


def default_runtime_dir() -> Path:
    """`$CB_LIVE_OFFICE_RUNTIME_DIR`, else `$XDG_RUNTIME_DIR` (Linux) or the
    per-user `$TMPDIR` (macOS), else `/tmp/cb-live-office-<uid>`; on Windows
    `%LOCALAPPDATA%\\cb-live-office`."""
    if override := os.environ.get(ENV_RUNTIME_DIR):
        return Path(override)
    if IS_WINDOWS:
        base = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
        return Path(base) / "cb-live-office"
    base = os.environ.get("XDG_RUNTIME_DIR")
    if not base and sys.platform == "darwin":
        base = os.environ.get("TMPDIR") or _darwin_user_temp()  # /var/folders/…/T/, per user
    if base:
        candidate = Path(base) / "cb-live-office"
        if len(str(candidate / "daemon.sock")) <= _MAX_SOCKET_PATH:
            return candidate
    return Path(tempfile.gettempdir() if sys.platform != "darwin" else "/tmp") / f"cb-live-office-{os.getuid()}"


def _darwin_user_temp() -> str | None:
    """The per-user temp dir even when TMPDIR is unset (the LibreOffice helper does the same)."""
    try:
        return os.confstr(65537)  # _CS_DARWIN_USER_TEMP_DIR; Python knows no name for it
    except (ValueError, OSError, AttributeError):
        return None


def runtime_paths(dir: Path | None = None) -> RuntimePaths:
    return RuntimePaths(Path(dir) if dir is not None else default_runtime_dir())


class InsecureRuntimeDir(RuntimeError):
    pass


def ensure_runtime_dir(paths: RuntimePaths) -> None:
    """Create the runtime dir as 0700, or verify an existing one is ours and private.

    Windows: the dir only holds the lock and log (the pipe has its own DACL)
    and inherits the user-only ACL of `%LOCALAPPDATA%`.
    """
    paths.dir.mkdir(mode=0o700, parents=True, exist_ok=True)
    st = os.lstat(paths.dir)
    if not stat.S_ISDIR(st.st_mode):
        raise InsecureRuntimeDir(f"{paths.dir} is not a directory")
    if IS_WINDOWS:
        return
    if st.st_uid != os.getuid():
        raise InsecureRuntimeDir(f"{paths.dir} is owned by uid {st.st_uid}, not the current user")
    if st.st_mode & 0o077:
        os.chmod(paths.dir, 0o700)
    if len(str(paths.socket)) > _MAX_SOCKET_PATH:
        raise InsecureRuntimeDir(f"socket path too long for AF_UNIX: {paths.socket}")


def bind_socket(paths: RuntimePaths) -> socket.socket:
    """Bind the daemon socket as 0600. Caller must hold the daemon lock."""
    ensure_runtime_dir(paths)
    paths.socket.unlink(missing_ok=True)  # stale socket of a dead daemon
    sock = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)
    old = os.umask(0o177)
    try:
        sock.bind(str(paths.socket))
    finally:
        os.umask(old)
    os.chmod(paths.socket, 0o600)
    sock.listen(64)
    sock.setblocking(False)
    return sock


def peer_uid(sock: socket.socket) -> int | None:
    """uid of the process at the other end, or None if the OS cannot tell."""
    try:
        if hasattr(socket, "SO_PEERCRED"):  # Linux: struct ucred {pid, uid, gid}
            raw = sock.getsockopt(socket.SOL_SOCKET, socket.SO_PEERCRED, struct.calcsize("3i"))
            return struct.unpack("3i", raw)[1]
        if sys.platform == "darwin":  # SOL_LOCAL=0, LOCAL_PEERCRED=1 -> struct xucred
            raw = sock.getsockopt(0, 1, struct.calcsize("IIh16I"))
            return struct.unpack_from("II", raw)[1]
    except OSError:
        return None
    return None


def is_same_user(sock: socket.socket) -> bool:
    uid = peer_uid(sock)
    return uid is None or uid == os.getuid()


# --- platform-neutral server and client --------------------------------------

ClientHandler = Callable[[asyncio.StreamReader, asyncio.StreamWriter], Awaitable[None]]


class ForeignPeer(PermissionError):
    """The daemon address is served by (or reachable only for) another user."""


class IpcServer:
    """The daemon's listener: close it and wait, and it cleans up after itself."""

    def __init__(self, paths: RuntimePaths, server: Any) -> None:
        self.paths, self._server = paths, server

    def close(self) -> None:
        self._server.close()

    async def wait_closed(self) -> None:
        if not IS_WINDOWS:
            await self._server.wait_closed()
            try:
                self.paths.socket.unlink()
            except FileNotFoundError:
                pass


async def start_server(paths: RuntimePaths, handler: ClientHandler, *, limit: int) -> IpcServer:
    """Listen on the user-only daemon address. Caller must hold the daemon lock."""
    if not IS_WINDOWS:
        sock = bind_socket(paths)
        return IpcServer(paths, await asyncio.start_unix_server(handler, sock=sock, limit=limit))
    from . import ipc_windows

    ensure_runtime_dir(paths)
    loop = asyncio.get_running_loop()

    def factory() -> asyncio.StreamReaderProtocol:
        return asyncio.StreamReaderProtocol(asyncio.StreamReader(limit=limit, loop=loop), handler, loop=loop)

    return IpcServer(paths, await ipc_windows.start_serving(factory, paths.pipe))


async def open_connection(
    address: str, *, limit: int
) -> tuple[asyncio.StreamReader, asyncio.StreamWriter]:
    """Connect to a user-only endpoint (socket path or pipe name).

    Raises FileNotFoundError/ConnectionRefusedError if nobody listens, and
    ForeignPeer if the endpoint belongs to another user.
    """
    if not IS_WINDOWS:
        return await asyncio.open_unix_connection(address, limit=limit)
    from . import ipc_windows

    loop = asyncio.get_running_loop()
    reader = asyncio.StreamReader(limit=limit, loop=loop)
    try:
        transport, protocol = await loop.create_pipe_connection(  # type: ignore[attr-defined]
            lambda: asyncio.StreamReaderProtocol(reader, loop=loop), address)
    except PermissionError as exc:
        raise ForeignPeer(f"{address} belongs to another user") from exc
    writer = asyncio.StreamWriter(transport, protocol, reader, loop)
    pipe = transport.get_extra_info("pipe")
    if pipe is None or not ipc_windows.pipe_peer_is_same_user(pipe.handle, server=True):
        transport.close()
        raise ForeignPeer(f"{address} is served by another user")
    return reader, writer


def peer_is_same_user(writer: asyncio.StreamWriter) -> bool:
    """Server side: whether an accepted connection comes from the current user."""
    if IS_WINDOWS:
        from . import ipc_windows

        pipe = writer.get_extra_info("pipe")
        return pipe is not None and ipc_windows.pipe_peer_is_same_user(pipe.handle, server=False)
    sock = writer.get_extra_info("socket")
    return sock is None or is_same_user(sock)


# --- the daemon lock ---------------------------------------------------------

# Windows locks byte ranges and blocks reads of locked bytes, so the lock sits
# far past the pid that `control.lock_holder` reads from the start of the file.
_WIN_LOCK_OFFSET = 1 << 20


def try_lock(handle: IO[Any]) -> bool:
    """Take the exclusive, non-blocking daemon lock on `handle`; False if held elsewhere.
    Leaves the file position at 0."""
    if IS_WINDOWS:
        handle.seek(_WIN_LOCK_OFFSET)
        try:
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            return True
        except OSError:
            return False
        finally:
            handle.seek(0)
    try:
        fcntl.flock(handle, fcntl.LOCK_EX | fcntl.LOCK_NB)
        return True
    except BlockingIOError:
        return False


def unlock(handle: IO[Any]) -> None:
    if IS_WINDOWS:
        handle.seek(_WIN_LOCK_OFFSET)
        try:
            msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
        finally:
            handle.seek(0)
    else:
        fcntl.flock(handle, fcntl.LOCK_UN)
