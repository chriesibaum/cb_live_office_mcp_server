"""Current-user-only local IPC between shims and the daemon (spec §4.1, §8).

Unix domain socket in a per-user runtime directory: the directory is `0700`,
the socket `0600`, and every accepted connection is also checked for the
peer's uid where the OS reports it. Windows named pipes arrive with C1.
"""

from __future__ import annotations

import os
import socket
import stat
import struct
import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path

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
    def lock(self) -> Path:
        """Held (flock) by the running daemon for its whole lifetime."""
        return self.dir / "daemon.lock"

    @property
    def log(self) -> Path:
        return self.dir / "daemon.log"


def default_runtime_dir() -> Path:
    """`$CB_LIVE_OFFICE_RUNTIME_DIR`, else `$XDG_RUNTIME_DIR` (Linux) or the
    per-user `$TMPDIR` (macOS), else `/tmp/cb-live-office-<uid>`."""
    if override := os.environ.get(ENV_RUNTIME_DIR):
        return Path(override)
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
    """Create the runtime dir as 0700, or verify an existing one is ours and private."""
    paths.dir.mkdir(mode=0o700, parents=True, exist_ok=True)
    st = os.lstat(paths.dir)
    if not stat.S_ISDIR(st.st_mode):
        raise InsecureRuntimeDir(f"{paths.dir} is not a directory")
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
