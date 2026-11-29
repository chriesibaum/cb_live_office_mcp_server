"""Client side of `cb-live-office daemon status|stop` (spec §4.1, A3).

Blocking and short-lived on purpose: these commands open the daemon socket,
send one control request and exit. Control requests never keep the daemon
alive, and neither command ever starts a daemon.
"""

from __future__ import annotations

import contextlib
import fcntl
import itertools
import json
import os
import signal
import socket
import time
from typing import Any

from . import protocol
from .daemon import STREAM_LIMIT
from .ipc import RuntimePaths

_ids = itertools.count(1)


class NotRunning(Exception):
    """No daemon answers on the socket."""


def request(paths: RuntimePaths, method: str, params: dict[str, Any] | None = None,
            *, timeout: float = 5.0) -> Any:
    """Send one control request and return its result (or raise its error)."""
    sock = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)
    sock.settimeout(timeout)
    try:
        try:
            sock.connect(str(paths.socket))
        except (FileNotFoundError, ConnectionRefusedError) as exc:
            raise NotRunning(str(exc)) from exc
        rid = next(_ids)
        sock.sendall(protocol.encode({"id": rid, "method": method, "params": params or {}}))
        with sock.makefile("rb") as stream:
            line = stream.readline(STREAM_LIMIT)
        if not line:
            raise NotRunning("the daemon closed the connection")
        return protocol.result_of(json.loads(line))
    finally:
        sock.close()


def lock_holder(paths: RuntimePaths) -> int | None:
    """pid of the process holding the daemon lock, or None if nobody holds it."""
    try:
        fd = os.open(paths.lock, os.O_RDONLY)
    except FileNotFoundError:
        return None
    with os.fdopen(fd) as handle:
        try:
            fcntl.flock(handle, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except BlockingIOError:
            try:
                return int(handle.read().strip() or 0) or -1
            except ValueError:
                return -1  # held, pid unknown
        fcntl.flock(handle, fcntl.LOCK_UN)
        return None


def status(paths: RuntimePaths, *, timeout: float = 5.0) -> dict[str, Any]:
    return request(paths, "status", timeout=timeout)


def stop(paths: RuntimePaths, *, timeout: float = 10.0) -> int | None:
    """Stop the daemon and wait until it has released its lock.

    Returns the stopped daemon's pid, or None if none was running. A daemon
    that holds the lock but does not answer on the socket gets SIGTERM.
    Raises TimeoutError if it is still running after `timeout` seconds.
    """
    pid: int | None
    try:
        pid = request(paths, "stop", timeout=min(timeout, 5.0))["pid"]
    except (NotRunning, TimeoutError, OSError):
        pid = lock_holder(paths)
        if pid is None:
            return None
        if pid > 0:
            with contextlib.suppress(ProcessLookupError):
                os.kill(pid, signal.SIGTERM)
    deadline = time.monotonic() + timeout
    while lock_holder(paths) is not None:
        if time.monotonic() > deadline:
            raise TimeoutError(f"the daemon (pid {pid}) is still running after {timeout:g}s")
        time.sleep(0.05)
    return pid if pid and pid > 0 else None


def format_status(info: dict[str, Any], now: float | None = None) -> str:
    now = time.time() if now is None else now
    timeout = info.get("idle_timeout") or 0
    lines = [
        f"daemon running: pid {info['pid']}, version {info['version']}",
        f"  socket:   {info['socket']}",
        f"  uptime:   {_duration(now - info['started_at'])}",
        f"  holders:  {info['shims']} shim(s), {info['editors']} editor(s)",
    ]
    if not timeout:
        lines.append("  idle:     timeout off")
    elif info.get("idle_since") is None:
        lines.append(f"  idle:     no (timeout {_duration(timeout)})")
    else:
        left = max(0.0, info["idle_since"] + timeout - now)
        lines.append(f"  idle:     yes, exits in {_duration(left)}")
    word = (info.get("backends") or {}).get("word")
    if word is not None:
        state = f"{word['panes']} pane(s)" if word.get("listening") else f"not listening: {word.get('error')}"
        lines.append(f"  word:     {word['url']} ({state})")
    sessions = info.get("sessions") or []
    lines.append(f"  sessions: {len(sessions)}")
    for s in sessions:
        line = f"    {s['name']}  {s['id']}"
        if action := s.get("last_action"):
            doc = f" {action['document']}" if action.get("document") else ""
            line += f"  last: {action['tool']}{doc} {action['result']} ({_duration(now - action['at'])} ago)"
        lines.append(line)
    return "\n".join(lines)


def _duration(seconds: float) -> str:
    seconds = int(max(seconds, 0))
    if seconds < 60:
        return f"{seconds}s"
    minutes, seconds = divmod(seconds, 60)
    if minutes < 60:
        return f"{minutes}m{seconds:02d}s"
    hours, minutes = divmod(minutes, 60)
    return f"{hours}h{minutes:02d}m"
