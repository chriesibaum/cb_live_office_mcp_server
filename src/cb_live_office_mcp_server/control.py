"""Client side of `cb-live-office daemon status|stop` (spec §4.1, A3).

Blocking and short-lived on purpose: these commands open the daemon socket,
send one control request and exit. Control requests never keep the daemon
alive, and neither command ever starts a daemon.
"""

from __future__ import annotations

import asyncio
import concurrent.futures
import contextlib
import itertools
import json
import os
import signal
import time
from typing import Any

from . import protocol
from .daemon import STREAM_LIMIT
from .ipc import ForeignPeer, RuntimePaths, open_connection, try_lock, unlock

_ids = itertools.count(1)


class NotRunning(Exception):
    """No daemon answers on the socket."""


def request(paths: RuntimePaths, method: str, params: dict[str, Any] | None = None,
            *, timeout: float = 5.0) -> Any:
    """Send one control request and return its result (or raise its error).

    Runs on a private event loop in a worker thread, so it works from plain
    code and from inside a running loop alike, over the same `ipc` client
    as the shim (Unix socket or Windows named pipe).
    """
    message = {"id": next(_ids), "method": method, "params": params or {}}
    with concurrent.futures.ThreadPoolExecutor(1) as pool:
        line = pool.submit(asyncio.run, _exchange(paths, message, timeout)).result()
    return protocol.result_of(json.loads(line))


async def _exchange(paths: RuntimePaths, message: dict[str, Any], timeout: float) -> bytes:
    try:
        async with asyncio.timeout(timeout):
            try:
                reader, writer = await open_connection(paths.address, limit=STREAM_LIMIT)
            except (FileNotFoundError, ConnectionRefusedError) as exc:
                raise NotRunning(str(exc)) from exc
            try:
                writer.write(protocol.encode(message))
                await writer.drain()
                line = await reader.readline()
            finally:
                writer.close()
    except ConnectionError as exc:
        raise NotRunning(f"the daemon connection failed: {exc}") from exc
    if not line:
        raise NotRunning("the daemon closed the connection")
    return line


def lock_holder(paths: RuntimePaths) -> int | None:
    """pid of the process holding the daemon lock, or None if nobody holds it."""
    try:
        fd = os.open(paths.lock, os.O_RDONLY)
    except FileNotFoundError:
        return None
    with os.fdopen(fd) as handle:
        if not try_lock(handle):
            try:
                return int(handle.read().strip() or 0) or -1
            except ValueError:
                return -1  # held, pid unknown
        unlock(handle)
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
    except ForeignPeer:
        raise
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
    lines += ["    " + session_line(s, now) for s in sessions]
    return "\n".join(lines)


def session_line(session: dict[str, Any], now: float) -> str:
    """`name  id  last: tool doc outcome (code) at HH:MM:SS (5s ago)`; ids keep same names apart."""
    line = f"{session['name']}  {session['id']}"
    action = session.get("last_action")
    if not action:
        return line + "  last: –"
    doc = f" {action['document']}" if action.get("document") else ""
    outcome = action.get("outcome") or ("success" if action["result"] == "ok" else "error")
    code = "" if action["result"] == "ok" else f" ({action['result']})"
    at = time.strftime("%H:%M:%S", time.localtime(action["at"]))
    return f"{line}  last: {action['tool']}{doc} {outcome}{code} at {at} ({_duration(now - action['at'])} ago)"


def format_overview(info: dict[str, Any], now: float | None = None) -> str:
    """`cb-live-office status`: connected editors, open documents, agent sessions (B11)."""
    now = time.time() if now is None else now
    backends = info.get("backends") or {}
    lines = ["editors:"]
    if "word" in backends:
        word = backends["word"]
        if not word.get("listening"):
            lines.append(f"  word:     not listening: {word.get('error')}")
        else:
            lines.append(f"  word:     {word['panes']} pane(s) connected")
    if "writer" in backends:
        lo = backends["writer"]
        state = f"{lo.get('libreoffice') or 'LibreOffice'} connected" if lo.get("connected") else "not connected"
        if lo.get("error") and not lo.get("connected"):
            state += f": {lo['error']}"
        lines.append(f"  writer:   {state}")
    if not ("word" in backends or "writer" in backends):
        lines.append(f"  {info.get('editors', 0)} connected")
    docs = info.get("documents") or []
    lines.append(f"documents: {len(docs)}")
    for d in docs:
        flags = ["tracking on" if d.get("track_changes") else "tracking off"]
        if d.get("active"):
            flags.append("active")
        lines.append(f"  {d['id']}  {d['editor']}  {d['title']!r}  ({', '.join(flags)})")
    sessions = info.get("sessions") or []
    lines.append(f"sessions: {len(sessions)}")
    lines += ["  " + session_line(s, now) for s in sessions]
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
