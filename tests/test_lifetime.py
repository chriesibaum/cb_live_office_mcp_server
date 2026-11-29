"""A3: daemon lifetime. In-process tests for the idle timer and the control
methods, then real processes for `daemon status|stop`, idle exit and restart."""

import asyncio
import json
import os
import signal
import subprocess
import sys
import textwrap
import time
import uuid

import mcp_types as types
import pytest
from mcp import StdioServerParameters

from cb_live_office_mcp_server import control
from cb_live_office_mcp_server.cli import main
from cb_live_office_mcp_server.daemon import (
    DEFAULT_IDLE_TIMEOUT,
    Daemon,
    _acquire_lock,
    idle_timeout_from_env,
)
from cb_live_office_mcp_server.ipc import ensure_runtime_dir
from cb_live_office_mcp_server.shim import DaemonClient

from .conftest import RawClient, wait_until

IDLE = 0.4  # short idle timeout for in-process tests


async def running(paths, fake, idle=IDLE):
    """Start a daemon's serve_forever in a task; return (daemon, task)."""
    d = Daemon(paths, [fake], idle_timeout=idle)
    task = asyncio.create_task(d.serve_forever())
    await wait_until(lambda: paths.socket.exists())
    return d, task


async def outlives(task, seconds):
    """True if `task` is still running after `seconds`."""
    done, _ = await asyncio.wait([task], timeout=seconds)
    return not done


async def finish(d, task):
    if not task.done():
        d.stop()
    await asyncio.wait_for(task, 5)


# --- idle timer, in-process ----------------------------------------------------


async def test_exits_when_idle_from_the_start(paths, fake):
    d, task = await running(paths, fake)
    started = time.monotonic()
    await asyncio.wait_for(task, 5)
    assert time.monotonic() - started >= IDLE * 0.9
    assert d.exit_reason == "idle"
    assert not paths.socket.exists()


async def test_attached_shim_keeps_daemon_alive(paths, fake):
    d, task = await running(paths, fake)
    client = DaemonClient(paths, spawn=False)
    await client.connect()  # attach, no hello yet: the MCP name is not known
    try:
        assert not daemon_has_session(d)
        assert await outlives(task, IDLE * 3)
        assert d.status()["shims"] == 1 and d.idle_since is None
    finally:
        await client.close()
    closed = time.monotonic()
    await asyncio.wait_for(task, 5)
    assert time.monotonic() - closed >= IDLE * 0.9  # full timeout after the last disconnect
    assert d.exit_reason == "idle"


def daemon_has_session(d):
    return bool(d.sessions)


async def test_hello_alone_also_holds(paths, fake):
    d, task = await running(paths, fake)
    c = await RawClient.open(paths)
    assert (await c.call("hello", {"session": str(uuid.uuid4()), "name": "x"}))["ok"]
    try:
        assert await outlives(task, IDLE * 3)
    finally:
        await c.close()
    await asyncio.wait_for(task, 5)
    assert d.exit_reason == "idle"


async def test_editor_alone_keeps_daemon_alive(paths, fake):
    d, task = await running(paths, fake)
    d.editor_connected("word")
    assert await outlives(task, IDLE * 3)
    assert d.status()["editors"] == 1
    d.editor_connected("writer")
    d.editor_disconnected("word")
    assert await outlives(task, IDLE * 3)  # one editor still holds it
    d.editor_disconnected("writer")
    await asyncio.wait_for(task, 5)
    assert d.exit_reason == "idle"


async def test_new_holder_cancels_running_timer(paths, fake):
    d, task = await running(paths, fake)
    await asyncio.sleep(IDLE * 0.7)
    d.editor_connected("word")
    assert await outlives(task, IDLE * 2)
    d.editor_disconnected("word")
    assert await outlives(task, IDLE * 0.5)  # timer restarted from zero
    await asyncio.wait_for(task, 5)


async def test_control_requests_do_not_keep_daemon_alive(paths, fake):
    d, task = await running(paths, fake, idle=0.6)
    started = time.monotonic()
    while not task.done():
        try:
            c = await RawClient.open(paths)
        except (FileNotFoundError, ConnectionRefusedError):
            break
        try:
            for method in ("ping", "status", "sessions"):
                await c.call(method)
        except (ConnectionError, ValueError):
            break  # daemon went away mid-poll
        finally:
            c.writer.close()
        await asyncio.sleep(0.05)
    await asyncio.wait_for(task, 5)
    assert time.monotonic() - started < 0.6 * 3
    assert d.exit_reason == "idle"


async def test_zero_timeout_never_exits(paths, fake):
    d, task = await running(paths, fake, idle=0)
    assert await outlives(task, 0.5)
    assert d.status()["idle_timeout"] == 0
    await finish(d, task)


async def test_status_reports_lifetime_and_sessions(paths, fake):
    d, task = await running(paths, fake, idle=60)
    try:
        c = await RawClient.open(paths)
        info = (await c.call("status"))["result"]
        assert info["pid"] == os.getpid()
        assert info["idle_timeout"] == 60
        assert info["idle_since"] is not None  # a status client does not hold
        assert info["shims"] == 0 and info["editors"] == 0 and info["sessions"] == []
        await c.call("hello", {"session": str(uuid.uuid4()), "name": "claude-code"})
        await c.call("call_tool", {"name": "list_documents", "arguments": {}})
        info = (await c.call("status"))["result"]
        assert info["idle_since"] is None and info["shims"] == 1
        [session] = info["sessions"]
        assert session["name"] == "claude-code"
        assert session["last_action"]["tool"] == "list_documents"
        assert "Body text" not in json.dumps(info)  # status metadata only
        text = control.format_status(info)
        assert "1 shim(s), 0 editor(s)" in text and "claude-code" in text and "idle:     no" in text
        await c.close()
    finally:
        await finish(d, task)


async def test_stop_request_answers_then_exits(paths, fake):
    d, task = await running(paths, fake, idle=60)
    holder = DaemonClient(paths, spawn=False)
    await holder.connect()  # a connected shim does not prevent an explicit stop
    c = await RawClient.open(paths)
    reply = await c.call("stop")
    assert reply["ok"] and reply["result"]["stopping"]
    await asyncio.wait_for(task, 5)
    assert d.exit_reason == "stop"
    assert not paths.socket.exists()
    await holder.close()


def test_idle_timeout_from_env(monkeypatch):
    monkeypatch.delenv("CB_LIVE_OFFICE_IDLE_TIMEOUT", raising=False)
    assert idle_timeout_from_env() == DEFAULT_IDLE_TIMEOUT == 600
    monkeypatch.setenv("CB_LIVE_OFFICE_IDLE_TIMEOUT", "2.5")
    assert idle_timeout_from_env() == 2.5
    monkeypatch.setenv("CB_LIVE_OFFICE_IDLE_TIMEOUT", "0")
    assert idle_timeout_from_env() == 0
    monkeypatch.setenv("CB_LIVE_OFFICE_IDLE_TIMEOUT", "soon")
    assert idle_timeout_from_env() == DEFAULT_IDLE_TIMEOUT


def test_lock_probe_does_not_block_a_starting_daemon(paths):
    ensure_runtime_dir(paths)
    assert control.lock_holder(paths) is None  # no lock file yet
    handle = _acquire_lock(paths)
    try:
        assert control.lock_holder(paths) == os.getpid()
    finally:
        handle.close()
    assert control.lock_holder(paths) is None


# --- real processes -----------------------------------------------------------


def start_daemon(paths, *extra, env=None):
    return subprocess.Popen(
        [sys.executable, "-m", "cb_live_office_mcp_server", "daemon", "run",
         "--runtime-dir", str(paths.dir), *extra],
        stdout=subprocess.DEVNULL, stderr=subprocess.PIPE,
        env={**os.environ, **(env or {})},
    )


def wait_for_socket(paths, proc, timeout=10):
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        try:
            control.request(paths, "ping", timeout=1)
            return
        except control.NotRunning:
            assert proc.poll() is None, proc.stderr.read().decode()
            time.sleep(0.05)
    raise AssertionError("daemon did not start")


def cli(capsys, *argv):
    code = main(list(argv))
    return code, capsys.readouterr()


def test_status_and_stop_commands(paths, capsys):
    rd = str(paths.dir)
    code, out = cli(capsys, "daemon", "status", "--runtime-dir", rd)
    assert code == 1 and "not running" in out.out
    code, out = cli(capsys, "daemon", "stop", "--runtime-dir", rd)
    assert code == 0 and "not running" in out.out
    assert not paths.socket.exists()  # neither command starts a daemon

    proc = start_daemon(paths, "--idle-timeout", "0")
    try:
        wait_for_socket(paths, proc)
        code, out = cli(capsys, "daemon", "status", "--runtime-dir", rd)
        assert code == 0
        assert f"pid {proc.pid}" in out.out and "timeout off" in out.out
        code, out = cli(capsys, "daemon", "status", "--json", "--runtime-dir", rd)
        info = json.loads(out.out)
        assert info["running"] and info["pid"] == proc.pid and info["idle_timeout"] == 0

        code, out = cli(capsys, "daemon", "stop", "--runtime-dir", rd)
        assert code == 0 and f"daemon stopped (pid {proc.pid})" in out.out
        assert proc.wait(5) == 0  # stop returns only after the lock is free
        assert not paths.socket.exists()
        assert control.lock_holder(paths) is None
        code, out = cli(capsys, "daemon", "status", "--runtime-dir", rd)
        assert code == 1
    finally:
        if proc.poll() is None:
            proc.kill()
            proc.wait()


def test_stop_terminates_a_daemon_that_does_not_answer(paths):
    """Lock held, socket dead (e.g. hung): stop falls back to SIGTERM by pid."""
    ensure_runtime_dir(paths)
    script = textwrap.dedent(f"""
        import sys, time
        sys.path[:0] = {sys.path!r}
        from cb_live_office_mcp_server.daemon import _acquire_lock
        from cb_live_office_mcp_server.ipc import RuntimePaths
        from pathlib import Path
        lock = _acquire_lock(RuntimePaths(Path({str(paths.dir)!r})))
        print("locked", flush=True)
        time.sleep(60)
    """)
    proc = subprocess.Popen([sys.executable, "-c", script], stdout=subprocess.PIPE, text=True)
    try:
        assert proc.stdout.readline().strip() == "locked"
        assert control.lock_holder(paths) == proc.pid
        assert control.stop(paths, timeout=5) == proc.pid
        assert proc.wait(5) == -signal.SIGTERM
    finally:
        if proc.poll() is None:
            proc.kill()
            proc.wait()


def test_idle_exit_then_clean_restart(paths):
    proc = start_daemon(paths, "--idle-timeout", "0.5")
    try:
        wait_for_socket(paths, proc)
        assert proc.wait(10) == 0  # nobody connected: exits on its own
        assert b"exiting" in proc.stderr.read()
        assert not paths.socket.exists()
        assert control.lock_holder(paths) is None
        with pytest.raises(control.NotRunning):
            control.status(paths)

        again = start_daemon(paths, "--idle-timeout", "0")  # same runtime dir
        try:
            wait_for_socket(paths, again)
            assert control.status(paths)["pid"] == again.pid
        finally:
            again.terminate()
            assert again.wait(5) == 0
    finally:
        if proc.poll() is None:
            proc.kill()
            proc.wait()


async def test_shim_spawned_daemon_idles_out_and_respawns(paths, monkeypatch):
    """The spawned daemon inherits the configured timeout from the shim's environment."""
    monkeypatch.setenv("CB_LIVE_OFFICE_IDLE_TIMEOUT", "0.5")
    monkeypatch.setenv("CB_LIVE_OFFICE_FAKE", "1")
    first = DaemonClient(paths)
    await first.identify("claude-code")
    pid1 = (await first.request("ping"))["pid"]
    await asyncio.sleep(1.5)
    assert (await first.request("ping"))["pid"] == pid1  # held while connected
    await first.close()
    await wait_until(lambda: control.lock_holder(paths) is None and not paths.socket.exists(), 10)

    second = DaemonClient(paths)
    await second.identify("claude-code")
    try:
        pid2 = (await second.request("ping"))["pid"]
        assert pid2 != pid1
        docs = await second.request("call_tool", {"name": "list_documents", "arguments": {}})
        assert docs
    finally:
        await second.close()
    await wait_until(lambda: control.lock_holder(paths) is None, 10)


async def test_serve_alone_keeps_daemon_alive(paths):
    """A real `serve` shim that has made no tool call yet still holds the daemon."""
    from .test_serve_e2e import Agent, daemon_pids

    params = StdioServerParameters(
        command=sys.executable,
        args=["-m", "cb_live_office_mcp_server", "serve"],
        env={"CB_LIVE_OFFICE_RUNTIME_DIR": str(paths.dir), "CB_LIVE_OFFICE_FAKE": "1",
             "CB_LIVE_OFFICE_IDLE_TIMEOUT": "0.5", "CB_LIVE_OFFICE_WORD": "0"},
    )
    agent = Agent(params, types.Implementation(name="claude-code", version="1"))
    try:
        await agent.started()
        await wait_until(lambda: len(daemon_pids(paths)) == 1, 10)
        pids = daemon_pids(paths)
        await asyncio.sleep(2)
        assert daemon_pids(paths) == pids
        assert control.status(paths)["shims"] == 1
        await agent.stop()
        await wait_until(lambda: not daemon_pids(paths) and not paths.socket.exists(), 10)
    finally:
        if not agent.task.done():
            await agent.stop()
        for pid in daemon_pids(paths):
            os.kill(pid, signal.SIGTERM)
