"""C1: daemon IPC over a current-user-only Windows named pipe.

Runs on Windows only. Covers the pipe's DACL, squatting, peer-SID checks on
both ends, the lock, lifetime (`daemon status|stop`, idle exit + restart) and
two real `serve` shims sharing one daemon. That another OS user cannot
connect is checked by hand with `tests/manual/windows_c1_other_user.py`.
"""

import asyncio
import ctypes
import json
import re
import subprocess
import sys
import time
import uuid

import pytest

if sys.platform != "win32":
    pytest.skip("Windows named pipe IPC", allow_module_level=True)

import mcp_types as types
from mcp import Client, StdioServerParameters

from cb_live_office_mcp_server import control, ipc, ipc_windows
from cb_live_office_mcp_server.daemon import Daemon, _acquire_lock

from .conftest import RawClient, wait_until

def test_runtime_paths_use_localappdata_and_a_per_dir_pipe(monkeypatch, tmp_path):
    monkeypatch.delenv(ipc.ENV_RUNTIME_DIR, raising=False)
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path))
    paths = ipc.runtime_paths()
    assert paths.dir == tmp_path / "cb-live-office"
    assert paths.address == paths.pipe
    assert re.fullmatch(r"\\\\\.\\pipe\\cb-live-office-[0-9a-f]{16}", paths.pipe)
    assert ipc.runtime_paths(tmp_path / "other").pipe != paths.pipe


def test_pipe_dacl_admits_only_the_current_user():
    name = rf"\\.\pipe\cb-live-office-test-{uuid.uuid4().hex}"
    handle = ipc_windows.create_pipe(name, first=True)
    try:
        dacl = ipc_windows.handle_dacl(handle)
    finally:
        ipc_windows.kernel32.CloseHandle(handle)
    assert dacl.startswith("D:P"), dacl  # protected: nothing inherited
    aces = re.findall(r"\(([^)]*)\)", dacl)
    assert len(aces) == 1, dacl
    kind, _flags, rights, *_rest, sid = aces[0].split(";")
    assert kind == "A" and sid == ipc_windows.current_user_sid()
    assert rights in ("GA", "FA"), dacl


async def test_daemon_serves_its_pipe(paths, daemon):
    raw = await RawClient.open(paths)
    try:
        assert (await raw.call("ping"))["result"]["pid"]
        hello = await raw.call("hello", {"session": str(uuid.uuid4()), "name": "agent"})
        assert hello["result"]["session"]["name"] == "agent"
        assert (await raw.call("status"))["result"]["socket"] == paths.pipe
    finally:
        await raw.close()


async def test_many_concurrent_clients(paths, daemon):
    clients = await asyncio.gather(*(RawClient.open(paths) for _ in range(8)))
    try:
        replies = await asyncio.gather(*(c.call("ping") for c in clients))
        assert all("result" in r for r in replies)
    finally:
        await asyncio.gather(*(c.close() for c in clients))


async def test_squatted_pipe_name_fails_the_daemon(paths, fake):
    """Someone else created the name first: FILE_FLAG_FIRST_PIPE_INSTANCE refuses."""
    squatter = ipc_windows.create_pipe(paths.pipe, first=True)
    try:
        with pytest.raises(PermissionError):
            await Daemon(paths, [fake]).start()
    finally:
        ipc_windows.kernel32.CloseHandle(squatter)


async def test_daemon_rejects_a_client_of_another_user(paths, daemon, monkeypatch):
    # server=False is the daemon checking its client; the client's check stays happy.
    monkeypatch.setattr(ipc_windows, "pipe_peer_is_same_user", lambda handle, *, server: server)
    raw = await RawClient.open(paths)
    try:
        assert await asyncio.wait_for(raw.reader.readline(), 5) == b""  # closed, no answer
    finally:
        raw.writer.close()


def test_peer_sid_of_own_process_matches():
    pid = ctypes.windll.kernel32.GetCurrentProcessId()
    assert ipc_windows.process_user_sid(pid) == ipc_windows.current_user_sid()
    assert ipc_windows.current_user_sid().startswith("S-1-5-")


async def test_client_refuses_a_daemon_of_another_user(paths, daemon, monkeypatch):
    monkeypatch.setattr(ipc_windows, "pipe_peer_is_same_user",
                        lambda handle, *, server: not server)
    with pytest.raises(ipc.ForeignPeer):
        await ipc.open_connection(paths.address, limit=1024)


def test_lock_is_exclusive_and_pid_stays_readable(paths):
    ipc.ensure_runtime_dir(paths)
    lock = _acquire_lock(paths)
    assert lock is not None
    try:
        assert _acquire_lock(paths, grace=0.1) is None
        holder = subprocess.run(
            [sys.executable, "-c",
             "import sys; from cb_live_office_mcp_server import control, ipc;"
             "print(control.lock_holder(ipc.runtime_paths(sys.argv[1])))", str(paths.dir)],
            capture_output=True, text=True, check=True,
        ).stdout.strip()
        assert holder == str(ctypes.windll.kernel32.GetCurrentProcessId())
    finally:
        lock.close()
    assert control.lock_holder(paths) is None


def _daemon_proc(paths, *extra):
    return subprocess.Popen(
        [sys.executable, "-m", "cb_live_office_mcp_server", "daemon", "run",
         "--runtime-dir", str(paths.dir), *extra],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )


def _wait_status(paths, timeout=10.0):
    deadline = time.monotonic() + timeout
    while True:
        try:
            return control.status(paths, timeout=1)
        except control.NotRunning:
            if time.monotonic() > deadline:
                raise
            time.sleep(0.05)


def test_status_stop_and_second_daemon_exits(paths):
    first = _daemon_proc(paths, "--idle-timeout", "0")
    try:
        info = _wait_status(paths)
        assert info["pid"] == first.pid and info["socket"] == paths.pipe
        second = _daemon_proc(paths)
        assert second.wait(10) == 0  # lost the lock, exits at once
        assert control.stop(paths) == first.pid
        assert first.wait(10) == 0
        with pytest.raises(control.NotRunning):
            control.status(paths, timeout=1)
    finally:
        first.kill()


def test_idle_exit_then_clean_restart(paths):
    proc = _daemon_proc(paths, "--idle-timeout", "0.5")
    assert proc.wait(15) == 0
    assert control.lock_holder(paths) is None
    again = _daemon_proc(paths, "--idle-timeout", "0")
    try:
        assert _wait_status(paths)["pid"] == again.pid
        control.stop(paths)
        assert again.wait(10) == 0
    finally:
        again.kill()


async def test_two_shims_share_one_daemon(paths):
    """Two `serve` processes started together end up on one daemon, each with its own session."""
    params = StdioServerParameters(
        command=sys.executable,
        args=["-m", "cb_live_office_mcp_server", "serve"],
        env={"CB_LIVE_OFFICE_RUNTIME_DIR": str(paths.dir), "CB_LIVE_OFFICE_FAKE": "1",
             "CB_LIVE_OFFICE_WORD": "0", "CB_LIVE_OFFICE_WRITER": "0"},
    )
    info = types.Implementation(name="claude-code", version="1")
    leave = asyncio.Event()
    ready = [asyncio.Event(), asyncio.Event()]
    clients: list = [None, None]

    async def agent(i):
        async with Client(params, client_info=info) as client:
            clients[i] = client
            ready[i].set()
            await leave.wait()

    tasks = [asyncio.create_task(agent(i)) for i in range(2)]
    try:
        await asyncio.wait_for(asyncio.gather(*(r.wait() for r in ready)), 60)
        a, b = clients
        ra, rb = await asyncio.gather(
            a.call_tool("read", {"format": "json", "document": "fake1", "start": 1, "end": 1}),
            b.call_tool("read", {"format": "json", "document": "fake1", "start": 1, "end": 1}),
        )
        assert json.loads(ra.content[0].text) == json.loads(rb.content[0].text)
        status = await asyncio.to_thread(control.status, paths)
        assert status["shims"] == 2
        assert [s["name"] for s in status["sessions"]] == ["claude-code", "claude-code"]
        assert len({s["id"] for s in status["sessions"]}) == 2
        assert await asyncio.to_thread(control.lock_holder, paths) == status["pid"]
    finally:
        leave.set()
        await asyncio.wait_for(asyncio.gather(*tasks, return_exceptions=True), 30)
        await asyncio.to_thread(control.stop, paths)
    await wait_until(lambda: control.lock_holder(paths) is None, 10)
