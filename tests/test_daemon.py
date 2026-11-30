"""A2: daemon IPC, session registry and tool dispatch, in-process."""

import os
import socket
import stat
import uuid

import pytest

from cb_live_office_mcp_server import daemon as daemon_mod
from cb_live_office_mcp_server.daemon import Daemon
from cb_live_office_mcp_server.ipc import ensure_runtime_dir, peer_uid, runtime_paths

from .conftest import RawClient, wait_until


async def hello(paths, name=None, sid=None):
    c = await RawClient.open(paths)
    params = {"session": sid or str(uuid.uuid4())}
    if name is not None:
        params["name"] = name
    reply = await c.call("hello", params)
    return c, reply


async def test_socket_is_current_user_only(daemon, paths):
    assert stat.S_IMODE(os.stat(paths.dir).st_mode) == 0o700
    st = os.stat(paths.socket)
    assert stat.S_ISSOCK(st.st_mode)
    assert stat.S_IMODE(st.st_mode) == 0o600
    assert st.st_uid == os.getuid()


def test_runtime_dir_tightens_permissions(paths):
    os.chmod(paths.dir, 0o755)
    ensure_runtime_dir(paths)
    assert stat.S_IMODE(os.stat(paths.dir).st_mode) == 0o700


def test_runtime_dir_env_override(monkeypatch, paths):
    monkeypatch.setenv("CB_LIVE_OFFICE_RUNTIME_DIR", str(paths.dir))
    assert runtime_paths().socket == paths.dir / "daemon.sock"


def test_peer_uid_is_reported():
    a, b = socket.socketpair(socket.AF_UNIX)
    with a, b:
        assert peer_uid(a) == os.getuid()


async def test_tools_need_hello(daemon, paths):
    c = await RawClient.open(paths)
    reply = await c.call("list_tools")
    assert reply["error"]["code"] == "INVALID_REQUEST"
    await c.close()


async def test_same_names_get_separate_sessions(daemon, paths):
    a, ra = await hello(paths, "claude-code")
    b, rb = await hello(paths, "claude-code")
    assert ra["ok"] and rb["ok"]
    assert ra["result"]["session"]["id"] != rb["result"]["session"]["id"]
    sessions = (await a.call("sessions"))["result"]
    assert sorted(s["name"] for s in sessions) == ["claude-code", "claude-code"]
    assert len({s["id"] for s in sessions}) == 2
    await a.close()
    await b.close()


@pytest.mark.parametrize("name", [None, "", "   "])
async def test_missing_name_displays_as_agent(daemon, paths, name):
    c, reply = await hello(paths, name)
    assert reply["result"]["session"]["name"] == "Agent"
    await c.close()


async def test_disconnect_removes_only_that_session(daemon, paths):
    a, _ = await hello(paths, "one")
    b, rb = await hello(paths, "two")
    assert len(daemon.sessions) == 2
    await a.close()
    await wait_until(lambda: len(daemon.sessions) == 1)
    assert list(daemon.sessions) == [rb["result"]["session"]["id"]]
    # the remaining session still works
    assert (await b.call("list_tools"))["ok"]
    await b.close()
    await wait_until(lambda: not daemon.sessions)


async def test_duplicate_uuid_and_double_hello_are_rejected(daemon, paths):
    sid = str(uuid.uuid4())
    a, _ = await hello(paths, "x", sid)
    b, rb = await hello(paths, "y", sid)
    assert rb["error"]["code"] == "INVALID_REQUEST"
    again = await a.call("hello", {"session": str(uuid.uuid4())})
    assert again["error"]["code"] == "INVALID_REQUEST"
    bad, rbad = await hello(paths, "z", "not-a-uuid")
    assert rbad["error"]["code"] == "INVALID_REQUEST"
    for c in (a, b, bad):
        await c.close()


async def test_tool_calls_and_last_action(daemon, paths):
    c, reply = await hello(paths, "agent")
    sid = reply["result"]["session"]["id"]
    names = [t["name"] for t in (await c.call("list_tools"))["result"]]
    assert names == ["list_documents", "get_outline", "read", "find", "get_selection", "get_track_changes", "replace_text", "replace_selection", "insert_paragraphs", "delete_paragraphs", "set_style", "set_link", "list_comments", "add_comment", "resolve_comment", "wait_for_comments"]

    docs = await c.call("call_tool", {"name": "list_documents", "arguments": {}})
    assert docs["result"] == [
        {"id": "lo1", "title": "Untitled 1", "editor": "writer", "track_changes": True, "active": True}
    ]
    read = await c.call("call_tool", {"name": "read", "arguments": {"format": "json", "start": 1}})
    assert [p["text"] for p in read["result"]["paragraphs"]] == ["Body text."]
    last = daemon.sessions[sid].last_action
    assert (last.tool, last.document, last.result) == ("read", "lo1", "ok")
    # status metadata only: no document text in the registry
    assert "Body text." not in str((await c.call("sessions"))["result"])

    missing = await c.call("call_tool", {"name": "read", "arguments": {"document": "w9"}})
    assert missing["error"]["code"] == "DOCUMENT_NOT_FOUND"
    assert daemon.sessions[sid].last_action.result == "DOCUMENT_NOT_FOUND"

    for bad in ({"name": "nope"}, {"name": "read", "arguments": {"bogus": 1}}):
        assert (await c.call("call_tool", bad))["error"]["code"] == "INVALID_REQUEST"
    await c.close()


async def test_no_editor_connected(paths):
    d = Daemon(paths, [])
    await d.start()
    try:
        c, _ = await hello(paths)
        reply = await c.call("call_tool", {"name": "list_documents"})
        assert reply["error"]["code"] == "NO_EDITOR_CONNECTED"
        await c.close()
    finally:
        await d.close()


async def test_malformed_lines_do_not_drop_the_connection(daemon, paths):
    c = await RawClient.open(paths)
    c.writer.write(b"not json\n")
    await c.writer.drain()
    assert b"INVALID_REQUEST" in await c.reader.readline()
    assert (await c.call("ping"))["result"]["pid"] == os.getpid()
    await c.close()


async def test_stale_socket_is_replaced(paths, fake):
    ensure_runtime_dir(paths)
    paths.socket.write_text("stale")
    d = Daemon(paths, [fake])
    await d.start()
    try:
        c = await RawClient.open(paths)
        assert (await c.call("ping"))["ok"]
        await c.close()
    finally:
        await d.close()
    assert not paths.socket.exists()


def test_second_daemon_exits_when_lock_is_held(paths):
    ensure_runtime_dir(paths)
    held = daemon_mod._acquire_lock(paths)
    try:
        assert held is not None
        assert daemon_mod._acquire_lock(paths) is None
        assert daemon_mod.run(paths, []) == 0  # returns at once, binds nothing
        assert not paths.socket.exists()
    finally:
        held.close()
    again = daemon_mod._acquire_lock(paths)
    assert again is not None
    again.close()
