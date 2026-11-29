"""A2: the MCP shim discovers tools from the daemon and forwards calls.

Uses the official MCP SDK client against the shim's server in-process, so
the MCP handshake (clientInfo) is real; the daemon runs in the same loop.
"""

import json
from contextlib import asynccontextmanager
from types import SimpleNamespace

import mcp_types as types
from mcp import Client

from cb_live_office_mcp_server.daemon import Daemon
from cb_live_office_mcp_server.shim import (
    DaemonClient,
    DaemonUnavailable,
    build_server,
    client_name,
)

from .conftest import wait_until


@asynccontextmanager
async def shim(paths, name: str | None):
    """One agent: an MCP client talking to its own shim."""
    dc = DaemonClient(paths, spawn=False)
    info = types.Implementation(name=name, version="1") if name is not None else None
    try:
        async with Client(build_server(dc), client_info=info) as mcp:
            yield mcp, dc
    finally:
        await dc.close()  # the agent exits -> the shim's socket closes


def payload(result: types.CallToolResult):
    return json.loads(result.content[0].text)


async def test_tools_are_discovered_from_the_daemon(daemon, paths):
    async with shim(paths, "claude-code") as (mcp, _):
        tools = (await mcp.list_tools()).tools
    assert [t.name for t in tools] == [t["name"] for t in daemon.tools.describe()]
    read = next(t for t in tools if t.name == "read")
    assert read.input_schema["properties"]["start"] == {"type": "integer", "minimum": 0}


async def test_calls_are_forwarded(daemon, paths, fake):
    async with shim(paths, "claude-code") as (mcp, _):
        result = await mcp.call_tool("read", {"format": "json", "document": "lo1"})
        assert not result.is_error
        assert [p["text"] for p in payload(result)["paragraphs"]] == ["Intro", "Body text."]

        fake.user_set_tracking("native-a", False)
        result = await mcp.call_tool("get_track_changes", {})
        assert payload(result) == {"document": "lo1", "track_changes": False}


async def test_structured_errors_reach_the_agent(daemon, paths):
    async with shim(paths, "claude-code") as (mcp, _):
        result = await mcp.call_tool("read", {"document": "nope"})
        assert result.is_error
        assert payload(result)["code"] == "DOCUMENT_NOT_FOUND"
        bad = await mcp.call_tool("read", {"start": -1})
        assert bad.is_error


async def test_duplicate_client_names_get_separate_uuids(daemon, paths):
    async with shim(paths, "claude-code") as (a, da), shim(paths, "claude-code") as (b, db):
        await a.list_tools()
        await b.list_tools()
        assert da.session_id != db.session_id
        assert {s.id: s.name for s in daemon.sessions.values()} == {
            da.session_id: "claude-code",
            db.session_id: "claude-code",
        }


async def test_missing_client_name_displays_as_agent(daemon, paths):
    assert client_name(SimpleNamespace()) is None
    assert client_name(SimpleNamespace(session=SimpleNamespace(client_params=None), meta=None)) is None
    meta = {"io.modelcontextprotocol/clientInfo": {"name": "from-meta"}}
    assert client_name(SimpleNamespace(meta=meta)) == "from-meta"
    async with shim(paths, "") as (mcp, dc):
        await mcp.list_tools()
        assert daemon.sessions[dc.session_id].name == "Agent"


async def test_disconnect_removes_only_that_session(daemon, paths):
    async with shim(paths, "stays") as (a, da):
        async with shim(paths, "leaves") as (b, _):
            await a.list_tools()
            await b.list_tools()
            assert len(daemon.sessions) == 2
        await wait_until(lambda: list(daemon.sessions) == [da.session_id])
        assert not (await a.call_tool("list_documents", {})).is_error
    await wait_until(lambda: not daemon.sessions)


async def test_session_survives_daemon_restart(paths, fake):
    first = Daemon(paths, [fake])
    await first.start()
    async with shim(paths, "claude-code") as (mcp, dc):
        await mcp.list_tools()
        await first.close()
        await wait_until(lambda: not dc.connected)

        down = await mcp.call_tool("list_documents", {})
        assert down.is_error and payload(down)["code"] == "DAEMON_UNAVAILABLE"

        second = Daemon(paths, [fake])
        await second.start()
        try:
            up = await mcp.call_tool("list_documents", {})
            assert not up.is_error
            assert list(second.sessions) == [dc.session_id]  # same UUID, re-registered
            assert second.sessions[dc.session_id].name == "claude-code"
        finally:
            await dc.close()
            await second.close()


async def test_no_daemon_without_spawn(paths):
    dc = DaemonClient(paths, spawn=False)
    try:
        await dc.connect()
    except DaemonUnavailable:
        pass
    else:
        raise AssertionError("expected DaemonUnavailable")
