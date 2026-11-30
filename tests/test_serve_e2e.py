"""A2 acceptance with real processes: two `serve` shims started at the same
moment over stdio share one auto-started daemon.

The daemon is detached from the shims, so the test stops it by pid at the end
(its idle timer would only end it after ten minutes).
"""

import asyncio
import json
import os
import signal
import subprocess
import sys

import mcp_types as types
from mcp import Client, StdioServerParameters

from .conftest import RawClient, wait_until


def daemon_pids(paths) -> list[int]:
    out = subprocess.run(["ps", "-ax", "-o", "pid=,command="], capture_output=True, text=True, check=True).stdout
    return [
        int(line.split(None, 1)[0])
        for line in out.splitlines()
        if "daemon run" in line and str(paths.dir) in line
    ]


class Agent:
    """One agent process tree: an MCP client that launches its own `serve` shim.

    Each runs in its own task, because anyio contexts must be entered and
    exited by the same task.
    """

    def __init__(self, params, info):
        self.params, self.info = params, info
        self.ready = asyncio.Event()
        self.leave = asyncio.Event()
        self.client = None
        self.task = asyncio.create_task(self._run())

    async def _run(self):
        async with Client(self.params, client_info=self.info) as client:
            self.client = client
            self.ready.set()
            await self.leave.wait()

    async def started(self):
        await asyncio.wait_for(
            asyncio.wait([asyncio.ensure_future(self.ready.wait()), self.task],
                         return_when=asyncio.FIRST_COMPLETED),
            30,
        )
        if self.task.done():
            self.task.result()  # raise the startup error
        return self.client

    async def stop(self):
        self.leave.set()
        await asyncio.wait_for(self.task, 10)


async def test_two_shims_start_one_daemon(paths):
    params = StdioServerParameters(
        command=sys.executable,
        args=["-m", "cb_live_office_mcp_server", "serve"],
        env={"CB_LIVE_OFFICE_RUNTIME_DIR": str(paths.dir), "CB_LIVE_OFFICE_FAKE": "1",
             "CB_LIVE_OFFICE_WORD": "0"},
    )
    info = types.Implementation(name="claude-code", version="1")
    assert not paths.socket.exists()
    agent_a, agent_b = Agent(params, info), Agent(params, info)  # launched together
    try:
        a, b = await agent_a.started(), await agent_b.started()
        tools_a, tools_b = await asyncio.gather(a.list_tools(), b.list_tools())
        assert [t.name for t in tools_a.tools] == ["list_documents", "get_outline", "read", "find", "get_selection", "get_track_changes", "replace_text", "replace_selection", "insert_paragraphs", "delete_paragraphs", "set_style", "set_link", "list_comments", "add_comment", "resolve_comment", "wait_for_comments"]
        assert tools_a.tools == tools_b.tools

        # Both may have spawned a daemon; exactly one survives and owns the lock.
        loop = asyncio.get_running_loop()
        deadline = loop.time() + 5
        while len(pids := daemon_pids(paths)) != 1 and loop.time() < deadline:
            await asyncio.sleep(0.05)
        assert len(pids) == 1, pids
        assert int(paths.lock.read_text()) == pids[0]

        result = await b.call_tool("read", {"format": "json", "document": "fake1", "start": 1, "end": 2})
        assert json.loads(result.content[0].text)["paragraphs"][0]["text"] == "First paragraph."

        raw = await RawClient.open(paths)
        assert (await raw.call("ping"))["result"]["pid"] == pids[0]
        sessions = (await raw.call("sessions"))["result"]
        assert [s["name"] for s in sessions] == ["claude-code", "claude-code"]
        assert len({s["id"] for s in sessions}) == 2

        # Agent A exits: only its session goes, the daemon and B stay.
        await agent_a.stop()
        for _ in range(100):
            remaining = (await raw.call("sessions"))["result"]
            if len(remaining) == 1:
                break
            await asyncio.sleep(0.05)
        assert len(remaining) == 1
        assert daemon_pids(paths) == pids
        assert not (await b.call_tool("list_documents", {})).is_error
        await raw.close()
    finally:
        for agent in (agent_a, agent_b):
            if not agent.task.done():
                await agent.stop()
        for pid in daemon_pids(paths):
            os.kill(pid, signal.SIGTERM)
        await wait_until(lambda: not daemon_pids(paths) and not paths.socket.exists())
