"""v0.2 gate against the fake backend: tool inventory, EDITOR_BUSY, no forbidden tool.

The same checks run against real Writer (`test_writer_live.py`, v0.2 gate
section) and Word (`tests/manual/word_v02_gate.py`).
"""

from __future__ import annotations

import uuid

import pytest

from cb_live_office_mcp_server.daemon import Daemon
from cb_live_office_mcp_server.fake import FakeBackend
from cb_live_office_mcp_server.model import Editor

from . import gate
from .conftest import RawClient


@pytest.fixture
async def gate_daemon(paths):
    fake = FakeBackend(Editor.WRITER)
    fake.add_document("k", "Gate", [("Intro", "Heading 1"), "Body text.", ("Next", "Heading 1"), "More text."],
                      track_changes=True)
    d = Daemon(paths, [fake])
    await d.start()
    yield d, fake
    await d.close()


def caller(daemon):
    async def call(name, args):
        return gate.json_of(await daemon.tools.call(name, args))
    return call


async def test_tool_list_is_the_spec_inventory_without_forbidden_tools(gate_daemon, paths):
    client = await RawClient.open(paths)
    assert (await client.call("hello", {"session": str(uuid.uuid4()), "name": "gate"}))["ok"]
    reply = await client.call("list_tools")
    names = [t["name"] for t in reply["result"]]
    await client.close()
    assert names == gate.TOOLS
    assert gate.forbidden(names) == []
    assert gate.forbidden(["save_document", "set_track_changes", "accept_revision", "reject_all"]) == [
        "save_document", "set_track_changes", "accept_revision", "reject_all"]


async def test_inventory_every_tool_works(gate_daemon):
    daemon, fake = gate_daemon

    async def select(paragraph, start, end):
        fake.user_select("k", paragraph, start, end)

    assert await gate.inventory(caller(daemon), "lo1", select) == []


async def test_busy_editor_gives_editor_busy_for_every_document_tool(gate_daemon):
    daemon, fake = gate_daemon
    call = caller(daemon)
    await call("list_documents", {})
    fake.busy = True
    assert await gate.busy(call, "lo1") == []
    fake.busy = False
    assert await gate.busy(call, "lo1") != []  # the probe itself is honest


async def test_latency_harness_on_the_50_page_document(paths):
    fake = FakeBackend(Editor.WRITER)
    fake.add_document("k", "Big", gate.big_document(), track_changes=True)
    d = Daemon(paths, [fake])
    await d.start()
    try:
        results = await gate.latency(caller(d), "lo1", runs=3)
    finally:
        await d.close()
    assert set(results) == {"read 20 paragraphs", "read section", "read whole document", "get_outline", "find",
                            "replace_text", "add_comment", "insert_paragraphs"}
    assert len(gate.big_document()) == 500 and sum(len(t.split()) for t, _ in gate.big_document()) > 24_000  # ~500 words a page
