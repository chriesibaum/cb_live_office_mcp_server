"""B9: wait_for_comments, the daemon polling the editor for new mentions of the agent label.

Editor-independent: the daemon polls `Backend.list_comments`, which B7/B8
already test against Word and Writer. Here the fake editor plays the user.
"""

from __future__ import annotations

import asyncio
import dataclasses
import itertools
import json
import uuid

import pytest

from cb_live_office_mcp_server import tools as tools_mod
from cb_live_office_mcp_server.errors import ErrorCode, InvalidRequest, OfficeError
from cb_live_office_mcp_server.fake import FAKE_CAPABILITIES, FakeBackend
from cb_live_office_mcp_server.model import AgentSettings, Capability
from cb_live_office_mcp_server.registry import DocumentRegistry
from cb_live_office_mcp_server.tools import ToolSet, mentions

from .conftest import RawClient

DOC = ["Title", "The cat sat.", "The cat ran.", "End."]
POLL = 0.01
HOBBES = AgentSettings("Hobbes")


def make(capabilities=FAKE_CAPABILITIES):
    b = FakeBackend(capabilities=capabilities)
    b.add_document("d", "Doc", list(DOC), track_changes=False)
    return b, ToolSet(DocumentRegistry([b]), poll_interval=POLL)


@pytest.fixture
def fake_tools():
    return make()


def start_wait(tools, settings=HOBBES, **args):
    return asyncio.create_task(tools.call("wait_for_comments", args, settings))


async def polls(n=5):
    """Let the waiter poll a few times."""
    await asyncio.sleep(POLL * n)


def test_mention_match():
    assert mentions("hey @hobbes, look", "Hobbes")
    assert mentions("@Calvin & Hobbes please", "Calvin & Hobbes")
    assert not mentions("Hobbes, look", "Hobbes")
    assert not mentions("@Calvin please", "Calvin & Hobbes")


async def test_existing_mention_does_not_wake(fake_tools):
    fake, tools = fake_tools
    fake.user_comment("d", 1, "@Hobbes fix this", author="Susan")
    r = await tools.call("wait_for_comments", {"timeout": 0.1}, HOBBES)
    assert r == {"document": "fake1", "timed_out": True, "comments": []}


async def test_unrelated_comment_does_not_wake_but_a_new_mention_does(fake_tools):
    fake, tools = fake_tools
    old = fake.user_comment("d", 1, "@Hobbes old request", author="Susan")
    waiter = start_wait(tools, timeout=5)
    await polls()
    fake.user_comment("d", 2, "Nice sentence.", author="Susan")
    fake.user_comment("d", 2, "@Calvin your turn", author="Susan")  # another label
    await polls()
    assert not waiter.done()
    new = fake.user_comment("d", 2, "Please shorten this, @hobbes.", author="Susan")
    r = await asyncio.wait_for(waiter, 1)
    assert r["timed_out"] is False
    assert [c["id"] for c in r["comments"]] == [new.id] != [old.id]
    [c] = r["comments"]
    assert (c["author"], c["text"], c["anchor_text"], c["paragraph"]) == (
        "Susan", "Please shorten this, @hobbes.", "The cat ran.", 2
    )


async def test_new_reply_with_mention_wakes(fake_tools):
    fake, tools = fake_tools
    top = fake.user_comment("d", 1, "Why?", author="Susan", replies=[("Tom", "Because, @Hobbes.")])
    waiter = start_wait(tools, timeout=5)
    await polls()
    d = fake.docs["d"]
    reply = dataclasses.replace(top.replies[0], id="r-new", author="Susan", text="@Hobbes what do you think?")
    d.comments[0] = dataclasses.replace(top, replies=(*top.replies, reply))
    r = await asyncio.wait_for(waiter, 1)
    assert r["comments"] == [
        {
            "id": "r-new",
            "author": "Susan",
            "text": "@Hobbes what do you think?",
            "anchor_text": "The cat sat.",
            "resolved": False,
            "parent_id": top.id,
            "paragraph": 1,
            "thread_resolved": False,
        }
    ]


async def test_comment_edited_to_mention_wakes(fake_tools):
    fake, tools = fake_tools
    c = fake.user_comment("d", 1, "Hmm.", author="Susan")
    waiter = start_wait(tools, timeout=5)
    await polls()
    fake.docs["d"].comments[0] = dataclasses.replace(c, text="Hmm. @Hobbes?")
    r = await asyncio.wait_for(waiter, 1)
    assert [x["id"] for x in r["comments"]] == [c.id]


async def test_agents_own_comment_does_not_wake(fake_tools):
    fake, tools = fake_tools
    waiter = start_wait(tools, timeout=5)
    await polls()
    await tools.call("add_comment", {"text": "Done, @Hobbes signing off.", "anchor": "sat"}, HOBBES)
    await polls()
    assert not waiter.done()
    waiter.cancel()


async def test_label_is_the_sessions(fake_tools):
    fake, tools = fake_tools
    default = start_wait(tools, AgentSettings(), timeout=5)  # Calvin & Hobbes
    hobbes = start_wait(tools, HOBBES, timeout=5)
    await polls()
    fake.user_comment("d", 1, "@Calvin & Hobbes look", author="Susan")
    r = await asyncio.wait_for(default, 1)
    assert r["comments"][0]["text"] == "@Calvin & Hobbes look"
    await polls()
    assert not hobbes.done()  # "@Calvin & Hobbes" does not contain "@Hobbes"
    hobbes.cancel()


async def test_several_new_mentions_come_together(fake_tools):
    fake, tools = fake_tools
    waiter = start_wait(tools, timeout=5)
    await polls()
    # Both appear between two polls.
    fake.user_comment("d", 3, "@Hobbes b", author="Susan")
    fake.user_comment("d", 1, "@Hobbes a", author="Tom")
    r = await asyncio.wait_for(waiter, 1)
    assert [c["text"] for c in r["comments"]] == ["@Hobbes a", "@Hobbes b"]  # document order


# --- timeout ---------------------------------------------------------------------------


class _Clock:
    """Virtual time for tools' asyncio: sleep advances it instantly."""

    def __init__(self):
        self.now = 0.0
        self.sleeps: list[float] = []

    def get_running_loop(self):
        return self

    def time(self):
        return self.now

    async def sleep(self, delay):
        self.sleeps.append(delay)
        self.now += delay
        await asyncio.sleep(0)


async def test_default_timeout_is_five_minutes(monkeypatch):
    fake, _ = make()
    tools = ToolSet(DocumentRegistry([fake]), poll_interval=70)
    clock = _Clock()
    monkeypatch.setattr(tools_mod, "asyncio", clock)
    r = await tools.call("wait_for_comments", {}, HOBBES)
    assert r["timed_out"] is True
    assert clock.now == 300 and clock.sleeps == [70, 70, 70, 70, 20]
    schema = next(t for t in tools.describe() if t["name"] == "wait_for_comments")["inputSchema"]
    assert schema["properties"]["timeout"]["default"] == 300


async def test_custom_timeout(monkeypatch):
    fake, _ = make()
    tools = ToolSet(DocumentRegistry([fake]), poll_interval=2)
    clock = _Clock()
    monkeypatch.setattr(tools_mod, "asyncio", clock)
    r = await tools.call("wait_for_comments", {"timeout": 5.5}, HOBBES)
    assert r["timed_out"] is True and clock.now == 5.5 and len(clock.sleeps) == 3


async def test_mention_in_the_last_poll_is_not_lost(monkeypatch):
    fake, _ = make()
    tools = ToolSet(DocumentRegistry([fake]), poll_interval=2)
    clock = _Clock()

    async def sleep(delay):
        await _Clock.sleep(clock, delay)
        if clock.now >= 4:
            fake.user_comment("d", 1, "@Hobbes now", author="Susan")

    clock.sleep = sleep
    monkeypatch.setattr(tools_mod, "asyncio", clock)
    r = await tools.call("wait_for_comments", {"timeout": 4}, HOBBES)
    assert r["timed_out"] is False and r["comments"][0]["text"] == "@Hobbes now"


@pytest.mark.parametrize("bad", [0, -1, 3601, True, "60", None])
async def test_bad_timeout(fake_tools, bad):
    _, tools = fake_tools
    with pytest.raises(InvalidRequest):
        await tools.call("wait_for_comments", {"timeout": bad})


# --- waiting does not block edits ------------------------------------------------------


async def test_waiting_does_not_block_edits(fake_tools):
    fake, tools = fake_tools
    waiter = start_wait(tools, timeout=5)
    await polls()
    r = await asyncio.wait_for(tools.call("replace_text", {"old": "sat", "new": "lay", "track": False}), 1)
    assert r["old_text"] == "sat"
    await asyncio.wait_for(tools.call("add_comment", {"text": "x", "anchor": "ran"}, HOBBES), 1)
    assert not waiter.done()
    fake.user_comment("d", 1, "@Hobbes thanks", author="Susan")
    assert (await asyncio.wait_for(waiter, 1))["comments"][0]["text"] == "@Hobbes thanks"


async def test_a_queued_edit_does_not_block_waiting(fake_tools):
    fake, tools = fake_tools
    async with tools.edits.turn("fake1"):  # another agent's edit is running
        waiter = start_wait(tools, timeout=5)
        await polls()
        fake.user_comment("d", 1, "@Hobbes hi", author="Susan")
        assert (await asyncio.wait_for(waiter, 1))["timed_out"] is False


# --- editor states ---------------------------------------------------------------------


async def test_busy_editor_is_retried(fake_tools):
    fake, tools = fake_tools
    waiter = start_wait(tools, timeout=5)
    await polls()
    fake.busy = True
    await polls()
    assert not waiter.done()
    fake.busy = False
    fake.user_comment("d", 1, "@Hobbes after the dialog", author="Susan")
    assert (await asyncio.wait_for(waiter, 1))["timed_out"] is False


async def test_closed_document_fails_the_wait(fake_tools):
    fake, tools = fake_tools
    waiter = start_wait(tools, timeout=5)
    await polls()
    fake.user_close("d")
    with pytest.raises(OfficeError) as info:
        await asyncio.wait_for(waiter, 1)
    assert info.value.code == ErrorCode.DOCUMENT_NOT_FOUND


async def test_editor_without_comments_is_unsupported():
    _, tools = make(FAKE_CAPABILITIES - {Capability.COMMENTS})
    with pytest.raises(OfficeError) as info:
        await tools.call("wait_for_comments", {"timeout": 5})
    assert info.value.code == ErrorCode.UNSUPPORTED


# --- through the daemon socket ---------------------------------------------------------


async def test_daemon_serves_edits_while_a_session_waits(daemon, paths, fake):
    daemon.tools.poll_interval = POLL
    c = await RawClient.open(paths)
    assert (await c.call("hello", {"session": str(uuid.uuid4()), "name": "agent"}))["ok"]
    names = [t["name"] for t in (await c.call("list_tools"))["result"]]
    assert names[-1] == "wait_for_comments"

    ids = itertools.count(100)

    async def send(name, arguments):
        rid = next(ids)
        c.writer.write(json.dumps({"id": rid, "method": "call_tool",
                                   "params": {"name": name, "arguments": arguments}}).encode() + b"\n")
        await c.writer.drain()
        return rid

    async def reply():
        return json.loads(await asyncio.wait_for(c.reader.readline(), 5))

    wait_id = await send("wait_for_comments", {"timeout": 5})
    await polls()
    edit_id = await send("replace_text", {"old": "Body", "new": "Main"})  # same connection, same document
    first = await reply()
    assert first["id"] == edit_id and first["result"]["old_text"] == "Body"
    fake.user_comment("native-a", 1, "@Calvin & Hobbes check this", author="Susan")
    second = await reply()
    assert second["id"] == wait_id
    assert second["result"]["document"] == "lo1"
    assert [x["text"] for x in second["result"]["comments"]] == ["@Calvin & Hobbes check this"]
    await c.close()
