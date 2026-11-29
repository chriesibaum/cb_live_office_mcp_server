"""B8: add_comment(reply_to) and resolve_comment through the tools and the fake editor, plus the wire format.

The live editors' halves are tested in test_b8_word.py, test_b8_writer.py,
addin/test/replies.test.mjs and live in test_writer_live.py /
tests/manual/word_b8_live.py.
"""

from __future__ import annotations

import asyncio

import pytest

from cb_live_office_mcp_server.backend import add_comment_outcome, resolve_comment_outcome, resolve_comment_params
from cb_live_office_mcp_server.errors import ErrorCode, InvalidRequest, OfficeError
from cb_live_office_mcp_server.fake import FAKE_CAPABILITIES, FAKE_USER, FakeBackend
from cb_live_office_mcp_server.model import AgentSettings, Capability
from cb_live_office_mcp_server.registry import DocumentRegistry
from cb_live_office_mcp_server.tools import ToolSet

DOC = ["Title", "The cat sat.", "The cat ran.", "End."]


def make(capabilities=FAKE_CAPABILITIES):
    b = FakeBackend(capabilities=capabilities)
    b.add_document("d", "Doc", list(DOC), track_changes=False)
    return b, ToolSet(DocumentRegistry([b]))


@pytest.fixture
def fake_tools():
    return make()


async def error(coro) -> OfficeError:
    with pytest.raises(OfficeError) as info:
        await coro
    return info.value


async def listed(tools):
    return (await tools.call("list_comments", {}))["comments"]


# --- replies ---------------------------------------------------------------------------


async def test_reply_belongs_to_the_original_thread(fake_tools):
    fake, tools = fake_tools
    c = fake.user_comment("d", 1, "Why?", author="Susan", replies=[("Tom", "Because.")])
    r = await tools.call("add_comment", {"text": "Agreed.", "reply_to": c.id}, AgentSettings("Hobbes"))
    assert (r["document"], r["text"], r["parent_id"], r["author"]) == ("fake1", "[Hobbes] Agreed.", c.id, FAKE_USER)
    [top] = await listed(tools)  # no new top-level comment
    assert top["id"] == c.id
    assert [(x["author"], x["text"]) for x in top["replies"]] == [("Tom", "Because."), (FAKE_USER, "[Hobbes] Agreed.")]
    assert fake.docs["d"].texts == DOC


async def test_reply_to_a_reply_joins_the_root_thread(fake_tools):
    fake, tools = fake_tools
    c = fake.user_comment("d", 2, "Why?", replies=[("Tom", "Because.")])
    r = await tools.call("add_comment", {"text": "x", "reply_to": c.replies[0].id})
    assert r["parent_id"] == c.id
    [top] = await listed(tools)
    assert len(top["replies"]) == 2


async def test_unknown_reply_target_writes_nothing(fake_tools):
    fake, tools = fake_tools
    fake.user_comment("d", 1, "Why?")
    err = await error(tools.call("add_comment", {"text": "x", "reply_to": "nope"}))
    assert err.code is ErrorCode.CONFLICT_NOT_FOUND and "list_comments" in err.hint
    [top] = await listed(tools)
    assert top["replies"] == []


async def test_reply_takes_no_anchor(fake_tools):
    _, tools = fake_tools
    for args in ({"text": "x", "reply_to": "c1", "paragraph": 0, "expect_hash": "abcd"},
                 {"text": "x", "reply_to": "c1", "occurrence": 1},
                 {"text": "x", "reply_to": ""}):
        with pytest.raises(InvalidRequest):
            await tools.call("add_comment", args)


# --- resolution ------------------------------------------------------------------------


async def test_resolve_updates_only_that_comment(fake_tools):
    fake, tools = fake_tools
    a = fake.user_comment("d", 1, "One")
    b = fake.user_comment("d", 2, "Two")
    r = await tools.call("resolve_comment", {"comment_id": a.id})
    assert r == {"document": "fake1", "id": a.id, "resolved": True}
    state = {c["id"]: c["resolved"] for c in await listed(tools)}
    assert state == {a.id: True, b.id: False}
    r = await tools.call("resolve_comment", {"comment_id": a.id, "resolved": False})
    assert r["resolved"] is False
    assert not any(c["resolved"] for c in await listed(tools))


async def test_resolve_keeps_replies(fake_tools):
    fake, tools = fake_tools
    c = fake.user_comment("d", 1, "Why?", replies=[("Tom", "Because.")])
    await tools.call("resolve_comment", {"comment_id": c.id})
    [top] = await listed(tools)
    assert top["resolved"] and len(top["replies"]) == 1


async def test_resolve_refusals_write_nothing(fake_tools):
    fake, tools = fake_tools
    c = fake.user_comment("d", 1, "Why?", replies=[("Tom", "Because.")])
    assert (await error(tools.call("resolve_comment", {"comment_id": "nope"}))).code is ErrorCode.CONFLICT_NOT_FOUND
    err = await error(tools.call("resolve_comment", {"comment_id": c.replies[0].id}))
    assert err.code is ErrorCode.UNSUPPORTED and c.id in err.hint
    assert not (await listed(tools))[0]["resolved"]
    for args in ({}, {"comment_id": ""}, {"comment_id": c.id, "resolved": "yes"}):
        with pytest.raises(InvalidRequest):
            await tools.call("resolve_comment", args)


# --- editors without the capability (D31) ----------------------------------------------


async def test_unsupported_reply_does_not_create_a_separate_comment():
    fake, tools = make(FAKE_CAPABILITIES - {Capability.COMMENT_REPLIES})
    c = fake.user_comment("d", 1, "Why?")
    assert (await error(tools.call("add_comment", {"text": "x", "reply_to": c.id}))).code is ErrorCode.UNSUPPORTED
    [top] = await listed(tools)
    assert top["replies"] == [] and fake.edits_started == 0


async def test_unsupported_resolve_does_not_report_success():
    fake, tools = make(FAKE_CAPABILITIES - {Capability.COMMENT_RESOLVE})
    c = fake.user_comment("d", 1, "Why?")
    assert (await error(tools.call("resolve_comment", {"comment_id": c.id}))).code is ErrorCode.UNSUPPORTED
    assert not (await listed(tools))[0]["resolved"] and fake.edits_started == 0


# --- edit queue ------------------------------------------------------------------------


async def test_reply_and_resolve_wait_for_their_turn(fake_tools):
    fake, tools = fake_tools
    c = fake.user_comment("d", 1, "Why?")
    async with tools.edits.turn("fake1"):
        reply = asyncio.create_task(tools.call("add_comment", {"text": "x", "reply_to": c.id}))
        resolve = asyncio.create_task(tools.call("resolve_comment", {"comment_id": c.id}))
        await asyncio.sleep(0.05)
        assert fake.edits_started == 0 and not reply.done() and not resolve.done()
    await asyncio.gather(reply, resolve)
    [top] = await listed(tools)
    assert top["resolved"] and len(top["replies"]) == 1


# --- wire format -----------------------------------------------------------------------


def test_wire_outcomes():
    assert resolve_comment_params("c1", False, "A") == {"comment_id": "c1", "resolved": False, "label": "A"}
    reply = {"id": "r1", "author": "Word User", "text": "[A] x", "anchor_text": "", "resolved": False,
             "paragraph": 1, "date": None, "replies": [], "parent_id": "c1"}
    assert add_comment_outcome(None, {"status": "ok", "comment": reply}).parent_id == "c1"
    top = {"id": "c1", "author": "Susan", "text": "Why?", "anchor_text": "cat", "resolved": True, "replies": []}
    assert resolve_comment_outcome({"status": "ok", "comment": top}).resolved is True
    for fn, answer, code in (
        (lambda a: add_comment_outcome(None, a), {"status": "not_found", "id": "c9"}, ErrorCode.CONFLICT_NOT_FOUND),
        (lambda a: add_comment_outcome(None, a), {"status": "unmappable", "reason": "no name"}, ErrorCode.UNSUPPORTED),
        (resolve_comment_outcome, {"status": "not_found", "id": "c9"}, ErrorCode.CONFLICT_NOT_FOUND),
        (resolve_comment_outcome, {"status": "is_reply", "root": "c1"}, ErrorCode.UNSUPPORTED),
    ):
        with pytest.raises(OfficeError) as e:
            fn(answer)
        assert e.value.code is code
    for bad in (None, {"status": "weird"}):
        with pytest.raises(ValueError):
            resolve_comment_outcome(bad)
