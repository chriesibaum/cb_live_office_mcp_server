"""B7: list_comments and add_comment through the tools and the fake editor, plus the shared wire format.

The live editors' halves are tested in test_b7_word.py, test_b7_writer.py,
addin/test/comments.test.mjs and live in test_writer_live.py /
tests/manual/word_b7_live.py.
"""

from __future__ import annotations

import asyncio

import pytest

from cb_live_office_mcp_server.backend import add_comment_outcome, add_comment_params, comments_outcome
from cb_live_office_mcp_server.errors import ErrorCode, InvalidRequest, OfficeError
from cb_live_office_mcp_server.fake import FAKE_USER, FakeBackend
from cb_live_office_mcp_server.model import (
    AgentSettings,
    ParagraphTarget,
    SelectionTarget,
    TextTarget,
    agent_comment_text,
    paragraph_hash,
)
from cb_live_office_mcp_server.registry import DocumentRegistry
from cb_live_office_mcp_server.tools import ToolSet

DOC = ["Title", "The cat sat.", "The cat ran.", "End."]


@pytest.fixture
def fake():
    b = FakeBackend()
    b.add_document("d", "Doc", list(DOC), track_changes=False)
    return b


@pytest.fixture
def tools(fake):
    return ToolSet(DocumentRegistry([fake]))


async def error(coro) -> OfficeError:
    with pytest.raises(OfficeError) as info:
        await coro
    return info.value


# --- list_comments -------------------------------------------------------------------


async def test_list_returns_author_anchor_replies_and_resolved(fake, tools):
    fake.user_comment("d", 2, "Why ran?", author="Susan", anchor="ran", replies=[("Tom", "Agreed.")])
    fake.user_comment("d", 1, "Done.", author="Tom", resolved=True)
    r = await tools.call("list_comments", {})
    assert r["document"] == "fake1"
    first, second = r["comments"]  # document order, not creation order
    assert (first["author"], first["text"], first["anchor_text"], first["resolved"], first["paragraph"]) == (
        "Tom", "Done.", "The cat sat.", True, 1)
    assert (second["author"], second["anchor_text"], second["resolved"]) == ("Susan", "ran", False)
    assert [(x["author"], x["text"], x["parent_id"]) for x in second["replies"]] == [("Tom", "Agreed.", second["id"])]


async def test_list_is_read_only_and_empty_without_comments(fake, tools):
    assert (await tools.call("list_comments", {}))["comments"] == []
    assert fake.docs["d"].texts == DOC and fake.edits_started == 0


# --- add_comment -----------------------------------------------------------------------


async def test_add_on_text_starts_with_the_label(fake, tools):
    r = await tools.call("add_comment", {"text": "Check this.", "anchor": "cat", "occurrence": 2})
    assert r["text"] == "[Calvin & Hobbes] Check this."
    assert (r["anchor_text"], r["paragraph"], r["author"]) == ("cat", 2, FAKE_USER)  # the editor's author (F13)
    listed = (await tools.call("list_comments", {}))["comments"]
    assert [c["id"] for c in listed] == [r["id"]]
    assert fake.docs["d"].texts == DOC  # no text changed


async def test_custom_label_and_no_double_label(fake, tools):
    r = await tools.call("add_comment", {"text": "Hi.", "anchor": "End."}, AgentSettings("Hobbes"))
    assert r["text"] == "[Hobbes] Hi."
    r = await tools.call("add_comment", {"text": "[Hobbes] Already.", "anchor": "Title"}, AgentSettings("Hobbes"))
    assert r["text"] == "[Hobbes] Already."
    assert agent_comment_text("A", "[B] x") == "[A] [B] x"


async def test_add_on_a_checked_paragraph(fake, tools):
    r = await tools.call("add_comment", {"text": "Whole.", "paragraph": 3, "expect_hash": paragraph_hash("End.")})
    assert (r["anchor_text"], r["paragraph"]) == ("End.", 3)


async def test_marking_off_does_not_drop_the_label(fake, tools):
    """mark_edits governs edit markers only; comments are always labelled."""
    r = await tools.call("add_comment", {"text": "x", "anchor": "Title"}, AgentSettings(mark_edits="none"))
    assert r["text"] == "[Calvin & Hobbes] x"


async def test_conflicts_write_nothing(fake, tools):
    err = await error(tools.call("add_comment", {"text": "x", "anchor": "dog"}))
    assert err.code is ErrorCode.CONFLICT_NOT_FOUND
    err = await error(tools.call("add_comment", {"text": "x", "anchor": "cat"}))
    assert err.code is ErrorCode.AMBIGUOUS
    fake.user_set_text("d", 3, "End, changed.")
    err = await error(tools.call("add_comment", {"text": "x", "paragraph": 3, "expect_hash": paragraph_hash("End.")}))
    assert err.code is ErrorCode.CONFLICT_CHANGED
    assert fake.docs["d"].comments == []


async def test_bad_arguments(tools):
    for args in (
        {"anchor": "cat"},
        {"text": "", "anchor": "Title"},
        {"text": "   ", "anchor": "Title"},
        {"text": "a\fb", "anchor": "Title"},
        {"text": "x"},
        {"text": "x", "anchor": "Title", "paragraph": 0, "expect_hash": "abcd"},
        {"text": "x", "anchor": "Title", "expect_hash": "abcd"},
        {"text": "x", "paragraph": 0, "occurrence": 1, "expect_hash": "abcd"},
        {"text": "x", "paragraph": 0},
        {"text": "x" * 10_001, "anchor": "Title"},
        {"text": "x", "anchor": "Title", "reply_to": "c1"},  # one of anchor/paragraph/reply_to
    ):
        with pytest.raises(InvalidRequest):
            await tools.call("add_comment", args)


async def test_multiline_comment_text_is_allowed(fake, tools):
    r = await tools.call("add_comment", {"text": "Line one.\nLine two.", "anchor": "Title"})
    assert r["text"] == "[Calvin & Hobbes] Line one.\nLine two."


async def test_add_waits_for_its_turn_and_resolves_then(fake, tools):
    """Like an edit, the anchor is found when the call runs, not when it arrives."""
    async with tools.edits.turn("fake1"):
        queued = asyncio.create_task(tools.call("add_comment", {"text": "x", "anchor": "sat"}))
        await asyncio.sleep(0.05)
        assert not queued.done()
        fake.user_set_text("d", 1, "The cat stood.")
    err = await error(queued)
    assert err.code is ErrorCode.CONFLICT_NOT_FOUND


# --- wire format ------------------------------------------------------------------------


def test_wire_params_and_refusals():
    t = TextTarget("cat", occurrence=2)
    assert add_comment_params(t, "[A] x", None, "A") == {
        "target": {"type": "text", "text": "cat", "occurrence": 2}, "text": "[A] x", "label": "A"}
    with pytest.raises(OfficeError) as e:
        add_comment_params(SelectionTarget(), "x", None, None)
    assert e.value.code is ErrorCode.UNSUPPORTED
    # B8: a reply carries its parent instead of a target.
    assert add_comment_params(None, "x", "c1", "A") == {"reply_to": "c1", "text": "x", "label": "A"}


def test_outcomes():
    wire = {"id": "c1", "author": "Susan", "text": "Hi", "anchor_text": "cat", "resolved": True, "paragraph": 2,
            "date": "2026-01-02T03:00:00", "replies": [{"id": "c2", "author": "Tom", "text": "Yo"}]}
    [c] = comments_outcome({"comments": [wire]})
    assert c.to_dict() == {**wire, "replies": [{"id": "c2", "author": "Tom", "text": "Yo", "anchor_text": "",
                                                "resolved": False, "replies": [], "parent_id": "c1"}]}
    target = ParagraphTarget(1, "abcd")
    assert add_comment_outcome(target, {"status": "ok", "comment": wire}).id == "c1"
    cases = (
        (TextTarget("cat"), {"status": "no_match", "matches": [[1, 4, 7], [2, 4, 7]]}, ErrorCode.AMBIGUOUS),
        (TextTarget("dog"), {"status": "no_match", "matches": []}, ErrorCode.CONFLICT_NOT_FOUND),
        (target, {"status": "changed", "current_hash": "ffff"}, ErrorCode.CONFLICT_CHANGED),
        (target, {"status": "unmappable", "reason": "a field"}, ErrorCode.UNSUPPORTED),
    )
    for tgt, answer, code in cases:
        with pytest.raises(OfficeError) as e:
            add_comment_outcome(tgt, answer)
        assert e.value.code is code
    for bad in ({"status": "weird"}, {"comments": "x"}, None):
        with pytest.raises(ValueError):
            add_comment_outcome(target, bad) if bad is None or "status" in bad else comments_outcome(bad)
