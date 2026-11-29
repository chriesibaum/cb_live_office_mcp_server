"""B7 through the Word bridge: list_comments and add_comment between daemon and a fake pane.

The pane's half (comment loading, anchor resolution, one write sync) is
tested in addin/test/comments.test.mjs; here a fake pane over real TLS/WSS
answers.
"""

from __future__ import annotations

import asyncio

import pytest

from cb_live_office_mcp_server.errors import ErrorCode, OfficeError
from cb_live_office_mcp_server.model import AgentSettings, paragraph_hash

from .test_word import backend, cert_paths, client_ssl, connected, pane_factory, tools  # noqa: F401

LISTED = {"comments": [{
    "id": "C1", "author": "Susan", "text": "Why?", "anchor_text": "cat", "resolved": True, "paragraph": 1,
    "date": "2026-11-29T10:00:00.000Z",
    "replies": [{"id": "C1R1", "author": "Tom", "text": "Because.", "anchor_text": "", "resolved": False,
                 "paragraph": 1, "date": None, "replies": []}],
}]}
ADDED = {"status": "ok", "comment": {"id": "C7", "author": "Susan", "text": "[Hobbes] Look.", "anchor_text": "cat",
                                     "resolved": False, "paragraph": 1, "date": "2026-11-29T10:01:00.000Z",
                                     "replies": []}}


async def test_list_comments(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["list_comments"] = LISTED
    r = await tools.call("list_comments", {})
    [c] = r["comments"]
    assert r["document"] == "w1"
    assert (c["author"], c["anchor_text"], c["resolved"], c["paragraph"]) == ("Susan", "cat", True, 1)
    assert c["replies"][0] == {"id": "C1R1", "author": "Tom", "text": "Because.", "anchor_text": "",
                                    "resolved": False, "replies": [], "parent_id": "C1", "paragraph": 1}


async def test_add_comment_sends_labelled_text_and_anchor(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["add_comment"] = ADDED
    r = await tools.call("add_comment", {"text": "Look.", "anchor": "cat", "within_paragraph": 1},
                         AgentSettings("Hobbes"))
    assert pane.params[pane.calls.index("add_comment")] == {
        "target": {"type": "text", "text": "cat", "within_paragraph": 1}, "text": "[Hobbes] Look.", "label": "Hobbes",
    }
    assert r["document"] == "w1" and r["id"] == "C7" and r["author"] == "Susan"  # Word's author, untouched


async def test_add_comment_on_a_paragraph(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["add_comment"] = ADDED
    h = paragraph_hash("Body text.")
    await tools.call("add_comment", {"text": "x", "paragraph": 1, "expect_hash": h, "id": "ID-2"})
    assert pane.params[pane.calls.index("add_comment")]["target"] == {
        "type": "paragraph", "paragraph": 1, "expect_hash": h, "id": "ID-2"}


@pytest.mark.parametrize(
    "answer, code",
    [
        ({"status": "no_match", "matches": []}, ErrorCode.CONFLICT_NOT_FOUND),
        ({"status": "no_match", "matches": [[0, 0, 3], [1, 0, 3]]}, ErrorCode.AMBIGUOUS),
        ({"status": "unmappable", "reason": "the text spans a tracked deletion"}, ErrorCode.UNSUPPORTED),
    ],
)
async def test_pane_refusals_become_structured_errors(pane_factory, tools, answer, code):
    pane = await connected(pane_factory())
    pane.answers["add_comment"] = answer
    with pytest.raises(OfficeError) as e:
        await tools.call("add_comment", {"text": "x", "anchor": "cat"})
    assert e.value.code is code


async def test_changed_paragraph(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["add_comment"] = {"status": "changed", "current_hash": "ffffffff"}
    with pytest.raises(OfficeError) as e:
        await tools.call("add_comment", {"text": "x", "paragraph": 0, "expect_hash": "abcdabcd"})
    assert e.value.code is ErrorCode.CONFLICT_CHANGED


async def test_add_reaches_the_pane_only_when_its_turn_comes(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["add_comment"] = ADDED
    async with tools.edits.turn("w1"):
        queued = asyncio.create_task(tools.call("add_comment", {"text": "x", "anchor": "cat"}))
        await asyncio.sleep(0.1)
        assert "add_comment" not in pane.calls and not queued.done()
    await queued
    assert pane.calls.count("add_comment") == 1
