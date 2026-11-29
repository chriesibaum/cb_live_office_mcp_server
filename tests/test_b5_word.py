"""B5 through the Word bridge: the daemon sends blocks and the anchor, the pane answers.

The pane's half (anchor check, styles, lists, runs, one write sync, format
reads) is tested in addin/test/insert.test.mjs; here a fake pane over real
TLS/WSS answers.
"""

from __future__ import annotations

import asyncio

import pytest

from cb_live_office_mcp_server.errors import ErrorCode, OfficeError
from cb_live_office_mcp_server.model import AgentSettings, paragraph_hash

from .test_word import backend, cert_paths, client_ssl, connected, pane_factory, tools  # noqa: F401

OK = {"status": "ok", "tracked": True, "marker_id": "C4", "paragraphs": [
    {"index": 1, "text": "Steps for every step", "style": "Normal", "level": 0, "id": "ID-7",
     "runs": [{"text": "Steps for ", "bold": False, "italic": False},
              {"text": "every", "bold": True, "italic": False},
              {"text": " step", "bold": False, "italic": False}]},
    {"index": 2, "text": "first", "style": "List Paragraph", "level": 0, "id": "ID-8",
     "list": {"kind": "bullet", "level": 1}},
]}


async def test_sends_anchor_blocks_and_marker_and_returns_the_inserted_paragraphs(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["insert_paragraphs"] = OK
    r = await tools.call("insert_paragraphs", {"content": "Steps for **every** step\n- first", "text": "Title"},
                         AgentSettings("Hobbes"))
    sent = pane.params[pane.calls.index("insert_paragraphs")]
    assert sent == {
        "anchor": {"type": "text", "text": "Title"}, "where": "after", "track": True,
        "marker": "[Hobbes] edited", "label": "Hobbes",
        "blocks": [
            {"text": "Steps for every step", "level": 0, "list": None, "runs": OK["paragraphs"][0]["runs"]},
            {"text": "first", "level": 0, "list": {"kind": "bullet", "level": 1},
             "runs": [{"text": "first", "bold": False, "italic": False}]},
        ],
    }
    assert r["marker_comment_id"] == "C4" and r["old_text"] == ""
    assert [p["hash"] for p in r["paragraphs"]] == [paragraph_hash("Steps for every step"), paragraph_hash("first")]
    assert r["paragraphs"][1]["list"] == {"kind": "bullet", "level": 1}


async def test_heading_anchor_becomes_a_checked_paragraph_target(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["insert_paragraphs"] = OK
    await tools.call("insert_paragraphs", {"content": "x", "heading": "Title", "position": "before"})
    sent = pane.params[pane.calls.index("insert_paragraphs")]
    assert sent["anchor"] == {"type": "paragraph", "paragraph": 0, "expect_hash": paragraph_hash("Title"), "id": "ID-1"}
    assert sent["where"] == "before"


@pytest.mark.parametrize(
    "answer, code",
    [
        ({"status": "tracking_off"}, ErrorCode.TRACKING_OFF),
        ({"status": "no_match", "matches": []}, ErrorCode.CONFLICT_NOT_FOUND),
        ({"status": "no_match", "matches": [[0, 0, 1], [1, 0, 1]]}, ErrorCode.AMBIGUOUS),
        ({"status": "unmappable", "reason": "the anchor paragraph is in a table"}, ErrorCode.UNSUPPORTED),
    ],
)
async def test_pane_refusals_become_structured_errors(pane_factory, tools, answer, code):
    pane = await connected(pane_factory())
    pane.answers["insert_paragraphs"] = answer
    with pytest.raises(OfficeError) as e:
        await tools.call("insert_paragraphs", {"content": "x", "text": "T"})
    assert e.value.code is code


async def test_changed_paragraph_anchor(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["insert_paragraphs"] = {"status": "changed", "current_hash": "ffffffff"}
    with pytest.raises(OfficeError) as e:
        await tools.call("insert_paragraphs", {"content": "x", "paragraph": 1, "expect_hash": "abcd1234"})
    assert e.value.code is ErrorCode.CONFLICT_CHANGED


async def test_read_asks_the_pane_for_formats_and_navigation_does_not(pane_factory, tools):
    pane = await connected(pane_factory())
    await tools.call("read", {})
    await tools.call("get_outline", {})
    sent = [p for c, p in zip(pane.calls, pane.params) if c == "get_paragraphs"]
    assert sent == [{"start": 0, "end": None, "formats": True}, {"start": 0, "end": None}]


async def test_read_renders_lists_and_runs_from_the_pane(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["get_paragraphs"] = {"count": 2, "paragraphs": OK["paragraphs"]}
    out = await tools.call("read", {})
    assert out.splitlines()[1:] == [
        f"1 {paragraph_hash('Steps for every step')} | Steps for **every** step",
        f"2 {paragraph_hash('first')} | - first",
    ]


async def test_call_reaches_the_pane_only_when_its_turn_comes(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["insert_paragraphs"] = OK
    async with tools.edits.turn("w1"):
        queued = asyncio.create_task(tools.call("insert_paragraphs", {"content": "x", "text": "T"}))
        await asyncio.sleep(0.1)
        assert "insert_paragraphs" not in pane.calls and not queued.done()
    await queued
    assert pane.calls.count("insert_paragraphs") == 1
