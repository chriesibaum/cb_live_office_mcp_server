"""B6 through the Word bridge: the daemon sends the checked target, the pane answers.

The pane's half (target check, table refusal, style lookup, one write sync)
is tested in addin/test/paragraphs.test.mjs; here a fake pane over real
TLS/WSS answers.
"""

from __future__ import annotations

import asyncio

import pytest

from cb_live_office_mcp_server.errors import ErrorCode, OfficeError
from cb_live_office_mcp_server.model import AgentSettings, paragraph_hash

from .test_word import backend, cert_paths, client_ssl, connected, pane_factory, tools  # noqa: F401

H0, H1 = paragraph_hash("Title"), paragraph_hash("Body text.")
DELETED = {"status": "ok", "old_text": ["Title", "Body text."], "tracked": True, "marker_id": "C9"}
STYLED = {"status": "ok", "tracked": True, "marker_id": "C3", "old_styles": ["Normal"],
          "paragraphs": [{"index": 1, "text": "Body text.", "style": "Quote", "level": 0, "id": "ID-2"}]}


async def test_delete_sends_the_range_and_marker(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["delete_paragraphs"] = DELETED
    r = await tools.call("delete_paragraphs", {"start": 0, "end": 1, "expect_hashes": [H0, H1]}, AgentSettings("Hobbes"))
    assert pane.params[pane.calls.index("delete_paragraphs")] == {
        "target": {"type": "paragraph_range", "start": 0, "end": 1, "expect_hashes": {"0": H0, "1": H1}},
        "track": True, "marker": "[Hobbes] edited", "label": "Hobbes",
    }
    assert r == {"document": "w1", "old_text": "Title\nBody text.", "paragraphs": [], "tracked": True,
                 "marker_comment_id": "C9", "deleted": 2}


async def test_set_style_sends_style_and_paragraph_target(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["set_style"] = STYLED
    r = await tools.call("set_style", {"style": "Quote", "paragraph": 1, "expect_hash": H1, "id": "ID-2",
                                       "track": False}, AgentSettings(mark_edits="none"))
    assert pane.params[pane.calls.index("set_style")] == {
        "target": {"type": "paragraph", "paragraph": 1, "expect_hash": H1, "id": "ID-2"},
        "style": "Quote", "track": False, "marker": None, "label": None,
    }
    assert r["old_styles"] == ["Normal"] and r["paragraphs"][0]["style"] == "Quote"
    assert r["paragraphs"][0]["hash"] == H1


@pytest.mark.parametrize(
    "answer, code",
    [
        ({"status": "tracking_off"}, ErrorCode.TRACKING_OFF),
        ({"status": "changed", "changed": [1]}, ErrorCode.CONFLICT_CHANGED),
        ({"status": "unmappable", "reason": "paragraph 1 is in a table"}, ErrorCode.UNSUPPORTED),
    ],
)
async def test_pane_refusals_become_structured_errors(pane_factory, tools, answer, code):
    pane = await connected(pane_factory())
    pane.answers["delete_paragraphs"] = pane.answers["set_style"] = answer
    args = {"start": 0, "end": 1, "expect_hashes": [H0, H1]}
    for tool, extra in (("delete_paragraphs", {}), ("set_style", {"style": "Quote"})):
        with pytest.raises(OfficeError) as e:
            await tools.call(tool, {**args, **extra})
        assert e.value.code is code
        if code is ErrorCode.CONFLICT_CHANGED:
            assert e.value.details["changed"] == [1]


async def test_unknown_style_lists_the_documents_styles(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["set_style"] = {"status": "no_style", "available": ["Normal", "Überschrift 1"]}
    with pytest.raises(OfficeError) as e:
        await tools.call("set_style", {"style": "Fancy", "paragraph": 0, "expect_hash": H0})
    assert e.value.code is ErrorCode.CONFLICT_NOT_FOUND and "Überschrift 1" in e.value.hint


async def test_call_reaches_the_pane_only_when_its_turn_comes(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["delete_paragraphs"] = DELETED
    async with tools.edits.turn("w1"):
        queued = asyncio.create_task(tools.call("delete_paragraphs", {"paragraph": 0, "expect_hash": H0}))
        await asyncio.sleep(0.1)
        assert "delete_paragraphs" not in pane.calls and not queued.done()
    await queued
    assert pane.calls.count("delete_paragraphs") == 1
