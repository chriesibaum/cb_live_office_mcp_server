"""B3 through the Word bridge: the daemon queues the call, the pane reads and replaces the selection.

The pane's own half (selection at execution, mark cut-back, one write sync)
is tested in addin/test/selection.test.mjs; here a fake pane over real
TLS/WSS answers.
"""

from __future__ import annotations

import asyncio

import pytest

from cb_live_office_mcp_server.errors import ErrorCode, OfficeError
from cb_live_office_mcp_server.model import AgentSettings, paragraph_hash

from .test_word import backend, cert_paths, client_ssl, connected, pane_factory, tools  # noqa: F401

OK = {"status": "ok", "paragraph": 2, "old_text": "brown", "text": "The red fox.", "style": "Normal",
      "level": 0, "id": "ID-3", "tracked": True, "marker_id": "C9"}


async def test_sends_new_track_and_marker_and_returns_the_replaced_text(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["replace_selection"] = OK
    result = await tools.call("replace_selection", {"new": "red"}, AgentSettings("Hobbes"))
    assert pane.params[pane.calls.index("replace_selection")] == {
        "new": "red", "track": True, "marker": "[Hobbes] edited", "label": "Hobbes",
    }
    assert result == {
        "document": "w1", "old_text": "brown", "tracked": True, "marker_comment_id": "C9",
        "paragraphs": [{"index": 2, "id": "ID-3", "style": "Normal", "level": 0, "text": "The red fox.",
                        "hash": paragraph_hash("The red fox.")}],
    }


async def test_marking_off_and_untracked(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["replace_selection"] = {**OK, "marker_id": None, "tracked": False}
    result = await tools.call("replace_selection", {"new": "", "track": False}, AgentSettings(mark_edits="none"))
    sent = pane.params[pane.calls.index("replace_selection")]
    assert sent == {"new": "", "track": False, "marker": None, "label": None}
    assert "marker_comment_id" not in result and result["tracked"] is False


@pytest.mark.parametrize(
    "answer, code, fragment",
    [
        ({"status": "tracking_off"}, ErrorCode.TRACKING_OFF, "track changes"),
        ({"status": "empty"}, ErrorCode.CONFLICT_NOT_FOUND, "nothing is selected"),
        ({"status": "multi"}, ErrorCode.UNSUPPORTED, "more than one paragraph"),
        ({"status": "outside", "reason": "in a header"}, ErrorCode.UNSUPPORTED, "in a header"),
        ({"status": "unmappable", "reason": "the selection spans a tracked deletion"}, ErrorCode.UNSUPPORTED,
         "tracked deletion"),
    ],
)
async def test_pane_refusals_become_structured_errors(pane_factory, tools, answer, code, fragment):
    pane = await connected(pane_factory())
    pane.answers["replace_selection"] = answer
    with pytest.raises(OfficeError) as e:
        await tools.call("replace_selection", {"new": "x"})
    assert e.value.code is code and fragment in e.value.message


async def test_call_reaches_the_pane_only_when_its_turn_comes(pane_factory, tools):
    """The pane reads the selection when it gets the call, so a queued call follows the user."""
    pane = await connected(pane_factory())
    pane.answers["replace_selection"] = OK
    async with tools.edits.turn("w1"):  # another agent's edit is running
        queued = asyncio.create_task(tools.call("replace_selection", {"new": "red"}))
        await asyncio.sleep(0.1)
        assert "replace_selection" not in pane.calls and not queued.done()
    assert (await queued)["old_text"] == "brown"
    assert pane.calls.count("replace_selection") == 1
