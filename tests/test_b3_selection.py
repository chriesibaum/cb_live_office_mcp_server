"""B3: replace_selection through the tool and the edit queue, against the fake editor.

The editors' own halves are in test_b3_word.py, test_b3_writer.py,
addin/test/selection.test.mjs and test_writer_live.py.
"""

from __future__ import annotations

import asyncio

import pytest

from cb_live_office_mcp_server.errors import ErrorCode, InvalidRequest, OfficeError
from cb_live_office_mcp_server.fake import FakeBackend
from cb_live_office_mcp_server.model import AgentSettings
from cb_live_office_mcp_server.registry import DocumentRegistry
from cb_live_office_mcp_server.tools import ToolSet

DOC = ["The quick brown fox.", "A lazy dog sleeps.", "Last."]


@pytest.fixture
def fake() -> FakeBackend:
    b = FakeBackend()
    b.add_document("d", "Draft", list(DOC), track_changes=True)
    return b


@pytest.fixture
def tools(fake) -> ToolSet:
    return ToolSet(DocumentRegistry([fake]))


async def office_error(coro) -> OfficeError:
    with pytest.raises(OfficeError) as info:
        await coro
    return info.value


async def test_replaces_the_selection_and_returns_its_text(fake, tools):
    fake.user_select("d", 0, 10, 15)  # "brown"
    r = await tools.call("replace_selection", {"new": "red"})
    assert r["document"] == "fake1" and r["old_text"] == "brown" and r["tracked"] is True
    assert r["paragraphs"][0]["text"] == "The quick red fox." and r["paragraphs"][0]["index"] == 0
    assert fake.docs["d"].texts == ["The quick red fox.", *DOC[1:]]
    assert fake.docs["d"].comments[0].text == "[Calvin & Hobbes] edited"
    assert r["marker_comment_id"] == fake.docs["d"].comments[0].id
    assert fake.docs["d"].selection == (0, 10, 0, 13)  # the new text stays selected


async def test_custom_label_marking_off_and_deleting(fake, tools):
    fake.user_select("d", 1, 2, 7)  # "lazy "
    r = await tools.call("replace_selection", {"new": ""}, AgentSettings(mark_edits="none"))
    assert r["old_text"] == "lazy " and "marker_comment_id" not in r
    assert fake.docs["d"].texts[1] == "A dog sleeps." and fake.docs["d"].comments == []
    fake.user_select("d", 2, 0, 4)
    await tools.call("replace_selection", {"new": "End"}, AgentSettings("Hobbes"))
    assert fake.docs["d"].comments[0].text == "[Hobbes] edited"


async def test_selection_ending_at_the_next_paragraph_or_past_the_mark_keeps_the_mark(fake, tools):
    fake.user_select("d", 1, 0, 0, end_paragraph=2)  # paragraph 1 selected with its mark
    r = await tools.call("replace_selection", {"new": "A cat."})
    assert r["old_text"] == "A lazy dog sleeps."
    assert fake.docs["d"].texts == [DOC[0], "A cat.", "Last."]
    fake.user_select("d", 2, 0, 99)  # the mark of the last paragraph
    assert (await tools.call("replace_selection", {"new": "Fin."}))["old_text"] == "Last."
    assert len(fake.docs["d"].paras) == 3


async def test_refusals_write_nothing(fake, tools):
    fake.user_select("d", 0, 4, 4)  # a bare cursor
    err = await office_error(tools.call("replace_selection", {"new": "x"}))
    assert err.code is ErrorCode.CONFLICT_NOT_FOUND and "select" in err.hint
    fake.user_select("d", 0, 4, 5, end_paragraph=1)
    err = await office_error(tools.call("replace_selection", {"new": "x"}))
    assert err.code is ErrorCode.UNSUPPORTED and "one paragraph" in err.hint
    fake.user_select("d", 0, 4, 9)
    fake.user_set_tracking("d", False)
    err = await office_error(tools.call("replace_selection", {"new": "x"}))
    assert err.code is ErrorCode.TRACKING_OFF
    assert fake.docs["d"].texts == DOC and fake.docs["d"].comments == [] and fake.docs["d"].revisions == []
    # track=false: the user allowed an untracked edit; the switch stays off.
    r = await tools.call("replace_selection", {"new": "slow", "track": False})
    assert r["old_text"] == "quick" and r["tracked"] is False and fake.docs["d"].track_changes is False


@pytest.mark.parametrize("args", [{}, {"new": 3}, {"new": "a\nb"}, {"new": "x", "track": "yes"}, {"new": "x", "old": "y"}])
async def test_bad_arguments(tools, args):
    with pytest.raises(InvalidRequest):
        await tools.call("replace_selection", args)


async def test_queued_call_replaces_the_selection_at_execution(fake, tools):
    """Backlog B3 verify: the user moves the selection while the call waits in the queue."""
    fake.user_select("d", 0, 4, 9)  # "quick" when the call arrives
    fake.edit_gates["d"] = gate = asyncio.Event()
    first = asyncio.create_task(tools.call("replace_text", {"old": "Last", "new": "Final"}))
    await asyncio.sleep(0.01)
    assert fake.edits_started == 1  # holds the document's edit turn
    queued = asyncio.create_task(tools.call("replace_selection", {"new": "sleepy"}))
    await asyncio.sleep(0.01)
    assert tools.edits.pending("fake1") == 2 and not queued.done()
    fake.user_select("d", 1, 2, 6)  # the user selects "lazy" instead
    gate.set()
    await first
    r = await queued
    assert r["old_text"] == "lazy"
    assert fake.docs["d"].texts == ["The quick brown fox.", "A sleepy dog sleeps.", "Final."]


async def test_queued_call_fails_if_the_user_deselects_meanwhile(fake, tools):
    fake.user_select("d", 0, 4, 9)
    fake.edit_gates["d"] = gate = asyncio.Event()
    first = asyncio.create_task(tools.call("replace_text", {"old": "Last", "new": "Final"}))
    await asyncio.sleep(0.01)
    queued = asyncio.create_task(tools.call("replace_selection", {"new": "x"}))
    await asyncio.sleep(0.01)
    fake.user_select("d", 0, 4, 4)
    gate.set()
    await first
    assert (await office_error(queued)).code is ErrorCode.CONFLICT_NOT_FOUND
    assert fake.docs["d"].texts[0] == DOC[0]
