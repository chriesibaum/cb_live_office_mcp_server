"""B6: delete_paragraphs and set_style through the tools and the fake editor, plus the shared wire format.

The live editors run the same tools; their halves are tested in
test_b6_word.py, test_b6_writer.py, addin/test/paragraphs.test.mjs and live in
test_writer_live.py / tests/manual/word_b6_live.py.
"""

from __future__ import annotations

import asyncio

import pytest

from cb_live_office_mcp_server.backend import delete_outcome, paragraph_edit_params, style_outcome
from cb_live_office_mcp_server.errors import ErrorCode, InvalidRequest, OfficeError
from cb_live_office_mcp_server.fake import FakeBackend
from cb_live_office_mcp_server.model import (
    AgentSettings,
    EditMarker,
    ParagraphRangeTarget,
    ParagraphTarget,
    paragraph_hash,
)
from cb_live_office_mcp_server.registry import DocumentRegistry
from cb_live_office_mcp_server.tools import ToolSet

DOC = ["Title", "Intro.", "Keep me.", "Drop one.", "Drop two.", "End."]
MARK = "[Calvin & Hobbes] edited"


@pytest.fixture
def fake():
    b = FakeBackend()
    b.add_document("d", "Doc", list(DOC), track_changes=True)
    return b


@pytest.fixture
def tools(fake):
    return ToolSet(DocumentRegistry([fake]))


def h(text: str) -> str:
    return paragraph_hash(text)


def rng(start: int, end: int, texts=DOC) -> dict:
    return {"start": start, "end": end, "expect_hashes": [h(t) for t in texts[start : end + 1]]}


async def error(coro) -> OfficeError:
    with pytest.raises(OfficeError) as info:
        await coro
    return info.value


# --- delete_paragraphs ----------------------------------------------------------------


async def test_delete_a_range_affects_only_its_target(fake, tools):
    r = await tools.call("delete_paragraphs", rng(3, 4))
    assert fake.docs["d"].texts == ["Title", "Intro.", "Keep me.", "End."]
    assert r["old_text"] == "Drop one.\nDrop two." and r["deleted"] == 2 and r["paragraphs"] == []
    assert r["tracked"] is True and r["document"] == "fake1"
    assert [(c.text, c.anchor_text) for c in fake.docs["d"].comments] == [(MARK, "Drop one.\nDrop two.")]
    assert r["marker_comment_id"] == fake.docs["d"].comments[0].id
    assert [(v.kind, v.paragraph) for v in fake.docs["d"].revisions] == [("delete", 3), ("delete", 4)]


async def test_one_changed_paragraph_rejects_the_whole_range_and_deletes_nothing(fake, tools):
    fake.user_set_text("d", 4, "Drop two, edited by the user.")
    e = await error(tools.call("delete_paragraphs", rng(2, 4)))
    assert e.code is ErrorCode.CONFLICT_CHANGED and e.details["changed"] == [4]
    assert fake.docs["d"].texts[:4] == DOC[:4] and fake.docs["d"].texts[4] == "Drop two, edited by the user."
    assert fake.docs["d"].comments == [] and fake.docs["d"].revisions == [] and fake.edits_started == 0


async def test_range_shifted_by_a_new_paragraph_is_stale(fake, tools):
    fake.user_insert_paragraph("d", 0, "New first line")
    e = await error(tools.call("delete_paragraphs", rng(3, 4)))
    assert e.code is ErrorCode.CONFLICT_CHANGED and len(fake.docs["d"].paras) == len(DOC) + 1


async def test_delete_one_paragraph_by_id_after_it_moved(fake, tools):
    pid = fake.docs["d"].paras[3].id
    fake.user_move_paragraph("d", 3, 0)
    r = await tools.call("delete_paragraphs", {"paragraph": 3, "expect_hash": h("Drop one."), "id": pid})
    assert r["old_text"] == "Drop one." and "Drop one." not in fake.docs["d"].texts
    assert fake.docs["d"].texts == ["Title", "Intro.", "Keep me.", "Drop two.", "End."]


async def test_delete_one_paragraph_with_a_stale_hash(fake, tools):
    e = await error(tools.call("delete_paragraphs", {"paragraph": 3, "expect_hash": h("Drop two.")}))
    assert e.code is ErrorCode.CONFLICT_CHANGED and e.details["current_hash"] == h("Drop one.")
    assert fake.docs["d"].texts == DOC


async def test_deleting_the_last_paragraphs_removes_them(fake, tools):
    await tools.call("delete_paragraphs", rng(4, 5))
    assert fake.docs["d"].texts == ["Title", "Intro.", "Keep me.", "Drop one."]


async def test_deleting_everything_leaves_one_empty_paragraph(fake, tools):
    r = await tools.call("delete_paragraphs", rng(0, 5))
    assert fake.docs["d"].texts == [""] and r["deleted"] == 6


async def test_delete_with_tracking_off(fake, tools):
    fake.user_set_tracking("d", False)
    e = await error(tools.call("delete_paragraphs", rng(3, 3)))
    assert e.code is ErrorCode.TRACKING_OFF and fake.docs["d"].texts == DOC
    r = await tools.call("delete_paragraphs", {**rng(3, 3), "track": False}, AgentSettings(mark_edits="none"))
    assert r["tracked"] is False and "marker_comment_id" not in r
    assert fake.docs["d"].revisions == [] and fake.docs["d"].comments == []
    assert fake.docs["d"].track_changes is False  # never toggled


async def test_marker_uses_the_sessions_label(fake, tools):
    await tools.call("delete_paragraphs", rng(1, 1), AgentSettings("Hobbes"))
    assert fake.docs["d"].comments[0].text == "[Hobbes] edited"


async def test_queued_delete_checks_the_range_when_it_runs(fake, tools):
    """Two agents read the same range; the second, queued behind the first, gets CONFLICT_CHANGED."""
    fake.edit_gates["d"] = gate = asyncio.Event()
    first = asyncio.create_task(tools.call("delete_paragraphs", rng(3, 4)))
    await asyncio.sleep(0.01)
    second = asyncio.create_task(tools.call("delete_paragraphs", rng(3, 4)))
    await asyncio.sleep(0.01)
    assert fake.edits_started == 1 and not second.done()
    gate.set()
    await first
    e = await error(second)
    assert e.code is ErrorCode.CONFLICT_CHANGED
    assert fake.docs["d"].texts == ["Title", "Intro.", "Keep me.", "End."]


# --- set_style --------------------------------------------------------------------------


async def test_set_style_on_one_paragraph(fake, tools):
    r = await tools.call("set_style", {"style": "Heading 1", "paragraph": 0, "expect_hash": h("Title")})
    assert [(p.style, p.text) for p in fake.docs["d"].paras][:2] == [("Heading 1", "Title"), ("Normal", "Intro.")]
    assert r["old_styles"] == ["Normal"] and r["old_text"] == ""
    assert [(p["index"], p["style"], p["level"], p["hash"]) for p in r["paragraphs"]] == [(0, "Heading 1", 1, h("Title"))]
    assert fake.docs["d"].comments[0].anchor_text == "Title" and r["marker_comment_id"]
    assert [(v.kind, v.paragraph) for v in fake.docs["d"].revisions] == [("format", 0)]


async def test_set_style_on_a_range_keeps_text_and_hashes(fake, tools):
    r = await tools.call("set_style", {"style": "Quote", **rng(1, 2)})
    assert [p.style for p in fake.docs["d"].paras] == ["Normal", "Quote", "Quote", "Normal", "Normal", "Normal"]
    assert fake.docs["d"].texts == DOC
    assert [p["hash"] for p in r["paragraphs"]] == [h("Intro."), h("Keep me.")]
    # Hashes stay valid: the same range can be targeted again.
    await tools.call("set_style", {"style": "Normal", **rng(1, 2)})
    assert {p.style for p in fake.docs["d"].paras} == {"Normal"}


async def test_set_style_shows_up_in_read(fake, tools):
    await tools.call("set_style", {"style": "Heading 2", "paragraph": 2, "expect_hash": h("Keep me.")})
    out = await tools.call("read", {"start": 2, "end": 3})
    assert out.splitlines()[1] == f"2 {h('Keep me.')} | ## Keep me."


async def test_unknown_style_writes_nothing(fake, tools):
    e = await error(tools.call("set_style", {"style": "Fancy", "paragraph": 0, "expect_hash": h("Title")}))
    assert e.code is ErrorCode.CONFLICT_NOT_FOUND and "Heading 1" in e.details["available"]
    assert "Heading 1" in e.hint
    assert {p.style for p in fake.docs["d"].paras} == {"Normal"} and fake.docs["d"].comments == []


async def test_stale_style_range_writes_nothing(fake, tools):
    fake.user_set_text("d", 2, "Changed.")
    e = await error(tools.call("set_style", {"style": "Quote", **rng(1, 2)}))
    assert e.code is ErrorCode.CONFLICT_CHANGED and e.details["changed"] == [2]
    assert {p.style for p in fake.docs["d"].paras} == {"Normal"}


async def test_set_style_tracking_off_and_untracked(fake, tools):
    fake.user_set_tracking("d", False)
    e = await error(tools.call("set_style", {"style": "Quote", **rng(1, 1)}))
    assert e.code is ErrorCode.TRACKING_OFF
    r = await tools.call("set_style", {"style": "Quote", **rng(1, 1), "track": False}, AgentSettings(mark_edits="none"))
    assert r["tracked"] is False and "marker_comment_id" not in r and fake.docs["d"].revisions == []


async def test_set_style_removes_list_membership_like_word(tools, fake):
    fake.add_document("l", "List", "- item\n- other", track_changes=True)
    r = await tools.call("set_style", {"document": "fake2", "style": "Normal", "paragraph": 0, "expect_hash": h("item")})
    assert "list" not in r["paragraphs"][0] and fake.docs["l"].paras[1].list is not None


# --- argument checks ---------------------------------------------------------------------


@pytest.mark.parametrize(
    "args",
    [
        {},
        {"paragraph": 1},
        {"expect_hash": "abcd1234"},
        {"paragraph": 1, "expect_hash": "x", "start": 1},
        {"start": 1, "end": 2},
        {"start": 2, "end": 1, "expect_hashes": []},
        {"start": 1, "end": 2, "expect_hashes": ["a"]},
        {"start": 1, "end": 1, "expect_hashes": "abcd"},
        {"start": 1, "end": 1, "expect_hashes": [""]},
        {"paragraph": 1, "expect_hash": "x", "id": ""},
        {"paragraph": -1, "expect_hash": "x"},
        {"paragraph": 1, "expect_hash": "x", "track": "yes"},
    ],
)
async def test_bad_targets_are_invalid_requests(tools, fake, args):
    for tool, extra in (("delete_paragraphs", {}), ("set_style", {"style": "Quote"})):
        with pytest.raises(InvalidRequest):
            await tools.call(tool, {**extra, **args})
    assert fake.docs["d"].texts == DOC


@pytest.mark.parametrize("style", ["", " Quote", "Quote\n", None, 3])
async def test_bad_style_names_are_invalid_requests(tools, style):
    with pytest.raises(InvalidRequest):
        await tools.call("set_style", {"style": style, "paragraph": 0, "expect_hash": h("Title")})


async def test_range_size_is_capped(tools):
    with pytest.raises(InvalidRequest, match="at most"):
        await tools.call("delete_paragraphs", {"start": 0, "end": 1000, "expect_hashes": ["a"] * 1001})


# --- wire format shared by Word and Writer ----------------------------------------------


def test_params_carry_target_marker_and_extras():
    t = ParagraphRangeTarget(1, 2, {1: "a", 2: "b"})
    assert paragraph_edit_params(t, False, EditMarker("X"), style="Quote") == {
        "target": {"type": "paragraph_range", "start": 1, "end": 2, "expect_hashes": {"1": "a", "2": "b"}},
        "style": "Quote", "track": False, "marker": "[X] edited", "label": "X",
    }
    assert paragraph_edit_params(ParagraphTarget(0, "h"), True, None)["marker"] is None


def test_outcomes():
    t = ParagraphTarget(0, "h")
    r = delete_outcome("w1", t, True, {"status": "ok", "old_text": ["a", "b"], "tracked": True, "marker_id": "C1"})
    assert (r.old_text, r.deleted, r.marker_comment_id) == ("a\nb", 2, "C1")
    r = style_outcome("w1", t, "Quote", True, {"status": "ok", "tracked": False, "old_styles": ["Normal"],
                                                 "paragraphs": [{"index": 0, "text": "x", "style": "Quote"}]})
    assert r.old_styles == ("Normal",) and r.paragraphs[0].style == "Quote" and r.marker_comment_id is None
    for answer, code in (
        ({"status": "tracking_off"}, ErrorCode.TRACKING_OFF),
        ({"status": "changed", "current_hash": "z"}, ErrorCode.CONFLICT_CHANGED),
        ({"status": "unmappable", "reason": "paragraph 0 is in a table"}, ErrorCode.UNSUPPORTED),
    ):
        for fn in (lambda a: delete_outcome("w1", t, True, a), lambda a: style_outcome("w1", t, "Q", True, a)):
            with pytest.raises(OfficeError) as e:
                fn(answer)
            assert e.value.code is code
    with pytest.raises(OfficeError) as e:
        style_outcome("w1", t, "Q", True, {"status": "no_style", "available": ["Quote", "Normal"]})
    assert e.value.code is ErrorCode.CONFLICT_NOT_FOUND and e.value.details["available"] == ["Normal", "Quote"]
    for bad in (None, {"status": "weird"}, {"status": "no_style"}):
        with pytest.raises(ValueError):
            delete_outcome("w1", t, True, bad)


def test_fake_and_live_capabilities_include_delete_and_styles():
    from cb_live_office_mcp_server.model import Capability

    assert {Capability.DELETE, Capability.STYLES} <= FakeBackend().capabilities()
