"""B5: insert_paragraphs through the tool and the fake editor, plus the shared wire format.

The live editors run the same tool; their halves are tested in
test_b5_word.py, test_b5_writer.py, addin/test/insert.test.mjs and live in
test_writer_live.py / tests/manual/word_b5_live.py.
"""

from __future__ import annotations

import asyncio

import pytest

from cb_live_office_mcp_server.backend import block_to_wire, insert_outcome, insert_params, para_from_wire
from cb_live_office_mcp_server.errors import ErrorCode, InvalidRequest, OfficeError
from cb_live_office_mcp_server.fake import FakeBackend
from cb_live_office_mcp_server.markdown import parse_content
from cb_live_office_mcp_server.model import (
    AgentSettings,
    EditMarker,
    ListInfo,
    ParagraphTarget,
    Run,
    SelectionTarget,
    TextTarget,
    paragraph_hash,
)
from cb_live_office_mcp_server.registry import DocumentRegistry
from cb_live_office_mcp_server.tools import ToolSet

DOC = "# Guide\nWelcome to the guide.\n## Install\nRun the installer.\n- old item\n## Notes\nLast paragraph."
CONTENT = "Steps for **every** system:\n- first *step*\n    1. nested **bold *both***\n    2. two\n- second\n## Next part"


@pytest.fixture
def fake():
    b = FakeBackend()
    b.add_document("d", "Doc", DOC, track_changes=True)
    return b


@pytest.fixture
def tools(fake):
    return ToolSet(DocumentRegistry([fake]))


async def lines(tools):
    out = await tools.call("read", {})
    return [line.split(" | ", 1)[1] for line in out.splitlines()[1:]]


async def insert(tools, content=CONTENT, settings=None, **args):
    return await tools.call("insert_paragraphs", {"content": content, **args}, settings)


async def error(coro) -> OfficeError:
    with pytest.raises(OfficeError) as info:
        await coro
    return info.value


# --- anchors and positions -------------------------------------------------------------


async def test_after_a_heading_keeps_order_lists_and_emphasis(tools, fake):
    r = await insert(tools, heading="Install")
    assert [p["index"] for p in r["paragraphs"]] == [3, 4, 5, 6, 7, 8]
    assert r["old_text"] == "" and r["tracked"] is True and r["marker_comment_id"]
    assert (await lines(tools))[2:10] == [
        "## Install", *CONTENT.splitlines(), "Run the installer.",
    ]
    [c] = fake.docs["d"].comments
    assert c.text == "[Calvin & Hobbes] edited" and c.anchor_text.startswith("Steps for every system:")


@pytest.mark.parametrize(
    ("anchor", "position", "at"),
    [
        ({"heading": "Install"}, "before", 2),
        ({"heading": 0}, "after", 1),
        ({"text": "installer"}, "after", 4),
        ({"text": "Welcome"}, "before", 1),
        ({"text": "guide", "within_paragraph": 1}, "after", 2),
        ({"text": "ui", "occurrence": 2}, "before", 1),  # "Guide", then "Welcome to the guide."
    ],
)
async def test_before_and_after_heading_and_text_anchors(tools, anchor, position, at):
    before = await lines(tools)
    r = await insert(tools, "New *one*", position=position, **anchor)
    assert [p["index"] for p in r["paragraphs"]] == [at]
    after = await lines(tools)
    i = r["paragraphs"][0]["index"]
    assert after[i] == "New *one*" and after[:i] + after[i + 1 :] == before


async def test_paragraph_anchor_and_body_style(tools, fake):
    para = (await tools.call("read", {"format": "json"}))["paragraphs"][1]
    r = await insert(tools, "one\ntwo", paragraph=1, expect_hash=para.hash, id=para.id)
    assert [p["text"] for p in r["paragraphs"]] == ["one", "two"]
    # Body text after body text takes its style; after a heading or list item, the default.
    fake.user_set_text("d", 1, "Welcome")
    fake.docs["d"].paras[1].style = "Quote"
    r = await insert(tools, "quoted", text="Welcome")
    assert r["paragraphs"][0]["style"] == "Quote"
    r = await insert(tools, "plain", text="old item")
    assert r["paragraphs"][0]["style"] == "Normal" and "list" not in r["paragraphs"][0]


async def test_default_position_is_after_and_settings_apply(tools, fake):
    r = await insert(tools, "x", AgentSettings("Hobbes"), text="Last")
    assert r["paragraphs"][0]["index"] == 7
    r = await insert(tools, "y", AgentSettings(mark_edits="none"), text="Last")
    assert "marker_comment_id" not in r
    assert [c.text for c in fake.docs["d"].comments] == ["[Hobbes] edited"]


# --- conflicts and refusals write nothing --------------------------------------------------


async def test_conflicts_write_nothing(tools, fake):
    before = await lines(tools)
    assert (await error(insert(tools, text="nowhere"))).code is ErrorCode.CONFLICT_NOT_FOUND
    assert (await error(insert(tools, text="the"))).code is ErrorCode.AMBIGUOUS
    assert (await error(insert(tools, paragraph=1, expect_hash="00000000"))).code is ErrorCode.CONFLICT_CHANGED
    assert (await error(insert(tools, heading="Missing"))).code is ErrorCode.CONFLICT_NOT_FOUND
    assert (await error(insert(tools, heading=1))).code is ErrorCode.CONFLICT_CHANGED  # not a heading
    fake.user_set_tracking("d", False)
    assert (await error(insert(tools, text="Last"))).code is ErrorCode.TRACKING_OFF
    assert await lines(tools) == before and fake.docs["d"].comments == []
    r = await insert(tools, "untracked", text="Last", track=False)
    assert r["tracked"] is False


async def test_heading_anchor_is_checked_when_the_edit_writes(tools, fake):
    """The tool names a heading by index + hash; typing into it before the write is a conflict."""
    gate = fake.edit_gates["d"] = asyncio.Event()
    orig = fake.insert

    async def typing_first(doc, anchor, *a, **kw):
        fake.user_set_text("d", 2, "Installation")
        return await orig(doc, anchor, *a, **kw)

    fake.insert = typing_first
    gate.set()
    assert (await error(insert(tools, heading="Install"))).code is ErrorCode.CONFLICT_CHANGED


async def test_queued_insert_resolves_its_anchor_when_it_runs(tools, fake):
    async with tools.edits.turn(tools.registry.resolve(None).id):
        task = asyncio.create_task(insert(tools, "late", text="installer"))
        await asyncio.sleep(0.05)
        assert not task.done()
        fake.user_insert_paragraph("d", 0, "typed by the user")
    r = await task
    assert r["paragraphs"][0]["index"] == 5 and (await lines(tools))[4] == "Run the installer."


@pytest.mark.parametrize(
    ("args", "fragment"),
    [
        ({}, "exactly one"),
        ({"text": "a", "heading": "b"}, "exactly one"),
        ({"text": "Last", "expect_hash": "x"}, "only goes with 'paragraph'"),
        ({"heading": "Notes", "occurrence": 1}, "only goes with 'text'"),
        ({"paragraph": 1}, "expect_hash"),
        ({"heading": -1}, "heading"),
        ({"heading": True}, "heading"),
        ({"text": "Last", "position": "inside"}, "position"),
        ({"text": "Last", "content": "\n\n"}, "no paragraph"),
        ({"text": "Last", "content": "a\fb"}, "page"),
        ({"text": "Last", "content": "a b"}, "paragraph breaks"),
        ({"text": "Last", "content": "x\n" * 501}, "at most"),
    ],
)
async def test_bad_arguments(tools, args, fragment):
    with pytest.raises(InvalidRequest, match=fragment):
        await tools.call("insert_paragraphs", {"content": "x"} | args)


# --- wire format shared by Word and Writer --------------------------------------------------


def test_blocks_travel_with_level_list_and_runs():
    heading, _, item, empty = parse_content("## Next *part*\n- a\n    1. **b**\n#")
    assert block_to_wire(heading) == {"text": "Next part", "level": 2, "list": None, "runs": [
        {"text": "Next ", "bold": False, "italic": False}, {"text": "part", "bold": False, "italic": True}]}
    assert block_to_wire(item)["list"] == {"kind": "number", "level": 2}
    assert block_to_wire(empty) == {"text": "", "level": 1, "list": None, "runs": []}
    assert block_to_wire(parse_content("plain")[0])["runs"] == [{"text": "plain", "bold": False, "italic": False}]


def test_insert_params_and_outcomes():
    target = TextTarget("Last", occurrence=2)
    params = insert_params(target, "before", parse_content("x"), True, EditMarker("Hobbes"))
    assert params == {"anchor": {"type": "text", "text": "Last", "occurrence": 2}, "where": "before",
                      "blocks": [block_to_wire(parse_content("x")[0])], "track": True,
                      "marker": "[Hobbes] edited", "label": "Hobbes"}
    ok = {"status": "ok", "tracked": True, "marker_id": "C1", "paragraphs": [
        {"index": 3, "text": "ab", "style": "List Paragraph", "level": 0, "id": "P9",
         "list": {"kind": "bullet", "level": 2}, "runs": [{"text": "a", "bold": True}, {"text": "b"}]}]}
    r = insert_outcome("w1", target, True, ok)
    [p] = r.paragraphs
    assert (p.index, p.list, p.runs, p.hash) == (3, ListInfo("bullet", 2), (Run("a", True), Run("b")),
                                                  paragraph_hash("ab"))
    assert r.old_text == "" and r.marker_comment_id == "C1"
    with pytest.raises(OfficeError) as e:
        insert_outcome("w1", target, True, {"status": "no_match", "matches": [[1, 0, 4]]})
    assert e.value.code is ErrorCode.CONFLICT_NOT_FOUND
    para = ParagraphTarget(2, "abcd")
    with pytest.raises(OfficeError) as e:
        insert_outcome("w1", para, True, {"status": "changed", "current_hash": "ffff"})
    assert e.value.code is ErrorCode.CONFLICT_CHANGED and e.value.details["current_hash"] == "ffff"
    for answer, code in (({"status": "tracking_off"}, ErrorCode.TRACKING_OFF),
                         ({"status": "unmappable", "reason": "the anchor paragraph is in a table"}, ErrorCode.UNSUPPORTED)):
        with pytest.raises(OfficeError) as e:
            insert_outcome("w1", para, True, answer)
        assert e.value.code is code
    for bad in (None, {"status": "weird"}, {"status": "no_match"}):  # no_match cannot answer a paragraph anchor
        with pytest.raises(ValueError):
            insert_outcome("w1", para, True, bad)
    with pytest.raises(OfficeError):
        insert_params(SelectionTarget(), "after", (), True, None)


def test_para_from_wire_is_lenient_about_formats():
    p = para_from_wire({"index": 0, "text": "ab", "runs": [{"text": "a", "bold": True}]})
    assert p.runs == ()  # runs that do not add up are dropped
    p = para_from_wire({"index": 0, "text": "x", "list": {"kind": "number", "level": 12}})
    assert p.list == ListInfo("number", 9)
    assert para_from_wire({"index": 0, "text": "x", "list": {"kind": "other"}}).list is None
