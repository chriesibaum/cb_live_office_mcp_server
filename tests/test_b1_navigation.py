"""B1: outline, heading sections, find and selection context, against the in-memory fake."""

from __future__ import annotations

import pytest

from cb_live_office_mcp_server.errors import ErrorCode, InvalidRequest, OfficeError
from cb_live_office_mcp_server.fake import FakeBackend
from cb_live_office_mcp_server.markdown import render_paragraph
from cb_live_office_mcp_server.model import Para, paragraph_hash
from cb_live_office_mcp_server.navigation import (
    heading_path,
    outline,
    resolve_heading,
    section_end,
    selection_outcome,
)
from cb_live_office_mcp_server.registry import DocumentRegistry
from cb_live_office_mcp_server.tools import ToolSet

NESTED = [
    ("Guide", "Heading 1"),  # 0
    "Welcome to the guide.",  # 1
    ("Install", "Heading 2"),  # 2
    "Run the installer.",  # 3
    ("macOS", "Heading 3"),  # 4
    "Open the dmg and run the installer.",  # 5
    ("Windows", "Heading 3"),  # 6
    "Run setup.exe.",  # 7
    ("Use", "Heading 2"),  # 8
    ("Deep", "Heading 4"),  # 9: skips level 3
    "Deep text.",  # 10
    ("Notes", "Heading 1"),  # 11
    ("Install", "Heading 2"),  # 12: same text as 2
]


@pytest.fixture
def fake():
    b = FakeBackend()
    b.add_document("d1", "Guide.docx", NESTED, track_changes=True)
    return b


@pytest.fixture
def tools(fake):
    return ToolSet(DocumentRegistry([fake]))


def snapshot(fake):
    return fake.docs["d1"].snapshot()


async def office_error(coro) -> OfficeError:
    with pytest.raises(OfficeError) as info:
        await coro
    return info.value


# --- levels ----------------------------------------------------------------------


def test_levels_come_from_the_editor_and_are_checked():
    assert Para.make(0, "x", "Heading 2").level == 2  # derived from the name when the editor gives none
    assert Para.make(0, "x", "Überschrift 2", level=2).level == 2
    assert Para.make(0, "x", "Heading 2", level=0).level == 0  # the editor says body text
    for bad in (True, 10, -1, "2", 2.0):
        assert Para.make(0, "x", "Normal", level=bad).level == 0
    assert Para.make(0, "x", "Heading 1").to_dict()["level"] == 1


def test_markdown_headings_follow_the_level():
    assert render_paragraph(Para.make(3, "Kapitel", "Überschrift 2", level=2)).endswith("| ## Kapitel")
    assert render_paragraph(Para.make(3, "Tief", "Heading 7")) == f"3 {paragraph_hash('Tief')} (Heading 7) | Tief"
    assert render_paragraph(Para.make(3, "Plain", "Heading 1", level=0)) == f"3 {paragraph_hash('Plain')} (Heading 1) | Plain"


# --- outline and sections ----------------------------------------------------------


def test_outline_levels_indices_and_section_ends(fake):
    heads = outline(snapshot(fake))
    assert [(h["index"], h["level"], h["text"], h["end"]) for h in heads] == [
        (0, 1, "Guide", 11),
        (2, 2, "Install", 8),
        (4, 3, "macOS", 6),
        (6, 3, "Windows", 8),
        (8, 2, "Use", 11),
        (9, 4, "Deep", 11),
        (11, 1, "Notes", 13),
        (12, 2, "Install", 13),
    ]
    assert all(h["hash"] == paragraph_hash(h["text"]) for h in heads)


def test_section_end_and_heading_path(fake):
    paras = snapshot(fake)
    assert section_end(paras, 12) == 13  # last paragraph
    assert [p.text for p in heading_path(paras, 5)] == ["Guide", "Install", "macOS"]
    assert [p.text for p in heading_path(paras, 7)] == ["Guide", "Install", "Windows"]
    assert [p.text for p in heading_path(paras, 10)] == ["Guide", "Use", "Deep"]
    assert [p.text for p in heading_path(paras, 12)] == ["Notes", "Install"]
    assert heading_path([Para.make(0, "No headings")], 0) == []


def test_resolve_heading_by_index_or_unique_text(fake):
    paras = snapshot(fake)
    assert resolve_heading(paras, 4) == 4
    assert resolve_heading(paras, "Windows") == 6
    with pytest.raises(OfficeError) as e:
        resolve_heading(paras, "Install")
    assert e.value.code is ErrorCode.AMBIGUOUS
    assert [c["index"] for c in e.value.details["candidates"]] == [2, 12]
    with pytest.raises(OfficeError) as e:
        resolve_heading(paras, "windows ")
    assert e.value.code is ErrorCode.CONFLICT_NOT_FOUND
    assert e.value.details["similar"] == [{"index": 6, "level": 3, "text": "Windows"}]
    for index in (5, 99):
        with pytest.raises(OfficeError) as e:
            resolve_heading(paras, index)
        assert e.value.code is ErrorCode.CONFLICT_CHANGED


async def test_get_outline_tool(tools):
    out = await tools.call("get_outline", {"document": "Guide.docx"})
    assert out["document"] == "fake1" and out["total"] == 13
    assert [h["index"] for h in out["headings"]] == [0, 2, 4, 6, 8, 9, 11, 12]


async def test_read_section_by_index_and_text(tools):
    data = await tools.call("read", {"heading": 2, "format": "json"})
    assert (data["start"], data["end"], data["total"], data["heading"]) == (2, 8, 13, "Install")
    assert [p.text for p in data["paragraphs"]][0] == "Install"
    md = await tools.call("read", {"heading": "macOS"})
    assert md.splitlines() == [
        "document fake1: section 'macOS', paragraphs 4..5 (the body has 13)",
        f"4 {paragraph_hash('macOS')} | ### macOS",
        f"5 {paragraph_hash('Open the dmg and run the installer.')} | Open the dmg and run the installer.",
    ]


async def test_read_section_follows_the_live_document(fake, tools):
    fake.user_insert_paragraph("d1", 6, "Also works on Linux.")
    data = await tools.call("read", {"heading": "macOS", "format": "json"})
    assert [p.text for p in data["paragraphs"]][1:] == ["Open the dmg and run the installer.", "Also works on Linux."]
    err = await office_error(tools.call("read", {"heading": 6}))  # was "Windows", now a body paragraph
    assert err.code is ErrorCode.CONFLICT_CHANGED


@pytest.mark.parametrize("args", [
    {"heading": 2, "start": 0}, {"heading": 2, "end": 3}, {"heading": True}, {"heading": -1}, {"heading": ""},
    {"heading": 1.5},
])
async def test_read_section_bad_arguments(tools, args):
    with pytest.raises(InvalidRequest):
        await tools.call("read", args)


# --- find ------------------------------------------------------------------------


async def test_find_matches_with_paragraph_context_and_heading(tools):
    r = await tools.call("find", {"query": "installer"})
    assert r["document"] == "fake1" and r["total"] == 2 and r["truncated"] is False
    first, second = r["matches"]
    assert first == {
        "paragraph": 3, "hash": paragraph_hash("Run the installer."), "start": 8, "end": 17, "text": "installer",
        "occurrence": 1, "before": "Run the ", "after": ".", "heading": {"index": 2, "level": 2, "text": "Install"},
    }
    assert (second["paragraph"], second["occurrence"], second["heading"]["text"]) == (5, 2, "macOS")


async def test_find_context_is_limited_to_the_paragraph_and_40_characters(fake, tools):
    fake.user_set_text("d1", 1, "a" * 50 + "NEEDLE" + "b" * 50)
    [m] = (await tools.call("find", {"query": "NEEDLE"}))["matches"]
    assert m["before"] == "a" * 40 and m["after"] == "b" * 40


async def test_find_occurrence_names_the_same_place_for_replace_text(fake, tools):
    r = await tools.call("find", {"query": "Install"})
    m = [x for x in r["matches"] if x["paragraph"] == 12][0]
    assert m["occurrence"] == 2  # overlapping and in document order, like replace_text counts
    await tools.call("replace_text", {"old": m["text"], "new": "Setup", "occurrence": m["occurrence"]},)
    assert fake.docs["d1"].texts[12] == "Setup" and fake.docs["d1"].texts[2] == "Install"


async def test_find_ignore_case_reports_the_text_it_matched(tools):
    r = await tools.call("find", {"query": "RUN", "ignore_case": True})
    assert [(m["paragraph"], m["text"], m["occurrence"]) for m in r["matches"]] == [
        (3, "Run", 1), (5, "run", 1), (7, "Run", 2),
    ]
    assert (await tools.call("find", {"query": "RUN"}))["total"] == 0


async def test_find_overlaps_and_truncation(fake, tools):
    fake.user_set_text("d1", 1, "aaaa")
    r = await tools.call("find", {"query": "aa", "max_results": 2})
    assert r["total"] == 3 and r["truncated"] is True
    assert [m["start"] for m in r["matches"]] == [0, 1]


@pytest.mark.parametrize("args", [
    {}, {"query": ""}, {"query": "a\nb"}, {"query": "a", "ignore_case": "yes"}, {"query": "a", "max_results": 0},
])
async def test_find_bad_arguments(tools, args):
    with pytest.raises(InvalidRequest):
        await tools.call("find", args)


# --- selection -------------------------------------------------------------------


async def test_selection_inside_a_paragraph_with_context(fake, tools):
    fake.user_select("d1", 5, 9, 12)  # "dmg"
    s = await tools.call("get_selection", {})
    assert s["document"] == "fake1" and s["text"] == "dmg" and s["collapsed"] is False
    assert s["start"] == {"paragraph": 5, "offset": 9} and s["end"] == {"paragraph": 5, "offset": 12}
    assert (s["before"], s["after"]) == ("Open the ", " and run the installer.")
    assert [h["text"] for h in s["headings"]] == ["Guide", "Install", "macOS"]
    assert s["previous"] == {"index": 4, "hash": paragraph_hash("macOS"), "text": "macOS"}
    assert s["next"]["text"] == "Windows"
    assert s["paragraphs"][0]["hash"] == paragraph_hash("Open the dmg and run the installer.")


async def test_selection_across_paragraphs(fake, tools):
    fake.user_select("d1", 3, 4, 3, end_paragraph=5)
    s = await tools.call("get_selection", {})
    assert s["text"] == "the installer.\nmacOS\nOpe"
    assert [p["index"] for p in s["paragraphs"]] == [3, 4, 5]
    assert [h["text"] for h in s["headings"]] == ["Guide", "Install"]  # where the selection starts


async def test_cursor_at_the_document_start_and_end(fake, tools):
    fake.user_select("d1", 0, 0, 0)
    s = await tools.call("get_selection", {})
    assert s["collapsed"] is True and s["text"] == "" and s["previous"] is None
    assert s["headings"] == [{"index": 0, "level": 1, "text": "Guide"}]
    fake.user_select("d1", 12, 7, 7)
    s = await tools.call("get_selection", {})
    assert s["next"] is None and s["before"] == "Install" and s["after"] == ""


async def test_selection_is_read_only(fake, tools):
    fake.user_select("d1", 5, 9, 12)
    before = (list(fake.docs["d1"].texts), fake.docs["d1"].selection, list(fake.docs["d1"].revisions))
    await tools.call("get_selection", {})
    assert (fake.docs["d1"].texts, fake.docs["d1"].selection, fake.docs["d1"].revisions) == before


# --- the editors' selection answer ---------------------------------------------------


def answer(start, end, before, after, texts, **extra):
    paras = [{"index": start + i, "text": t, "style": "Normal", "level": 0} for i, t in enumerate(texts)]
    return {"status": "ok", "start_paragraph": start, "end_paragraph": end, "before": before, "after": after,
            "paragraphs": paras, **extra}


def test_selection_outcome_derives_offsets_from_strings():
    sel = selection_outcome(answer(2, 2, "Hi 👋 ", "!", ["Hi 👋 there!"]))
    assert (sel.text, sel.start_offset, sel.end_offset) == ("there", 5, 10)  # Python positions, not UTF-16
    multi = selection_outcome(answer(1, 3, "a", "c", ["ab", "middle", "bc"]))
    assert (multi.text, multi.start_offset, multi.end_offset) == ("b\nmiddle\nb", 1, 1)


def test_selection_ending_at_a_paragraph_start_ends_at_the_previous_end():
    sel = selection_outcome(answer(1, 2, "", "Next.", ["Whole.", "Next."]))
    assert (sel.end_paragraph, sel.end_offset, sel.text) == (1, 6, "Whole.")
    assert [p.index for p in sel.paragraphs] == [1]


def test_selection_outcome_refusals():
    with pytest.raises(OfficeError) as e:
        selection_outcome({"status": "outside", "reason": "in a header"})
    assert e.value.code is ErrorCode.UNSUPPORTED and "in a header" in e.value.message
    with pytest.raises(OfficeError) as e:
        selection_outcome(answer(0, 0, "X", "", ["abc"]))  # does not fit the visible text
    assert e.value.code is ErrorCode.UNSUPPORTED
    with pytest.raises(OfficeError):
        selection_outcome(answer(0, 0, "abc", "bc", ["abc"]))  # end before start
    for bad in (None, {"status": "?"}, answer(0, 1, "", "", ["only one"])):
        with pytest.raises(ValueError):
            selection_outcome(bad)
