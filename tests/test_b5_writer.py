"""B5 through the real Writer helper with stubbed UNO: anchors, styles, numbering plan and format reads.

The stubs cannot write, so the helper's write step (`_write_paragraphs`,
run live in test_writer_live.py) is replaced by a recorder that adds plain
paragraphs where the real one would; everything around it, resolving the
anchor, choosing the body style, refusing, and reading the result back
with lists and runs, is the real helper code.
"""

from __future__ import annotations

import types

import pytest

from cb_live_office_mcp_server.errors import ErrorCode
from cb_live_office_mcp_server.model import AgentSettings, paragraph_hash

from .test_b1_writer import Para
from .test_writer import (  # noqa: F401  (fixtures)
    Doc,
    Portion,
    backend,
    helper,
    helper_mod,
    office,
    office_error,
    tools,
)


class Slant:
    def __init__(self, value):
        self.value = value


class FPortion(Portion):
    """A text portion with its effective character weight and posture."""

    def __init__(self, text, bold=False, italic=False):
        super().__init__("Text", text)
        self.CharWeight = 150.0 if bold else 100.0
        self.CharPosture = Slant("ITALIC" if italic else "NONE")


class Rules:
    def __init__(self, types_):
        self.types = types_

    def getByIndex(self, level):
        return (types.SimpleNamespace(Name="NumberingType", Value=self.types[level]),)


def para(text, style="Standard", *, portions=None, numbering=None):
    """numbering: (NumberingType per level, level) of a list item."""
    p = Para(portions or [FPortion(text)], style)
    p.NumberingIsNumber = None
    if numbering:
        p.NumberingIsNumber, p.NumberingRules, p.NumberingLevel = True, Rules(numbering[0]), numbering[1]
    return p


STYLE_BOLD = {"Heading 1": True, "Heading 2": True}


class StyledDoc(Doc):
    def getStyleFamilies(self):
        def style(name):
            return types.SimpleNamespace(CharWeight=150.0 if STYLE_BOLD.get(name) else 100.0, CharPosture=Slant("NONE"))

        family = types.SimpleNamespace(getByName=style)
        return types.SimpleNamespace(getByName=lambda name: family)


BULLETS, NUMBERS = [6, 6], [4, 4]


@pytest.fixture
def doc(office, helper):
    d = StyledDoc(1, "B5", [
        para("Guide", "Heading 1"),
        para("Welcome to the guide.", "Text body"),
        para("item", numbering=(BULLETS, 0)),
        para("Last paragraph."),
    ])
    office.docs.append(d)
    office.current = d
    helper.start()
    return d


@pytest.fixture
def writes(helper_mod, monkeypatch):
    out = []

    def record(self, doc, anchor, at, where, blocks, body_style, marker, undo_title):
        out.append({"anchor": anchor.portions[0].getString(), "at": at, "where": where, "body_style": body_style,
                    "texts": [b["text"] for b in blocks], "marker": marker, "undo": undo_title})
        doc.body[at:at] = [para(b["text"], body_style) for b in blocks]
        return types.SimpleNamespace(Name="__Annotation__7") if marker else None

    monkeypatch.setattr(helper_mod.Methods, "_write_paragraphs", record)
    return out


async def test_text_anchor_and_body_style_of_body_text(doc, tools, writes):
    r = await tools.call("insert_paragraphs", {"content": "one\ntwo", "text": "Welcome", "position": "before"})
    assert writes == [{"anchor": "Welcome to the guide.", "at": 1, "where": "before", "body_style": "Text body",
                       "texts": ["one", "two"], "marker": "[Calvin & Hobbes] edited",
                       "undo": "Calvin & Hobbes: insert paragraphs"}]
    assert [(p["index"], p["text"], p["style"]) for p in r["paragraphs"]] == [(1, "one", "Text body"),
                                                                               (2, "two", "Text body")]
    assert r["marker_comment_id"] == "__Annotation__7" and r["tracked"] is True


@pytest.mark.parametrize("anchor, at", [({"heading": "Guide"}, 1), ({"text": "item"}, 3)])
async def test_after_a_heading_or_list_item_body_text_gets_the_default_style(doc, tools, writes, anchor, at):
    await tools.call("insert_paragraphs", {"content": "x", **anchor}, AgentSettings(mark_edits="none"))
    assert writes[0]["at"] == at and writes[0]["body_style"] == "Standard"
    assert writes[0]["marker"] is None and writes[0]["undo"] == "Insert paragraphs"


async def test_paragraph_anchor_uses_the_guard(doc, tools, writes):
    r = await tools.call("insert_paragraphs", {"content": "x", "paragraph": 3,
                                               "expect_hash": paragraph_hash("Last paragraph.")})
    assert writes[0]["at"] == 4 and r["paragraphs"][0]["index"] == 4


async def test_refusals_write_nothing(doc, tools, writes):
    for args, code in (
        ({"text": "nowhere"}, ErrorCode.CONFLICT_NOT_FOUND),
        ({"text": "e"}, ErrorCode.AMBIGUOUS),
        ({"paragraph": 1, "expect_hash": "00000000"}, ErrorCode.CONFLICT_CHANGED),
    ):
        assert (await office_error(tools.call("insert_paragraphs", {"content": "x", **args}))).code is code
    doc.RecordChanges = False
    err = await office_error(tools.call("insert_paragraphs", {"content": "x", "text": "Last"}))
    assert err.code is ErrorCode.TRACKING_OFF
    assert writes == []


async def test_reads_lists_and_runs_relative_to_the_style(doc, tools):
    doc.body[:] = [
        para("Bold heading", "Heading 1", portions=[FPortion("Bold heading", bold=True)]),
        para("a b c", portions=[FPortion("a "), FPortion("b", bold=True, italic=True), FPortion(" c", italic=True)]),
        para("bullet", numbering=(BULLETS, 1)),
        para("number", numbering=(NUMBERS, 0)),
        para("no label", numbering=([5], 0)),
    ]
    out = await tools.call("read", {})
    assert [line.split(" | ", 1)[1] for line in out.splitlines()[1:]] == [
        "# Bold heading", "a ***b** c*", "    - bullet", "1. number", "no label",
    ]
    nav = await tools.call("read", {"format": "json"})
    assert nav["paragraphs"][2].list.level == 2


def test_check_blocks_and_restarts(helper_mod):
    blocks = helper_mod.check_blocks([
        {"text": "a", "level": 0, "list": {"kind": "number", "level": 1}, "runs": [{"text": "a"}]},
        {"text": "b", "level": 0, "list": {"kind": "bullet", "level": 2}, "runs": [{"text": "b"}]},
        {"text": "c", "level": 0, "list": {"kind": "number", "level": 1}, "runs": [{"text": "c"}]},
        {"text": "d", "level": 0, "list": {"kind": "number", "level": 2}, "runs": [{"text": "d"}]},
        {"text": "p", "level": 0, "list": None, "runs": [{"text": "p"}]},
        {"text": "e", "level": 0, "list": {"kind": "number", "level": 1}, "runs": [{"text": "e"}]},
        {"text": "H", "level": 2, "list": {"kind": "bullet", "level": 1}, "runs": [{"text": "H"}]},
    ])
    assert blocks[-1]["list"] is None  # headings are never list items
    assert helper_mod.list_restarts(blocks) == [True, True, False, True, False, True, False]
    for bad in ([], [{"text": "ab", "runs": [{"text": "a"}]}], [{"text": "x", "level": 7, "runs": [{"text": "x"}]}],
                [{"text": "a\fb", "runs": [{"text": "a\fb"}]}]):
        with pytest.raises(helper_mod.RpcError):
            helper_mod.check_blocks(bad)
