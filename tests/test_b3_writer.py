"""B3 through the real Writer helper with stubbed UNO: which text replace_selection picks.

Uses the B1 selection stubs. The stubs cannot write, so the helper's write
step (`_write_replacement`, shared with replace_text and run live in
test_writer_live.py) is replaced by a recorder here; everything before it,
reading the selection, cutting it back to its paragraph and the refusals,
is the real helper code.
"""

from __future__ import annotations

import pytest

from cb_live_office_mcp_server.errors import ErrorCode
from cb_live_office_mcp_server.model import AgentSettings

from .test_b1_writer import Pos, Range, TextRanges, nested_doc
from .test_writer import (  # noqa: F401  (fixtures)
    backend,
    helper,
    helper_mod,
    office,
    office_error,
    tools,
)


class Cursor:
    def __init__(self, located):
        self.located = located

    def getString(self):
        fp, fo, lp, lo = self.located
        if fp is lp:
            return fp.getString()[fo:lo]
        return fp.getString()[fo:] + lp.getString()[:lo]


@pytest.fixture
def writes(helper_mod, monkeypatch):
    out = []
    monkeypatch.setattr(helper_mod, "_cursor", lambda para, located: Cursor(located))

    def record(self, doc, para, index, pid, old, old_text, new, marker, undo_title):
        out.append({"index": index, "cursor": old.getString(), "old_text": old_text, "new": new,
                    "marker": marker, "undo": undo_title})
        return {"status": "ok", "paragraph": index, "old_text": old_text, "text": "after", "style": "Standard",
                "level": 0, "id": pid, "tracked": bool(doc.RecordChanges), "marker_id": "__Annotation__1"}

    monkeypatch.setattr(helper_mod.Methods, "_write_replacement", record)
    return out


@pytest.fixture
def doc(office, helper):
    d = nested_doc()
    office.docs.append(d)
    office.current = d
    helper.start()
    return d


async def test_replaces_the_current_selection(doc, tools, writes):
    doc.select(3, 5, 3, 12)  # "history"
    r = await tools.call("replace_selection", {"new": "past"})
    assert r["old_text"] == "history" and r["marker_comment_id"] == "__Annotation__1"
    assert writes == [{"index": 3, "cursor": "history", "old_text": "history", "new": "past",
                       "marker": "[Calvin & Hobbes] edited", "undo": "Calvin & Hobbes: replace selection"}]
    assert doc.view_writes == []  # the helper never sets the view's selection


async def test_backward_selection_and_settings(doc, tools, writes):
    doc.select(1, 6, 1, 0)  # "Intro " selected right to left
    await tools.call("replace_selection", {"new": "", "track": False}, AgentSettings(mark_edits="none"))
    assert writes[0] | {"cursor": None} == {"index": 1, "cursor": None, "old_text": "Intro ", "new": "",
                                             "marker": None, "undo": "Replace selection"}


async def test_selection_up_to_the_next_paragraph_keeps_the_mark(doc, tools, writes):
    doc.select(3, 0, 4, 0)  # "Some history." with its paragraph mark
    r = await tools.call("replace_selection", {"new": "New."})
    assert r["old_text"] == "Some history." and writes[0]["index"] == 3


async def test_selection_after_a_tracked_deletion_maps_to_visible_text(doc, tools, writes):
    doc.select(6, 15, 6, 18)  # "fox", raw offsets count the deleted "lazy "
    r = await tools.call("replace_selection", {"new": "cat"})
    assert r["old_text"] == "fox" and writes[0]["cursor"] == "fox"


@pytest.mark.parametrize(
    "select, code, fragment",
    [
        ((3, 4, 3, 4), ErrorCode.CONFLICT_NOT_FOUND, "nothing is selected"),
        ((3, 5, 4, 2), ErrorCode.UNSUPPORTED, "more than one paragraph"),
        ((1, 0, 4, 0), ErrorCode.UNSUPPORTED, "more than one paragraph"),
        ((6, 4, 6, 19), ErrorCode.UNSUPPORTED, "tracked deletion"),
    ],
)
async def test_refusals_write_nothing(doc, tools, writes, select, code, fragment):
    doc.select(*select)
    err = await office_error(tools.call("replace_selection", {"new": "x"}))
    assert err.code is code and fragment in err.message
    assert writes == []


async def test_several_ranges_no_text_or_outside_the_body(doc, tools, writes):
    doc.selection = TextRanges([Range(Pos(doc.body[1], 0), Pos(doc.body[1], 2)),
                                Range(Pos(doc.body[3], 0), Pos(doc.body[3], 2))])
    assert (await office_error(tools.call("replace_selection", {"new": "x"}))).code is ErrorCode.UNSUPPORTED
    doc.selection = TextRanges([], service="com.sun.star.drawing.ShapeCollection")
    err = await office_error(tools.call("replace_selection", {"new": "x"}))
    assert err.code is ErrorCode.UNSUPPORTED and "no text is selected" in err.message
    doc.selection = TextRanges([Range(Pos(None, 0), Pos(None, 3))])  # a table cell
    err = await office_error(tools.call("replace_selection", {"new": "x"}))
    assert err.code is ErrorCode.UNSUPPORTED and "table" in err.message
    assert writes == []


async def test_tracking_off_is_checked_before_the_selection(doc, tools, writes):
    doc.RecordChanges = False
    doc.select(3, 5, 3, 12)
    assert (await office_error(tools.call("replace_selection", {"new": "x"}))).code is ErrorCode.TRACKING_OFF
    assert writes == []
