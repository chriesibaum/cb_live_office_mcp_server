"""B6 through the real Writer helper with stubbed UNO: target checks, style lookup, refusals.

The stubs cannot write, so the helper's write steps (`_delete`,
`_apply_style`, run live in test_writer_live.py) are replaced by recorders
that change the stub document as the real ones would; everything around
them, the tracking and target checks, the style lookup by programmatic or
display name, and the answers, is the real helper code.
"""

from __future__ import annotations

import types

import pytest

from cb_live_office_mcp_server.errors import ErrorCode
from cb_live_office_mcp_server.model import AgentSettings, paragraph_hash

from .test_b5_writer import Slant, para
from .test_writer import (  # noqa: F401  (fixtures)
    Doc,
    Enum,
    Paragraph,
    Portion,
    backend,
    helper,
    helper_mod,
    office,
    office_error,
    tools,
)

# programmatic name -> (display name, in use)
STYLES = {"Standard": ("Default Paragraph Style", True), "Heading 1": ("Heading 1", True),
          "Quotations": ("Quotations", False), "Text body": ("Body Text", True)}


class Style:
    def __init__(self, name):
        self.DisplayName, self._used = STYLES[name]
        self.CharWeight, self.CharPosture = 100.0, Slant("NONE")

    def isInUse(self):
        return self._used


class Family:
    def hasByName(self, name):
        return name in STYLES

    def getElementNames(self):
        return tuple(STYLES)

    def getByName(self, name):
        return Style(name)


class StyledDoc(Doc):
    def getStyleFamilies(self):
        return types.SimpleNamespace(getByName=lambda name: Family())


TEXTS = ["Guide", "Keep.", "Drop one.", "Drop two.", "End."]


def h(t):
    return paragraph_hash(t)


def rng(start, end):
    return {"start": start, "end": end, "expect_hashes": [h(t) for t in TEXTS[start : end + 1]]}


@pytest.fixture
def doc(office, helper):
    d = StyledDoc(1, "B6", [para(t, "Heading 1" if i == 0 else "Standard") for i, t in enumerate(TEXTS)])
    office.docs.append(d)
    office.current = d
    helper.start()
    return d


@pytest.fixture
def writes(helper_mod, monkeypatch):
    out = []

    def delete(self, doc, paras, first, last, marker, undo_title):
        out.append(("delete", first, last, marker, undo_title))
        del doc.body[first : last + 1]
        return types.SimpleNamespace(Name="__Annotation__3") if marker else None

    def apply(self, doc, paras, first, last, name, marker, undo_title):
        out.append(("style", first, last, name, marker, undo_title))
        for p in paras[first : last + 1]:
            p.ParaStyleName = name
        return types.SimpleNamespace(Name="__Annotation__4") if marker else None

    monkeypatch.setattr(helper_mod.Methods, "_delete", delete)
    monkeypatch.setattr(helper_mod.Methods, "_apply_style", apply)
    return out


def texts(doc):
    return [p.portions[0].getString() for p in doc.body]


async def test_delete_range(doc, tools, writes):
    r = await tools.call("delete_paragraphs", rng(2, 3), AgentSettings("Hobbes"))
    assert writes == [("delete", 2, 3, "[Hobbes] edited", "Hobbes: delete paragraphs")]
    assert texts(doc) == ["Guide", "Keep.", "End."]
    assert r["old_text"] == "Drop one.\nDrop two." and r["deleted"] == 2
    assert r["marker_comment_id"] == "__Annotation__3" and r["tracked"] is True


async def test_delete_by_id_after_the_paragraph_moved(doc, tools, writes):
    nav = await tools.call("read", {"format": "json"})
    pid = nav["paragraphs"][2].id
    doc.body.insert(0, doc.body.pop(2))  # the user moves "Drop one." to the top; the helper keeps its id
    await tools.call("delete_paragraphs", {"paragraph": 2, "expect_hash": h("Drop one."), "id": pid},
                     AgentSettings(mark_edits="none"))
    assert writes == [("delete", 0, 0, None, "Delete paragraphs")]
    assert texts(doc) == ["Guide", "Keep.", "Drop two.", "End."]


async def test_set_style_by_programmatic_and_display_name(doc, tools, writes):
    r = await tools.call("set_style", {"style": "Quotations", **rng(1, 2), "track": False})
    assert writes[-1] == ("style", 1, 2, "Quotations", "[Calvin & Hobbes] edited", "Calvin & Hobbes: set style")
    assert r["old_styles"] == ["Standard", "Standard"] and [p["style"] for p in r["paragraphs"]] == ["Quotations"] * 2
    assert [p["hash"] for p in r["paragraphs"]] == [h("Keep."), h("Drop one.")]
    assert r["tracked"] is False  # LibreOffice records no revision for it, even with tracking on
    await tools.call("set_style", {"style": "Body Text", "paragraph": 4, "expect_hash": h("End."), "track": False})
    assert writes[-1][3] == "Text body" and doc.body[4].ParaStyleName == "Text body"


async def test_tracked_set_style_is_refused_in_writer(doc, tools, writes):
    err = await office_error(tools.call("set_style", {"style": "Quotations", **rng(1, 1)}))
    assert err.code is ErrorCode.UNSUPPORTED and "track=false" in err.hint
    assert writes == [] and doc.body[1].ParaStyleName == "Standard"


async def test_refusals_write_nothing(doc, tools, writes):
    doc.body[3].portions[0]._text = "Drop two, changed."
    for tool, extra in (("delete_paragraphs", {}), ("set_style", {"style": "Quotations", "track": False})):
        err = await office_error(tools.call(tool, {**rng(2, 3), **extra}))
        assert err.code is ErrorCode.CONFLICT_CHANGED and err.details["changed"] == [3]
    err = await office_error(tools.call("set_style", {"style": "Fancy", "paragraph": 0, "expect_hash": h("Guide"),
                                                      "track": False}))
    assert err.code is ErrorCode.CONFLICT_NOT_FOUND
    assert err.details["available"] == ["Body Text", "Default Paragraph Style", "Heading 1"]  # styles in use
    doc.RecordChanges = False
    for tool, extra in (("delete_paragraphs", {}), ("set_style", {"style": "Quotations"})):
        err = await office_error(tools.call(tool, {"paragraph": 0, "expect_hash": h("Guide"), **extra}))
        assert err.code is ErrorCode.TRACKING_OFF
    assert writes == [] and len(doc.body) == 5


async def test_untracked_edit_when_the_user_allows_it(doc, tools, writes):
    doc.RecordChanges = False
    r = await tools.call("delete_paragraphs", {"paragraph": 1, "expect_hash": h("Keep."), "track": False})
    assert r["tracked"] is False and writes[0][:3] == ("delete", 1, 1)
    assert doc.RecordChanges is False


async def test_bad_targets_from_the_wire_are_bad_requests(doc, helper_mod):
    methods = helper_mod.Methods(types.SimpleNamespace(find=lambda key: doc))
    for params in ({"doc": "1"}, {"doc": "1", "target": {"type": "text", "text": "x"}},
                   {"doc": "1", "target": {"type": "paragraph"}, "marker": 3}):
        with pytest.raises(helper_mod.RpcError):
            methods.delete_paragraphs(params)


# --- visible text under a deletion over several paragraphs (found live in B6) ------------


class At:
    """A text position; compareRegionStarts compares these numbers."""

    def __init__(self, pos):
        self.pos = pos


class Body:
    def compareRegionStarts(self, a, b):  # noqa: N802  (UNO spelling)
        return (a.pos < b.pos) - (a.pos > b.pos)


def test_paragraphs_inside_a_multi_paragraph_deletion_read_as_deleted(helper_mod):
    def red(start):
        return Portion("Redline", redline="Delete", start=start)

    # LO gives Redline portions only where a deletion starts and ends: none in the middle paragraph.
    paras = [Paragraph([Portion("Text", "keep "), red(True), Portion("Text", "gone")]),
             Paragraph([Portion("Text", "middle")]),
             Paragraph([Portion("Text", "tail "), red(False), Portion("Text", "kept"),
                        red(True), Portion("Text", " nested"), red(False)])]
    for i, p in enumerate(paras):
        p.pos = 10 * i
    redlines = [types.SimpleNamespace(RedlineType="Delete", RedlineStart=At(5), RedlineEnd=At(25)),
                types.SimpleNamespace(RedlineType="Delete", RedlineStart=At(27), RedlineEnd=At(29)),
                types.SimpleNamespace(RedlineType="Insert", RedlineStart=At(0), RedlineEnd=At(30))]
    doc = types.SimpleNamespace(getRedlines=lambda: types.SimpleNamespace(createEnumeration=lambda: Enum(redlines)),
                                getText=Body)
    depths = helper_mod._deletion_depths(doc, paras)
    assert depths == {paras[1]: 1, paras[2]: 1}
    texts = [helper_mod.Uno.visible_text(p, depths.get(p, 0)) for p in paras]
    assert texts == ["keep ", "", "kept"]
    # Without the depth the old walk showed the middle paragraph; the floor at 0 keeps " nested" hidden.
    assert helper_mod.Uno.visible_text(paras[2]) == "tail kept"
