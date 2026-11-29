"""B1 through the real Writer helper with stubbed UNO: outline levels, sections, find, selection.

Extends the A6 fakes (`test_writer.py`) with text positions: a position is
(paragraph, raw character offset), counting tracked-deleted text as
LibreOffice's model does. A cursor's paragraph enumeration is clipped to
the cursor's range, as LibreOffice's is. `test_writer_live.py` repeats the
checks in LibreOffice.
"""

from __future__ import annotations

import types

import pytest

from cb_live_office_mcp_server.errors import ErrorCode
from cb_live_office_mcp_server.model import Capability, paragraph_hash

from .test_writer import (  # noqa: F401  (fixtures)
    Doc,
    Enum,
    Paragraph,
    Portion,
    Table,
    backend,
    helper,
    helper_mod,
    office,
    office_error,
    tools,
)

_WIDE = ("Text", "TextField")


def _width(p: Portion) -> int:
    return len(p.getString()) if p.TextPortionType in _WIDE else 0


def clip(portions, lo, hi):
    out, pos = [], 0
    for p in portions:
        w = _width(p)
        if w == 0:
            if lo <= pos <= hi:
                out.append(p)
        else:
            a, b = max(pos, lo), min(pos + w, hi)
            if a < b:
                out.append(Portion("Text", p.getString()[a - pos : b - pos]) if p.TextPortionType == "Text" else p)
        pos += w
    return out


class Pos:
    """A collapsed text range. para=None: somewhere outside the body text (a table cell, a header)."""

    def __init__(self, para, off):
        self.para, self.off = para, off

    def getStart(self):
        return self

    def getEnd(self):
        return self


class Range:
    def __init__(self, start: Pos, end: Pos):
        self.start, self.end = start, end

    def getStart(self):
        return self.start

    def getEnd(self):
        return self.end


class Para(Paragraph):
    def __init__(self, portions, style="Standard", level=None):
        super().__init__(portions, style)
        if level is not None:
            self.OutlineLevel = level

    @property
    def width(self):
        return sum(_width(p) for p in self.portions)

    def getStart(self):
        return Pos(self, 0)

    def getEnd(self):
        return Pos(self, self.width)


def p(text, style="Standard", level=None):
    return Para([Portion("Text", text)], style, level)


class Clipped:
    """A paragraph as a cursor's enumeration returns it: only the part inside the range."""

    def __init__(self, portions):
        self.portions = portions

    def supportsService(self, name):
        return name == "com.sun.star.text.Paragraph"

    def createEnumeration(self):
        return Enum(self.portions)


class SelDoc(Doc):
    def __init__(self, *args, **kw):
        super().__init__(*args, **kw)
        self.selection = None
        self.view_writes: list[str] = []

    def _key(self, r):
        r = r.getStart()
        if r.para is None or r.para not in self.body:
            raise ValueError("IllegalArgumentException: range is not in this text")
        return (self.body.index(r.para), r.off)

    def getText(self):
        doc = self

        class Cursor(Range):
            def gotoRange(self, r, expand):
                self.end = r.getStart()
                if not expand:
                    self.start = self.end

            def createEnumeration(self):
                a, b = sorted((self.start, self.end), key=doc._key)
                out = []
                for i in range(doc.body.index(a.para), doc.body.index(b.para) + 1):
                    el = doc.body[i]
                    if isinstance(el, Para):
                        lo = a.off if el is a.para else 0
                        hi = b.off if el is b.para else el.width
                        out.append(Clipped(clip(el.portions, lo, hi)))
                return Enum(out)

        def compare(x, y):  # XTextRangeCompare.compareRegionStarts
            kx, ky = doc._key(x), doc._key(y)
            return 1 if kx < ky else 0 if kx == ky else -1

        return types.SimpleNamespace(
            createEnumeration=lambda: Enum(self.body),
            compareRegionStarts=compare,
            createTextCursorByRange=lambda r: (doc._key(r), Cursor(r.getStart(), r.getStart()))[1],
        )

    def getCurrentController(self):
        doc = self
        frame = types.SimpleNamespace(getTitle=lambda: self.title)

        def select(_):
            doc.view_writes.append("select")

        return types.SimpleNamespace(getFrame=lambda: frame, getSelection=lambda: self.selection, select=select)

    def select(self, a, a_off, b=None, b_off=None):
        """The user selects from body element a at raw offset a_off to b/b_off (default: a cursor)."""
        b = a if b is None else b
        b_off = a_off if b_off is None else b_off
        self.selection = TextRanges([Range(Pos(self.body[a], a_off), Pos(self.body[b], b_off))])


class TextRanges:
    def __init__(self, ranges, service="com.sun.star.text.TextRanges"):
        self.ranges, self.service = ranges, service

    def supportsService(self, name):
        return name == self.service

    def getCount(self):
        return len(self.ranges)

    def getByIndex(self, i):
        return self.ranges[i]


def nested_doc():
    """Nested headings, a custom-style heading, a table, a tracked deletion."""
    return SelDoc(1, "Untitled 1", [
        p("Report", "Heading 1"),  # 0
        p("Intro text."),  # 1
        p("Background", "Heading 2"),  # 2
        p("Some history."),  # 3
        p("Details", "Heading 3"),  # 4
        Table(),
        Para([  # 5
            Portion("Text", "The quick "),
            Portion("Redline", redline="Delete", start=True),
            Portion("Text", "lazy "),
            Portion("Redline", redline="Delete", start=False),
            Portion("Text", "fox."),
        ]),
        p("Zusammenfassung", "Kapitel", level=2),  # 6: a custom style at outline level 2
        p("Summary text."),  # 7
        p("Appendix", "Heading 1"),  # 8
        p("Quote", "Quotations", level=10),  # 9: LibreOffice body text is level 0; > 9 is too
    ])


@pytest.fixture
def doc(office, helper):
    d = nested_doc()
    office.docs.append(d)
    office.current = d
    helper.start()
    return d


async def test_reads_carry_outline_levels(doc, tools):
    paras = (await tools.call("read", {"format": "json"}))["paragraphs"]
    assert [(x.text, x.level) for x in paras] == [
        ("Report", 1), ("Intro text.", 0), ("Background", 2), ("Some history.", 0), ("Details", 3),
        ("The quick fox.", 0), ("Zusammenfassung", 2), ("Summary text.", 0), ("Appendix", 1), ("Quote", 0),
    ]
    md = await tools.call("read", {"start": 6, "end": 7})
    assert md.splitlines()[1] == f"6 {paragraph_hash('Zusammenfassung')} | ## Zusammenfassung"


async def test_outline_levels_indices_and_section_ends(doc, tools):
    out = await tools.call("get_outline", {})
    assert out["document"] == "lo1" and out["total"] == 10
    assert [(h["index"], h["level"], h["text"], h["end"]) for h in out["headings"]] == [
        (0, 1, "Report", 8), (2, 2, "Background", 6), (4, 3, "Details", 6), (6, 2, "Zusammenfassung", 8),
        (8, 1, "Appendix", 10),
    ]


async def test_heading_section_read(doc, tools):
    sec = await tools.call("read", {"heading": "Background", "format": "json"})
    assert (sec["start"], sec["end"], sec["heading"]) == (2, 6, "Background")
    assert [x.text for x in sec["paragraphs"]] == ["Background", "Some history.", "Details", "The quick fox."]
    md = await tools.call("read", {"heading": 4})
    assert md.splitlines()[0] == "document lo1: section 'Details', paragraphs 4..5 (the body has 10)"


async def test_find_reports_paragraph_context_and_heading(doc, tools):
    r = await tools.call("find", {"query": "fox"})
    [m] = r["matches"]
    assert (m["paragraph"], m["start"], m["before"], m["after"]) == (5, 10, "The quick ", ".")
    assert m["heading"] == {"index": 4, "level": 3, "text": "Details"}
    assert (await tools.call("find", {"query": "lazy"}))["total"] == 0  # tracked deletion: not visible


async def test_selection_in_one_paragraph_and_its_context(doc, tools):
    doc.select(3, 5, 3, 12)  # "history"
    s = await tools.call("get_selection", {})
    assert s["text"] == "history" and s["collapsed"] is False
    assert s["start"] == {"paragraph": 3, "offset": 5} and s["end"] == {"paragraph": 3, "offset": 12}
    assert (s["before"], s["after"]) == ("Some ", ".")
    assert [h["text"] for h in s["headings"]] == ["Report", "Background"]
    assert s["previous"]["text"] == "Background" and s["next"]["text"] == "Details"
    assert s["paragraphs"][0]["hash"] == paragraph_hash("Some history.")
    assert doc.view_writes == []  # never moves the selection


async def test_selection_offsets_skip_tracked_deletions_and_backward_selections_work(doc, tools):
    body = doc.body
    # Raw "The quick lazy fox.": from inside "lazy " (raw 12) to after "fox" (raw 18).
    doc.selection = TextRanges([Range(Pos(body[6], 18), Pos(body[6], 12))])  # backward
    s = await tools.call("get_selection", {})
    assert s["start"] == {"paragraph": 5, "offset": 10} and s["end"] == {"paragraph": 5, "offset": 13}
    assert s["text"] == "fox"


async def test_selection_across_paragraphs_and_a_table(doc, tools):
    doc.select(4, 3, 6, 3)  # "ails" .. table .. "The"
    s = await tools.call("get_selection", {})
    assert s["text"] == "ails\nThe"
    assert (s["start"]["paragraph"], s["end"]["paragraph"]) == (4, 5)
    assert [x["index"] for x in s["paragraphs"]] == [4, 5]


async def test_cursor_at_a_heading(doc, tools):
    doc.select(9, 0)  # body element 9: the table counts in the fake's body list
    s = await tools.call("get_selection", {})
    assert s["collapsed"] is True and s["text"] == ""
    assert s["headings"] == [{"index": 8, "level": 1, "text": "Appendix"}]
    assert s["next"]["text"] == "Quote" and s["after"] == "Appendix"


async def test_selection_outside_the_body_is_unsupported(doc, tools):
    doc.selection = TextRanges([Range(Pos(None, 0), Pos(None, 2))])  # a table cell
    err = await office_error(tools.call("get_selection", {}))
    assert err.code is ErrorCode.UNSUPPORTED and "table" in err.message
    doc.selection = TextRanges([], service="com.sun.star.drawing.ShapeCollection")
    err = await office_error(tools.call("get_selection", {}))
    assert err.code is ErrorCode.UNSUPPORTED and "no text is selected" in err.message


async def test_writer_reports_selection_capability(backend):
    assert Capability.SELECTION in backend.capabilities()
