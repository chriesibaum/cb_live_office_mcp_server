"""B7 through the real Writer helper with stubbed UNO: comment threads, anchors, D37.

The stubs cannot insert text content, so the helper's write step
(`_write_comment`, run live in test_writer_live.py) is replaced by a recorder;
the anchor resolution, threading, ordering and answers are the real helper
code. `Uno.insert_comment` (author, initials and date from the profile, D37)
is tested on its own with a recording text.
"""

from __future__ import annotations

import types

import pytest

from cb_live_office_mcp_server.errors import ErrorCode
from cb_live_office_mcp_server.model import AgentSettings, paragraph_hash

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
    para,
    tools,
)


class At:
    def __init__(self, pos):
        self.pos = pos


class Anchor:
    def __init__(self, pos, text):
        self._start, self._text = At(pos), text

    def getStart(self):
        return self._start

    def getString(self):
        return self._text


class Field:
    """An Annotation text field as UNO shows it."""

    def __init__(self, name, author, content, anchor, parent="", resolved=False, year=2026):
        self.Name, self.Author, self.Content, self.ParentName, self.Resolved = name, author, content, parent, resolved
        self.DateTimeValue = types.SimpleNamespace(Year=year, Month=1, Day=2, Hours=3, Minutes=4, Seconds=5)
        self._anchor = anchor

    def supportsService(self, name):
        return name == "com.sun.star.text.textfield.Annotation"

    def getAnchor(self):
        if self._anchor is None:
            raise RuntimeError("IllegalArgumentException")  # e.g. in a header
        return self._anchor


class Body:
    def __init__(self, doc):
        self.doc = doc

    def createEnumeration(self):
        return Enum(self.doc.body)

    def compareRegionStarts(self, a, b):  # noqa: N802  (UNO spelling)
        return (a.pos < b.pos) - (a.pos > b.pos)


class CommentDoc(Doc):
    def __init__(self, *args, **kw):
        super().__init__(*args, **kw)
        self.fields: list = []

    def getText(self):
        for i, p in enumerate(self.body):
            p.pos = 10 * i
        return Body(self)

    def getTextFields(self):
        return types.SimpleNamespace(createEnumeration=lambda: Enum(self.fields))


TEXTS = ["Title", "The cat sat.", "The cat ran."]


@pytest.fixture
def doc(office, helper):
    d = CommentDoc(1, "B7", [para("Title", "Heading 1"),
                             Paragraph([Portion("Text", "The "), Portion("Annotation"), Portion("Text", "cat sat."),
                                        Portion("AnnotationEnd")]),
                             para("The cat ran.")], tracking=False)
    office.docs.append(d)
    office.current = d
    helper.start()
    return d


@pytest.fixture
def writes(helper_mod, monkeypatch, doc):
    out = []

    def write(self, d, p, located, expect, content, undo_title):
        out.append((d.body.index(p), located is not None, expect, content, undo_title))
        f = Field(f"__Annotation__{len(d.fields) + 9}", "Profile User", content, Anchor(p.pos + 1, expect))
        d.fields.append(f)
        return f

    monkeypatch.setattr(helper_mod.Methods, "_write_comment", write)
    return out


async def test_list_threads_order_and_resolved(doc, tools):
    doc.fields = [
        Field("__Annotation__2", "Tom", "Later one", Anchor(21, "ran")),
        Field("__Annotation__1", "Susan", "Why?", Anchor(11, "cat"), resolved=True),
        Field("__Annotation__3", "Tom", "Because.", Anchor(11, "cat"), parent="__Annotation__1"),
        Field("__Annotation__4", "Susan", "Re: because.", Anchor(11, "cat"), parent="__Annotation__3"),
        Field("", "Ann", "In the header", None, year=0),
    ]
    r = await tools.call("list_comments", {})
    tops = r["comments"]
    # Document order; the header comment (no body paragraph) comes last with a helper-held id.
    assert [(c["id"], c.get("paragraph")) for c in tops[:2]] == [("__Annotation__1", 1), ("__Annotation__2", 2)]
    assert tops[2]["id"].startswith("lc") and tops[2]["text"] == "In the header"
    first = tops[0]
    assert (first["author"], first["text"], first["anchor_text"], first["resolved"], first["date"]) == (
        "Susan", "Why?", "cat", True, "2026-01-02T03:04:05")
    # A reply to a reply joins the root's thread.
    assert [(x["author"], x["parent_id"]) for x in first["replies"]] == [
        ("Tom", "__Annotation__1"), ("Susan", "__Annotation__1")]
    assert "date" not in tops[2] and "paragraph" not in tops[2]


async def test_unnamed_comment_keeps_its_id_between_reads(doc, tools):
    doc.fields = [Field("", "Ann", "Point comment", Anchor(1, ""))]
    a = (await tools.call("list_comments", {}))["comments"][0]["id"]
    b = (await tools.call("list_comments", {}))["comments"][0]["id"]
    assert a == b and a.startswith("lc")


async def test_add_on_text_may_overlap_another_comment(doc, tools, writes):
    r = await tools.call("add_comment", {"text": "Look.", "anchor": "The cat sat."}, AgentSettings("Hobbes"))
    assert writes == [(1, True, "The cat sat.", "[Hobbes] Look.", "Hobbes: comment")]
    assert (r["document"], r["text"], r["anchor_text"], r["paragraph"]) == ("lo1", "[Hobbes] Look.", "The cat sat.", 1)
    assert r["author"] == "Profile User" and r["id"] == "__Annotation__9"


async def test_add_on_a_paragraph_needs_no_tracking(doc, tools, writes):
    assert doc.RecordChanges is False
    await tools.call("add_comment", {"text": "x", "paragraph": 2, "expect_hash": paragraph_hash("The cat ran.")})
    assert writes == [(2, False, "The cat ran.", "[Calvin & Hobbes] x", "Calvin & Hobbes: comment")]
    assert doc.RecordChanges is False


async def test_refusals_write_nothing(doc, tools, writes):
    assert (await office_error(tools.call("add_comment", {"text": "x", "anchor": "cat"}))).code is ErrorCode.AMBIGUOUS
    assert (await office_error(tools.call("add_comment", {"text": "x", "anchor": "dog"}))).code is (
        ErrorCode.CONFLICT_NOT_FOUND)
    err = await office_error(tools.call("add_comment", {"text": "x", "paragraph": 2, "expect_hash": "abcdabcd"}))
    assert err.code is ErrorCode.CONFLICT_CHANGED
    doc.body[2] = Paragraph([Portion("Text", "Page "), Portion("TextField", "7")])
    err = await office_error(tools.call("add_comment", {"text": "x", "anchor": "Page 7"}))
    assert err.code is ErrorCode.UNSUPPORTED and "field" in err.message
    assert writes == []


def test_locate_allows_comment_anchors_only_when_asked(helper_mod):
    p = Paragraph([Portion("Text", "The "), Portion("Annotation"), Portion("Text", "cat")])
    segs = helper_mod.portion_segments(p)
    assert isinstance(helper_mod.locate(segs, 0, 7), str)  # edits never span a comment anchor
    assert not isinstance(helper_mod.locate(segs, 0, 7, allow=("Annotation", "AnnotationEnd")), str)


def test_agent_comment_gets_profile_author_and_time(helper_mod):
    """D37: only the new comment's Author, Initials and Date are written, from the profile and the clock."""
    log = []

    class Text:
        def createTextCursorByRange(self, at):
            return types.SimpleNamespace(gotoRange=lambda end, expand: log.append(("goto", end, expand)),
                                         getText=lambda: self)

        def insertTextContent(self, cursor, content, absorb):
            log.append(("insert", absorb, content.Author, content.Initials, content.Content))
            content.Name = "__Annotation__42"

    cursor = types.SimpleNamespace(getText=Text, getStart=lambda: "s", getEnd=lambda: "e")
    doc = types.SimpleNamespace(createInstance=lambda name: types.SimpleNamespace(Name=""))
    office = helper_mod.Uno(None)
    office.config = lambda path: types.SimpleNamespace(givenname=" Susan ", sn="Smith", initials="SS")
    ann = office.insert_comment(doc, cursor, "[Calvin & Hobbes] Hi", absorb=True)
    assert log == [("goto", "e", True), ("insert", True, "Susan Smith", "SS", "[Calvin & Hobbes] Hi")]
    assert ann.DateTimeValue.Year >= 2026 and ann.Name == "__Annotation__42"
