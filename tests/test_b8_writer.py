"""B8 through the real Writer helper with stubbed UNO: replies (ParentName) and resolution (Resolved).

The stubs cannot insert text content, so `Uno.insert_comment` (run live in
test_writer_live.py) is replaced by a recorder; thread lookup, parent
naming, undo contexts and answers are the real helper code. The
`parent_name` write in `insert_comment` is tested on its own.
"""

from __future__ import annotations

import types

import pytest

from cb_live_office_mcp_server.errors import ErrorCode
from cb_live_office_mcp_server.model import AgentSettings

from .test_b7_writer import Anchor, CommentDoc, Field
from .test_writer import (  # noqa: F401  (fixtures)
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


class TextAnchor(Anchor):
    """An anchor a reply can be placed after."""

    def getEnd(self):
        return ("end", self._start.pos)

    def getText(self):
        return types.SimpleNamespace(createTextCursorByRange=lambda at: ("cursor", at))


class LiveField(Field):
    def __init__(self, *args, props=("ParentName", "Resolved"), **kw):
        super().__init__(*args, **kw)
        self._props, self.writes = props, []

    def getPropertySetInfo(self):
        return types.SimpleNamespace(hasPropertyByName=lambda name: name in self._props)

    def __setattr__(self, name, value):
        if name == "Resolved" and hasattr(self, "writes"):
            self.writes.append((name, value))
        super().__setattr__(name, value)


class UndoDoc(CommentDoc):
    def __init__(self, *args, **kw):
        super().__init__(*args, **kw)
        self.undo_log: list = []
        log = self.undo_log
        self._undo = types.SimpleNamespace(enterUndoContext=lambda t: log.append(("enter", t)),
                                           leaveUndoContext=lambda: log.append(("leave",)))

    def getUndoManager(self):
        return self._undo


@pytest.fixture
def doc(office, helper):
    d = UndoDoc(1, "B8", [para("Title", "Heading 1"),
                          Paragraph([Portion("Text", "The "), Portion("Annotation"), Portion("Text", "cat sat."),
                                     Portion("AnnotationEnd")]),
                          para("The cat ran.")], tracking=False)
    d.fields = [
        LiveField("__Annotation__1", "Susan", "Why?", TextAnchor(11, "cat")),
        LiveField("__Annotation__2", "Tom", "Because.", TextAnchor(11, "cat"), parent="__Annotation__1"),
        LiveField("__Annotation__3", "Ann", "Other", TextAnchor(21, "ran")),
    ]
    office.docs.append(d)
    office.current = d
    helper.start()
    return d


@pytest.fixture
def inserts(helper_mod, monkeypatch, doc):
    out = []

    def insert(self, d, cursor, content, absorb, parent_name=None):
        out.append((cursor, content, absorb, parent_name, list(d.undo_log)))
        f = LiveField(f"__Annotation__{len(d.fields) + 9}", "Profile User", content, TextAnchor(11, ""),
                      parent=parent_name or "")
        d.fields.append(f)
        return f

    monkeypatch.setattr(helper_mod.Uno, "insert_comment", insert)
    return out


async def test_reply_names_its_parent_in_one_undo_context(doc, tools, inserts):
    r = await tools.call("add_comment", {"text": "Agreed.", "reply_to": "__Annotation__1"}, AgentSettings("Hobbes"))
    # A point comment at the end of the parent's anchor, inside the undo context.
    assert inserts == [(("cursor", ("end", 11)), "[Hobbes] Agreed.", False, "__Annotation__1",
                        [("enter", "Hobbes: reply")])]
    assert doc.undo_log == [("enter", "Hobbes: reply"), ("leave",)]
    assert (r["id"], r["parent_id"], r["anchor_text"], r["paragraph"], r["author"]) == (
        "__Annotation__12", "__Annotation__1", "", 1, "Profile User")
    [top, _] = (await tools.call("list_comments", {}))["comments"]
    assert [x["id"] for x in top["replies"]] == ["__Annotation__2", "__Annotation__12"]


async def test_reply_to_a_reply_nests_under_it_but_reports_the_root(doc, tools, inserts):
    r = await tools.call("add_comment", {"text": "x", "reply_to": "__Annotation__2"})
    assert inserts[0][3] == "__Annotation__2"  # as LibreOffice's UI nests it
    assert r["parent_id"] == "__Annotation__1"


async def test_reply_refusals_write_nothing(doc, tools, inserts):
    err = await office_error(tools.call("add_comment", {"text": "x", "reply_to": "__Annotation__99"}))
    assert err.code is ErrorCode.CONFLICT_NOT_FOUND
    doc.fields.append(LiveField("", "Ann", "Unnamed", TextAnchor(1, "")))
    unnamed = [c for c in (await tools.call("list_comments", {}))["comments"] if c["text"] == "Unnamed"][0]["id"]
    err = await office_error(tools.call("add_comment", {"text": "x", "reply_to": unnamed}))
    assert err.code is ErrorCode.UNSUPPORTED and doc.fields[-1].Name == ""  # nothing written to it (D42)
    doc.fields[0]._props = ("Resolved",)  # an editor without ParentName
    err = await office_error(tools.call("add_comment", {"text": "x", "reply_to": "__Annotation__1"}))
    assert err.code is ErrorCode.UNSUPPORTED
    assert inserts == [] and doc.undo_log == []


async def test_resolve_sets_only_that_comment_in_one_undo_context(doc, tools):
    r = await tools.call("resolve_comment", {"comment_id": "__Annotation__3"}, AgentSettings("Hobbes"))
    assert r == {"document": "lo1", "id": "__Annotation__3", "resolved": True}
    assert doc.fields[2].writes == [("Resolved", True)]
    assert doc.fields[0].writes == [] and doc.fields[1].writes == []
    assert doc.undo_log == [("enter", "Hobbes: resolve comment"), ("leave",)]
    await tools.call("resolve_comment", {"comment_id": "__Annotation__3", "resolved": False})
    assert doc.fields[2].Resolved is False
    listed = (await tools.call("list_comments", {}))["comments"]
    assert [c["resolved"] for c in listed] == [False, False]


async def test_resolve_refusals_write_nothing(doc, tools):
    err = await office_error(tools.call("resolve_comment", {"comment_id": "__Annotation__2"}))
    assert err.code is ErrorCode.UNSUPPORTED and "__Annotation__1" in err.hint
    err = await office_error(tools.call("resolve_comment", {"comment_id": "nope"}))
    assert err.code is ErrorCode.CONFLICT_NOT_FOUND
    doc.fields[0]._props = ("ParentName",)  # an editor without Resolved
    err = await office_error(tools.call("resolve_comment", {"comment_id": "__Annotation__1"}))
    assert err.code is ErrorCode.UNSUPPORTED
    assert all(f.writes == [] for f in doc.fields) and doc.undo_log == []


def test_insert_comment_sets_parent_before_inserting(helper_mod):
    log = []

    class Text:
        def insertTextContent(self, cursor, content, absorb):
            log.append(("insert", absorb, content.ParentName, content.Author))
            content.Name = ""

    cursor = types.SimpleNamespace(getText=Text)
    doc = types.SimpleNamespace(createInstance=lambda name: types.SimpleNamespace(Name="", ParentName=""))
    office = helper_mod.Uno(None)
    office.config = lambda path: types.SimpleNamespace(givenname="Susan", sn="", initials="S")
    ann = office.insert_comment(doc, cursor, "[A] x", False, parent_name="__Annotation__1")
    assert log == [("insert", False, "__Annotation__1", "Susan")]
    assert ann.Name.startswith("__Annotation__cblo")  # a point reply gets an id


async def test_thread_replies_go_by_date_not_field_order(doc, tools):
    # A point reply can enumerate before an earlier range reply (live LO 26.2).
    doc.fields[1:2] = [
        LiveField("__Annotation__5", "Profile User", "Later", TextAnchor(11, ""), parent="__Annotation__1", year=2027),
        LiveField("__Annotation__2", "Tom", "Because.", TextAnchor(11, "cat"), parent="__Annotation__1"),
    ]
    [top, _] = (await tools.call("list_comments", {}))["comments"]
    assert [x["id"] for x in top["replies"]] == ["__Annotation__2", "__Annotation__5"]
