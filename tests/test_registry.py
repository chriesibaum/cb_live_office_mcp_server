"""A4: resolve connected documents.

Two fake editors play Word and Writer, so ids, activation, titles and
disconnects are exercised without either office suite. Tools are called
through `ToolSet`, the same path the daemon uses.
"""

import uuid

import pytest

from cb_live_office_mcp_server.daemon import Daemon
from cb_live_office_mcp_server.errors import ErrorCode, InvalidRequest, OfficeError
from cb_live_office_mcp_server.fake import FakeBackend
from cb_live_office_mcp_server.model import Editor
from cb_live_office_mcp_server.registry import DocumentRegistry
from cb_live_office_mcp_server.tools import ToolSet

from .conftest import RawClient


@pytest.fixture
def word():
    return FakeBackend(Editor.WORD)


@pytest.fixture
def writer():
    return FakeBackend(Editor.WRITER)


@pytest.fixture
def tools(word, writer):
    return ToolSet(DocumentRegistry([word, writer]))


async def docs(tools):
    return {d.id: d.to_dict() for d in await tools.call("list_documents", {})}


async def read_doc(tools, document=None):
    args = {"format": "json"} if document is None else {"document": document, "format": "json"}
    result = await tools.call("read", args)
    return result["document"], [p.text for p in result["paragraphs"]]


async def error(coro) -> OfficeError:
    with pytest.raises(OfficeError) as raised:
        await coro
    return raised.value


# --- ids and list_documents ------------------------------------------------


async def test_list_documents_has_id_title_editor_tracking(tools, word, writer):
    word.add_document("wk-1", "Report.docx", ["Word text."], track_changes=True)
    writer.add_document("uid-7", "Notes.odt", ["Writer text."])
    assert await docs(tools) == {
        "w1": {"id": "w1", "title": "Report.docx", "editor": "word", "track_changes": True, "active": False},
        "lo1": {"id": "lo1", "title": "Notes.odt", "editor": "writer", "track_changes": False, "active": True},
    }


async def test_tracking_state_is_live(tools, writer):
    writer.add_document("k", "Notes.odt", ["x"])
    assert (await docs(tools))["lo1"]["track_changes"] is False
    writer.user_set_tracking("k", True)  # the user flips it in the editor
    assert (await docs(tools))["lo1"]["track_changes"] is True


async def test_ids_are_per_editor_and_stable(tools, word, writer):
    word.add_document("a", "A", ["a"])
    writer.add_document("b", "B", ["b"])
    word.add_document("c", "C", ["c"])
    assert list(await docs(tools)) == ["w1", "lo1", "w2"]
    word.user_activate("a")
    word.user_rename("c", "C renamed.docx")  # Save As keeps the document
    word.user_close("a")
    listed = await docs(tools)
    assert list(listed) == ["lo1", "w2"]
    assert listed["w2"]["title"] == "C renamed.docx"


async def test_ids_are_not_reused_after_close(tools, word):
    word.add_document("a", "A", ["a"])
    word.user_close("a")
    word.add_document("a", "A", ["a again"])  # reopened, even with the same key
    assert list(await docs(tools)) == ["w2"]
    assert (await error(read_doc(tools, "w1"))).code is ErrorCode.DOCUMENT_NOT_FOUND


async def test_documents_found_by_listing_get_ids(word, writer):
    """Documents open before the registry attached, or whose event was missed."""
    writer.add_document("pre", "Opened earlier", ["x"], active=False)
    tools = ToolSet(DocumentRegistry([word, writer]))
    writer.set_listener(None)  # events lost
    writer.add_document("late", "No event", ["y"], active=False)
    assert [(d["id"], d["title"]) for d in (await docs(tools)).values()] == [
        ("lo1", "Opened earlier"),
        ("lo2", "No event"),
    ]


async def test_missed_close_event_is_reconciled(tools, writer):
    writer.add_document("a", "A", ["a"])
    writer.add_document("b", "B", ["b"])
    writer.user_close("a", notify=False)
    assert list(await docs(tools)) == ["lo2"]


# --- unsaved documents and titles -------------------------------------------


async def test_unsaved_documents_are_addressable(tools, word, writer):
    word.add_document("k1", "Document1", ["Unsaved Word."])
    writer.add_document("k2", "Untitled 1", ["Unsaved Writer."])
    assert await read_doc(tools, "w1") == ("w1", ["Unsaved Word."])
    assert await read_doc(tools, "lo1") == ("lo1", ["Unsaved Writer."])
    assert await read_doc(tools, "Document1") == ("w1", ["Unsaved Word."])
    assert await read_doc(tools, "Untitled 1") == ("lo1", ["Unsaved Writer."])


@pytest.mark.parametrize("second", ["word", "writer"])
async def test_duplicate_titles_are_ambiguous(tools, word, writer, second):
    word.add_document("k1", "Draft", ["one"])
    (word if second == "word" else writer).add_document("k2", "Draft", ["two"])
    err = await error(read_doc(tools, "Draft"))
    assert err.code is ErrorCode.AMBIGUOUS
    ids = err.details["candidates"]
    assert len(ids) == 2 and ids[0] == "w1"
    # ids still work, and a rename makes the title unique again
    assert (await read_doc(tools, ids[1]))[1] == ["two"]
    (word if second == "word" else writer).user_rename("k2", "Draft v2")
    assert await read_doc(tools, "Draft") == ("w1", ["one"])


async def test_id_wins_over_a_title_that_looks_like_an_id(tools, word):
    word.add_document("k1", "First", ["first"])
    word.add_document("k2", "w1", ["titled w1"])
    assert await read_doc(tools, "w1") == ("w1", ["first"])


async def test_unknown_document(tools, word):
    word.add_document("k1", "A", ["a"])
    err = await error(read_doc(tools, "Nope"))
    assert err.code is ErrorCode.DOCUMENT_NOT_FOUND
    assert err.details == {"open": ["w1"]}
    with pytest.raises(InvalidRequest):
        await read_doc(tools, "")


# --- omitted target: most recently active document --------------------------


async def test_omitted_target_uses_most_recently_active(tools, word, writer):
    word.add_document("a", "A", ["a"])
    word.add_document("b", "B", ["b"])
    writer.add_document("c", "C", ["c"])
    assert (await read_doc(tools))[0] == "lo1"  # opened last
    word.user_activate("a")
    assert (await read_doc(tools))[0] == "w1"
    word.user_activate("b")
    assert (await read_doc(tools))[0] == "w2"
    writer.user_activate("c")
    assert (await read_doc(tools))[0] == "lo1"
    assert [d["id"] for d in (await docs(tools)).values() if d["active"]] == ["lo1"]
    result = await tools.call("get_track_changes", {})
    assert result["document"] == "lo1"


async def test_closing_active_falls_back_to_other_editor(tools, word, writer):
    word.add_document("a", "A", ["a"])
    writer.add_document("c", "C", ["c"])
    writer.user_close("c")
    assert (await read_doc(tools))[0] == "w1"


async def test_editor_reporting_no_active_document(tools, word, writer):
    word.add_document("a", "A", ["a"])
    writer.add_document("c", "C", ["c"])
    writer.user_activate(None)  # e.g. LibreOffice Start Center has focus
    assert (await read_doc(tools))[0] == "w1"
    word.user_activate(None)
    err = await error(read_doc(tools))
    assert err.code is ErrorCode.DOCUMENT_NOT_FOUND
    assert err.message == "no active document"
    assert err.details == {"open": ["w1", "lo1"]}
    assert (await read_doc(tools, "lo1"))[0] == "lo1"  # explicit ids still work


async def test_listed_but_never_activated_is_not_a_default(tools, writer):
    writer.add_document("a", "A", ["a"], active=False)
    err = await error(read_doc(tools))
    assert (err.code, err.message) == (ErrorCode.DOCUMENT_NOT_FOUND, "no active document")
    writer.user_activate("a")
    assert (await read_doc(tools))[0] == "lo1"


# --- no editor vs no active document ----------------------------------------


async def test_no_editor_connected_vs_no_document(word, writer):
    word.connected = writer.connected = False
    tools = ToolSet(DocumentRegistry([word, writer]))
    for call in (tools.call("list_documents", {}), read_doc(tools), read_doc(tools, "w1")):
        assert (await error(call)).code is ErrorCode.NO_EDITOR_CONNECTED

    writer.connected = True  # LibreOffice running, but no document open
    assert await docs(tools) == {}
    err = await error(read_doc(tools))
    assert (err.code, err.message) == (ErrorCode.DOCUMENT_NOT_FOUND, "no document is open")


async def test_no_backends_at_all():
    tools = ToolSet(DocumentRegistry([]))
    assert (await error(read_doc(tools))).code is ErrorCode.NO_EDITOR_CONNECTED


# --- disconnects ---------------------------------------------------------------


async def test_editor_disconnect_drops_only_its_documents(tools, word, writer):
    word.add_document("a", "A", ["a"])
    writer.add_document("c", "C", ["c"])
    word.user_activate("a")
    word.user_quit()  # task pane closed
    assert list(await docs(tools)) == ["lo1"]
    assert (await read_doc(tools))[0] == "lo1"  # default falls back to Writer
    err = await error(read_doc(tools, "w1"))
    assert err.code is ErrorCode.NO_EDITOR_CONNECTED
    assert "task pane" in err.hint


async def test_disconnect_without_event_is_reconciled(tools, word, writer):
    word.add_document("a", "A", ["a"])
    writer.add_document("c", "C", ["c"])
    word.connected = False  # connection lost, no event
    word.docs.clear()
    assert list(await docs(tools)) == ["lo1"]


async def test_reconnect_gives_fresh_ids(tools, writer):
    writer.add_document("a", "A", ["a"])
    writer.user_quit()  # LibreOffice quit
    assert (await error(read_doc(tools, "lo1"))).code is ErrorCode.NO_EDITOR_CONNECTED
    writer.connected = True  # restarted; the daemon kept running
    writer.add_document("a", "A", ["a"])
    assert await read_doc(tools) == ("lo2", ["a"])


# --- through the daemon socket --------------------------------------------------


async def test_daemon_resolves_and_records_daemon_ids(paths, word, writer):
    word.add_document("wk", "Document1", ["Word body."])
    writer.add_document("lk", "Document1", ["Writer body."])
    d = Daemon(paths, [word, writer])
    await d.start()
    try:
        c = await RawClient.open(paths)
        sid = (await c.call("hello", {"session": str(uuid.uuid4())}))["result"]["session"]["id"]
        read = await c.call("call_tool", {"name": "read", "arguments": {"format": "json"}})
        assert read["result"]["document"] == "lo1"
        assert d.sessions[sid].last_action.document == "lo1"
        amb = await c.call("call_tool", {"name": "read", "arguments": {"document": "Document1"}})
        assert amb["error"]["code"] == "AMBIGUOUS"
        assert amb["error"]["details"]["candidates"] == ["w1", "lo1"]
        await c.close()
    finally:
        await d.close()
