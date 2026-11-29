"""B10 through the real Writer helper with stubbed UNO: the agent cursor in the frame's status bar.

The stubbed frame records what the helper does with its `XStatusIndicator`;
the document stubs record nothing else, so any other call would fail. The
no-document-change checks against a real LibreOffice are in
test_writer_live.py.
"""

from __future__ import annotations

import types

import pytest

from cb_live_office_mcp_server import writer
from cb_live_office_mcp_server.cursor import CursorBoard, CursorState
from cb_live_office_mcp_server.errors import ErrorCode
from cb_live_office_mcp_server.model import Capability, ParagraphTarget, paragraph_hash
from cb_live_office_mcp_server.registry import DocumentRegistry
from cb_live_office_mcp_server.tools import ToolSet
from cb_live_office_mcp_server.writer import WriterBackend

from .conftest import wait_until
from .test_writer import (  # noqa: F401  (fixtures)
    Doc,
    backend,
    helper,
    helper_mod,
    office,
    office_error,
    sample_doc,
    tools,
)


class Indicator:
    def __init__(self):
        self.log: list[tuple] = []

    def start(self, text, rng):
        self.log.append(("start", text, rng))

    def setText(self, text):  # noqa: N802  (UNO)
        self.log.append(("setText", text))

    def end(self):
        self.log.append(("end",))

    @property
    def text(self):
        texts = [e[1] for e in self.log if e[0] in ("start", "setText")]
        return None if not texts or self.log[-1] == ("end",) else texts[-1]


def with_status_bar(doc: Doc, has_bar: bool = True) -> list[Indicator]:
    """Give the stub document a frame that creates status indicators."""
    made: list[Indicator] = []

    def create():
        if not has_bar:
            return None
        made.append(Indicator())
        return made[-1]

    frame = types.SimpleNamespace(getTitle=lambda: doc.title, createStatusIndicator=create)
    doc.getCurrentController = lambda: types.SimpleNamespace(getFrame=lambda: frame)
    return made


def test_writer_declares_the_cursor_capability(paths):
    assert Capability.CURSOR_STATUS in WriterBackend(writer.helper_socket(paths)).capabilities()


async def test_show_starts_one_indicator_updates_and_ends_it(helper, office, backend, tools):
    doc = sample_doc()
    made = with_status_bar(doc)
    office.docs.append(doc)
    helper.start()
    await tools.call("list_documents", {})
    await backend.show_cursor("1", CursorState("Hobbes", "edit", "queued"))
    await backend.show_cursor("1", CursorState("Hobbes", "edit", "running"))
    assert len(made) == 1
    assert made[0].log == [("start", "Hobbes is waiting to edit…", 0), ("setText", "Hobbes is editing…")]
    await backend.show_cursor("1", None)
    assert made[0].log[-1] == ("end",)
    await backend.show_cursor("1", None)  # nothing to clear
    await backend.show_cursor("1", CursorState("Hobbes", "edit", "running"))
    assert len(made) == 2, "a new indicator after a clear"


async def test_no_status_bar_is_unsupported(helper, office, backend, tools):
    doc = sample_doc()
    with_status_bar(doc, has_bar=False)
    office.docs.append(doc)
    helper.start()
    await tools.call("list_documents", {})
    err = await office_error(backend.show_cursor("1", CursorState("Hobbes", "edit", "running")))
    assert err.code is ErrorCode.UNSUPPORTED


async def test_board_shows_heading_and_preview_then_clears(helper, office, backend):
    doc = sample_doc()
    made = with_status_bar(doc)
    office.docs.append(doc)
    helper.start()
    board = CursorBoard()
    tools = ToolSet(DocumentRegistry([backend]), cursors=board)
    resolved = await tools._resolve({"document": "lo1"})
    target = ParagraphTarget(1, paragraph_hash("The quick fox jumps over the dog."))
    async with board.edit(resolved, "Hobbes", "edit", target) as entry:
        board.running(entry)
        await wait_until(lambda: made and made[0].text == "Hobbes is editing: Title › The quick fox jumps over the dog.")
    await wait_until(lambda: made[0].log[-1] == ("end",))
    await board.close()


async def test_lost_daemon_connection_clears_the_status_bar(helper, office, backend, tools):
    doc = sample_doc()
    made = with_status_bar(doc)
    office.docs.append(doc)
    helper.start()
    await tools.call("list_documents", {})
    await backend.show_cursor("1", CursorState("Hobbes", "edit", "running"))
    await backend.close()  # the daemon went away mid-edit
    await wait_until(lambda: made[0].log[-1] == ("end",))


async def test_closing_the_document_drops_its_indicator(helper, office, backend, tools):
    doc = sample_doc()
    made = with_status_bar(doc)
    office.docs.append(doc)
    helper.start()
    await tools.call("list_documents", {})
    await backend.show_cursor("1", CursorState("Hobbes", "edit", "running"))
    office.docs.remove(doc)
    office.fire("OnUnload", doc)
    assert made[0].log[-1] == ("end",)


def test_helper_cursor_methods_need_a_document(helper_mod):
    methods = helper_mod.Methods(types.SimpleNamespace())
    with pytest.raises(helper_mod.RpcError) as e:
        methods.call("cursor_clear", {})
    assert e.value.error == "BAD_REQUEST"
