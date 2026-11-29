"""B10 through the Word bridge: the agent cursor between daemon and a fake pane.

The pane's half (DOM only, no Word API; Jump to selects only on click) is
tested in addin/test/cursor.test.mjs; here a fake pane over real TLS/WSS
answers, and its edit answer can be held to watch the running cursor.
"""

from __future__ import annotations

import asyncio
import json

import pytest

from cb_live_office_mcp_server.cursor import CursorBoard, CursorState, Location
from cb_live_office_mcp_server.errors import ErrorCode, OfficeError
from cb_live_office_mcp_server.model import AgentSettings, Capability, paragraph_hash
from cb_live_office_mcp_server.registry import DocumentRegistry
from cb_live_office_mcp_server.tools import ToolSet

from .conftest import wait_until
from .test_word import OK_REPLACE, FakePane, backend, cert_paths, client_ssl, connected  # noqa: F401

HOBBES = AgentSettings("Hobbes")


class GatedPane(FakePane):
    """Answers each call in its own task, so a held edit does not hold cursor calls."""

    def __init__(self, *args, **kw):
        super().__init__(*args, **kw)
        self.gates: dict[str, asyncio.Event] = {}

    async def _serve(self):
        async def reply(msg):
            gate = self.gates.get(msg["method"])
            if gate is not None:
                await gate.wait()
            await self.ws.send(json.dumps({"type": "response", "id": msg["id"],
                                           **self._answer(msg["method"], msg["params"])}))

        try:
            async for raw in self.ws:
                msg = json.loads(raw)
                if msg["type"] == "call":
                    self.calls.append(msg["method"])
                    self.params.append(msg["params"])
                    if not self.hang:
                        asyncio.create_task(reply(msg))
        except Exception:  # noqa: BLE001  (connection closed)
            pass


@pytest.fixture
async def board():
    b = CursorBoard()
    yield b
    await b.close()


@pytest.fixture
def tools(backend, board):
    return ToolSet(DocumentRegistry([backend]), cursors=board)


@pytest.fixture
def pane(backend, client_ssl):
    p = GatedPane(backend.port, client_ssl, token=backend.token)
    p.answers.update({"cursor_show": {"shown": True}, "cursor_clear": {"cleared": True}, "replace_text": OK_REPLACE})
    return p


def shows(pane) -> list[dict]:
    return [p for m, p in zip(pane.calls, pane.params) if m == "cursor_show"]


def test_word_declares_the_cursor_capability(backend):
    assert Capability.CURSOR_STATUS in backend.capabilities()


async def test_running_edit_shows_location_in_the_pane_then_clears(pane, tools):
    await connected(pane)
    gate = pane.gates["replace_text"] = asyncio.Event()
    task = asyncio.create_task(tools.call("replace_text", {"old": "Body", "new": "New"}, HOBBES))
    await wait_until(lambda: any(s.get("paragraph") is not None for s in shows(pane)))
    shown = [s for s in shows(pane) if s.get("paragraph") is not None][-1]
    assert shown == {"text": "Hobbes is editing: Title › Body text.", "label": "Hobbes", "action": "edit",
                     "state": "running", "paragraph": 1, "id": "ID-2", "hash": paragraph_hash("Body text."),
                     "heading": "Title", "preview": "Body text."}
    assert "cursor_clear" not in pane.calls
    gate.set()
    r = await task
    assert r["paragraphs"][0]["text"] == "New text."
    await wait_until(lambda: pane.calls[-1] == "cursor_clear")
    # The cursor needs only reads besides its own two pane commands.
    assert set(pane.calls) <= {"doc_info", "get_paragraphs", "replace_text", "cursor_show", "cursor_clear"}


@pytest.mark.parametrize("error", [{"code": "UNKNOWN_METHOD", "message": "cursor_show"},
                                   {"code": "UNSUPPORTED", "message": "no task pane UI"}])
async def test_pane_without_cursor_still_edits(pane, tools, error):
    pane.fail["cursor_show"] = pane.fail["cursor_clear"] = error
    await connected(pane)
    gate = pane.gates["replace_text"] = asyncio.Event()
    task = asyncio.create_task(tools.call("replace_text", {"old": "Body", "new": "New"}, HOBBES))
    await wait_until(lambda: "cursor_show" in pane.calls)
    gate.set()
    assert (await task)["paragraphs"][0]["text"] == "New text."


async def test_show_cursor_sends_the_wire_state_and_clear(pane, backend):
    await connected(pane)
    state = CursorState("Hobbes", "comment", "queued", Location(0, "ID-1", "h", "Title", None))
    await backend.show_cursor("pane-1", state)
    await backend.show_cursor("pane-1", None)
    assert pane.calls == ["cursor_show", "cursor_clear"]
    assert pane.params == [state.to_wire(), {}]


async def test_hung_pane_times_out_quickly(pane, backend):
    await connected(pane)
    pane.hang = True
    loop = asyncio.get_running_loop()
    t = loop.time()
    with pytest.raises(OfficeError) as e:
        await backend.show_cursor("pane-1", CursorState("Hobbes", "edit", "running"))
    assert e.value.code is ErrorCode.EDITOR_BUSY
    assert loop.time() - t < backend.call_timeout  # the short info timeout, not a full call
