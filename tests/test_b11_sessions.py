"""B11: session overview in the daemon registry, `cb-live-office status` and the Word pane.

The pane's half (rendering, same-name disambiguation, stale overviews) is
tested in addin/test/sessions.test.mjs; here a fake pane over real TLS/WSS
records the `sessions` messages the daemon pushes.
"""

from __future__ import annotations

import asyncio
import json
import time
import uuid

import pytest

from cb_live_office_mcp_server import control
from cb_live_office_mcp_server.cli import main
from cb_live_office_mcp_server.daemon import Daemon, LastAction
from cb_live_office_mcp_server.word import WordBackend

from .conftest import RawClient, wait_until
from .test_word import FakePane, cert_paths, client_ssl  # noqa: F401

DOC_TEXT = ("Intro", "Body text.")  # what the fake document holds (conftest `fake`)
SECRET_TITLE = "Quarterly secrets.docx"


async def hello(paths, name):
    c = await RawClient.open(paths)
    reply = await c.call("hello", {"session": str(uuid.uuid4()), "name": name})
    return c, reply["result"]["session"]["id"]


async def tool(c, name, **arguments):
    return await c.call("call_tool", {"name": name, "arguments": arguments})


@pytest.fixture
async def spied(paths, fake):
    """The fake editor, recording every overview the daemon publishes."""
    overviews: list[list[dict]] = []
    fake.show_sessions = lambda sessions: overviews.append(json.loads(json.dumps(sessions)))
    fake.overviews = overviews
    d = Daemon(paths, [fake])
    await d.start()
    yield d, fake
    await d.close()


def assert_no_document_text(obj):
    dumped = json.dumps(obj)
    for text in (*DOC_TEXT, "New text", SECRET_TITLE):
        assert text not in dumped, text


# --- registry ------------------------------------------------------------------


@pytest.mark.parametrize("result, outcome", [("ok", "success"), ("CONFLICT_CHANGED", "conflict"),
                                             ("CONFLICT_NOT_FOUND", "conflict"), ("TRACKING_OFF", "error"),
                                             ("INVALID_REQUEST", "error")])
def test_outcome_classifies_success_conflict_error(result, outcome):
    a = LastAction("replace_text", "w1", 1.0, result)
    assert a.outcome == outcome
    assert a.to_dict() == {"tool": "replace_text", "document": "w1", "at": 1.0, "result": result,
                           "outcome": outcome}


async def test_same_named_sessions_keep_their_own_last_action(spied, paths):
    daemon, _ = spied
    a, sid_a = await hello(paths, "claude-code")
    b, sid_b = await hello(paths, "claude-code")
    before = time.time()
    assert (await tool(a, "read", start=1))["ok"]
    assert (await tool(b, "replace_text", old="nowhere", new="x"))["error"]["code"] == "CONFLICT_NOT_FOUND"
    overview = {s["id"]: s for s in (await a.call("sessions"))["result"]}
    assert set(overview) == {sid_a, sid_b}
    assert [overview[s]["name"] for s in (sid_a, sid_b)] == ["claude-code", "claude-code"]
    la, lb = overview[sid_a]["last_action"], overview[sid_b]["last_action"]
    assert (la["tool"], la["document"], la["result"], la["outcome"]) == ("read", "lo1", "ok", "success")
    assert (lb["tool"], lb["document"], lb["result"], lb["outcome"]) == (
        "replace_text", "lo1", "CONFLICT_NOT_FOUND", "conflict")
    assert before <= la["at"] <= lb["at"] <= time.time()
    for c in (a, b):
        await c.close()


async def test_registry_stores_ids_never_document_text_or_titles(spied, paths):
    daemon, spy = spied
    c, sid = await hello(paths, "agent")
    assert (await tool(c, "read"))["ok"]
    assert (await tool(c, "find", query="Body"))["ok"]
    assert (await tool(c, "replace_text", old="Body", new="New"))["ok"]
    assert (await tool(c, "add_comment", text="Body text. looks fine", paragraph=1,
                       expect_hash="x"))["error"]
    # A title the agent sends that names no open document is not recorded.
    assert (await tool(c, "read", document=SECRET_TITLE))["error"]["code"] == "DOCUMENT_NOT_FOUND"
    assert daemon.sessions[sid].last_action.document is None
    # A known title is recorded as its daemon id.
    assert (await tool(c, "read", document="Untitled 1"))["ok"]
    assert daemon.sessions[sid].last_action.document == "lo1"
    assert (await tool(c, "list_documents"))["ok"]
    assert daemon.sessions[sid].last_action.document is None
    assert_no_document_text(daemon.status())
    assert_no_document_text((await c.call("sessions"))["result"])
    assert_no_document_text(spy.overviews)
    await c.close()


async def test_overview_is_pushed_on_connect_call_and_disconnect(spied, paths):
    daemon, spy = spied
    assert spy.overviews == [[]]  # at start
    a, sid_a = await hello(paths, "one")
    b, sid_b = await hello(paths, "two")
    assert [[s["id"] for s in o] for o in spy.overviews[1:]] == [[sid_a], [sid_a, sid_b]]
    await tool(b, "get_track_changes")
    assert spy.overviews[-1][1]["last_action"]["tool"] == "get_track_changes"
    await a.close()
    await wait_until(lambda: [s["id"] for s in spy.overviews[-1]] == [sid_b])
    assert list(daemon.sessions) == [sid_b]
    await b.close()
    await wait_until(lambda: spy.overviews[-1] == [])


async def test_status_lists_documents_and_sessions(spied, paths):
    daemon, _ = spied
    c, sid = await hello(paths, "agent")
    await tool(c, "list_documents")  # registers lo1
    info = daemon.status()
    assert info["documents"] == [
        {"id": "lo1", "title": "Untitled 1", "editor": "writer", "track_changes": True, "active": True}]
    assert [s["id"] for s in info["sessions"]] == [sid]
    await c.close()


# --- cb-live-office status ---------------------------------------------------------


def test_format_overview_tells_same_names_apart_and_shows_last_action():
    at = time.mktime((2026, 11, 29, 14, 3, 7, 0, 0, -1))
    info = {
        "editors": 2,
        "backends": {"word": {"url": "u", "listening": True, "panes": 1},
                     "writer": {"connected": True, "libreoffice": "LibreOffice 26.2.0.3"}},
        "documents": [{"id": "w1", "title": "Plan", "editor": "word", "track_changes": True, "active": True}],
        "sessions": [
            {"id": "aaaa-1", "name": "claude-code", "last_action": {
                "tool": "replace_text", "document": "w1", "at": at, "result": "CONFLICT_CHANGED",
                "outcome": "conflict"}},
            {"id": "bbbb-2", "name": "claude-code", "last_action": {
                "tool": "read", "document": "w1", "at": at, "result": "ok", "outcome": "success"}},
            {"id": "cccc-3", "name": "Agent"},
        ],
    }
    out = control.format_overview(info, now=at + 5)
    assert out.splitlines() == [
        "editors:",
        "  word:     1 pane(s) connected",
        "  writer:   LibreOffice 26.2.0.3 connected",
        "documents: 1",
        "  w1  word  'Plan'  (tracking on, active)",
        "sessions: 3",
        "  claude-code  aaaa-1  last: replace_text w1 conflict (CONFLICT_CHANGED) at 14:03:07 (5s ago)",
        "  claude-code  bbbb-2  last: read w1 success at 14:03:07 (5s ago)",
        "  Agent  cccc-3  last: –",
    ]


async def test_status_command_against_running_daemon(spied, paths, capsys):
    daemon, _ = spied
    a, sid_a = await hello(paths, "claude-code")
    b, sid_b = await hello(paths, "claude-code")
    await tool(a, "read")
    assert await asyncio.to_thread(main, ["status", "--runtime-dir", str(paths.dir)]) == 0
    out = capsys.readouterr().out
    assert "sessions: 2" in out and sid_a in out and sid_b in out
    assert f"claude-code  {sid_a}  last: read lo1 success at " in out
    assert f"claude-code  {sid_b}  last: –" in out
    assert "lo1  writer  'Untitled 1'" in out
    assert_no_document_text(out)

    assert await asyncio.to_thread(main, ["status", "--json", "--runtime-dir", str(paths.dir)]) == 0
    data = json.loads(capsys.readouterr().out)
    assert data["running"] is True
    assert {s["id"] for s in data["sessions"]} == {sid_a, sid_b}
    assert [d["id"] for d in data["documents"]] == ["lo1"]

    await a.close()
    await wait_until(lambda: list(daemon.sessions) == [sid_b])
    assert await asyncio.to_thread(main, ["status", "--json", "--runtime-dir", str(paths.dir)]) == 0
    assert [s["id"] for s in json.loads(capsys.readouterr().out)["sessions"]] == [sid_b]
    await b.close()


def test_status_command_without_daemon(paths, capsys):
    assert main(["status", "--runtime-dir", str(paths.dir)]) == 1
    assert "daemon not running" in capsys.readouterr().out
    assert main(["status", "--json", "--runtime-dir", str(paths.dir)]) == 1
    assert json.loads(capsys.readouterr().out) == {"running": False}


# --- Word pane -------------------------------------------------------------------------


class SessionPane(FakePane):
    """Records `sessions` messages; answers calls like FakePane."""

    def __init__(self, *args, **kw):
        super().__init__(*args, **kw)
        self.overviews: list[dict] = []

    async def _serve(self):
        try:
            async for raw in self.ws:
                msg = json.loads(raw)
                if msg["type"] == "sessions":
                    self.overviews.append(msg)
                elif msg["type"] == "call":
                    self.calls.append(msg["method"])
                    reply = self._answer(msg["method"], msg["params"])
                    await self.ws.send(json.dumps({"type": "response", "id": msg["id"], **reply}))
        except Exception:  # noqa: BLE001  (connection closed)
            pass


@pytest.fixture
async def word_daemon(paths, cert_paths):
    word = WordBackend(cert_paths, port=0, call_timeout=1.0, info_timeout=0.5, hello_timeout=0.5)
    d = Daemon(paths, [word])
    await d.start()
    yield d, word
    await d.close()


def ids(msg) -> list[str]:
    return [s["id"] for s in msg["sessions"]]


async def test_word_pane_gets_overview_on_connect_and_on_every_change(word_daemon, paths, client_ssl):
    daemon, word = word_daemon
    a, sid_a = await hello(paths, "claude-code")
    pane = SessionPane(word.port, client_ssl, token=word.token)
    assert (await pane.connect())["type"] == "welcome"
    await wait_until(lambda: pane.overviews)
    assert ids(pane.overviews[0]) == [sid_a]  # current state right after welcome

    b, sid_b = await hello(paths, "claude-code")
    await wait_until(lambda: ids(pane.overviews[-1]) == [sid_a, sid_b])
    assert (await tool(b, "read", start=1))["ok"]
    await wait_until(lambda: pane.overviews[-1]["sessions"][1].get("last_action"))
    last = pane.overviews[-1]["sessions"][1]["last_action"]
    assert (last["tool"], last["document"], last["outcome"]) == ("read", "w1", "success")
    assert "last_action" not in pane.overviews[-1]["sessions"][0]

    await a.close()
    await wait_until(lambda: ids(pane.overviews[-1]) == [sid_b])
    seqs = [m["seq"] for m in pane.overviews]
    assert seqs == sorted(seqs) and len(set(seqs)) == len(seqs)
    assert_no_document_text(pane.overviews)
    # Overview messages are pane DOM only: no extra Word calls for them.
    assert set(pane.calls) <= {"doc_info", "get_paragraphs"}
    await b.close()
    await pane.close()


async def test_hung_pane_does_not_delay_tool_calls(word_daemon, paths, client_ssl):
    daemon, word = word_daemon
    hung = SessionPane(word.port, client_ssl, key="hung", token=word.token)
    assert (await hung.connect())["type"] == "welcome"
    hung.hang = True  # still reads messages; never answers calls
    c, sid = await hello(paths, "agent")
    start = time.monotonic()
    for _ in range(5):
        await c.call("sessions")
        word.show_sessions(daemon.session_overview())
    assert time.monotonic() - start < 1.0
    await c.close()
    await hung.close()
