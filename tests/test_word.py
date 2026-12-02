"""A5: the Word backend, without Word.

`FakePane` speaks the task pane's wire protocol (addin/src/protocol.mts)
over real TLS + WSS against a real `WordBackend`, so token and origin checks,
the version check, document registration, call relay and recovery after a
daemon restart are exercised end to end. The pane's own JavaScript is
tested separately with node (addin/test).
"""

from __future__ import annotations

import asyncio
import json
import socket
import ssl
import urllib.error
import urllib.request
import xml.etree.ElementTree as ET
from pathlib import Path

import pytest
from websockets.asyncio.client import ClientConnection, connect
from websockets.exceptions import ConnectionClosed, InvalidStatus

from cb_live_office_mcp_server import certs, manifest, word
from cb_live_office_mcp_server.daemon import Daemon
from cb_live_office_mcp_server.errors import ErrorCode, InvalidRequest, OfficeError
from cb_live_office_mcp_server.model import AgentSettings, Capability, ParagraphTarget, paragraph_hash
from cb_live_office_mcp_server.registry import DocumentRegistry
from cb_live_office_mcp_server.tools import ToolSet
from cb_live_office_mcp_server.word import OPEN_PANE_HINT, WordBackend, WordPaneError

from .conftest import wait_until

# --- fixtures ----------------------------------------------------------------


@pytest.fixture(scope="session")
def cert_paths(tmp_path_factory) -> certs.CertPaths:
    return certs.ensure_certs(certs.CertPaths(tmp_path_factory.mktemp("certs")))


@pytest.fixture
def client_ssl(cert_paths) -> ssl.SSLContext:
    # Verifies the leaf against our CA for "localhost", like WKWebView does.
    return ssl.create_default_context(cafile=str(cert_paths.ca_cert))


def free_port() -> int:
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


@pytest.fixture
async def backend(cert_paths):
    b = WordBackend(cert_paths, port=0, call_timeout=1.0, info_timeout=0.5, hello_timeout=0.5)
    await b.start()
    assert b.listening
    yield b
    await b.close()


@pytest.fixture
def tools(backend):
    return ToolSet(DocumentRegistry([backend]))


SUPPORTED = {"host": "Word", "platform": "Mac", "version": "16.115.1122.2",
             "api": ["1.1", "1.4", "1.6", "1.9"], "required": "WordApi 1.6", "supported": True}
TOO_OLD = {**SUPPORTED, "version": "16.40", "api": ["1.1", "1.4"], "supported": False}


class FakePane:
    """A task pane: says hello, then answers calls from a tiny document model."""

    def __init__(self, port, client_ssl, *, key="pane-1", title="Untitled", tracking=True,
                 paragraphs=(("Title", "Heading 1", "ID-1"), ("Body text.", "Normal", "ID-2")),
                 info=SUPPORTED, token=None, protocol=word.PROTOCOL_VERSION):
        self.port, self.ssl, self.key = port, client_ssl, key
        self.title, self.tracking = title, tracking
        self.paragraphs = [list(p) for p in paragraphs]
        self.info, self.protocol = info, protocol
        self.token = token
        self.hang = False  # never answer calls (a modal dialog in Word)
        self.unanswered = []
        self.fail: dict[str, dict] = {}  # method -> error payload
        self.calls: list[str] = []
        self.params: list[dict] = []
        self.answers: dict[str, object] = {}  # method -> scripted result
        self.ws: ClientConnection | None = None
        self.first: dict | None = None
        self._task: asyncio.Task | None = None

    async def connect(self, origin=None) -> dict:
        url = f"wss://localhost:{self.port}/ws?token={self.token}"
        self.ws = await connect(url, ssl=self.ssl, origin=origin or f"https://localhost:{self.port}")
        await self.ws.send(json.dumps({
            "type": "hello", "protocol": self.protocol, "key": self.key, "active": True,
            "info": self.info, "document": {"title": self.title, "track_changes": self.tracking},
        }))
        self.first = json.loads(await asyncio.wait_for(self.ws.recv(), 2))
        if self.first["type"] == "welcome":
            self._task = asyncio.create_task(self._serve())
        return self.first

    def _answer(self, method, params):
        if method in self.fail:
            return {"error": self.fail[method]}
        if method in self.answers:
            return {"result": self.answers[method]}
        match method:
            case "doc_info":
                return {"result": {"title": self.title, "track_changes": self.tracking,
                                   "tracking_mode": "TrackAll" if self.tracking else "Off"}}
            case "get_track_changes":
                return {"result": {"track_changes": self.tracking,
                                   "tracking_mode": "TrackAll" if self.tracking else "Off"}}
            case "get_paragraphs":
                start, end = params.get("start") or 0, params.get("end")
                rows = [{"index": i, "text": t, "style": s, "id": pid}
                        for i, (t, s, pid) in enumerate(self.paragraphs)]
                return {"result": {"count": len(rows), "paragraphs": rows[start:end]}}
        return {"error": {"code": "UNKNOWN_METHOD", "message": method}}

    async def _serve(self):
        try:
            async for raw in self.ws:
                msg = json.loads(raw)
                if msg["type"] != "call":
                    continue
                self.calls.append(msg["method"])
                self.params.append(msg["params"])
                if self.hang:
                    self.unanswered.append(msg)
                    continue
                reply = self._answer(msg["method"], msg["params"])
                await self.ws.send(json.dumps({"type": "response", "id": msg["id"], **reply}))
        except ConnectionClosed:
            pass

    async def event(self, event, **data):
        await self.ws.send(json.dumps({"type": "event", "event": event, **data}))

    async def close(self):
        await self.ws.close()
        if self._task:
            await self._task


@pytest.fixture
def pane_factory(backend, client_ssl):
    panes: list[FakePane] = []

    def make(**kw):
        pane = FakePane(backend.port, client_ssl, token=kw.pop("token", backend.token), **kw)
        panes.append(pane)
        return pane

    yield make


async def connected(pane: FakePane) -> FakePane:
    assert (await pane.connect())["type"] == "welcome"
    return pane


async def office_error(coro) -> OfficeError:
    with pytest.raises(OfficeError) as raised:
        await coro
    return raised.value


def get(url, client_ssl) -> tuple[int, dict, bytes]:
    try:
        with urllib.request.urlopen(url, context=client_ssl, timeout=5) as r:
            return r.status, dict(r.headers), r.read()
    except urllib.error.HTTPError as e:
        return e.code, dict(e.headers), e.read()


# --- HTTPS: static files and the recovery probe -------------------------------


async def test_serves_pane_with_current_token(backend, client_ssl):
    status, headers, body = await asyncio.to_thread(get, f"{backend.origin}/taskpane.html", client_ssl)
    assert status == 200 and headers["Content-Type"].startswith("text/html")
    assert headers["Cache-Control"] == "no-store"  # the token rotates per start
    page = body.decode()
    assert "__CONFIG__" not in page
    config = json.loads(page.split("window.CBLO_CONFIG = ", 1)[1].split(";</script>", 1)[0])
    assert config == {"wssUrl": f"wss://localhost:{backend.port}/ws",
                      "checkUrl": f"{backend.origin}/check", "token": backend.token}
    assert 'src="taskpane.mjs"' in page and "office.js" in page


async def test_serves_built_pane_modules_and_icons(backend, client_ssl):
    for name in ("taskpane.mjs", "connection.mjs", "commands.mjs", "protocol.mjs", "text.mjs", "sessions.mjs"):
        status, headers, body = await asyncio.to_thread(get, f"{backend.origin}/{name}", client_ssl)
        assert status == 200, name
        assert headers["Content-Type"].startswith("text/javascript")
    status, headers, body = await asyncio.to_thread(get, f"{backend.origin}/assets/icon-32.png", client_ssl)
    assert status == 200 and body.startswith(b"\x89PNG")


@pytest.mark.parametrize("path", ["/nope.js", "/../word.py", "/%2e%2e/word.py", "/assets/icon-31.png",
                                  "/__init__.py"])
async def test_unknown_or_escaping_paths_are_404(backend, client_ssl, path):
    status, _, _ = await asyncio.to_thread(get, f"{backend.origin}{path}", client_ssl)
    assert status == 404


async def test_check_probe_tells_current_from_stale_token(backend, client_ssl):
    ok = await asyncio.to_thread(get, f"{backend.origin}/check?token={backend.token}", client_ssl)
    stale = await asyncio.to_thread(get, f"{backend.origin}/check?token=old-token", client_ssl)
    missing = await asyncio.to_thread(get, f"{backend.origin}/check", client_ssl)
    assert (ok[0], stale[0], missing[0]) == (204, 403, 403)


async def test_listens_on_loopback_only(backend):
    assert {s.getsockname()[0] for s in backend._server.sockets} == {"127.0.0.1"}


def test_manifest_points_word_at_the_daemon():
    xml = manifest.render_manifest("https://localhost:47830")
    ns = {"o": "http://schemas.microsoft.com/office/appforoffice/1.1"}
    root = ET.fromstring(xml)
    assert root.find("o:Id", ns).text == manifest.ADDIN_ID
    assert root.find("o:DefaultSettings/o:SourceLocation", ns).get("DefaultValue") == \
        "https://localhost:47830/taskpane.html"


def test_manifest_adds_home_tab_button():
    xml = manifest.render_manifest("https://localhost:47830")
    ns = {"v": "http://schemas.microsoft.com/office/taskpaneappversionoverrides",
          "bt": "http://schemas.microsoft.com/office/officeappbasictypes/1.0"}
    root = ET.fromstring(xml)
    tab = root.find(".//v:ExtensionPoint/v:OfficeTab", ns)
    assert tab.get("id") == "TabHome"
    action = tab.find(".//v:Control/v:Action", ns)
    url_id = action.find("v:SourceLocation", ns).get("resid")
    urls = {u.get("id"): u.get("DefaultValue") for u in root.iter(f"{{{ns['bt']}}}Url")}
    assert urls[url_id] == "https://localhost:47830/taskpane.html"
    images = [i.get("DefaultValue") for i in root.iter(f"{{{ns['bt']}}}Image") if i.get("id")]
    assert all(u.startswith("https://localhost:47830/assets/icon-") for u in images)


def test_certificate_files_are_private(cert_paths):
    assert cert_paths.exist()
    assert cert_paths.dir.stat().st_mode & 0o777 == 0o700
    for key in (cert_paths.key, cert_paths.ca_key):
        assert key.stat().st_mode & 0o077 == 0


# --- WSS authentication -------------------------------------------------------


@pytest.mark.parametrize("token", ["", "stale-token-from-last-start"])
async def test_websocket_without_current_token_is_refused(backend, client_ssl, token):
    with pytest.raises(InvalidStatus) as raised:
        await connect(f"wss://localhost:{backend.port}/ws?token={token}", ssl=client_ssl, origin=backend.origin)
    assert raised.value.response.status_code == 403
    assert backend._panes == {}


async def test_websocket_with_no_token_parameter_is_refused(backend, client_ssl):
    with pytest.raises(InvalidStatus) as raised:
        await connect(f"wss://localhost:{backend.port}/ws", ssl=client_ssl, origin=backend.origin)
    assert raised.value.response.status_code == 403


@pytest.mark.parametrize("origin", ["https://evil.example", "http://localhost", None])
async def test_websocket_from_foreign_origin_is_refused(backend, client_ssl, origin):
    url = f"wss://localhost:{backend.port}/ws?token={backend.token}"
    with pytest.raises(InvalidStatus) as raised:
        await connect(url, ssl=client_ssl, origin=origin)
    assert raised.value.response.status_code == 403


async def test_token_rotates_per_start(cert_paths):
    a, b = WordBackend(cert_paths, port=0), WordBackend(cert_paths, port=0)
    assert a.token != b.token and len(a.token) >= 32


async def test_pane_without_hello_is_dropped(backend, client_ssl):
    ws = await connect(f"wss://localhost:{backend.port}/ws?token={backend.token}", ssl=client_ssl,
                       origin=backend.origin)
    with pytest.raises(ConnectionClosed):
        await asyncio.wait_for(ws.recv(), 3)  # hello_timeout is 0.5 s
    assert backend._panes == {}


async def test_duplicate_pane_key_is_refused(pane_factory, backend):
    await connected(pane_factory(key="same"))
    second = pane_factory(key="same")
    with pytest.raises(ConnectionClosed):
        await second.connect()
    assert len(backend._panes) == 1


# --- version check ------------------------------------------------------------


async def test_old_word_is_refused_with_clear_version_error(pane_factory, tools):
    pane = pane_factory(info=TOO_OLD)
    first = await pane.connect()
    assert first["type"] == "rejected" and first["reason"] == "unsupported"
    assert "WordApi 1.6" in first["message"] and "16.40" in first["message"]
    err = await office_error(tools.call("list_documents", {}))
    assert err.code is ErrorCode.NO_EDITOR_CONNECTED
    assert "too old" in err.hint and "WordApi 1.6" in err.hint
    err = await office_error(tools.call("read", {"document": "w1"}))
    assert "too old" in err.hint

    # A supported Word connecting clears the version error.
    await connected(pane_factory(key="new"))
    assert [d.id for d in await tools.call("list_documents", {})] == ["w1"]


async def test_pane_protocol_mismatch_is_refused(pane_factory, backend):
    first = await pane_factory(protocol=99).connect()
    assert first["type"] == "rejected" and first["reason"] == "protocol"
    assert backend._panes == {}


# --- documents: register, read, activate, unregister --------------------------


async def test_open_pane_registers_document(pane_factory, tools):
    await connected(pane_factory(title="Report.docx"))
    [doc] = await tools.call("list_documents", {})
    assert doc.to_dict() == {"id": "w1", "title": "Report.docx", "editor": "word",
                             "track_changes": True, "active": True}


async def test_read_and_tracking_state_through_pane(pane_factory, tools):
    pane = await connected(pane_factory(tracking=False))
    result = await tools.call("read", {"format": "json"})
    assert result["document"] == "w1"
    assert [p.to_dict() for p in result["paragraphs"]] == [
        {"index": 0, "style": "Heading 1", "level": 1, "text": "Title", "hash": paragraph_hash("Title"), "id": "ID-1"},
        {"index": 1, "style": "Normal", "level": 0, "text": "Body text.", "hash": paragraph_hash("Body text."), "id": "ID-2"},
    ]
    one = await tools.call("read", {"format": "json", "start": 1, "end": 2})
    assert [p.text for p in one["paragraphs"]] == ["Body text."]
    assert (await tools.call("get_track_changes", {}))["track_changes"] is False
    pane.tracking = True  # the user turns tracking on in Word
    assert (await tools.call("get_track_changes", {}))["track_changes"] is True
    assert "set_tracking" not in pane.calls  # read-only: never toggled


async def test_unsaved_documents_with_same_title_get_ids_and_ambiguous_title(pane_factory, tools):
    await connected(pane_factory(key="a", title="Untitled"))
    await connected(pane_factory(key="b", title="Untitled"))
    assert [d.id for d in await tools.call("list_documents", {})] == ["w1", "w2"]
    err = await office_error(tools.call("read", {"document": "Untitled"}))
    assert err.code is ErrorCode.AMBIGUOUS and err.details == {"candidates": ["w1", "w2"]}
    assert (await tools.call("read", {"format": "json", "document": "w2"}))["document"] == "w2"


async def test_selection_change_in_word_makes_document_active(pane_factory, tools, backend):
    a = await connected(pane_factory(key="a", title="A"))
    await connected(pane_factory(key="b", title="B"))
    assert (await tools.call("read", {"format": "json"}))["document"] == "w2"  # most recently opened
    await a.event("activated")
    await wait_until(lambda: tools.registry.active_id() == "w1")
    assert (await tools.call("read", {"format": "json"}))["document"] == "w1"


async def test_title_and_tracking_follow_the_document(pane_factory, tools):
    pane = await connected(pane_factory(title="Untitled", tracking=False))
    pane.title, pane.tracking = "Saved As.docx", True  # Save As, tracking switched on by the user
    [doc] = await tools.call("list_documents", {})
    assert (doc.id, doc.title, doc.track_changes) == ("w1", "Saved As.docx", True)
    await pane.event("changed", document={"title": "Renamed.docx", "track_changes": False})
    await wait_until(lambda: tools.registry.documents()[0].title == "Renamed.docx")


async def test_closing_the_pane_unregisters_the_document(pane_factory, tools, backend):
    a = await connected(pane_factory(key="a", title="A"))
    await connected(pane_factory(key="b", title="B"))
    await tools.call("list_documents", {})
    await a.close()
    await wait_until(lambda: "a" not in backend._panes)
    assert [d.id for d in tools.registry.documents()] == ["w2"]
    err = await office_error(tools.call("read", {"document": "w1"}))
    assert err.code is ErrorCode.DOCUMENT_NOT_FOUND  # Word is still connected via B


async def test_closing_the_last_pane_hints_to_open_it(pane_factory, tools, backend):
    pane = await connected(pane_factory())
    await tools.call("list_documents", {})
    await pane.close()
    await wait_until(lambda: not backend._panes)
    for call in (tools.call("list_documents", {}), tools.call("read", {}), tools.call("read", {"document": "w1"})):
        err = await office_error(call)
        assert err.code is ErrorCode.NO_EDITOR_CONNECTED
        assert "task pane" in err.hint and "stores nothing in the document" in err.hint
    err = await office_error(tools.call("read", {}))
    assert err.hint.count("task pane") == 1  # no duplicated hint


async def test_call_pending_when_pane_closes_fails_with_open_pane_hint(pane_factory, backend):
    pane = await connected(pane_factory())
    pane.hang = True
    call = asyncio.create_task(backend.get_paragraphs("pane-1"))
    await wait_until(lambda: pane.calls)
    await pane.close()
    err = await office_error(call)
    assert err.code is ErrorCode.NO_EDITOR_CONNECTED and err.hint == OPEN_PANE_HINT


async def test_call_to_closed_pane_hints_to_open_it(backend):
    err = await office_error(backend.get_track_changes("gone"))
    assert err.code is ErrorCode.NO_EDITOR_CONNECTED and err.hint == OPEN_PANE_HINT


async def test_word_not_answering_is_editor_busy(pane_factory, backend):
    pane = await connected(pane_factory())
    pane.hang = True
    err = await office_error(backend.get_track_changes("pane-1"))  # call_timeout is 1 s
    assert err.code is ErrorCode.EDITOR_BUSY and "dialog" in err.hint


async def test_word_edit_timeout_holds_only_this_document_until_late_reply(pane_factory, backend):
    pane = await connected(pane_factory())
    other = await connected(pane_factory(key="other"))
    pane.hang = True
    edit = "insert_paragraphs"
    err = await office_error(backend._call(pane.key, edit, timeout=0.1))
    assert err.code is ErrorCode.EDIT_OUTCOME_UNKNOWN
    late, = pane.unanswered
    assert late["deadline_ms"] > 0

    pane.hang = False
    assert await backend.get_track_changes(pane.key)
    assert (await office_error(backend._call(pane.key, "add_comment"))).code is ErrorCode.EDIT_PENDING
    assert "add_comment" not in pane.calls
    other.answers[edit] = {"status": "ok"}
    assert await backend._call(other.key, edit) == {"status": "ok"}

    await pane.ws.send(json.dumps({"type": "response", "id": late["id"], "result": {"status": "ok"}}))
    assert await backend.get_track_changes(pane.key)  # round trip after the late response
    pane.answers[edit] = {"status": "ok"}
    assert await backend._call(pane.key, edit) == {"status": "ok"}


async def test_hung_pane_keeps_cached_state_in_list_documents(pane_factory, tools):
    pane = await connected(pane_factory(title="Cached"))
    pane.hang = True
    [doc] = await tools.call("list_documents", {})  # info_timeout is 0.5 s
    assert doc.title == "Cached"


async def test_pane_errors_map_to_structured_errors(pane_factory, backend):
    pane = await connected(pane_factory())
    pane.fail["get_track_changes"] = {"code": "EDITOR_BUSY", "message": "busy"}
    assert (await office_error(backend.get_track_changes("pane-1"))).code is ErrorCode.EDITOR_BUSY
    pane.fail["get_track_changes"] = {"code": "BAD_REQUEST", "message": "bad"}
    with pytest.raises(InvalidRequest):
        await backend.get_track_changes("pane-1")
    pane.fail["get_track_changes"] = {"code": "PANE_ERROR", "message": "GeneralException"}
    with pytest.raises(WordPaneError, match="GeneralException"):
        await backend.get_track_changes("pane-1")


@pytest.mark.parametrize("code", [ErrorCode.EDIT_OUTCOME_UNKNOWN, ErrorCode.EDIT_APPLIED_RESULT_UNAVAILABLE])
async def test_word_edit_sync_errors_reach_tool_caller(pane_factory, tools, code):
    pane = await connected(pane_factory())
    pane.fail["replace_text"] = {"code": code.value, "message": "Office.js diagnostic"}
    err = await office_error(tools.call("replace_text", {"old": "Body", "new": "Updated"}))
    assert err.code is code
    assert "Office.js diagnostic" in err.message and "re-read" in err.hint.lower()


async def test_features_not_built_yet_are_unsupported(pane_factory, backend):
    await connected(pane_factory())
    assert backend.capabilities() == {
        Capability.READ, Capability.SELECTION, Capability.REPLACE, Capability.INSERT, Capability.DELETE,
        Capability.STYLES, Capability.TRACK_CHANGES, Capability.PARAGRAPH_IDS, Capability.SINGLE_UNDO,
        Capability.COMMENTS, Capability.COMMENT_REPLIES, Capability.COMMENT_RESOLVE, Capability.LINKS,
        Capability.CURSOR_STATUS,
    }
    err = await office_error(backend.replace_range("pane-1", ParagraphTarget(0, "x"), "new"))
    assert err.code is ErrorCode.UNSUPPORTED and "paragraph target" in err.message


# --- bridge failures ------------------------------------------------------------


async def test_port_in_use_gives_setup_hint(cert_paths):
    with socket.socket() as blocker:
        blocker.bind(("127.0.0.1", 0))
        blocker.listen()
        port = blocker.getsockname()[1]
        b = WordBackend(cert_paths, port=port)
        await b.start()
        assert not b.listening and b.status()["error"] == b.unavailable
        err = await office_error(ToolSet(DocumentRegistry([b])).call("list_documents", {}))
        assert err.code is ErrorCode.NO_EDITOR_CONNECTED and str(port) in err.hint
        await b.close()


async def test_certificate_failure_gives_setup_hint(cert_paths, monkeypatch):
    def broken(paths, **kw):
        raise certs.CertificateError("openssl not found")

    monkeypatch.setattr(word, "ensure_certs", broken)
    b = WordBackend(cert_paths, port=0)
    await b.start()
    assert not b.listening
    err = await office_error(ToolSet(DocumentRegistry([b])).call("read", {}))
    assert "openssl not found" in err.hint and "cb-live-office setup" in err.hint


async def test_daemon_creates_missing_certificates(tmp_path):
    paths = certs.CertPaths(tmp_path / "fresh")
    b = WordBackend(paths, port=0)
    await b.start()
    try:
        assert b.listening and paths.exist()
    finally:
        await b.close()


# --- daemon integration: lifetime and restart -------------------------------


async def test_pane_holds_daemon_and_shows_in_status(paths, cert_paths, client_ssl):
    b = WordBackend(cert_paths, port=0)
    d = Daemon(paths, [b], idle_timeout=60)
    await d.start()
    try:
        assert d.holders == 0 and d.idle_since is not None
        pane = FakePane(b.port, client_ssl, token=b.token)
        await connected(pane)
        await wait_until(lambda: d.holders == 1)
        assert d.idle_since is None  # an editor alone keeps the daemon alive
        assert d.status()["backends"]["word"] == {"url": f"{b.origin}/taskpane.html",
                                                  "listening": True, "panes": 1}
        await pane.close()
        await wait_until(lambda: d.holders == 0)
        assert d.idle_since is not None
    finally:
        await d.close()


async def test_pane_recovers_after_daemon_restart(paths, cert_paths, client_ssl):
    """The pane's recovery path, step by step: drop, probe (403), reload, reconnect."""
    port = free_port()
    first = WordBackend(cert_paths, port=port)
    d1 = Daemon(paths, [first])
    await d1.start()
    pane = FakePane(port, client_ssl, token=first.token, title="Draft")
    await connected(pane)
    assert [doc.id for doc in await d1.tools.call("list_documents", {})] == ["w1"]

    await d1.close()  # daemon stops: the pane's socket closes
    await asyncio.wait_for(pane._task, 3)

    second = WordBackend(cert_paths, port=port)
    d2 = Daemon(paths, [second])
    await d2.start()
    try:
        assert second.token != first.token
        # Reconnecting with the old token fails, and the probe says why: reload.
        with pytest.raises(InvalidStatus):
            await FakePane(port, client_ssl, token=first.token, key="retry").connect()
        status, _, _ = await asyncio.to_thread(get, f"https://localhost:{port}/check?token={first.token}", client_ssl)
        assert status == 403
        # The reloaded page carries the new token, and the pane connects again.
        _, _, page = await asyncio.to_thread(get, f"https://localhost:{port}/taskpane.html", client_ssl)
        token = json.loads(page.decode().split("window.CBLO_CONFIG = ", 1)[1].split(";</script>", 1)[0])["token"]
        assert token == second.token
        reloaded = FakePane(port, client_ssl, token=token, key="after-reload", title="Draft")
        await connected(reloaded)
        [doc] = await d2.tools.call("list_documents", {})
        assert (doc.id, doc.title) == ("w1", "Draft")
        assert (await d2.tools.call("read", {"format": "json"}))["paragraphs"][0].text == "Title"
    finally:
        await d2.close()


# --- replace_text (A10) ----------------------------------------------------------


OK_REPLACE = {"status": "ok", "paragraph": 1, "old_text": "Body", "text": "New text.", "style": "Normal",
              "id": "ID-2", "tracked": True, "marker_id": "C7"}


async def test_replace_sends_target_marker_and_track_to_the_pane(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["replace_text"] = OK_REPLACE
    result = await tools.call(
        "replace_text", {"old": "Body", "new": "New", "occurrence": 1, "within_paragraph": 1},
        AgentSettings("Hobbes"),
    )
    assert pane.params[pane.calls.index("replace_text")] == {
        "text": "Body", "occurrence": 1, "within_paragraph": 1, "new": "New", "track": True,
        "marker": "[Hobbes] edited", "label": "Hobbes",
    }
    assert result == {
        "document": "w1", "old_text": "Body", "tracked": True, "marker_comment_id": "C7",
        "paragraphs": [{"index": 1, "id": "ID-2", "style": "Normal", "level": 0, "text": "New text.",
                        "hash": paragraph_hash("New text.")}],
    }


async def test_replace_without_marking_sends_no_marker(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["replace_text"] = {**OK_REPLACE, "marker_id": None}
    result = await tools.call("replace_text", {"old": "Body", "new": "New"}, AgentSettings(mark_edits="none"))
    sent = pane.params[pane.calls.index("replace_text")]
    assert sent["marker"] is None and "marker_comment_id" not in result


@pytest.mark.parametrize(
    "answer, code",
    [
        ({"status": "tracking_off"}, ErrorCode.TRACKING_OFF),
        ({"status": "no_match", "matches": []}, ErrorCode.CONFLICT_NOT_FOUND),
        ({"status": "no_match", "matches": [[0, 0, 4], [1, 0, 4]]}, ErrorCode.AMBIGUOUS),
        ({"status": "unmappable", "reason": "Word's search does not see this text"}, ErrorCode.UNSUPPORTED),
    ],
)
async def test_replace_refusals_become_structured_errors(pane_factory, tools, answer, code):
    pane = await connected(pane_factory())
    pane.answers["replace_text"] = answer
    with pytest.raises(OfficeError) as e:
        await tools.call("replace_text", {"old": "Body", "new": "New"})
    assert e.value.code is code


async def test_replace_updates_cached_tracking_state(pane_factory, backend, tools):
    pane = await connected(pane_factory(tracking=True))
    pane.answers["replace_text"] = {**OK_REPLACE, "tracked": False}
    await tools.call("replace_text", {"old": "Body", "new": "New", "track": False})
    assert backend._panes["pane-1"].track_changes is False
