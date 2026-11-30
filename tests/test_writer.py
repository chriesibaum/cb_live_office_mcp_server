"""A6: the Writer backend and the helper's own code, without LibreOffice.

The real helper module (`writer_extension/cb_live_office_helper.py`) is
loaded with stub `uno`/`unohelper`/`com.sun.star` modules and a fake UNO
document model, then serves its real Unix socket to a real `WriterBackend`.
So the transport, socket permissions, main-thread dispatch, events, version
check, disconnects and reconnects are tested end to end; only UNO itself is
faked. `test_writer_live.py` repeats the important checks in LibreOffice.
"""

from __future__ import annotations

import asyncio
import importlib.util
import json
import os
import re
import socket
import stat
import sys
import threading
import types
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest

from cb_live_office_mcp_server import __version__, ipc, lo_extension, writer
from cb_live_office_mcp_server.daemon import Daemon
from cb_live_office_mcp_server.errors import ErrorCode, InvalidRequest, OfficeError
from cb_live_office_mcp_server.model import Capability, Para, ParagraphTarget, TextTarget, paragraph_hash
from cb_live_office_mcp_server.registry import CONNECT_HINT, DocumentRegistry
from cb_live_office_mcp_server.model import Editor
from cb_live_office_mcp_server.tools import ToolSet
from cb_live_office_mcp_server.writer import HelperError, WriterBackend, check_hello, parse_version

from .conftest import wait_until

HELPER_PATH = lo_extension.SOURCE_DIR / lo_extension.HELPER_FILE

# --- a fake of the UNO API surface the helper uses ----------------------------


class Portion:
    def __init__(self, kind, text="", redline=None, start=False):
        self.TextPortionType, self._text, self.RedlineType, self.IsStart = kind, text, redline, start

    def getString(self):
        return self._text


class Enum:
    def __init__(self, items):
        self._items = list(items)

    def hasMoreElements(self):
        return bool(self._items)

    def nextElement(self):
        return self._items.pop(0)


class Paragraph:
    def __init__(self, portions, style="Standard"):
        self.portions, self.ParaStyleName = portions, style
        # LibreOffice's built-in heading styles carry their outline level; body text is 0.
        self.OutlineLevel = int(style[-1]) if style.startswith("Heading ") else 0

    def supportsService(self, name):
        return name == "com.sun.star.text.Paragraph"

    def createEnumeration(self):
        return Enum(self.portions)


class Table:
    def supportsService(self, name):
        return name == "com.sun.star.text.TextTable"


def para(text, style="Standard"):
    return Paragraph([Portion("Text", text)], style)


class Doc:
    def __init__(self, uid, title, body, tracking=True, writer=True):
        self.RuntimeUID, self.title, self.body, self.RecordChanges, self.writer = uid, title, body, tracking, writer

    def supportsService(self, name):
        return self.writer and name == "com.sun.star.text.TextDocument"

    def getCurrentController(self):
        frame = types.SimpleNamespace(getTitle=lambda: self.title)
        return types.SimpleNamespace(getFrame=lambda: frame)

    def getText(self):
        return types.SimpleNamespace(createEnumeration=lambda: Enum(self.body))


class Desktop:
    def __init__(self, office):
        self.office = office

    def getComponents(self):
        return types.SimpleNamespace(createEnumeration=lambda: Enum(self.office.docs))

    def getCurrentComponent(self):
        return self.office.current

    def addTerminateListener(self, listener):
        self.office.terminate_listeners.append(listener)


class AsyncCallback:
    """Runs callbacks on one 'main thread', like VCL; `hold` blocks it (a modal dialog)."""

    def __init__(self, office):
        self.office = office

    def addCallback(self, callback, data):
        self.office.main.put((callback, data))


class FakeOffice:
    def __init__(self):
        self.docs: list[Doc] = []
        self.current: Doc | None = None
        self.version = "26.2.0.3"
        self.terminate_listeners: list = []
        self.event_listeners: list = []
        self.hold = threading.Event()
        self.hold.set()  # set = main thread free
        import queue

        self.main: queue.Queue = queue.Queue()
        self.main_thread = threading.Thread(target=self._main_loop, daemon=True, name="fake-vcl")
        self.main_thread.start()
        office = self

        class SM:
            def createInstanceWithContext(self, name, ctx):
                if name == "com.sun.star.frame.Desktop":
                    return Desktop(office)
                if name == "com.sun.star.awt.AsyncCallback":
                    return AsyncCallback(office)
                if name == "com.sun.star.configuration.ConfigurationProvider":
                    product = types.SimpleNamespace(ooName="LibreOffice", ooSetupVersionAboutBox=office.version)
                    return types.SimpleNamespace(createInstanceWithArguments=lambda *a: product)
                raise AssertionError(name)

        broadcaster = types.SimpleNamespace(addDocumentEventListener=self.event_listeners.append)
        self.ctx = types.SimpleNamespace(
            ServiceManager=SM(), getValueByName=lambda name: broadcaster if "GlobalEventBroadcaster" in name else None
        )

    def _main_loop(self):
        while True:
            item = self.main.get()
            if item is None:
                return
            self.hold.wait()
            callback, data = item
            callback.notify(data)

    def close(self):
        self.hold.set()
        self.main.put(None)

    def fire(self, name, doc):
        """A document event, delivered on the main thread like LibreOffice does."""
        done = threading.Event()

        class Cb:
            def notify(_self, _data):
                for listener in self.event_listeners:
                    listener.documentEventOccured(types.SimpleNamespace(EventName=name, Source=doc))
                done.set()

        self.main.put((Cb(), None))
        assert done.wait(5)


def _stub_modules() -> dict[str, types.ModuleType]:
    mods: dict[str, types.ModuleType] = {}

    def mod(name, **attrs):
        m = types.ModuleType(name)
        m.__dict__.update(attrs)
        mods[name] = m
        return m

    class ImplementationHelper:
        def addImplementation(self, *args):
            self.args = args

    mod("uno", createUnoStruct=lambda name: types.SimpleNamespace(), getComponentContext=lambda: None)
    mod("unohelper", Base=type("Base", (), {}), ImplementationHelper=ImplementationHelper)
    mod("com")
    mod("com.sun")
    mod("com.sun.star")
    mod("com.sun.star.awt", XCallback=type("XCallback", (), {}))
    mod("com.sun.star.document", XDocumentEventListener=type("XDocumentEventListener", (), {}))
    mod("com.sun.star.frame", XTerminateListener=type("XTerminateListener", (), {}))
    mod("com.sun.star.task", XJob=type("XJob", (), {}))
    return mods


@pytest.fixture
def helper_mod(monkeypatch):
    for name, m in _stub_modules().items():
        monkeypatch.setitem(sys.modules, name, m)
    spec = importlib.util.spec_from_file_location("cblo_helper_under_test", HELPER_PATH)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    monkeypatch.setattr(module, "_log", lambda msg: None)
    return module


@pytest.fixture
def office():
    o = FakeOffice()
    yield o
    o.close()


@pytest.fixture
def helper(helper_mod, office, paths, monkeypatch):
    """Start/stop the real helper (in this process) on the test's runtime dir."""
    monkeypatch.setenv(ipc.ENV_RUNTIME_DIR, str(paths.dir))
    servers = []

    class Helper:
        mod = helper_mod

        def start(self):
            helper_mod._server = None
            server = helper_mod.start(office.ctx)
            assert server is not None
            servers.append(server)
            return server

        def quit(self):
            """LibreOffice quits: the desktop notifies terminate listeners."""
            for listener in list(office.terminate_listeners):
                listener.notifyTermination(None)
            office.terminate_listeners.clear()
            office.event_listeners.clear()
            helper_mod._server = None

    yield Helper()
    for s in servers:
        s.stop()


@pytest.fixture
async def backend(paths):
    b = WriterBackend(writer.helper_socket(paths), call_timeout=2.0, hello_timeout=1.0)
    yield b
    await b.close()


@pytest.fixture
def tools(backend):
    return ToolSet(DocumentRegistry([backend]))


def sample_doc(uid=1, title="Untitled 1", tracking=True):
    return Doc(uid, title, [
        para("Title", "Heading 1"),
        Paragraph([
            Portion("Text", "The quick fox jumps over the "),
            Portion("Redline", redline="Delete", start=True),
            Portion("Text", "lazy "),
            Portion("Redline", redline="Delete", start=False),
            Portion("Text", "dog."),
        ]),
        Table(),
        Paragraph([
            Portion("Text", "Page "),
            Portion("TextField", "7"),
            Portion("Bookmark"),
            Portion("Redline", redline="Insert", start=True),
            Portion("Text", " (new)"),
            Portion("Redline", redline="Insert", start=False),
        ]),
    ], tracking)


async def office_error(coro) -> OfficeError:
    with pytest.raises(OfficeError) as info:
        await coro
    return info.value


# --- the extension package ------------------------------------------------------


def test_helper_and_daemon_agree_on_versions_and_names(helper_mod):
    assert helper_mod.HELPER_VERSION == __version__ == writer.HELPER_VERSION
    assert helper_mod.PROTOCOL_VERSION == writer.PROTOCOL_VERSION
    assert helper_mod.SOCKET_NAME == writer.SOCKET_NAME
    assert helper_mod.MAIN_THREAD_TIMEOUT < writer.CALL_TIMEOUT
    impl = helper_mod.g_ImplementationHelper.args
    assert impl[1] == helper_mod.IMPLEMENTATION_NAME and "com.sun.star.task.Job" in impl[2]


def test_oxt_contains_a_consistent_extension(tmp_path):
    oxt = lo_extension.build_oxt(tmp_path)
    assert oxt.name == "cb-live-office.oxt"
    with zipfile.ZipFile(oxt) as zf:
        names = set(zf.namelist())
        manifest = ET.fromstring(zf.read("META-INF/manifest.xml"))
        ns = "{http://openoffice.org/2001/manifest}"
        for entry in manifest.iter(f"{ns}file-entry"):
            assert entry.get(f"{ns}full-path") in names
        description = zf.read("description.xml").decode()
        assert f'<version value="{__version__}"/>' in description
        assert lo_extension.EXTENSION_ID in description
        components = zf.read("cb_live_office.components").decode()
        jobs = zf.read("Jobs.xcu").decode()
        helper = zf.read(lo_extension.HELPER_FILE).decode()
    impl = re.search(r'IMPLEMENTATION_NAME = "([^"]+)"', helper).group(1)
    assert f'implementation name="{impl}"' in components
    assert f'uri="./{lo_extension.HELPER_FILE}"' in components
    assert f"<value>{impl}</value>" in jobs
    assert 'oor:name="OnStartApp"' in jobs


@pytest.mark.parametrize("env", [
    {ipc.ENV_RUNTIME_DIR: "/tmp/cblo-override"},
    {"XDG_RUNTIME_DIR": "/run/user/501"},
    {"TMPDIR": "/var/folders/xy/abc/T/"},
    {"TMPDIR": "/var/folders/" + "x" * 120},  # too long for AF_UNIX: falls back
    {},
])
def test_helper_finds_the_same_runtime_dir_as_the_daemon(helper_mod, monkeypatch, env):
    for name in (ipc.ENV_RUNTIME_DIR, "XDG_RUNTIME_DIR", "TMPDIR"):
        monkeypatch.delenv(name, raising=False)
    for name, value in env.items():
        monkeypatch.setenv(name, value)
    assert Path(helper_mod.socket_path()) == ipc.default_runtime_dir() / writer.SOCKET_NAME


def test_visible_text_drops_tracked_deletions_only(helper_mod):
    doc = sample_doc()
    texts = [helper_mod.Uno.visible_text(p) for p in helper_mod.Uno.paragraphs(doc)]
    assert texts == ["Title", "The quick fox jumps over the dog.", "Page 7 (new)"]  # table skipped


@pytest.mark.parametrize("hello, fragment", [
    ({"helper": "0.0.0", "protocol": 1, "libreoffice": {"version": "26.2.0.3"}}, "cb-live-office setup"),
    ({"helper": __version__, "protocol": 99, "libreoffice": {"version": "26.2.0.3"}}, "protocol 99"),
    ({"helper": __version__, "protocol": 1, "libreoffice": {"version": "25.8.4.2"}}, "too old"),
    ({"helper": __version__, "protocol": 1, "libreoffice": {}}, "too old"),
    ("nonsense", "invalid hello"),
])
def test_check_hello_explains_mismatches(hello, fragment):
    assert fragment in check_hello(hello)


def test_check_hello_accepts_current_and_newer_libreoffice():
    for version in ("26.2.0.3", "26.8.0.0.alpha1", "27.2"):
        assert check_hello({"helper": __version__, "protocol": 1, "libreoffice": {"version": version}}) is None
    assert parse_version("26.2.0.3") == (26, 2, 0, 3)
    assert parse_version("26.8.0.0.alpha1") == (26, 8, 0, 0)


# --- helper transport -----------------------------------------------------------


def test_helper_socket_is_user_only(helper, paths):
    helper.start()
    sock = paths.dir / "lo-helper.sock"
    assert stat.S_IMODE(os.stat(sock).st_mode) == 0o600
    assert stat.S_IMODE(os.stat(paths.dir).st_mode) == 0o700


def test_helper_answers_json_rpc_on_its_main_thread(helper, office, paths):
    office.docs.append(sample_doc())
    helper.start()
    with socket.socket(socket.AF_UNIX) as s:
        s.connect(str(paths.dir / "lo-helper.sock"))
        f = s.makefile("rwb", buffering=0)

        def call(line):
            f.write(line + b"\n")
            return json.loads(f.readline())

        assert call(b"not json")["error"]["code"] == -32700
        assert call(b'{"jsonrpc":"2.0","id":1,"method":"nope"}')["error"]["code"] == -32601
        r = call(b'{"jsonrpc":"2.0","id":2,"method":"get_paragraphs","params":{"doc":"404"}}')
        assert r["id"] == 2 and r["error"]["data"] == {"error": "DOCUMENT_NOT_FOUND"}
        r = call(b'{"jsonrpc":"2.0","id":3,"method":"get_paragraphs","params":{"doc":"1","start":-1}}')
        assert r["error"]["data"] == {"error": "BAD_REQUEST"}
        r = call(b'{"jsonrpc":"2.0","id":4,"method":"hello"}')
        assert r["result"]["helper"] == __version__ and r["result"]["libreoffice"]["version"] == "26.2.0.3"


def test_second_helper_leaves_a_live_socket_alone(helper, helper_mod, office):
    first = helper.start()
    helper_mod._server = None
    second = helper_mod.Server(office.ctx)
    assert second.start() is False  # another soffice already serves this user
    assert first._sock is not None


def test_stale_socket_file_is_replaced(helper, paths):
    paths.dir.mkdir(mode=0o700, exist_ok=True)
    stale = socket.socket(socket.AF_UNIX)
    stale.bind(str(paths.dir / "lo-helper.sock"))  # bound, never listening: a crashed soffice
    stale.close()
    helper.start()


def test_quit_removes_the_socket_file(helper, paths):
    helper.start()
    helper.quit()
    assert not (paths.dir / "lo-helper.sock").exists()


# --- backend: connecting --------------------------------------------------------


async def test_start_without_libreoffice_does_not_raise_and_tools_hint_to_start_it(backend, tools):
    await backend.start()
    assert not backend.connected
    err = await office_error(tools.call("read", {}))
    assert err.code is ErrorCode.NO_EDITOR_CONNECTED
    assert "LibreOffice" in err.hint


async def test_connects_on_daemon_start_registers_documents_and_holds_daemon(helper, office, paths):
    doc = sample_doc()
    office.docs.append(doc)
    office.current = doc
    helper.start()
    backend = WriterBackend(writer.helper_socket(paths))
    d = Daemon(paths, [backend], idle_timeout=0)
    await d.start()
    try:
        assert backend.connected
        assert d.holders == 1
        docs = d.registry.documents()
        assert [(x.id, x.title, x.editor, x.track_changes, x.active) for x in docs] == [
            ("lo1", "Untitled 1", Editor.WRITER, True, True)
        ]
        assert d.status()["backends"]["writer"]["libreoffice"] == "LibreOffice 26.2.0.3"
    finally:
        await d.close()


async def test_connects_lazily_when_libreoffice_starts_later(backend, tools, helper, office):
    await backend.start()
    assert not backend.connected
    office.docs.append(sample_doc())
    helper.start()
    docs = await tools.call("list_documents", {})
    assert [d.id for d in docs] == ["lo1"]
    assert backend.connected


async def test_reads_visible_paragraphs_and_tracking(helper, office, tools):
    office.docs.append(sample_doc())
    helper.start()
    result = await tools.call("read", {"format": "json", "document": "lo1"})
    paras = result["paragraphs"]
    assert [(p.index, p.style, p.text) for p in paras] == [
        (0, "Heading 1", "Title"),
        (1, "Standard", "The quick fox jumps over the dog."),
        (2, "Standard", "Page 7 (new)"),
    ]
    assert all(p.hash == paragraph_hash(p.text) for p in paras)
    part = await tools.call("read", {"format": "json", "document": "lo1", "start": 1, "end": 2})
    assert [p.index for p in part["paragraphs"]] == [1]
    assert (await tools.call("get_track_changes", {"document": "lo1"}))["track_changes"] is True
    office.docs[0].RecordChanges = False  # the user switches tracking off
    assert (await tools.call("get_track_changes", {"document": "lo1"}))["track_changes"] is False
    assert [d.track_changes for d in await tools.call("list_documents", {})] == [False]


async def test_only_writer_documents_are_listed(helper, office, tools):
    office.docs += [sample_doc(1), Doc(2, "Sheet 1", [], writer=False)]
    helper.start()
    assert [d.title for d in await tools.call("list_documents", {})] == ["Untitled 1"]


@pytest.mark.parametrize("patch, fragment", [
    ({"HELPER_VERSION": "0.0.0"}, "cb-live-office setup"),
    ({"PROTOCOL_VERSION": 2}, "cb-live-office setup"),
])
async def test_helper_version_mismatch_gives_setup_hint(helper, office, tools, backend, monkeypatch, patch, fragment):
    for name, value in patch.items():
        monkeypatch.setattr(helper.mod, name, value)
    office.docs.append(sample_doc())
    helper.start()
    err = await office_error(tools.call("read", {}))
    assert err.code is ErrorCode.NO_EDITOR_CONNECTED
    assert fragment in err.hint
    assert not backend.connected
    assert "error" in backend.status()


async def test_old_libreoffice_is_refused_until_a_supported_one_connects(helper, office, tools, backend):
    office.version = "25.8.3.2"
    office.docs.append(sample_doc())
    helper.start()
    err = await office_error(tools.call("list_documents", {}))
    assert "LibreOffice 25.8.3.2 is too old" in err.hint
    office.version = "26.2.1.1"
    assert [d.id for d in await tools.call("list_documents", {})] == ["lo1"]
    assert backend.unsupported is None


async def test_peer_from_another_user_is_refused(helper, helper_mod, monkeypatch, paths):
    monkeypatch.setattr(helper_mod, "_peer_uid", lambda sock: os.getuid() + 1)
    helper.start()
    with socket.socket(socket.AF_UNIX) as s:
        s.connect(str(paths.dir / "lo-helper.sock"))
        s.settimeout(2)
        assert s.recv(1) == b""  # closed without a word


# --- backend: failures, disconnects, reconnects --------------------------------


async def test_quitting_libreoffice_fails_pending_calls_and_drops_documents(helper, office, paths):
    office.docs.append(sample_doc())
    helper.start()
    backend = WriterBackend(writer.helper_socket(paths), call_timeout=5.0)
    d = Daemon(paths, [backend], idle_timeout=0)
    await d.start()
    try:
        assert [x.id for x in d.registry.documents()] == ["lo1"] and d.holders == 1
        office.hold.clear()  # main thread busy, so the read stays pending
        pending = asyncio.create_task(backend.get_paragraphs("1"))
        await wait_until(lambda: backend._conn is not None and backend._conn.pending)
        helper.quit()
        err = await office_error(pending)
        assert err.code is ErrorCode.NO_EDITOR_CONNECTED
        assert "lost" in err.message and err.hint == CONNECT_HINT[Editor.WRITER]
        assert d.registry.documents() == []
        assert d.holders == 0
        assert not d.registry.any_connected
    finally:
        office.hold.set()
        await d.close()


async def test_restarted_libreoffice_reconnects_without_restarting_the_daemon(helper, office, tools, backend):
    office.docs.append(sample_doc())
    helper.start()
    assert [d.id for d in await tools.call("list_documents", {})] == ["lo1"]
    helper.quit()
    await wait_until(lambda: not backend.connected)
    err = await office_error(tools.call("read", {"document": "lo1"}))
    assert err.code is ErrorCode.NO_EDITOR_CONNECTED
    helper.start()  # LibreOffice started again; the document is a new component
    docs = await tools.call("list_documents", {})
    assert [d.id for d in docs] == ["lo2"]
    result = await tools.call("read", {"format": "json", "document": "lo2", "start": 0, "end": 1})
    assert result["paragraphs"][0].text == "Title"


async def test_blocked_main_thread_gives_editor_busy_from_the_helper(helper, office, tools, monkeypatch):
    office.docs.append(sample_doc())
    helper.start()
    await tools.call("list_documents", {})
    monkeypatch.setattr(helper.mod, "MAIN_THREAD_TIMEOUT", 0.2)
    office.hold.clear()  # e.g. a modal dialog
    err = await office_error(tools.call("get_track_changes", {"document": "lo1"}))
    assert err.code is ErrorCode.EDITOR_BUSY
    assert "dialog" in err.hint


async def test_request_given_up_as_busy_never_runs_later(helper, office, backend, monkeypatch):
    """v0.2 gate: an edit answered with EDITOR_BUSY must not land when the dialog closes."""
    office.docs.append(sample_doc())
    server = helper.start()
    await backend.list_documents()
    ran = []
    real = server.methods.call
    monkeypatch.setattr(server.methods, "call", lambda method, params: (ran.append(method), real(method, params))[1])
    monkeypatch.setattr(helper.mod, "MAIN_THREAD_TIMEOUT", 0.2)
    office.hold.clear()  # a modal dialog
    err = await office_error(backend.get_track_changes("1"))
    assert err.code is ErrorCode.EDITOR_BUSY
    office.hold.set()
    await backend.list_documents()  # the main thread has caught up
    assert ran == ["list_documents"]


async def test_requests_past_the_daemons_deadline_never_run(helper, office, backend, monkeypatch):
    """v0.2 gate: a request the daemon gave up on (EDITOR_BUSY) does not run once LibreOffice is free,
    neither the one waiting for the main thread nor the one queued behind it on the connection."""
    office.docs.append(sample_doc())
    server = helper.start()
    await backend.list_documents()
    ran = []
    real = server.methods.call
    monkeypatch.setattr(server.methods, "call", lambda method, params: (ran.append(method), real(method, params))[1])
    backend.call_timeout = 1.0  # the helper's own 20 s would answer far too late
    office.hold.clear()
    errors = await asyncio.gather(office_error(backend.get_track_changes("1")),
                                  office_error(backend.get_paragraphs("1")))
    assert [e.code for e in errors] == [ErrorCode.EDITOR_BUSY] * 2
    await asyncio.sleep(0.2)
    office.hold.set()
    backend.call_timeout = 5.0
    await backend.list_documents()
    assert ran == ["list_documents"]


async def test_helper_not_answering_gives_editor_busy_from_the_daemon(helper, office, backend, monkeypatch):
    office.docs.append(sample_doc())
    helper.start()
    await backend.list_documents()
    backend.call_timeout = 0.2
    office.hold.clear()
    err = await office_error(backend.get_track_changes("1"))
    assert err.code is ErrorCode.EDITOR_BUSY
    assert backend.connected  # a slow answer is not a lost connection


async def test_helper_errors_map_to_structured_errors(helper, office, backend):
    office.docs.append(sample_doc())
    helper.start()
    err = await office_error(backend.get_paragraphs("404"))
    assert err.code is ErrorCode.DOCUMENT_NOT_FOUND
    with pytest.raises(InvalidRequest):
        await backend.get_paragraphs("1", 3, 1)  # checked before the call
    office.docs[0].body = None  # makes the helper's UNO access raise
    with pytest.raises(HelperError):
        await backend.get_paragraphs("1")
    assert backend.connected


# --- events ------------------------------------------------------------------


async def test_document_events_update_the_registry_without_refresh(helper, office, paths):
    first = sample_doc(1, "Untitled 1")
    office.docs.append(first)
    helper.start()
    backend = WriterBackend(writer.helper_socket(paths))
    registry = DocumentRegistry([backend])
    await backend.start()
    assert [d.id for d in registry.documents()] == ["lo1"]

    second = sample_doc(2, "Report.odt", tracking=False)
    office.docs.append(second)
    office.current = second
    office.fire("OnLoad", second)
    await wait_until(lambda: len(registry.documents()) == 2)
    assert registry.active_id() == "lo2"

    office.current = first
    office.fire("OnFocus", first)
    await wait_until(lambda: registry.active_id() == "lo1")

    first.title = "Renamed.odt"
    office.fire("OnTitleChanged", first)
    await wait_until(lambda: registry.documents()[0].title == "Renamed.odt")

    office.fire("OnFocus", Doc(3, "Sheet", [], writer=False))  # a Calc window took focus
    await wait_until(lambda: registry.active_id() is None)

    office.fire("OnUnload", second)
    office.docs.remove(second)
    await wait_until(lambda: [d.id for d in registry.documents()] == ["lo1"])
    await backend.close()


# --- backend: what is not built yet --------------------------------------------


async def test_features_not_built_yet_are_unsupported(backend):
    assert backend.capabilities() == {
        Capability.READ, Capability.SELECTION, Capability.REPLACE, Capability.INSERT, Capability.DELETE,
        Capability.STYLES, Capability.TRACK_CHANGES, Capability.PARAGRAPH_IDS, Capability.SINGLE_UNDO,
        Capability.COMMENTS, Capability.COMMENT_REPLIES, Capability.COMMENT_RESOLVE, Capability.LINKS,
        Capability.CURSOR_STATUS,
    }
    target = ParagraphTarget(0, "abcd")
    assert (await office_error(backend.replace_range("1", target, "x"))).code is ErrorCode.UNSUPPORTED


def test_default_backends_include_writer_unless_disabled(paths, monkeypatch):
    from cb_live_office_mcp_server.daemon import default_backends

    monkeypatch.setenv("CB_LIVE_OFFICE_WRITER", "1")
    found = [b for b in default_backends(paths) if isinstance(b, WriterBackend)]
    assert len(found) == 1 and found[0].socket_path == paths.dir / "lo-helper.sock"
    monkeypatch.setenv("CB_LIVE_OFFICE_WRITER", "0")
    assert not [b for b in default_backends(paths) if isinstance(b, WriterBackend)]


# --- replace_text in the helper (A10) ---------------------------------------------
# The writes need real UNO cursors and run in test_writer_live.py. Here: the
# pure matching and mapping, and every refusal, which must write nothing.


@pytest.mark.parametrize(
    "texts, needle, within",
    [
        (["aaa b", "b aa"], "aa", None),
        (["aaa b", "b aa"], "aa", 1),
        (["Cat cat"], "cat", None),
        (["a", "b"], "a\nb", None),
        (["x"], "", None),
        (["héllo 👋 héllo"], "héllo", None),
    ],
)
def test_helper_finds_text_like_the_daemon(helper_mod, texts, needle, within):
    from cb_live_office_mcp_server.addressing import find_text

    paras = [Para.make(i, t) for i, t in enumerate(texts)]
    expected = [(m.paragraph, m.start, m.end) for m in find_text(paras, needle, within)]
    assert helper_mod.find_text(texts, needle, within) == expected


def test_helper_selects_like_the_daemon(helper_mod):
    m = [(0, 0, 1), (1, 0, 1)]
    assert helper_mod.select_match(m) is None
    assert helper_mod.select_match(m, 2) == (1, 0, 1)
    assert helper_mod.select_match(m, 3) is None
    assert helper_mod.select_match(m[:1]) == (0, 0, 1)


def segments(helper_mod, *portions):
    return helper_mod.portion_segments(Paragraph(list(portions)))


def test_locate_maps_visible_offsets_to_portions_in_characters(helper_mod):
    a, b = Portion("Text", "Hi 👋 "), Portion("Text", "there")
    segs = segments(helper_mod, a, Portion("Bookmark"), b)
    # visible "Hi 👋 there": "👋 th" starts in a and ends in b
    first, first_off, last, last_off = helper_mod.locate(segs, 3, 7)
    assert (first, first_off, last, last_off) == (a, 3, b, 2)
    # " th" starts after the emoji: 4 characters into a (goRight counts code points, not UTF-16)
    assert helper_mod.locate(segs, 4, 7)[1] == 4
    assert helper_mod.locate(segs, 0, 2) == (a, 0, a, 2)
    assert helper_mod.locate(segs, 5, 10) == (b, 0, b, 5)  # starts at b's first character


def test_locate_refuses_hidden_and_opaque_content(helper_mod):
    deletion = segments(
        helper_mod,
        Portion("Text", "ab"),
        Portion("Redline", redline="Delete", start=True),
        Portion("Text", "XX"),
        Portion("Redline", redline="Delete", start=False),
        Portion("Text", "cd"),
    )
    assert isinstance(helper_mod.locate(deletion, 1, 3), str)  # "bc" spans the deletion
    assert helper_mod.locate(deletion, 0, 2)[0].getString() == "ab"  # ends before it
    assert helper_mod.locate(deletion, 2, 4)[0].getString() == "cd"  # starts after it
    field = segments(helper_mod, Portion("Text", "Page "), Portion("TextField", "7"), Portion("Text", " of"))
    assert isinstance(helper_mod.locate(field, 3, 7), str)
    assert isinstance(helper_mod.locate(field, 5, 6), str)  # the field alone
    footnote = segments(helper_mod, Portion("Text", "ab"), Portion("Footnote", "1"), Portion("Text", "cd"))
    assert isinstance(helper_mod.locate(footnote, 1, 3), str)


def test_locate_never_spans_comment_anchors(helper_mod):
    # Live LO 26.2: a tracked deletion across a comment's end anchor deletes the comment.
    segs = segments(
        helper_mod, Portion("Text", "The "), Portion("Annotation"), Portion("Text", "tiger"),
        Portion("AnnotationEnd"), Portion("Text", " sat"),
    )
    assert isinstance(helper_mod.locate(segs, 0, 13), str)
    assert isinstance(helper_mod.locate(segs, 6, 11), str)  # across the end anchor
    assert not isinstance(helper_mod.locate(segs, 4, 9), str)  # exactly the commented text
    assert not isinstance(helper_mod.locate(segs, 5, 7), str)  # inside it



async def replace_via_helper(helper, office, tools, args, doc=None):
    office.docs.append(doc or sample_doc())
    helper.start()
    return await tools.call("replace_text", {"document": "Untitled 1", **args})


async def test_helper_tracking_off_writes_nothing(helper, office, tools):
    err = await office_error(
        replace_via_helper(helper, office, tools, {"old": "dog", "new": "cat"}, sample_doc(tracking=False))
    )
    assert err.code is ErrorCode.TRACKING_OFF


@pytest.mark.parametrize(
    "args, code",
    [
        ({"old": "lazy", "new": "x"}, ErrorCode.CONFLICT_NOT_FOUND),  # tracked deletion is not visible
        ({"old": "e", "new": "x"}, ErrorCode.AMBIGUOUS),
        ({"old": "Title", "new": "x", "within_paragraph": 1}, ErrorCode.CONFLICT_NOT_FOUND),
        ({"old": "the dog", "new": "x"}, ErrorCode.UNSUPPORTED),  # spans the tracked deletion
        ({"old": "Page 7", "new": "x"}, ErrorCode.UNSUPPORTED),  # spans a field
    ],
)
async def test_helper_refusals_reach_the_agent_as_structured_errors(helper, office, tools, args, code):
    # Refusals return before the helper creates a cursor; the stub has none, so a write would crash.
    err = await office_error(replace_via_helper(helper, office, tools, args))
    assert err.code is code


async def test_helper_rejects_breaks_in_new(helper, office, tools, backend):
    office.docs.append(sample_doc())
    helper.start()
    await tools.call("list_documents", {})
    with pytest.raises(InvalidRequest):
        await backend.replace_range("1", TextTarget("dog"), "a\nb")
