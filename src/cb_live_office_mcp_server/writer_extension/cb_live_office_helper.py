"""cb-live-office helper: runs inside soffice as a Python UNO component (spec §4.1, D3, D34).

Shipped in `cb-live-office.oxt`. A job bound to `OnStartApp` (Jobs.xcu)
calls `HelperJob.execute`, which starts one listener thread and returns.
The job is also bound to `OnNew`/`OnLoad` as a fallback; starting twice is a
no-op.

Transport: line-delimited JSON-RPC 2.0 on a Unix socket in the user's
runtime dir (directory 0700, socket 0600, peer uid checked). The helper
listens, the daemon connects. The daemon's first request is `hello`, which
returns the helper and protocol version; the daemon decides whether they
match.

Threading: socket threads never touch UNO. Every request runs on soffice's
main (VCL) thread through `com.sun.star.awt.AsyncCallback`; no answer
within MAIN_THREAD_TIMEOUT gives EDITOR_BUSY (D34). Document events from
`theGlobalEventBroadcaster` arrive on the main thread and are queued to each
connection's writer thread as JSON-RPC notifications (`event`).

Reads use the visible text (D35): text portions inside a tracked deletion
are dropped. The helper never saves and never toggles tracking. It writes
author information only on comments it creates itself (D37): Author,
Initials and Date of the `[label] edited` marker come from the LibreOffice
profile and the clock, as if the user had typed the comment (F13).

`replace_text` (A10) matches like the daemon's `addressing.find_text` on the
visible text, maps the match to UNO cursors through the paragraph's text
portions, and writes the replacement and its marker inside one undo context.
When it cannot pick exactly one match it writes nothing and returns the
matches; the daemon builds the error.

With CB_LIVE_OFFICE_HELPER_TESTING=1 in soffice's environment, `test_*`
methods (undo, comments, redlines, document state) serve the live tests.

This file cannot import the cb_live_office_mcp_server package: it runs on
LibreOffice's own Python. Keep `_runtime_dir` in step with
`ipc.default_runtime_dir`.
"""

import json
import os
import queue
import socket
import stat
import struct
import sys
import tempfile
import threading
import time
import traceback

import uno
import unohelper
from com.sun.star.awt import XCallback
from com.sun.star.document import XDocumentEventListener
from com.sun.star.frame import XTerminateListener
from com.sun.star.task import XJob

HELPER_VERSION = "0.0.1"  # = cb_live_office_mcp_server.__version__ (tests check)
PROTOCOL_VERSION = 1  # = writer.PROTOCOL_VERSION in the daemon
IMPLEMENTATION_NAME = "com.chriesibaum.cblo.HelperJob"
SOCKET_NAME = "lo-helper.sock"
ENV_RUNTIME_DIR = "CB_LIVE_OFFICE_RUNTIME_DIR"
ENV_TESTING = "CB_LIVE_OFFICE_HELPER_TESTING"
MAIN_THREAD_TIMEOUT = 20.0  # below the daemon's call timeout, so the daemon sees EDITOR_BUSY
MAX_LINE = 1024 * 1024
_MAX_SOCKET_PATH = 100

# Portion types whose string is part of what the user reads in the paragraph.
_VISIBLE_PORTIONS = frozenset({"Text", "TextField"})
# Zero-width marks an edit may span without removing anything the user sees.
_TRANSPARENT_PORTIONS = frozenset({"Bookmark", "ReferenceMark", "DocumentIndexMark", "SoftPageBreak"})
# A replacement stays inside its paragraph (= tools._BREAKS in the daemon).
_BREAKS = frozenset("\n\r\v\f\x1c\x1d\x1e\x85\u2028\u2029")


class RpcError(Exception):
    def __init__(self, code, message, error=None):
        super().__init__(message)
        self.code = code
        self.message = message
        self.error = error  # one of the daemon's ErrorCode names, or None


def _log(msg):
    sys.stderr.write(f"cb-live-office helper: {msg}\n")
    sys.stderr.flush()


# --------------------------------------------------------------- socket path


def _runtime_dir():
    """Same rules as the daemon's ipc.default_runtime_dir."""
    override = os.environ.get(ENV_RUNTIME_DIR)
    if override:
        return override
    base = os.environ.get("XDG_RUNTIME_DIR")
    if not base and sys.platform == "darwin":
        base = os.environ.get("TMPDIR") or _darwin_user_temp()
    if base:
        candidate = os.path.join(base, "cb-live-office")
        if len(os.path.join(candidate, "daemon.sock")) <= _MAX_SOCKET_PATH:
            return candidate
    root = tempfile.gettempdir() if sys.platform != "darwin" else "/tmp"
    return os.path.join(root, f"cb-live-office-{os.getuid()}")


def _darwin_user_temp():
    try:
        return os.confstr(65537)  # _CS_DARWIN_USER_TEMP_DIR; Python knows no name for it
    except (ValueError, OSError, AttributeError):
        return None


def socket_path():
    return os.path.join(_runtime_dir(), SOCKET_NAME)


def _ensure_private_dir(path):
    os.makedirs(path, mode=0o700, exist_ok=True)
    st = os.lstat(path)
    if not stat.S_ISDIR(st.st_mode) or st.st_uid != os.getuid():
        raise OSError(f"{path} is not a directory owned by the current user")
    if st.st_mode & 0o077:
        os.chmod(path, 0o700)


def _peer_uid(sock):
    try:
        if hasattr(socket, "SO_PEERCRED"):
            raw = sock.getsockopt(socket.SOL_SOCKET, socket.SO_PEERCRED, struct.calcsize("3i"))
            return struct.unpack("3i", raw)[1]
        if sys.platform == "darwin":  # SOL_LOCAL=0, LOCAL_PEERCRED=1 -> struct xucred
            raw = sock.getsockopt(0, 1, struct.calcsize("IIh16I"))
            return struct.unpack_from("II", raw)[1]
    except OSError:
        return None
    return None


# ------------------------------------------------------- text targets (pure)


def find_text(texts, needle, within_paragraph=None):
    """= addressing.find_text: exact, case-sensitive, per paragraph, overlaps count."""
    out = []
    if not needle:
        return out
    for index, text in enumerate(texts):
        if within_paragraph is not None and index != within_paragraph:
            continue
        pos = text.find(needle)
        while pos != -1:
            out.append((index, pos, pos + len(needle)))
            pos = text.find(needle, pos + 1)
    return out


def select_match(matches, occurrence=None):
    """The match a target names, or None (the daemon then reports why)."""
    if occurrence is not None:
        return matches[occurrence - 1] if 1 <= occurrence <= len(matches) else None
    return matches[0] if len(matches) == 1 else None


def portion_segments(paragraph):
    """(kind, visible_start, visible_end, portion) per text portion, in order.

    kind is "text" (visible, editable), "hidden" (inside a tracked deletion),
    "mark" (zero width, safe to span) or "opaque" (fields, footnotes, frames,
    comment anchors, tracked-deletion boundaries: an edit must not span it).
    Live LO 26.2: a tracked deletion across a comment's end anchor deletes
    the comment, so comment anchors are opaque even when tracking is on.
    """
    out, pos, deleting = [], 0, 0
    enum = paragraph.createEnumeration()
    while enum.hasMoreElements():
        portion = enum.nextElement()
        kind = portion.TextPortionType
        if kind == "Redline":
            if portion.RedlineType == "Delete":
                deleting += 1 if portion.IsStart else -1
                out.append(("opaque", pos, pos, portion))
            else:
                out.append(("mark", pos, pos, portion))
            continue
        if deleting > 0:
            out.append(("hidden", pos, pos, portion))
            continue
        width = len(portion.getString()) if kind in _VISIBLE_PORTIONS else 0
        if kind == "Text":
            out.append(("text", pos, pos + width, portion))
        elif kind in _TRANSPARENT_PORTIONS:
            out.append(("mark", pos, pos, portion))
        else:
            out.append(("opaque", pos, pos + width, portion))
        pos += width
    return out


def locate(segments, start, end):
    """Map visible [start, end) to (start portion, offset, end portion, offset), offsets in characters.

    Returns a reason string instead when the range starts or ends outside
    plain text, or spans anything the user would lose or not see.
    """
    first = last = None
    for kind, a, b, portion in segments:
        if b <= start and not (a == b == start):
            continue  # entirely before
        if a >= end and not (start == end == a):
            break  # entirely after
        inside = a < end and b > start if a != b else start < a < end
        if kind in ("opaque", "hidden") and inside:
            return "the text spans a tracked deletion, field, footnote or comment anchor"
        if kind != "text":
            continue
        if first is None and a <= start < b:
            first = (portion, a)
        if a < end <= b:
            last = (portion, a)
    if first is None or last is None:
        return "the text does not start and end in plain text"
    fp, fa = first
    lp, la = last
    # XTextCursor.goRight/goLeft count characters (code points), as Python
    # does, not UTF-16 units (live LO 26.2, with an emoji before the match).
    return fp, start - fa, lp, end - la


# ---------------------------------------------------------------- UNO access


class Uno:
    """Document access. Every method here runs on the main thread."""

    def __init__(self, ctx):
        self.ctx = ctx

    def _service(self, name):
        return self.ctx.ServiceManager.createInstanceWithContext(name, self.ctx)

    def desktop(self):
        return self._service("com.sun.star.frame.Desktop")

    def config(self, nodepath):
        provider = self._service("com.sun.star.configuration.ConfigurationProvider")
        pv = uno.createUnoStruct("com.sun.star.beans.PropertyValue")
        pv.Name, pv.Value = "nodepath", nodepath
        return provider.createInstanceWithArguments("com.sun.star.configuration.ConfigurationAccess", (pv,))

    def libreoffice_version(self):
        product = self.config("/org.openoffice.Setup/Product")
        return product.ooName, product.ooSetupVersionAboutBox

    @staticmethod
    def is_writer(component):
        try:
            return component is not None and component.supportsService("com.sun.star.text.TextDocument")
        except Exception:  # noqa: BLE001  (disposed component)
            return False

    def writer_documents(self):
        docs = []
        enum = self.desktop().getComponents().createEnumeration()
        while enum.hasMoreElements():
            comp = enum.nextElement()
            if self.is_writer(comp):
                docs.append(comp)
        return docs

    @staticmethod
    def key(doc):
        return str(doc.RuntimeUID)

    @staticmethod
    def title(doc):
        try:
            return doc.getCurrentController().getFrame().getTitle()
        except Exception:  # noqa: BLE001  (no view yet, or closing)
            try:
                return doc.getTitle()
            except Exception:  # noqa: BLE001
                return ""

    def describe(self, doc):
        return {"key": self.key(doc), "title": self.title(doc) or "Untitled",
                "track_changes": bool(doc.RecordChanges)}

    def active_key(self):
        current = self.desktop().getCurrentComponent()
        return self.key(current) if self.is_writer(current) else None

    def find(self, key):
        for doc in self.writer_documents():
            if self.key(doc) == key:
                return doc
        raise RpcError(-32001, f"Writer document {key} is not open", "DOCUMENT_NOT_FOUND")

    @staticmethod
    def paragraphs(doc):
        """Top-level body paragraphs in document order (tables come with F10)."""
        enum = doc.getText().createEnumeration()
        while enum.hasMoreElements():
            p = enum.nextElement()
            if p.supportsService("com.sun.star.text.Paragraph"):
                yield p

    def profile_author(self):
        """What LibreOffice writes on a comment the user types (D37). Read-only."""
        data = self.config("/org.openoffice.UserProfile/Data")
        name = " ".join(part for part in (data.givenname.strip(), data.sn.strip()) if part)
        return name, data.initials.strip()

    def now(self):
        t = time.time()
        lt = time.localtime(t)
        dt = uno.createUnoStruct("com.sun.star.util.DateTime")
        dt.Year, dt.Month, dt.Day = lt.tm_year, lt.tm_mon, lt.tm_mday
        dt.Hours, dt.Minutes, dt.Seconds = lt.tm_hour, lt.tm_min, lt.tm_sec
        dt.NanoSeconds = int((t % 1) * 1e9)
        return dt

    def insert_comment(self, doc, cursor, content, absorb):
        """An agent comment, with the profile user and time as its author and date (D37).

        A range comment needs a start->end cursor (S2: search results and
        leftward selections raise "no SwTextAttr inserted?").
        """
        text = cursor.getText()
        if absorb:
            forward = text.createTextCursorByRange(cursor.getStart())
            forward.gotoRange(cursor.getEnd(), True)
            cursor = forward
        ann = doc.createInstance("com.sun.star.text.textfield.Annotation")
        ann.Content = content
        ann.Author, ann.Initials = self.profile_author()
        ann.DateTimeValue = self.now()
        text.insertTextContent(cursor, ann, absorb)
        return ann

    @staticmethod
    def visible_text(paragraph):
        """The paragraph as the user sees it: tracked deletions omitted (D35, S2)."""
        out, deleting = [], 0
        enum = paragraph.createEnumeration()
        while enum.hasMoreElements():
            portion = enum.nextElement()
            kind = portion.TextPortionType
            if kind == "Redline":
                if portion.RedlineType == "Delete":
                    deleting += 1 if portion.IsStart else -1
                continue
            if kind in _VISIBLE_PORTIONS and deleting <= 0:
                out.append(portion.getString())
        return "".join(out)


# ------------------------------------------------------------------ methods


class Methods:
    def __init__(self, office):
        self.office = office

    def call(self, method, params):
        fn = {
            "hello": self.hello,
            "list_documents": self.list_documents,
            "get_paragraphs": self.get_paragraphs,
            "get_track_changes": self.get_track_changes,
            "replace_text": self.replace_text,
        }.get(method)
        if fn is None and method.startswith("test_") and os.environ.get(ENV_TESTING) == "1":
            fn = getattr(self, method, None)
        if fn is None:
            raise RpcError(-32601, f"method not found: {method}")
        return fn(params)

    def hello(self, params):
        name, version = self.office.libreoffice_version()
        return {"helper": HELPER_VERSION, "protocol": PROTOCOL_VERSION,
                "libreoffice": {"name": name, "version": version},
                "python": sys.version.split()[0], "pid": os.getpid()}

    def list_documents(self, params):
        return {"documents": [self.office.describe(d) for d in self.office.writer_documents()],
                "active": self.office.active_key()}

    def get_paragraphs(self, params):
        doc = self.office.find(_str(params, "doc"))
        start = params.get("start", 0)
        end = params.get("end")
        if not isinstance(start, int) or start < 0 or (end is not None and (not isinstance(end, int) or end < start)):
            raise RpcError(-32602, f"bad paragraph interval {start}..{end}", "BAD_REQUEST")
        out, count = [], 0
        for i, p in enumerate(self.office.paragraphs(doc)):
            count = i + 1  # walk to the end for the count; only the slice pays for visible_text
            if i >= start and (end is None or i < end):
                out.append({"index": i, "style": p.ParaStyleName or "", "text": self.office.visible_text(p)})
        return {"count": count, "paragraphs": out}

    def get_track_changes(self, params):
        doc = self.office.find(_str(params, "doc"))
        return {"track_changes": bool(doc.RecordChanges)}


    def replace_text(self, params):
        """Text-anchored replace as one undo step; answers per backend.replace_outcome."""
        doc = self.office.find(_str(params, "doc"))
        needle = _str(params, "text")
        new = params.get("new")
        if not isinstance(new, str) or any(c in new for c in _BREAKS):
            raise RpcError(-32602, "'new' must be a string without line or paragraph breaks", "BAD_REQUEST")
        occurrence = _opt_int(params, "occurrence", 1)
        within = _opt_int(params, "within_paragraph", 0)
        marker = params.get("marker")
        if marker is not None and (not isinstance(marker, str) or not marker):
            raise RpcError(-32602, "'marker' must be a non-empty string or null", "BAD_REQUEST")
        label = params.get("label") if isinstance(params.get("label"), str) else None
        if params.get("track", True) is not False and not doc.RecordChanges:
            return {"status": "tracking_off"}

        paras = list(self.office.paragraphs(doc))
        texts = [self.office.visible_text(p) for p in paras]
        matches = find_text(texts, needle, within)
        chosen = select_match(matches, occurrence)
        if chosen is None:
            return {"status": "no_match", "matches": [list(m) for m in matches]}
        index, start, end = chosen
        para = paras[index]
        located = locate(portion_segments(para), start, end)
        if isinstance(located, str):
            return {"status": "unmappable", "reason": located}
        first, first_off, last, last_off = located
        text = para.getText()
        old = text.createTextCursorByRange(first.getStart())
        old.goRight(first_off, False)
        stop = text.createTextCursorByRange(last.getStart())
        stop.goRight(last_off, False)
        old.gotoRange(stop.getStart(), True)
        if old.getString() != needle:
            return {"status": "unmappable", "reason": "LibreOffice's text differs from the shown text here"}

        undo = doc.getUndoManager()
        undo.enterUndoContext(f"{label}: replace text" if label else "Replace text")
        try:
            ann = None
            # Delete first (a tracked deletion when tracking is on; `old` then
            # still spans the deleted text), then insert after it. The other
            # order fails: a cursor grows over text inserted at its end, so
            # deleting the old text would take the new text with it. Replacing
            # in place leaves a range over both revisions that cannot take a
            # comment (S2).
            old.setString("")
            cur = text.createTextCursorByRange(old.getEnd())
            if new:
                text.insertString(cur, new, False)
                cur.goLeft(len(new), True)  # selects the new text
            if marker is not None:
                ann = self.office.insert_comment(doc, cur, marker, absorb=bool(new))
        finally:
            undo.leaveUndoContext()
        return {
            "status": "ok",
            "paragraph": index,
            "old_text": needle,
            "text": self.office.visible_text(para),
            "style": para.ParaStyleName or "",
            "id": None,
            "tracked": bool(doc.RecordChanges),
            "marker_id": (ann.Name or None) if ann is not None else None,
        }

    # --- live tests only (CB_LIVE_OFFICE_HELPER_TESTING=1) -----------------

    def test_undo(self, params):
        doc = self.office.find(_str(params, "doc"))
        doc.getUndoManager().undo()
        return True

    def test_state(self, params):
        doc = self.office.find(_str(params, "doc"))
        undo = doc.getUndoManager()
        return {"modified": bool(doc.isModified()), "location": doc.getLocation(),
                "undo": list(undo.getAllUndoActionTitles()), "track_changes": bool(doc.RecordChanges)}

    def test_comments(self, params):
        doc = self.office.find(_str(params, "doc"))
        out = []
        enum = doc.getTextFields().createEnumeration()
        while enum.hasMoreElements():
            f = enum.nextElement()
            if f.supportsService("com.sun.star.text.textfield.Annotation"):
                dt = f.DateTimeValue
                out.append({"name": f.Name, "content": f.Content, "author": f.Author,
                            "initials": f.Initials, "year": dt.Year,
                            "anchor": f.getAnchor().getString()})
        return out

    def test_redlines(self, params):
        doc = self.office.find(_str(params, "doc"))
        out = []
        enum = doc.getRedlines().createEnumeration()
        while enum.hasMoreElements():
            r = enum.nextElement()
            start, end = r.RedlineStart, r.RedlineEnd
            try:
                cur = start.getText().createTextCursorByRange(start)
                cur.gotoRange(end, True)
                text = cur.getString()
            except Exception:  # noqa: BLE001  (a range across cells or frames)
                text = None
            out.append({"type": r.RedlineType, "author": r.RedlineAuthor, "text": text})
        return out


def _opt_int(params, name, minimum):
    value = params.get(name)
    if value is None:
        return None
    if isinstance(value, bool) or not isinstance(value, int) or value < minimum:
        raise RpcError(-32602, f"'{name}' must be an integer >= {minimum}", "BAD_REQUEST")
    return value


def _str(params, name):
    value = params.get(name)
    if not isinstance(value, str) or not value:
        raise RpcError(-32602, f"'{name}' must be a non-empty string", "BAD_REQUEST")
    return value


# --------------------------------------------------------------- transport


class _MainThreadCall(unohelper.Base, XCallback):
    def __init__(self, fn):
        self.fn = fn
        self.result = None
        self.error = None
        self.done = threading.Event()

    def notify(self, _data):
        try:
            self.result = self.fn()
        except BaseException as exc:  # noqa: BLE001  (reported to the caller)
            self.error = exc
        finally:
            self.done.set()


class _Connection:
    def __init__(self, server, sock):
        self.server = server
        self.sock = sock
        self.out = queue.Queue()
        self.closed = threading.Event()

    def send(self, message):
        if not self.closed.is_set():
            self.out.put(message)

    def start(self):
        threading.Thread(target=self._write_loop, daemon=True, name="cblo-write").start()
        threading.Thread(target=self._read_loop, daemon=True, name="cblo-read").start()

    def close(self):
        if self.closed.is_set():
            return
        self.closed.set()
        self.out.put(None)
        try:
            self.sock.shutdown(socket.SHUT_RDWR)
        except OSError:
            pass
        self.sock.close()
        self.server.forget(self)

    def _write_loop(self):
        while True:
            message = self.out.get()
            if message is None:
                return
            try:
                self.sock.sendall((json.dumps(message, ensure_ascii=False) + "\n").encode("utf-8"))
            except OSError:
                self.close()
                return

    def _read_loop(self):
        try:
            with self.sock.makefile("rb") as f:
                while not self.closed.is_set():
                    line = f.readline(MAX_LINE + 1)
                    if not line:
                        break
                    if len(line) > MAX_LINE:
                        _log("request line too long; closing the connection")
                        break
                    if line.strip():
                        self.send(self.server.handle(line))
        except OSError:
            pass
        finally:
            self.close()


class Server(unohelper.Base, XDocumentEventListener, XTerminateListener):
    """The listener thread, its connections, and the event/terminate hooks."""

    def __init__(self, ctx):
        self.ctx = ctx
        self.office = Uno(ctx)
        self.methods = Methods(self.office)
        self.path = socket_path()
        self._sock = None
        self._inode = None
        self._conns = set()
        self._lock = threading.Lock()

    # --- lifecycle (main thread) ----------------------------------------

    def start(self):
        _ensure_private_dir(os.path.dirname(self.path))
        if self._other_helper_alive():
            _log(f"another helper already serves {self.path}; not starting")
            return False
        try:
            os.unlink(self.path)
        except FileNotFoundError:
            pass
        sock = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)
        old = os.umask(0o177)
        try:
            sock.bind(self.path)
        finally:
            os.umask(old)
        os.chmod(self.path, 0o600)
        sock.listen(8)
        self._sock = sock
        self._inode = os.stat(self.path).st_ino
        try:
            self.ctx.getValueByName("/singletons/com.sun.star.frame.theGlobalEventBroadcaster") \
                .addDocumentEventListener(self)
        except Exception as exc:  # noqa: BLE001  (events are an optimisation; listing still works)
            _log(f"no document events: {exc}")
        try:
            self.office.desktop().addTerminateListener(self)
        except Exception as exc:  # noqa: BLE001
            _log(f"no terminate listener: {exc}")
        threading.Thread(target=self._accept_loop, daemon=True, name="cblo-helper").start()
        _log(f"listening on {self.path}")
        return True

    def _other_helper_alive(self):
        probe = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)
        probe.settimeout(0.5)
        try:
            probe.connect(self.path)
            return True
        except OSError:
            return False
        finally:
            probe.close()

    def stop(self):
        sock, self._sock = self._sock, None
        if sock is not None:
            sock.close()
            try:  # only our own socket file, not one a newer helper bound since
                if os.stat(self.path).st_ino == self._inode:
                    os.unlink(self.path)
            except OSError:
                pass
        with self._lock:
            conns = list(self._conns)
        for conn in conns:
            conn.close()

    def forget(self, conn):
        with self._lock:
            self._conns.discard(conn)

    def _accept_loop(self):
        while self._sock is not None:
            try:
                conn, _ = self._sock.accept()
            except OSError:
                return
            uid = _peer_uid(conn)
            if uid is not None and uid != os.getuid():
                _log("refused a connection from another user")
                conn.close()
                continue
            c = _Connection(self, conn)
            with self._lock:
                self._conns.add(c)
            c.start()

    # --- requests (socket threads) --------------------------------------

    def handle(self, line):
        try:
            request = json.loads(line)
            rid = request.get("id")
            method = request["method"]
            params = request.get("params") or {}
            if not isinstance(method, str) or not isinstance(params, dict):
                raise TypeError
        except (ValueError, KeyError, TypeError, AttributeError):
            return {"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": "malformed request"}}
        try:
            result = self._on_main_thread(lambda: self.methods.call(method, params))
            return {"jsonrpc": "2.0", "id": rid, "result": result}
        except RpcError as e:
            error = {"code": e.code, "message": e.message}
            if e.error:
                error["data"] = {"error": e.error}
            return {"jsonrpc": "2.0", "id": rid, "error": error}
        except Exception as e:  # noqa: BLE001  (UNO exceptions: report, keep serving)
            return {"jsonrpc": "2.0", "id": rid, "error": {
                "code": -32603, "message": f"{type(e).__name__}: {e}",
                "data": {"traceback": traceback.format_exc(limit=8)}}}

    def _on_main_thread(self, fn):
        callback = self.ctx.ServiceManager.createInstanceWithContext("com.sun.star.awt.AsyncCallback", self.ctx)
        call = _MainThreadCall(fn)
        callback.addCallback(call, None)
        if not call.done.wait(MAIN_THREAD_TIMEOUT):
            raise RpcError(-32040, f"LibreOffice did not run the request within {MAIN_THREAD_TIMEOUT:g}s",
                           "EDITOR_BUSY")
        if call.error is not None:
            raise call.error
        return call.result

    # --- events (main thread) --------------------------------------------

    def _broadcast(self, event, **data):
        message = {"jsonrpc": "2.0", "method": "event", "params": {"event": event, **data}}
        with self._lock:
            conns = list(self._conns)
        for conn in conns:
            conn.send(message)

    def documentEventOccured(self, event):  # noqa: N802  (UNO spelling)
        doc = event.Source
        if not self.office.is_writer(doc):
            if event.EventName == "OnFocus":
                self._broadcast("activated", key=None)
            return
        try:
            name = event.EventName
            if name in ("OnNew", "OnLoad"):
                self._broadcast("opened", document=self.office.describe(doc),
                                active=self.office.active_key() == self.office.key(doc))
            elif name == "OnFocus":
                self._broadcast("activated", key=self.office.key(doc))
            elif name in ("OnTitleChanged", "OnSaveAsDone", "OnModeChanged"):
                self._broadcast("changed", document=self.office.describe(doc))
            elif name == "OnUnload":
                self._broadcast("closed", key=self.office.key(doc))
        except Exception as exc:  # noqa: BLE001  (never disturb LibreOffice from a listener)
            _log(f"event {event.EventName}: {exc}")

    def queryTermination(self, event):  # noqa: N802
        pass

    def notifyTermination(self, event):  # noqa: N802
        self.stop()

    def disposing(self, source):
        pass


# ---------------------------------------------------------------------- job

_server = None
_server_lock = threading.Lock()


def start(ctx):
    """Start the helper once per soffice process. Returns the running Server or None."""
    global _server
    with _server_lock:
        if _server is None:
            server = Server(ctx)
            try:
                if server.start():
                    _server = server
            except Exception as exc:  # noqa: BLE001  (never break LibreOffice startup)
                _log(f"failed to start: {exc}")
        return _server


class HelperJob(unohelper.Base, XJob):
    def __init__(self, ctx):
        self.ctx = ctx

    def execute(self, args):
        start(self.ctx)
        return None


g_ImplementationHelper = unohelper.ImplementationHelper()
g_ImplementationHelper.addImplementation(HelperJob, IMPLEMENTATION_NAME, (IMPLEMENTATION_NAME, "com.sun.star.task.Job"))
