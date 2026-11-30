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
Initials and Date of agent comments and `[label] edited` markers come from
the LibreOffice profile and the clock, as if the user had typed the comment
(F13).

`list_comments` (B7) reads every Annotation field with its thread
(`ParentName`) and resolved state; `add_comment` anchors an agent comment
on text or a whole paragraph in one undo context. With `reply_to` it
replies in a thread (`ParentName`), and `resolve_comment` sets `Resolved`
(B8); each is one undo context.

`get_selection` (B1) reports the first range of the current text selection
as paragraph indices plus the visible text around it; it never moves the
selection. Reads carry each paragraph's `OutlineLevel` (1-10, 0 = body).

`replace_text` (A10) matches like the daemon's `addressing.find_text` on the
visible text, maps the match to UNO cursors through the paragraph's text
portions, and writes the replacement and its marker inside one undo context.
When it cannot pick exactly one match it writes nothing and returns the
matches; the daemon builds the error.

Paragraph ids (B2, D36): LibreOffice has no read-only paragraph id, so
the helper holds each body paragraph's `SwXParagraph` (Writer returns the
same object per text node while it is referenced) and names it `lp<n>`.
`check_target` checks a paragraph or range target on the visible-text hash,
the id only locating the paragraph, like the daemon's `addressing`.

`insert_paragraphs` (B5) resolves its anchor like replace_text or
check_target, then writes paragraph breaks, styles, numbering and formatted
text inside one undo context. Reads with `formats` add list membership
(`NumberingRules` type at the paragraph's level) and runs (bold and italic
relative to the paragraph style, so a bold heading reads as plain heading
text).

`set_link` (L1) resolves its target like replace_text or replace_selection
and sets or clears the `HyperLinkURL` character attribute over it in one
undo context; reads with `formats` report each run's link.

`cursor_show`/`cursor_clear` (B10) put the agent cursor into the document
frame's status bar (`XStatusIndicator`) and change nothing in the document.
When the last daemon connection closes, the helper clears every indicator.

With CB_LIVE_OFFICE_HELPER_TESTING=1 in soffice's environment, `test_*`
methods (undo, comments, redlines, document state) serve the live tests.

This file cannot import the cb_live_office_mcp_server package: it runs on
LibreOffice's own Python. Keep `_runtime_dir` in step with
`ipc.default_runtime_dir`.
"""

import hashlib
import itertools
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
DEADLINE_MARGIN = 0.5  # seconds: answer before the daemon's own timeout fires
ENV_MAIN_THREAD_TIMEOUT = "CB_LIVE_OFFICE_HELPER_MAIN_TIMEOUT"  # live tests only (with ENV_TESTING)


def _main_thread_timeout():
    if os.environ.get(ENV_TESTING) == "1" and os.environ.get(ENV_MAIN_THREAD_TIMEOUT):
        return float(os.environ[ENV_MAIN_THREAD_TIMEOUT])
    return MAIN_THREAD_TIMEOUT
MAX_LINE = 1024 * 1024
_MAX_SOCKET_PATH = 100

# Portion types whose string is part of what the user reads in the paragraph.
_VISIBLE_PORTIONS = frozenset({"Text", "TextField"})
# Zero-width marks an edit may span without removing anything the user sees.
_TRANSPARENT_PORTIONS = frozenset({"Bookmark", "ReferenceMark", "DocumentIndexMark", "SoftPageBreak"})
# A replacement stays inside its paragraph (= tools._BREAKS in the daemon).
_BREAKS = frozenset("\n\r\v\f\x1c\x1d\x1e\x85\u2028\u2029")
_LINE_BREAKS = frozenset("\n\r\v")  # allowed inside an inserted paragraph: LINE_BREAK
PARAGRAPH_BREAK, LINE_BREAK = 0, 1  # com.sun.star.text.ControlCharacter
BOLD = 150.0  # com.sun.star.awt.FontWeight.BOLD
# com.sun.star.style.NumberingType: no label, bullet character, bitmap bullet.
NUMBER_NONE, CHAR_SPECIAL, BITMAP = 5, 6, 8
BULLET_LIST, NUMBER_LIST = "List 1", "Numbering 123"  # LibreOffice's own list styles (programmatic names)
DEFAULT_BODY_STYLE = "Standard"
# Live LO 26.2 (L1): removing a link records no revision, and rejecting a changed link's Format
# revision removes the link instead of restoring the old URL. Adding a link is tracked correctly.
LINK_CHANGE_UNTRACKED = ("LibreOffice records no revision for removing a link, and rejecting a changed link "
                         "removes it instead of restoring the old URL")
_WEIGHTS = ("CharWeight", "CharWeightAsian", "CharWeightComplex")
_POSTURES = ("CharPosture", "CharPostureAsian", "CharPostureComplex")
_SLANTED = frozenset({"ITALIC", "OBLIQUE"})
_NUMBERING_PROPS = ("NumberingStyleName", "NumberingLevel", "ListId", "ParaIsNumberingRestart",
                    "NumberingStartValue", "OutlineLevel")  # Default Paragraph Style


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


# ----------------------------------------------- paragraph targets (pure, B2)


def paragraph_hash(text):
    """= model.paragraph_hash: version tag of a paragraph's visible text."""
    return hashlib.sha1(text.encode("utf-8")).hexdigest()[:8]


def check_rows(rows, target):
    """Check a paragraph/range target against rows of (id, hash); answers per backend.target_outcome.

    = addressing.locate_paragraph / changed_in_range: an id only locates,
    the hash decides, then index + hash; a range needs every hash.
    """
    kind = target.get("type") if isinstance(target, dict) else None
    if kind == "paragraph":
        index, expect, pid = target.get("paragraph"), target.get("expect_hash"), target.get("id")
        if not isinstance(index, int) or isinstance(index, bool) or not isinstance(expect, str):
            raise RpcError(-32602, "bad paragraph target", "BAD_REQUEST")
        if pid is not None:
            for i, (rid, h) in enumerate(rows):
                if rid == pid and h == expect:
                    return {"status": "ok", "start": i, "end": i}
        if 0 <= index < len(rows) and rows[index][1] == expect:
            return {"status": "ok", "start": index, "end": index}
        return {"status": "changed", "current_hash": rows[index][1] if 0 <= index < len(rows) else None}
    if kind == "paragraph_range":
        start, end, hashes = target.get("start"), target.get("end"), target.get("expect_hashes")
        if not isinstance(start, int) or not isinstance(end, int) or end < start or not isinstance(hashes, dict):
            raise RpcError(-32602, "bad paragraph_range target", "BAD_REQUEST")
        changed = [i for i in range(start, end + 1) if i >= len(rows) or rows[i][1] != hashes.get(str(i))]
        if changed:
            return {"status": "changed", "changed": changed}
        return {"status": "ok", "start": start, "end": end}
    raise RpcError(-32602, f"not a checked paragraph target: {kind!r}", "BAD_REQUEST")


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


_LINK_SCHEMES = ("http:", "https:", "mailto:")


def link_url(value):
    """A link URL from the daemon (already checked there, model.check_url): None or an allowed URL."""
    if value is None:
        return None
    if (not isinstance(value, str) or not value or any(c.isspace() for c in value)
            or not (value.startswith("#") or value.lower().startswith(_LINK_SCHEMES))):
        raise RpcError(-32602, "bad link URL", "BAD_REQUEST")
    return value


def plan_link(links, start, end, url, expect_url):
    """= model.plan_link: the links inside characters start..end, or a refusal answer."""
    inside = []
    for k in range(start, end):
        if links[k] and (k == start or links[k - 1] != links[k]):
            inside.append(links[k])
    crosses = bool((start > 0 and links[start] and links[start - 1] == links[start])
                   or (end < len(links) and links[end - 1] and links[end] == links[end - 1]))
    if expect_url is not None and (crosses or any(links[k] != expect_url for k in range(start, end))):
        return {"status": "changed", "current": inside}
    if crosses:
        return {"status": "partial"}
    if url is None and not inside:
        return {"status": "no_link"}
    return inside


def segment_links(segments):
    """The link URL (or None) of each visible character, from `portion_segments`."""
    out = []
    for kind, a, b, portion in segments:
        if b > a:
            out.extend([_link_of(portion) if kind == "text" else None] * (b - a))
    return out


def _link_of(portion_or_cursor):
    """Its `HyperLinkURL`, or None (no link, or no character properties)."""
    try:
        return portion_or_cursor.HyperLinkURL or None
    except Exception:  # noqa: BLE001
        return None


def _range_links(cursor):
    """The links (None = unlinked text) of the text portions in a cursor's range."""
    out = set()
    enum = cursor.createEnumeration()
    while enum.hasMoreElements():
        p = enum.nextElement()
        if not p.supportsService("com.sun.star.text.Paragraph"):
            continue
        portions = p.createEnumeration()
        while portions.hasMoreElements():
            portion = portions.nextElement()
            if portion.TextPortionType == "Text" and portion.getString():
                out.add(_link_of(portion))
    return out


def _make_link(cursor, link):
    """Make the text in `cursor` link to `link` (None: no link), writing only if it differs.

    Reset first: overwriting a link's HyperLinkURL directly undoes to no link
    at all (live LO 26.2). A reset records no revision; setting a link records
    a Format revision when tracking is on.
    """
    if _range_links(cursor) == {link}:
        return
    cursor.setPropertyToDefault("HyperLinkURL")
    if link:
        cursor.setPropertyValue("HyperLinkURL", link)


def check_blocks(blocks):
    """Validate insert_paragraphs blocks ({text, level, list, runs}); BAD_REQUEST if malformed."""
    if not isinstance(blocks, list) or not blocks:
        raise RpcError(-32602, "'blocks' must be a non-empty list", "BAD_REQUEST")
    out = []
    for b in blocks:
        if not isinstance(b, dict) or not isinstance(b.get("text"), str):
            raise RpcError(-32602, "bad block", "BAD_REQUEST")
        level = b.get("level") or 0
        if not isinstance(level, int) or isinstance(level, bool) or not 0 <= level <= 6:
            raise RpcError(-32602, "block level must be 0..6", "BAD_REQUEST")
        lst = b.get("list")
        if lst is not None:
            if (not isinstance(lst, dict) or lst.get("kind") not in ("bullet", "number")
                    or not isinstance(lst.get("level"), int) or not 1 <= lst["level"] <= 9):
                raise RpcError(-32602, "bad block list", "BAD_REQUEST")
            lst = (lst["kind"], lst["level"])
        runs = []
        for r in b.get("runs") or []:
            if not isinstance(r, dict) or not isinstance(r.get("text"), str):
                raise RpcError(-32602, "bad run", "BAD_REQUEST")
            runs.append((r["text"], bool(r.get("bold")), bool(r.get("italic")), link_url(r.get("link"))))
        if "".join(r[0] for r in runs) != b["text"]:
            raise RpcError(-32602, "runs do not add up to the block text", "BAD_REQUEST")
        if any(c in _BREAKS and c not in _LINE_BREAKS for c in b["text"]):
            raise RpcError(-32602, "a block holds a paragraph break", "BAD_REQUEST")
        out.append({"text": b["text"], "level": level, "list": None if level else lst, "runs": runs})
    return out


def list_restarts(blocks):
    """Per block: True where its numbering must restart (LibreOffice list styles count document-wide).

    A list item restarts unless the nearest earlier item of the same run of
    list blocks at its level or shallower is at its level and of its kind.
    """
    out = []
    for k, b in enumerate(blocks):
        restart = False
        if b["list"] is not None:
            kind, level = b["list"]
            restart = True
            for prev in reversed(blocks[:k]):
                if prev["list"] is None:
                    break
                pk, pl = prev["list"]
                if pl <= level:
                    restart = not (pl == level and pk == kind)
                    break
        out.append(restart)
    return out


def portion_segments(paragraph, depth=0):
    """(kind, visible_start, visible_end, portion) per text portion, in order.

    `depth`: tracked deletions the paragraph starts inside (Uno.depth).

    kind is "text" (visible, editable), "hidden" (inside a tracked deletion),
    "mark" (zero width, safe to span) or "opaque" (fields, footnotes, frames,
    comment anchors, tracked-deletion boundaries: an edit must not span it).
    Live LO 26.2: a tracked deletion across a comment's end anchor deletes
    the comment, so comment anchors are opaque even when tracking is on.
    """
    out, pos, deleting = [], 0, depth
    enum = paragraph.createEnumeration()
    while enum.hasMoreElements():
        portion = enum.nextElement()
        kind = portion.TextPortionType
        if kind == "Redline":
            if portion.RedlineType == "Delete":
                deleting = _deletion_step(deleting, portion)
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


def locate(segments, start, end, allow=()):
    """Map visible [start, end) to (start portion, offset, end portion, offset), offsets in characters.

    Returns a reason string instead when the range starts or ends outside
    plain text, or spans anything the user would lose or not see. `allow`:
    zero-width portion types the range may span anyway (a new comment may
    overlap another comment's anchor, B7).
    """
    first = last = None
    for kind, a, b, portion in segments:
        if kind == "opaque" and a == b and portion.TextPortionType in allow:
            kind = "mark"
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
        # doc key -> {SwXParagraph: "lp<n>"}; holding the object keeps it the same per text node.
        self._para_ids = {}
        self._id_seq = itertools.count(1)
        self._depths = {}  # paragraph -> tracked deletions it starts inside (body_paragraphs)
        self._comment_ids = {}  # doc key -> {Annotation field without a Name: "lc<n>"}
        self._status = {}  # doc key -> XStatusIndicator of its frame (agent cursor, B10)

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

    def body_paragraphs(self, doc):
        """`paragraphs` as a list; also notes which of them start inside a tracked deletion (`depth`)."""
        paras = list(self.paragraphs(doc))
        self._depths = _deletion_depths(doc, paras)
        return paras

    def depth(self, paragraph):
        """Tracked deletions `paragraph` starts inside, as of the last `body_paragraphs`."""
        return self._depths.get(paragraph, 0)

    def text_of(self, paragraph):
        """visible_text of a paragraph from the last `body_paragraphs`."""
        return self.visible_text(paragraph, self.depth(paragraph))

    def paragraph_ids(self, doc, paras):
        """The helper's id per paragraph in `paras` (all body paragraphs, in order).

        Keeps references only to the paragraphs just walked, so deleted ones
        are released and a paragraph that comes back gets a new id.
        """
        key = self.key(doc)
        old = self._para_ids.get(key, {})
        new = {}
        for p in paras:
            pid = old.get(p)
            if pid is None:
                pid = f"lp{next(self._id_seq)}"
            new[p] = pid
        self._para_ids[key] = new
        return [new[p] for p in paras]

    def forget(self, doc):
        self._para_ids.pop(self.key(doc), None)
        self._comment_ids.pop(self.key(doc), None)
        self.clear_status(self.key(doc))

    # Agent cursor (B10, spec §5.2): the frame's status bar only. S3: selection,
    # view cursor, content, formatting, modified flag and undo stay unchanged.

    def show_status(self, doc, text):
        key = self.key(doc)
        si = self._status.get(key)
        if si is None:
            try:
                si = doc.getCurrentController().getFrame().createStatusIndicator()
            except Exception:  # noqa: BLE001  (no view or frame)
                si = None
            if si is None:
                raise RpcError(-32020, "the document's frame has no status bar", "UNSUPPORTED")
            si.start(text, 0)
            self._status[key] = si
        else:
            si.setText(text)
        return {"shown": True}

    def clear_status(self, key=None):
        """End the indicator of document `key`, or of every document (None)."""
        keys = list(self._status) if key is None else [key]
        cleared = False
        for k in keys:
            si = self._status.pop(k, None)
            if si is not None:
                cleared = True
                try:
                    si.end()
                except Exception:  # noqa: BLE001  (frame already gone)
                    pass
        return cleared

    def comments(self, doc):
        """Every comment (Annotation field) of `doc` with its id, in the fields' enumeration order.

        The id is the comment's `Name`. A comment without one (live LO 26.2:
        point comments made through UNO) gets a helper-held `lc<n>`, kept
        per field object like paragraph ids; nothing is written to it.
        """
        key = self.key(doc)
        old = self._comment_ids.get(key, {})
        new, out = {}, []
        enum = doc.getTextFields().createEnumeration()
        while enum.hasMoreElements():
            f = enum.nextElement()
            if not f.supportsService("com.sun.star.text.textfield.Annotation"):
                continue
            cid = f.Name or old.get(f) or f"lc{next(self._id_seq)}"
            if not f.Name:
                new[f] = cid
            out.append((cid, f))
        self._comment_ids[key] = new
        return out

    @staticmethod
    def iso_date(dt):
        try:
            if not dt.Year:
                return None
            return (f"{dt.Year:04d}-{dt.Month:02d}-{dt.Day:02d}T"
                    f"{dt.Hours:02d}:{dt.Minutes:02d}:{dt.Seconds:02d}")
        except Exception:  # noqa: BLE001  (no date)
            return None

    def describe_comment(self, cid, field, paragraph=None):
        """A comment per backend.comment_from_wire, without replies. Read-only."""
        try:
            anchor = field.getAnchor().getString()
        except Exception:  # noqa: BLE001  (an anchor LO cannot report)
            anchor = ""
        return {"id": cid, "author": field.Author or "", "text": field.Content or "", "anchor_text": anchor,
                "resolved": bool(getattr(field, "Resolved", False)), "paragraph": paragraph,
                "date": self.iso_date(field.DateTimeValue), "replies": []}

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

    def insert_comment(self, doc, cursor, content, absorb, parent_name=None):
        """An agent comment, with the profile user and time as its author and date (D37).

        A range comment needs a start->end cursor (S2: search results and
        leftward selections raise "no SwTextAttr inserted?"). `parent_name`
        makes it a reply to that comment (`ParentName`, S2; B8).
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
        if parent_name is not None:
            ann.ParentName = parent_name
        text.insertTextContent(cursor, ann, absorb)
        if not ann.Name:
            # Live LO 26.2: only range comments get a name. A point comment (a deletion's marker)
            # is named here, so the agent gets an id for it; nothing else is written.
            ann.Name = f"__Annotation__cblo{next(self._id_seq)}"
        return ann

    @staticmethod
    def outline_level(paragraph):
        """1-10 from `OutlineLevel` (0 = body text); the daemon treats > 9 as body text."""
        try:
            return int(paragraph.OutlineLevel or 0)
        except Exception:  # noqa: BLE001  (property missing on an odd paragraph)
            return 0

    def describe_paragraph(self, index, paragraph, pid=None, formats=None):
        """`formats`: a `style_base` to add list membership and runs (B5), else None."""
        out = {"index": index, "style": paragraph.ParaStyleName or "", "level": self.outline_level(paragraph),
               "text": self.text_of(paragraph), "id": pid}
        if formats:
            info = None if out["level"] else self.list_info(paragraph)
            if info is not None:
                out["list"] = info
            runs = self.runs(paragraph, formats, self.depth(paragraph))
            if any(r["bold"] or r["italic"] or r.get("link") for r in runs):
                out["runs"] = runs
        return out

    @staticmethod
    def list_info(paragraph):
        """{kind, level} of a counted list item, else None. Bullet = a character or bitmap label."""
        try:
            if not paragraph.NumberingIsNumber:  # void (None) outside lists
                return None
            level = int(paragraph.NumberingLevel)
            rules = paragraph.NumberingRules
            if rules is None:
                return None
            props = {pv.Name: pv.Value for pv in rules.getByIndex(level)}
            kind = int(props.get("NumberingType", NUMBER_NONE))
        except Exception:  # noqa: BLE001  (no numbering properties on this paragraph)
            return None
        if kind == NUMBER_NONE:
            return None
        return {"kind": "bullet" if kind in (CHAR_SPECIAL, BITMAP) else "number", "level": max(1, min(9, level + 1))}

    @staticmethod
    def style_base(doc):
        """Paragraph style name -> (bold, italic) of the style itself, cached for one call."""
        cache = {}

        def base(name):
            if name not in cache:
                try:
                    st = doc.getStyleFamilies().getByName("ParagraphStyles").getByName(name)
                    cache[name] = (float(st.CharWeight) >= BOLD, st.CharPosture.value in _SLANTED)
                except Exception:  # noqa: BLE001  (no such style, or no styles at all)
                    cache[name] = (False, False)
            return cache[name]

        return base

    @staticmethod
    def runs(paragraph, base=None, depth=0):
        """The visible text as runs, bold/italic *relative to the paragraph style* (`base`).

        Bold text in a bold heading style is plain heading text; a character
        style such as Strong Emphasis counts, since it shows as bold. A run in a
        hyperlink has its `HyperLinkURL` as `link` (L1).
        """
        style_bold, style_italic = base(paragraph.ParaStyleName or "") if base else (False, False)
        out, deleting = [], depth
        enum = paragraph.createEnumeration()
        while enum.hasMoreElements():
            portion = enum.nextElement()
            kind = portion.TextPortionType
            if kind == "Redline":
                if portion.RedlineType == "Delete":
                    deleting = _deletion_step(deleting, portion)
                continue
            if kind not in _VISIBLE_PORTIONS or deleting > 0:
                continue
            bold = italic = False
            link = None
            if kind == "Text":
                try:
                    bold = not style_bold and float(portion.CharWeight) >= BOLD
                    italic = not style_italic and portion.CharPosture.value in _SLANTED
                except Exception:  # noqa: BLE001  (a portion without character properties)
                    bold = italic = False
                link = _link_of(portion)
            text = portion.getString()
            if text:
                run = {"text": text, "bold": bold, "italic": italic}
                if link:
                    run["link"] = link
                out.append(run)
        return out

    def range_visible_text(self, cursor):
        """Visible text of a cursor's range: its paragraph enumeration is clipped to the range."""
        parts = []
        enum = cursor.createEnumeration()
        while enum.hasMoreElements():
            p = enum.nextElement()
            if p.supportsService("com.sun.star.text.Paragraph"):
                parts.append(self.visible_text(p))
        return "\n".join(parts)

    @staticmethod
    def visible_text(paragraph, depth=0):
        """The paragraph as the user sees it: tracked deletions omitted (D35, S2).

        `depth`: tracked deletions the paragraph starts inside (Uno.depth).
        """
        out, deleting = [], depth
        enum = paragraph.createEnumeration()
        while enum.hasMoreElements():
            portion = enum.nextElement()
            kind = portion.TextPortionType
            if kind == "Redline":
                if portion.RedlineType == "Delete":
                    deleting = _deletion_step(deleting, portion)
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
            "get_selection": self.get_selection,
            "check_target": self.check_target,
            "replace_text": self.replace_text,
            "replace_selection": self.replace_selection,
            "insert_paragraphs": self.insert_paragraphs,
            "delete_paragraphs": self.delete_paragraphs,
            "set_style": self.set_style,
            "set_link": self.set_link,
            "list_comments": self.list_comments,
            "add_comment": self.add_comment,
            "resolve_comment": self.resolve_comment,
            "cursor_show": self.cursor_show,
            "cursor_clear": self.cursor_clear,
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
        # Walk to the end for the count and the ids; only the slice pays for visible_text.
        paras = self.office.body_paragraphs(doc)
        ids = self.office.paragraph_ids(doc, paras)
        stop = len(paras) if end is None else min(end, len(paras))
        formats = self.office.style_base(doc) if params.get("formats") is True else None
        out = [self.office.describe_paragraph(i, paras[i], ids[i], formats) for i in range(start, stop)]
        return {"count": len(paras), "paragraphs": out}

    def get_track_changes(self, params):
        doc = self.office.find(_str(params, "doc"))
        return {"track_changes": bool(doc.RecordChanges)}

    def get_selection(self, params):
        """The first range of the user's text selection; answers per navigation.selection_outcome.

        Read-only: positions are compared and cursors created, the view's
        selection is never changed.
        """
        doc = self.office.find(_str(params, "doc"))
        try:
            sel = doc.getCurrentController().getSelection()
        except Exception:  # noqa: BLE001  (no view)
            return {"status": "outside", "reason": "the document has no view"}
        if sel is None or not sel.supportsService("com.sun.star.text.TextRanges") or sel.getCount() < 1:
            return {"status": "outside", "reason": "no text is selected (a shape, frame or image may be)"}
        rng = sel.getByIndex(0)
        body = doc.getText()
        a, b = rng.getStart(), rng.getEnd()
        paras = self.office.body_paragraphs(doc)
        ids = self.office.paragraph_ids(doc, paras)
        try:
            if body.compareRegionStarts(a, b) < 0:  # a backward selection
                a, b = b, a
            first = _last_starting_at_or_before(body, paras, a)
            last = _last_starting_at_or_before(body, paras, b)
        except Exception:  # noqa: BLE001  (IllegalArgumentException: not in the body text)
            return {"status": "outside", "reason": "the selection is in a table, frame, header, footer or comment"}
        if first is None or last is None:
            return {"status": "outside", "reason": "the selection is not in a body paragraph"}
        before = body.createTextCursorByRange(paras[first].getStart())
        before.gotoRange(a, True)
        after = body.createTextCursorByRange(b)
        after.gotoRange(paras[last].getEnd(), True)
        return {
            "status": "ok",
            "start_paragraph": first,
            "end_paragraph": last,
            "before": self.office.range_visible_text(before),
            "after": self.office.range_visible_text(after),
            "paragraphs": [self.office.describe_paragraph(i, paras[i], ids[i]) for i in range(first, last + 1)],
        }

    def check_target(self, params):
        """B2: the paragraphs a checked target names now; answers per backend.target_outcome.

        Edits (B5, B6) run `target_rows` + `check_rows` inside their undo context.
        """
        doc = self.office.find(_str(params, "doc"))
        return check_rows(self.target_rows(doc), params.get("target"))

    def target_rows(self, doc, paras=None):
        """(id, visible-text hash) per body paragraph."""
        paras = self.office.body_paragraphs(doc) if paras is None else paras
        ids = self.office.paragraph_ids(doc, paras)
        return [(pid, paragraph_hash(self.office.text_of(p))) for pid, p in zip(ids, paras)]


    def replace_text(self, params):
        """Text-anchored replace as one undo step; answers per backend.replace_outcome."""
        doc = self.office.find(_str(params, "doc"))
        needle = _str(params, "text")
        new, marker, label = _edit_params(params)
        occurrence = _opt_int(params, "occurrence", 1)
        within = _opt_int(params, "within_paragraph", 0)
        if params.get("track", True) is not False and not doc.RecordChanges:
            return {"status": "tracking_off"}

        paras = self.office.body_paragraphs(doc)
        ids = self.office.paragraph_ids(doc, paras)
        texts = [self.office.text_of(p) for p in paras]
        matches = find_text(texts, needle, within)
        chosen = select_match(matches, occurrence)
        if chosen is None:
            return {"status": "no_match", "matches": [list(m) for m in matches]}
        index, start, end = chosen
        para = paras[index]
        located = locate(portion_segments(para, self.office.depth(para)), start, end)
        if isinstance(located, str):
            return {"status": "unmappable", "reason": located}
        old = _cursor(para, located)
        if old.getString() != needle:
            return {"status": "unmappable", "reason": "LibreOffice's text differs from the shown text here"}

        return self._write_replacement(doc, para, index, ids[index], old, needle, new, marker,
                                       f"{label}: replace text" if label else "Replace text")

    def _write_replacement(self, doc, para, index, pid, old, old_text, new, marker, undo_title):
        """Replace cursor `old` with `new` (+ marker comment) as one undo step; the "ok" answer."""
        text = para.getText()
        # The new text gets the link of the first replaced character (L1), as in the fake
        # and Word: LibreOffice grows a link only over text inserted strictly inside it.
        probe = text.createTextCursorByRange(old.getStart())
        probe.goRight(1, True)
        link = _link_of(probe)
        undo = doc.getUndoManager()
        undo.enterUndoContext(undo_title)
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
                _make_link(cur, link)
            if marker is not None:
                ann = self.office.insert_comment(doc, cur, marker, absorb=bool(new))
        finally:
            undo.leaveUndoContext()
        return {
            "status": "ok",
            "paragraph": index,
            "old_text": old_text,
            "text": self.office.text_of(para),
            "style": para.ParaStyleName or "",
            "level": self.office.outline_level(para),
            "id": pid,
            "tracked": bool(doc.RecordChanges),
            "marker_id": (ann.Name or None) if ann is not None else None,
        }

    def replace_selection(self, params):
        """B3: replace the selection as it is now, as one undo step; answers per backend.replace_selection_outcome.

        The selection is read here, on the main thread, right before the
        write, so a queued call replaces what is selected when it runs. The
        view's selection is not set: LibreOffice moves it with the text.
        """
        doc = self.office.find(_str(params, "doc"))
        new, marker, label = _edit_params(params)
        if params.get("track", True) is not False and not doc.RecordChanges:
            return {"status": "tracking_off"}
        found = self._selected(doc)
        if isinstance(found, dict):
            return found
        paras, first, start, old_text, located = found
        para = paras[first]
        old = _cursor(para, located)
        if old.getString() != old_text:
            return {"status": "unmappable", "reason": "LibreOffice's text differs from the shown text here"}
        ids = self.office.paragraph_ids(doc, paras)
        return self._write_replacement(doc, para, first, ids[first], old, old_text, new, marker,
                                       f"{label}: replace selection" if label else "Replace selection")

    def _selected(self, doc):
        """The selection as (paras, paragraph, visible start, visible text, located), or a refusal answer.

        Within one paragraph; a selection that ends at the start of the next
        paragraph ends at the end of its own (B3).
        """
        try:
            sel = doc.getCurrentController().getSelection()
        except Exception:  # noqa: BLE001  (no view)
            return {"status": "outside", "reason": "the document has no view"}
        if sel is None or not sel.supportsService("com.sun.star.text.TextRanges") or sel.getCount() < 1:
            return {"status": "outside", "reason": "no text is selected (a shape, frame or image may be)"}
        if sel.getCount() > 1:
            return {"status": "multi"}
        rng = sel.getByIndex(0)
        body = doc.getText()
        a, b = rng.getStart(), rng.getEnd()
        paras = self.office.body_paragraphs(doc)
        try:
            if body.compareRegionStarts(a, b) < 0:  # a backward selection
                a, b = b, a
            first = _last_starting_at_or_before(body, paras, a)
            last = _last_starting_at_or_before(body, paras, b)
            if first is not None and last == first + 1 and body.compareRegionStarts(b, paras[last].getStart()) == 0:
                last, b = first, paras[first].getEnd()  # ends at the start of the next paragraph
        except Exception:  # noqa: BLE001  (IllegalArgumentException: not in the body text)
            return {"status": "outside", "reason": "the selection is in a table, frame, header, footer or comment"}
        if first is None or last is None:
            return {"status": "outside", "reason": "the selection is not in a body paragraph"}
        if first != last:
            return {"status": "multi"}
        para = paras[first]
        before = body.createTextCursorByRange(para.getStart())
        before.gotoRange(a, True)
        chosen = body.createTextCursorByRange(a)
        chosen.gotoRange(b, True)
        start = len(self.office.range_visible_text(before))
        old_text = self.office.range_visible_text(chosen)
        if not old_text:
            return {"status": "empty"}
        located = locate(portion_segments(para, self.office.depth(para)), start, start + len(old_text))
        if isinstance(located, str):
            return {"status": "unmappable", "reason": located.replace("the text", "the selection")}
        return paras, first, start, old_text, located

    def set_link(self, params):
        """L1: make the target one link, or remove the links in it, as one undo step.

        Answers per backend.set_link_outcome. The target resolves here, on the
        main thread, like replace_text (text) or replace_selection (selection);
        `plan_link` checks the links around it before anything is written. Only
        adding a link to text without one can be tracked (LINK_CHANGE_UNTRACKED).
        """
        doc = self.office.find(_str(params, "doc"))
        url = link_url(params.get("url"))
        expect = params.get("expect_url")
        if expect is not None and (not isinstance(expect, str) or not expect):
            raise RpcError(-32602, "'expect_url' must be a non-empty string or null", "BAD_REQUEST")
        marker = params.get("marker")
        if marker is not None and (not isinstance(marker, str) or not marker):
            raise RpcError(-32602, "'marker' must be a non-empty string or null", "BAD_REQUEST")
        label = params.get("label") if isinstance(params.get("label"), str) else None
        target = params.get("target")
        if not isinstance(target, dict) or target.get("type") not in ("text", "selection"):
            raise RpcError(-32602, "'target' must be a text or selection target", "BAD_REQUEST")
        track = params.get("track", True) is not False
        if track and not doc.RecordChanges:
            return {"status": "tracking_off"}

        if target["type"] == "text":
            needle = _str(target, "text")
            paras = self.office.body_paragraphs(doc)
            texts = [self.office.text_of(p) for p in paras]
            matches = find_text(texts, needle, _opt_int(target, "within_paragraph", 0))
            chosen = select_match(matches, _opt_int(target, "occurrence", 1))
            if chosen is None:
                return {"status": "no_match", "matches": [list(m) for m in matches]}
            index, start, end = chosen
            old_text = needle
        else:
            found = self._selected(doc)
            if isinstance(found, dict):
                return found
            paras, index, start, old_text, _ = found
            end = start + len(old_text)
        para = paras[index]
        segments = portion_segments(para, self.office.depth(para))
        located = locate(segments, start, end)
        if isinstance(located, str):
            return {"status": "unmappable", "reason": located}
        links = segment_links(segments)
        if len(links) != len(self.office.text_of(para)):
            return {"status": "unmappable", "reason": "LibreOffice's text differs from the shown text here"}
        plan = plan_link(links, start, end, url, expect)
        if isinstance(plan, dict):
            return plan
        replaces = url is None or bool(plan)  # removes or replaces existing links: not trackable here
        if track and replaces:
            return {"status": "untracked", "reason": LINK_CHANGE_UNTRACKED}
        span = _cursor(para, located)
        if span.getString() != old_text:
            return {"status": "unmappable", "reason": "LibreOffice's text differs from the shown text here"}
        ids = self.office.paragraph_ids(doc, paras)
        undo = doc.getUndoManager()
        undo.enterUndoContext(f"{label}: set link" if label else "Set link")
        try:
            _make_link(span, url)
            ann = None
            if marker is not None:
                ann = self.office.insert_comment(doc, _cursor(para, located), marker, absorb=True)
        finally:
            undo.leaveUndoContext()
        paras = self.office.body_paragraphs(doc)
        para = paras[index]
        return {
            "status": "ok",
            "paragraph": index,
            "old_text": old_text,
            "text": self.office.text_of(para),
            "style": para.ParaStyleName or "",
            "level": self.office.outline_level(para),
            "id": ids[index],
            "runs": self.office.runs(para, self.office.style_base(doc), self.office.depth(para)),
            "tracked": bool(doc.RecordChanges) and not replaces,
            "old_links": plan,
            "marker_id": (ann.Name or None) if ann is not None else None,
        }

    def insert_paragraphs(self, params):
        """B5: insert blocks before/after an anchor paragraph as one undo step; answers per backend.insert_outcome."""
        doc = self.office.find(_str(params, "doc"))
        where = params.get("where")
        if where not in ("before", "after"):
            raise RpcError(-32602, "'where' must be 'before' or 'after'", "BAD_REQUEST")
        blocks = check_blocks(params.get("blocks"))
        marker = params.get("marker")
        if marker is not None and (not isinstance(marker, str) or not marker):
            raise RpcError(-32602, "'marker' must be a non-empty string or null", "BAD_REQUEST")
        label = params.get("label") if isinstance(params.get("label"), str) else None
        anchor = params.get("anchor")
        if not isinstance(anchor, dict) or anchor.get("type") not in ("text", "paragraph"):
            raise RpcError(-32602, "'anchor' must be a text or paragraph target", "BAD_REQUEST")
        if params.get("track", True) is not False and not doc.RecordChanges:
            return {"status": "tracking_off"}

        paras = self.office.body_paragraphs(doc)
        if anchor["type"] == "text":
            needle = _str(anchor, "text")
            texts = [self.office.text_of(p) for p in paras]
            matches = find_text(texts, needle, _opt_int(anchor, "within_paragraph", 0))
            chosen = select_match(matches, _opt_int(anchor, "occurrence", 1))
            if chosen is None:
                return {"status": "no_match", "matches": [list(m) for m in matches]}
            index = chosen[0]
        else:
            checked = check_rows(self.target_rows(doc, paras), anchor)
            if checked["status"] != "ok":
                return checked
            index = checked["start"]
        a = paras[index]
        level = self.office.outline_level(a)
        body_style = (a.ParaStyleName or DEFAULT_BODY_STYLE) if not level and self.office.list_info(a) is None \
            else DEFAULT_BODY_STYLE
        at = index if where == "before" else index + 1
        ann = self._write_paragraphs(doc, a, at, where, blocks, body_style, marker,
                                     f"{label}: insert paragraphs" if label else "Insert paragraphs")
        paras = self.office.body_paragraphs(doc)
        ids = self.office.paragraph_ids(doc, paras)
        return {
            "status": "ok",
            "paragraphs": [self.office.describe_paragraph(i, paras[i], ids[i], self.office.style_base(doc))
                           for i in range(at, min(at + len(blocks), len(paras)))],
            "tracked": bool(doc.RecordChanges),
            "marker_id": (ann.Name or None) if ann is not None else None,
        }

    def _write_paragraphs(self, doc, anchor, at, where, blocks, body_style, marker, undo_title):
        """Write `blocks` as new paragraphs at body index `at`, next to `anchor`, in one undo context.

        A new paragraph starts as a copy of its neighbour (style, numbering,
        character attributes), so every property is set explicitly: the
        style, the numbering (reset to the style's for non-list blocks), and
        per run bold/italic or their reset to the style's. Returns the marker
        annotation, which spans all new paragraphs.
        """
        text = doc.getText()
        restarts = list_restarts(blocks)
        undo = doc.getUndoManager()
        undo.enterUndoContext(undo_title)
        try:
            if where == "after":
                cur = text.createTextCursorByRange(anchor.getEnd())
                text.insertControlCharacter(cur, PARAGRAPH_BREAK, False)
            else:
                cur = text.createTextCursorByRange(anchor.getStart())
                text.insertControlCharacter(cur, PARAGRAPH_BREAK, False)
                cur.goLeft(1, False)  # into the new empty paragraph before the anchor
            inherited = _direct_numbering(anchor)
            family = doc.getStyleFamilies().getByName("ParagraphStyles")
            bases = {}
            for k, b in enumerate(blocks):
                if k:
                    text.insertControlCharacter(cur, PARAGRAPH_BREAK, False)
                inherited = self._format_paragraph(doc, cur, b, body_style, restarts[k], inherited)
                style = cur.getPropertyValue("ParaStyleName")
                if style not in bases:
                    own = family.getByName(style)
                    bases[style] = {prop: own.getPropertyValue(prop) for prop in _WEIGHTS + _POSTURES}
                for run_text, bold, italic, _ in b["runs"]:
                    self._insert_run(text, cur, run_text, bold, italic, bases[style])
                self._link_runs(text, cur, b["runs"])
            ann = None
            if marker is not None:
                paras = self.office.body_paragraphs(doc)
                first, last = paras[at], paras[at + len(blocks) - 1]
                span = text.createTextCursorByRange(first.getStart())
                span.gotoRange(last.getEnd(), True)
                ann = self.office.insert_comment(doc, span, marker, absorb=any(b["text"] for b in blocks))
        finally:
            undo.leaveUndoContext()
        return ann

    @staticmethod
    def _format_paragraph(doc, cur, block, body_style, restart, inherited):
        """Style and numbering of the paragraph at `cur`; returns whether it now has direct numbering.

        `inherited`: the paragraph it was split from had direct numbering,
        which the new one copies. Live LO 26.2: setPropertyToDefault cannot
        remove it, and applying a list leaves outline level 0, which would
        turn a heading into body text. So a non-list block then gets its
        style's own numbering and its heading level as direct values.
        """
        style = f"Heading {block['level']}" if block["level"] else body_style
        cur.setPropertyValue("ParaStyleName", style)
        if block["list"] is not None:
            kind, level = block["list"]
            cur.setPropertyValue("NumberingStyleName", BULLET_LIST if kind == "bullet" else NUMBER_LIST)
            cur.setPropertyValue("NumberingLevel", level - 1)
            cur.setPropertyValue("ParaIsNumberingRestart", bool(restart))
            return True
        if not inherited:
            return False
        own = doc.getStyleFamilies().getByName("ParagraphStyles").getByName(style)
        cur.setPropertyValue("NumberingStyleName", own.NumberingStyleName or "")
        cur.setPropertyValue("OutlineLevel", block["level"])
        return True

    @staticmethod
    def _insert_run(text, cur, run_text, bold, italic, base):
        """Insert one run at `cur` (which ends after it).

        The character attributes are set on the collapsed cursor first, so the
        text is inserted with them: setting them afterwards records a Format
        revision over the insertion (live LO 26.2). Plain text gets the
        paragraph style's own values (`base`), so a bold heading style stays
        bold. \\n, \\r and \\v become line breaks inside the paragraph.
        """
        pieces = run_text.replace("\r", "\n").replace("\v", "\n").split("\n")
        for k, piece in enumerate(pieces):
            if k:
                text.insertControlCharacter(cur, LINE_BREAK, False)
            if not piece:
                continue
            for prop in _WEIGHTS:
                cur.setPropertyValue(prop, BOLD if bold else base[prop])
            for prop in _POSTURES:
                cur.setPropertyValue(prop, uno.Enum("com.sun.star.awt.FontSlant", "ITALIC") if italic else base[prop])
            text.insertString(cur, piece, False)

    @staticmethod
    def _link_runs(text, cur, runs):
        """Make the links of a block just written in `cur`'s paragraph (L1).

        A link cannot be set on the collapsed cursor before inserting, as bold
        can, so each stretch of runs with one link is linked afterwards, in one
        write. Live LO 26.2, tracking on: linking two adjacent runs separately
        turned the first one's insertion into a Format revision, which a reject
        then left in the document. Each break character is one character.
        """
        pos, spans = 0, []
        for run_text, _, _, link in runs:
            if link and spans and spans[-1][2] == link and spans[-1][1] == pos:
                spans[-1][1] = pos + len(run_text)
            elif link:
                spans.append([pos, pos + len(run_text), link])
            pos += len(run_text)
        for start, end, link in spans:
            span = text.createTextCursorByRange(cur.getStart())
            span.gotoStartOfParagraph(False)
            span.goRight(start, False)
            span.goRight(end - start, True)
            _make_link(span, link)

    def _paragraph_edit(self, params):
        """B6: (doc, paras, first, last, marker, label) of a checked paragraph edit, or a refusal answer.

        Tracking and target are checked here, on the main thread, right
        before the write, so a queued edit sees the document as it is then.
        """
        doc = self.office.find(_str(params, "doc"))
        marker = params.get("marker")
        if marker is not None and (not isinstance(marker, str) or not marker):
            raise RpcError(-32602, "'marker' must be a non-empty string or null", "BAD_REQUEST")
        label = params.get("label") if isinstance(params.get("label"), str) else None
        target = params.get("target")
        if not isinstance(target, dict) or target.get("type") not in ("paragraph", "paragraph_range"):
            raise RpcError(-32602, "'target' must be a paragraph or paragraph_range target", "BAD_REQUEST")
        if params.get("track", True) is not False and not doc.RecordChanges:
            return {"status": "tracking_off"}
        paras = self.office.body_paragraphs(doc)
        checked = check_rows(self.target_rows(doc, paras), target)
        if checked["status"] != "ok":
            return checked
        return doc, paras, checked["start"], checked["end"], marker, label

    def delete_paragraphs(self, params):
        """B6: delete checked paragraphs as one undo step; answers per backend.delete_outcome."""
        edit = self._paragraph_edit(params)
        if isinstance(edit, dict):
            return edit
        doc, paras, first, last, marker, label = edit
        old = [self.office.text_of(paras[i]) for i in range(first, last + 1)]
        ann = self._delete(doc, paras, first, last, marker,
                           f"{label}: delete paragraphs" if label else "Delete paragraphs")
        return {
            "status": "ok",
            "old_text": old,
            "tracked": bool(doc.RecordChanges),
            "marker_id": (ann.Name or None) if ann is not None else None,
        }

    def _delete(self, doc, paras, first, last, marker, undo_title):
        """Delete paragraphs first..last (+ a point marker where they were) in one undo context.

        The paragraph breaks go too. Live LO 26.2, tracking on: deleting from
        a paragraph's start through the next paragraph's start gave that next
        paragraph the deleted one's style. So when there is a paragraph
        before, the range runs from its end to the end of `last`: the break
        that goes is that paragraph's, which keeps its attributes, and the
        paragraph after is untouched (the struck-through paragraphs show the
        previous paragraph's style until the user reviews them; rejecting
        restores them). From the first paragraph the range runs to the next
        paragraph's start, which keeps its style. As in Word, deleting through
        the body's last paragraph removes it; only deleting every paragraph
        leaves one empty paragraph. The marker is a
        point comment at the end of the deletion, as for an emptying replace
        (A10).
        """
        text = doc.getText()
        undo = doc.getUndoManager()
        undo.enterUndoContext(undo_title)
        try:
            if first > 0:
                cur = text.createTextCursorByRange(paras[first - 1].getEnd())
                stop = paras[last].getEnd()
            else:
                cur = text.createTextCursorByRange(paras[first].getStart())
                stop = paras[last + 1].getStart() if last + 1 < len(paras) else paras[last].getEnd()
            cur.gotoRange(stop, True)
            cur.setString("")
            ann = None
            if marker is not None:
                ann = self.office.insert_comment(doc, text.createTextCursorByRange(cur.getEnd()), marker, absorb=False)
        finally:
            undo.leaveUndoContext()
        return ann

    def set_style(self, params):
        """B6: apply a paragraph style to checked paragraphs as one undo step; answers per backend.style_outcome."""
        style = _str(params, "style")
        edit = self._paragraph_edit(params)
        if isinstance(edit, dict):
            return edit
        doc, paras, first, last, marker, label = edit
        if params.get("track", True) is not False:
            # Live LO 26.2: a ParaStyleName write records no revision, and XRedline.makeRedline
            # gives one that rejecting does not undo (and that carries a foreign author, F13).
            return {"status": "untracked", "reason": "LibreOffice does not record paragraph style changes "
                                                     "as tracked changes"}
        family = doc.getStyleFamilies().getByName("ParagraphStyles")
        name = _style_name(family, style)
        if name is None:
            return {"status": "no_style", "available": _style_names(family)}
        old = [paras[i].ParaStyleName or "" for i in range(first, last + 1)]
        ann = self._apply_style(doc, paras, first, last, name, marker,
                                f"{label}: set style" if label else "Set style")
        paras = self.office.body_paragraphs(doc)
        ids = self.office.paragraph_ids(doc, paras)
        base = self.office.style_base(doc)
        return {
            "status": "ok",
            "paragraphs": [self.office.describe_paragraph(i, paras[i], ids[i], base)
                           for i in range(first, min(last + 1, len(paras)))],
            "old_styles": old,
            "tracked": False,  # never a revision, see above
            "marker_id": (ann.Name or None) if ann is not None else None,
        }

    def _apply_style(self, doc, paras, first, last, name, marker, undo_title):
        """Set ParaStyleName on paragraphs first..last (+ marker over them) in one undo context.

        Through one cursor over the paragraphs: the same write as the user's
        style box, and one undo action.
        """
        text = doc.getText()
        undo = doc.getUndoManager()
        undo.enterUndoContext(undo_title)
        try:
            span = text.createTextCursorByRange(paras[first].getStart())
            span.gotoRange(paras[last].getEnd(), True)
            span.setPropertyValue("ParaStyleName", name)
            ann = None
            if marker is not None:
                span = text.createTextCursorByRange(paras[first].getStart())
                span.gotoRange(paras[last].getEnd(), True)
                has_text = any(self.office.text_of(paras[i]) for i in range(first, last + 1))
                ann = self.office.insert_comment(doc, span, marker, absorb=has_text)
        finally:
            undo.leaveUndoContext()
        return ann

    def list_comments(self, params):
        """B7: top-level comments in document order with their replies; answers per backend.comments_outcome.

        Read-only. A reply names its parent in `ParentName` (S2); replies to
        replies join the root's thread, in date order. Comments outside the body (headers,
        frames, tables) have no paragraph and come last.
        """
        doc = self.office.find(_str(params, "doc"))
        comments = self.office.comments(doc)
        paras = self.office.body_paragraphs(doc)
        body = doc.getText()
        root = _thread_roots(comments)
        tops, order = {}, []
        for cid, f in comments:
            if root(cid) == cid:
                try:
                    index = _last_starting_at_or_before(body, paras, f.getAnchor().getStart())
                except Exception:  # noqa: BLE001  (IllegalArgumentException: not in the body text)
                    index = None
                tops[cid] = self.office.describe_comment(cid, f, index)
                order.append(cid)
        for cid, f in comments:
            top = root(cid)
            if top != cid and top in tops:
                tops[top]["replies"].append(self.office.describe_comment(cid, f, tops[top]["paragraph"]))
        order.sort(key=lambda c: (tops[c]["paragraph"] is None, tops[c]["paragraph"] or 0))
        for top in tops.values():
            # Fields enumerate by position (a point reply can precede a range reply), so threads
            # go by date; ties and undated replies keep the enumeration order (B8).
            top["replies"].sort(key=lambda r: r["date"] or "")
        return {"comments": [tops[c] for c in order]}

    def add_comment(self, params):
        """B7: anchor an agent comment as one undo step; answers per backend.add_comment_outcome.

        The anchor resolves here, right before the write: a text target as in
        replace_text (it may overlap other comments' anchors), a paragraph
        target as in check_target (the whole paragraph, a point comment at its
        start when it is empty). Author, initials and date come from the
        profile and the clock (D37).
        """
        doc = self.office.find(_str(params, "doc"))
        content = _str(params, "text")
        if params.get("reply_to") is not None:
            return self._reply_comment(doc, _str(params, "reply_to"), content, params.get("label"))
        label = params.get("label") if isinstance(params.get("label"), str) else None
        target = params.get("target")
        if not isinstance(target, dict) or target.get("type") not in ("text", "paragraph"):
            raise RpcError(-32602, "'target' must be a text or paragraph target", "BAD_REQUEST")
        paras = self.office.body_paragraphs(doc)
        if target["type"] == "text":
            needle = _str(target, "text")
            texts = [self.office.text_of(p) for p in paras]
            matches = find_text(texts, needle, _opt_int(target, "within_paragraph", 0))
            chosen = select_match(matches, _opt_int(target, "occurrence", 1))
            if chosen is None:
                return {"status": "no_match", "matches": [list(m) for m in matches]}
            index, start, end = chosen
            para = paras[index]
            located = locate(portion_segments(para, self.office.depth(para)), start, end,
                             allow=("Annotation", "AnnotationEnd"))
            if isinstance(located, str):
                return {"status": "unmappable", "reason": located}
            expect = needle
        else:
            checked = check_rows(self.target_rows(doc, paras), target)
            if checked["status"] != "ok":
                return checked
            index = checked["start"]
            para, located, expect = paras[index], None, self.office.text_of(paras[index])
        ann = self._write_comment(doc, para, located, expect, content,
                                  f"{label}: comment" if label else "Comment")
        if ann is None:
            return {"status": "unmappable", "reason": "LibreOffice's text differs from the shown text here"}
        return {"status": "ok", "comment": self.office.describe_comment(ann.Name, ann, index)}

    def _comment_index(self, doc, field):
        """The body paragraph `field`'s anchor starts in, or None outside the body."""
        try:
            return _last_starting_at_or_before(doc.getText(), self.office.body_paragraphs(doc),
                                               field.getAnchor().getStart())
        except Exception:  # noqa: BLE001  (IllegalArgumentException: not in the body text)
            return None

    def _reply_comment(self, doc, cid, content, label):
        """B8: reply to comment or reply `cid` in one undo context; answers per backend.add_comment_outcome.

        `ParentName` names the comment replied to (S2), so a reply to a reply
        nests as in LibreOffice's UI; list_comments shows it in the root's
        thread, and `parent_id` is that root. The reply is a point comment at
        the end of the parent's anchor, where the UI puts it. Author, initials
        and date as for any agent comment (D37).
        """
        comments = self.office.comments(doc)
        fields = dict(comments)
        parent = fields.get(cid)
        if parent is None:
            return {"status": "not_found", "id": cid}
        if not parent.Name:
            # Only an unnamed comment made through UNO; naming it would write to a user comment (D42).
            return {"status": "unmappable", "reason": "this comment has no name to reply to"}
        if not parent.getPropertySetInfo().hasPropertyByName("ParentName"):
            raise RpcError(-32020, "this LibreOffice cannot store comment replies", "UNSUPPORTED")
        top = _thread_roots(comments)(cid)
        index = self._comment_index(doc, fields[top])
        anchor = parent.getAnchor()
        cur = anchor.getText().createTextCursorByRange(anchor.getEnd())
        title = f"{label}: reply" if isinstance(label, str) and label else "Reply"
        undo = doc.getUndoManager()
        undo.enterUndoContext(title)
        try:
            ann = self.office.insert_comment(doc, cur, content, False, parent_name=parent.Name)
        finally:
            undo.leaveUndoContext()
        out = self.office.describe_comment(ann.Name, ann, index)
        out["anchor_text"], out["parent_id"] = "", top
        return {"status": "ok", "comment": out}

    def resolve_comment(self, params):
        """B8: set a top-level comment's `Resolved` (S2) in one undo context.

        Answers per backend.resolve_comment_outcome; a reply's id and an
        unknown id write nothing. Other comments are not touched.
        """
        doc = self.office.find(_str(params, "doc"))
        cid = _str(params, "comment_id")
        resolved = params.get("resolved")
        if not isinstance(resolved, bool):
            raise RpcError(-32602, "'resolved' must be true or false", "BAD_REQUEST")
        comments = self.office.comments(doc)
        fields = dict(comments)
        field = fields.get(cid)
        if field is None:
            return {"status": "not_found", "id": cid}
        top = _thread_roots(comments)(cid)
        if top != cid:
            return {"status": "is_reply", "root": top}
        if not field.getPropertySetInfo().hasPropertyByName("Resolved"):
            raise RpcError(-32020, "this LibreOffice cannot store resolved comments", "UNSUPPORTED")
        label = params.get("label")
        undo = doc.getUndoManager()
        undo.enterUndoContext(f"{label}: resolve comment" if isinstance(label, str) and label else "Resolve comment")
        try:
            field.Resolved = resolved
        finally:
            undo.leaveUndoContext()
        return {"status": "ok", "comment": self.office.describe_comment(cid, field, self._comment_index(doc, field))}

    def _write_comment(self, doc, para, located, expect, content, undo_title):
        """Insert comment `content` over `located` (a `locate` result) or, if None, all of `para`.

        `expect` is the visible text the anchor must hold; None (nothing
        written) when it does not. One undo context. An empty paragraph gets
        a point comment at its start.
        """
        if located is not None:
            cur = _cursor(para, located)
            if cur.getString() != expect:
                return None
            absorb = True
        else:
            cur = para.getText().createTextCursorByRange(para.getStart())
            absorb = bool(expect)
            if absorb:
                cur.gotoRange(para.getEnd(), True)
        undo = doc.getUndoManager()
        undo.enterUndoContext(undo_title)
        try:
            return self.office.insert_comment(doc, cur, content, absorb)
        finally:
            undo.leaveUndoContext()

    # --- live tests only (CB_LIVE_OFFICE_HELPER_TESTING=1) -----------------

    def cursor_show(self, params):
        """Agent cursor text in the document frame's status bar (B10); no document change."""
        doc = self.office.find(_str(params, "doc"))
        return self.office.show_status(doc, _str(params, "text"))

    def cursor_clear(self, params):
        key = _str(params, "doc")
        return {"cleared": self.office.clear_status(key)}

    def test_block(self, params):
        """Block the main thread like a modal dialog does (no nested event loop)."""
        time.sleep(float(params["seconds"]))
        return True

    def test_undo(self, params):
        doc = self.office.find(_str(params, "doc"))
        doc.getUndoManager().undo()
        return True

    def test_select(self, params):
        """Select like the user: raw characters from paragraph starts (tracked deletions count)."""
        doc = self.office.find(_str(params, "doc"))
        paras = self.office.body_paragraphs(doc)
        text = doc.getText()

        def at(index, offset):
            cur = text.createTextCursorByRange(paras[index].getStart())
            cur.goRight(offset, False)
            return cur

        a = at(params["paragraph"], params["start"])
        b = at(params.get("end_paragraph", params["paragraph"]), params["end"])
        if params.get("backward"):
            a, b = b, a
        a.gotoRange(b.getStart(), True)
        doc.getCurrentController().select(a)
        return True

    def test_user(self, params):
        """Play the user (B2): Enter at the end, typing, deleting or moving a paragraph.

        `track` (default: the document's switch) is how the user's edit is
        recorded; the switch is restored afterwards. Live LO 26.2: with
        tracking on, a move is a tracked deletion plus a new paragraph.
        """
        doc = self.office.find(_str(params, "doc"))
        paras = self.office.body_paragraphs(doc)
        text = doc.getText()
        p = paras[params["paragraph"]]
        op = params["op"]
        tracking = doc.RecordChanges
        doc.RecordChanges = bool(params.get("track", tracking))
        try:
            if op == "enter_at_end":
                text.insertControlCharacter(text.createTextCursorByRange(p.getEnd()), 0, False)  # PARAGRAPH_BREAK
            elif op == "type_at_end":
                text.insertString(text.createTextCursorByRange(p.getEnd()), params["text"], False)
            elif op == "delete":
                cur = text.createTextCursorByRange(p.getStart())
                cur.gotoRange(paras[params["paragraph"] + 1].getStart(), True)
                cur.setString("")
            elif op == "move_down":  # Ctrl+Alt+Down
                ctx = self.office.ctx
                doc.getCurrentController().getViewCursor().gotoRange(p.getStart(), False)
                dispatcher = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.DispatchHelper", ctx)
                frame = doc.getCurrentController().getFrame()
                for _ in range(params.get("times", 1)):
                    dispatcher.executeDispatch(frame, ".uno:MoveDown", "", 0, ())
            else:
                raise RpcError(-32602, f"unknown op {op!r}", "BAD_REQUEST")
        finally:
            doc.RecordChanges = tracking
        return True

    def test_set_tracking(self, params):
        """The user switches track changes on or off (B6 tests of untracked edits)."""
        doc = self.office.find(_str(params, "doc"))
        doc.RecordChanges = bool(params["on"])
        return True

    def test_review(self, params):
        """The user accepts or rejects all tracked changes (B6: a rejected deletion restores everything)."""
        doc = self.office.find(_str(params, "doc"))
        ctx = self.office.ctx
        dispatcher = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.DispatchHelper", ctx)
        command = ".uno:AcceptAllTrackedChanges" if params.get("accept") else ".uno:RejectAllTrackedChanges"
        dispatcher.executeDispatch(doc.getCurrentController().getFrame(), command, "", 0, ())
        return True

    def test_view(self, params):
        """The view cursor's position and selected string, to show a read left them alone."""
        doc = self.office.find(_str(params, "doc"))
        vc = doc.getCurrentController().getViewCursor()
        return {"string": vc.getString(), "page": vc.getPage(), "collapsed": vc.isCollapsed()}

    def test_state(self, params):
        doc = self.office.find(_str(params, "doc"))
        undo = doc.getUndoManager()
        return {"modified": bool(doc.isModified()), "location": doc.getLocation(),
                "undo": list(undo.getAllUndoActionTitles()), "track_changes": bool(doc.RecordChanges)}

    def test_status(self, params):
        """Whether the helper holds an agent-cursor indicator for the document (B10)."""
        return {"shown": _str(params, "doc") in self.office._status}

    def test_fingerprint(self, params):
        """Paragraph styles and per-portion text and character properties (S3/B10 no-change check)."""
        doc = self.office.find(_str(params, "doc"))
        props = ("CharWeight", "CharPosture", "CharHeight", "CharColor", "CharBackColor", "CharUnderline",
                 "CharStrikeout", "CharStyleName", "CharFontName", "CharHighlight")
        out = []
        for p in self.office.body_paragraphs(doc):
            portions = []
            enum = p.createEnumeration()
            while enum.hasMoreElements():
                portion = enum.nextElement()
                values = []
                for name in props:
                    try:
                        values.append(repr(portion.getPropertyValue(name)))
                    except Exception:  # noqa: BLE001  (not a character portion)
                        values.append(None)
                portions.append([portion.TextPortionType, portion.getString()] + values)
            out.append([p.ParaStyleName, portions])
        return out

    def test_comments(self, params):
        doc = self.office.find(_str(params, "doc"))
        out = []
        enum = doc.getTextFields().createEnumeration()
        while enum.hasMoreElements():
            f = enum.nextElement()
            if f.supportsService("com.sun.star.text.textfield.Annotation"):
                dt = f.DateTimeValue
                out.append({"name": f.Name, "content": f.Content, "author": f.Author,
                            "initials": f.Initials, "year": dt.Year, "date": self.office.iso_date(dt),
                            "anchor": f.getAnchor().getString(), "parent": f.ParentName or "",
                            "resolved": bool(f.Resolved)})
        return out

    def test_user_comment(self, params):
        """Plant a comment by another author (B7): on paragraph `paragraph`, with `author`,
        `text`, optional `resolved` and `reply_to` (a comment Name). Returns its Name."""
        doc = self.office.find(_str(params, "doc"))
        para = self.office.body_paragraphs(doc)[params["paragraph"]]
        text = para.getText()
        cur = text.createTextCursorByRange(para.getStart())
        cur.gotoRange(para.getEnd(), True)
        ann = doc.createInstance("com.sun.star.text.textfield.Annotation")
        ann.Content, ann.Author, ann.Initials = params["text"], params["author"], params.get("initials", "")
        dt = uno.createUnoStruct("com.sun.star.util.DateTime")
        dt.Year, dt.Month, dt.Day, dt.Hours = 2026, 1, 2, 3
        ann.DateTimeValue = dt
        if params.get("reply_to"):
            ann.ParentName = params["reply_to"]
        text.insertTextContent(cur, ann, True)
        if not ann.Name:
            ann.Name = f"__Annotation__user{next(self.office._id_seq)}"
        if params.get("resolved"):
            ann.Resolved = True
        return ann.Name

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


def _deletion_step(deleting, portion):
    """The deletion depth after a Delete redline portion; never below 0.

    A paragraph can start with the end of a deletion that began in an
    earlier paragraph; without the floor, a later deletion in it would count
    as visible text.
    """
    return deleting + 1 if portion.IsStart else max(0, deleting - 1)


def _deletion_depths(doc, paras):
    """{paragraph: n} for body paragraphs that start inside n tracked deletions.

    Live LO 26.2: a deletion over several paragraphs gives a Redline portion
    only where it starts and where it ends, so the paragraphs in between
    have none and their own portion walk would show deleted text. Each
    Delete redline is placed with compareRegionStarts (binary search for the
    first paragraph starting after it, then forward while paragraphs start
    before its end). Redlines outside the body text are skipped.
    """
    out = {}
    try:
        enum = doc.getRedlines().createEnumeration()
        body = doc.getText()
    except Exception:  # noqa: BLE001  (no redlines access)
        return out
    while enum.hasMoreElements():
        r = enum.nextElement()
        try:
            if r.RedlineType != "Delete":
                continue
            start, end = r.RedlineStart, r.RedlineEnd
            lo, hi = 0, len(paras)
            while lo < hi:
                mid = (lo + hi) // 2
                if body.compareRegionStarts(start, paras[mid]) == 1:  # the deletion starts before it
                    hi = mid
                else:
                    lo = mid + 1
            while lo < len(paras) and body.compareRegionStarts(paras[lo], end) == 1:
                out[paras[lo]] = out.get(paras[lo], 0) + 1
                lo += 1
        except Exception:  # noqa: BLE001  (IllegalArgumentException: a redline in a table, frame, ...)
            continue
    return out


def _direct_numbering(paragraph):
    try:
        return paragraph.getPropertyState("NumberingStyleName").value == "DIRECT_VALUE"
    except Exception:  # noqa: BLE001
        return False


def _style_name(family, style):
    """The programmatic name of paragraph style `style` (programmatic or display name), else None."""
    if family.hasByName(style):
        return style
    for name in family.getElementNames():
        try:
            if family.getByName(name).DisplayName == style:
                return name
        except Exception:  # noqa: BLE001  (a style without DisplayName)
            continue
    return None


def _style_names(family):
    """Display names of the paragraph styles in use, for the agent's hint (any built-in style also works)."""
    out = []
    for name in family.getElementNames():
        try:
            st = family.getByName(name)
            if st.isInUse():
                out.append(st.DisplayName or name)
        except Exception:  # noqa: BLE001
            out.append(name)
    return sorted(set(out))


def _thread_roots(comments):
    """`root(cid)`: the top-level comment of `cid`'s thread, following `ParentName` (B7, B8).

    `comments` are (id, field) pairs; a parent that is missing or loops ends the walk.
    """
    by_name = {f.Name: cid for cid, f in comments if f.Name}
    parent = {}
    for cid, f in comments:
        pname = getattr(f, "ParentName", "") or ""
        if pname and by_name.get(pname) not in (None, cid):
            parent[cid] = by_name[pname]

    def root(cid):
        seen = {cid}
        while cid in parent and parent[cid] not in seen:
            cid = parent[cid]
            seen.add(cid)
        return cid
    return root


def _last_starting_at_or_before(body, paras, pos):
    """Index of the paragraph that holds `pos`: the last one starting at or before it."""
    found = None
    for i, p in enumerate(paras):
        if body.compareRegionStarts(p, pos) < 0:  # p starts after pos
            break
        found = i
    return found


def _cursor(para, located):
    """A cursor over what `locate` found."""
    first, first_off, last, last_off = located
    text = para.getText()
    cur = text.createTextCursorByRange(first.getStart())
    cur.goRight(first_off, False)
    stop = text.createTextCursorByRange(last.getStart())
    stop.goRight(last_off, False)
    cur.gotoRange(stop.getStart(), True)
    return cur


def _edit_params(params):
    """(new, marker, label) of an edit request."""
    new = params.get("new")
    if not isinstance(new, str) or any(c in new for c in _BREAKS):
        raise RpcError(-32602, "'new' must be a string without line or paragraph breaks", "BAD_REQUEST")
    marker = params.get("marker")
    if marker is not None and (not isinstance(marker, str) or not marker):
        raise RpcError(-32602, "'marker' must be a non-empty string or null", "BAD_REQUEST")
    label = params.get("label") if isinstance(params.get("label"), str) else None
    return new, marker, label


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
    """One request on the main thread. Once the caller gave up (EDITOR_BUSY), it never runs:
    an edit reported as busy must not land when the dialog closes."""

    def __init__(self, fn):
        self.fn = fn
        self.result = None
        self.error = None
        self.done = threading.Event()
        self._lock = threading.Lock()
        self._state = "queued"  # -> "running" | "cancelled"

    def notify(self, _data):
        with self._lock:
            if self._state == "cancelled":
                return
            self._state = "running"
        try:
            self.result = self.fn()
        except BaseException as exc:  # noqa: BLE001  (reported to the caller)
            self.error = exc
        finally:
            self.done.set()

    def cancel(self):
        """False when it already runs; then the caller waits for it."""
        with self._lock:
            if self._state == "queued":
                self._state = "cancelled"
                return True
            return False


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
            last = not self._conns
        if last and self._sock is not None:
            # No daemon left to clear the agent cursor: clear it now (B10).
            self._on_main_thread_later(lambda: self.office.clear_status())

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
            deadline = request.get("deadline")
            if not isinstance(deadline, (int, float)) or isinstance(deadline, bool):
                deadline = None
            result = self._on_main_thread(lambda: self.methods.call(method, params), deadline)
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

    def _on_main_thread(self, fn, deadline=None):
        """`deadline` (epoch seconds): when the daemon stops waiting. Work never starts after it,
        so a request the daemon already answered with EDITOR_BUSY cannot write later."""
        timeout = _main_thread_timeout()
        if deadline is not None:
            timeout = min(timeout, deadline - time.time() - DEADLINE_MARGIN)
            if timeout <= 0:
                raise RpcError(-32040, "the request waited too long behind a busy LibreOffice", "EDITOR_BUSY")
        callback = self.ctx.ServiceManager.createInstanceWithContext("com.sun.star.awt.AsyncCallback", self.ctx)
        call = _MainThreadCall(fn)
        callback.addCallback(call, None)
        if not call.done.wait(timeout):
            if call.cancel():
                raise RpcError(-32040, f"LibreOffice did not run the request within {timeout:g}s",
                               "EDITOR_BUSY")
            call.done.wait()  # it started just now; its answer is the truth
        if call.error is not None:
            raise call.error
        return call.result

    def _on_main_thread_later(self, fn):
        """Run `fn` on the main thread without waiting for it."""
        try:
            callback = self.ctx.ServiceManager.createInstanceWithContext("com.sun.star.awt.AsyncCallback", self.ctx)
            callback.addCallback(_MainThreadCall(fn), None)
        except Exception as exc:  # noqa: BLE001  (shutting down)
            _log(f"main thread call failed: {exc}")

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
                self.office.forget(doc)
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
