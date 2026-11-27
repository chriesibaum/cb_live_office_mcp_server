"""S2 spike: minimal LibreOffice Writer helper.

Runs *inside* soffice through LibreOffice's Python script provider and serves
line-delimited JSON-RPC 2.0 on a current-user-only Unix socket.

Why in-process: on macOS, LibreOffice 26.2's bundled Python binaries carry a
parent launch constraint (parent must be signed ``org.libreoffice.script``,
i.e. ``soffice`` itself), so an external daemon cannot spawn LO's Python as
spec D3 assumed. See README.md in this folder.

Start it with the script URL
``vnd.sun.star.script:lo_helper.py$start?language=Python&location=user``.
Socket path: ``$CBLO_SOCKET`` or ``$TMPDIR/cb-live-office/lo-helper.sock``.

Spike rules followed here: never save, never toggle tracking (except the
``test.*`` methods, which simulate the human user), never write author fields.
Methods prefixed ``test.`` exist only for the spike harness.
"""

import hashlib
import json
import os
import socket
import sys
import tempfile
import threading
import traceback

import uno
import unohelper
from com.sun.star.awt import XCallback

_server = None


class RpcError(Exception):
    def __init__(self, code, message, **data):
        super().__init__(message)
        self.code = code
        self.message = message
        self.data = data


# ---------------------------------------------------------------- UNO access

def _ctx():
    return uno.getComponentContext()


def _desktop():
    ctx = _ctx()
    return ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)


def _config(nodepath):
    ctx = _ctx()
    prov = ctx.ServiceManager.createInstanceWithContext(
        "com.sun.star.configuration.ConfigurationProvider", ctx)
    pv = uno.createUnoStruct("com.sun.star.beans.PropertyValue")
    pv.Name, pv.Value = "nodepath", nodepath
    return prov.createInstanceWithArguments("com.sun.star.configuration.ConfigurationAccess", (pv,))


def _writer_docs():
    docs = []
    enum = _desktop().getComponents().createEnumeration()
    while enum.hasMoreElements():
        comp = enum.nextElement()
        if comp.supportsService("com.sun.star.text.TextDocument"):
            docs.append(comp)
    return docs


def _doc_id(doc):
    return str(doc.RuntimeUID)


def _doc_title(doc):
    try:
        return doc.getCurrentController().getFrame().getTitle()
    except Exception:
        return doc.getTitle() if hasattr(doc, "getTitle") else ""


def _find_doc(doc_id):
    docs = _writer_docs()
    if doc_id is None:
        if not docs:
            raise RpcError(-32001, "no Writer document open", error="DOCUMENT_NOT_FOUND")
        cur = _desktop().getCurrentComponent()
        if cur is not None and cur.supportsService("com.sun.star.text.TextDocument"):
            return cur
        return docs[0]
    for d in docs:
        if _doc_id(d) == str(doc_id):
            return d
    raise RpcError(-32001, f"document {doc_id} not found", error="DOCUMENT_NOT_FOUND")


def _hash(text):
    return hashlib.sha1(text.encode("utf-8")).hexdigest()[:8]


def _paragraphs(doc):
    """Top-level body paragraphs (tables skipped in the spike)."""
    paras = []
    enum = doc.getText().createEnumeration()
    while enum.hasMoreElements():
        p = enum.nextElement()
        if p.supportsService("com.sun.star.text.Paragraph"):
            paras.append(p)
    return paras


def _para_index_of(doc, rng, paras=None):
    paras = paras if paras is not None else _paragraphs(doc)
    text = doc.getText()
    start = rng.getStart()
    for i, p in enumerate(paras):
        try:
            # compareRegionStarts: 1 if a before b, 0 equal, -1 after
            if text.compareRegionStarts(p.getStart(), start) >= 0 and \
               text.compareRegionEnds(start, p.getEnd()) >= 0:
                return i
        except Exception:
            continue
    return None


def _visible_text(p):
    """Paragraph text without tracked deletions (portion walk)."""
    out, in_delete = [], False
    enum = p.createEnumeration()
    while enum.hasMoreElements():
        portion = enum.nextElement()
        kind = portion.TextPortionType
        if kind == "Redline":
            if portion.RedlineType == "Delete":
                in_delete = bool(portion.IsStart)
            continue
        if kind == "Text" and not in_delete:
            out.append(portion.getString())
    return "".join(out)


def _find_all(doc, needle):
    sd = doc.createSearchDescriptor()
    sd.SearchString = needle
    sd.SearchCaseSensitive = True
    sd.SearchRegularExpression = False
    sd.SearchWords = False
    found = doc.findAll(sd)
    return [found.getByIndex(i) for i in range(found.getCount())]


def _resolve_text_target(doc, old, occurrence=None, within_paragraph=None):
    matches = _find_all(doc, old)
    if within_paragraph is not None:
        paras = _paragraphs(doc)
        matches = [m for m in matches if _para_index_of(doc, m, paras) == within_paragraph]
    if not matches:
        raise RpcError(-32010, "text not found", error="CONFLICT_NOT_FOUND")
    if occurrence is not None:
        if occurrence < 1 or occurrence > len(matches):
            raise RpcError(-32010, f"occurrence {occurrence} not found ({len(matches)} matches)",
                           error="CONFLICT_NOT_FOUND")
        return matches[occurrence - 1]
    if len(matches) > 1:
        raise RpcError(-32011, f"{len(matches)} matches", error="AMBIGUOUS", matches=len(matches))
    return matches[0]


def _undo_manager(doc):
    return doc.getUndoManager()


def _forward_cursor(rng):
    """Cursor over `rng` with mark at start and point at end.

    Observed on LO 26.2: insertTextContent(range, Annotation, absorb=True)
    raises "no SwTextAttr inserted?" for search results and for selections
    made leftwards; only a start->end selection yields a range comment.
    """
    text = rng.getText()
    cur = text.createTextCursorByRange(rng.getStart())
    cur.gotoRange(rng.getEnd(), True)
    return cur


def _insert_annotation(doc, rng, content, absorb=True, parent_name=None):
    if absorb:
        rng = _forward_cursor(rng)
    ann = doc.createInstance("com.sun.star.text.textfield.Annotation")
    ann.Content = content
    if parent_name is not None:
        info = ann.getPropertySetInfo()
        if not info.hasPropertyByName("ParentName"):
            raise RpcError(-32020, "comment replies not supported", error="UNSUPPORTED")
        ann.ParentName = parent_name
    # F13: Author/Initials/Date are left to the editor.
    rng.getText().insertTextContent(rng, ann, absorb)
    return ann


def _annotations(doc):
    out = []
    enum = doc.getTextFields().createEnumeration()
    while enum.hasMoreElements():
        f = enum.nextElement()
        if f.supportsService("com.sun.star.text.textfield.Annotation"):
            out.append(f)
    return out


def _get(obj, name, default=None):
    try:
        if obj.getPropertySetInfo().hasPropertyByName(name):
            return obj.getPropertyValue(name)
    except Exception:
        pass
    return default


def _ann_info(a):
    dt = _get(a, "DateTimeValue")
    anchor = None
    try:
        anchor = a.getAnchor().getString()
    except Exception:
        pass
    return {
        "name": _get(a, "Name"),
        "author": _get(a, "Author"),
        "initials": _get(a, "Initials"),
        "content": _get(a, "Content"),
        "anchor_text": anchor,
        "parent_name": _get(a, "ParentName"),
        "resolved": _get(a, "Resolved"),
        "date": None if dt is None else
            f"{dt.Year:04d}-{dt.Month:02d}-{dt.Day:02d}T{dt.Hours:02d}:{dt.Minutes:02d}:{dt.Seconds:02d}",
    }


def _find_annotation(doc, name):
    for a in _annotations(doc):
        if _get(a, "Name") == name:
            return a
    raise RpcError(-32012, f"comment {name} not found", error="CONFLICT_NOT_FOUND")


# ------------------------------------------------------------------ methods

def m_hello(params):
    prod = _config("/org.openoffice.Setup/Product")
    return {
        "libreoffice": f"{prod.ooName} {prod.ooSetupVersionAboutBox}",
        "python": sys.version.split()[0],
        "pid": os.getpid(),
        "thread": threading.current_thread().name,
    }


def m_list_documents(params):
    return [{
        "id": _doc_id(d),
        "title": _doc_title(d),
        "url": d.getURL(),
        "modified": bool(d.isModified()),
        "track_changes": bool(d.RecordChanges),
    } for d in _writer_docs()]


def m_get_paragraphs(params):
    doc = _find_doc(params.get("doc"))
    paras = _paragraphs(doc)
    start = params.get("start", 0)
    end = params.get("end")
    out = []
    for i, p in enumerate(paras[start:end], start):
        t = p.getString()
        out.append({"index": i, "style": p.ParaStyleName, "text": t, "hash": _hash(t),
                    "visible_text": _visible_text(p)})
    return out


def m_get_track_changes(params):
    return bool(_find_doc(params.get("doc")).RecordChanges)


def m_replace_text(params):
    doc = _find_doc(params.get("doc"))
    old, new = params["old"], params["new"]
    track = params.get("track", True)
    mark = params.get("mark_edits", "comment")
    label = params.get("agent_label", "Calvin & Hobbes")
    if track and not doc.RecordChanges:
        raise RpcError(-32030, "track changes is off", error="TRACKING_OFF")
    rng = _resolve_text_target(doc, old, params.get("occurrence"), params.get("within_paragraph"))
    para_index = _para_index_of(doc, rng)
    um = _undo_manager(doc)
    um.enterUndoContext(f"{label}: replace text")
    try:
        # rng.setString(new) under tracking leaves `rng` spanning the deleted
        # and inserted portions, and inserting an annotation on it fails
        # ("no SwTextAttr inserted?"). Insert the new text after the old one,
        # select it, then delete the old text (recorded as a tracked deletion).
        text = rng.getText()
        cur = text.createTextCursorByRange(rng.getEnd())
        text.insertString(cur, new, False)
        cur.goLeft(len(new), True)  # selects the new text (right-to-left)
        rng.setString("")
        anchor_text = cur.getString()
        comment = None
        if mark == "comment":
            ann = _insert_annotation(doc, cur, f"[{label}] edited", absorb=True)
            comment = _ann_info(ann)
    finally:
        um.leaveUndoContext()
    return {"paragraph": para_index, "anchor_text": anchor_text, "marker": comment}


def m_add_comment(params):
    doc = _find_doc(params.get("doc"))
    label = params.get("agent_label", "Calvin & Hobbes")
    content = f"[{label}] {params['text']}"
    um = _undo_manager(doc)
    reply_to = params.get("reply_to")
    if reply_to:
        parent = _find_annotation(doc, reply_to)
        um.enterUndoContext(f"{label}: reply")
        try:
            # Anchor the reply where LibreOffice's UI does: on the parent's anchor.
            anchor = parent.getAnchor()
            rng = anchor.getText().createTextCursorByRange(anchor.getEnd())
            ann = _insert_annotation(doc, rng, content, absorb=False, parent_name=reply_to)
        finally:
            um.leaveUndoContext()
    else:
        rng = _resolve_text_target(doc, params["anchor"], params.get("occurrence"),
                                   params.get("within_paragraph"))
        um.enterUndoContext(f"{label}: comment")
        try:
            ann = _insert_annotation(doc, rng, content, absorb=True)
        finally:
            um.leaveUndoContext()
    return _ann_info(ann)


def m_list_comments(params):
    return [_ann_info(a) for a in _annotations(_find_doc(params.get("doc")))]


def m_resolve_comment(params):
    doc = _find_doc(params.get("doc"))
    a = _find_annotation(doc, params["name"])
    if not a.getPropertySetInfo().hasPropertyByName("Resolved"):
        raise RpcError(-32020, "comment resolution not supported", error="UNSUPPORTED")
    um = _undo_manager(doc)
    um.enterUndoContext("resolve comment")
    try:
        a.Resolved = bool(params.get("resolved", True))
    finally:
        um.leaveUndoContext()
    return _ann_info(_find_annotation(doc, params["name"]))


def m_annotation_properties(params):
    doc = _find_doc(params.get("doc"))
    ann = doc.createInstance("com.sun.star.text.textfield.Annotation")
    return sorted(p.Name for p in ann.getPropertySetInfo().getProperties())


# --- test-only: simulate the human / inspect editor state -------------------

def t_undo_state(params):
    um = _undo_manager(_find_doc(params.get("doc")))
    return {"undo": list(um.getAllUndoActionTitles()), "redo": list(um.getAllRedoActionTitles())}


def t_undo(params):
    um = _undo_manager(_find_doc(params.get("doc")))
    um.undo()
    return True


def t_set_record_changes(params):
    _find_doc(params.get("doc")).RecordChanges = bool(params["on"])
    return True


def t_redlines(params):
    doc = _find_doc(params.get("doc"))
    out = []
    enum = doc.getRedlines().createEnumeration()
    while enum.hasMoreElements():
        r = enum.nextElement()
        item = {}
        for key, prop in (("type", "RedlineType"), ("author", "RedlineAuthor"),
                          ("comment", "RedlineComment"), ("date", "RedlineDateTime")):
            try:
                item[key] = r.getPropertyValue(prop)
            except Exception as e:  # noqa: BLE001
                item[key] = f"<{type(e).__name__}>"
        d = item.get("date")
        if hasattr(d, "Year"):
            item["date"] = f"{d.Year:04d}-{d.Month:02d}-{d.Day:02d}T{d.Hours:02d}:{d.Minutes:02d}"
        try:
            item["text"] = r.getString()
        except Exception:  # noqa: BLE001
            item["text"] = None
        out.append(item)
    return out


def t_type_text(params):
    """Simulate user typing at the end of paragraph `paragraph`."""
    doc = _find_doc(params.get("doc"))
    p = _paragraphs(doc)[params["paragraph"]]
    cur = p.getText().createTextCursorByRange(p.getEnd())
    cur.getText().insertString(cur, params["text"], False)
    return True


def t_user_profile(params):
    data = _config("/org.openoffice.UserProfile/Data")
    return {"givenname": data.givenname, "sn": data.sn, "initials": data.initials}


def t_export_flat_copy(params):
    """Write a *copy* as flat ODT to inspect the stored comment model.

    storeToURL does not change the document's location; the harness records
    the modified flag around it. Test-only: the product never writes files.
    """
    doc = _find_doc(params.get("doc"))
    pv = uno.createUnoStruct("com.sun.star.beans.PropertyValue")
    pv.Name, pv.Value = "FilterName", "OpenDocument Text Flat XML"
    doc.storeToURL(uno.systemPathToFileUrl(params["path"]), (pv,))
    return True


# --- S3: capability evidence -------------------------------------------------
#
# Stable paragraph IDs: LibreOffice exposes no read-only paragraph identifier
# (xml:id via XMetadatable.ensureMetadataReference() writes metadata into the
# document). Because the helper runs in-process, it can instead keep a strong
# reference to each SwXParagraph and hand out its own IDs. Writer caches one
# SwXParagraph per text node, so the same object comes back from enumeration
# while the node lives; the reference is disposed when the node is deleted.

_para_ids = {}      # doc RuntimeUID -> {id: paragraph object}
_para_seq = [0]
_cursors = {}       # doc RuntimeUID -> XStatusIndicator


def _same(a, b):
    try:
        return a == b
    except Exception:  # noqa: BLE001
        return False


def _alive(p):
    # A disposed SwXParagraph may still answer getString(); getStart() raises.
    try:
        p.getStart()
        return True
    except Exception:  # noqa: BLE001  (DisposedException / RuntimeException)
        return False


def _id_for(doc, p):
    reg = _para_ids.setdefault(_doc_id(doc), {})
    for pid, obj in reg.items():
        if _same(obj, p):
            return pid
    _para_seq[0] += 1
    pid = f"lp{_para_seq[0]}"
    reg[pid] = p
    return pid


def m_s3_paragraph_ids(params):
    doc = _find_doc(params.get("doc"))
    out = []
    for i, p in enumerate(_paragraphs(doc)):
        t = _visible_text(p)
        out.append({"index": i, "id": _id_for(doc, p), "text": t, "hash": _hash(t)})
    return out


def m_s3_resolve_id(params):
    """Current index of a helper-assigned paragraph ID, or CONFLICT_NOT_FOUND."""
    doc = _find_doc(params.get("doc"))
    obj = _para_ids.get(_doc_id(doc), {}).get(params["id"])
    if obj is None or not _alive(obj):
        raise RpcError(-32012, "paragraph id not resolvable", error="CONFLICT_NOT_FOUND",
                       alive=obj is not None and _alive(obj))
    for i, p in enumerate(_paragraphs(doc)):
        if _same(p, obj):
            return {"index": i, "text": _visible_text(p), "by": "identity"}
    # Object alive but not in the body enumeration (e.g. node moved into a table).
    try:
        idx = _para_index_of(doc, obj)
    except Exception:  # noqa: BLE001
        idx = None
    if idx is None:
        raise RpcError(-32012, "paragraph id alive but not in body", error="CONFLICT_NOT_FOUND", alive=True)
    return {"index": idx, "text": _visible_text(obj), "by": "position"}


def m_s3_metadata_reference(params):
    """Read-only look at a paragraph's existing xml:id (never creates one)."""
    doc = _find_doc(params.get("doc"))
    p = _paragraphs(doc)[params["paragraph"]]
    ref = _get(p, "MetadataReference")
    if ref is None:
        try:
            ref = p.getMetadataReference()
        except Exception:  # noqa: BLE001
            ref = None
    return None if ref is None else {"stream": ref.First, "id": ref.Second}


def m_cursor_show(params):
    """Agent cursor in the frame's status bar. Touches only the frame UI."""
    doc = _find_doc(params.get("doc"))
    key = _doc_id(doc)
    text = params["text"]
    si = _cursors.get(key)
    if si is None:
        frame = doc.getCurrentController().getFrame()
        si = frame.createStatusIndicator()
        if si is None:
            raise RpcError(-32020, "frame has no status indicator", error="UNSUPPORTED")
        si.start(text, 0)
        _cursors[key] = si
    else:
        si.setText(text)
    return {"shown": text}


def m_cursor_clear(params):
    doc = _find_doc(params.get("doc"))
    si = _cursors.pop(_doc_id(doc), None)
    if si is not None:
        si.end()
    return {"cleared": si is not None}


# --- S3 test-only: simulate the user and capture full editor state ----------

def _abs_offset(text, pos):
    cur = text.createTextCursorByRange(text.getStart())
    cur.gotoRange(pos, True)
    return len(cur.getString())


_FMT_PROPS = ("CharWeight", "CharPosture", "CharHeight", "CharColor", "CharBackColor",
              "CharUnderline", "CharStrikeout", "CharStyleName", "CharFontName", "CharHighlight")


def _fingerprint(doc):
    """Hash of text, paragraph styles and character formatting per portion."""
    h = hashlib.sha1()
    for p in _paragraphs(doc):
        h.update(f"P|{p.ParaStyleName}|{_get(p, 'ParaAdjust')}\n".encode())
        enum = p.createEnumeration()
        while enum.hasMoreElements():
            r = enum.nextElement()
            parts = [r.TextPortionType, r.getString()]
            for name in _FMT_PROPS:
                parts.append(repr(_get(r, name)))
            h.update(("|".join(parts) + "\n").encode())
    return h.hexdigest()[:16]


def t_s3_state(params):
    doc = _find_doc(params.get("doc"))
    ctrl = doc.getCurrentController()
    text = doc.getText()
    sel = []
    s = ctrl.getSelection()
    if s is not None and s.supportsService("com.sun.star.text.TextRanges"):
        for i in range(s.getCount()):
            r = s.getByIndex(i)
            try:
                sel.append({"text": r.getString(), "start": _abs_offset(text, r.getStart()),
                            "end": _abs_offset(text, r.getEnd())})
            except Exception as e:  # noqa: BLE001
                sel.append({"error": str(e)})
    try:
        vc = ctrl.getViewCursor()
        view_cursor = {"start": _abs_offset(text, vc.getStart()), "end": _abs_offset(text, vc.getEnd())}
    except Exception as e:  # noqa: BLE001  ("no text selection": focus in a comment/frame)
        view_cursor = {"error": str(e)}
    um = _undo_manager(doc)
    props = doc.getDocumentProperties()
    return {
        "selection": sel,
        "view_cursor": view_cursor,
        "modified": bool(doc.isModified()),
        "undo": list(um.getAllUndoActionTitles()),
        "redo": list(um.getAllRedoActionTitles()),
        "fingerprint": _fingerprint(doc),
        "redlines": len(t_redlines(params)),
        "comments": [(_get(a, "Name"), _get(a, "Content")) for a in _annotations(doc)],
        "doc_props": {"author": props.Author, "modified_by": props.ModifiedBy},
        "track_changes": bool(doc.RecordChanges),
    }


def t_set_modified(params):
    """Simulate a freshly saved document (sets the flag only, writes no file)."""
    _find_doc(params.get("doc")).setModified(bool(params["modified"]))
    return True


def t_select(params):
    """Simulate a user selection: `length` chars from `offset` in paragraph."""
    doc = _find_doc(params.get("doc"))
    p = _paragraphs(doc)[params["paragraph"]]
    cur = p.getText().createTextCursorByRange(p.getStart())
    cur.goRight(params.get("offset", 0), False)
    cur.goRight(params.get("length", 0), True)
    doc.getCurrentController().select(cur)
    return cur.getString()


def _dispatch_uno(doc, command, args=()):
    ctx = _ctx()
    helper = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.DispatchHelper", ctx)
    pvs = []
    for k, v in args:
        pv = uno.createUnoStruct("com.sun.star.beans.PropertyValue")
        pv.Name, pv.Value = k, v
        pvs.append(pv)
    frame = doc.getCurrentController().getFrame()
    return helper.executeDispatch(frame, command, "", 0, tuple(pvs))


def t_s3_mutate(params):
    """Simulated user edits that shift paragraphs (spike-only)."""
    doc = _find_doc(params.get("doc"))
    op = params["op"]
    paras = _paragraphs(doc)
    text = doc.getText()
    if op == "insert_before":
        p = paras[params["index"]]
        cur = text.createTextCursorByRange(p.getStart())
        text.insertString(cur, params["text"], False)
        text.insertControlCharacter(cur, 0, False)   # PARAGRAPH_BREAK
    elif op == "delete":
        p = paras[params["index"]]
        nxt = paras[params["index"] + 1]
        cur = text.createTextCursorByRange(p.getStart())
        cur.gotoRange(nxt.getStart(), True)
        cur.setString("")
    elif op == "enter_at_end":
        # Like pressing Enter at the end of the paragraph, then typing.
        p = paras[params["index"]]
        cur = text.createTextCursorByRange(p.getEnd())
        text.insertControlCharacter(cur, 0, False)   # PARAGRAPH_BREAK
        text.insertString(cur, params["text"], False)
    elif op == "enter_at_start":
        p = paras[params["index"]]
        cur = text.createTextCursorByRange(p.getStart())
        text.insertString(cur, params["text"], False)
        text.insertControlCharacter(cur, 0, False)
    elif op == "append_text":
        p = paras[params["index"]]
        cur = text.createTextCursorByRange(p.getEnd())
        text.insertString(cur, params["text"], False)
    elif op in ("move_down", "move_up"):
        # Same command as Ctrl+Alt+Down/Up: the user moves a paragraph.
        p = paras[params["index"]]
        vc = doc.getCurrentController().getViewCursor()
        vc.gotoRange(p.getStart(), False)
        for _ in range(params.get("times", 1)):
            _dispatch_uno(doc, ".uno:MoveDown" if op == "move_down" else ".uno:MoveUp")
    elif op == "cut_paste_after":
        # Clipboard-free cut/paste through XTransferableSupplier.
        ctrl = doc.getCurrentController()
        src = paras[params["index"]]
        nxt = paras[params["index"] + 1]
        cur = text.createTextCursorByRange(src.getStart())
        cur.gotoRange(nxt.getStart(), True)
        ctrl.select(cur)
        tr = ctrl.getTransferable()
        cur.setString("")
        dest = _paragraphs(doc)[params["after"]]
        nxt2 = _paragraphs(doc)[params["after"] + 1]
        ctrl.select(text.createTextCursorByRange(nxt2.getStart()))
        ctrl.insertTransferable(tr)
    elif op == "undo":
        _undo_manager(doc).undo()
    else:
        raise RpcError(-32602, f"unknown op {op}")
    return [_visible_text(p) for p in _paragraphs(doc)]


def t_s3_native_comment(params):
    """Probe: insert a comment through LibreOffice's own UI command.

    `.uno:InsertAnnotation` lets LibreOffice fill Author/Date from the profile,
    as for a comment typed by the user. Needs a selection, so the user's
    selection is saved and restored around it; the state checks report
    whether that is clean.
    """
    doc = _find_doc(params.get("doc"))
    ctrl = doc.getCurrentController()
    text = doc.getText()
    saved = ctrl.getSelection()
    keep = []
    if saved is not None and saved.supportsService("com.sun.star.text.TextRanges"):
        for i in range(saved.getCount()):
            keep.append(_forward_cursor(saved.getByIndex(i)))
    rng = _resolve_text_target(doc, params["anchor"])
    before = {_get(a, "Name") for a in _annotations(doc)}
    um = _undo_manager(doc)
    um.enterUndoContext("native comment")
    try:
        ctrl.select(_forward_cursor(rng))
        _dispatch_uno(doc, ".uno:InsertAnnotation", (("Text", params["text"]),))
    finally:
        um.leaveUndoContext()
        if keep:
            ctrl.select(keep[0])
    new = [a for a in _annotations(doc) if _get(a, "Name") not in before]
    return [_ann_info(a) for a in new]


METHODS = {
    "s3.paragraph_ids": m_s3_paragraph_ids,
    "s3.resolve_id": m_s3_resolve_id,
    "s3.metadata_reference": m_s3_metadata_reference,
    "cursor.show": m_cursor_show,
    "cursor.clear": m_cursor_clear,
    "test.s3_state": t_s3_state,
    "test.set_modified": t_set_modified,
    "test.select": t_select,
    "test.s3_mutate": t_s3_mutate,
    "test.s3_native_comment": t_s3_native_comment,
    "hello": m_hello,
    "list_documents": m_list_documents,
    "get_paragraphs": m_get_paragraphs,
    "get_track_changes": m_get_track_changes,
    "replace_text": m_replace_text,
    "add_comment": m_add_comment,
    "list_comments": m_list_comments,
    "resolve_comment": m_resolve_comment,
    "annotation_properties": m_annotation_properties,
    "test.undo_state": t_undo_state,
    "test.undo": t_undo,
    "test.set_record_changes": t_set_record_changes,
    "test.redlines": t_redlines,
    "test.type_text": t_type_text,
    "test.user_profile": t_user_profile,
    "test.export_flat_copy": t_export_flat_copy,
}


# --------------------------------------------------------------- transport

def _handle(line):
    try:
        req = json.loads(line)
    except ValueError:
        return {"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": "parse error"}}
    rid = req.get("id")
    fn = METHODS.get(req.get("method"))
    if fn is None:
        return {"jsonrpc": "2.0", "id": rid, "error": {"code": -32601, "message": "method not found"}}
    try:
        return {"jsonrpc": "2.0", "id": rid, "result": fn(req.get("params") or {})}
    except RpcError as e:
        return {"jsonrpc": "2.0", "id": rid, "error": {"code": e.code, "message": e.message, "data": e.data}}
    except Exception as e:  # UNO exceptions etc.
        return {"jsonrpc": "2.0", "id": rid, "error": {
            "code": -32603, "message": f"{type(e).__name__}: {e}",
            "data": {"traceback": traceback.format_exc()}}}


class _MainThreadCall(unohelper.Base, XCallback):
    def __init__(self, fn, line):
        self.fn, self.line, self.result = fn, line, None
        self.done = threading.Event()

    def notify(self, _data):
        try:
            self.result = self.fn(self.line)
        finally:
            self.done.set()


def _dispatch(line):
    """Run a request on soffice's main (VCL) thread unless CBLO_THREADING=worker."""
    if os.environ.get("CBLO_THREADING", "main") == "worker":
        return _handle(line)
    ctx = _ctx()
    cb = ctx.ServiceManager.createInstanceWithContext("com.sun.star.awt.AsyncCallback", ctx)
    call = _MainThreadCall(_handle, line)
    cb.addCallback(call, None)
    if not call.done.wait(60):
        return {"jsonrpc": "2.0", "id": None,
                "error": {"code": -32040, "message": "main thread busy", "data": {"error": "EDITOR_BUSY"}}}
    return call.result


def _serve_conn(conn):
    with conn, conn.makefile("rwb", buffering=0) as f:
        for raw in f:
            if not raw.strip():
                continue
            resp = _dispatch(raw.decode("utf-8"))
            f.write((json.dumps(resp) + "\n").encode("utf-8"))


def _socket_path():
    p = os.environ.get("CBLO_SOCKET")
    if p:
        return p
    return os.path.join(tempfile.gettempdir(), "cb-live-office", "lo-helper.sock")


def _serve(path):
    global _server
    d = os.path.dirname(path)
    os.makedirs(d, mode=0o700, exist_ok=True)
    os.chmod(d, 0o700)
    if os.path.exists(path):
        os.unlink(path)
    s = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)
    old = os.umask(0o177)
    try:
        s.bind(path)
    finally:
        os.umask(old)
    s.listen(4)
    _server = s
    while True:
        conn, _ = s.accept()
        threading.Thread(target=_serve_conn, args=(conn,), daemon=True, name="cblo-conn").start()


def start(*args):
    """Entry point for the script provider. Returns immediately."""
    if _server is not None:
        return
    threading.Thread(target=_serve, args=(_socket_path(),), daemon=True, name="cblo-helper").start()


g_exportedScripts = (start,)
