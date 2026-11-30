"""Document registry: daemon ids, activation and resolution (spec §4.1, §6; D23, D29).

Each open document gets a short id when the registry first sees it: `w1`,
`w2`, ... for Word, `lo1`, ... for LibreOffice. An id is stable while the
document stays open and is never reused within a daemon's lifetime, so a
stale id cannot silently name a different document after a close and reopen.

The registry learns about documents in two ways:

* events pushed by a backend (`EditorEvents`): opened, activated, closed,
  editor disconnected;
* `refresh()`, which lists every backend and reconciles: unknown documents
  are added, missing ones dropped, titles and tracking state updated. Tools
  refresh before resolving, so a missed event costs nothing but freshness.

Activation: each editor has at most one active document, the one it last
reported. When `document` is omitted, tools use the most recently activated
of those (D29). A document that was only discovered by listing is not
active. When the active document closes, or the editor reports that it has
no active document, that editor offers no default until it reports again.

Resolution distinguishes "no editor connected" (NO_EDITOR_CONNECTED) from
"editors connected, but no such or no active document" (DOCUMENT_NOT_FOUND).
When a backend says why it is not connected (Word too old, port in use,
...), its hint replaces the generic "open the pane / start LibreOffice" one.
"""

from __future__ import annotations

import itertools
import logging
from collections.abc import Sequence
from dataclasses import dataclass

from .backend import Backend, EditorDocument
from .errors import ErrorCode, InvalidRequest, OfficeError
from .model import DocInfo, Editor

log = logging.getLogger(__name__)

ID_PREFIX: dict[Editor, str] = {Editor.WORD: "w", Editor.WRITER: "lo", Editor.FAKE: "fake"}

CONNECT_HINT: dict[Editor, str] = {
    Editor.WORD: "Ask the user to open the CB Live Office task pane in the Word document "
    "(Home › Add-ins). The add-in never opens by itself and stores nothing in the document.",
    Editor.WRITER: "Ask the user to start LibreOffice with the cb-live-office extension "
    "installed (cb-live-office setup).",
    Editor.FAKE: "Connect the fake editor.",
}
ANY_CONNECT_HINT = (
    "Ask the user to open the CB Live Office task pane in the Word document (Home › Add-ins; "
    "it stores nothing in the document), or to start LibreOffice with the cb-live-office "
    "extension installed (cb-live-office setup)."
)


@dataclass
class _Entry:
    id: str
    backend: Backend
    key: str
    title: str
    track_changes: bool

    def info(self, active: bool) -> DocInfo:
        return DocInfo(self.id, self.title, self.backend.editor, self.track_changes, active)


@dataclass(frozen=True, slots=True)
class Resolved:
    """A resolved `document` argument: the daemon id plus the backend's own key."""

    id: str
    backend: Backend
    key: str


class DocumentRegistry:
    def __init__(self, backends: Sequence[Backend] = ()) -> None:
        self.backends = list(backends)
        self._entries: dict[str, _Entry] = {}  # daemon id -> entry, in registration order
        self._by_key: dict[tuple[int, str], str] = {}  # (id(backend), key) -> daemon id
        self._counters: dict[str, itertools.count[int]] = {}
        self._active: dict[int, tuple[int, str]] = {}  # id(backend) -> (tick, daemon id)
        self._ticks = itertools.count(1)
        self._connected: set[int] = set()  # id(backend) seen connected at the last refresh
        self._hints: dict[int, str] = {}  # id(backend) -> its own NO_EDITOR_CONNECTED hint
        for backend in self.backends:
            backend.set_listener(self)

    # --- EditorEvents --------------------------------------------------------

    def document_opened(self, backend: Backend, doc: EditorDocument, *, active: bool = False) -> None:
        self._connected.add(id(backend))
        entry = self._upsert(backend, doc)
        if active:
            self._activate(backend, entry.id)

    def document_activated(self, backend: Backend, key: str | None) -> None:
        self._connected.add(id(backend))
        if key is None:
            self._active.pop(id(backend), None)
            return
        doc_id = self._by_key.get((id(backend), key))
        if doc_id is None:
            # Activated before we saw it open: register it now, title until refresh.
            doc_id = self._upsert(backend, EditorDocument(key, key, False)).id
        self._activate(backend, doc_id)

    def document_closed(self, backend: Backend, key: str) -> None:
        doc_id = self._by_key.get((id(backend), key))
        if doc_id is not None:
            self._drop(doc_id)

    def editor_disconnected(self, backend: Backend) -> None:
        self._connected.discard(id(backend))
        for entry in [e for e in self._entries.values() if e.backend is backend]:
            self._drop(entry.id)
        self._active.pop(id(backend), None)

    # --- bookkeeping ---------------------------------------------------------

    def _new_id(self, editor: Editor) -> str:
        prefix = ID_PREFIX[editor]
        counter = self._counters.setdefault(prefix, itertools.count(1))
        return f"{prefix}{next(counter)}"

    def _upsert(self, backend: Backend, doc: EditorDocument) -> _Entry:
        doc_id = self._by_key.get((id(backend), doc.key))
        if doc_id is not None:
            entry = self._entries[doc_id]
            entry.title, entry.track_changes = doc.title, doc.track_changes
            return entry
        entry = _Entry(self._new_id(backend.editor), backend, doc.key, doc.title, doc.track_changes)
        self._entries[entry.id] = entry
        self._by_key[(id(backend), doc.key)] = entry.id
        log.info("document %s registered (%s)", entry.id, backend.editor)
        return entry

    def _activate(self, backend: Backend, doc_id: str) -> None:
        self._active[id(backend)] = (next(self._ticks), doc_id)

    def _drop(self, doc_id: str) -> None:
        entry = self._entries.pop(doc_id)
        del self._by_key[(id(entry.backend), entry.key)]
        active = self._active.get(id(entry.backend))
        if active is not None and active[1] == doc_id:
            del self._active[id(entry.backend)]
        log.info("document %s unregistered", doc_id)

    # --- queries -------------------------------------------------------------

    async def refresh(self) -> None:
        """List every backend and reconcile the registry with what is open now."""
        for backend in self.backends:
            try:
                docs = await backend.list_documents()
            except OfficeError as exc:
                if exc.code is ErrorCode.NO_EDITOR_CONNECTED:
                    self.editor_disconnected(backend)
                    if exc.hint:
                        self._hints[id(backend)] = exc.hint
                    continue
                raise
            self._connected.add(id(backend))
            self._hints.pop(id(backend), None)
            keys = {doc.key for doc in docs}
            for entry in [e for e in self._entries.values() if e.backend is backend]:
                if entry.key not in keys:
                    self._drop(entry.id)
            for doc in docs:
                self._upsert(backend, doc)

    @property
    def any_connected(self) -> bool:
        return any(id(b) in self._connected for b in self.backends)

    def active_id(self) -> str | None:
        """The most recently activated document across editors, if any."""
        candidates = [a for a in self._active.values() if a[1] in self._entries]
        return max(candidates)[1] if candidates else None

    def documents(self) -> list[DocInfo]:
        active = self.active_id()
        return [e.info(e.id == active) for e in self._entries.values()]

    def require_connected(self) -> None:
        """NO_EDITOR_CONNECTED unless at least one editor is connected."""
        if not self.any_connected:
            raise self._no_editor()

    def _hint(self, backend: Backend) -> str:
        return self._hints.get(id(backend)) or CONNECT_HINT[backend.editor]

    def _no_editor(self, backend: Backend | None = None) -> OfficeError:
        if backend is None:
            # Backends that know why they are not connected say so (e.g. Word too old).
            specific = [
                h for b in self.backends if (h := self._hint(b)) != CONNECT_HINT[b.editor]
            ]
            return OfficeError(
                ErrorCode.NO_EDITOR_CONNECTED,
                "no editor is connected",
                hint=" ".join([ANY_CONNECT_HINT, *specific]),
            )
        return OfficeError(
            ErrorCode.NO_EDITOR_CONNECTED, f"{backend.editor} is not connected", hint=self._hint(backend)
        )

    def resolve(self, wanted: str | None) -> Resolved:
        """Map a `document` argument (id, unique title or None) to a document.

        Uses the registry as it is; call `refresh()` first for live state.
        """
        if wanted is not None and (not isinstance(wanted, str) or not wanted):
            raise InvalidRequest("'document' must be a non-empty string")
        self.require_connected()
        open_ids = list(self._entries)
        if wanted is None:
            doc_id = self.active_id()
            if doc_id is None:
                raise OfficeError(
                    ErrorCode.DOCUMENT_NOT_FOUND,
                    "no active document" if open_ids else "no document is open",
                    hint="Pass 'document' with an id from list_documents."
                    if open_ids
                    else "Ask the user to open a document.",
                    details={"open": open_ids} if open_ids else None,
                )
            return self._resolved(doc_id)
        if wanted in self._entries:
            return self._resolved(wanted)
        matches = [e.id for e in self._entries.values() if e.title == wanted]
        if len(matches) == 1:
            return self._resolved(matches[0])
        if len(matches) > 1:
            raise OfficeError(
                ErrorCode.AMBIGUOUS,
                f"{len(matches)} open documents are titled {wanted!r}",
                hint="Pass the document id instead of the title.",
                details={"candidates": matches},
            )
        # An id of an editor that is not connected: say so, with the way to fix it.
        for backend in self.backends:
            prefix = ID_PREFIX[backend.editor]
            if (
                id(backend) not in self._connected
                and wanted.startswith(prefix)
                and wanted[len(prefix):].isdigit()
            ):
                raise self._no_editor(backend)
        raise OfficeError(
            ErrorCode.DOCUMENT_NOT_FOUND,
            f"no open document {wanted!r}",
            hint="Use an id or unique title from list_documents.",
            details={"open": open_ids},
        )

    def _resolved(self, doc_id: str) -> Resolved:
        entry = self._entries[doc_id]
        return Resolved(entry.id, entry.backend, entry.key)
