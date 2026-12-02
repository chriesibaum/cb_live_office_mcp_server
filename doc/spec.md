# Chriesibaum's Live Office MCP Server — Specification

| | |
|---|---|
| **Status** | Draft v0.4 |
| **Name** | Chriesibaum's live office MCP server — package `cb_live_office_mcp_server`, CLI `cb-live-office` |
| **License** | Apache-2.0 |
| **Last updated** | 2026-11-30 |

---

## 1. Purpose

An MCP server that lets an AI agent (e.g. Claude Code) **edit a document that is open in a word processor at the same time a human is editing it**. The agent's changes appear live in the user's editor, ideally as tracked changes, without saving, reloading, or overwriting the user's work.

The core idea: there is only one copy of the truth — the document held in memory by the running word processor. The agent never touches the file on disk; it drives the application through its automation API.

## 2. Requirements

### 2.1 Functional

| ID | Requirement | Priority |
|---|---|---|
| F1 | Support **Microsoft Word** | Must |
| F2 | Support **LibreOffice Writer** | Must |
| F3 | **Live co-editing**: agent edits the open document in place; user sees changes immediately and can keep typing elsewhere | Must |
| F4 | Agent can read the document (full text, outline, a range, the user's current selection) | Must |
| F5 | Agent can make edits (replace text, insert/delete paragraphs, replace selection) | Must |
| F6 | Agent edits can be recorded as **tracked changes** so the user can accept/reject them | Must |
| F7 | Agent can read, add and reply to **comments** (comments as a conversation channel; the agent picks up new comments when prompted or via `wait_for_comments`) | Should |
| F8 | Agent can apply paragraph styles (Heading 1, List, …) | Should |
| F9 | Edits must not clobber concurrent user edits (see §5) | Must |
| F10 | Tables, images, footnotes | Could (later) |
| F11 | Agent comments and edits are recognisable as coming from the **agent label** (user-configurable, default **"Calvin & Hobbes"**) by marking them in the content, **without touching any author setting** — see §5.1 | Should |
| F13 | The server **never changes author information**: not the editor's user profile/identity, not document metadata (Author, Last modified by, …), not the author of revisions or comments. **One exception (D37):** on a comment the agent itself creates in LibreOffice, the helper fills Author, Initials and Date with the current profile user and time, the values LibreOffice would assign if the user typed it | Must |
| F12 | Several agent sessions can work at the same time, against the same or different documents, through **one shared daemon** | Must |
| F14 | **Agent cursor**: while the agent edits, the user can see *where* it is working — without changing the document (§5.2) | Must (v1) |
| F15 | **Session overview**: the user can see which agent sessions are connected and what each did last — in the status UI only, never in the document | Should |
| F16 | Agent can **create, change and remove hyperlinks** on document text (§6, Links) | Should |

### 2.2 Non-functional

| ID | Requirement | Priority |
|---|---|---|
| N1 | Runs on **macOS and Windows** (Word + LibreOffice) and **Linux (LibreOffice only)** | Must |
| N2 | Server written in **Python** | Should |
| N3 | Local only — no document content leaves the machine except via the agent itself | Must |
| N4 | A single agent edit is one undo step in the editor | Should |
| N5 | Typical read/edit round-trip < 500 ms on a 50-page document | Should |
| N6 | Never saves the document automatically; saving is the user's action | Must |
| N7 | Supported versions: **current release and newer only** — Microsoft 365 Word desktop (current channel); LibreOffice desktop, current stable branch and newer. **Desktop apps only — no web versions** (Word on the web, LibreOffice Online/Collabora). No support for perpetual Office 2019/2021/2024 or older LibreOffice. Exact minimums are pinned at the spike (§11). | Must |

## 3. Editor access per OS

| | macOS | Windows | Linux |
|---|---|---|---|
| **Word desktop** | Office.js add-in | Office.js add-in | out of scope |
| **LibreOffice** | UNO (in-process extension) | UNO (in-process extension) | UNO (in-process extension) |

See D1 and D2 in §13.

## 4. Architecture

```
┌──────────────┐ MCP  ┌─────────┐
│ Agent A      │◄────►│ shim A  │──┐
└──────────────┘stdio └─────────┘  │  local IPC (Unix socket /
┌──────────────┐ MCP  ┌─────────┐  │  Windows named pipe)
│ Agent B      │◄────►│ shim B  │──┤
└──────────────┘stdio └─────────┘  ▼
                               ┌─────────────────────────────────────────┐
                               │ cb-live-office daemon (Python, asyncio) │
                               │  session registry · per-doc edit queue  │
                               │  tool defs ─► Document service          │
                               │                 │  (addressing, conflict│
                               │                 │   checks, markdown)   │
                               │        ┌────────┴────────┐              │
                               │   WordBackend     LibreOfficeBackend    │
                               └────────┬────────────────┬───────────────┘
                          wss://localhost│                │ line-delimited JSON-RPC over a
                                         │                │ user-only Unix socket (daemon connects)
                                         ▼                ▼
                         ┌────────────────────┐  ┌──────────────────────────────┐
                         │ Office.js add-in   │  │ LibreOffice (soffice)        │
                         │ (task pane, JS)    │  │ ┌──────────────────────────┐ │
                         │ inside Word        │  │ │ cb-live-office extension │ │
                         │ desktop            │  │ │ (Python UNO component,   │ │
                         └────────────────────┘  │ │  in-process helper)      │ │
                                                 │ └────────────┬─────────────┘ │
                                                 │   in-process UNO, main thread│
                                                 │ Writer documents             │
                                                 └──────────────────────────────┘
```

### 4.1 Components

**Shim (`cb-live-office serve`)**
- What the agent launches (`claude mcp add cb-live-office -- cb-live-office serve`). The **only MCP server** the agent sees: a thin stdio server using the official `mcp` Python SDK. It fetches the tool list from the daemon and forwards each call; tools themselves are defined in the daemon.
- On start it connects to the daemon over local IPC; if no daemon is running it starts one (detached) and waits for it.
- Forwards tool calls with a session id; holds no document state. Exits when the agent exits.
- On daemon connection, the shim assigns a random UUID for the session and derives its human-facing name from the MCP client's initialization information (`clientInfo.name`, with `Agent` as a fallback). The daemon does not infer an identity from document author or editor profile. Session names need not be unique; the UUID is authoritative.

**Daemon (Python ≥ 3.12)**
- One per user per machine. Owns all editor connections, so the WSS port is opened once and there is a single connection to the LibreOffice helper.
- IPC: Unix domain socket in the user's runtime dir (macOS/Linux), named pipe (Windows); only the current user can connect.
- **Document registry**: assigns each open document a short id when its editor connects (`w1`, `w2` for Word, `lo1`, … for LibreOffice), stable while the document stays open. Titles/paths are shown for humans; a title is accepted as input only if it is unique, else `AMBIGUOUS`.
- **Session registry**: tracks UUID, human-facing name, shim connection state, and the last action for each agent session. It records only status metadata (tool name, document id, timestamp, and success/conflict result); document content is not stored in the registry. A session is removed on shim disconnect.
- **Per-document edit queue**: edits to one document are serialized across sessions; reads run in parallel. Conflict rules of §5 apply between agents exactly as between agent and user.
- Lifecycle: stays up while any shim or editor is connected; exits after an idle timeout (default 10 min). `cb-live-office daemon status|stop` for manual control. On macOS with Word, `setup` offers a launchd agent that runs it from login with no idle timeout (D47).
- Hosts the Word bridge: an HTTPS + WSS server on `localhost` that serves the add-in's static files and accepts its websocket connection.
- Connects to the LibreOffice helper's socket (§4.1, LibreOffice helper) on start and again lazily whenever a tool needs LibreOffice and no connection is up; a lost connection fails pending calls explicitly and removes that editor's documents from the registry. The daemon never starts or stops LibreOffice.
- Contains all shared logic: addressing, conflict detection, Markdown ⇄ document conversion, tool definitions. Backends stay thin.

**Office.js add-in (Word)**
- Task pane add-in, loaded into Word via a sideloaded manifest.
- **The add-in only runs while its task pane is open.** A document whose pane is closed is simply *not connected*: it doesn't appear in `list_documents`, and tools return `NO_EDITOR_CONNECTED` with a hint to open the pane. The add-in never auto-opens via a setting stored in the document.
- Written in **TypeScript**, built once into static files that ship inside the Python package and are served by the daemon.
- On open, connects to `wss://localhost:<port>` with a pairing token, then executes commands it receives (`Word.run(...)` batches) and returns results.
- Task pane status UI: connection state, **agent cursor** (§5.2), and the **session overview** (F15): connected agent sessions with their last action.
- Because only current Word is supported (N7), the add-in may require the newest generally available WordApi set and use it freely (track changes, comments, paragraph IDs). The add-in checks `Office.context.requirements.isSetSupported` on load and reports a clear "Word too old" error otherwise.

**LibreOffice helper (in-process extension)**
- A small Python UNO component shipped as a LibreOffice extension (`cb-live-office.oxt`, built into the Python package). It runs **inside `soffice`** on LibreOffice's own Python and uses in-process UNO (`uno.getComponentContext()`); there is no separate helper process and no UNO network socket (D3, S2).
- Why in-process: on macOS, LibreOffice's bundled Python binaries carry a parent launch constraint (parent must be `soffice`, signing id `org.libreoffice.script`); started by any other process they are killed with "Launch Constraint Violation" (S2, LO 26.2.0.3). Running inside soffice also avoids the unauthenticated loopback UNO port.
- Started by a job on `OnStartApp` (`Jobs.xcu`), so a normally launched LibreOffice is ready without command-line flags. It starts one background listener thread and returns immediately.
- Transport: line-delimited JSON-RPC 2.0 over a Unix domain socket in the user's runtime dir (directory `0700`, socket `0600`); the helper listens, the daemon connects (§4.1, Daemon). The first exchange is a `hello` with helper and protocol version; on a mismatch the daemon reports that `cb-live-office setup` must update the extension. Windows transport (AF_UNIX in LO's Python, else a named pipe, else `127.0.0.1` TCP with a per-start token in a user-only file) is decided in C1/C3.
- **Threading:** the listener thread never calls UNO directly. Each request is marshalled to soffice's main (VCL) thread through `com.sun.star.awt.AsyncCallback` and the listener waits for the result; no reply within the timeout → `EDITOR_BUSY`. Calls made from the listener thread deadlocked in S2 (`storeToURL`); main-thread dispatch costs about 15–35 ms per call.
- Thin by design: document discovery (`Desktop.getComponents()`), paragraph reads, search, edits, comments, revisions and undo contexts. Addressing, conflict rules and Markdown live in the daemon (§4.1, Daemon).
- Shows the agent cursor and current action in LibreOffice's **status bar** via the frame's status indicator (`XStatusIndicator`) — no document change. LibreOffice has no task pane; the session overview is available through `cb-live-office status`.
- Installed per user by `cb-live-office setup` with `unopkg add` after asking the user (D20). Installing an extension changes the LibreOffice profile's extension list, not author information (F13 untouched). LibreOffice must be restarted once after installation. Without the extension, LibreOffice documents are simply not connected (`NO_EDITOR_CONNECTED` with a setup hint).
- Supported installs: distro packages and official .deb/.rpm/.dmg/.msi with the Python script provider (Linux: e.g. `libreoffice-script-provider-python`). **Flatpak and Snap are unsupported in v1**; setup detects them and says so.

### 4.2 Backend interface

Both backends implement the same interface (sketch):

```python
class Backend(Protocol):
    async def list_documents(self) -> list[DocInfo]: ...
    async def get_paragraphs(self, doc: str, start: int = 0, end: int | None = None) -> list[Para]: ...
    async def get_selection(self, doc: str) -> Selection: ...
    async def replace_range(self, doc: str, target: Target, new: Content) -> EditResult: ...
    async def insert(self, doc: str, anchor: Target, where: Literal["before","after"], new: Content) -> EditResult: ...
    async def delete_range(self, doc: str, target: ParagraphTarget | ParagraphRangeTarget) -> EditResult: ...
    async def set_style(self, doc: str, target: ParagraphTarget | ParagraphRangeTarget, style: str) -> EditResult: ...
    async def get_track_changes(self, doc: str) -> bool: ...
    async def list_comments(self, doc: str) -> list[Comment]: ...
    async def add_comment(self, doc: str, target: Target | None, text: str, reply_to: str | None = None) -> Comment: ...
    async def resolve_comment(self, doc: str, comment_id: str, resolved: bool = True) -> Comment: ...
    async def set_link(self, doc: str, target: TextTarget | SelectionTarget, url: str | None, expect_url: str | None = None, *, track: bool = True, marker: EditMarker | None = None) -> EditResult: ...
    def capabilities(self) -> set[str]: ...
```

`Para` = `{index, id?, style, level, text, hash}`. `level` is the editor's outline level (1–9 = heading, 0 = body text): Word `styleBuiltIn` for built-in headings, else `outlineLevel`; Writer `OutlineLevel`. Localized and custom heading styles therefore count (B1). `text` is the paragraph as the user currently sees it: tracked insertions included, **tracked deletions omitted**; `hash` is computed over that text. Text targets match only this visible text (D35). In LibreOffice, `getString()` and `findAll` include tracked deletions (S2), so the helper walks text portions and drops matches inside deletions. In Word, `Paragraph.text`, `Range.text` and search include tracked deletions too (A10, Word 16.115), so the pane removes each deletion reported by `body.getTrackedChanges()` from the paragraph text and maps matches back to `Paragraph.text` before searching (D38). In both editors an edit that would span a tracked deletion, field, footnote or (Writer) comment anchor fails with `UNSUPPORTED` instead of guessing.

`Target` is a typed union:

```text
{type: "text", text: string, occurrence?: integer, within_paragraph?: integer}
{type: "paragraph", paragraph: integer, expect_hash: string, id?: string}
{type: "selection"}
{type: "paragraph_range", start: integer, end: integer, expect_hashes: map[integer, string]}
```

`occurrence` is 1-based and refers to matches in document order. `within_paragraph` constrains a text target to one paragraph index. A supplied paragraph `id` is binding: it must resolve to a paragraph whose visible text matches `expect_hash`, even if that paragraph moved. Otherwise the server returns `CONFLICT_CHANGED` without writing. Only targets without an id use index plus hash; these cannot distinguish identical text at the same index. In both editors an id follows the paragraph mark: after Enter at the end of a paragraph the old id can name a different paragraph, requiring a fresh read (S3, D36).

## 5. Concurrency and addressing (the hard part)

The user is typing while the agent works, so **character offsets and paragraph indices go stale between the agent's read and its edit.** Rules:

1. **Text-anchored edits (primary).** Edits name the text they change, like Claude's own Edit tool: `replace_text(old="...", new="...")`. The server finds `old` in the live document **at edit time** and interprets it as `{type: "text", text: old, occurrence?: n, within_paragraph?: index}`. If `occurrence` or `within_paragraph` narrows the target, it must yield exactly one match. No match → error `CONFLICT_NOT_FOUND`; several matches → `AMBIGUOUS`. The agent then re-reads.
2. **Paragraph targets with a version check.** When targeting a paragraph (`{paragraph: 12, expect_hash: "a1b2"}`), the server re-reads it and refuses the edit if the hash changed (`CONFLICT_CHANGED`). Where a stable paragraph ID exists (Office.js `uniqueLocalId`; in Writer, an ID the in-process helper keeps per paragraph object), it locates the paragraph ahead of the index, but the hash check still decides (§4.2, D36).
3. **Selection targets.** `replace_selection` acts on whatever the user has selected *right now*; the response includes the text that was replaced so the agent can confirm "Right now" is when the queued edit runs. The selection must lie within one paragraph; a selected paragraph mark is kept. Nothing selected → `CONFLICT_NOT_FOUND`.
4. **One undo step per successful edit (N4).** Office.js: within one `Word.run`, all preconditions are checked before the edit and marker are sent in one write `context.sync()`. Word groups undo by sync, not by `Word.run` (S1, D33). A failed write sync is not a rollback: it returns `EDIT_OUTCOME_UNKNOWN`. If the write sync succeeds but obtaining the result fails, the pane returns `EDIT_APPLIED_RESULT_UNAVAILABLE`; do not repeat the edit. UNO: one undo action via `XUndoManager.enterUndoContext`/`leaveUndoContext` around the edit and its marker comment (S2: one `undo()` removes text change, marker and all revisions).
5. **No locking.** We never block the user. Conflicts are detected and reported, never resolved silently.
6. **Tracking is the user's switch.** Track changes is a document-wide setting in both editors, so the agent never toggles it. An edit with `track=true` (default) on a document where tracking is off fails with `TRACKING_OFF`; the agent asks the user to turn tracking on, or to allow an untracked edit (`track=false`).
7. **Shared undo stack (known behaviour).** Agent and user share the editor's single undo history: the user's Ctrl+Z may undo the agent's last edit. Each agent edit is one undo step (N4), so this is predictable; no workaround is planned.

### 5.1 Author identity and agent label

**Rule (F13): author information is never touched.** The server does not change the editor's user profile or signed-in identity, document properties (Author, Last modified by, …), or the author field of revisions and comments. Whatever author the editor assigns by itself stays as it is — normally the human user.

**Exception (D37), LibreOffice only:** UNO-inserted comments get no author and no date (S2), unlike comments the user types. On comments the **agent creates** (new comments, replies, `edited` markers), the helper therefore sets `Author`, `Initials` and `DateTimeValue` to the current LibreOffice profile user (read-only from `/org.openoffice.UserProfile/Data`) and the current time, at insertion, inside the same undo step. It never writes these fields on any other comment, never changes the profile, document properties or revision authors, and Word needs no exception because it assigns comment authors itself.

Agent work is made recognisable **in the content only**, identically in Word and LibreOffice (config key `agent_label`, **user-configurable**, default `"Calvin & Hobbes"`; examples below use the default):
- **Comments** written by the agent start with `[Calvin & Hobbes]`.
- **Edits** are tracked changes (author = whoever the editor says). By default, the agent adds a short comment `[Calvin & Hobbes] edited` on each edit (config `mark_edits = comment | none`, **default `comment`**), so agent changes stay distinguishable in the review pane. This comment is an editor comment and is not document metadata or author information.

### 5.2 Agent cursor

While an edit is queued or running, the user sees where the agent is working.

**Hard rule:** the agent cursor must not change the document — no content, formatting, content controls, bookmarks, tracked changes, undo entries, "modified" flag, and it never moves the user's own cursor or selection.

| | Shows | How |
|---|---|---|
| **Word** | Task pane: "Calvin & Hobbes is editing: *Heading › first words of paragraph…*" with a **Jump to** button (selects the range only when the user clicks) | Office.js, task pane only |
| **LibreOffice** | Status bar: "Calvin & Hobbes is editing: *Heading › first words…*" | `XStatusIndicator` on the document frame |

Optional in-document visual (e.g. temporary highlight): only if the spike proves an API that meets the hard rule above in that editor; otherwise not done. The cursor clears when the edit finishes or after 5 s idle.

## 6. MCP tools (v1)

All tools take an optional `document` (daemon id like `w1`/`lo1`, or a unique title). If omitted, the server uses the document most recently reported as active by an editor. A document remains in the active-document registry only while its task pane/open editor connection remains active. If the editor reports no active document, tools return `DOCUMENT_NOT_FOUND`. All edit tools take `track` (default `true`; see §5 rule 6).

### Read
| Tool | Description |
|---|---|
| `list_documents` | Open documents across connected editors: id, title, editor, track-changes state |
| `get_outline` | Headings with level and paragraph index |
| `read` | Paragraphs `start..end` (or the section under a heading) as Markdown-ish text with paragraph numbers and hashes |
| `get_selection` | The user's current selection: text, paragraph range, surrounding context |
| `find` | Search text; returns matches with paragraph index and context |

### Edit
| Tool | Description |
|---|---|
| `replace_text` | `old` → `new`, text-anchored (§5, rule 1) |
| `replace_selection` | Replace the user's current selection |
| `insert_paragraphs` | Insert Markdown content before/after an anchor (heading, paragraph, or text) |
| `delete_paragraphs` | Delete one paragraph or a range (with hash check) |
| `set_style` | Apply a named paragraph style to one paragraph or a range |
| `set_link` | Add, change or remove a hyperlink on existing text (`url: null` removes it) |

### Review
| Tool | Description |
|---|---|
| `get_track_changes` | Read whether revision tracking is on (read-only; the agent never toggles it, §5 rule 6) |
| `list_comments` | Comments with author, anchor text, replies, resolved flag |
| `add_comment` | New comment on a text anchor, or a reply to an existing comment |
| `resolve_comment` | Mark a comment resolved (or reopen it) |
| `wait_for_comments` | Block until a new comment that mentions the agent label (e.g. `@Calvin & Hobbes`) appears, or timeout (default 5 min); returns the new comments. Implemented by the daemon polling the editors. |

Accepting/rejecting revisions is deliberately **not** exposed in v1 — that's the human's decision.

### Content format
Inserted content is a small Markdown subset (decided, D13): paragraphs, `#`–`######` headings → Heading 1–6, `-`/`1.` lists, `**bold**`, `*italic*`. Mapped to the document's own styles so the user's template is respected.

Details (B4, D39): one line per paragraph, blank lines skipped. Bullets `-`, `*`, `+`; numbers `1.` or `1)` (the number itself is ignored); nesting follows indentation, up to level 9. Each `*` run toggles formats: `*` italic, `**` bold, `***` both; it switches a format on only before a non-space character and off only after one; runs of four or more, and formats never switched off, stay text. `\` escapes ASCII punctuation; `\n`, `\r`, `\v` are line breaks inside a paragraph. `read` renders paragraphs in the same subset (list items indented four spaces per level, numbers counted within the read), so its text after the bar is valid content. Text targets and hashes use the plain visible text, without markup.

Insertion (B5, D40): `insert_paragraphs` anchors on `text` (as `replace_text`), `heading` (index or exact text; the daemon turns it into index + hash) or `paragraph` + `expect_hash`, resolved when the edit runs. Headings get the built-in Heading N, list items the editor's own lists (Word: a new list per run of list items, `List Paragraph`; Writer: list styles `List 1` / `Numbering 123`, numbering restarted per list), body text the anchor's style if the anchor is body text, else Normal / Default Paragraph Style. Line breaks are `\v` in Word and a line break in Writer. `read` reports bold and italic relative to the paragraph style (Word: direct `w:b`/`w:i` from the paragraph's OOXML; Writer: effective formats where the style has none), so bold heading styles read as plain heading text.

Paragraph edits (B6, D41): `delete_paragraphs` and `set_style` take `paragraph` + `expect_hash` (+ `id`) or `start`, `end` (inclusive) + `expect_hashes` (one per paragraph); one changed hash rejects the call. A tracked deletion leaves the paragraphs in place, reading as empty, until the user accepts it; deleting every paragraph leaves one empty paragraph. `set_style` takes the style's name (Word: localized name, or an English built-in name such as `Heading 2`; Writer: programmatic or display name); an unknown style gives `CONFLICT_NOT_FOUND` with the document's paragraph styles. Writer cannot track a style change, so there it requires `track=false`.

Comments (B7, D42): `add_comment` anchors on `anchor` (exact text, as `replace_text`'s `old`) or `paragraph` + `expect_hash` (the whole paragraph), resolved when the call runs in the edit queue; it needs no tracking and is one undo step. The server prefixes `[<agent label>] ` unless the text already starts with it, also with `mark_edits = none`. `list_comments` returns top-level comments in document order with `id`, `author`, `text`, `anchor_text` (the editor's anchor text, tracked deletions included), `resolved`, `paragraph` (absent outside the body), `date` and flat `replies` (Writer: replies to replies join the root's thread).

Replies and resolution (B8, D43): `add_comment` with `reply_to` (a comment or reply id) instead of an anchor adds a reply to that thread through the edit queue, one undo step; a reply to a reply joins the root's thread and its `parent_id` is the root. `resolve_comment` sets or clears `resolved` on a top-level comment, one undo step. An unknown id gives `CONFLICT_NOT_FOUND`, a reply's id in `resolve_comment` `UNSUPPORTED` (hint: the root id); an editor without the capability gives `UNSUPPORTED` and writes nothing (D31).

Mentions (B9, D44): `wait_for_comments` snapshots the document's comments and replies, then polls `list_comments` every 2 s outside the edit queue until one mentions `@<agent label>` (case-insensitive) that did not when the wait began: a new comment or reply, or one edited to add the mention. The session's own label counts; the agent's own `[<label>]` comments never do. `timeout` in seconds (default 300, at most 3600); a timeout returns `timed_out: true`, not an error. `EDITOR_BUSY` polls are retried; other errors (document closed, editor gone) end the wait.

Links (L1, D50): `read` renders a hyperlink as `[text](url)` and `insert_paragraphs` accepts the same syntax, so new linked text is created by inserting it. `set_link` works on existing text: target `text` (as `replace_text`'s `old`, with `occurrence` and `within_paragraph`) or `selection`, resolved when the edit runs. With a `url`, the target becomes exactly one link (add, or change a link whose text it equals); with `url: null`, every link inside the target is removed and the text stays. A link only partly inside the target gives `UNSUPPORTED`. Optional `expect_url` guards a change or removal: the target must be one link with that URL, else `CONFLICT_CHANGED`. URLs: `http`, `https`, `mailto` or an internal `#bookmark`; any other scheme gives `INVALID_REQUEST`, in `set_link` and in inserted content. A removal that finds no link gives `CONFLICT_NOT_FOUND`. The result has `old_links`, the URLs of the links in the target before. To change only a link's text, use `replace_text` inside it or over all of it; the link is kept (new text takes the link of the first replaced character). Hashes and text targets ignore link markup; in `read`, a `[` that would open a link and a bracket inside link text are escaped, and where a link and `*` formats start or end together, formats go outside (`**[x](u)**`). Tracking, marker and undo as for other edits; an editor that cannot track the link change requires `track=false`, as `set_style` in Writer: in Writer only adding a link to text without one can be tracked. Word, with track changes on, also adds links only (`UNSUPPORTED` otherwise, nothing written); changing or removing needs track changes off (§7).

### Errors
Word mutations carry a deadline, checked in the pane before queuing writes. If the daemon times out after dispatch, it returns `EDIT_OUTCOME_UNKNOWN`, not a retry instruction. Until the pane finishes that call, further mutations of that document return `EDIT_PENDING` without writing. Reads and other documents are unaffected; reconnecting the same running pane does not bypass the hold. If the pane never answers, the user can close and reopen it; the agent must re-read before deciding whether another edit is needed.
Structured errors: `NO_EDITOR_CONNECTED`, `TRACKING_OFF`, `DOCUMENT_NOT_FOUND`, `CONFLICT_NOT_FOUND`, `CONFLICT_CHANGED`, `AMBIGUOUS`, `UNSUPPORTED` (capability missing in this editor/version), `EDITOR_BUSY` (e.g. modal dialog open).

## 7. Capability matrix (verified in S1–S3 on macOS)

Tested on Word 16.115.2 (WordApi 1.1–1.9) and LibreOffice 26.2.0.3. Evidence: [S1](../spike/s1_word_macos/results/FINDINGS.md), [S2](../spike/s2_writer/README.md), [S3](../spike/s3_evidence/FINDINGS.md). Windows and Linux rows are re-checked in C5/C6.

| Capability | Word (Office.js) | LibreOffice (UNO) |
|---|---|---|
| **Tested minimum** | **WordApi 1.6** required (`uniqueLocalId`, `getTrackedChanges`); WordApi 1.7 optional (critique annotations) | **LibreOffice 26.2** |
| Read text / paragraphs | ✅ visible text: the pane removes tracked deletions, which `Paragraph.text` includes (A10, D38) | ✅ visible text from a portion walk (S2) |
| Current selection | ✅ | ✅ `getCurrentController().getSelection()` |
| Replace / insert / delete | ✅ | ✅ |
| Paragraph styles | ✅ tracked as a `Formatted` change (B6) | ⚠️ `ParaStyleName`, **not tracked**: no revision is recorded (B6, D41), so `set_style` needs `track=false` |
| Read track-changes state | ✅ `changeTrackingMode` | ✅ `RecordChanges` property |
| Edits recorded as revisions | ✅ author and date assigned by Word (S3) | ✅ S2: insert new text after the old, then delete the old (`range.setString(new)` leaves a range that cannot anchor the marker); revisions get the profile author; with tracking on the marker comment is itself recorded as an `Insert` revision. A10 (26.2): the helper deletes first, then inserts after the deletion (a cursor grows over text inserted at its end); `goRight` counts code points, not UTF-16 units; a tracked deletion across a comment's end anchor deletes the comment, so edits never span comment anchors |
| Comments: read/add | ✅ (WordApi 1.4); author and date assigned by Word (S3) | ✅ Annotation text fields. S2: range comments need a cursor selected start→end (search results raise `no SwTextAttr inserted?`); UNO-inserted comments get **no author and no date**, so the helper fills them from the profile for agent comments (D37). S3: `.uno:InsertAnnotation` makes LO fill author and date itself, at the cost of a temporary selection |
| Comment replies / resolve | ✅ S3: `Comment.reply()` nests under the thread, author assigned by Word; `resolved` writable and revertible, other comments unaffected | ✅ S2 (26.2): reply via `ParentName` = parent `Name` (stored as `loext:parent-name`); resolve via `Resolved` (stored as `loext:resolved`), tested independently. Replies get no author/date either (S3) |
| Stable paragraph IDs | ⚠️ S3: `uniqueLocalId` (+ `getParagraphByUniqueLocalId`) survives inserts, deletions and moves before the paragraph, and tracked changes; **follows the paragraph mark**, so after Enter at the end of the paragraph its old id names the new paragraph. Undoing a deletion restores the id. Always verify the hash (D36) | ⚠️ S3: no read-only id (`xml:id` would be written into the document). The in-process helper keeps `SwXParagraph` references as ids. They survive the same cases, including Ctrl+Alt+Up/Down moves, and follow the paragraph mark the same way; lost on cut/paste and on undo of a deletion. B2 (live LO 26.2): with tracking on, Ctrl+Alt+Down is a tracked deletion plus a new paragraph, so the moved paragraph gets a new id. Always verify the hash (D36) |
| Hyperlinks (L1) | ⚠️ L1 (16.115): links are HYPERLINK fields, read from the OOXML field result. Tracking on: `Range.hyperlink` records only an insertion of the text (a reject deletes it) and `""` removes nothing, so a new link is written by rewriting the plain text inside one field via `insertOoxml` (deletion plus insertion; reject and undo restore). Rewriting linked text keeps the old field around it, so changing or removing is refused. Tracking off: `Range.hyperlink` adds, changes and removes (`""`) | ⚠️ L1 (26.2): `HyperLinkURL` character attribute. **Adding** a link is tracked (Format revision; reject removes it). **Removing** records no revision, and rejecting a **changed** link removes it instead of restoring the old URL: both need `track=false`. Reset (`setPropertyToDefault`) before setting, else undo leaves no link. New text is linked after inserting, once per stretch (linking adjacent runs separately left a Format revision that a reject kept) |
| One undo step per edit | ✅ per `context.sync()`: all writes in one final sync (S1: edit and comment in separate syncs needed two undos) | ✅ `XUndoManager` undo context (S2) |
| Agent cursor without document change | ✅ S3: task pane DOM only, no Word API call; **Jump to** selects only on click. Selection, content and formatting (normalized OOXML), `saved`, comments, revisions and undo unchanged | ✅ S3: status bar via `frame.createStatusIndicator()`. Selection, view cursor, content and formatting, modified flag, undo/redo, comments and revisions unchanged |
| In-document cursor visual without document change | ✅ optional: S3 critique annotations (`insertAnnotations`, WordApi 1.7) showed an underline and passed every hard-rule check in one macOS run; re-verify on Windows before relying on it | ❌ no candidate API → omitted |

## 8. Security

- All network listeners bind to `127.0.0.1` only.
- **Word trust boundary (D12): all local users must be trusted.** The websocket checks the browser origin and a random token embedded in the pane page served over loopback. The token rotates on daemon restart; the pane reloads to obtain it. This keeps unrelated browser pages from connecting but does not authenticate an OS account. A Word bridge on a machine with untrusted local users is unsupported. This limitation is specific to the Word bridge, not the user-only shim IPC.
- Office add-ins require HTTPS: use a locally trusted dev certificate (e.g. via `mkcert` or Microsoft's `office-addin-dev-certs`). Certificate setup is a one-time install step.
- LibreOffice does **not** listen on a UNO network socket (no `--accept`, no `ooSetupConnectionURL`). The helper's endpoint is a Unix socket only the current user can open (directory `0700`, socket `0600`); it exposes the same document operations as the daemon, so it gets the same protection as the daemon's IPC. The Windows transport must give equivalent user-only access (C1/C3).
- Server never writes files and never calls save.
- Server never modifies author information (F13): no user-profile or identity changes, no document-property writes. Only exception: author/initials/date of comments the agent creates in LibreOffice (D37).

## 9. Installation & setup (target UX)

1. `pipx install cb_live_office_mcp_server` (or `uv tool install cb_live_office_mcp_server`).
2. `cb-live-office setup` — creates the localhost certificate, detects LibreOffice and its Python script provider, and (after asking) installs or updates the `cb-live-office` LibreOffice extension for the current user with `unopkg`. Certificate trust and Word manifest/sideload actions are platform-specific; when automation is unavailable or fails, setup exits with a clear error and platform-specific manual instructions instead of claiming success.
3. Register with the agent: `claude mcp add cb-live-office -- cb-live-office serve` (the shim starts the shared daemon on demand).
4. Word: setup attempts to sideload the add-in (shared-folder catalog on Windows, `wef` folder on macOS) and reports any platform limitation or manual step. No public hosting, no store. Open the task pane in each document to connect.
5. LibreOffice: restart it once after the extension is installed, then just open documents normally.

## 10. Open questions

None at the moment. Q1–Q11 and the review issues are resolved (see §13; Q11 → D37). Remaining unknowns are technical and are answered by the spike (§11, item 1), including localhost certificate trust on macOS/Windows (admin prompt, Word for Mac accepting it).

## 11. Milestones

1. **Spike (de-risk)** — minimal Office.js add-in + websocket echo; minimal in-process LibreOffice helper. Prove: read paragraphs, `replace_text` with tracking, add comment (verify no author/metadata field changes, F13), in both editors on macOS. Pin the exact minimum Word API set and LibreOffice version (N7). Check which agent-cursor visuals are possible without changing the document (§5.2). Fill in the §7 capability matrix.
2. **v0.1** — daemon + shim, read + `replace_text` + track changes, both backends, macOS.
3. **v0.2** — full v1 tool set, comments, styles, Markdown insertion, conflict handling, agent cursor, session overview.
4. **v0.3** — Windows (Word + LibreOffice) and Linux (LibreOffice), `cb-live-office setup`, packaging.
5. **Later** — tables/images/footnotes (F10), web versions (D10).

## 12. Testing

- **Unit:** addressing/conflict logic and Markdown mapping against an in-memory fake backend.
- **Integration (LibreOffice):** run headless `soffice` in CI on Linux/macOS/Windows with a throw-away profile that has the extension installed; drive real documents through the helper socket (the S2 harness, `spike/s2_writer/run_s2.py`, is the starting point).
- **Integration (Word):** harder to automate; script the add-in against Word desktop on macOS and Windows with a manual checklist per release. Concurrency test: simulated user typing while the agent edits the same paragraph → expect `CONFLICT_*`, never lost text.

## 13. Decision log

| # | Decision | Reason |
|---|---|---|
| D1 | Word via Office.js add-in only | One implementation for macOS + Windows; best track-changes/comments API |
| D2 | LibreOffice via UNO | Cross-platform, live, official |
| D3 | UNO code runs **inside soffice** as a Python UNO extension that serves JSON-RPC on a user-only socket (revised after S2; was: separate helper process on LO's Python over loopback UNO) | `uno` isn't importable from arbitrary Pythons on macOS/Windows, and on macOS LO's Python may only be launched by soffice (launch constraint). In-process also removes the unauthenticated UNO port |
| D4 | Text-anchored edits + hash checks, no locks | User keeps typing freely; conflicts are reported, never silently merged |
| D5 | Agent edits tracked by default; no accept/reject tool | Human stays in control of what's kept |
| D6 | Shared per-user daemon + thin stdio shim per agent session (Q1) | One owner for the WSS port and the LibreOffice helper connection; edits to a document serialized across agents |
| D7 | Support current versions and newer only (Q2) | Lets us rely on the newest Word API set and current LibreOffice features; no compatibility layers |
| D8 | Author information is never modified; agent work is labelled in comment text only (Q5) | User requirement: author of Word/LibreOffice files must not be touched; content labels work the same in both editors |
| D9 | Linux: LibreOffice only; Word on Linux out of scope | User requirement |
| D10 | Desktop apps only; no web versions in early stages | User requirement; keeps scope small |
| D11 | Word add-in is sideloaded only; no public hosting or store (Q3) | Keeps everything local (N3); `cb-live-office setup` attempts platform-specific sideloading |
| D12 | Keep zero-click Word pairing; support the bridge only where all local users are trusted | A per-start token and browser origin check require no manual setup, but neither proves the local user's identity |
| D13 | Content format: Markdown subset (Q7) | Enough for v1; tables etc. come with F10 |
| D14 | No COM/AppleScript backends, not even later (Q8) | One Word backend to maintain; interface would still allow it |
| D15 | Agent cursor in v1, shown in task pane / status bar; never changes the document (Q6) | User wants to see where the agent works; hard rule protects the document |
| D16 | Session overview in status UI only, nothing written into the document (Q9) | Keeps documents clean |
| D17 | `mark_edits` on by default (Q10) | Makes agent edits visibly distinguishable from human edits; the user can disable comment marking |
| D18 | Agent never toggles track changes; edit on an untracked document fails with `TRACKING_OFF` | Tracking is document-wide; toggling would track the user's typing and modify the document |
| D19 | Word document whose task pane is closed = not connected; no auto-open setting in the document | Auto-open would store a setting in the document |
| D20 | `setup` installs the helper extension into the user's LO profile with `unopkg` (with confirmation); no UNO socket, no `start-libreoffice` launcher (revised after S2) | A normally started LibreOffice loads the helper via its `OnStartApp` job; not author data |
| D21 | Comments reach the agent by pull + `wait_for_comments` | MCP has no reliable push to the agent |
| D22 | Shared undo stack accepted and documented | No API to separate stacks; one step per agent edit keeps it predictable |
| D23 | Daemon-assigned document ids (`w1`, `lo1`) | Unsaved and same-named documents need unambiguous ids |
| D24 | Flatpak/Snap LibreOffice unsupported in v1 | Sandbox blocks the helper; keeps scope small |
| D25 | Word add-in in TypeScript, shipped as static files in the Python package | Typed Office.js API; single install |
| D26 | Agent label user-configurable, default "Calvin & Hobbes" | User choice |
| D27 | Name: Chriesibaum's live office MCP server (`cb_live_office_mcp_server`); license Apache-2.0 | User choice |
| D28 | Each shim gets a random UUID and derives its human-facing name from MCP `clientInfo.name` | Provides stable session identity without relying on document authors or editor profiles |
| D29 | `document` defaults to the most recently active connected document | Gives predictable behavior without requiring document IDs for common single-document use |
| D30 | Typed text, paragraph, selection, and paragraph-range targets | Makes anchoring and hash checks explicit and implementation-independent |
| D31 | Comment reply/resolve tools remain in v1 and return `UNSUPPORTED` when unavailable | Preserves a consistent API while allowing verified backend capabilities to differ |
| D32 | Setup fails clearly on certificate or sideload automation failures | Avoids false success and gives platform-specific manual recovery steps |
| D33 | Word edit tools send all writes (edit + marker comment) in one final `context.sync()` | S1 (Word 16.115, macOS): undo groups per sync, not per `Word.run`; separate syncs needed two undos |
| D34 | The LibreOffice helper runs every UNO call on soffice's main thread via `AsyncCallback`; timeout → `EDITOR_BUSY` | S2: calls from the listener thread can deadlock (`storeToURL`); cost ~15–35 ms per call, within N5 |
| D35 | Reads, hashes and text matching use the visible text: tracked deletions omitted, tracked insertions included | Matches what the user sees; S2 showed LO's `getString()`/`findAll` include deleted text, which would make agents match or rewrite text the user already deleted |
| D36 | A supplied paragraph id and `expect_hash` must both match; use index + hash only without an id | S3: the id follows the paragraph mark, so a split can require a re-read. Falling back after an id disappears could edit an identical neighbor instead. |
| D37 | (Q11) For comments the agent creates in LibreOffice, the helper sets Author, Initials and Date to the current profile user and time; nothing else author-related is written | UNO leaves them empty (S2), so agent comments would show no author; copying the profile values matches a comment the user typed. Chosen over the `.uno:InsertAnnotation` dispatch, which would briefly move the user's selection |
| D38 | (A10) In Word, visible text = `Paragraph.text` minus the tracked deletions from `body.getTrackedChanges()`, each located by a range from the paragraph start; a deletion is removed only where the paragraph text holds it | Live Word 16.115: `Paragraph.text`, `Range.text` and search include deleted text (a word, a sentence, a paragraph), so agents read and edited text the user had deleted. The positional check keeps the pane safe if Word ever leaves deletions out |
| D40 | (B5) Inserts use the editors' built-in heading styles and list objects, not direct formatting or HTML/OOXML import; Writer sets character attributes on the collapsed cursor before inserting the text | Respects the user's template. Live LO 26.2: formatting text after inserting it records `Format` revisions over the insertion; `setPropertyToDefault` cannot remove numbering a new paragraph copied from a list item, so non-list paragraphs then get their style's numbering and outline level directly. Live Word 16.115: setting a paragraph style removes the paragraph from its list, and `listItem` of a non-list paragraph fails (ItemNotFound), so the pane sets the style before any list call; a failed batch is not rolled back. With tracking on, Word records bold/italic set on inserted text as format changes (`w:rPrChange`), whose old properties reads ignore |
| D41 | (B6) Writer: a deletion runs from the end of the paragraph before the range; paragraphs that start inside a tracked deletion are found from `getRedlines()`; `set_style` refuses `track=true`; agent point comments get a `Name` | Live LO 26.2: deleting from a paragraph's start through the next paragraph's start gave that paragraph the deleted one's style; a deletion over several paragraphs has Redline portions only where it starts and ends, so the portion walk showed the middle paragraphs; a `ParaStyleName` write records no revision, and `XRedline.makeRedline` gives one with a foreign author that rejecting does not undo; point comments have an empty `Name`, so the marker had no id. Word 16.115: a tracked deletion of whole paragraphs reports its text with the marks (`\r`), so the pane drops a trailing mark before matching it in `Paragraph.text`; deleting through the last paragraph removes it, so Writer does the same |
| D42 | (B7) Comment ids are Word's `Comment.id` and Writer's annotation `Name` (the helper names its point comments; an unnamed user comment gets a helper-held `lc<n>`, nothing written); a Writer text anchor may span other comments' anchors | One id per comment across list and add, without writing to user comments; overlapping comments are normal, and only deletions across an anchor lose comments (A10) |
| D43 | (B8) Word replies go on the thread's top-level comment (`Comment.reply`); Writer sets `ParentName` to the comment replied to and places the reply as a point comment at the end of its anchor; Writer lists a thread's replies by date; only top-level comments resolve | Word nests replies under top-level comments only and has no `resolved` on replies (S3); live LO 26.2 enumerates a point reply before an earlier range reply, so field order is not thread order; an unnamed Writer comment cannot take replies, because naming it would write to a user comment (D42) |
| D44 | (B9) `wait_for_comments` polls in the daemon through `list_comments`, comparing comment ids and mention state with a snapshot taken when the wait starts | Needs no editor-side change or push channel (D21); works the same for Word and Writer; a mention already there would wake every wait at once |
| D45 | (B10) The daemon owns the agent cursor (`CursorBoard`): one line per document (running edit, else the oldest queued), located by ordinary reads in a background task, latest state wins, cleared on completion or 5 s after the shown state last changed. Word shows it in the pane DOM; Writer in the frame's `XStatusIndicator`, which the helper also clears when the daemon disconnects | The cursor never delays or fails an edit and needs no document access beyond reads; one owner for both editors' idle rule |
| D46 | (B11) The daemon pushes the session overview (UUID, name, last action: tool, daemon document id, timestamp, result and `success`/`conflict`/`error`) to the Word pane as a one-way `sessions` message with a sequence number on connect, disconnect and every tool call; `cb-live-office status` reads it with editors and documents. A `document` argument that names no open document is recorded as none | No pane round trip, so a hung pane never delays the daemon; only ids reach the registry, never titles or text |
| D47 | (C4) macOS: `setup` (after asking, only when Word is installed) writes `~/Library/LaunchAgents/com.chriesibaum.cb-live-office.plist`: the installed interpreter runs `daemon run --idle-timeout 0` with `RunAtLoad`, `KeepAlive` (30 s throttle), the runtime dir pinned and the log in `~/Library/Logs/cb-live-office.log`. A changed plist is reloaded without asking | Word loads the pane from the daemon, so an idle-exited or not-yet-started daemon fails the pane with Word's generic error. `KeepAlive` also restarts it after `daemon stop` and picks up once a shim-started daemon releases the lock |
| D48 | (C4) `setup --uninstall` lists what setup left, asks once, then removes the launchd agent, stops the daemon, removes the LibreOffice extension (headless ExtensionManager, like install; refused while LibreOffice runs), the `wef` manifest, every cb-live-office CA in the login keychain, the config dir and the log. Failed steps print manual steps and the rest still run; the config dir is kept while a CA remains. The package itself is left to pipx/uv | Undoes every system change setup makes without leaving a trusted CA behind |
| D49 | (v0.2 gate) Each daemon→helper request carries a `deadline` (epoch seconds, now + call timeout). The helper never starts a request after `deadline − 0.5 s` and drops a main-thread call it gave up on, answering `EDITOR_BUSY` | Live LO 26.2: requests that timed out behind a modal dialog, or queued behind it on the connection, ran when the dialog closed, so an edit reported as `EDITOR_BUSY` still landed |
| D39 | (B4) `*` runs toggle formats instead of CommonMark's nesting rules; `read` escapes a `*` or `\` only where it would read as markup | Formats from an editor can overlap inside a word, which nested emphasis cannot express; toggles make every read round-trip exactly. Minimal escaping keeps ordinary text (`2 * 3`, `C:\Users`) unchanged in reads |
| D50 | (L1) One edit tool, `set_link`, for add/change/remove on existing text; creation goes through `[text](url)` in `insert_paragraphs`; only `http`, `https`, `mailto` and `#bookmark` URLs | One tool covers the whole life cycle without a link id the editors do not provide; Markdown keeps `read` and insert round-tripping (D39); other schemes (`file:`, `javascript:`) could run something when the user clicks |
