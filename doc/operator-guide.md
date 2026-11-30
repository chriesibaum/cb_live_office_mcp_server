# Operator guide

How to install, run and recover cb-live-office. macOS only for now; Windows and Linux are not supported yet.

## Tested minimums

| Component | Minimum | Tested |
|---|---|---|
| macOS | — | 27.2 |
| Microsoft 365 Word for Mac, current channel | WordApi 1.6 (older Word: the pane shows "too old") | 16.115.2 |
| LibreOffice, with its bundled Python | 26.2 | 26.2.0.3 |
| Python | 3.12 | 3.12, 3.14 |

Perpetual Office (2019/2021/2024), Word on the web and LibreOffice Online are not supported. Qualify a new Word build with `tests/manual/word_c6_qualify.py` (checklist below).

## Install

1. `pipx install cb_live_office_mcp_server` (or `uv tool install cb_live_office_mcp_server`).
2. `cb-live-office setup`. It asks before each change: it trusts the localhost certificate in the login keychain, sideloads the Word add-in, installs the LibreOffice extension and adds a login item that keeps the daemon running.
3. Register with the agent: `claude mcp add -s user cb-live-office -- cb-live-office serve`.
4. Word: restart Word, open a document, then choose **Home › Add-ins › More Add-ins › My Add-ins › Developer Add-ins › CB Live Office**. After that, until Word quits, the **CB Live Office** button on the Home tab opens the pane in other documents. Each document needs its own open pane.
5. LibreOffice: restart it once, then open documents normally.

`cb-live-office status` shows connected editors, documents and agent sessions. `cb-live-office setup --uninstall` removes everything setup added.

## Commands

| Command | What it does |
|---|---|
| `cb-live-office setup [-y]` | Install certificate, Word add-in, LibreOffice extension and login item. `-y` answers yes to every question. |
| `cb-live-office setup --uninstall` | Remove everything setup added. |
| `cb-live-office status [--json]` | Connected editors, open documents and agent sessions. |
| `cb-live-office serve [--agent-label LABEL] [--mark-edits comment\|none]` | The stdio MCP server the agent launches. Starts the daemon if needed. |
| `cb-live-office daemon run [--idle-timeout SECONDS]` | Run the daemon in the foreground (for debugging; 0 = never exit). |
| `cb-live-office daemon status [--json]` | Whether the daemon runs and who is connected. |
| `cb-live-office daemon stop` | Stop the daemon; the login item restarts it. |
| `cb-live-office dev-writer-setup [--build-only]` | Interim: build the LibreOffice extension and install it. |
| `cb-live-office --version` | Print the version. |

Environment: `CB_LIVE_OFFICE_AGENT_LABEL`, `CB_LIVE_OFFICE_MARK_EDITS`, `CB_LIVE_OFFICE_IDLE_TIMEOUT`, `CB_LIVE_OFFICE_WORD_PORT` (default 47830).

## Agent tools

| Tool | Purpose |
|---|---|
| `list_documents` | Open documents, editor, tracking state, active one. Call first. |
| `get_outline` | Headings with index, level and section end. |
| `read` | Paragraphs (range or one heading's section) as Markdown or JSON, with index and hash. |
| `find` | Search visible text; matches with context and heading. |
| `get_selection` | The user's current selection or cursor. |
| `get_track_changes` | Whether tracking is on (read-only). |
| `replace_text` | Replace exact text within one paragraph. |
| `replace_selection` | Replace the user's selected text. |
| `insert_paragraphs` | Insert Markdown paragraphs before/after an anchor. |
| `delete_paragraphs` | Delete paragraphs, checked by hash. |
| `set_style` | Apply a paragraph style. |
| `set_link` | Add, change or remove a link on existing text. With tracking on, only adding a link. |
| `list_comments` | Comments and replies. |
| `add_comment` | Comment on text or a paragraph, or reply in a thread. |
| `resolve_comment` | Resolve or reopen a comment. |
| `wait_for_comments` | Wait for a comment mentioning `@<agent label>`. |

## Example workflow

1. Open `report.docx` in Word, open the **CB Live Office** pane and turn on Track Changes.
2. In Claude Code: *"Tighten the Summary section of the open report and add a Risks section after it."*
3. The agent calls `list_documents`, `get_outline`, then `read(heading="Summary")`.
4. It edits with `replace_text` and `insert_paragraphs(heading="Summary", position="after", content="## Risks\n- ...")`. Each edit appears as a tracked change with an `[Calvin & Hobbes] edited` comment. You keep typing elsewhere meanwhile.
5. You review: accept or reject the tracked changes. For more work, add a comment such as *"@Calvin & Hobbes shorten this"* on a paragraph; an agent waiting in `wait_for_comments` picks it up, edits, replies with `add_comment(reply_to=...)` and calls `resolve_comment`.
6. Save the document yourself.

## Working with an agent

- **Saving is yours.** The server never saves and never writes the document file. Agent edits stay in the open, unsaved document until you save it. If you close without saving, they are gone.
- **Tracking is yours.** The agent never switches Track Changes. With tracking off, edits fail with `TRACKING_OFF` until you turn tracking on, or allow an untracked edit (`track=false`).
- **Type freely.** You can keep typing while the agent edits. An agent edit checks its target when it runs: if you changed that text, the edit fails with a conflict, your typing stays and the agent reads again.
- **Attribution.** Changes and comments carry your own author name, as if you had made them. Word uses the signed-in Microsoft account's name, which can differ from the user name in its settings. Each agent edit gets a `[Calvin & Hobbes] edited` comment unless `serve` runs with `--mark-edits none`; `--agent-label` changes the label. In LibreOffice, set a user name in **LibreOffice › Settings › LibreOffice › User Data**; without one, the marker has no author.
- **Shared undo stack.** You and the agent share the editor's single undo history. Cmd+Z undoes the last step, whether it was yours or the agent's. Each agent edit, including its marker, is one step. Redo works the same way. While an agent is working, accept or reject its tracked changes instead of using Cmd+Z, which may undo the wrong step.

## Setup recovery

| Symptom | Fix |
|---|---|
| Word pane shows a generic error or stays blank | The daemon is not running. Check `cb-live-office daemon status`; rerun `cb-live-office setup` to restore the login item. Log: `~/Library/Logs/cb-live-office.log`. |
| Word warns about the certificate, or the pane cannot load after renewal | Rerun `cb-live-office setup`, then `cb-live-office daemon stop` (the login item restarts it with the new certificate) and reopen the pane. |
| CB Live Office missing from Add-ins | Rerun `cb-live-office setup`, then quit and restart Word. |
| Pane says Word is too old | Update Word (**Help › Check for Updates**), current channel. |
| Tools return `NO_EDITOR_CONNECTED` for Word | Open the pane in that document. After closing and reopening the pane, the document gets a new id; the agent calls `list_documents` again. |
| Tools return `NO_EDITOR_CONNECTED` for LibreOffice, or a version mismatch | Rerun `cb-live-office setup`, then restart LibreOffice. |
| `EDITOR_BUSY` | Close any open dialog in the editor and retry. |
| Port 47830 in use | Stop the other program, or rerun setup with `CB_LIVE_OFFICE_WORD_PORT=<port> cb-live-office setup` (the add-in and login item both use it). |
| Anything else | `cb-live-office setup --uninstall`, then install again. |

## Word qualification checklist

Run on each new Word build, with `cb-live-office setup` done and the daemon running:

```
uv run python tests/manual/word_c6_qualify.py
```

Open a new blank document and its pane, then follow the prompts. The script uses the installed daemon and prints the Word, macOS and daemon versions to record above. It checks:

1. **Concurrent typing:** scripted and real typing during agent edits; every keystroke is kept, and a changed target gives a conflict.
2. **Shared undo:** one Cmd+Z removes an agent edit and its marker, the next removes your typing, redo restores both, and a multi-paragraph insert is one step.
3. **Tracking off:** `TRACKING_OFF` with nothing written, `track=false` edits leave the switch off, and `get_track_changes` follows your switch.
4. **Pane close/reopen:** `NO_EDITOR_CONNECTED` with a hint, document settings unchanged, and reconnection under a new id.
5. **Native attribution and no save:** comment and revision authors are Word's user, your user name is unchanged, and the document is never saved.
