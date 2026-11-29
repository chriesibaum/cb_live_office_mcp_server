"""B10 live check in Word: the agent cursor in the task pane changes nothing in the document.

Same setup as word_b8_live.py: a daemon in this process with only the Word
bridge waits for a task pane, writes a small document through AppleScript
(test scaffolding only, D14), then reproduces S3's no-document-change checks
with the product pane: selection, text, styles and runs, comments, tracked
changes, tracking switch and `saved` stay unchanged while the cursor is shown
and cleared, and one undo after show/clear still reverts the preceding edit.
Then the visible part: the cursor during a held edit, clearing after 5 s idle,
and **Jump to**, which must be the only thing that moves the selection.
Prints one line per check.

Run (macOS, after `cb-live-office dev-word-setup`; stop any running daemon first):
    CB_LIVE_OFFICE_WRITER=0 uv run python tests/manual/word_b10_live.py
then open a new blank Word document and the cb-live-office task pane. The
script overwrites that document's text, so use a throw-away document.
Not collected by pytest.
"""

import asyncio
import subprocess
import sys
import tempfile
from pathlib import Path

from cb_live_office_mcp_server.certs import default_cert_paths
from cb_live_office_mcp_server.cursor import CursorState, location_of
from cb_live_office_mcp_server.daemon import Daemon
from cb_live_office_mcp_server.errors import OfficeError
from cb_live_office_mcp_server.ipc import RuntimePaths
from cb_live_office_mcp_server.model import AgentSettings, ParagraphTarget
from cb_live_office_mcp_server.word import WordBackend

TEXTS = ["Guide", "Welcome to the guide.", "Setup", "Run the installer and follow every prompt it shows.", "Restart."]
results = []


def osa(script: str) -> str:
    r = subprocess.run(["osascript", "-e", f'tell application "Microsoft Word"\n{script}\nend tell'],
                       capture_output=True, text=True, timeout=30)
    if r.returncode:
        raise RuntimeError(f"osascript: {r.stderr.strip()} ({script})")
    return r.stdout.strip()


def check(name, ok, detail=""):
    results.append(ok)
    print(f"{'PASS' if ok else 'FAIL'}  {name}{'  -- ' + str(detail) if detail else ''}", flush=True)


async def main():
    paths = RuntimePaths(Path(tempfile.mkdtemp(prefix="cblo-w-", dir="/tmp")))
    backend = WordBackend(default_cert_paths())
    daemon = Daemon(paths, [backend], idle_timeout=0)
    await daemon.start()
    tools = daemon.tools
    print("daemon up on 127.0.0.1:47830; waiting for the Word task pane ...", flush=True)
    loop = asyncio.get_running_loop()
    deadline = loop.time() + 600
    while True:
        try:
            docs = await tools.call("list_documents", {})
            if docs:
                break
        except OfficeError:
            pass
        if loop.time() > deadline:
            print("no pane within 10 minutes")
            return 1
        await asyncio.sleep(1)
    doc = docs[0].id
    key = daemon.registry.resolve(doc).key
    print(f"pane connected: {doc} {docs[0].title!r}", flush=True)

    osa("set track revisions of active document to false")
    osa('set content of text object of active document to "' + "\\r".join(TEXTS) + '"')
    await asyncio.sleep(0.5)
    plain = AgentSettings(mark_edits="none")
    for i, style in ((0, "Heading 1"), (2, "Heading 2")):
        p = (await tools.call("read", {"document": doc, "format": "json"}))["paragraphs"][i]
        await tools.call("set_style", {"document": doc, "paragraph": i, "expect_hash": p.hash, "style": style,
                                       "track": False}, plain)
    osa("set track revisions of active document to true")
    await asyncio.sleep(0.5)

    async def paras():
        return (await tools.call("read", {"document": doc, "format": "json"}))["paragraphs"]

    async def selection():
        s = await tools.call("get_selection", {"document": doc})
        return (s["start"], s["end"], s["text"])

    async def state():
        """Everything the cursor must leave alone that the product pane and AppleScript can read."""
        return {
            "paragraphs": [(p.text, p.style, p.level, p.list, p.runs) for p in await paras()],
            "selection": await selection(),
            "comments": (await tools.call("list_comments", {"document": doc}))["comments"],
            "tracked": await backend._call(key, "tracked_changes"),
            "tracking": osa("get track revisions of active document"),
            "saved": osa("get saved of active document"),
        }

    async def show_and_clear():
        p = await paras()
        for st in ("queued", "running"):
            await backend.show_cursor(key, CursorState("Hobbes", "edit", st, location_of(p, 3)))
            await asyncio.sleep(0.3)
        await backend.show_cursor(key, None)

    # --- S3: no document change ---
    start = len(TEXTS[0]) + 1  # "Welcome" in paragraph 2 (one \r per paragraph)
    osa(f"select (create range active document start {start} end {start + 7})")
    osa("set saved of active document to true")  # test-only: mark clean, as S3 did
    await asyncio.sleep(0.5)
    before = await state()
    check("fixture reads back", [t for t, *_ in before["paragraphs"]] == TEXTS, before["paragraphs"])
    check("document starts clean", before["saved"] == "true", before["saved"])
    await show_and_clear()
    after = await state()
    for name in before:
        check(f"cursor leaves {name} unchanged", after[name] == before[name], (before[name], after[name]))

    # Undo history: an edit, then show/clear, then one undo must revert the edit.
    await tools.call("replace_text", {"document": doc, "old": "Restart", "new": "Reboot"}, AgentSettings("Hobbes"))
    edited = [p.text for p in await paras()]
    await show_and_clear()
    osa("undo active document")
    await asyncio.sleep(0.5)
    check("cursor adds no undo entry (one undo reverts the preceding edit)",
          [p.text for p in await paras()] == TEXTS, (edited, [p.text for p in await paras()]))

    # --- visible: held edit, idle clear ---
    p = await paras()
    target = ParagraphTarget(3, p[3].hash, p[3].id)
    sel = await selection()
    print("\nLOOK at the task pane: 'Hobbes is editing: Setup › Run the installer and follow every…' "
          "should appear and disappear after about 5 s.", flush=True)
    async with daemon.cursors.edit(daemon.registry.resolve(doc), "Hobbes", "edit", target) as e:
        daemon.cursors.running(e)
        t0 = loop.time()
        while daemon.cursors.shown(doc) is None or daemon.cursors.shown(doc).location is None:
            await asyncio.sleep(0.05)
        check("pane cursor text", daemon.cursors.shown(doc).text ==
              "Hobbes is editing: Setup › Run the installer and follow every…", daemon.cursors.shown(doc).text)
        while daemon.cursors.shown(doc) is not None and loop.time() - t0 < 8:
            await asyncio.sleep(0.05)
        check("cleared after 5 s idle while the edit still ran", 4.5 < loop.time() - t0 < 6, loop.time() - t0)
    check("showing the cursor did not move the selection", await selection() == sel)

    # --- Jump to: only the click selects ---
    daemon.cursors.idle = 60  # time to click
    async with daemon.cursors.edit(daemon.registry.resolve(doc), "Hobbes", "edit", target) as e:
        daemon.cursors.running(e)
        print("\nCLICK 'Jump to' in the task pane within 60 s ...", flush=True)
        t0 = loop.time()
        moved = False
        while loop.time() - t0 < 60:
            s = await selection()
            if s != sel:
                moved = s[0] == {"paragraph": 3, "offset": 0}
                break
            await asyncio.sleep(0.25)
        check("Jump to selects the cursor's paragraph", moved, await selection())
    check("Jump to wrote nothing", [p.text for p in await paras()] == TEXTS)

    await daemon.close()
    print(f"\n{sum(results)}/{len(results)} checks passed")
    return 0 if all(results) else 1


sys.exit(asyncio.run(main()))
