"""B6 live check in Word: delete_paragraphs and set_style on checked targets, tracking, marking and undo.

Same setup as word_b5_live.py: a daemon in this process with only the Word
bridge waits for a task pane, writes a small document through AppleScript
(test scaffolding only, D14), then deletes and restyles paragraphs and reads
the result back. Prints one line per check.

Run (macOS, after `cb-live-office dev-word-setup`; stop any running daemon first):
    CB_LIVE_OFFICE_WRITER=0 uv run python tests/manual/word_b6_live.py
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
from cb_live_office_mcp_server.daemon import Daemon
from cb_live_office_mcp_server.errors import ErrorCode, OfficeError
from cb_live_office_mcp_server.ipc import RuntimePaths
from cb_live_office_mcp_server.model import AgentSettings
from cb_live_office_mcp_server.word import WordBackend

FIXTURE = ["# Guide", "Welcome to the guide.", "## Install", "Run the installer.", "# Notes", "Last paragraph."]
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


def comments() -> int:
    return int(osa("count of Word comments of active document"))


def undo(times: int = 1) -> None:
    for _ in range(times):
        osa("undo active document")


async def main():
    paths = RuntimePaths(Path(tempfile.mkdtemp(prefix="cblo-w-", dir="/tmp")))
    daemon = Daemon(paths, [WordBackend(default_cert_paths())], idle_timeout=0)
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
    print(f"pane connected: {doc} {docs[0].title!r}", flush=True)

    async def revisions() -> list:
        """Word's tracked changes through Office.js (AppleScript's count misses Office.js edits)."""
        resolved = daemon.registry.resolve(doc)
        return (await resolved.backend._call(resolved.key, "tracked_changes"))["changes"]

    osa("set track revisions of active document to false")
    osa('set content of text object of active document to "Guide\\rWelcome to the guide.\\rInstall\\r'
        'Run the installer.\\rNotes\\rLast paragraph."')
    osa("set style of paragraph 1 of active document to style heading1")
    osa("set style of paragraph 3 of active document to style heading2")
    osa("set style of paragraph 5 of active document to style heading1")
    osa("set track revisions of active document to true")
    await asyncio.sleep(0.5)

    async def md():
        out = await tools.call("read", {"document": doc})
        return [line.split(" | ", 1)[1] for line in out.splitlines()[1:]]

    async def paras():
        return (await tools.call("read", {"document": doc, "format": "json"}))["paragraphs"]

    async def rng(start, end):
        ps = await paras()
        return {"document": doc, "start": start, "end": end, "expect_hashes": [p.hash for p in ps[start : end + 1]]}

    async def code(tool, args, settings=None):
        try:
            await tools.call(tool, args, settings)
            return "ok"
        except OfficeError as e:
            return e.code

    before = await md()
    check("fixture reads as headings and body", before == FIXTURE, before)
    c0, r0 = comments(), len(await revisions())

    # --- tracked delete of a range ---
    r = await tools.call("delete_paragraphs", await rng(2, 3))
    check("tracked delete returns the text and a marker",
          r["old_text"] == "Install\nRun the installer." and r["tracked"] and bool(r.get("marker_comment_id")), r)
    now = await md()
    check("others unchanged (deleted paragraphs read empty or are gone)",
          [x for x in now if x.strip() not in ("", "##")] == [x for i, x in enumerate(FIXTURE) if i not in (2, 3)], now)
    revs = await revisions()
    check("one marker comment, deletion recorded",
          comments() == c0 + 1 and "Deleted" in {x["type"] for x in revs[r0:] or revs}, (comments(), revs))
    undo()
    await asyncio.sleep(0.5)
    check("one undo removes deletion and marker", await md() == before and comments() == c0, await md())

    # --- a stale range leaves everything intact ---
    stale = await rng(2, 3)
    a, b = osa("get {start of content, end of content} of text object of paragraph 4 of active document").split(", ")
    osa(f'set content of (create range active document start {int(b) - 1} end {int(b) - 1}) to " now"')
    await asyncio.sleep(0.3)
    edited = await md()
    check("stale range is CONFLICT_CHANGED", await code("delete_paragraphs", stale) is ErrorCode.CONFLICT_CHANGED)
    check("stale range deleted nothing", await md() == edited and comments() == c0, await md())
    undo()
    await asyncio.sleep(0.3)

    # --- untracked delete, only when allowed ---
    osa("set track revisions of active document to false")
    await asyncio.sleep(0.3)
    check("tracking off: TRACKING_OFF", await code("delete_paragraphs", await rng(1, 1)) is ErrorCode.TRACKING_OFF)
    r = await tools.call("delete_paragraphs", {**await rng(1, 1), "track": False}, AgentSettings("Hobbes"))
    now = await md()
    check("untracked delete removes the paragraph", now == [x for i, x in enumerate(before) if i != 1] and not r["tracked"], now)
    check("untracked delete has a point marker", comments() == c0 + 1 and bool(r.get("marker_comment_id")), comments())
    check("tracking switch untouched", osa("get track revisions of active document") == "false")
    r = await tools.call("delete_paragraphs", {**await rng(4, 4), "track": False}, AgentSettings(mark_edits="none"))
    now = await md()
    check("deleting the last paragraph removes it", now == [x for i, x in enumerate(before) if i not in (1, 5)], now)
    undo(2)
    osa("set track revisions of active document to true")
    await asyncio.sleep(0.5)
    check("two undos restore both deletions", await md() == before and comments() == c0, await md())

    # --- set_style ---
    r0 = len(await revisions())
    r = await tools.call("set_style", {"style": "Heading 2", **await rng(1, 1)})
    now = await md()
    check("set_style restyles only its target", now == [*before[:1], "## Welcome to the guide.", *before[2:]], now)
    check("set_style returns old style, tracked, marker",
          r["old_styles"] == ["Normal"] and r["tracked"] and bool(r.get("marker_comment_id")), r)
    revs = await revisions()
    check("style change recorded as a revision", len(revs) > r0, revs)
    undo()
    await asyncio.sleep(0.5)
    check("one undo restores the style and removes the marker", await md() == before and comments() == c0, await md())
    check("unknown style is CONFLICT_NOT_FOUND",
          await code("set_style", {"style": "No Such Style", **await rng(0, 0)}) is ErrorCode.CONFLICT_NOT_FOUND)
    check("refusals wrote nothing", await md() == before and comments() == c0, await md())

    await daemon.close()
    print(f"\n{sum(results)}/{len(results)} checks passed")
    return 0 if all(results) else 1


sys.exit(asyncio.run(main()))
