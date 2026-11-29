"""B5 live check in Word: insert_paragraphs with headings, lists and emphasis, as one undo step.

Same setup as word_b3_live.py: a daemon in this process with only the Word
bridge waits for a task pane, writes a small document through AppleScript
(test scaffolding only, D14), then inserts before and after heading,
paragraph and text anchors and reads the result back. Prints one line per check.

Run (macOS, after `cb-live-office dev-word-setup`; stop any running daemon first):
    CB_LIVE_OFFICE_WRITER=0 uv run python tests/manual/word_b5_live.py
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
from cb_live_office_mcp_server.word import WordBackend

CONTENT = "Steps for **every** system:\n- first *step*\n    1. nested **bold *both***\n    2. two\n- second\n## Next part"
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

    osa("set track revisions of active document to false")
    osa('set content of text object of active document to "Guide\\rWelcome to the guide.\\rInstall\\r'
        'Run the installer.\\rNotes\\rLast paragraph."')
    osa("set style of paragraph 1 of active document to style heading1")
    osa("set style of paragraph 3 of active document to style heading2")
    osa("set style of paragraph 5 of active document to style heading1")
    osa("set track revisions of active document to true")
    await asyncio.sleep(0.5)

    async def md(**args):
        out = await tools.call("read", {"document": doc, **args})
        return [line.split(" | ", 1)[1] for line in out.splitlines()[1:]]

    async def ins(content, **args):
        return await tools.call("insert_paragraphs", {"document": doc, "content": content, **args})

    before = await md()
    check("fixture reads as headings and body", before == [
        "# Guide", "Welcome to the guide.", "## Install", "Run the installer.", "# Notes", "Last paragraph."], before)
    c0 = comments()

    r = await ins(CONTENT, heading="Install")
    check("inserted after the heading, tracked, with marker",
          [p["index"] for p in r["paragraphs"]] == [3, 4, 5, 6, 7, 8] and bool(r["tracked"] and r.get("marker_comment_id")),
          [p["index"] for p in r["paragraphs"]])
    now = await md()
    check("order, list structure and emphasis survive", now[2:10] == ["## Install", *CONTENT.splitlines(),
                                                                        "Run the installer."], now)
    check("one marker comment", comments() == c0 + 1, comments())
    osa("undo active document")
    await asyncio.sleep(0.5)
    check("one undo removes everything", await md() == before and comments() == c0, await md())

    para = (await tools.call("read", {"document": doc, "format": "json"}))["paragraphs"][1]
    await ins("Before welcome", position="before", paragraph=1, expect_hash=para.hash, id=para.id)
    await ins("- after *last*", text="Last paragraph")
    await ins("1. before notes", heading="Notes", position="before")
    await ins("# Top", text="Guide", position="before")
    now = await md()
    check("before/after paragraph, text and heading anchors", now == [
        "# Top", "# Guide", "Before welcome", "Welcome to the guide.", "## Install", "Run the installer.",
        "1. before notes", "# Notes", "Last paragraph.", "- after *last*"], now)

    async def code(**args):
        try:
            await ins("x", **args)
            return "ok"
        except OfficeError as e:
            return e.code

    check("missing text is CONFLICT_NOT_FOUND", await code(text="nowhere") is ErrorCode.CONFLICT_NOT_FOUND)
    check("stale hash is CONFLICT_CHANGED", await code(paragraph=1, expect_hash="00000000") is ErrorCode.CONFLICT_CHANGED)
    check("refusals wrote nothing", await md() == now, await md())

    await daemon.close()
    print(f"\n{sum(results)}/{len(results)} checks passed")
    return 0 if all(results) else 1


sys.exit(asyncio.run(main()))
