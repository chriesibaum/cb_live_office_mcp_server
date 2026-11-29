"""B3 live check in Word: replace_selection replaces the selection as it is when the edit runs.

Same setup as word_b2_live.py: a daemon in this process with only the Word
bridge waits for a task pane, writes a small document and moves the
selection through AppleScript (test scaffolding only, D14), then calls
`replace_selection`. Prints one line per check.

Run (macOS, after `cb-live-office dev-word-setup`; stop any running daemon first):
    CB_LIVE_OFFICE_WRITER=0 uv run python tests/manual/word_b3_live.py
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

DOC = ["B3 fixture", "The quick brown fox.", "The lazy dog sleeps.", "Last paragraph."]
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


def para_start(i: int) -> int:
    return int(osa(f"get start of content of text object of paragraph {i + 1} of active document"))


def select(i: int, a: int, b: int, j: int | None = None) -> None:
    """Select from paragraph i offset a to paragraph j (default i) offset b."""
    s, e = para_start(i) + a, para_start(i if j is None else j) + b
    osa(f"select (create range active document start {s} end {e})")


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
    osa(f'set content of text object of active document to "{"\\r".join(DOC)}"')
    osa("set track revisions of active document to true")
    await asyncio.sleep(0.5)

    async def texts():
        return [p.text for p in (await tools.call("read", {"document": doc, "format": "json"}))["paragraphs"]]

    async def code(new):
        try:
            await tools.call("replace_selection", {"document": doc, "new": new})
            return "ok"
        except OfficeError as e:
            return e.code

    select(1, 10, 15)  # "brown"
    r = await tools.call("replace_selection", {"document": doc, "new": "red"})
    check("replaces the selection, returns its text", r["old_text"] == "brown", r["old_text"])
    check("tracked, with marker", bool(r["tracked"] and r.get("marker_comment_id")), r)
    check("visible text after the edit", (await texts())[1] == "The quick red fox.", (await texts())[1])

    # Queued: another edit holds the document while the user moves the selection.
    select(3, 0, 4)  # "Last" when the call arrives
    async with tools.edits.turn(doc):
        queued = asyncio.create_task(tools.call("replace_selection", {"document": doc, "new": "sleepy"}))
        await asyncio.sleep(0.3)
        check("call waits in the queue", not queued.done())
        select(2, 4, 8)  # "lazy"
    r = await queued
    check("queued call replaces the selection at execution", r["old_text"] == "lazy", r["old_text"])
    check("the first selection is untouched", (await texts())[3] == "Last paragraph.")

    select(0, 0, 0, 1)  # paragraph 0 with its mark (ends at the start of paragraph 1)
    r = await tools.call("replace_selection", {"document": doc, "new": "B3 done"})
    now = await texts()
    check("selection with the mark keeps the paragraph", r["old_text"] == "B3 fixture" and len(now) == 4, now)

    select(1, 4, 4)
    check("bare cursor is CONFLICT_NOT_FOUND", await code("x") is ErrorCode.CONFLICT_NOT_FOUND)
    select(1, 4, 3, 2)
    check("selection over two paragraphs is UNSUPPORTED", await code("x") is ErrorCode.UNSUPPORTED)
    check("refusals wrote nothing", await texts() == now, await texts())

    await daemon.close()
    print(f"\n{sum(results)}/{len(results)} checks passed")
    return 0 if all(results) else 1


sys.exit(asyncio.run(main()))
