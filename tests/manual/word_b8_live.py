"""B8 live check in Word: add_comment(reply_to) and resolve_comment (thread, state, undo, refusals).

Same setup as word_b7_live.py: a daemon in this process with only the Word
bridge waits for a task pane, writes a small document through AppleScript
(test scaffolding only, D14), then adds a comment, replies and resolves it.
Prints one line per check.

Run (macOS, after `cb-live-office dev-word-setup`; stop any running daemon first):
    CB_LIVE_OFFICE_WRITER=0 uv run python tests/manual/word_b8_live.py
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

TEXTS = ["Guide", "Welcome to the guide.", "Run the installer."]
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
    osa('set content of text object of active document to "' + "\\r".join(TEXTS) + '"')
    osa("set track revisions of active document to true")
    await asyncio.sleep(0.5)

    async def listed():
        return (await tools.call("list_comments", {"document": doc}))["comments"]

    async def texts():
        return [p.text for p in (await tools.call("read", {"document": doc, "format": "json"}))["paragraphs"]]

    async def code(tool, args):
        try:
            await tools.call(tool, {"document": doc, **args})
            return "ok"
        except OfficeError as e:
            return e.code

    async def undo():
        osa("undo active document")
        await asyncio.sleep(0.5)

    before = await texts()
    check("fixture reads back", before == TEXTS, before)
    a = await tools.call("add_comment", {"document": doc, "text": "Is this welcoming?", "anchor": "Welcome"})
    b = await tools.call("add_comment", {"document": doc, "text": "Other.", "anchor": "installer"})

    # --- reply ---
    r = await tools.call("add_comment", {"document": doc, "text": "Agreed.", "reply_to": a["id"]},
                         AgentSettings("Hobbes"))
    check("reply text starts with the label", r["text"] == "[Hobbes] Agreed.", r)
    check("reply names its thread", r.get("parent_id") == a["id"], r)
    check("author is Word's, not the label", bool(r["author"]) and "Hobbes" not in r["author"], r["author"])
    now = await listed()
    check("no separate top-level comment", [c["id"] for c in now] == [a["id"], b["id"]], now)
    check("reply listed in the original thread",
          [x["id"] for x in now[0]["replies"]] == [r["id"]] and now[1]["replies"] == [], now)
    r2 = await tools.call("add_comment", {"document": doc, "text": "Me too.", "reply_to": r["id"]})
    check("reply to a reply joins the root's thread", r2.get("parent_id") == a["id"], r2)
    check("text unchanged", await texts() == before)
    await undo()
    await undo()
    check("one undo per reply", (await listed())[0]["replies"] == [], await listed())

    # --- resolve ---
    res = await tools.call("resolve_comment", {"document": doc, "comment_id": a["id"]})
    check("resolve answers resolved", res == {"document": doc, "id": a["id"], "resolved": True}, res)
    state = {c["id"]: c["resolved"] for c in await listed()}
    check("only that comment is resolved", state == {a["id"]: True, b["id"]: False}, state)
    await tools.call("resolve_comment", {"document": doc, "comment_id": a["id"], "resolved": False})
    check("reopen", not any(c["resolved"] for c in await listed()))
    await tools.call("resolve_comment", {"document": doc, "comment_id": b["id"]})
    await undo()
    check("one undo reverts a resolve", not any(c["resolved"] for c in await listed()), await listed())
    check("tracking switch untouched", osa("get track revisions of active document") == "true")

    # --- refusals ---
    r = await tools.call("add_comment", {"document": doc, "text": "x", "reply_to": a["id"]})
    snapshot = await listed()
    check("unknown reply_to is CONFLICT_NOT_FOUND",
          await code("add_comment", {"text": "x", "reply_to": "nope"}) is ErrorCode.CONFLICT_NOT_FOUND)
    check("unknown comment_id is CONFLICT_NOT_FOUND",
          await code("resolve_comment", {"comment_id": "nope"}) is ErrorCode.CONFLICT_NOT_FOUND)
    check("resolving a reply is UNSUPPORTED",
          await code("resolve_comment", {"comment_id": r["id"]}) is ErrorCode.UNSUPPORTED)
    check("refusals wrote nothing", await listed() == snapshot)

    await daemon.close()
    print(f"\n{sum(results)}/{len(results)} checks passed")
    return 0 if all(results) else 1


sys.exit(asyncio.run(main()))
