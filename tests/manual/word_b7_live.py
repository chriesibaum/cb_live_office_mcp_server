"""B7 live check in Word: list_comments and add_comment (label, Word's author, anchors, undo, refusals).

Same setup as word_b6_live.py: a daemon in this process with only the Word
bridge waits for a task pane, writes a small document through AppleScript
(test scaffolding only, D14), then adds and lists comments. Prints one line
per check. If AppleScript cannot plant a comment of the user's, that check
is skipped.

Run (macOS, after `cb-live-office dev-word-setup`; stop any running daemon first):
    CB_LIVE_OFFICE_WRITER=0 uv run python tests/manual/word_b7_live.py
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

TEXTS = ["Guide", "Welcome to the guide.", "Run the installer.", "The fox runs the installer."]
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
    osa('set content of text object of active document to "' + "\\r".join(TEXTS) + '"')
    osa("set track revisions of active document to true")
    await asyncio.sleep(0.5)

    async def texts():
        return [p.text for p in (await tools.call("read", {"document": doc, "format": "json"}))["paragraphs"]]

    async def code(args, settings=None):
        try:
            await tools.call("add_comment", {"document": doc, **args}, settings)
            return "ok"
        except OfficeError as e:
            return e.code

    planted = None
    try:
        osa('make new Word comment at active document with properties '
            '{comment text:"Is this welcoming?", scope:text object of paragraph 2 of active document}')
        planted = "Is this welcoming?"
    except RuntimeError as e:
        print(f"SKIP  plant a user comment through AppleScript -- {e}")
    await asyncio.sleep(0.3)
    before, c0 = await texts(), comments()
    check("fixture reads back", before == TEXTS, before)

    if planted:
        listed = (await tools.call("list_comments", {"document": doc}))["comments"]
        mine = [c for c in listed if c["text"] == planted]
        check("user's comment listed with Word's author and anchor",
              len(mine) == 1 and mine[0]["author"] and mine[0]["paragraph"] == 1
              and mine[0]["anchor_text"] == TEXTS[1] and mine[0]["resolved"] is False, listed)

    # --- text anchor ---
    check("ambiguous anchor is AMBIGUOUS", await code({"text": "x", "anchor": "installer"}) is ErrorCode.AMBIGUOUS)
    r = await tools.call("add_comment", {"document": doc, "text": "Check this.", "anchor": "installer",
                                         "occurrence": 2})
    check("comment text starts with the label", r["text"] == "[Calvin & Hobbes] Check this.", r)
    check("anchor and paragraph", (r["anchor_text"], r["paragraph"]) == ("installer", 3), r)
    check("author is Word's, not the label", bool(r["author"]) and "Calvin" not in r["author"], r["author"])
    check("one comment more, text unchanged", comments() == c0 + 1 and await texts() == before, comments())
    listed = (await tools.call("list_comments", {"document": doc}))["comments"]
    check("list_comments shows it", any(c["id"] == r["id"] and c["paragraph"] == 3 for c in listed), listed)
    osa("undo active document")
    await asyncio.sleep(0.5)
    check("one undo removes it", comments() == c0 and await texts() == before, comments())

    # --- paragraph anchor, custom label, tracking off ---
    osa("set track revisions of active document to false")
    await asyncio.sleep(0.3)
    paras = (await tools.call("read", {"document": doc, "format": "json"}))["paragraphs"]
    r = await tools.call("add_comment", {"document": doc, "text": "Short?", "paragraph": 2, "expect_hash": paras[2].hash},
                         AgentSettings("Hobbes"))
    check("paragraph comment with custom label, tracking off",
          (r["text"], r["anchor_text"]) == ("[Hobbes] Short?", TEXTS[2]) and comments() == c0 + 1, r)
    check("tracking switch untouched", osa("get track revisions of active document") == "false")
    osa("undo active document")
    osa("set track revisions of active document to true")
    await asyncio.sleep(0.5)

    # --- refusals ---
    check("missing anchor is CONFLICT_NOT_FOUND", await code({"text": "x", "anchor": "dog"}) is ErrorCode.CONFLICT_NOT_FOUND)
    check("stale paragraph is CONFLICT_CHANGED",
          await code({"text": "x", "paragraph": 1, "expect_hash": "00000000"}) is ErrorCode.CONFLICT_CHANGED)
    check("refusals wrote nothing", comments() == c0 and await texts() == before, comments())

    await daemon.close()
    print(f"\n{sum(results)}/{len(results)} checks passed")
    return 0 if all(results) else 1


sys.exit(asyncio.run(main()))
