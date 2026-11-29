"""A10 live check in Word: replace_text through the real daemon and task pane.

Starts a daemon in this process with only the Word bridge (port 47830), waits
for a task pane, then drives the document through AppleScript the way a user
would (type text, switch tracking, undo) and calls the tools in between.
AppleScript is test scaffolding only (D14). Prints one line per check.

Run (macOS, after `cb-live-office dev-word-setup`; stop any running daemon first):
    CB_LIVE_OFFICE_WRITER=0 uv run python tests/manual/word_a10_live.py
then open a new blank Word document and the cb-live-office task pane. The
script overwrites that document's text, so use a throw-away document.
Not collected by pytest.
"""

import asyncio
import json
import subprocess
import sys
import tempfile
from pathlib import Path

from cb_live_office_mcp_server.daemon import Daemon
from cb_live_office_mcp_server.errors import OfficeError
from cb_live_office_mcp_server.ipc import RuntimePaths
from cb_live_office_mcp_server.model import AgentSettings
from cb_live_office_mcp_server.certs import default_cert_paths
from cb_live_office_mcp_server.word import WordBackend

TEXT = "The quick brown fox jumps over the lazy dog."
results = []


def osa(script: str) -> str:
    r = subprocess.run(["osascript", "-e", f'tell application "Microsoft Word"\n{script}\nend tell'],
                       capture_output=True, text=True, timeout=30)
    if r.returncode:
        raise RuntimeError(f"osascript: {r.stderr.strip()} ({script})")
    return r.stdout.strip()


def doc_text() -> str:
    return osa("get content of text object of active document").rstrip("\r")


def comments() -> list[tuple[str, str]]:
    n = int(osa("count of Word comments of active document"))
    out = []
    for i in range(1, n + 1):
        out.append((osa(f"get content of comment text of Word comment {i} of active document").rstrip("\r"),
                    osa(f"get author of Word comment {i} of active document")))
    return out


def revisions() -> int:
    return int(osa("count of revisions of active document"))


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
            print("no pane within 10 minutes"); return 1
        await asyncio.sleep(1)
    doc = docs[0].id
    print(f"pane connected: {doc} {docs[0].title!r}", flush=True)

    async def replace(settings=None, **args):
        return await tools.call("replace_text", {"document": doc, **args}, settings or AgentSettings())

    async def error(settings=None, **args):
        try:
            await replace(settings, **args)
        except OfficeError as e:
            return e.code
        return None

    # Setup as the user: tracking off, one paragraph of text, nothing saved.
    osa("set track revisions of active document to false")
    osa(f'set content of text object of active document to "{TEXT}"')
    osa("set saved of active document to false")
    user = osa("get user name")
    await asyncio.sleep(0.5)

    read = await tools.call("read", {"document": doc, "format": "json"})
    check("read sees the unsaved typing", read["paragraphs"][0].text == TEXT, read["paragraphs"][0].text)

    code = await error(old="brown", new="red")
    check("default track=true with tracking off -> TRACKING_OFF, nothing written",
          str(code) == "TRACKING_OFF" and doc_text() == TEXT and comments() == [], code)
    check("tracking switch untouched", osa("get track revisions of active document") == "false")

    osa("set track revisions of active document to true")
    r = await replace(old="brown", new="red")
    check("tracked replace result", r["old_text"] == "brown" and r["tracked"] is True
          and r["paragraphs"][0]["text"] == TEXT.replace("brown", "red"), json.dumps(r, ensure_ascii=False))
    c = comments()
    check("marker '[Calvin & Hobbes] edited' with Word's own author", c == [("[Calvin & Hobbes] edited", user)], c)
    check("recorded as revisions", revisions() >= 2, revisions())
    check("document still unsaved, no path", osa("get path of active document") == "", osa("get path of active document"))
    osa("undo active document")
    await asyncio.sleep(0.5)
    check("one undo removes replacement and marker",
          doc_text() == TEXT and comments() == [] and revisions() == 0, (doc_text(), comments(), revisions()))

    await replace(AgentSettings("Hobbes"), old="quick", new="slow")
    check("custom label", comments() == [("[Hobbes] edited", user)], comments())
    osa("undo active document")
    await asyncio.sleep(0.5)
    check("custom label: one undo", doc_text() == TEXT and comments() == [], (doc_text(), comments()))

    r = await replace(AgentSettings(mark_edits="none"), old="lazy", new="sleepy")
    check("marking disabled: no comment", comments() == [] and "marker_comment_id" not in r, comments())
    osa("undo active document")
    await asyncio.sleep(0.5)
    check("marking disabled: one undo", doc_text() == TEXT, doc_text())

    r = await replace(old="lazy ", new="")
    check("deletion gets a marker", len(comments()) == 1 and r["paragraphs"][0]["text"] == TEXT.replace("lazy ", ""),
          (comments(), r["paragraphs"][0]["text"]))
    osa("undo active document")
    await asyncio.sleep(0.5)
    check("deletion: one undo", doc_text() == TEXT and comments() == [], (doc_text(), comments()))

    # Stale call: the agent read "fox", the user changes it before the edit.
    osa(f'set content of text object of active document to "{TEXT.replace("fox", "cat")}"')
    await asyncio.sleep(0.5)
    code = await error(old="fox", new="wolf")
    shown = [p.text for p in (await tools.call("read", {"document": doc, "format": "json"}))["paragraphs"]]
    check("stale text -> CONFLICT_NOT_FOUND, user's typing kept",
          str(code) == "CONFLICT_NOT_FOUND" and shown == [TEXT.replace("fox", "cat")], (code, shown))
    osa(f'set content of text object of active document to "{TEXT}"')
    code = await error(old="o", new="0")
    check("ambiguous -> AMBIGUOUS", str(code) == "AMBIGUOUS", code)

    # Tracked deletions (D35): Word's Paragraph.text includes them, read must not.
    def reset():
        osa("set track revisions of active document to false")
        osa(f'set content of text object of active document to "{TEXT}"')
        osa("set track revisions of active document to true")

    reset()
    osa("delete (create range active document start 4 end 10)")  # the user deletes "quick " (tracked)
    await asyncio.sleep(0.5)
    read = await tools.call("read", {"document": doc, "format": "json"})
    check("read leaves out a tracked word deletion", read["paragraphs"][0].text == TEXT.replace("quick ", ""),
          read["paragraphs"][0].text)
    code = await error(old="quick", new="fast")
    check("deleted text cannot be targeted", str(code) == "CONFLICT_NOT_FOUND", code)
    code = await error(old="The brown", new="A brown")
    check("text across a deletion is refused", str(code) == "UNSUPPORTED", code)
    r = await replace(old="brown", new="red")  # right after the deletion
    check("edit next to a deletion", r["paragraphs"][0]["text"] == TEXT.replace("quick brown", "red"),
          r["paragraphs"][0]["text"])
    osa("undo active document")
    await asyncio.sleep(0.5)
    check("next to a deletion: one undo", comments() == [] and revisions() == 1, (comments(), revisions()))

    reset()
    osa(f'set content of text object of active document to "{TEXT.replace("fox", "cat")}"')  # tracked rewrite
    await asyncio.sleep(0.5)
    read = await tools.call("read", {"document": doc, "format": "json"})
    check("read after a tracked rewrite shows only the new text",
          [p.text for p in read["paragraphs"]] == [TEXT.replace("fox", "cat")], [p.text for p in read["paragraphs"]])
    code = await error(old="fox", new="wolf")
    check("stale text after a tracked rewrite -> CONFLICT_NOT_FOUND", str(code) == "CONFLICT_NOT_FOUND", code)
    r = await replace(old="cat", new="lynx")
    check("edit in the rewritten text", r["paragraphs"][0]["text"] == TEXT.replace("fox", "lynx"),
          r["paragraphs"][0]["text"])
    osa("set track revisions of active document to false")
    osa(f'set content of text object of active document to "{TEXT}"')

    await daemon.close()
    print(f"\n{sum(results)}/{len(results)} checks passed")
    return 0 if all(results) else 1


sys.exit(asyncio.run(main()))
