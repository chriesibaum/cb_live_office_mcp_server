"""B1 live check in Word: get_outline, heading-section read, find and get_selection.

Same setup as word_a10_live.py: a daemon in this process with only the Word
bridge (port 47830) waits for a task pane, then builds a nested-heading
document through AppleScript (built-in heading styles, so it works in any
Word language), selects text the way a user would and calls the tools.
AppleScript is test scaffolding only (D14). Prints one line per check.

Run (macOS, after `cb-live-office dev-word-setup`; stop any running daemon first):
    CB_LIVE_OFFICE_WRITER=0 uv run python tests/manual/word_b1_live.py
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

from cb_live_office_mcp_server.certs import default_cert_paths
from cb_live_office_mcp_server.daemon import Daemon
from cb_live_office_mcp_server.errors import OfficeError
from cb_live_office_mcp_server.ipc import RuntimePaths
from cb_live_office_mcp_server.word import WordBackend

# (text, built-in style or None, expected level)
DOC = [
    ("Guide", "style heading1", 1),
    ("Welcome to the guide.", None, 0),
    ("Install", "style heading2", 2),
    ("Run the installer.", None, 0),
    ("macOS", "style heading3", 3),
    ("The quick lazy fox runs the installer.", None, 0),
    ("Zusammenfassung", "custom", 2),  # a custom paragraph style at outline level 2
    ("Summary text.", None, 0),
    ("Notes", "style heading1", 1),
    ("Last paragraph.", None, 0),
]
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


def start_of(index: int) -> int:
    """Raw character position of paragraph `index` (paragraph marks count, deleted text too)."""
    return sum(len(t) + 1 for t, _, _ in DOC[:index])


def select(a: int, b: int) -> None:
    osa(f"select (create range active document start {a} end {b})")


def word_selection() -> tuple[str, str]:
    return osa("get selection start of selection"), osa("get selection end of selection")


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

    # Setup as the user: tracking off, the text, the styles, then a tracked deletion of "lazy ".
    osa("set track revisions of active document to false")
    body = "\\r".join(t for t, _, _ in DOC)
    osa(f'set content of text object of active document to "{body}"')
    custom = True
    for i, (_, style, _) in enumerate(DOC, start=1):
        if style == "custom":
            try:
                osa('make new Word style at active document with properties {name local:"Kapitel B1", '
                    "style type:style type paragraph}")
            except RuntimeError:
                pass  # left over from an earlier run
            try:
                osa('set outline level of paragraph format of Word style "Kapitel B1" of active document '
                    "to outline level2")
                osa(f'set style of paragraph {i} of active document to "Kapitel B1"')
            except RuntimeError as exc:
                custom = False
                print(f"SKIP  custom heading style: {exc}", flush=True)
        elif style:
            osa(f"set style of paragraph {i} of active document to {style}")
    osa("set track revisions of active document to true")
    lazy = start_of(5) + len("The quick ")
    osa(f"delete (create range active document start {lazy} end {lazy + 5})")
    osa("set track revisions of active document to false")
    await asyncio.sleep(0.5)

    paras = (await tools.call("read", {"document": doc, "format": "json"}))["paragraphs"]
    got = [(p.text, p.level) for p in paras]
    want = [(t.replace("lazy ", ""), lvl) for t, _, lvl in DOC]
    if not custom:
        want[6] = (want[6][0], got[6][1])
    check("read: visible text and outline levels (built-in names, any language)", got == want, got)
    check("styles are Word's own (localized) names", all(p.style for p in paras), [p.style for p in paras])

    out = await tools.call("get_outline", {"document": doc})
    heads = [(h["index"], h["level"], h["end"]) for h in out["headings"]]
    want_heads = [(0, 1, 8), (2, 2, 6), (4, 3, 6), (6, 2, 8), (8, 1, 10)]
    if not custom:  # without the custom heading, "Install" and "Guide" run on
        want_heads = [(0, 1, 8), (2, 2, 8), (4, 3, 8), (8, 1, 10)]
    check("get_outline: indices, levels, section ends", heads == want_heads, heads)

    sec = await tools.call("read", {"document": doc, "heading": "Install", "format": "json"})
    check("read(heading): section bounds", (sec["start"], sec["end"]) == (2, 6), (sec["start"], sec["end"]))
    md = await tools.call("read", {"document": doc, "heading": 4})
    check("read(heading) markdown", md.splitlines()[1].endswith("| ### macOS"), md)

    found = await tools.call("find", {"document": doc, "query": "installer"})
    got = [(m["paragraph"], m["start"], m["heading"]["text"]) for m in found["matches"]]
    check("find: paragraphs, offsets, headings", got == [(3, 8, "Install"), (5, 23, "macOS")], got)
    gone = await tools.call("find", {"document": doc, "query": "lazy"})
    check("find ignores tracked-deleted text", gone["total"] == 0, gone["total"])

    select(start_of(3) + 8, start_of(3) + 17)
    before = word_selection()
    s = await tools.call("get_selection", {"document": doc})
    check("selection in one paragraph",
          (s["text"], s["start"], s["end"]) == ("installer", {"paragraph": 3, "offset": 8}, {"paragraph": 3, "offset": 17}),
          json.dumps(s, ensure_ascii=False))
    check("selection context: headings and neighbours",
          [h["text"] for h in s["headings"]] == ["Guide", "Install"] and s["next"]["text"] == "macOS",
          (s["headings"], s["previous"], s["next"]))
    check("reading the selection leaves it alone", word_selection() == before, (before, word_selection()))

    select(lazy + 2, lazy + 5 + 3)  # from inside the deleted "lazy " to after "fox"
    s = await tools.call("get_selection", {"document": doc})
    check("selection from inside a tracked deletion",
          (s["text"], s["start"]["offset"], s["end"]["offset"]) == ("fox", 10, 13), (s["text"], s["start"], s["end"]))

    select(start_of(3) + 4, start_of(5) + 3)
    s = await tools.call("get_selection", {"document": doc})
    check("selection across paragraphs", s["text"] == "the installer.\nmacOS\nThe", repr(s["text"]))

    select(start_of(3), start_of(4))  # the whole paragraph with its mark
    s = await tools.call("get_selection", {"document": doc})
    check("whole paragraph with its mark ends in that paragraph",
          (s["text"], s["end"]["paragraph"]) == ("Run the installer.", 3), (s["text"], s["end"]))

    select(start_of(8), start_of(8))
    s = await tools.call("get_selection", {"document": doc})
    check("cursor at a heading", s["collapsed"] and [h["text"] for h in s["headings"]] == ["Notes"], s["headings"])

    await daemon.close()
    print(f"\n{sum(results)}/{len(results)} checks passed")
    return 0 if all(results) else 1


sys.exit(asyncio.run(main()))
