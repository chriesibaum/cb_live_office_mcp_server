"""B2 live check in Word: uniqueLocalId locates, the visible-text hash decides (D36).

Same setup as word_b1_live.py: a daemon in this process with only the Word
bridge waits for a task pane, writes a small document through AppleScript
(test scaffolding only, D14), plays the user and checks paragraph and range
targets through the pane's `check_target`. Prints one line per check.

Run (macOS, after `cb-live-office dev-word-setup`; stop any running daemon first):
    CB_LIVE_OFFICE_WRITER=0 uv run python tests/manual/word_b2_live.py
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
from cb_live_office_mcp_server.model import ParagraphRangeTarget, ParagraphTarget
from cb_live_office_mcp_server.word import WordBackend

DOC = ["Intro", "Mover", "Target", "Other", "The quick lazy fox.", "Last"]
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


def para_range(i: int) -> tuple[int, int]:
    """Word's start/end of paragraph i (0-based), end before its mark."""
    a, b = osa(f"get {{start of content, end of content}} of text object of paragraph {i + 1} of active document").split(", ")
    return int(a), int(b) - 1


def put(pos: int, text: str) -> None:
    osa(f'set content of (create range active document start {pos} end {pos}) to "{text}"')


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
    osa(f'set content of text object of active document to "{"\\r".join(DOC)}"')
    osa("set track revisions of active document to true")
    s, _ = para_range(4)
    lazy = s + len("The quick ")
    osa(f"delete (create range active document start {lazy} end {lazy + 5})")  # tracked deletion
    osa("set track revisions of active document to false")
    await asyncio.sleep(0.5)

    async def paras():
        return (await tools.call("read", {"document": doc, "format": "json"}))["paragraphs"]

    async def resolve(target):
        try:
            return await backend.resolve_target(key, target)
        except OfficeError as e:
            return e.code

    first = await paras()
    check("reads carry uniqueLocalId", all(p.id for p in first), [p.id for p in first])
    target = ParagraphTarget(2, first[2].hash, first[2].id)

    # The user moves "Mover" below "Target" (Word: copy + delete); Target's index shifts by one.
    # Insert the copy at the start of "Other": text added after Target's mark would take its id (S3).
    s, _ = para_range(3)
    put(s, "Mover\\r")
    s, _ = para_range(1)
    osa(f"delete (create range active document start {s} end {s + len('Mover') + 1})")
    now = await paras()
    check("setup: Target moved to index 1", now[1].text == "Target", [p.text for p in now])
    check("moved paragraph found by id", await resolve(target) == range(1, 2))

    # Enter at the end of Target: its id moves to the new empty paragraph.
    target = ParagraphTarget(1, now[1].hash, now[1].id)
    _, e = para_range(1)
    put(e, "\\r")
    now = await paras()
    check("Word gives Target's id to the new paragraph (S3)", now[2].id == target.id and now[2].text == "",
          [(p.text, p.id) for p in now[:4]])
    check("Enter at the end falls back to index + hash", await resolve(target) == range(1, 2))

    # Missing id: a made-up id still uses the checked fallback.
    check("missing id uses index + hash", await resolve(ParagraphTarget(1, target.expect_hash, "nope")) == range(1, 2))
    check("stale index without id is CONFLICT_CHANGED",
          await resolve(ParagraphTarget(2, target.expect_hash)) is ErrorCode.CONFLICT_CHANGED)

    # Range: the hash is over visible text (the tracked "lazy " is left out); one change rejects all.
    lazy_i = next(p.index for p in now if p.text.startswith("The quick"))
    check("visible text, tracked deletion left out", now[lazy_i].text == "The quick fox.", now[lazy_i].text)
    rng = ParagraphRangeTarget(0, lazy_i, {p.index: p.hash for p in now[: lazy_i + 1]})
    check("unchanged range resolves", await resolve(rng) == range(0, lazy_i + 1))
    _, e = para_range(lazy_i - 1)
    put(e, "!")
    try:
        await backend.resolve_target(key, rng)
        check("one changed paragraph rejects the range", False)
    except OfficeError as err:
        check("one changed paragraph rejects the range",
              err.code is ErrorCode.CONFLICT_CHANGED and err.details == {"changed": [lazy_i - 1]}, err.details)

    await daemon.close()
    print(f"\n{sum(results)}/{len(results)} checks passed")
    return 0 if all(results) else 1


sys.exit(asyncio.run(main()))
