"""L1 live check in Word: links in read and insert_paragraphs, set_link, tracking, marking and undo.

Same setup as word_b6_live.py: a daemon in this process with only the Word
bridge waits for a task pane, writes a small document through AppleScript
(test scaffolding only, D14), then adds, changes and removes links and reads
the result back. Prints one line per check, plus PROBE lines that record how
Word stores and tracks links (for spec §7).

Run (macOS, after `cb-live-office setup`; stop any running daemon first):
    CB_LIVE_OFFICE_WRITER=0 uv run python tests/manual/word_l1_live.py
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
from cb_live_office_mcp_server.errors import ErrorCode, InvalidRequest, OfficeError
from cb_live_office_mcp_server.ipc import RuntimePaths
from cb_live_office_mcp_server.model import AgentSettings
from cb_live_office_mcp_server.word import WordBackend

DOCS = "https://example.com/docs"
PLAIN = ["# Links", "Read the docs and mail us.", "Plain words to link later.", "Last paragraph."]
LINKED = "Read [the docs](https://example.com/docs) and [mail us](mailto:help@example.com)."
NOMARK = AgentSettings(mark_edits="none")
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


def probe(name, value):
    print(f"PROBE {name}: {value}", flush=True)


def comments() -> int:
    return int(osa("count of Word comments of active document"))


def fields() -> str:
    try:
        return osa("count of fields of active document")
    except RuntimeError as e:
        return f"? ({e})"


async def undo(times: int = 1) -> None:
    for _ in range(times):
        osa("undo active document")
    await asyncio.sleep(0.5)


def reject_all() -> bool:
    try:
        osa("reject all revisions active document")
        return True
    except RuntimeError as e:
        probe("reject all revisions", e)
        return False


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
        resolved = daemon.registry.resolve(doc)
        return (await resolved.backend._call(resolved.key, "tracked_changes"))["changes"]

    async def md(start=0, end=None):
        out = await tools.call("read", {"document": doc, "start": start, "end": end})
        return [line.split(" | ", 1)[1] for line in out.splitlines()[1:]]

    async def code(tool, args, settings=None):
        try:
            await tools.call(tool, {"document": doc, **args}, settings)
            return "ok"
        except OfficeError as e:
            return e.code
        except InvalidRequest:
            return "INVALID_REQUEST"

    async def set_link(settings=None, **args):
        return await tools.call("set_link", {"document": doc, **args}, settings)

    osa("set track revisions of active document to false")
    osa('set content of text object of active document to "Links\\rRead the docs and mail us.\\r'
        'Plain words to link later.\\rLast paragraph."')
    osa("set style of paragraph 1 of active document to style heading1")
    await asyncio.sleep(0.5)
    check("fixture reads as plain text", await md() == PLAIN, await md())

    # --- untracked: the fixture's links, through set_link itself ---
    f0 = fields()
    await set_link(NOMARK, text="the docs", url=DOCS, track=False)
    await set_link(NOMARK, text="mail us", url="mailto:help@example.com", track=False)
    now = await md()
    check("untracked add: read shows [text](url)", now[1] == LINKED, now)
    probe("fields before/after two links (links stored as fields?)", f"{f0} -> {fields()}")
    probe("hyperlink objects", osa("count of hyperlink objects of active document"))
    paras = (await tools.call("read", {"document": doc, "format": "json"}))["paragraphs"]
    check("hash and text ignore links", paras[1].text == "Read the docs and mail us.", paras[1].text)
    osa("set track revisions of active document to true")
    await asyncio.sleep(0.3)
    base, c0 = await md(), comments()

    # --- tracked add ---
    r0 = len(await revisions())
    r = await set_link(text="words", url="https://n.org/")
    check("tracked add: result", r["old_links"] == [] and r["tracked"] and bool(r.get("marker_comment_id")), r)
    check("tracked add: read", (await md(2, 3)) == ["Plain [words](https://n.org/) to link later."], await md(2, 3))
    probe("tracked add: new revisions", (await revisions())[r0:])
    check("tracked add: one marker comment", comments() == c0 + 1, comments())
    await undo()
    check("tracked add: one undo removes link and marker", await md() == base and comments() == c0, await md())
    await set_link(NOMARK, text="words", url="https://n.org/")
    if reject_all():
        await asyncio.sleep(0.5)
        check("tracked add: reject removes the link", await md() == base, await md())

    # --- tracked change, with expect_url ---
    r0 = len(await revisions())
    try:
        r = await set_link(text="the docs", url="https://n.org/", expect_url=DOCS)
        check("tracked change: result", r["old_links"] == [DOCS] and r["tracked"], r)
        check("tracked change: read", (await md(1, 2))[0].startswith("Read [the docs](https://n.org/) and"), await md(1, 2))
        probe("tracked change: new revisions", (await revisions())[r0:])
        await undo()
        check("tracked change: one undo restores the old URL", await md() == base and comments() == c0, await md())
        await set_link(NOMARK, text="the docs", url="https://n.org/", expect_url=DOCS)
        if reject_all():
            await asyncio.sleep(0.5)
            check("tracked change: reject restores the old URL", await md() == base, await md())
    except OfficeError as e:
        check("tracked change refused as untracked", e.code is ErrorCode.UNSUPPORTED, e)
    except Exception as e:  # noqa: BLE001  (a pane error: report and go on)
        check("tracked change ran", False, repr(e))
        await asyncio.sleep(0.5)

    # --- tracked remove ---
    r0 = len(await revisions())
    try:
        r = await set_link(text="mail us", url=None)
        check("tracked remove: result", r["old_links"] == ["mailto:help@example.com"] and r["tracked"], r)
        check("tracked remove: text kept", (await md(1, 2)) == ["Read [the docs](https://example.com/docs) and mail us."],
              await md(1, 2))
        probe("tracked remove: new revisions", (await revisions())[r0:])
        await undo()
        check("tracked remove: one undo restores the link", await md() == base and comments() == c0, await md())
        await set_link(NOMARK, text="mail us", url=None)
        if reject_all():
            await asyncio.sleep(0.5)
            check("tracked remove: reject restores the link", await md() == base, await md())
    except OfficeError as e:
        check("tracked remove refused as untracked", e.code is ErrorCode.UNSUPPORTED, e)
    except Exception as e:  # noqa: BLE001  (a pane error: report and go on)
        check("tracked remove ran", False, repr(e))
        await asyncio.sleep(0.5)

    # --- untracked change and remove (tracking off, track=false) ---
    osa("set track revisions of active document to false")
    await asyncio.sleep(0.3)
    r = await set_link(text="the docs", url="https://n.org/", expect_url=DOCS, track=False)
    check("untracked change", r["old_links"] == [DOCS] and not r["tracked"]
          and (await md(1, 2))[0].startswith("Read [the docs](https://n.org/) and"), await md(1, 2))
    await undo()
    check("untracked change: one undo restores", await md() == base and comments() == c0, await md())
    r = await set_link(text="mail us", url=None, track=False)
    check("untracked remove keeps the text", (await md(1, 2)) == ["Read [the docs](https://example.com/docs) and mail us."],
          await md(1, 2))
    await undo()
    check("untracked remove: one undo restores", await md() == base and comments() == c0, await md())
    osa("set track revisions of active document to true")
    await asyncio.sleep(0.3)

    # --- refusals ---
    check("user changed the link: CONFLICT_CHANGED",
          await code("set_link", {"text": "the docs", "url": "#x", "expect_url": "https://other.example/"})
          is ErrorCode.CONFLICT_CHANGED)
    check("partly covered link: UNSUPPORTED", await code("set_link", {"text": "docs", "url": "#x"}) is ErrorCode.UNSUPPORTED)
    for url in ("file:///etc/passwd", "javascript:alert(1)"):
        check(f"{url.split(':')[0]}: INVALID_REQUEST", await code("set_link", {"text": "words", "url": url}) == "INVALID_REQUEST")
    check("refusals wrote nothing", await md() == base and comments() == c0, await md())

    # --- replace_text keeps the link ---
    await tools.call("replace_text", {"document": doc, "old": "docs", "new": "manual"})
    now = await md(1, 2)
    check("replace inside a link keeps it", now[0].startswith("Read [the manual](https://example.com/docs) and"), now)
    await undo()
    await tools.call("replace_text", {"document": doc, "old": "mail us", "new": "write"})
    now = await md(1, 2)
    check("replace over a whole link keeps it", now[0].endswith("and [write](mailto:help@example.com)."), now)
    probe("replace whole link: revisions", (await revisions())[-4:])
    await undo()
    check("one undo each restores the links", await md() == base and comments() == c0, await md())

    # --- insert_paragraphs with links ---
    # Word keeps a line break as \v (B5), so read shows \v.
    content = f"{LINKED}\nNew [linked **text**](https://x.org/a_(b)), [top](#top)\\v*[c](mailto:c@d.e)* x"
    r0 = len(await revisions())
    r = await tools.call("insert_paragraphs", {"document": doc, "content": content, "text": "Last"})
    now = await md(4, 6)
    check("inserted links read back exactly", now == content.split("\n"), now)
    probe("insert: new revisions", (await revisions())[r0:])
    await undo()
    check("one undo removes the inserted paragraphs", await md() == base and comments() == c0, await md())

    # --- selection target ---
    osa("select (create range active document start 6 end 11)")  # "Links\r" is 6 characters: "Read " ...
    await asyncio.sleep(0.3)
    sel = await tools.call("get_selection", {"document": doc})
    if sel["text"]:
        r = await set_link(selection=True, url="#top")
        check("selection target", r["old_text"] == sel["text"], r)
        await undo()

    await daemon.close()
    print(f"\n{sum(results)}/{len(results)} checks passed")
    return 0 if all(results) else 1


sys.exit(asyncio.run(main()))
