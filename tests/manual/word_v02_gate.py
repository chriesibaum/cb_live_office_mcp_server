"""v0.2 gate in Word desktop: tool inventory, EDITOR_BUSY and 50-page latency.

Runs against the *installed* daemon as one agent session (like C6), with the
same checks as the Writer gate (`tests/gate.py`). Sections:
1. tool list = §6 inventory, no save/tracking/accept/reject tool;
2. every tool once on a small document (tracking on);
3. EDITOR_BUSY: you open a modal dialog in Word; a read and an edit sent
   meanwhile must give EDITOR_BUSY (up to 30 s each) and the edit must not
   land after you close it;
4. latency on a 50-page document (filled through the daemon, untracked),
   then the same edits with tracking on. Prints a table to record.

Run (macOS, after `cb-live-office setup`, daemon running):
    uv run python tests/manual/word_v02_gate.py
then open a new blank Word document and the CB Live Office task pane (only
this pane). The script overwrites that document, so use a throw-away one.
Not collected by pytest.
"""

import asyncio
import platform
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

from cb_live_office_mcp_server.errors import ErrorCode, OfficeError  # noqa: E402
from cb_live_office_mcp_server.ipc import RuntimePaths, default_runtime_dir  # noqa: E402
from tests import gate  # noqa: E402
from tests.manual.word_c6_qualify import Session, osa, set_tracking, word_doc  # noqa: E402

results = []


def check(name, ok, detail=""):
    results.append(bool(ok))
    print(f"{'PASS' if ok else 'FAIL'}  {name}{'  -- ' + str(detail) if detail else ''}", flush=True)


def caller(session):
    async def call(name, args):
        r = await session.request("call_tool", {"name": name, "arguments": args})
        if not r["ok"]:
            e = r["error"]
            code = e.get("code")
            raise OfficeError(ErrorCode(code) if code in ErrorCode.__members__ else ErrorCode.UNSUPPORTED,
                              e.get("message", ""))
        return r["result"]
    return call


async def select(paragraph, start, end):
    base = int(osa(f"get start of content of text object of paragraph {paragraph + 1} of active document"))
    osa(f"select (create range active document start {base + start} end {base + end})")


def clear(text="Seed"):
    set_tracking(False)
    try:
        osa("accept all revisions active document")
    except RuntimeError:
        pass
    for i in range(int(osa("count of Word comments of active document")), 0, -1):
        osa(f"delete Word comment {i} of active document")
    osa(f'set content of text object of active document to "{text}"')


async def fill(call, d, chunks):
    first = (await call("read", {"document": d, "format": "json"}))["paragraphs"][0]
    anchor = {"paragraph": first["index"], "expect_hash": first["hash"], **({"id": first["id"]} if "id" in first else {})}
    for chunk in chunks:
        r = await call("insert_paragraphs", {"document": d, "content": chunk, "position": "after", "track": False,
                                             **anchor})
        last = r["paragraphs"][-1]
        anchor = {"paragraph": last["index"], "expect_hash": last["hash"], **({"id": last["id"]} if "id" in last else {})}


async def main():
    paths = RuntimePaths(default_runtime_dir())
    try:
        agent = await Session.open(paths)
    except (FileNotFoundError, ConnectionRefusedError):
        print(f"no daemon at {paths.socket}: run `cb-live-office setup` or `cb-live-office daemon run`")
        return 1
    plain = await Session.open(paths, mark_edits="none")
    call, call_plain = caller(agent), caller(plain)
    ping = await agent.request("ping")
    print(f"macOS {platform.mac_ver()[0]}, Word {osa('get version')} (build {osa('get build')}), "
          f"daemon {ping['result']['version']}", flush=True)

    print("\n1. Tool inventory")
    names = [t["name"] for t in (await agent.request("list_tools"))["result"]]
    check("tool list is the §6 inventory", names == gate.TOOLS, names)
    check("no save, tracking-toggle or accept/reject tool", gate.forbidden(names) == [], gate.forbidden(names))

    print("waiting for the Word task pane ...", flush=True)
    doc = await word_doc(agent)
    if doc is None:
        print("no Word pane within 10 minutes")
        return 1
    d = doc["id"]
    clear()
    seen = await call("read", {"document": d, "format": "json"})
    if [p["text"] for p in seen["paragraphs"]] != ["Seed"]:
        print(f"the pane's document {d} is not Word's active document; use one pane only")
        return 1
    try:
        print("\n2. Every tool once (tracking on)")
        await fill(call_plain, d, ["# Gate heading\n\nBody text for the gate."])
        set_tracking(True)
        problems = await gate.inventory(call, d, select)
        check("all 15 tools work in Word", problems == [], problems)

        print("\n3. EDITOR_BUSY")
        clear()
        await fill(call_plain, d, ["Busy check paragraph."])
        await asyncio.to_thread(input, "  In Word, open Format > Font… and leave the dialog open. Then press Enter. ")
        t = time.perf_counter()
        try:
            await call("read", {"document": d})
            check("read with a dialog open gives EDITOR_BUSY", False, "answered (Word was not blocked)")
        except OfficeError as exc:
            check("read with a dialog open gives EDITOR_BUSY", exc.code is ErrorCode.EDITOR_BUSY,
                  f"{exc.code} after {time.perf_counter() - t:.0f}s")
        edit_busy = False
        try:
            await call_plain("replace_text", {"document": d, "old": "Busy", "new": "Late", "track": False})
        except OfficeError as exc:
            edit_busy = exc.code is ErrorCode.EDITOR_BUSY
        check("edit with a dialog open gives EDITOR_BUSY", edit_busy)
        await asyncio.to_thread(input, "  Close the dialog (Cancel). Then press Enter. ")
        await asyncio.sleep(3)
        text = [p["text"] for p in (await call("read", {"document": d, "format": "json"}))["paragraphs"]]
        if edit_busy:
            check("the busy edit did not land after the dialog closed", text == ["Seed", "Busy check paragraph."],
                  text)

        print("\n4. Latency on 50 pages")
        clear()
        await fill(call_plain, d, gate.big_markdown())
        total = (await call("read", {"document": d, "format": "json", "start": 0, "end": 1}))["total"]
        pages = osa("get (compute statistics active document statistic statistic pages)")
        print(f"  {total} paragraphs, {pages} pages", flush=True)
        set_tracking(True)
        table = await gate.latency(call, d)
        print(gate.format_latency(table), flush=True)
        typical = ["read 20 paragraphs", "read section", "find", "replace_text", "add_comment", "insert_paragraphs"]
        check("typical read/edit median < 500 ms", all(table[op]["median"] < gate.TARGET_MS for op in typical))
    finally:
        agent.close()
        plain.close()

    print(f"\n{sum(results)}/{len(results)} passed")
    return 0 if all(results) else 1


if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
