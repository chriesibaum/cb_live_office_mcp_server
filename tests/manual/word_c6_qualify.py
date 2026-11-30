"""C6 qualification of Word desktop: scripted and manual checklist.

Unlike the A/B scripts, this one runs against the *installed* daemon (the
launchd agent from `cb-live-office setup`), as an agent session over the
daemon socket, so it qualifies the install as a user has it. AppleScript plays
the user where it can (test scaffolding only, D14); the rest are manual steps
you confirm with y/n. Sections: concurrent typing, shared undo, tracking off,
pane close/reopen, native attribution and no save. Prints one line per check
and a header with the versions to record in doc/operator-guide.md.

Run (macOS, after `cb-live-office setup`, daemon running):
    uv run python tests/manual/word_c6_qualify.py
then open a new blank Word document and the CB Live Office task pane (only
this one Word pane). The script overwrites that document's text, so use a
throw-away document. Not collected by pytest.
"""

import asyncio
import json
import platform
import subprocess
import sys
import uuid

from cb_live_office_mcp_server import __version__
from cb_live_office_mcp_server.ipc import RuntimePaths, default_runtime_dir

P1 = "Alpha paragraph where the user types."
P2 = "Beta paragraph the agent edits."
P3 = "Gamma paragraph with the lazy dog."
results = []


def osa(script: str) -> str:
    r = subprocess.run(["osascript", "-e", f'tell application "Microsoft Word"\n{script}\nend tell'],
                       capture_output=True, text=True, timeout=30)
    if r.returncode:
        raise RuntimeError(f"osascript: {r.stderr.strip()} ({script})")
    return r.stdout.strip()


def paras() -> list[str]:
    return osa("get content of text object of active document").rstrip("\r\n").replace("\r", "\n").split("\n")


def comments() -> list[tuple[str, str]]:
    n = int(osa("count of Word comments of active document"))
    return [(osa(f"get content of comment text of Word comment {i} of active document").rstrip("\r"),
             osa(f"get author of Word comment {i} of active document")) for i in range(1, n + 1)]


def revisions() -> int:
    return int(osa("count of revisions of active document"))


def revision_authors() -> set[str]:
    return {osa(f"get author of revision {i} of active document") for i in range(1, revisions() + 1)}


def tracking() -> str:
    return osa("get track revisions of active document")


def set_tracking(on: bool) -> None:
    osa(f"set track revisions of active document to {'true' if on else 'false'}")


def type_at_end_of(index: int, text: str) -> None:
    """Insert text before the mark of paragraph `index` (1-based), as typing would."""
    end = int(osa(f"get end of content of text object of paragraph {index} of active document")) - 1
    osa(f'insert text "{text}" at (create range active document start {end} end {end})')


def reset() -> None:
    set_tracking(False)
    try:
        osa("accept all revisions active document")
    except RuntimeError:
        pass
    osa(f'set content of text object of active document to "{P1}" & return & "{P2}" & return & "{P3}"')
    for i in range(int(osa("count of Word comments of active document")), 0, -1):
        osa(f"delete Word comment {i} of active document")
    osa("set saved of active document to false")
    if paras() != [P1, P2, P3] or comments() or revisions():
        raise RuntimeError(f"reset failed: {paras()} {comments()} {revisions()}")


def check(name, ok, detail=""):
    results.append(bool(ok))
    print(f"{'PASS' if ok else 'FAIL'}  {name}{'  -- ' + str(detail) if detail else ''}", flush=True)


async def ask(question: str) -> bool:
    answer = await asyncio.to_thread(input, f"  {question} [y/n] ")
    ok = answer.strip().lower().startswith("y")
    check(f"(manual) {question}", ok)
    return ok


async def prompt(text: str) -> None:
    await asyncio.to_thread(input, f"  {text} Then press Enter here. ")


class Session:
    """One agent session on the installed daemon, like a `serve` shim."""

    def __init__(self, reader, writer):
        self.reader, self.writer, self.n = reader, writer, 0

    @classmethod
    async def open(cls, paths: RuntimePaths, **settings):
        s = cls(*await asyncio.open_unix_connection(str(paths.socket), limit=2**24))
        hello = await s.request("hello", {"session": str(uuid.uuid4()), "name": "c6-qualify", **settings})
        if not hello["ok"]:
            raise RuntimeError(hello)
        return s

    async def request(self, method, params=None):
        self.n += 1
        self.writer.write(json.dumps({"id": self.n, "method": method, "params": params or {}}).encode() + b"\n")
        await self.writer.drain()
        return json.loads(await self.reader.readline())

    async def tool(self, name, **arguments):
        """The result, or the error code as a string."""
        r = await self.request("call_tool", {"name": name, "arguments": arguments})
        return r["result"] if r["ok"] else r["error"]["code"]

    async def error(self, name, **arguments):
        r = await self.request("call_tool", {"name": name, "arguments": arguments})
        return None if r["ok"] else r["error"]

    def close(self):
        self.writer.close()


async def word_doc(agent: Session, wait: float = 600) -> dict | None:
    loop = asyncio.get_running_loop()
    deadline = loop.time() + wait
    while loop.time() < deadline:
        docs = await agent.tool("list_documents")
        if isinstance(docs, list):
            word = [d for d in docs if d["editor"] == "word"]
            if word:
                return next((d for d in word if d["active"]), word[0])
        await asyncio.sleep(1)
    return None


async def main():
    paths = RuntimePaths(default_runtime_dir())
    try:
        agent = await Session.open(paths)
    except (FileNotFoundError, ConnectionRefusedError):
        print(f"no daemon at {paths.socket}: run `cb-live-office setup` (login item) "
              "or `cb-live-office daemon run`")
        return 1
    plain = await Session.open(paths, mark_edits="none")
    ping = await agent.request("ping")
    print(f"macOS {platform.mac_ver()[0]}, Word {osa('get version')} (build {osa('get build')}), "
          f"daemon {ping['result']['version']} (checkout {__version__})", flush=True)
    print("waiting for the Word task pane ...", flush=True)
    doc = await word_doc(agent)
    if doc is None:
        print("no Word pane within 10 minutes")
        return 1
    d = doc["id"]
    # The pane names unsaved documents 'Untitled', AppleScript 'Document1': match by content instead.
    marker = f"c6-{uuid.uuid4().hex[:8]}"
    set_tracking(False)
    try:
        osa("accept all revisions active document")
    except RuntimeError:
        pass
    osa(f'set content of text object of active document to "{marker}"')
    seen = await agent.tool("read", document=d, format="json")
    if not isinstance(seen, dict) or [p["text"] for p in seen["paragraphs"]] != [marker]:
        print(f"the pane's document {d} {doc['title']!r} is not Word's active document; use one pane only", seen)
        return 1
    print(f"pane connected: {d} {doc['title']!r}", flush=True)
    user = osa("get user name")
    initials = osa("get user initials")

    def read_texts(r):
        return [p["text"] for p in r["paragraphs"]] if isinstance(r, dict) else r

    async def shown():
        """Visible text through the pane (AppleScript includes tracked deletions)."""
        return read_texts(await agent.tool("read", document=d, format="json"))

    try:
        # --- 1. Concurrent typing -------------------------------------------
        print("\n1. Concurrent typing")
        reset()
        set_tracking(True)
        typed = "".join(f" k{i}" for i in range(12))

        def typist():
            for i in range(12):
                type_at_end_of(1, f" k{i}")

        async def agent_edits():
            out = []
            for old, new in (("Beta", "Delta"), ("lazy", "sleepy"), ("Gamma", "Omega")):
                out.append(await plain.tool("replace_text", document=d, old=old, new=new))
            return out

        edits, _ = await asyncio.gather(agent_edits(), asyncio.to_thread(typist))
        now = paras()  # raw text, tracked deletions included
        check("agent edits applied while the user types", all(isinstance(e, dict) for e in edits), edits)
        check("every keystroke kept, in order", now[0] == P1 + typed, now[0])
        check("tracked as insert + deletion", now[1:] == ["DeltaBeta paragraph the agent edits.",
                                                         "OmegaGamma paragraph with the sleepylazy dog."], now[1:])
        read = await shown()
        check("read sees the typing and the agent edits",
              read == [P1 + typed, "Delta paragraph the agent edits.", "Omega paragraph with the sleepy dog."], read)

        reset()
        start = int(osa("get start of content of text object of paragraph 2 of active document"))
        osa(f'set content of (create range active document start {start + 19} end {start + 24}) to "user"')
        set_tracking(True)
        err = await agent.error("replace_text", document=d, old="the agent edits", new="the robot edits")
        check("user changed the target first -> CONFLICT_NOT_FOUND, typing kept",
              err and err["code"] == "CONFLICT_NOT_FOUND" and paras()[1] == P2.replace("agent", "user"), err)

        reset()
        set_tracking(True)
        await prompt("Click at the end of the Gamma paragraph in Word, ready to type.")
        print("  Type a sentence in Word now: for 10 s the agent edits the Beta paragraph every second.", flush=True)
        for i in range(10):
            old, new = ("Beta", "Delta") if i % 2 == 0 else ("Delta", "Beta")
            r = await plain.tool("replace_text", document=d, old=old, new=new)
            if not isinstance(r, dict):
                check(f"agent edit {i + 1} during typing", False, r)
                break
            await asyncio.sleep(1)
        print("  Stop typing.", flush=True)
        await ask("Your typing went where you typed it, nothing was lost and the cursor never jumped?")

        # --- 2. Shared undo stack -------------------------------------------
        print("\n2. Shared undo stack")
        reset()
        set_tracking(True)
        type_at_end_of(1, " user-typed")
        r = await agent.tool("replace_text", document=d, old="Beta", new="Delta")
        check("agent edit with marker", isinstance(r, dict) and len(comments()) == 1, r)
        await prompt("Click into the Word document and press Cmd+Z once.")
        check("one Cmd+Z removes the agent edit and its marker, the user's typing stays",
              paras() == [P1 + " user-typed", P2, P3] and comments() == [], (paras(), comments()))
        await prompt("Press Cmd+Z once more in Word.")
        check("the next Cmd+Z undoes the user's own earlier typing (one stack, in order)",
              paras()[0] == P1, paras()[0])
        await prompt("Press Cmd+Shift+Z (redo) twice in Word.")
        check("redo restores the user's typing, then the agent edit and its marker",
              await shown() == [P1 + " user-typed", P2.replace("Beta", "Delta"), P3] and len(comments()) == 1,
              (await shown(), comments()))

        reset()
        set_tracking(True)
        first = (await agent.tool("read", document=d, format="json"))["paragraphs"][0]
        r = await agent.tool("insert_paragraphs", document=d, paragraph=first["index"], expect_hash=first["hash"],
                             position="after", content="## Inserted\n\n- one\n- two")
        if isinstance(r, dict):
            osa("undo active document")
            check("a multi-paragraph insert is one undo step", paras() == [P1, P2, P3] and comments() == [],
                  (paras(), comments()))
        else:
            check("insert_paragraphs for the undo check", False, r)

        # --- 3. Tracking off ------------------------------------------------
        print("\n3. Tracking off")
        reset()
        err = await agent.error("replace_text", document=d, old="Beta", new="Delta")
        check("default track=true with tracking off -> TRACKING_OFF, nothing written",
              err and err["code"] == "TRACKING_OFF" and paras() == [P1, P2, P3] and comments() == [], err)
        check("the hint asks the user, the switch is untouched", tracking() == "false", err and err.get("hint"))
        r = await agent.tool("replace_text", document=d, old="Beta", new="Delta", track=False)
        check("track=false edits untracked and keeps the switch off",
              isinstance(r, dict) and r.get("tracked") is False and revisions() == 0 and tracking() == "false",
              (r, revisions(), tracking()))
        osa("undo active document")
        check("untracked edit: one undo", paras() == [P1, P2, P3] and comments() == [], (paras(), comments()))
        t = await agent.tool("get_track_changes", document=d)
        check("get_track_changes reports off", isinstance(t, dict) and t.get("track_changes") is False, t)
        await prompt("Turn Track Changes ON in Word (Review tab).")
        t = await agent.tool("get_track_changes", document=d)
        check("get_track_changes follows the user's switch", isinstance(t, dict) and t.get("track_changes") is True, t)
        await prompt("Turn Track Changes OFF again in Word.")

        # --- 4. Pane close and reopen ---------------------------------------
        print("\n4. Pane close and reopen")
        reset()
        set_tracking(True)
        saved_before = osa("get saved of active document")
        await prompt("Close the CB Live Office task pane in Word (x in its title bar).")
        err = await agent.error("read", document=d)
        check("closed pane -> NO_EDITOR_CONNECTED with the open-pane hint",
              err and err["code"] == "NO_EDITOR_CONNECTED" and "pane" in (err.get("hint") or "").lower(), err)
        check("closing the pane left tracking and the saved flag alone",
              tracking() == "true" and osa("get saved of active document") == saved_before)
        await prompt("Reopen the pane: Home › Add-ins › CB Live Office.")
        again = await word_doc(agent, wait=120)
        check("the reopened pane connects", again is not None, again)
        if again:
            check("with a new id (ids are never reused)", again["id"] != d, again["id"])
            d = again["id"]
            read = read_texts(await agent.tool("read", document=d, format="json"))
            check("read works again, document unchanged", read == [P1, P2, P3], read)
            r = await agent.tool("replace_text", document=d, old="Beta", new="Delta")
            check("edits work again", isinstance(r, dict), r)
        await ask("The pane shows 'connected' and this session (c6-qualify) under Agent sessions?")

        # --- 5. Native attribution and no save ------------------------------
        print("\n5. Native attribution and no save")
        reset()
        set_tracking(True)
        # Word's native author (the signed-in account, not necessarily `user name`), from the user's own edits.
        type_at_end_of(3, " mine")
        native = revision_authors()
        osa('make new Word comment at active document with properties '
            '{comment text:"user note", scope:text object of paragraph 3 of active document}')
        native_comment = comments()[0][1]
        print(f"  Word's native author: revisions {native}, comments {native_comment!r} (user name {user!r})")
        await agent.tool("replace_text", document=d, old="Beta", new="Delta")
        await agent.tool("add_comment", document=d, anchor="Alpha", text="please check")
        c = [x for x in comments() if x[0] != "user note"]
        check("agent comments get Word's native author", c and all(a == native_comment for _, a in c),
              (native_comment, c))
        check("agent comments carry the label in their text",
              sorted(t for t, _ in c) == ["[Calvin & Hobbes] edited", "[Calvin & Hobbes] please check"], c)
        check("agent revisions get Word's native author", len(native) == 1 and revision_authors() == native,
              (native, revision_authors()))
        check("Word user name and initials unchanged",
              osa("get user name") == user and osa("get user initials") == initials)
        check("document never saved: still unsaved, no path",
              osa("get saved of active document") == "false" and osa("get path of active document") == "",
              (osa("get saved of active document"), osa("get path of active document")))
        await ask("Review pane: the change and comments show your name, as if you had made them?")
    finally:
        try:
            reset()
        except RuntimeError as e:
            print(f"cleanup: {e}")
        agent.close()
        plain.close()

    print(f"\n{sum(results)}/{len(results)} checks passed")
    return 0 if all(results) else 1


if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
