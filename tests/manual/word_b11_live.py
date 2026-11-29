"""B11 live check in Word: the session overview in the task pane.

A daemon in this process with only the Word bridge waits for a task pane, then
connects two shim sessions both named "claude-code" over the daemon socket,
makes one read and one conflicting replace, and disconnects one session. After
each step it asks you to compare the pane's "Agent sessions" list. The pane
must show both same-named sessions apart (UUID prefix), tool, document id,
outcome and time, and drop the disconnected one. The document is only read.

Run (macOS, after `cb-live-office dev-word-setup`; stop any running daemon first):
    CB_LIVE_OFFICE_WRITER=0 uv run python tests/manual/word_b11_live.py
then open any Word document with Track Changes on (otherwise the replace fails with
TRACKING_OFF, not a conflict) and the cb-live-office task pane.
Not collected by pytest.
"""

import asyncio
import json
import sys
import tempfile
import uuid
from pathlib import Path

from cb_live_office_mcp_server.certs import default_cert_paths
from cb_live_office_mcp_server.daemon import Daemon
from cb_live_office_mcp_server.ipc import RuntimePaths
from cb_live_office_mcp_server.word import WordBackend

results = []


class Shim:
    def __init__(self, reader, writer):
        self.reader, self.writer, self.n = reader, writer, 0

    async def call(self, method, params=None):
        self.n += 1
        self.writer.write(json.dumps({"id": self.n, "method": method, "params": params or {}}).encode() + b"\n")
        await self.writer.drain()
        return json.loads(await self.reader.readline())


async def shim(paths, name):
    s = Shim(*await asyncio.open_unix_connection(str(paths.socket)))
    sid = (await s.call("hello", {"session": str(uuid.uuid4()), "name": name}))["result"]["session"]["id"]
    return s, sid


async def ask(question):
    answer = await asyncio.to_thread(input, f"{question} [y/n] ")
    ok = answer.strip().lower().startswith("y")
    results.append(ok)
    print(f"{'PASS' if ok else 'FAIL'}  {question}", flush=True)


async def main():
    paths = RuntimePaths(Path(tempfile.mkdtemp(prefix="cblo-w-", dir="/tmp")))
    backend = WordBackend(default_cert_paths())
    daemon = Daemon(paths, [backend], idle_timeout=0)
    await daemon.start()
    print("daemon up on 127.0.0.1:47830; waiting for the Word task pane ...", flush=True)
    while not backend.status()["panes"]:
        await asyncio.sleep(0.5)
    try:
        await ask("Pane shows 'Agent sessions: 0' and an empty list?")
        a, sid_a = await shim(paths, "claude-code")
        b, sid_b = await shim(paths, "claude-code")
        print(f"sessions: A={sid_a[:8]}  B={sid_b[:8]}")
        await ask("Pane shows 2 sessions, 'claude-code (<A>)' and 'claude-code (<B>)', both 'no action yet'?")
        await a.call("call_tool", {"name": "read", "arguments": {}})
        reply = await b.call("call_tool", {"name": "replace_text",
                                           "arguments": {"old": "no such text 4711 xyz", "new": "x"}})
        print("B replace_text:", reply.get("error", {}).get("code"))
        await ask("A shows 'read w<n> · success · <time>', B 'replace_text w<n> · conflict (CONFLICT_NOT_FOUND)'?")
        a.writer.close()
        await asyncio.sleep(0.5)
        await ask("Pane shows 1 session, just 'claude-code: replace_text …' (no UUID needed now)?")
        b.writer.close()
        await asyncio.sleep(0.5)
        await ask("Pane shows 'Agent sessions: 0' again and the document is unchanged?")
    finally:
        await daemon.close()
    print(f"{sum(results)}/{len(results)} passed")
    return 0 if all(results) else 1


if __name__ == "__main__":
    sys.exit(asyncio.run(main()))
