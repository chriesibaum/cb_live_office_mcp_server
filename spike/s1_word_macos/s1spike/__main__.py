"""S1 spike CLI.

    uv run python -m s1spike certs [--trust]   # create local CA + localhost cert
    uv run python -m s1spike sideload          # write manifest into Word's wef folder
    uv run python -m s1spike serve             # run the HTTPS/WSS bridge
    uv run python -m s1spike call METHOD [JSON]
    uv run python -m s1spike verify [--undo applescript|keystroke|manual|skip]
    uv run python -m s1spike s3 [--confirm] [--no-annotation]   # S3 evidence run
"""

from __future__ import annotations

import argparse
import asyncio
import datetime as dt
import json
import logging
import os
import ssl
import subprocess
import sys
from pathlib import Path
from typing import Any

from websockets.asyncio.client import connect

from . import certs, manifest
from .server import DEFAULT_PORT, BridgeServer

ROOT = Path(__file__).resolve().parent.parent
STATE = Path(os.environ.get("S1_STATE_DIR", ROOT / ".state"))
RESULTS = ROOT / "results"

AGENT_LABEL = "Calvin & Hobbes"
FIXTURE = [
    "S1 spike fixture - do not save.",
    "The quick brown fox jumps over the lazy dog.",
    "Pack my box with five dozen liquor jugs.",
    "Sphinx of black quartz, judge my vow.",
]


# ---- state ---------------------------------------------------------------
def write_state(port: int, token: str) -> None:
    STATE.mkdir(parents=True, exist_ok=True)
    os.chmod(STATE, 0o700)
    f = STATE / "bridge.json"
    fd = os.open(f, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, "w") as fh:
        json.dump({"port": port, "token": token, "pid": os.getpid()}, fh)


def read_state() -> dict[str, Any]:
    try:
        return json.loads((STATE / "bridge.json").read_text())
    except FileNotFoundError:
        sys.exit("bridge not running (no .state/bridge.json); start it with `python -m s1spike serve`")


class Control:
    """Control-role client for the bridge."""

    def __init__(self, port: int, token: str, cafile: Path):
        self.url = f"wss://localhost:{port}/ws?role=control&token={token}"
        self.ssl = ssl.create_default_context(cafile=str(cafile))
        self._n = 0

    async def __aenter__(self):
        self.ws = await connect(self.url, ssl=self.ssl, max_size=8 * 1024 * 1024)
        return self

    async def __aexit__(self, *exc):
        await self.ws.close()

    async def call(self, method: str, params: dict | None = None) -> Any:
        self._n += 1
        await self.ws.send(json.dumps({"type": "call", "id": self._n, "method": method, "params": params or {}}))
        msg = json.loads(await self.ws.recv())
        if msg.get("error"):
            raise RuntimeError(f"{msg['error']['code']}: {msg['error']['message']}")
        return msg["result"]


def control() -> Control:
    st = read_state()
    return Control(st["port"], st["token"], certs.CertPaths(STATE / "certs").ca_cert)


# ---- commands ------------------------------------------------------------
def cmd_certs(args) -> None:
    paths = certs.ensure_certs(STATE / "certs", force=args.force)
    print(f"CA:   {paths.ca_cert}\nleaf: {paths.cert}")
    if certs.is_trusted(paths):
        print("trusted: yes")
        return
    cmd = certs.trust_command(paths)
    if args.trust:
        print("running:", " ".join(cmd), "(macOS will ask for your login password)")
        subprocess.run(cmd, check=True)
        print("trusted:", "yes" if certs.is_trusted(paths) else "NO")
    else:
        print("trusted: no — run with --trust, or manually:\n  " + " ".join(cmd))


def cmd_sideload(args) -> None:
    target = manifest.sideload(f"https://localhost:{args.port}")
    print(f"manifest written: {target}\nRestart Word, then Insert › Add-ins › My Add-ins › Developer Add-ins.")


async def cmd_serve(args) -> None:
    paths = certs.ensure_certs(STATE / "certs")
    srv = BridgeServer(certfile=paths.cert, keyfile=paths.key, port=args.port)
    await srv.start()
    write_state(srv.port, srv.token)
    print(f"bridge on {srv.origin} — open the S1 pane in Word", flush=True)
    try:
        await asyncio.Future()
    finally:
        (STATE / "bridge.json").unlink(missing_ok=True)
        await srv.close()


async def cmd_call(args) -> None:
    async with control() as c:
        print(json.dumps(await c.call(args.method, json.loads(args.params) if args.params else {}), indent=2))


def word_undo(method: str) -> str:
    if method == "applescript":
        script = 'tell application "Microsoft Word" to undo active document'
    elif method == "keystroke":
        script = (
            'tell application "Microsoft Word" to activate\n'
            'delay 0.5\n'
            'tell application "System Events" to keystroke "z" using command down'
        )
    elif method == "manual":
        input("Switch to Word, press ⌘Z exactly once, then press Enter here… ")
        return "manual ⌘Z"
    else:
        return "skipped"
    res = subprocess.run(["osascript", "-e", script], capture_output=True, text=True)
    if res.returncode != 0:
        raise RuntimeError(f"undo via {method} failed: {res.stderr.strip()}")
    return f"osascript {method}: {res.stdout.strip()}"


async def run_variant(c: Control, name: str, para: int, old: str, new: str, split_sync: bool, undo: str) -> dict:
    marker = f"[{AGENT_LABEL}] edited"
    v: dict[str, Any] = {"name": name, "paragraph": para, "old": old, "new": new, "split_sync": split_sync}
    before = await c.call("snapshot")
    v["read_paragraph"] = before["paragraphs"][para]
    v["edit"] = await c.call("replace_text", {"old": old, "new": new, "within_paragraph": para, "comment": marker, "split_sync": split_sync})
    after = await c.call("snapshot")
    new_comments = [x for x in after["comments"] if x["id"] not in {y["id"] for y in before["comments"]}]
    v["after"] = {
        "paragraph": after["paragraphs"][para],
        "new_comments": new_comments,
        "tracked_changes": after["trackedChanges"],
    }
    v["checks"] = {
        "text_replaced": new in after["paragraphs"][para]["text"],
        "tracking_on": after["tracking"] != "Off",
        "revisions_recorded": bool(after["trackedChanges"]) if after["trackedChanges"] is not None else None,
        "marker_comment_added": any(x["content"] == marker for x in new_comments),
        "marker_anchor": new_comments[0]["anchor"] if new_comments else None,
    }
    await asyncio.sleep(0.5)
    v["undo_method"] = word_undo(undo)
    if undo != "skip":
        await asyncio.sleep(1.0)
        und = await c.call("snapshot")
        v["after_undo"] = {"paragraph": und["paragraphs"][para], "comments": len(und["comments"]), "tracked_changes": und["trackedChanges"]}
        v["checks"]["undo_restored_text"] = und["paragraphs"][para]["text"] == before["paragraphs"][para]["text"]
        v["checks"]["undo_removed_marker"] = len(und["comments"]) == len(before["comments"])
        v["checks"]["one_undo_removes_both"] = v["checks"]["undo_restored_text"] and v["checks"]["undo_removed_marker"]
    return v


async def cmd_verify(args) -> None:
    report: dict[str, Any] = {"started": dt.datetime.now().isoformat(timespec="seconds")}
    report["word_bundle_version"] = subprocess.run(
        ["defaults", "read", "/Applications/Microsoft Word.app/Contents/Info.plist", "CFBundleVersion"],
        capture_output=True, text=True,
    ).stdout.strip()
    report["cert_trusted"] = certs.is_trusted(certs.CertPaths(STATE / "certs"))
    async with control() as c:
        status = await c.call("server.status")
        if not status["panes"]:
            sys.exit("no pane connected — open the S1 spike task pane in an unsaved Word document")
        report["info"] = await c.call("info")
        if report["info"]["documentUrl"]:
            sys.exit(f"document is saved at {report['info']['documentUrl']!r}; use a new unsaved document")
        report["fixture"] = await c.call("prepare_fixture", {"paragraphs": FIXTURE})
        report["tracking_initial"] = (await c.call("get_tracking"))["mode"]
        if report["tracking_initial"] == "Off":
            # Spike-only: the product never toggles tracking (D18).
            await c.call("set_tracking", {"mode": "TrackAll"})
        report["variants"] = [
            await run_variant(c, "single_sync", 1, "quick brown fox", "slow green turtle", False, args.undo),
            await run_variant(c, "split_sync", 2, "five dozen", "six dozen", True, args.undo),
        ]
        final = await c.call("info")
        report["still_unsaved"] = final["documentUrl"] == ""
        report["finished"] = dt.datetime.now().isoformat(timespec="seconds")

    RESULTS.mkdir(exist_ok=True)
    out = RESULTS / f"s1-verify-{dt.datetime.now():%Y%m%d-%H%M%S}.json"
    out.write_text(json.dumps(report, indent=2, ensure_ascii=False))
    print(json.dumps({v["name"]: v["checks"] for v in report["variants"]}, indent=2))
    print(f"report: {out}")


async def cmd_s3(args) -> None:
    from .s3 import run_s3

    async with control() as c:
        await run_s3(c, args)


def main() -> None:
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    p = argparse.ArgumentParser(prog="s1spike")
    sub = p.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("certs"); s.add_argument("--trust", action="store_true"); s.add_argument("--force", action="store_true")
    s = sub.add_parser("sideload"); s.add_argument("--port", type=int, default=DEFAULT_PORT)
    s = sub.add_parser("serve"); s.add_argument("--port", type=int, default=DEFAULT_PORT)
    s = sub.add_parser("call"); s.add_argument("method"); s.add_argument("params", nargs="?")
    s = sub.add_parser("verify"); s.add_argument("--undo", choices=["applescript", "keystroke", "manual", "skip"], default="applescript")
    s = sub.add_parser("s3"); s.add_argument("--confirm", action="store_true"); s.add_argument("--no-annotation", action="store_true"); s.add_argument("--reset", action="store_true", help="empty the scratch document first")
    args = p.parse_args()
    match args.cmd:
        case "certs": cmd_certs(args)
        case "sideload": cmd_sideload(args)
        case "serve": asyncio.run(cmd_serve(args))
        case "call": asyncio.run(cmd_call(args))
        case "verify": asyncio.run(cmd_verify(args))
        case "s3": asyncio.run(cmd_s3(args))


if __name__ == "__main__":
    main()
