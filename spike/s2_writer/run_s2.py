#!/usr/bin/env python3
"""S2 spike harness: Writer on macOS.

Starts an *isolated* LibreOffice (throw-away profile, so the user's running
LibreOffice and profile are untouched), opens the fixture as a new unsaved
document, starts lo_helper.py inside soffice and drives it over the helper's
Unix socket. Prints a check table and writes results/s2-results.json.

Usage: python3 run_s2.py [--headless] [--keep] [--soffice PATH]
"""

import argparse
import datetime
import json
import os
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
DEFAULT_SOFFICE = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
LABEL = "Calvin & Hobbes"
PROFILE_USER = ("S2", "Tester")

XCU = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.UserProfile/Data"><prop oor:name="givenname" oor:op="fuse"><value>{gn}</value></prop></item>
<item oor:path="/org.openoffice.UserProfile/Data"><prop oor:name="sn" oor:op="fuse"><value>{sn}</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Misc"><prop oor:name="FirstRun" oor:op="fuse"><value>false</value></prop></item>
<item oor:path="/org.openoffice.Office.Common/Misc"><prop oor:name="ShowTipOfTheDay" oor:op="fuse"><value>false</value></prop></item>
<item oor:path="/org.openoffice.Setup/Office"><prop oor:name="ooSetupInstCompleted" oor:op="fuse"><value>true</value></prop></item>
</oor:items>
"""


class RpcFailure(Exception):
    def __init__(self, err):
        super().__init__(err.get("message"))
        self.err = err
        self.kind = (err.get("data") or {}).get("error")


class Client:
    def __init__(self, path):
        self.sock = socket.socket(socket.AF_UNIX, socket.SOCK_STREAM)
        self.sock.connect(path)
        self.sock.settimeout(30)
        self.f = self.sock.makefile("rwb", buffering=0)
        self.n = 0

    def call(self, method, **params):
        self.n += 1
        self.f.write((json.dumps({"jsonrpc": "2.0", "id": self.n, "method": method,
                                  "params": params}) + "\n").encode())
        resp = json.loads(self.f.readline())
        if "error" in resp:
            raise RpcFailure(resp["error"])
        return resp["result"]

    def timed(self, method, **params):
        t = time.perf_counter()
        r = self.call(method, **params)
        return r, (time.perf_counter() - t) * 1000


class Checks:
    def __init__(self):
        self.rows = []

    def check(self, name, ok, detail=""):
        self.rows.append({"check": name, "ok": bool(ok), "detail": detail})
        print(f"  [{'PASS' if ok else 'FAIL'}] {name}" + (f" — {detail}" if detail else ""))
        return ok

    def note(self, name, detail):
        self.rows.append({"check": name, "ok": None, "detail": detail})
        print(f"  [NOTE] {name} — {detail}")


def expect_error(c, kind, method, **params):
    try:
        c.call(method, **params)
    except RpcFailure as e:
        return e.kind == kind, e.kind
    return False, "no error"


def make_profile(root):
    user = root / "user"
    (user / "Scripts" / "python").mkdir(parents=True)
    shutil.copy(HERE / "lo_helper.py", user / "Scripts" / "python" / "lo_helper.py")
    (user / "registrymodifications.xcu").write_text(XCU.format(gn=PROFILE_USER[0], sn=PROFILE_USER[1]))


def wait_for(fn, timeout=60, step=0.25):
    end = time.time() + timeout
    last = None
    while time.time() < end:
        try:
            r = fn()
            if r:
                return r
        except Exception as e:  # noqa: BLE001
            last = e
        time.sleep(step)
    raise TimeoutError(f"timed out; last error: {last}")


def run(c, ck, workdir):
    results = {}
    hello = c.call("hello")
    results["hello"] = hello
    ck.note("LibreOffice build", f"{hello['libreoffice']} · Python {hello['python']} · RPC thread {hello['thread']}")

    docs = wait_for(lambda: c.call("list_documents"))
    doc = docs[0]
    d = doc["id"]
    results["document"] = doc
    ck.check("document discovered over UNO (not opened by helper)", True, f"title={doc['title']!r}")
    ck.check("document is unsaved (no URL)", doc["url"] == "", f"url={doc['url']!r}")
    ck.check("tracking state read (fixture has it on)", doc["track_changes"] is True)
    profile = c.call("test.user_profile")
    ck.note("profile user", f"{profile['givenname']} {profile['sn']}")

    # ---- read
    paras, ms = c.timed("get_paragraphs", doc=d)
    results["paragraphs_before"] = paras
    ck.check("read paragraphs", len(paras) == 5 and paras[1]["text"].startswith("The quick"),
             f"{len(paras)} paragraphs, {ms:.1f} ms")
    one = c.call("get_paragraphs", doc=d, start=1, end=2)
    ck.check("read single paragraph interval", len(one) == 1 and one[0]["index"] == 1)
    c.call("test.type_text", doc=d, paragraph=4, text=" (typed)")
    p4 = c.call("get_paragraphs", doc=d, start=4, end=5)[0]
    ck.check("read sees unsaved typing", p4["text"].endswith("(typed)"), repr(p4["text"]))

    ann_props = c.call("annotation_properties", doc=d)
    results["annotation_properties"] = ann_props
    ck.note("Annotation properties", ", ".join(ann_props))

    # ---- error paths write nothing
    before = c.call("test.undo_state", doc=d)
    ok, k = expect_error(c, "CONFLICT_NOT_FOUND", "replace_text", doc=d, old="no such text", new="x")
    ck.check("missing text -> CONFLICT_NOT_FOUND", ok, k)
    ok, k = expect_error(c, "AMBIGUOUS", "replace_text", doc=d, old="Duplicate phrase", new="x")
    ck.check("duplicate text -> AMBIGUOUS", ok, k)
    c.call("test.set_record_changes", doc=d, on=False)   # simulate the user
    ok, k = expect_error(c, "TRACKING_OFF", "replace_text", doc=d, old="lazy dog", new="x")
    ck.check("track=true with tracking off -> TRACKING_OFF", ok, k)
    c.call("test.set_record_changes", doc=d, on=True)
    after = c.call("test.undo_state", doc=d)
    ck.check("failed edits add no undo entries", after["undo"] == before["undo"])

    # ---- tracked replacement + marker comment, single undo
    undo0 = c.call("test.undo_state", doc=d)["undo"]
    red0 = c.call("test.redlines", doc=d)
    com0 = c.call("list_comments", doc=d)
    r, ms = c.timed("replace_text", doc=d, old="lazy dog", new="sleepy cat", agent_label=LABEL)
    results["replace"] = r
    ck.check("tracked replace_text succeeded", r["paragraph"] == 1, f"{ms:.1f} ms")
    ck.check("marker anchored on new text", r["anchor_text"] == "sleepy cat", repr(r["anchor_text"]))
    ck.check("marker text", r["marker"]["content"] == f"[{LABEL}] edited")
    expect_author = f"{PROFILE_USER[0]} {PROFILE_USER[1]}"
    ck.note("marker author (helper never sets it)", repr(r["marker"]["author"]))
    red1 = c.call("test.redlines", doc=d)
    results["redlines_after_replace"] = red1
    types = sorted(x["type"] for x in red1[len(red0):]) if len(red1) >= len(red0) else []
    ck.check("replacement recorded as revisions", {"Delete", "Insert"} <= set(x["type"] for x in red1),
             json.dumps(red1))
    ck.check("revision author = profile user (not agent)",
             all(x["author"] == expect_author for x in red1), "")
    p1 = c.call("get_paragraphs", doc=d, start=1, end=2)[0]
    results["paragraph_after_replace"] = p1
    ck.note("raw paragraph text with tracked deletion", repr(p1["text"]))
    ck.check("visible text excludes tracked deletion",
             p1["visible_text"] == "The quick brown fox jumps over the sleepy cat.", repr(p1["visible_text"]))
    undo1 = c.call("test.undo_state", doc=d)["undo"]
    ck.check("replace+marker is exactly one undo step", len(undo1) == len(undo0) + 1,
             f"top={undo1[0]!r}" if undo1 else "")
    c.call("test.undo", doc=d)
    p1u = c.call("get_paragraphs", doc=d, start=1, end=2)[0]
    ck.check("one undo restores text", p1u["text"] == paras[1]["text"], repr(p1u["text"]))
    ck.check("one undo removes marker", c.call("list_comments", doc=d) == com0)
    ck.check("one undo removes revisions", c.call("test.redlines", doc=d) == red0)

    # custom label / no marker
    r2 = c.call("replace_text", doc=d, old="lazy dog", new="lazy hound", agent_label="Bot X")
    ck.check("custom label marker", r2["marker"]["content"] == "[Bot X] edited")
    c.call("test.undo", doc=d)
    n_com = len(c.call("list_comments", doc=d))
    r3 = c.call("replace_text", doc=d, old="lazy dog", new="lazy pup", mark_edits="none")
    ck.check("mark_edits=none adds no comment",
             r3["marker"] is None and len(c.call("list_comments", doc=d)) == n_com)
    c.call("test.undo", doc=d)
    # untracked edit honours the switch and never toggles it
    c.call("test.set_record_changes", doc=d, on=False)
    red_before = c.call("test.redlines", doc=d)
    c.call("replace_text", doc=d, old="lazy dog", new="lazy wolf", track=False, mark_edits="none")
    ck.check("track=false edit leaves tracking off and records no revision",
             c.call("get_track_changes", doc=d) is False and c.call("test.redlines", doc=d) == red_before)
    c.call("test.undo", doc=d)
    c.call("test.set_record_changes", doc=d, on=True)

    # ---- comments
    cm = c.call("add_comment", doc=d, anchor="conversation channel", text="Is this clear?")
    results["comment"] = cm
    ck.check("add_comment anchored", cm["anchor_text"] == "conversation channel", repr(cm["anchor_text"]))
    ck.check("comment text carries label", cm["content"] == f"[{LABEL}] Is this clear?")
    ck.note("comment author (helper never sets it)", repr(cm["author"]))
    ck.note("comment date", repr(cm["date"]))
    ck.check("comment has a name for addressing", bool(cm["name"]), repr(cm["name"]))

    # replies (independent of resolution)
    try:
        rep = c.call("add_comment", doc=d, reply_to=cm["name"], text="Yes, reply.")
        results["reply"] = rep
        ck.check("reply created", rep["content"] == f"[{LABEL}] Yes, reply.")
        ck.check("reply ParentName points at parent", rep["parent_name"] == cm["name"],
                 f"parent_name={rep['parent_name']!r}")
        listed = {x["name"]: x for x in c.call("list_comments", doc=d)}
        ck.check("list_comments shows thread relation",
                 listed.get(rep["name"], {}).get("parent_name") == cm["name"])
    except RpcFailure as e:
        ck.check("reply supported", False, f"{e.kind}: {e}")

    # resolution (separate comment, independent of replies)
    cm2 = c.call("add_comment", doc=d, anchor="quick brown fox", text="Resolve me.")
    try:
        res = c.call("resolve_comment", doc=d, name=cm2["name"])
        ck.check("resolve_comment sets Resolved", res["resolved"] is True)
        others = [x for x in c.call("list_comments", doc=d) if x["name"] != cm2["name"]]
        ck.check("resolution does not affect other comments", all(not x["resolved"] for x in others))
        res2 = c.call("resolve_comment", doc=d, name=cm2["name"], resolved=False)
        ck.check("resolution can be reverted", res2["resolved"] is False)
        c.call("resolve_comment", doc=d, name=cm2["name"])
    except RpcFailure as e:
        ck.check("resolve supported", False, f"{e.kind}: {e}")

    # stored model check on an exported *copy*
    mod_before = c.call("list_documents")[0]["modified"]
    url_before = c.call("list_documents")[0]["url"]
    copy = workdir / "s2-copy.fodt"
    c.call("test.export_flat_copy", doc=d, path=str(copy))
    docinfo = c.call("list_documents")[0]
    ck.check("export of copy leaves document unsaved/modified state",
             docinfo["url"] == url_before and docinfo["modified"] == mod_before)
    xml = copy.read_text(encoding="utf-8")
    anns = re.findall(r"<office:annotation\b[^>]*>", xml)
    results["stored_annotations"] = anns
    ck.check("copy stores reply parent", any("parent-name" in a for a in anns), "")
    ck.check("copy stores resolved flag", any('resolved="true"' in a for a in anns), "")
    ck.note("stored annotation tags", " | ".join(anns))

    results["final_document"] = c.call("list_documents")[0]
    ck.note("modified flag after agent edits", str(results["final_document"]["modified"]))
    ck.check("document still unsaved at end", results["final_document"]["url"] == "")
    return results


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--soffice", default=DEFAULT_SOFFICE)
    ap.add_argument("--headless", action="store_true")
    ap.add_argument("--keep", action="store_true", help="leave LibreOffice running")
    ap.add_argument("--threading", choices=["main", "worker"], default="main",
                    help="run UNO calls on soffice's main thread (default) or the socket thread")
    a = ap.parse_args()

    work = Path(tempfile.mkdtemp(prefix="cblo-s2-"))
    make_profile(work / "profile")
    sock = str(work / "lo-helper.sock")
    env = dict(os.environ, CBLO_SOCKET=sock, CBLO_THREADING=a.threading)
    cmd = [a.soffice, f"-env:UserInstallation={(work / 'profile').as_uri()}",
           "--norestore", "--nologo", "--nolockcheck"]
    if a.headless:
        cmd.append("--headless")
    cmd += ["-n", str(HERE / "fixtures" / "s2.fodt"),
            "vnd.sun.star.script:lo_helper.py$start?language=Python&location=user"]
    print(f"workdir: {work}")
    proc = subprocess.Popen(cmd, env=env, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    ck = Checks()
    results = {}
    try:
        wait_for(lambda: os.path.exists(sock), timeout=90)
        c = Client(sock)
        print("checks:")
        results = run(c, ck, work)
    finally:
        if not a.keep:
            proc.kill()
            proc.wait()
    out = HERE / "results"
    out.mkdir(exist_ok=True)
    payload = {"date": datetime.datetime.now().isoformat(timespec="seconds"),
               "mode": ("headless" if a.headless else "visible") + "-" + a.threading,
               "macos": subprocess.run(["sw_vers", "-productVersion"], capture_output=True,
                                       text=True).stdout.strip(),
               "checks": ck.rows, "observations": results}
    path = out / f"s2-results-{payload['mode']}.json"
    path.write_text(json.dumps(payload, indent=2, ensure_ascii=False))
    failed = [r for r in ck.rows if r["ok"] is False]
    print(f"\n{sum(1 for r in ck.rows if r['ok'])} passed, {len(failed)} failed -> {path}")
    if not a.keep:
        shutil.rmtree(work, ignore_errors=True)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
