#!/usr/bin/env python3
"""S3 harness, Writer half: capability evidence on LibreOffice.

Runs on its own, separate from the S2 checks. It starts an isolated
LibreOffice (throw-away profile), opens fixtures/s3.fodt as an unsaved
document, starts lo_helper.py inside soffice and checks:

  A. stable paragraph IDs when preceding text moves
  B. native attribution of revisions and comments (F13)
  C. the agent cursor in the status bar leaves the document untouched

Usage: python3 run_s3.py [--headless] [--keep] [--confirm] [--hold N] [--screenshot] [--soffice PATH]
Writes results/s3-results-<mode>.json.
"""

import argparse
import datetime
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

from run_s2 import DEFAULT_SOFFICE, HERE, LABEL, PROFILE_USER, Checks, Client, RpcFailure, make_profile, wait_for

TARGET = "Target paragraph whose ID must survive."
CURSOR_TEXT = f"{LABEL} is editing: S3 spike fixture › Target paragraph whose ID…"
# State fields the agent cursor must leave unchanged (spec §5.2 hard rule).
CURSOR_FIELDS = ("selection", "view_cursor", "modified", "undo", "redo", "fingerprint",
                 "redlines", "comments", "doc_props", "track_changes")


def by_text(ids, text):
    return next(p for p in ids if p["text"] == text)


def resolve(c, d, pid):
    try:
        return c.call("s3.resolve_id", doc=d, id=pid)
    except RpcFailure as e:
        return {"error": e.kind, "data": e.err.get("data")}


def mutate(c, d, **kw):
    return c.call("test.s3_mutate", doc=d, **kw)


def ids_section(c, ck, d, res):
    print("A. stable paragraph IDs")
    c.call("test.set_record_changes", doc=d, on=False)   # the user edits untracked here
    ids0 = c.call("s3.paragraph_ids", doc=d)
    res["ids_initial"] = ids0
    t = by_text(ids0, TARGET)
    ck.check("helper assigns IDs to every paragraph", all(p["id"] for p in ids0) and
             len({p["id"] for p in ids0}) == len(ids0), f"{len(ids0)} paragraphs")
    again = c.call("s3.paragraph_ids", doc=d)
    ck.check("IDs are stable across reads (same SwXParagraph per node)",
             [p["id"] for p in again] == [p["id"] for p in ids0])
    st0 = c.call("test.s3_state", doc=d)
    ref = c.call("s3.metadata_reference", doc=d, paragraph=t["index"])
    st1 = c.call("test.s3_state", doc=d)
    ck.note("read-only xml:id (MetadataReference) of target", repr(ref))
    ck.check("reading MetadataReference changes nothing",
             st0["fingerprint"] == st1["fingerprint"] and st0["modified"] == st1["modified"]
             and st0["undo"] == st1["undo"])

    steps = []

    def step(name, expect_index, **op):
        texts = mutate(c, d, **op)
        r = resolve(c, d, t["id"])
        ok = r.get("index") == expect_index and r.get("text", "").startswith("Target paragraph")
        ok = ok and texts[expect_index].startswith("Target paragraph")
        steps.append({"step": name, "op": op, "resolved": r})
        ck.check(f"target ID survives: {name}", ok, f"index {r.get('index')} (expected {expect_index})")
        return r

    alpha = by_text(ids0, "Alpha paragraph moves around.")
    charlie = by_text(ids0, "Charlie paragraph gets cut and pasted.")
    step("paragraph inserted before", 6, op="insert_before", index=1, text="Inserted by the user.")
    step("preceding paragraph deleted", 5, op="delete", index=1)
    step("preceding paragraph moved below (Ctrl+Alt+Down)", 4, op="move_down", index=1, times=4)
    moved = resolve(c, d, alpha["id"])
    res["moved_paragraph_id"] = moved
    ck.note("ID of the moved paragraph itself (MoveDown)",
            f"index {moved.get('index')}" if "index" in moved else moved.get("error"))
    step("preceding paragraph cut and pasted below", 3, op="cut_paste_after", index=2, after=4)
    cut = resolve(c, d, charlie["id"])
    res["cut_paragraph_id"] = cut
    ck.note("ID of the cut-and-pasted paragraph itself",
            f"index {cut.get('index')}" if "index" in cut else cut.get("error"))
    step("text typed inside the target", 3, op="append_text", index=3, text=" (typed)")
    # Adjacent splits: in Word these move the ID (it follows the paragraph mark).
    step("Enter at the start of the target, then typing", 4, op="enter_at_start", index=3, text="Right before.")
    step("Enter at the end of the target, then typing", 4, op="enter_at_end", index=4, text="Right after.")
    after = c.call("s3.paragraph_ids", doc=d)
    res["split_neighbours"] = after[3:6]
    tnow = next(p for p in after if p["text"].startswith("Target"))
    ck.note("target's own ID after Enter at its end",
            "unchanged" if tnow["id"] == t["id"] else
            f"new ID {tnow['id']}; old ID {t['id']} now names {by_text(after, 'Right after.')['id'] == t['id'] and 'the new paragraph after it' or 'something else'}")
    t["id"] = tnow["id"]   # continue with the target's current ID

    # Other untouched paragraphs keep their IDs too.
    now = c.call("s3.paragraph_ids", doc=d)
    for txt in ("Delta paragraph stays put.", "Echo paragraph after the target.", "Last paragraph."):
        ck.check(f"untouched paragraph keeps ID: {txt[:20]}…",
                 by_text(now, txt)["id"] == by_text(ids0, txt)["id"])

    # Tracked edits before the target.
    c.call("test.set_record_changes", doc=d, on=True)
    step("paragraph inserted before (tracking on)", 5, op="insert_before", index=1, text="Tracked insert.")
    texts = mutate(c, d, op="delete", index=2)          # Bravo, original text
    r = resolve(c, d, t["id"])
    steps.append({"step": "tracked deletion before", "resolved": r, "texts": texts})
    ck.check("target ID survives a tracked deletion before it", r.get("text", "").startswith("Target"),
             f"index {r.get('index')} (tracked-deleted paragraph stays in the body until accepted)")
    c.call("test.set_record_changes", doc=d, on=False)

    # The target itself moves / disappears.
    step_raw = mutate(c, d, op="move_up", index=r["index"], times=1)
    up = resolve(c, d, t["id"])
    res["target_moved_up"] = up
    ck.note("target moved itself (Ctrl+Alt+Up)", f"index {up.get('index')}" if "index" in up else up.get("error"))
    idx = up.get("index")
    if idx is None:
        idx = next(i for i, x in enumerate(step_raw) if x.startswith("Target"))
    mutate(c, d, op="delete", index=idx)
    gone = resolve(c, d, t["id"])
    res["target_deleted"] = gone
    ck.check("deleted target -> CONFLICT_NOT_FOUND (caller falls back to index+hash)",
             gone.get("error") == "CONFLICT_NOT_FOUND", json.dumps(gone))
    mutate(c, d, op="undo")
    back = resolve(c, d, t["id"])
    res["target_after_undo"] = back
    ck.note("target ID after undoing its deletion",
            f"index {back.get('index')}" if "index" in back else back.get("error"))
    res["id_steps"] = steps
    c.call("test.set_record_changes", doc=d, on=True)


def attribution_section(c, ck, d, res):
    print("B. native attribution")
    profile = c.call("test.user_profile")
    expect = f"{profile['givenname']} {profile['sn']}"
    props0 = c.call("test.s3_state", doc=d)["doc_props"]
    res["doc_props_before"] = props0

    red0 = c.call("test.redlines", doc=d)
    c.call("replace_text", doc=d, old="lazy dog", new="sleepy cat", mark_edits="none")
    new_red = c.call("test.redlines", doc=d)[len(red0):]
    res["revisions"] = new_red
    ck.check("revision author assigned by LibreOffice = profile user",
             new_red and all(r["author"] == expect for r in new_red), json.dumps(new_red))
    ck.check("revision date assigned", new_red and all(r.get("date", "").startswith("20") for r in new_red))

    uno_c = c.call("add_comment", doc=d, anchor="conversation channel", text="UNO comment.")
    res["uno_comment"] = uno_c
    ck.note("comment via UNO insertTextContent: author/date",
            f"author={uno_c['author']!r} date={uno_c['date']!r}")
    rep = c.call("add_comment", doc=d, reply_to=uno_c["name"], text="UNO reply.")
    res["uno_reply"] = rep
    ck.note("reply via UNO: author/date", f"author={rep['author']!r} date={rep['date']!r}")

    st0 = c.call("test.s3_state", doc=d)
    try:
        native = c.call("test.s3_native_comment", doc=d, anchor="quick brown fox",
                        text=f"[{LABEL}] native comment")
    except RpcFailure as e:
        native = [{"error": f"{e.kind}: {e}"}]
    st1 = c.call("test.s3_state", doc=d)
    res["native_comment"] = native
    res["native_comment_state"] = {"before": st0, "after": st1}
    got = native[0] if native else {}
    ck.note("comment via .uno:InsertAnnotation: author/date",
            f"author={got.get('author')!r} date={got.get('date')!r} content={got.get('content')!r}")
    ck.note(".uno:InsertAnnotation side effects",
            f"selection restored={st0['selection'] == st1['selection']}, "
            f"undo entries +{len(st1['undo']) - len(st0['undo'])}, top={st1['undo'][:1]}")

    props1 = c.call("test.s3_state", doc=d)["doc_props"]
    res["doc_props_after"] = props1
    ck.check("document Author / ModifiedBy unchanged by agent edits (F13)", props0 == props1,
             f"{props0} -> {props1}")


def cursor_section(c, ck, d, res, screenshot, headless, confirm, hold=0):
    print("C. agent cursor in the status bar")
    c.call("test.set_modified", doc=d, modified=False)       # as if freshly saved
    sel = c.call("test.select", doc=d, paragraph=2, offset=6, length=9)
    before = c.call("test.s3_state", doc=d)
    res["cursor_before"] = before
    ck.check("precondition: unmodified document with a user selection",
             before["modified"] is False and before["selection"] and before["selection"][0]["text"] == sel,
             repr(sel))
    try:
        c.call("cursor.show", doc=d, text=CURSOR_TEXT)
    except RpcFailure as e:
        ck.check("status indicator available", False, f"{e.kind}: {e}")
        return
    ck.check("status indicator available", True)
    time.sleep(1.0)
    if hold and not headless:
        print(f"  holding the cursor on screen for {hold} s", flush=True)
        time.sleep(hold)
    if confirm and not headless:
        ans = input(f"\n  Look at the LibreOffice window's status bar. Does it read\n  {CURSOR_TEXT!r}? [y/n] ")
        ck.check("status bar shows the cursor text (visual confirmation)", ans.strip().lower().startswith("y"))
    if screenshot:
        png = HERE / "results" / "s3-statusbar.png"
        r = subprocess.run(["screencapture", "-x", str(png)], capture_output=True, text=True)
        res["screenshot"] = str(png) if r.returncode == 0 else f"failed: {r.stderr.strip()}"
        ck.note("screenshot with cursor shown", res["screenshot"])
    c.call("cursor.show", doc=d, text=CURSOR_TEXT.replace("Target", "Echo"))
    during = c.call("test.s3_state", doc=d)
    c.call("cursor.clear", doc=d)
    after = c.call("test.s3_state", doc=d)
    for f in CURSOR_FIELDS:
        ck.check(f"cursor leaves {f} unchanged", before[f] == during[f] == after[f],
                 "" if before[f] == after[f] else f"{before[f]!r} -> {after[f]!r}")

    # Cursor around a real edit: only the edit adds an undo entry.
    c.call("cursor.show", doc=d, text=CURSOR_TEXT)
    c.call("replace_text", doc=d, old="Echo paragraph", new="Echo section")
    c.call("cursor.clear", doc=d)
    edited = c.call("test.s3_state", doc=d)
    ck.check("cursor around an edit adds no undo entry of its own",
             len(edited["undo"]) == len(after["undo"]) + 1, f"top={edited['undo'][:1]}")
    ck.check("user selection unchanged across cursor + edit", edited["selection"] == before["selection"])


def run(c, ck, screenshot, headless, confirm, hold=0):
    res = {}
    hello = c.call("hello")
    res["hello"] = hello
    ck.note("LibreOffice build", f"{hello['libreoffice']} · Python {hello['python']}")
    docs = wait_for(lambda: c.call("list_documents"))
    d = docs[0]["id"]
    ck.check("fixture open, unsaved, tracking on", docs[0]["url"] == "" and docs[0]["track_changes"])
    ids_section(c, ck, d, res)
    attribution_section(c, ck, d, res)
    cursor_section(c, ck, d, res, screenshot, headless, confirm, hold)
    res["final"] = c.call("list_documents")[0]
    ck.check("document still unsaved at end", res["final"]["url"] == "")
    return res


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--soffice", default=DEFAULT_SOFFICE)
    ap.add_argument("--headless", action="store_true")
    ap.add_argument("--keep", action="store_true")
    ap.add_argument("--confirm", action="store_true", help="pause for a visual check of the status bar")
    ap.add_argument("--hold", type=int, default=0, help="keep the cursor shown N seconds (visual check)")
    ap.add_argument("--screenshot", action="store_true", help="capture the screen while the cursor shows")
    a = ap.parse_args()

    work = Path(tempfile.mkdtemp(prefix="cblo-s3-"))
    make_profile(work / "profile")
    sock = str(work / "lo-helper.sock")
    env = dict(os.environ, CBLO_SOCKET=sock)
    cmd = [a.soffice, f"-env:UserInstallation={(work / 'profile').as_uri()}",
           "--norestore", "--nologo", "--nolockcheck"]
    if a.headless:
        cmd.append("--headless")
    cmd += ["-n", str(HERE / "fixtures" / "s3.fodt"),
            "vnd.sun.star.script:lo_helper.py$start?language=Python&location=user"]
    (HERE / "results").mkdir(exist_ok=True)
    print(f"workdir: {work}")
    proc = subprocess.Popen(cmd, env=env, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    ck, res = Checks(), {}
    try:
        wait_for(lambda: os.path.exists(sock), timeout=90)
        res = run(Client(sock), ck, a.screenshot and not a.headless, a.headless, a.confirm, a.hold)
    finally:
        if not a.keep:
            proc.kill()
            proc.wait()
    mode = "headless" if a.headless else "visible"
    payload = {"date": datetime.datetime.now().isoformat(timespec="seconds"), "mode": mode,
               "profile_user": " ".join(PROFILE_USER), "checks": ck.rows, "observations": res}
    path = HERE / "results" / f"s3-results-{mode}.json"
    path.write_text(json.dumps(payload, indent=2, ensure_ascii=False))
    failed = [r for r in ck.rows if r["ok"] is False]
    print(f"\n{sum(1 for r in ck.rows if r['ok'])} passed, {len(failed)} failed -> {path}")
    if not a.keep:
        shutil.rmtree(work, ignore_errors=True)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
