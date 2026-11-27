"""S3 harness, Word half: capability evidence in Word on macOS.

Runs on its own, separate from `verify` (S1). Needs the bridge (`serve`) and
the pane open in a new, empty, unsaved document. Checks:

  A. stable paragraph IDs (uniqueLocalId) when preceding text moves
  B. native attribution of revisions, comments, replies; resolve (F13)
  C. the task-pane agent cursor leaves the document untouched
  D. probe: critique annotations as an optional in-document cursor

AppleScript is used for test setup only: reading Word's user name, marking
the document clean (`saved`) and pressing undo. There is no AppleScript
backend (D14).
"""

from __future__ import annotations

import asyncio
import datetime as dt
import difflib
import hashlib
import json
import re
import subprocess
import sys
from typing import Any

LABEL = "Calvin & Hobbes"
FIXTURE = [
    "S3 spike fixture - do not save.",
    "Alpha paragraph moves around.",
    "Bravo paragraph with some words for the formatting check.",
    "Charlie paragraph gets edited.",
    "Delta paragraph stays put.",
    "Target paragraph whose ID must survive.",
    "Echo paragraph after the target.",
    "Comments are a conversation channel between the user and the agent.",
    "The quick brown fox jumps over the lazy dog.",
    "Last paragraph.",
]
TARGET = "Target paragraph whose ID must survive."
CURSOR = {"label": LABEL, "heading": "S3 spike fixture", "preview": "Target paragraph whose ID…"}
CURSOR_FIELDS = ("selection", "saved", "tracking", "content", "comments", "trackedChanges", "props")

# getOoxml() output that changes between two reads of an untouched document.
# Filled in from the diff the harness records (see `ooxml_volatile` in the report).
VOLATILE = [
    (re.compile(r'\s(?:w14:paraId|w14:textId|w16cid:durableId|w16du:dateUtc)="[^"]*"'), ""),
    (re.compile(r'\sw:rsid\w*="[^"]*"'), ""),
    # settings.xml revision-session table, regenerated on every export
    (re.compile(r'<w:rsid(?:Root)?\s+w:val="[^"]*"\s*/>'), ""),
]


def normalize_ooxml(x: str) -> str:
    for rx, rep in VOLATILE:
        x = rx.sub(rep, x)
    return x


def ooxml_diff(a: str, b: str, limit: int = 40) -> list[str]:
    la, lb = a.replace(">", ">\n").splitlines(), b.replace(">", ">\n").splitlines()
    return [l[:240] for l in difflib.unified_diff(la, lb, lineterm="", n=0)][:limit]


async def state(c) -> dict:
    """s3_state plus a normalized-OOXML content hash computed here."""
    s = await c.call("s3_state", {"raw": True})
    raw = s.pop("ooxml")
    s.pop("ooxmlHash", None)  # hash of the raw export; volatile, see VOLATILE
    s["content"] = hashlib.sha1(normalize_ooxml(raw).encode()).hexdigest()[:16]
    s["_raw"] = raw
    return s


def public(s: dict) -> dict:
    return {k: v for k, v in s.items() if not k.startswith("_")}


class Checks:
    def __init__(self) -> None:
        self.rows: list[dict[str, Any]] = []

    def check(self, name: str, ok: Any, detail: str = "") -> bool:
        self.rows.append({"check": name, "ok": bool(ok), "detail": detail})
        print(f"  [{'PASS' if ok else 'FAIL'}] {name}" + (f" — {detail}" if detail else ""))
        return bool(ok)

    def note(self, name: str, detail: str) -> None:
        self.rows.append({"check": name, "ok": None, "detail": detail})
        print(f"  [NOTE] {name} — {detail}")


def osa(script: str) -> tuple[bool, str]:
    r = subprocess.run(["osascript", "-e", script], capture_output=True, text=True, timeout=20)
    return r.returncode == 0, (r.stdout if r.returncode == 0 else r.stderr).strip()


def word_undo() -> None:
    ok, out = osa('tell application "Microsoft Word" to undo active document')
    if not ok:
        raise RuntimeError(f"AppleScript undo failed: {out}")


def mark_clean() -> tuple[bool, str]:
    """Test-only: Document.Saved = true (no file is written)."""
    return osa('tell application "Microsoft Word" to set saved of active document to true')


async def call(c, method: str, params: dict | None = None) -> Any:
    return await c.call(method, params or {})


async def try_call(c, method: str, params: dict | None = None) -> dict:
    try:
        return {"ok": await c.call(method, params or {})}
    except RuntimeError as e:
        code, _, msg = str(e).partition(": ")
        return {"error": code, "message": msg}


def by_text(ids: list[dict], text: str) -> dict:
    return next(p for p in ids if p["text"] == text)


async def ids_section(c, ck: Checks, res: dict) -> None:
    print("A. stable paragraph IDs (uniqueLocalId)")
    await call(c, "set_tracking", {"mode": "Off"})       # the user edits untracked here
    ids0 = await call(c, "s3_paragraph_ids")
    res["ids_initial"] = ids0
    t = by_text(ids0, TARGET)
    ck.check("every paragraph has a uniqueLocalId", all(p["id"] for p in ids0) and len({p["id"] for p in ids0}) == len(ids0))
    again = await call(c, "s3_paragraph_ids")
    ck.check("IDs are stable across Word.run batches", [p["id"] for p in again] == [p["id"] for p in ids0])
    first = await call(c, "s3_resolve_id", {"id": t["id"]})
    res["resolve_api"] = first
    ck.note("Document.getParagraphByUniqueLocalId available", f"{first['apiAvailable']} → {first['api']}")

    steps = []

    async def step(name: str, expect: int, op: dict) -> dict:
        texts = await call(c, "s3_mutate", op)
        r = await try_call(c, "s3_resolve_id", {"id": t["id"]})
        got = r.get("ok", {})
        ok = got.get("index") == expect and got.get("text", "").startswith("Target") and texts[expect].startswith("Target")
        steps.append({"step": name, "op": op, "resolved": r})
        ck.check(f"target ID survives: {name}", ok, f"index {got.get('index')} (expected {expect})")
        return got

    alpha = by_text(ids0, "Alpha paragraph moves around.")
    # fixture: 0 title, 1 Alpha, 2 Bravo, 3 Charlie, 4 Delta, 5 Target, 6 Echo, ...
    await step("paragraph inserted before (not adjacent)", 6, {"op": "insert_before", "index": 1, "text": "Inserted by the user."})
    await step("preceding paragraph deleted", 5, {"op": "delete", "index": 1})
    await step("preceding paragraph moved below Echo (copy + delete)", 4, {"op": "move_after", "index": 1, "after": 6})
    moved = await try_call(c, "s3_resolve_id", {"id": alpha["id"]})
    res["moved_paragraph_id"] = moved
    ck.note("ID of the moved paragraph itself", json.dumps(moved.get("ok", moved)))
    await step("text typed in a preceding paragraph", 4, {"op": "append_text", "index": 2, "text": " (typed)"})
    await step("text typed inside the target", 4, {"op": "append_text", "index": 4, "text": " (typed)"})
    await step("paragraph inserted directly before the target", 5, {"op": "insert_before", "index": 4, "text": "Right before."})
    # Adjacent after: Word keeps IDs on paragraph marks, so these are the risky cases.
    await step("paragraph inserted directly after the target", 5, {"op": "insert_after", "index": 5, "text": "Right after."})
    cur_ids = await call(c, "s3_paragraph_ids")
    tnow = next(p for p in cur_ids if p["text"].startswith("Target"))
    res["target_id_after_adjacent_insert"] = {"original": t["id"], "now": tnow["id"],
                                              "original_points_to": (await try_call(c, "s3_resolve_id", {"id": t["id"]})).get("ok")}
    ck.note("target's own ID after an adjacent insert", "unchanged" if tnow["id"] == t["id"] else f"new ID {tnow['id']}")
    t["id"] = tnow["id"]  # continue with the target's current ID
    await step("Enter pressed at the end of the target, then typing", 5, {"op": "enter_at_end", "index": 5, "text": "Typed after Enter."})
    cur_ids = await call(c, "s3_paragraph_ids")
    t["id"] = next(p for p in cur_ids if p["text"].startswith("Target"))["id"]
    now = await call(c, "s3_paragraph_ids")
    # Echo is left out: the move step inserted a paragraph directly after it, which
    # moves its ID (same mechanism as the adjacent-insert checks below).
    echo = by_text(now, "Echo paragraph after the target.")
    ck.note("Echo ID after a paragraph was inserted directly after it",
            "unchanged" if echo["id"] == by_text(ids0, "Echo paragraph after the target.")["id"] else "changed")
    for txt in ("Delta paragraph stays put.", "Comments are a conversation channel between the user and the agent.", "Last paragraph."):
        ck.check(f"untouched paragraph keeps ID: {txt[:20]}…", by_text(now, txt)["id"] == by_text(ids0, txt)["id"])

    await call(c, "set_tracking", {"mode": "TrackAll"})
    await step("paragraph inserted before (tracking on)", 6, {"op": "insert_before", "index": 1, "text": "Tracked insert."})
    texts = await call(c, "s3_mutate", {"op": "delete", "index": 2})
    r = await try_call(c, "s3_resolve_id", {"id": t["id"]})
    steps.append({"step": "tracked deletion before", "resolved": r, "texts": texts})
    ck.check("target ID survives a tracked deletion before it", r.get("ok", {}).get("text", "").startswith("Target"),
             f"index {r.get('ok', {}).get('index')}")
    await call(c, "set_tracking", {"mode": "Off"})

    idx = r["ok"]["index"]
    await call(c, "s3_mutate", {"op": "move_after", "index": idx, "after": idx + 1})
    mv = await try_call(c, "s3_resolve_id", {"id": t["id"]})
    res["target_moved"] = mv
    ck.note("target moved itself (copy + delete)", json.dumps(mv.get("ok", mv)))
    cur = await call(c, "s3_paragraph_ids")
    tidx = next(p["index"] for p in cur if p["text"].startswith("Target"))
    tid = cur[tidx]["id"]
    await call(c, "s3_mutate", {"op": "delete", "index": tidx})
    gone = await try_call(c, "s3_resolve_id", {"id": tid})
    res["target_deleted"] = gone
    ck.check("deleted target -> CONFLICT_NOT_FOUND (caller falls back to index+hash)",
             gone.get("error") == "CONFLICT_NOT_FOUND", json.dumps(gone))
    word_undo()
    await asyncio.sleep(1.0)
    back = await try_call(c, "s3_resolve_id", {"id": tid})
    res["target_after_undo"] = back
    ck.note("target ID after undoing its deletion", json.dumps(back.get("ok", back)))
    res["id_steps"] = steps
    await call(c, "set_tracking", {"mode": "TrackAll"})


async def attribution_section(c, ck: Checks, res: dict) -> None:
    print("B. native attribution, replies, resolve")
    ok, user = osa('tell application "Microsoft Word" to get user name')
    res["word_user_name"] = user if ok else None
    ck.note("Word user name (AppleScript, read-only)", repr(user))
    props0 = (await call(c, "s3_state"))["props"]
    res["props_before"] = props0

    tc0 = await call(c, "get_tracked_changes")
    await call(c, "replace_text", {"old": "lazy dog", "new": "sleepy cat"})
    tc1 = await call(c, "get_tracked_changes")
    new_tc = tc1[len(tc0):] if len(tc1) >= len(tc0) else tc1
    res["revisions"] = new_tc
    ck.check("revision author assigned by Word = Word user", new_tc and all(x["author"] == user for x in new_tc), json.dumps(new_tc))
    ck.check("revision date assigned", new_tc and all(x.get("date") for x in new_tc))

    cm = await call(c, "s3_add_comment", {"anchor": "conversation channel", "text": f"[{LABEL}] Is this clear?"})
    res["comment"] = cm
    ck.check("comment author assigned by Word = Word user", cm["author"] == user, f"author={cm['author']!r} email={cm['email']!r}")
    ck.check("comment date assigned", bool(cm["created"]), repr(cm["created"]))

    rep = await try_call(c, "s3_reply", {"commentId": cm["id"], "text": f"[{LABEL}] A reply."})
    res["reply"] = rep
    if ck.check("Comment.reply supported", "ok" in rep, rep.get("message", "")):
        r = rep["ok"]
        ck.check("reply author assigned by Word = Word user", r["author"] == user, repr(r["author"]))
        listed = {x["id"]: x for x in await call(c, "s3_comments")}
        ck.check("reply nested under its thread", any(x["id"] == r["id"] for x in listed[cm["id"]]["replies"]))
        ck.check("reply is not a separate top-level comment", r["id"] not in listed)

    cm2 = await call(c, "s3_add_comment", {"anchor": "Echo paragraph", "text": f"[{LABEL}] Resolve me."})
    res_ = await try_call(c, "s3_resolve", {"commentId": cm2["id"]})
    res["resolve"] = res_
    if ck.check("Comment.resolved writable", "ok" in res_, res_.get("message", "")):
        ck.check("resolve reads back", res_["ok"]["resolved"] is True)
        others = [x for x in await call(c, "s3_comments") if x["id"] != cm2["id"]]
        ck.check("resolution leaves other comments unresolved", all(not x["resolved"] for x in others))
        back = await call(c, "s3_resolve", {"commentId": cm2["id"], "resolved": False})
        ck.check("resolution can be reverted", back["resolved"] is False)

    props1 = (await call(c, "s3_state"))["props"]
    res["props_after"] = props1
    ck.check("document author / lastAuthor unchanged by agent edits (F13)", props0 == props1, f"{props0} -> {props1}")


async def no_change_window(c, ck: Checks, res: dict, key: str, show, hide, confirm: bool, prompt: str) -> bool:
    """Run show/hide between state snapshots; then prove no undo entry was added."""
    ok_clean, msg = mark_clean()
    await call(c, "s3_select", {"text": "stays put"})
    before = await state(c)
    before2 = await state(c)
    stable = public(before) == public(before2)
    ck.check(f"{key}: baseline state is stable across reads", stable)
    if before["_raw"] != before2["_raw"]:
        res.setdefault("ooxml_volatile", ooxml_diff(before["_raw"], before2["_raw"]))
        ck.note(f"{key}: raw getOoxml() differs between two reads", "normalized away" if stable else "NOT normalized")
    if not ok_clean:
        ck.note(f"{key}: could not mark document clean", msg)
    shown = await show()
    await asyncio.sleep(1.0)
    if confirm:
        ans = input(f"\n  {prompt} [y/n] ")
        ck.check(f"{key}: visible (visual confirmation)", ans.strip().lower().startswith("y"))
    during = await state(c)
    await hide()
    after = await state(c)
    if before["content"] != during["content"]:
        res[f"{key}_diff"] = ooxml_diff(normalize_ooxml(before["_raw"]), normalize_ooxml(during["_raw"]))
    before, during, after = public(before), public(during), public(after)
    res[key] = {"shown": shown, "before": before, "during": during, "after": after, "clean_marked": ok_clean}
    clean = True
    for f in CURSOR_FIELDS:
        same = before[f] == during[f] == after[f]
        clean &= same
        ck.check(f"{key}: {f} unchanged", same, "" if same else f"{before[f]!r} -> {during[f]!r} -> {after[f]!r}")

    # Undo history: a known edit, then show/hide, then one undo must revert the edit.
    para_before = [p["text"] for p in await call(c, "s3_paragraph_ids")]
    await call(c, "replace_text", {"old": "Last paragraph", "new": "Final paragraph"})
    await show()
    await asyncio.sleep(0.5)
    await hide()
    word_undo()
    await asyncio.sleep(1.0)
    para_after = [p["text"] for p in await call(c, "s3_paragraph_ids")]
    undo_ok = para_after == para_before
    ck.check(f"{key}: adds no undo entry (one undo reverts the preceding edit)", undo_ok)
    return clean and undo_ok


async def cursor_section(c, ck: Checks, res: dict, confirm: bool) -> None:
    print("C. agent cursor in the task pane")
    info = dict(CURSOR)
    ids = await call(c, "s3_paragraph_ids")
    info["paragraphId"] = next(p["id"] for p in ids if p["text"].startswith("Echo"))

    async def show():
        return await call(c, "cursor_show", info)

    async def hide():
        return await call(c, "cursor_clear")

    await no_change_window(c, ck, res, "cursor", show, hide, confirm,
                           f"Does the task pane read \"{LABEL} is editing: S3 spike fixture › Target paragraph whose ID…\" with a Jump to button?")


async def annotation_section(c, ck: Checks, res: dict, confirm: bool) -> None:
    print("D. probe: critique annotation as in-document cursor (optional visual)")
    ids = await call(c, "s3_paragraph_ids")
    pi = next(p["index"] for p in ids if p["text"].startswith("Delta"))
    probe = await try_call(c, "s3_annotation", {"action": "insert", "paragraph": pi, "start": 0, "length": 5})
    if "error" in probe:
        res["annotation"] = probe
        ck.note("critique annotations", f"not usable: {probe['error']} {probe['message']}")
        return
    await call(c, "s3_annotation", {"action": "remove", "paragraph": pi})

    async def show():
        return await call(c, "s3_annotation", {"action": "insert", "paragraph": pi, "start": 0, "length": 5})

    async def hide():
        return await call(c, "s3_annotation", {"action": "remove", "paragraph": pi})

    clean = await no_change_window(c, ck, res, "annotation", show, hide, confirm,
                                   "Is 'Delta' underlined in the document (critique annotation)?")
    ck.note("critique annotation verdict", "meets the hard rule in this run" if clean else "violates the hard rule → omit")


async def run_s3(c, args) -> None:
    report: dict[str, Any] = {"started": dt.datetime.now().isoformat(timespec="seconds")}
    report["word_bundle_version"] = subprocess.run(
        ["defaults", "read", "/Applications/Microsoft Word.app/Contents/Info.plist", "CFBundleVersion"],
        capture_output=True, text=True,
    ).stdout.strip()
    ck = Checks()
    status = await call(c, "server.status")
    if not status["panes"]:
        sys.exit("no pane connected — open the spike task pane in a new, empty, unsaved Word document")
    info = await call(c, "info")
    report["info"] = info
    if info["documentUrl"]:
        sys.exit(f"document is saved at {info['documentUrl']!r}; use a new unsaved document")
    if args.reset:
        await call(c, "s3_reset")
    fx = await call(c, "prepare_fixture", {"paragraphs": FIXTURE})
    if not fx["inserted"]:
        sys.exit("document is not empty; open the pane in a new blank document (or pass --reset for the spike scratch doc)")
    ck.check("fixture inserted into an unsaved document", True, f"Word {info['version']}")
    try:
        await ids_section(c, ck, report)
        await attribution_section(c, ck, report)
        await cursor_section(c, ck, report, args.confirm)
        if not args.no_annotation:
            await annotation_section(c, ck, report, args.confirm)
    finally:
        final = await call(c, "info")
        report["still_unsaved"] = final["documentUrl"] == ""
        ck.check("document still unsaved at end", report["still_unsaved"])
        report["checks"] = ck.rows
        report["finished"] = dt.datetime.now().isoformat(timespec="seconds")
        from .__main__ import RESULTS

        RESULTS.mkdir(exist_ok=True)
        out = RESULTS / f"s3-word-{dt.datetime.now():%Y%m%d-%H%M%S}.json"
        out.write_text(json.dumps(report, indent=2, ensure_ascii=False))
        failed = [r for r in ck.rows if r["ok"] is False]
        print(f"\n{sum(1 for r in ck.rows if r['ok'])} passed, {len(failed)} failed -> {out}")
