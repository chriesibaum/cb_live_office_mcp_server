"""v0.2 gate: the §6 tool inventory, EDITOR_BUSY and latency, for any backend.

Used by `test_v02_gate.py` (fake backend), `test_writer_live.py` (real Writer)
and `tests/manual/word_v02_gate.py` (Word). `call(name, args)` runs one tool
and returns its JSON result, or raises OfficeError.
"""

from __future__ import annotations

import re
import statistics
import time
import uuid
from collections.abc import Awaitable, Callable
from typing import Any

from cb_live_office_mcp_server.errors import ErrorCode, OfficeError

Call = Callable[[str, dict[str, Any]], Awaitable[Any]]
Select = Callable[[int, int, int], Awaitable[None]]  # paragraph, start, end (characters)

TOOLS = [
    "list_documents", "get_outline", "read", "find", "get_selection", "get_track_changes",
    "replace_text", "replace_selection", "insert_paragraphs", "delete_paragraphs", "set_style",
    "set_link", "list_comments", "add_comment", "resolve_comment", "wait_for_comments",
]
FORBIDDEN = re.compile(r"save|close|export|accept|reject|set_track|toggle|enable_track|disable_track")

TARGET_MS = 500.0
PAGES = 50
WORDS = ("alpha bravo charlie delta echo foxtrot golf hotel india juliett kilo lima mike november "
         "oscar papa quebec romeo sierra tango uniform victor whiskey xray yankee zulu").split()


def forbidden(names: list[str]) -> list[str]:
    return [n for n in names if FORBIDDEN.search(n)]


def json_of(value: Any) -> Any:
    """In-process results hold dataclasses; agents see them as JSON."""
    if hasattr(value, "to_dict"):
        return json_of(value.to_dict())
    if isinstance(value, dict):
        return {k: json_of(v) for k, v in value.items()}
    if isinstance(value, (list, tuple)):
        return [json_of(v) for v in value]
    return value


# --- inventory -----------------------------------------------------------------------------


async def inventory(
    call: Call, doc: str, select: Select, *, style_track: bool = True, link_track: bool = True
) -> list[tuple[str, str]]:
    """Every §6 tool once, on a document with a heading and a body paragraph.

    Returns (tool, problem) for each failure; [] means all 16 worked. Leaves
    one agent paragraph (tracked deletion when tracking is on) and comments.
    """
    problems: list[tuple[str, str]] = []
    done: set[str] = set()

    async def run(name: str, args: dict[str, Any], check: Callable[[Any], bool] = lambda r: True) -> Any:
        try:
            result = await call(name, {"document": doc, **args} if name != "list_documents" else args)
        except OfficeError as exc:
            problems.append((name, f"{exc.code}: {exc}"))
            return None
        if not check(result):
            problems.append((name, f"unexpected result {str(result)[:200]}"))
        done.add(name)
        return result

    tag = f"gate{uuid.uuid4().hex[:6]}"
    await run("list_documents", {}, lambda r: doc in [d["id"] for d in r])
    outline = await run("get_outline", {}, lambda r: bool(r["headings"]))
    paras = (await run("read", {"format": "json"}, lambda r: bool(r["paragraphs"])) or {}).get("paragraphs", [])
    if outline and outline["headings"]:
        await run("read", {"heading": outline["headings"][0]["text"]})
    await run("get_track_changes", {}, lambda r: isinstance(r["track_changes"], bool))
    if not paras:
        return problems + [("read", "no paragraphs; inventory stopped")]

    first = paras[0]
    ins = await run("insert_paragraphs", {"content": f"{tag} alpha words.", "position": "after",
                                          "paragraph": first["index"], "expect_hash": first["hash"],
                                          **({"id": first["id"]} if "id" in first else {})})
    await run("find", {"query": tag}, lambda r: len(r["matches"]) == 1)
    await run("replace_text", {"old": f"{tag} alpha", "new": f"{tag} beta"})
    await run("set_link", {"text": "words", "within_paragraph": first["index"] + 1, "url": "https://example.com/",
                           **({} if link_track else {"track": False})},
              lambda r: r["old_links"] == [] and r["paragraphs"][0]["runs"][-2]["link"] == "https://example.com/")
    c = await run("add_comment", {"text": "Gate check.", "anchor": f"{tag} beta"})
    if c:
        await run("add_comment", {"text": "Gate reply.", "reply_to": c["id"]})
        await run("resolve_comment", {"comment_id": c["id"]}, lambda r: r["resolved"] is True)
    await run("list_comments", {}, lambda r: c is None or c["id"] in [x["id"] for x in r["comments"]])
    await run("wait_for_comments", {"timeout": 1}, lambda r: r["timed_out"] is True)

    index = ins["paragraphs"][0]["index"] if ins else first["index"] + 1
    await select(index, 0, len(tag))
    await run("get_selection", {}, lambda r: r["text"] == tag)
    await run("replace_selection", {"new": f"{tag}x"}, lambda r: r["old_text"] == tag)

    def target() -> Awaitable[Any]:
        return call("read", {"document": doc, "format": "json", "start": index, "end": index + 1})

    p = (await target())["paragraphs"][0]
    guard = {"paragraph": index, "expect_hash": p["hash"], **({"id": p["id"]} if "id" in p else {})}
    await run("set_style", {"style": "Heading 2", **guard, **({} if style_track else {"track": False})})
    p = (await target())["paragraphs"][0]
    guard = {"paragraph": index, "expect_hash": p["hash"], **({"id": p["id"]} if "id" in p else {})}
    await run("delete_paragraphs", guard)

    problems += [(name, "not run") for name in TOOLS if name not in done and name not in {n for n, _ in problems}]
    return problems


# Every document tool with arguments that are valid but never get far: the editor is busy.
BUSY_CALLS: list[tuple[str, dict[str, Any]]] = [
    ("get_outline", {}), ("read", {}), ("find", {"query": "alpha"}), ("get_selection", {}),
    ("get_track_changes", {}), ("replace_text", {"old": "alpha", "new": "x"}),
    ("replace_selection", {"new": "x"}), ("insert_paragraphs", {"content": "x", "paragraph": 0, "expect_hash": "0"}),
    ("delete_paragraphs", {"paragraph": 0, "expect_hash": "0"}),
    ("set_style", {"style": "Heading 2", "paragraph": 0, "expect_hash": "0", "track": False}),
    ("set_link", {"text": "alpha", "url": "https://example.com/", "track": False}),
    ("list_comments", {}), ("add_comment", {"text": "x", "anchor": "alpha"}),
    ("resolve_comment", {"comment_id": "none"}),
]


async def busy(call: Call, doc: str) -> list[tuple[str, str]]:
    """With the editor busy, each document tool gives EDITOR_BUSY. (list_documents may answer
    from a cache, and wait_for_comments retries busy polls; callers check those per editor.)"""
    problems = []
    for name, args in BUSY_CALLS:
        try:
            await call(name, {"document": doc, **args})
            problems.append((name, "answered while busy"))
        except OfficeError as exc:
            if exc.code is not ErrorCode.EDITOR_BUSY:
                problems.append((name, f"{exc.code} instead of EDITOR_BUSY"))
    return problems


# --- 50-page document and latency ---------------------------------------------------------


def big_document(pages: int = PAGES) -> list[tuple[str, str]]:
    """About 500 words per page: per page one heading and 9 paragraphs of ~55 words.

    Each body paragraph carries a unique token `t<n>q` for edits and finds.
    """
    out: list[tuple[str, str]] = []
    n = 0
    for page in range(pages):
        out.append((f"Section {page + 1}", "Heading 1"))
        for _ in range(9):
            words = [WORDS[(n * 7 + i) % len(WORDS)] for i in range(54)]
            out.append((f"t{n}q " + " ".join(words) + ".", "Text Body"))
            n += 1
    return out


def big_markdown(pages: int = PAGES) -> list[str]:
    """`big_document` as insert_paragraphs content, in chunks below MAX_INSERT."""
    lines = [f"# {t}" if style == "Heading 1" else t for t, style in big_document(pages)]
    return ["\n\n".join(lines[i:i + 400]) for i in range(0, len(lines), 400)]


def stats(samples: list[float]) -> dict[str, float]:
    s = sorted(samples)
    return {"median": statistics.median(s), "p90": s[min(len(s) - 1, int(len(s) * 0.9))], "max": s[-1]}


async def latency(call: Call, doc: str, runs: int = 10, *, style_track: bool = True) -> dict[str, dict[str, float]]:
    """Milliseconds per tool on the 50-page document (round trip through the daemon)."""
    samples: dict[str, list[float]] = {}

    async def timed(op: str, name: str, args: dict[str, Any]) -> Any:
        t = time.perf_counter()
        result = await call(name, {"document": doc, **args})
        samples.setdefault(op, []).append((time.perf_counter() - t) * 1000)
        return result

    paras = (await call("read", {"document": doc, "format": "json"}))["paragraphs"]
    body = [p for p in paras if re.match(r"t\d+q ", p["text"])]
    if len(body) < runs * 3:
        raise ValueError(f"document {doc} is not the 50-page gate document ({len(paras)} paragraphs)")
    for i in range(runs):
        await timed("read 20 paragraphs", "read", {"start": 100 + i, "end": 120 + i})
        await timed("read section", "read", {"heading": f"Section {20 + i}"})
        await timed("read whole document", "read", {})
        await timed("get_outline", "get_outline", {})
        await timed("find", "find", {"query": f"t{200 + i}q"})
        p = body[i]
        token = p["text"].split()[0]
        await timed("replace_text", "replace_text", {"old": token, "new": token.replace("q", "r"),
                                                     "within_paragraph": p["index"]})
        p = body[runs + i]
        await timed("add_comment", "add_comment", {"text": "Latency check.", "anchor": p["text"].split()[0]})
        p = body[2 * runs + i]
        await timed("insert_paragraphs", "insert_paragraphs", {"content": f"Inserted {i}.", "position": "after",
                                                               "text": p["text"].split()[0]})
    return {op: stats(v) for op, v in samples.items()}


def format_latency(results: dict[str, dict[str, float]]) -> str:
    lines = [f"{'operation':24} {'median':>8} {'p90':>8} {'max':>8}  (ms, target < {TARGET_MS:g})"]
    for op, s in results.items():
        flag = "" if s["median"] < TARGET_MS else "  OVER"
        lines.append(f"{op:24} {s['median']:8.0f} {s['p90']:8.0f} {s['max']:8.0f}{flag}")
    return "\n".join(lines)
