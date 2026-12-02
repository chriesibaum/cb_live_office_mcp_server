"""A6 against a real LibreOffice: the extension, its helper and the Writer backend.

Runs an isolated headless soffice with a throw-away profile (`lo_harness`).
Skipped when LibreOffice is not installed or `CB_LIVE_OFFICE_LO_TESTS=0`;
`CB_LIVE_OFFICE_LO_TESTS=1` (CI) turns a missing LibreOffice into a failure.
"""

from __future__ import annotations

import asyncio
import os
import shutil
import tempfile
from pathlib import Path

import pytest

from cb_live_office_mcp_server import lo_extension, writer
from cb_live_office_mcp_server.daemon import Daemon
from cb_live_office_mcp_server.errors import ErrorCode, InvalidRequest, OfficeError
from cb_live_office_mcp_server.ipc import RuntimePaths
from cb_live_office_mcp_server.model import paragraph_hash
from cb_live_office_mcp_server.writer import WriterBackend

from .conftest import RawClient, wait_until
from .lo_harness import FIXTURES, LibreOffice, LibreOfficeUnavailable, make_profile

SOFFICE = lo_extension.find_soffice()
LO_TESTS = os.environ.get("CB_LIVE_OFFICE_LO_TESTS")

pytestmark = [
    pytest.mark.skipif((SOFFICE is None or not SOFFICE.exists()) and LO_TESTS != "1",
                       reason="LibreOffice is not installed"),
    pytest.mark.skipif(LO_TESTS == "0", reason="CB_LIVE_OFFICE_LO_TESTS=0"),
]

FIXTURE = FIXTURES / "a6.fodt"


@pytest.fixture(scope="module")
def profile():
    if SOFFICE is None or not SOFFICE.exists():
        pytest.fail(f"CB_LIVE_OFFICE_LO_TESTS=1 but LibreOffice is not installed ({SOFFICE})")
    root = Path(tempfile.mkdtemp(prefix="cblo-lo-", dir="/tmp"))
    try:
        yield make_profile(root, SOFFICE)
    except LibreOfficeUnavailable as exc:
        pytest.fail(str(exc))
    finally:
        shutil.rmtree(root, ignore_errors=True)


@pytest.fixture
def libreoffice(profile, paths):
    lo = LibreOffice(SOFFICE, profile, paths.dir, paths.dir / "soffice.log")
    yield lo
    lo.kill()


@pytest.fixture
async def daemon(paths: RuntimePaths):
    backend = WriterBackend(writer.helper_socket(paths), call_timeout=3.0)
    d = Daemon(paths, [backend], idle_timeout=0)
    await d.start()
    yield d
    await d.close()


def backend_of(daemon: Daemon) -> WriterBackend:
    return daemon.registry.backends[0]  # type: ignore[return-value]


async def open_documents(daemon: Daemon, count: int = 1, timeout: float = 30) -> list:
    """The helper listens from OnStartApp on, before soffice has loaded the -n document."""
    loop = asyncio.get_running_loop()
    deadline = loop.time() + timeout
    while True:
        try:
            docs = await daemon.tools.call("list_documents", {})
        except OfficeError:
            docs = []
        if len(docs) >= count or loop.time() > deadline:
            return docs
        await asyncio.sleep(0.1)


async def office_error(coro) -> OfficeError:
    with pytest.raises(OfficeError) as info:
        await coro
    return info.value


async def test_reads_visible_text_and_tracking_state_from_writer(libreoffice, daemon):
    await asyncio.to_thread(libreoffice.start, FIXTURE)
    docs = await open_documents(daemon)
    assert [(d.id, d.title, str(d.editor), d.track_changes) for d in docs] == [
        ("lo1", "Untitled 1", "writer", True)
    ]

    result = await daemon.tools.call("read", {"format": "json", "document": "lo1"})
    texts = [p.text for p in result["paragraphs"]]
    assert texts == [
        "A6 fixture",
        "The quick brown fox jumps over the dog.",  # tracked deletion "lazy " omitted (D35)
        "Inserted new words.",  # tracked insertion included
        "Last paragraph.",
    ]
    assert [p.index for p in result["paragraphs"]] == [0, 1, 2, 3]
    assert result["paragraphs"][0].style == "Heading 1"
    assert all(p.hash == paragraph_hash(p.text) for p in result["paragraphs"])

    part = await daemon.tools.call("read", {"format": "json", "document": "lo1", "start": 1, "end": 3})
    assert [p.index for p in part["paragraphs"]] == [1, 2]

    tracking = await daemon.tools.call("get_track_changes", {"document": "Untitled 1"})
    assert tracking == {"document": "lo1", "track_changes": True}


async def test_daemon_connects_on_start_and_editor_holds_it(libreoffice, paths):
    await asyncio.to_thread(libreoffice.start, FIXTURE)
    backend = WriterBackend(writer.helper_socket(paths))
    d = Daemon(paths, [backend], idle_timeout=0)
    await d.start()
    try:
        assert backend.connected  # without any tool call
        assert d.holders == 1
        # Registered by the connect-time listing or the helper's OnNew event, not by a tool call.
        await wait_until(lambda: [doc.id for doc in d.registry.documents()] == ["lo1"], timeout=30)
        client = await RawClient.open(paths)
        status = (await client.call("status"))["result"]
        assert status["backends"]["writer"]["connected"] is True
        assert status["backends"]["writer"]["libreoffice"].startswith("LibreOffice 26.")
        await client.close()
    finally:
        await d.close()


async def test_helper_version_mismatch_gives_setup_hint(libreoffice, daemon, monkeypatch):
    await asyncio.to_thread(libreoffice.start, FIXTURE)
    monkeypatch.setattr(writer, "HELPER_VERSION", "9.9.9")
    err = await office_error(daemon.tools.call("read", {"document": "lo1"}))
    assert err.code is ErrorCode.NO_EDITOR_CONNECTED
    assert writer.HELPER_VERSION in err.hint and "9.9.9" in err.hint
    assert "cb-live-office setup" in err.hint
    assert not backend_of(daemon).connected


async def test_quitting_libreoffice_fails_pending_calls_and_drops_documents(libreoffice, daemon):
    await asyncio.to_thread(libreoffice.start, FIXTURE)
    assert await open_documents(daemon)
    backend = backend_of(daemon)
    assert backend.connected and daemon.holders == 1

    # Freeze soffice so the call is surely still pending, then let it die.
    key = daemon.registry.resolve("lo1").key
    libreoffice.freeze()
    pending = asyncio.create_task(backend.get_paragraphs(key))
    await wait_until(lambda: any(c.pending for c in [backend._conn] if c is not None))
    await asyncio.to_thread(libreoffice.kill)
    err = await office_error(pending)
    assert err.code is ErrorCode.NO_EDITOR_CONNECTED
    assert "lost" in err.message and "LibreOffice" in err.hint
    assert daemon.registry.documents() == []  # gone without another call
    assert daemon.holders == 0

    err = await office_error(daemon.tools.call("list_documents", {}))
    assert err.code is ErrorCode.NO_EDITOR_CONNECTED


async def test_normal_quit_then_restart_reconnects_without_restarting_daemon(libreoffice, daemon):
    await asyncio.to_thread(libreoffice.start, FIXTURE)
    assert [d.id for d in await open_documents(daemon)] == ["lo1"]

    await asyncio.to_thread(libreoffice.quit)
    await wait_until(lambda: not backend_of(daemon).connected, timeout=10)
    assert daemon.registry.documents() == []
    err = await office_error(daemon.tools.call("read", {"document": "lo1"}))
    assert err.code is ErrorCode.NO_EDITOR_CONNECTED

    await asyncio.to_thread(libreoffice.start, FIXTURE)
    docs = await open_documents(daemon)
    assert [(d.id, d.title) for d in docs] == [("lo2", "Untitled 1")]  # ids are never reused
    result = await daemon.tools.call("read", {"format": "json", "document": "lo2", "start": 1, "end": 2})
    assert result["paragraphs"][0].text == "The quick brown fox jumps over the dog."
    assert daemon.holders == 1


async def test_mcp_client_reads_real_writer(libreoffice, paths, tmp_path):
    """A7 in a real LibreOffice: MCP client -> serve -> spawned daemon -> helper -> UNO."""
    import json
    import signal
    import sys

    import mcp_types as types
    from mcp import StdioServerParameters

    from .test_serve_e2e import Agent, daemon_pids

    await asyncio.to_thread(libreoffice.start, FIXTURE)
    params = StdioServerParameters(
        command=sys.executable,
        args=["-m", "cb_live_office_mcp_server", "serve"],
        env={"CB_LIVE_OFFICE_RUNTIME_DIR": str(paths.dir), "CB_LIVE_OFFICE_CONFIG_DIR": str(tmp_path / "config"),
             "CB_LIVE_OFFICE_WORD": "0", "CB_LIVE_OFFICE_WRITER": "1", "CB_LIVE_OFFICE_IDLE_TIMEOUT": "0"},
    )
    agent = Agent(params, types.Implementation(name="a7-live", version="1"))
    try:
        client = await agent.started()
        loop = asyncio.get_running_loop()
        deadline = loop.time() + 30
        while (docs := await client.call_tool("list_documents", {})).is_error or not json.loads(docs.content[0].text):
            assert loop.time() < deadline, docs.content[0].text
            await asyncio.sleep(0.2)
        # Headless soffice never focuses a frame, so there is no active document to default to.
        [doc] = json.loads(docs.content[0].text)
        assert (doc["id"], doc["title"], doc["editor"], doc["track_changes"]) == ("lo1", "Untitled 1", "writer", True)

        md = (await client.call_tool("read", {"document": "lo1"})).content[0].text  # the unsaved -n document
        visible = ["A6 fixture", "The quick brown fox jumps over the dog.", "Inserted new words.", "Last paragraph."]
        assert md.split("\n") == [
            "document lo1: paragraphs 0..3 (the body has 4)",
            f"0 {paragraph_hash(visible[0])} | # {visible[0]}",
            *[f"{i} {paragraph_hash(t)} | {t}" for i, t in enumerate(visible) if i],
        ]
        part = json.loads((await client.call_tool("read", {"document": "lo1", "start": 1, "end": 3,
                                                          "format": "json"})).content[0].text)
        assert (part["start"], part["end"], part["total"]) == (1, 3, 4)
        assert [p["text"] for p in part["paragraphs"]] == visible[1:3]

        for _ in range(2):  # asking twice: reporting the switch never flips it
            state = json.loads((await client.call_tool("get_track_changes", {"document": "Untitled 1"})).content[0].text)
            assert state == {"document": "lo1", "track_changes": True}
    finally:
        await agent.stop()
        for pid in daemon_pids(paths):
            os.kill(pid, signal.SIGTERM)
        await wait_until(lambda: not daemon_pids(paths), 10)


# --- A10: replace_text in a real Writer ---------------------------------------------


@pytest.fixture
async def edit_lo(libreoffice, daemon, monkeypatch):
    """soffice with the helper's test_* methods, and a call helper for them."""
    monkeypatch.setenv("CB_LIVE_OFFICE_HELPER_TESTING", "1")
    await asyncio.to_thread(libreoffice.start, FIXTURE)
    assert await open_documents(daemon)
    key = daemon.registry.resolve("lo1").key
    backend = backend_of(daemon)

    async def probe(method):
        return await backend._call(method, {"doc": key})

    return probe


async def body(daemon):
    return [p.text for p in (await daemon.tools.call("read", {"document": "lo1", "format": "json"}))["paragraphs"]]


async def replace(daemon, settings=None, **args):
    from cb_live_office_mcp_server.model import AgentSettings

    return await daemon.tools.call("replace_text", {"document": "lo1", **args}, settings or AgentSettings())


async def test_tracked_replace_and_marker_are_one_undo_step(edit_lo, daemon):
    import time

    before_text = await body(daemon)
    before_redlines = await edit_lo("test_redlines")
    result = await replace(daemon, old="brown", new="red")
    assert result["old_text"] == "brown" and result["tracked"] is True
    assert result["paragraphs"][0]["text"] == "The quick red fox jumps over the dog."
    assert (await body(daemon))[1] == "The quick red fox jumps over the dog."  # "brown" is a tracked deletion

    redlines = await edit_lo("test_redlines")
    added = [(r["type"], r["text"]) for r in redlines if r not in before_redlines]
    # LO records the comment anchor as an empty tracked insertion of its own.
    assert sorted(added) == [("Delete", "brown"), ("Insert", ""), ("Insert", "red")]
    assert {r["author"] for r in redlines if r not in before_redlines} == {"A6 Tester"}  # LO's own (F13)
    [marker] = await edit_lo("test_comments")
    assert marker["name"] == result["marker_comment_id"]
    assert marker["content"] == "[Calvin & Hobbes] edited" and marker["anchor"] == "red"
    # D37: the profile user and the current time, as for a comment the user types.
    assert marker["author"] == "A6 Tester" and marker["year"] == time.localtime().tm_year

    state = await edit_lo("test_state")
    assert state["location"] == "" and state["track_changes"] is True  # never saved, switch untouched
    assert state["undo"][0] == "Calvin & Hobbes: replace text"

    await edit_lo("test_undo")  # one undo
    assert await body(daemon) == before_text
    assert await edit_lo("test_comments") == []
    assert len(await edit_lo("test_redlines")) == len(before_redlines)


async def test_custom_label_and_marking_disabled(edit_lo, daemon):
    from cb_live_office_mcp_server.model import AgentSettings

    await replace(daemon, AgentSettings("Hobbes"), old="quick", new="slow")
    r = await replace(daemon, AgentSettings(mark_edits="none"), old="Last", new="Final")
    assert "marker_comment_id" not in r
    assert [(c["content"], c["anchor"]) for c in await edit_lo("test_comments")] == [("[Hobbes] edited", "slow")]
    assert (await edit_lo("test_state"))["undo"][:2] == ["Replace text", "Hobbes: replace text"]
    await edit_lo("test_undo")
    assert (await body(daemon))[3] == "Last paragraph."
    assert len(await edit_lo("test_comments")) == 1  # the other edit's marker stays


async def test_edits_after_an_emoji_inside_a_marker_and_a_deletion(edit_lo, daemon):
    await replace(daemon, old="fox", new="fox 👋 ok")
    # inside the first marker's commented text, after an astral character (UTF-16 offsets)
    r = await replace(daemon, old="ok", new="fine")
    assert r["paragraphs"][0]["text"] == "The quick brown fox 👋 fine jumps over the dog."
    gone = await replace(daemon, old="Inserted ", new="")
    assert gone["paragraphs"][0]["text"] == "new words."
    comments = await edit_lo("test_comments")
    assert sorted(c["anchor"] for c in comments) == ["", "fine", "fox 👋 fine"]  # deletion: a point comment
    for _ in range(3):
        await edit_lo("test_undo")
    assert (await body(daemon))[1:3] == ["The quick brown fox jumps over the dog.", "Inserted new words."]
    assert await edit_lo("test_comments") == []


async def test_edit_across_a_comment_anchor_is_refused(edit_lo, daemon):
    await replace(daemon, old="brown", new="red")
    before = await edit_lo("test_state")
    err = await office_error(replace(daemon, old="red fox", new="grey wolf"))  # would delete the marker
    assert err.code is ErrorCode.UNSUPPORTED and "comment" in err.message
    assert (await edit_lo("test_state"))["undo"] == before["undo"]
    assert len(await edit_lo("test_comments")) == 1


async def test_text_across_a_tracked_deletion_is_refused_without_writing(edit_lo, daemon):
    before = await edit_lo("test_state")
    err = await office_error(replace(daemon, old="the dog", new="a cat"))  # "lazy " is deleted between
    assert err.code is ErrorCode.UNSUPPORTED
    err = await office_error(replace(daemon, old="lazy", new="x"))
    assert err.code is ErrorCode.CONFLICT_NOT_FOUND
    assert (await edit_lo("test_state"))["undo"] == before["undo"]


# --- B1: outline, sections, find and selection in a real Writer ---------------------------

B1_FIXTURE = FIXTURES / "b1.fodt"


@pytest.fixture
async def b1_lo(libreoffice, daemon, monkeypatch):
    monkeypatch.setenv("CB_LIVE_OFFICE_HELPER_TESTING", "1")
    await asyncio.to_thread(libreoffice.start, B1_FIXTURE)
    assert await open_documents(daemon)
    key = daemon.registry.resolve("lo1").key
    backend = backend_of(daemon)

    async def probe(method, **params):
        return await backend._call(method, {"doc": key, **params})

    return probe


async def test_b1_outline_sections_and_find(b1_lo, daemon):
    paras = (await daemon.tools.call("read", {"document": "lo1", "format": "json"}))["paragraphs"]
    assert [(p.text, p.level) for p in paras] == [
        ("Guide", 1), ("Welcome to the guide.", 0), ("Install", 2), ("Run the installer.", 0), ("macOS", 3),
        ("The quick fox runs the installer.", 0), ("Zusammenfassung", 2), ("Summary text.", 0), ("Notes", 1),
        ("Last paragraph.", 0),
    ]
    assert paras[6].style == "Kapitel"  # a custom style counts by its outline level

    out = await daemon.tools.call("get_outline", {"document": "lo1"})
    assert [(h["index"], h["level"], h["end"]) for h in out["headings"]] == [
        (0, 1, 8), (2, 2, 6), (4, 3, 6), (6, 2, 8), (8, 1, 10),
    ]
    sec = await daemon.tools.call("read", {"document": "lo1", "heading": "Install", "format": "json"})
    assert (sec["start"], sec["end"]) == (2, 6)

    found = await daemon.tools.call("find", {"document": "lo1", "query": "installer"})
    assert [(m["paragraph"], m["start"], m["heading"]["text"]) for m in found["matches"]] == [
        (3, 8, "Install"), (5, 23, "macOS"),
    ]
    assert (await daemon.tools.call("find", {"document": "lo1", "query": "lazy"}))["total"] == 0  # deleted


async def test_b1_selection_and_its_context_without_changing_anything(b1_lo, daemon):
    async def selection():
        return await daemon.tools.call("get_selection", {"document": "lo1"})

    await b1_lo("test_select", paragraph=3, start=8, end=17)  # "installer"
    state, view = await b1_lo("test_state"), await b1_lo("test_view")
    s = await selection()
    assert s["text"] == "installer" and view["string"] == "installer"
    assert s["start"] == {"paragraph": 3, "offset": 8} and s["end"] == {"paragraph": 3, "offset": 17}
    assert (s["before"], s["after"]) == ("Run the ", ".")
    assert [h["text"] for h in s["headings"]] == ["Guide", "Install"]
    assert s["previous"]["text"] == "Install" and s["next"]["text"] == "macOS"
    assert await b1_lo("test_state") == state and await b1_lo("test_view") == view  # read-only

    # Raw "The quick lazy fox runs ...": backward from raw 18 to raw 12, inside the deleted "lazy ".
    await b1_lo("test_select", paragraph=5, start=12, end=18, backward=True)
    s = await selection()
    assert s["start"] == {"paragraph": 5, "offset": 10} and s["end"] == {"paragraph": 5, "offset": 13}
    assert s["text"] == "fox" and s["before"] == "The quick "

    await b1_lo("test_select", paragraph=3, start=4, end_paragraph=5, end=3)
    s = await selection()
    assert s["text"] == "the installer.\nmacOS\nThe"
    assert [p["index"] for p in s["paragraphs"]] == [3, 4, 5]

    await b1_lo("test_select", paragraph=8, start=0, end=0)
    s = await selection()
    assert s["collapsed"] is True and s["headings"] == [{"index": 8, "level": 1, "text": "Notes"}]
    assert (await b1_lo("test_state"))["modified"] is False


# --- B2: paragraph ids and the paragraph/range guard in a real Writer -----------------


async def test_b2_ids_locate_but_the_hash_decides(b1_lo, daemon):
    from cb_live_office_mcp_server.model import ParagraphRangeTarget, ParagraphTarget

    async def paras():
        return (await daemon.tools.call("read", {"document": "lo1", "format": "json"}))["paragraphs"]

    async def resolve(target):
        return await backend_of(daemon).resolve_target(daemon.registry.resolve("lo1").key, target)

    def target(p):
        return ParagraphTarget(p.index, p.hash, p.id)

    first = await paras()
    assert all(p.id and p.id.startswith("lp") for p in first) and len({p.id for p in first}) == len(first)
    assert [p.id for p in await paras()] == [p.id for p in first]
    undo = len((await b1_lo("test_state"))["undo"])

    # The user moves "Run the installer." below "macOS" (Ctrl+Alt+Down, untracked): its id follows it.
    run = target(first[3])
    await b1_lo("test_user", op="move_down", paragraph=3, track=False)
    now = await paras()
    assert now[4].text == "Run the installer." and now[4].id == run.id
    assert await resolve(run) == range(4, 5)

    # Enter at its end: LibreOffice gives its id to the new empty paragraph.
    run = target(now[4])
    await b1_lo("test_user", op="enter_at_end", paragraph=4)
    now = await paras()
    assert (now[5].text, now[5].id) == ("", run.id)
    with pytest.raises(OfficeError) as info:
        await resolve(run)
    assert info.value.code is ErrorCode.CONFLICT_CHANGED

    # Removing that empty paragraph must not make the stale target valid again.
    await b1_lo("test_user", op="delete", paragraph=5, track=False)
    now = await paras()
    assert run.id not in {p.id for p in now}
    with pytest.raises(OfficeError) as info:
        await resolve(run)
    assert info.value.code is ErrorCode.CONFLICT_CHANGED
    assert await resolve(target(now[4])) == range(4, 5)

    # The hash is over visible text: paragraph 5 holds a tracked deletion ("lazy ").
    assert now[5].text == "The quick fox runs the installer."
    rng = ParagraphRangeTarget(5, 7, {p.index: p.hash for p in now[5:8]})
    assert await resolve(rng) == range(5, 8)

    # One typed character rejects the whole range.
    await b1_lo("test_user", op="type_at_end", paragraph=7, text="!")
    with pytest.raises(OfficeError) as info:
        await resolve(rng)
    assert info.value.code is ErrorCode.CONFLICT_CHANGED and info.value.details == {"changed": [7]}

    # A tracked move is a tracked deletion plus a new paragraph: new id, shifted index, so a conflict.
    now = await paras()
    run = target(now[4])
    await b1_lo("test_user", op="move_down", paragraph=4, track=True)
    assert run.id not in {p.id for p in await paras() if p.text == "Run the installer."}
    with pytest.raises(OfficeError) as info:
        await resolve(run)
    assert info.value.code is ErrorCode.CONFLICT_CHANGED
    # The checks never wrote: only the user's five edits are on the undo stack.
    assert len((await b1_lo("test_state"))["undo"]) == undo + 5


# --- B3: replace_selection in a real Writer ----------------------------------------------


@pytest.fixture
async def b3_lo(libreoffice, daemon, monkeypatch):
    monkeypatch.setenv("CB_LIVE_OFFICE_HELPER_TESTING", "1")
    await asyncio.to_thread(libreoffice.start, FIXTURE)
    assert await open_documents(daemon)
    key = daemon.registry.resolve("lo1").key
    backend = backend_of(daemon)

    async def probe(method, **params):
        return await backend._call(method, {"doc": key, **params})

    return probe


async def replace_sel(daemon, new, **args):
    return await daemon.tools.call("replace_selection", {"document": "lo1", "new": new, **args})


async def test_b3_replaces_the_selection_as_one_undo_step(b3_lo, daemon):
    before = await body(daemon)
    await b3_lo("test_select", paragraph=1, start=10, end=15)  # "brown"
    r = await replace_sel(daemon, "red")
    assert r["old_text"] == "brown" and r["tracked"] is True
    assert r["paragraphs"][0]["text"] == "The quick red fox jumps over the dog."
    [marker] = await b3_lo("test_comments")
    assert marker["name"] == r["marker_comment_id"] and marker["anchor"] == "red"
    assert (await b3_lo("test_state"))["undo"][0] == "Calvin & Hobbes: replace selection"
    await b3_lo("test_undo")
    assert await body(daemon) == before and await b3_lo("test_comments") == []


async def test_b3_queued_call_replaces_the_selection_at_execution(b3_lo, daemon):
    await b3_lo("test_select", paragraph=3, start=0, end=4)  # "Last" when the call arrives
    async with daemon.tools.edits.turn("lo1"):  # another agent's edit holds the document
        queued = asyncio.create_task(replace_sel(daemon, "slow"))
        await asyncio.sleep(0.2)
        assert not queued.done()
        await b3_lo("test_select", paragraph=1, start=4, end=9)  # the user selects "quick" instead
    r = await queued
    assert r["old_text"] == "quick"
    assert (await body(daemon))[1] == "The slow brown fox jumps over the dog."
    assert (await body(daemon))[3] == "Last paragraph."


async def test_b3_selection_with_the_paragraph_mark_keeps_the_paragraph(b3_lo, daemon):
    await b3_lo("test_select", paragraph=0, start=0, end_paragraph=1, end=0)
    r = await replace_sel(daemon, "B3 fixture")
    assert r["old_text"] == "A6 fixture"
    text = await body(daemon)
    assert text[0] == "B3 fixture" and len(text) == 4


async def test_b3_refusals_write_nothing(b3_lo, daemon):
    before = await b3_lo("test_state")
    await b3_lo("test_select", paragraph=1, start=4, end=4)  # a bare cursor
    assert (await office_error(replace_sel(daemon, "x"))).code is ErrorCode.CONFLICT_NOT_FOUND
    await b3_lo("test_select", paragraph=1, start=4, end_paragraph=2, end=3)
    err = await office_error(replace_sel(daemon, "x"))
    assert err.code is ErrorCode.UNSUPPORTED and "paragraph" in err.message
    await b3_lo("test_select", paragraph=1, start=31, end=42)  # over the tracked deletion "lazy "
    err = await office_error(replace_sel(daemon, "x"))
    assert err.code is ErrorCode.UNSUPPORTED and "tracked deletion" in err.message
    assert (await b3_lo("test_state"))["undo"] == before["undo"]
    assert await b3_lo("test_comments") == []


# --- B5: insert_paragraphs in a real Writer ------------------------------------------------


async def insert(daemon, content, settings=None, **args):
    from cb_live_office_mcp_server.model import AgentSettings

    return await daemon.tools.call(
        "insert_paragraphs", {"document": "lo1", "content": content, **args}, settings or AgentSettings()
    )


async def read_md(daemon, **args):
    """The read lines without the header, index and hash: '<style?> | <content>'."""
    out = await daemon.tools.call("read", {"document": "lo1", **args})
    return [line.split(" ", 2)[2] for line in out.splitlines()[1:]]


B5_CONTENT = "Steps for **every** system:\n- first *step*\n    1. nested **bold *both***\n    2. two\n- second\n## Next part"


async def test_b5_insert_after_a_heading_keeps_order_lists_and_emphasis_in_one_undo_step(b1_lo, daemon):
    before = await body(daemon)
    before_redlines = await b1_lo("test_redlines")
    r = await insert(daemon, B5_CONTENT, heading="Install")
    assert r["tracked"] is True and [p["index"] for p in r["paragraphs"]] == [3, 4, 5, 6, 7, 8]
    assert await read_md(daemon, start=2, end=10) == [
        "| ## Install",
        "| Steps for **every** system:",
        "| - first *step*",
        "|     1. nested **bold *both***",
        "|     2. two",
        "| - second",
        "| ## Next part",
        "| Run the installer.",
    ]
    [marker] = await b1_lo("test_comments")
    assert marker["name"] == r["marker_comment_id"] and marker["anchor"].startswith("Steps for every system:")
    assert marker["anchor"].endswith("Next part")
    added = [r for r in await b1_lo("test_redlines") if r not in before_redlines]
    assert {r["author"] for r in added} == {"A6 Tester"}  # LO's own (F13)
    state = await b1_lo("test_state")
    assert state["undo"][0] == "Calvin & Hobbes: insert paragraphs" and state["location"] == ""
    await b1_lo("test_undo")
    assert await body(daemon) == before and await b1_lo("test_comments") == []


async def test_b5_before_and_after_paragraph_and_text_anchors(b1_lo, daemon):
    paras = (await daemon.tools.call("read", {"document": "lo1", "format": "json"}))["paragraphs"]
    welcome = paras[1]
    r = await insert(daemon, "Before welcome", position="before", paragraph=1, expect_hash=welcome.hash,
                     id=welcome.id)
    assert [p["text"] for p in r["paragraphs"]] == ["Before welcome"] and r["paragraphs"][0]["index"] == 1
    await insert(daemon, "- after *summary*", text="Summary", position="after")
    await insert(daemon, "1. before notes", heading="Notes", position="before")
    await insert(daemon, "# Top", text="Guide", position="before")
    md = await read_md(daemon)
    assert md[:4] == ["| # Top", "| # Guide", "| Before welcome", "| Welcome to the guide."]
    assert md[-6:] == ["| ## Zusammenfassung", "| Summary text.", "| - after *summary*",
                       "| 1. before notes", "| # Notes", "| Last paragraph."]
    # Body text after a body paragraph takes its style; the anchor stays as it was.
    after = (await daemon.tools.call("read", {"document": "lo1", "format": "json"}))["paragraphs"]
    assert after[2].style == after[3].style == welcome.style and after[3].id == welcome.id


async def test_b5_refusals_write_nothing(b1_lo, daemon):
    before = await b1_lo("test_state")
    err = await office_error(insert(daemon, "x", text="no such text"))
    assert err.code is ErrorCode.CONFLICT_NOT_FOUND
    err = await office_error(insert(daemon, "x", paragraph=1, expect_hash="00000000"))
    assert err.code is ErrorCode.CONFLICT_CHANGED
    err = await office_error(insert(daemon, "x", text="lazy"))  # only in a tracked deletion
    assert err.code is ErrorCode.CONFLICT_NOT_FOUND
    assert (await b1_lo("test_state"))["undo"] == before["undo"] and await b1_lo("test_comments") == []



# --- B6: delete_paragraphs and set_style in a real Writer ------------------------------------


async def json_paras(daemon):
    return (await daemon.tools.call("read", {"document": "lo1", "format": "json"}))["paragraphs"]


def range_args(paras, start, end):
    return {"document": "lo1", "start": start, "end": end, "expect_hashes": [p.hash for p in paras[start : end + 1]]}


async def test_b6_tracked_delete_of_a_range_is_one_undo_step(b1_lo, daemon):
    before = await json_paras(daemon)
    before_redlines = await b1_lo("test_redlines")
    r = await daemon.tools.call("delete_paragraphs", range_args(before, 3, 5))
    assert r["old_text"] == "Run the installer.\nmacOS\nThe quick fox runs the installer."
    assert r["deleted"] == 3 and r["tracked"] is True
    after = await json_paras(daemon)
    # Tracked: the paragraphs stay until the user accepts the deletion; they read as empty.
    assert [p.text for p in after] == [p.text if not 3 <= p.index <= 5 else "" for p in before]
    # Surviving paragraphs keep their styles (the break deleted is the one before the range). The
    # struck-through paragraphs show the previous paragraph's style until the user reviews them.
    assert [p.style for p in after if not 3 <= p.index <= 5] == [p.style for p in before if not 3 <= p.index <= 5]
    added = [x for x in await b1_lo("test_redlines") if x not in before_redlines]
    assert {x["type"] for x in added if x["text"]} == {"Delete"}
    assert {x["author"] for x in added} == {"A6 Tester"}  # LO's own (F13)
    [marker] = await b1_lo("test_comments")
    assert marker["name"] == r["marker_comment_id"] and marker["content"] == "[Calvin & Hobbes] edited"
    assert marker["author"] == "A6 Tester"  # D37
    state = await b1_lo("test_state")
    assert state["undo"][0] == "Calvin & Hobbes: delete paragraphs" and state["location"] == ""
    assert state["track_changes"] is True
    await b1_lo("test_undo")
    assert [(p.text, p.style) for p in await json_paras(daemon)] == [(p.text, p.style) for p in before]
    assert await b1_lo("test_comments") == [] and await b1_lo("test_redlines") == before_redlines
    # The user rejects all changes: every paragraph is back with its style (and the reviewer's
    # earlier deletion of "lazy " is rejected too).
    await daemon.tools.call("delete_paragraphs", range_args(before, 3, 5))
    await b1_lo("test_review", accept=False)
    rejected = await json_paras(daemon)
    assert [p.style for p in rejected] == [p.style for p in before]
    assert rejected[5].text == "The quick lazy fox runs the installer."
    assert [p.text for p in rejected if p.index != 5] == [p.text for p in before if p.index != 5]
    await b1_lo("test_undo")
    await b1_lo("test_undo")
    # The user accepts: the paragraphs are gone, the others as they were.
    await daemon.tools.call("delete_paragraphs", range_args(before, 3, 5))
    await b1_lo("test_review", accept=True)
    accepted = await json_paras(daemon)
    assert [(p.text, p.style) for p in accepted] == [(p.text, p.style) for p in before if not 3 <= p.index <= 5]


async def test_b6_delete_from_the_first_paragraph_keeps_the_next_ones_style(b1_lo, daemon):
    before = await json_paras(daemon)
    await daemon.tools.call("delete_paragraphs", range_args(before, 0, 1))
    after = await json_paras(daemon)
    assert [p.text for p in after[:2]] == ["", ""]
    assert [(p.text, p.style) for p in after[2:]] == [(p.text, p.style) for p in before[2:]]
    await b1_lo("test_review", accept=True)
    assert [(p.text, p.style) for p in await json_paras(daemon)] == [(p.text, p.style) for p in before[2:]]


async def test_b6_untracked_delete_only_when_allowed(b1_lo, daemon):
    from cb_live_office_mcp_server.model import AgentSettings

    await b1_lo("test_set_tracking", on=False)
    before = await json_paras(daemon)
    err = await office_error(daemon.tools.call("delete_paragraphs", range_args(before, 7, 7)))
    assert err.code is ErrorCode.TRACKING_OFF
    r = await daemon.tools.call("delete_paragraphs", {**range_args(before, 7, 7), "track": False},
                                AgentSettings("Hobbes"))
    assert r["tracked"] is False
    assert [(p.text, p.style) for p in await json_paras(daemon)] == [
        (p.text, p.style) for p in before if p.index != 7
    ]
    [marker] = await b1_lo("test_comments")
    assert marker["content"] == "[Hobbes] edited" and marker["name"] == r["marker_comment_id"]
    assert (await b1_lo("test_state"))["track_changes"] is False  # never switched
    # Through the last paragraph: gone, as in Word; the paragraph before keeps its style.
    now = await json_paras(daemon)
    await daemon.tools.call("delete_paragraphs", {**range_args(now, 7, 8), "track": False},
                            AgentSettings(mark_edits="none"))
    assert [(p.text, p.style) for p in await json_paras(daemon)] == [(p.text, p.style) for p in now[:7]]
    await b1_lo("test_undo")
    await b1_lo("test_undo")
    assert [p.text for p in await json_paras(daemon)] == [p.text for p in before]


async def test_b6_stale_range_leaves_every_paragraph_intact(b1_lo, daemon):
    before = await json_paras(daemon)
    await b1_lo("test_user", paragraph=4, op="type_at_end", text=" (Sonoma)")
    state = await b1_lo("test_state")
    for tool, extra in (("delete_paragraphs", {}), ("set_style", {"style": "Heading 1", "track": False})):
        err = await office_error(daemon.tools.call(tool, {**range_args(before, 3, 5), **extra}))
        assert err.code is ErrorCode.CONFLICT_CHANGED and err.details["changed"] == [4]
    after = await json_paras(daemon)
    assert [(p.text, p.style) for p in after] == [
        (p.text + (" (Sonoma)" if p.index == 4 else ""), p.style) for p in before
    ]
    assert (await b1_lo("test_state"))["undo"] == state["undo"] and await b1_lo("test_comments") == []


async def test_b6_set_style_affects_only_its_target_in_one_undo_step(b1_lo, daemon):
    before = await json_paras(daemon)
    before_redlines = await b1_lo("test_redlines")
    state = await b1_lo("test_state")
    # LibreOffice records no revision for a paragraph style (a UNO write, or XRedline.makeRedline,
    # whose revision rejecting does not undo): with track=true the call is refused, nothing written.
    err = await office_error(daemon.tools.call("set_style", {"style": "Heading 3", **range_args(before, 7, 7)}))
    assert err.code is ErrorCode.UNSUPPORTED and "track=false" in err.hint
    assert (await b1_lo("test_state"))["undo"] == state["undo"]
    r = await daemon.tools.call("set_style", {"style": "Heading 3", **range_args(before, 7, 7), "track": False})
    assert r["old_styles"] == ["Standard"] and r["tracked"] is False
    assert [(p["index"], p["style"], p["level"], p["hash"]) for p in r["paragraphs"]] == [
        (7, "Heading 3", 3, before[7].hash)
    ]
    assert (await read_md(daemon, start=6, end=9)) == ["| ## Zusammenfassung", "| ### Summary text.", "| # Notes"]
    after = await json_paras(daemon)
    assert [(p.text, p.style) for p in after if p.index != 7] == [(p.text, p.style) for p in before if p.index != 7]
    [marker] = await b1_lo("test_comments")
    assert marker["anchor"] == "Summary text." and marker["name"] == r["marker_comment_id"]
    added = [x for x in await b1_lo("test_redlines") if x not in before_redlines]
    assert [(x["type"], x["text"]) for x in added] == [("Insert", "")]  # the marker's anchor only
    assert {x["author"] for x in added} == {"A6 Tester"}  # LO's own (F13)
    state = await b1_lo("test_state")
    assert state["undo"][0] == "Calvin & Hobbes: set style" and state["location"] == ""
    assert state["track_changes"] is True  # never switched
    await b1_lo("test_undo")
    assert [(p.text, p.style) for p in await json_paras(daemon)] == [(p.text, p.style) for p in before]
    assert await b1_lo("test_comments") == []


async def test_b6_set_style_by_display_name_and_unknown_style(b1_lo, daemon):
    from cb_live_office_mcp_server.model import AgentSettings

    before = await json_paras(daemon)
    r = await daemon.tools.call("set_style", {"style": "Default Paragraph Style", **range_args(before, 8, 9),
                                              "track": False}, AgentSettings(mark_edits="none"))
    assert [p["style"] for p in r["paragraphs"]] == ["Standard", "Standard"] and r["paragraphs"][0]["level"] == 0
    assert "marker_comment_id" not in r and await b1_lo("test_comments") == []
    state = await b1_lo("test_state")
    err = await office_error(daemon.tools.call("set_style", {"style": "No Such Style", **range_args(before, 0, 0),
                                                             "track": False}))
    assert err.code is ErrorCode.CONFLICT_NOT_FOUND and "Heading 1" in err.details["available"]
    assert (await b1_lo("test_state"))["undo"] == state["undo"]




# --- B7: list_comments and add_comment in a real Writer -------------------------------------


async def test_b7_add_and_list_comments(b1_lo, daemon):
    from cb_live_office_mcp_server.model import AgentSettings

    susan = await b1_lo("test_user_comment", paragraph=1, author="Susan Reviewer", initials="SR",
                        text="Is this welcoming?", resolved=True)
    await b1_lo("test_user_comment", paragraph=1, author="Tom", initials="T", text="Yes.", reply_to=susan)
    others = await b1_lo("test_comments")
    redlines = await b1_lo("test_redlines")

    err = await office_error(daemon.tools.call("add_comment", {"document": "lo1", "text": "x", "anchor": "installer"}))
    assert err.code is ErrorCode.AMBIGUOUS
    r = await daemon.tools.call("add_comment", {"document": "lo1", "text": "Check this.", "anchor": "installer",
                                                "occurrence": 2})
    assert (r["text"], r["anchor_text"], r["paragraph"]) == ("[Calvin & Hobbes] Check this.", "installer", 5)
    assert r["author"] == "A6 Tester" and r["date"]  # the profile user and the clock (D37)

    listed = (await daemon.tools.call("list_comments", {"document": "lo1"}))["comments"]
    assert [(c["id"], c["paragraph"]) for c in listed] == [(susan, 1), (r["id"], 5)]
    thread = listed[0]
    assert (thread["author"], thread["text"], thread["anchor_text"], thread["resolved"]) == (
        "Susan Reviewer", "Is this welcoming?", "Welcome to the guide.", True)
    assert [(x["author"], x["text"], x["parent_id"]) for x in thread["replies"]] == [("Tom", "Yes.", susan)]
    assert listed[1]["resolved"] is False and listed[1]["replies"] == []
    # Other comments' authors, initials and dates are unchanged; revision authors stay LO's own (F13).
    now = await b1_lo("test_comments")
    assert [c for c in now if c["name"] != r["id"]] == others
    [mine] = [c for c in now if c["name"] == r["id"]]
    assert mine["author"] == "A6 Tester" and mine["year"] >= 2026  # the profile (no initials set) and the clock
    assert {x["author"] for x in await b1_lo("test_redlines")} <= {x["author"] for x in redlines} | {"A6 Tester"}

    state = await b1_lo("test_state")
    assert state["undo"][0] == "Calvin & Hobbes: comment" and state["location"] == ""
    await b1_lo("test_undo")  # one undo removes the comment, nothing else
    assert await b1_lo("test_comments") == others

    # A whole paragraph, a custom label, and tracking off: comments need no tracking.
    await b1_lo("test_set_tracking", on=False)
    paras = await json_paras(daemon)
    r = await daemon.tools.call("add_comment", {"document": "lo1", "text": "Short?", "paragraph": 7,
                                                "expect_hash": paras[7].hash}, AgentSettings("Hobbes"))
    assert (r["text"], r["anchor_text"]) == ("[Hobbes] Short?", "Summary text.")
    assert [p.text for p in await json_paras(daemon)] == [p.text for p in paras]
    assert (await b1_lo("test_state"))["track_changes"] is False


async def test_b7_refusals_write_nothing(b1_lo, daemon):
    state = await b1_lo("test_state")
    err = await office_error(daemon.tools.call("add_comment", {"document": "lo1", "text": "x", "anchor": "lazy"}))
    assert err.code is ErrorCode.CONFLICT_NOT_FOUND  # only in a tracked deletion (D35)
    err = await office_error(daemon.tools.call("add_comment", {"document": "lo1", "text": "x", "paragraph": 1,
                                                               "expect_hash": "00000000"}))
    assert err.code is ErrorCode.CONFLICT_CHANGED
    assert (await b1_lo("test_state"))["undo"] == state["undo"] and await b1_lo("test_comments") == []


# --- B8: replies and resolution in a real Writer ---------------------------------------------


async def test_b8_reply_joins_the_thread_in_one_undo_step(b1_lo, daemon):
    from cb_live_office_mcp_server.model import AgentSettings

    susan = await b1_lo("test_user_comment", paragraph=1, author="Susan Reviewer", initials="SR",
                        text="Is this welcoming?")
    tom = await b1_lo("test_user_comment", paragraph=1, author="Tom", initials="T", text="Yes.", reply_to=susan)
    others = await b1_lo("test_comments")
    texts = [p.text for p in await json_paras(daemon)]

    r = await daemon.tools.call("add_comment", {"document": "lo1", "text": "Agreed.", "reply_to": susan},
                                AgentSettings("Hobbes"))
    assert (r["text"], r["parent_id"], r["paragraph"]) == ("[Hobbes] Agreed.", susan, 1)
    assert r["author"] == "A6 Tester" and r["date"]  # the profile user and the clock (D37)
    listed = (await daemon.tools.call("list_comments", {"document": "lo1"}))["comments"]
    assert [c["id"] for c in listed] == [susan]  # no separate top-level comment
    assert [(x["id"], x["author"], x["parent_id"]) for x in listed[0]["replies"]] == [
        (tom, "Tom", susan), (r["id"], "A6 Tester", susan)]
    now = await b1_lo("test_comments")
    assert [c for c in now if c["name"] != r["id"]] == others  # other comments untouched (F13)
    [mine] = [c for c in now if c["name"] == r["id"]]
    assert mine["parent"] == susan
    assert [p.text for p in await json_paras(daemon)] == texts

    # A reply to a reply nests under it (as in LO's UI) and shows in the root's thread.
    r2 = await daemon.tools.call("add_comment", {"document": "lo1", "text": "Me too.", "reply_to": tom})
    assert r2["parent_id"] == susan
    assert [c for c in await b1_lo("test_comments") if c["name"] == r2["id"]][0]["parent"] == tom

    state = await b1_lo("test_state")
    assert state["undo"][0] == "Calvin & Hobbes: reply" and state["location"] == ""
    await b1_lo("test_undo")
    await b1_lo("test_undo")  # one undo per reply
    assert await b1_lo("test_comments") == others


async def test_b8_resolve_updates_only_its_comment(b1_lo, daemon):
    from cb_live_office_mcp_server.model import AgentSettings

    a = await b1_lo("test_user_comment", paragraph=1, author="Susan", text="One")
    reply = await b1_lo("test_user_comment", paragraph=1, author="Tom", text="Re", reply_to=a)
    b = await b1_lo("test_user_comment", paragraph=4, author="Tom", text="Two")
    before = await b1_lo("test_comments")
    r = await daemon.tools.call("resolve_comment", {"document": "lo1", "comment_id": a}, AgentSettings("Hobbes"))
    assert r == {"document": "lo1", "id": a, "resolved": True}
    listed = {c["id"]: c["resolved"] for c in (await daemon.tools.call("list_comments", {"document": "lo1"}))["comments"]}
    assert listed == {a: True, b: False}
    now = await b1_lo("test_comments")
    assert [{**c, "resolved": False} if c["name"] == a else c for c in now] == before  # only Resolved changed
    assert (await b1_lo("test_state"))["undo"][0] == "Hobbes: resolve comment"
    await daemon.tools.call("resolve_comment", {"document": "lo1", "comment_id": a, "resolved": False})
    assert await b1_lo("test_comments") == before

    state = await b1_lo("test_state")
    err = await office_error(daemon.tools.call("resolve_comment", {"document": "lo1", "comment_id": reply}))
    assert err.code is ErrorCode.UNSUPPORTED and a in err.hint
    err = await office_error(daemon.tools.call("resolve_comment", {"document": "lo1", "comment_id": "nope"}))
    assert err.code is ErrorCode.CONFLICT_NOT_FOUND
    err = await office_error(daemon.tools.call("add_comment", {"document": "lo1", "text": "x", "reply_to": "nope"}))
    assert err.code is ErrorCode.CONFLICT_NOT_FOUND
    assert (await b1_lo("test_state"))["undo"] == state["undo"] and await b1_lo("test_comments") == before


# --- B10: the agent cursor in the frame's status bar ---------------------------------


async def b10_status_cleared(probe, timeout=3.0):
    loop = asyncio.get_running_loop()
    deadline = loop.time() + timeout
    while (await probe("test_status"))["shown"]:
        assert loop.time() < deadline, "the status bar indicator was not cleared"
        await asyncio.sleep(0.05)


async def b10_snapshot(probe):
    """Everything the agent cursor must leave alone (spec §5.2, S3)."""
    return [await probe(m) for m in ("test_state", "test_view", "test_fingerprint", "test_comments", "test_redlines")]


async def test_b10_cursor_changes_nothing_in_the_document(b1_lo, daemon):
    from cb_live_office_mcp_server.cursor import CursorState, location_of

    key = daemon.registry.resolve("lo1").key
    backend = backend_of(daemon)
    await b1_lo("test_select", paragraph=3, start=8, end=17)  # "installer"
    before = await b10_snapshot(b1_lo)
    assert before[0]["modified"] is False and before[1]["string"] == "installer"
    paras = (await daemon.tools.call("read", {"document": "lo1", "format": "json"}))["paragraphs"]
    for state in ("queued", "running"):
        await backend.show_cursor(key, CursorState("Hobbes", "edit", state, location_of(paras, 3)))
        assert (await b1_lo("test_status"))["shown"] is True
        assert await b10_snapshot(b1_lo) == before
    await backend.show_cursor(key, None)
    assert (await b1_lo("test_status"))["shown"] is False
    assert await b10_snapshot(b1_lo) == before
    assert (await daemon.tools.call("get_selection", {"document": "lo1"}))["text"] == "installer"


async def test_b10_edit_clears_its_cursor_and_adds_only_its_own_undo_step(b1_lo, daemon):
    from cb_live_office_mcp_server.model import AgentSettings

    undo = (await b1_lo("test_state"))["undo"]
    texts = await body(daemon)
    await replace(daemon, AgentSettings("Hobbes"), old="installer", within_paragraph=3, new="setup")
    await b10_status_cleared(b1_lo)
    assert len((await b1_lo("test_state"))["undo"]) == len(undo) + 1
    await b1_lo("test_undo")
    assert (await b1_lo("test_state"))["undo"] == undo and await body(daemon) == texts


async def test_b10_cursor_clears_after_idle_while_the_edit_still_runs(b1_lo, daemon):
    from cb_live_office_mcp_server.model import ParagraphTarget, paragraph_hash

    daemon.cursors.idle = 0.5
    doc = daemon.registry.resolve("lo1")
    before = await b10_snapshot(b1_lo)
    loop = asyncio.get_running_loop()
    async with daemon.cursors.edit(doc, "Hobbes", "edit", ParagraphTarget(3, paragraph_hash("Run the installer."))) as e:
        daemon.cursors.running(e)
        await wait_until(lambda: daemon.cursors.shown("lo1") and daemon.cursors.shown("lo1").location)
        assert daemon.cursors.shown("lo1").text == "Hobbes is editing: Install › Run the installer."
        shown_at = loop.time()
        assert (await b1_lo("test_status"))["shown"] is True
        await wait_until(lambda: daemon.cursors.shown("lo1") is None, timeout=3)
        assert loop.time() - shown_at < 1.5
        await b10_status_cleared(b1_lo, timeout=1)
    assert await b10_snapshot(b1_lo) == before


# --- C5: user and agents edit at the same time ---------------------------------------------


async def test_c5_user_edit_after_the_read_refuses_every_stale_write(b1_lo, daemon):
    """The user types into a paragraph between the agent's read and its edits: each
    paragraph-targeted tool is refused, text-anchored edits see the live text, nothing is lost."""
    stale = (await json_paras(daemon))[3]  # "Run the installer."
    guard = {"document": "lo1", "paragraph": 3, "expect_hash": stale.hash, "id": stale.id}
    await b1_lo("test_user", op="type_at_end", paragraph=3, text=" Then restart")
    await b1_lo("test_user", op="delete", paragraph=7, track=False)  # "Summary text."
    live = await body(daemon)
    state = await b1_lo("test_state")
    for tool, extra in (
        ("delete_paragraphs", {}),
        ("set_style", {"style": "Heading 1", "track": False}),
        ("insert_paragraphs", {"content": "x", "position": "after"}),
        ("add_comment", {"text": "x"}),
    ):
        err = await office_error(daemon.tools.call(tool, {**guard, **extra}))
        assert err.code is ErrorCode.CONFLICT_CHANGED, tool
    err = await office_error(replace(daemon, old="Summary text", new="x"))  # the user deleted it
    assert err.code is ErrorCode.CONFLICT_NOT_FOUND
    err = await office_error(replace(daemon, old="installer", new="setup"))  # also in paragraph 5
    assert err.code is ErrorCode.AMBIGUOUS
    assert await body(daemon) == live and live[3] == "Run the installer. Then restart"
    assert (await b1_lo("test_state"))["undo"] == state["undo"] and await b1_lo("test_comments") == []

    # Re-read, then the edit goes through and keeps the user's words.
    fresh = (await json_paras(daemon))[3]
    await daemon.tools.call("delete_paragraphs", {**guard, "expect_hash": fresh.hash, "id": fresh.id})
    await b1_lo("test_undo")
    assert await body(daemon) == live


async def test_c5_two_agents_on_one_paragraph_one_wins_one_conflicts(b1_lo, daemon):
    from cb_live_office_mcp_server.model import AgentSettings

    para = (await json_paras(daemon))[7]  # "Summary text."
    undo = len((await b1_lo("test_state"))["undo"])
    calvin = replace(daemon, AgentSettings("Calvin"), old="Summary text.", new="Short summary.")
    hobbes = daemon.tools.call("delete_paragraphs", {"document": "lo1", "paragraph": 7, "expect_hash": para.hash,
                                                     "id": para.id}, AgentSettings("Hobbes"))
    results = await asyncio.gather(calvin, hobbes, return_exceptions=True)
    errors = [r for r in results if isinstance(r, OfficeError)]
    assert len(errors) == 1 and errors[0].code in (ErrorCode.CONFLICT_CHANGED, ErrorCode.CONFLICT_NOT_FOUND)
    assert not any(isinstance(r, BaseException) and not isinstance(r, OfficeError) for r in results)
    [marker] = await b1_lo("test_comments")
    winner = "Calvin" if isinstance(results[1], OfficeError) else "Hobbes"
    assert marker["content"] == f"[{winner}] edited"
    assert len((await b1_lo("test_state"))["undo"]) == undo + 1  # only the winner's edit


async def test_c5_shared_undo_stack_with_the_user(b1_lo, daemon):
    """Agent and user share one undo stack: the user's later typing is undone first."""
    before = await body(daemon)
    await replace(daemon, old="Summary text.", new="Short summary.")
    await b1_lo("test_user", op="type_at_end", paragraph=9, text=" More.")
    assert (await body(daemon))[9] == "Last paragraph. More."
    await b1_lo("test_undo")
    after_one = await body(daemon)
    assert after_one[9] == "Last paragraph." and after_one[7] == "Short summary."
    await b1_lo("test_undo")
    assert await body(daemon) == before and await b1_lo("test_comments") == []


# --- C7: local-only boundary in a real LibreOffice ------------------------------------------


def lsof(*args: str) -> str:
    import subprocess

    res = subprocess.run(["lsof", "-nP", *args], capture_output=True, text=True)
    return res.stdout  # exit 1 with no output means nothing matched


@pytest.mark.skipif(shutil.which("lsof") is None, reason="needs lsof")
async def test_c7_libreoffice_opens_no_network_listener_and_the_helper_socket_is_private(libreoffice, daemon):
    import stat

    await asyncio.to_thread(libreoffice.start, FIXTURE)
    assert await open_documents(daemon)
    await daemon.tools.call("read", {"document": "lo1"})
    # No TCP/UDP listener in soffice: the helper is in-process, no UNO acceptor (no --accept).
    assert lsof("-a", "-p", str(libreoffice.pid), "-iTCP", "-sTCP:LISTEN") == ""
    assert lsof("-a", "-p", str(libreoffice.pid), "-iUDP") == ""
    sock = libreoffice.socket
    st = os.stat(sock)
    assert stat.S_ISSOCK(st.st_mode) and stat.S_IMODE(st.st_mode) == 0o600 and st.st_uid == os.getuid()
    st = os.stat(sock.parent)
    assert stat.S_IMODE(st.st_mode) == 0o700 and st.st_uid == os.getuid()
    assert str(sock) in lsof("-a", "-p", str(libreoffice.pid), "-U")  # soffice owns that socket


async def test_c7_tools_never_write_the_document_file(libreoffice, daemon, monkeypatch, tmp_path):
    """Every write tool on a saved file: the file on disk stays byte-for-byte the same."""
    from cb_live_office_mcp_server.model import AgentSettings

    monkeypatch.setenv("CB_LIVE_OFFICE_HELPER_TESTING", "1")
    doc = tmp_path / "c7.fodt"
    shutil.copyfile(B1_FIXTURE, doc)
    before = (doc.read_bytes(), doc.stat().st_mtime_ns)
    await asyncio.to_thread(libreoffice.start, doc, as_new=False)
    [listed] = await open_documents(daemon)
    key = daemon.registry.resolve(listed.id).key
    backend = backend_of(daemon)

    async def probe(method, **params):
        return await backend._call(method, {"doc": key, **params})

    target = {"document": listed.id}
    await daemon.tools.call("replace_text", {**target, "old": "Summary text.", "new": "Short summary."},
                            AgentSettings())
    paras = (await daemon.tools.call("read", {**target, "format": "json"}))["paragraphs"]
    await daemon.tools.call("insert_paragraphs", {**target, "content": "Added **here**.", "position": "after",
                                                  "paragraph": 1, "expect_hash": paras[1].hash, "id": paras[1].id})
    paras = (await daemon.tools.call("read", {**target, "format": "json"}))["paragraphs"]
    await daemon.tools.call("set_style", {**target, "style": "Heading 2", "paragraph": 2, "track": False,
                                          "expect_hash": paras[2].hash, "id": paras[2].id})
    paras = (await daemon.tools.call("read", {**target, "format": "json"}))["paragraphs"]
    await daemon.tools.call("delete_paragraphs", {**target, "paragraph": 2, "expect_hash": paras[2].hash,
                                                  "id": paras[2].id})
    c = await daemon.tools.call("add_comment", {**target, "text": "Check.", "anchor": "Welcome"})
    await daemon.tools.call("add_comment", {**target, "text": "Reply.", "reply_to": c["id"]})
    await daemon.tools.call("resolve_comment", {**target, "comment_id": c["id"]})

    state = await probe("test_state")
    assert state["location"] == doc.as_uri() and state["modified"] is True  # edited, not saved
    assert (doc.read_bytes(), doc.stat().st_mtime_ns) == before


# --- v0.2 gate: inventory, EDITOR_BUSY and latency in a real Writer --------------------------


def gate_caller(daemon):
    from . import gate

    async def call(name, args):
        return gate.json_of(await daemon.tools.call(name, args))
    return call


async def test_v02_gate_inventory_in_writer(b1_lo, daemon):
    from . import gate

    async def select(paragraph, start, end):
        await b1_lo("test_select", paragraph=paragraph, start=start, end=end)

    # LibreOffice cannot track paragraph style changes (D41), so set_style runs untracked.
    assert await gate.inventory(gate_caller(daemon), "lo1", select, style_track=False) == []


async def test_v02_gate_busy_writer_gives_editor_busy_and_writes_nothing_later(libreoffice, daemon, monkeypatch):
    """A blocked main thread (a modal dialog): every tool gives EDITOR_BUSY, and none of those
    calls runs once LibreOffice is free again."""
    from . import gate

    monkeypatch.setenv("CB_LIVE_OFFICE_HELPER_TESTING", "1")
    monkeypatch.setenv("CB_LIVE_OFFICE_HELPER_MAIN_TIMEOUT", "0.5")
    await asyncio.to_thread(libreoffice.start, B1_FIXTURE)
    assert await open_documents(daemon)
    backend = backend_of(daemon)
    key = daemon.registry.resolve("lo1").key
    call = gate_caller(daemon)
    before = await call("read", {"document": "lo1", "format": "json"})
    undo = (await backend._call("test_state", {"doc": key}))["undo"]

    block = asyncio.create_task(backend._request(await backend._ensure_connected(), "test_block",
                                                 {"seconds": 20}, 30))
    await asyncio.sleep(0.3)
    # Requests on the connection queue behind the blocked one; each gives up after this.
    backend.call_timeout = 1.0
    problems = await gate.busy(call, "lo1")
    assert problems == [], problems
    # Writer lists live (Word answers from its cache); wait_for_comments retries only later polls.
    assert (await office_error(call("list_documents", {}))).code is ErrorCode.EDITOR_BUSY
    err = await office_error(call("wait_for_comments", {"document": "lo1", "timeout": 1}))
    assert err.code is ErrorCode.EDITOR_BUSY
    await block
    backend.call_timeout = 5.0

    assert await call("read", {"document": "lo1", "format": "json"}) == before
    state = await backend._call("test_state", {"doc": key})
    assert state["undo"] == undo and await backend._call("test_comments", {"doc": key}) == []


def write_fodt(path, paragraphs):
    from xml.sax.saxutils import escape

    body = "\n".join(f'<text:h text:outline-level="1">{escape(t)}</text:h>' if style == "Heading 1"
                     else f"<text:p>{escape(t)}</text:p>" for t, style in paragraphs)
    path.write_text(f"""<?xml version="1.0" encoding="UTF-8"?>
<office:document xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
  xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0"
  office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text">
 <office:settings><config:config-item-set config:name="ooo:configuration-settings">
  <config:config-item config:name="RecordChanges" config:type="boolean">true</config:config-item>
 </config:config-item-set></office:settings>
 <office:body><office:text>
<text:tracked-changes text:track-changes="true"/>
{body}
 </office:text></office:body>
</office:document>
""")


async def test_v02_gate_latency_on_50_pages_in_writer(libreoffice, daemon, tmp_path, capsys):
    """N5: typical read/edit round trip < 500 ms on a 50-page document. Prints the table."""
    from . import gate

    doc = tmp_path / "gate50.fodt"
    write_fodt(doc, gate.big_document())
    await asyncio.to_thread(libreoffice.start, doc)
    assert await open_documents(daemon)
    backend_of(daemon).call_timeout = 30.0
    results = await gate.latency(gate_caller(daemon), "lo1")
    pages = (await daemon.tools.call("read", {"document": "lo1", "format": "json"}))["total"]
    with capsys.disabled():
        print(f"\nWriter, {pages} paragraphs (50 pages):\n{gate.format_latency(results)}")
    typical = ["read 20 paragraphs", "read section", "find", "replace_text", "add_comment", "insert_paragraphs"]
    assert all(results[op]["median"] < gate.TARGET_MS for op in typical), gate.format_latency(results)


# --- L1: links in a real Writer ----------------------------------------------------------------

L1_FIXTURE = FIXTURES / "l1.fodt"
DOCS = "https://example.com/docs"
LINKED = "Read [the docs](https://example.com/docs) and [mail us](mailto:help@example.com)."


@pytest.fixture
async def l1_lo(libreoffice, daemon, monkeypatch):
    monkeypatch.setenv("CB_LIVE_OFFICE_HELPER_TESTING", "1")
    await asyncio.to_thread(libreoffice.start, L1_FIXTURE)
    assert await open_documents(daemon)
    key = daemon.registry.resolve("lo1").key
    backend = backend_of(daemon)

    async def probe(method, **params):
        return await backend._call(method, {"doc": key, **params})

    return probe


async def md(daemon, start=0, end=None):
    out = await daemon.tools.call("read", {"document": "lo1", "start": start, "end": end})
    return [line.split(" | ", 1)[1] for line in out.splitlines()[1:]]


async def set_link(daemon, **args):
    return await daemon.tools.call("set_link", {"document": "lo1", **args})


async def test_l1_reads_links_and_inserted_links_read_back_exactly(l1_lo, daemon):
    assert await md(daemon) == ["# Links", LINKED, "A **[bold link](https://example.com/b)** here.",
                                "Plain words to link later.", "Last paragraph."]
    content = f"{LINKED}\nNew [linked **text**](https://x.org/a_(b)), [top](#top)\\n*[c](mailto:c@d.e)* x"
    before = await l1_lo("test_redlines")
    r = await daemon.tools.call("insert_paragraphs", {"document": "lo1", "content": content, "text": "Last"})
    assert r["tracked"] is True
    assert await md(daemon, 5, 7) == content.split("\n")
    added = [x for x in await l1_lo("test_redlines") if x not in before]
    assert [x["type"] for x in added] == ["Insert", "Insert"]  # the paragraphs and the marker; no Format
    await l1_lo("test_review", accept=False)  # rejecting the insertion removes all of it
    assert await md(daemon, 3) == ["Plain words to link later.", "Last paragraph."]


async def test_l1_tracked_add_is_one_undo_step_and_reject_removes_it(l1_lo, daemon):
    r = await set_link(daemon, text="words", url="https://n.org/")
    assert r["old_links"] == [] and r["tracked"] is True
    assert (await md(daemon, 3, 4)) == ["Plain [words](https://n.org/) to link later."]
    assert [x["type"] for x in await l1_lo("test_redlines")] == ["Format", "Insert"]  # the link, the marker
    [marker] = await l1_lo("test_comments")
    assert marker["name"] == r["marker_comment_id"] and marker["anchor"] == "words"
    assert (await l1_lo("test_state"))["undo"][0] == "Calvin & Hobbes: set link"
    await l1_lo("test_undo")
    assert (await md(daemon, 3, 4)) == ["Plain words to link later."] and await l1_lo("test_comments") == []
    await set_link(daemon, text="words", url="https://n.org/")
    await l1_lo("test_review", accept=False)
    assert (await md(daemon, 3, 4)) == ["Plain words to link later."]


async def test_l1_change_and_remove_need_track_false_and_undo_restores(l1_lo, daemon):
    before = await l1_lo("test_state")
    for args in ({"text": "the docs", "url": "https://n.org/"}, {"text": "mail us", "url": None}):
        err = await office_error(set_link(daemon, **args))
        assert err.code is ErrorCode.UNSUPPORTED and "track=false" in err.hint
    assert (await l1_lo("test_state"))["undo"] == before["undo"] and await md(daemon, 1, 2) == [LINKED]
    r = await set_link(daemon, text="the docs", url="https://n.org/", expect_url=DOCS, track=False)
    assert r["old_links"] == [DOCS] and r["tracked"] is False
    assert (await md(daemon, 1, 2))[0].startswith("Read [the docs](https://n.org/) and")
    await l1_lo("test_undo")
    assert await md(daemon, 1, 2) == [LINKED]  # the old URL is back
    r = await set_link(daemon, text="Read the docs and mail us.", url=None, track=False)
    assert r["old_links"] == [DOCS, "mailto:help@example.com"]
    assert await md(daemon, 1, 2) == ["Read the docs and mail us."]
    await l1_lo("test_undo")
    assert await md(daemon, 1, 2) == [LINKED]


async def test_l1_refusals_write_nothing(l1_lo, daemon):
    before = await l1_lo("test_state")
    for args, code in [
        ({"text": "the docs", "url": "#top", "expect_url": "https://other/", "track": False}, ErrorCode.CONFLICT_CHANGED),
        ({"text": "docs", "url": "#top", "track": False}, ErrorCode.UNSUPPORTED),  # partly covered
        ({"text": "Plain", "url": None, "track": False}, ErrorCode.CONFLICT_NOT_FOUND),
    ]:
        assert (await office_error(set_link(daemon, **args))).code is code, args
    for url in ("file:///etc/passwd", "javascript:alert(1)"):
        with pytest.raises(InvalidRequest):
            await set_link(daemon, text="words", url=url)
    assert (await l1_lo("test_state"))["undo"] == before["undo"] and await l1_lo("test_comments") == []


async def test_l1_replace_text_inside_or_over_a_link_keeps_it(l1_lo, daemon):
    await daemon.tools.call("replace_text", {"document": "lo1", "old": "docs", "new": "manual"})
    await daemon.tools.call("replace_text", {"document": "lo1", "old": "mail us", "new": "write"})
    await daemon.tools.call("replace_text", {"document": "lo1", "old": "bold link", "new": "strong"})
    assert await md(daemon, 1, 3) == ["Read [the manual](https://example.com/docs) and [write](mailto:help@example.com).",
                                      "A **[strong](https://example.com/b)** here."]
    assert {x["type"] for x in await l1_lo("test_redlines")} == {"Delete", "Insert"}
    await l1_lo("test_review", accept=False)
    assert await md(daemon, 1, 3) == [LINKED, "A **[bold link](https://example.com/b)** here."]


async def test_l1_selection_target(l1_lo, daemon):
    await l1_lo("test_select", paragraph=3, start=6, end=11)  # "words"
    r = await set_link(daemon, selection=True, url="#top")
    assert r["old_text"] == "words" and (await md(daemon, 3, 4)) == ["Plain [words](#top) to link later."]
