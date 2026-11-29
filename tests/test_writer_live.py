"""A6 against a real LibreOffice: the extension, its helper and the Writer backend.

Runs an isolated headless soffice with a throw-away profile (`lo_harness`).
Skipped when LibreOffice is not installed or `CB_LIVE_OFFICE_LO_TESTS=0`.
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
from cb_live_office_mcp_server.errors import ErrorCode, OfficeError
from cb_live_office_mcp_server.ipc import RuntimePaths
from cb_live_office_mcp_server.model import paragraph_hash
from cb_live_office_mcp_server.writer import WriterBackend

from .conftest import RawClient, wait_until
from .lo_harness import FIXTURES, LibreOffice, LibreOfficeUnavailable, make_profile

SOFFICE = lo_extension.find_soffice()

pytestmark = [
    pytest.mark.skipif(SOFFICE is None or not SOFFICE.exists(), reason="LibreOffice is not installed"),
    pytest.mark.skipif(os.environ.get("CB_LIVE_OFFICE_LO_TESTS") == "0", reason="CB_LIVE_OFFICE_LO_TESTS=0"),
]

FIXTURE = FIXTURES / "a6.fodt"


@pytest.fixture(scope="module")
def profile():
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
    assert "0.0.1" in err.hint and "9.9.9" in err.hint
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
