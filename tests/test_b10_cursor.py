"""B10: the agent cursor through the tools and the fake editor (spec §5.2).

Queued/running state, location (heading › preview), clearing on completion
or after the idle time, and that publishing never changes the document or
delays or fails an edit. The editors' halves are in test_b10_word.py,
test_b10_writer.py, addin/test/cursor.test.mjs, and live in
test_writer_live.py / tests/manual/word_b10_live.py.
"""

from __future__ import annotations

import asyncio

import pytest

from cb_live_office_mcp_server.cursor import (
    CursorBoard,
    CursorState,
    Location,
    location_of,
    shorten,
)
from cb_live_office_mcp_server.daemon import Daemon
from cb_live_office_mcp_server.errors import ErrorCode, OfficeError
from cb_live_office_mcp_server.fake import FAKE_CAPABILITIES, FakeBackend
from cb_live_office_mcp_server.model import AgentSettings, Capability, Para, paragraph_hash
from cb_live_office_mcp_server.registry import DocumentRegistry
from cb_live_office_mcp_server.tools import ToolSet

from .conftest import wait_until

DOC = [
    ("Guide", "Heading 1"),
    "Welcome to the guide.",
    ("Setup", "Heading 2"),
    "Run the installer and follow every prompt it shows until the end.",
    "Restart.",
]
HOBBES = AgentSettings("Hobbes")
CALVIN = AgentSettings("Calvin")


@pytest.fixture
def fake():
    b = FakeBackend()
    b.add_document("d", "Doc", list(DOC), track_changes=True)
    return b


@pytest.fixture
def board():
    return CursorBoard()


@pytest.fixture
async def tools(fake, board):
    yield ToolSet(DocumentRegistry([fake]), cursors=board)
    await board.close()


def h(text: str) -> str:
    return paragraph_hash(text)


def texts(log):
    return [None if c is None else c.text for c in log]


async def hold(fake: FakeBackend, coro):
    """Start an edit and keep it inside the editor until the gate opens."""
    gate = fake.edit_gates["d"] = asyncio.Event()
    started = fake.edits_started
    task = asyncio.create_task(coro)
    await wait_until(lambda: fake.edits_started > started)
    return gate, task


# --- text and location -----------------------------------------------------------


def test_text_names_label_action_state_and_location():
    loc = Location(3, "p4", "h", "Setup", "Run the installer…")
    assert CursorState("Hobbes", "edit", "running", loc).text == "Hobbes is editing: Setup › Run the installer…"
    assert CursorState("Hobbes", "edit", "queued", loc).text == "Hobbes is waiting to edit: Setup › Run the installer…"
    assert CursorState("Hobbes", "comment", "running").text == "Hobbes is commenting…"
    assert CursorState("Hobbes", "edit", "running", Location(0, None, "h", "Guide", None)).text == (
        "Hobbes is editing: Guide"
    )
    wire = CursorState("Hobbes", "edit", "running", loc).to_wire()
    assert wire == {"text": "Hobbes is editing: Setup › Run the installer…", "label": "Hobbes", "action": "edit",
                    "state": "running", "paragraph": 3, "id": "p4", "hash": "h", "heading": "Setup",
                    "preview": "Run the installer…"}


def test_shorten_cuts_at_a_word():
    assert shorten("Short.") == "Short."
    assert shorten("  many   spaces\tand\nbreaks ") == "many spaces and breaks"
    assert shorten("Run the installer and follow every prompt it shows.") == "Run the installer and follow every…"
    assert shorten("x" * 50) == "x" * 40 + "…"


def test_location_of_uses_the_nearest_heading_above():
    paras = [Para.make(i, t, s) for i, (t, s) in enumerate(
        [("Guide", "Heading 1"), ("Intro.", "Normal"), ("Setup", "Heading 2"), ("Run.", "Normal")])]
    assert location_of(paras, 3) == Location(3, None, h("Run."), "Setup", "Run.")
    assert location_of(paras, 1).heading == "Guide"
    assert location_of(paras, 2) == Location(2, None, h("Setup"), "Setup", None)  # the heading itself
    assert location_of(paras[1:2], 0).heading is None  # no heading above
    assert location_of(paras, 9) is None


# --- queued, running, cleared ------------------------------------------------------


async def test_running_edit_shows_heading_and_preview_then_clears(fake, tools):
    gate, task = await hold(fake, tools.call("replace_text", {"old": "installer", "new": "setup"}, HOBBES))
    await wait_until(lambda: fake.cursor("d") is not None and fake.cursor("d").location is not None)
    cur = fake.cursor("d")
    assert cur.text == "Hobbes is editing: Setup › Run the installer and follow every…"
    assert (cur.state, cur.location.paragraph, cur.location.id) == ("running", 3, "p4")
    gate.set()
    await task
    await wait_until(lambda: fake.cursor("d") is None)
    assert fake.docs["d"].snapshot()[3].text.startswith("Run the setup")


async def test_queued_edit_waits_behind_the_running_one(fake, tools, board):
    gate, first = await hold(fake, tools.call("replace_text", {"old": "Restart", "new": "Reboot"}, HOBBES))
    second = asyncio.create_task(tools.call("replace_text", {"old": "Welcome", "new": "Hello"}, CALVIN))
    await asyncio.sleep(0.05)
    # The editor shows one line per document: the running edit, not the queued one.
    assert fake.cursor("d").label == "Hobbes" and fake.cursor("d").state == "running"
    second_gate = asyncio.Event()
    gate.set()
    fake.edit_gates["d"] = second_gate  # hold Calvin's edit when its turn comes
    await first
    await wait_until(lambda: fake.cursor("d").label == "Calvin" and fake.cursor("d").state == "running")
    assert fake.cursor("d").text == "Calvin is editing: Guide › Welcome to the guide."
    second_gate.set()
    await second
    await wait_until(lambda: fake.cursor("d") is None)
    assert board.shown("d") is None


async def test_queued_alone_shows_waiting_until_its_turn(fake, board):
    tools = ToolSet(DocumentRegistry([fake]), cursors=board)
    doc = await tools._resolve({})
    gate = fake.edit_gates["d"] = asyncio.Event()
    async with tools.edits.turn(doc.id):  # someone else's edit holds the queue
        task = asyncio.create_task(tools.call("delete_paragraphs", {"paragraph": 4, "expect_hash": h("Restart.")},
                                              CALVIN))
        await wait_until(lambda: fake.cursor("d") is not None and fake.cursor("d").location is not None)
        assert fake.cursor("d").text == "Calvin is waiting to edit: Setup › Restart."
    await wait_until(lambda: fake.cursor("d").state == "running")
    assert fake.cursor("d").text == "Calvin is editing: Setup › Restart."
    gate.set()
    await task
    await wait_until(lambda: fake.cursor("d") is None)
    await board.close()


async def test_clears_after_idle_even_while_the_edit_runs(fake):
    board = CursorBoard(idle=0.15)
    tools = ToolSet(DocumentRegistry([fake]), cursors=board)
    gate, task = await hold(fake, tools.call("replace_text", {"old": "Restart", "new": "Reboot"}, HOBBES))
    await wait_until(lambda: fake.cursor("d") is not None and fake.cursor("d").location is not None)
    await wait_until(lambda: fake.cursor("d") is None, timeout=2)
    shown = len(fake.cursor_log["d"])
    await asyncio.sleep(0.3)
    assert len(fake.cursor_log["d"]) == shown, "an expired cursor is not shown again"
    gate.set()
    await task
    await asyncio.sleep(0.05)
    assert fake.cursor("d") is None and len(fake.cursor_log["d"]) == shown
    await board.close()


async def test_default_idle_is_five_seconds(board):
    assert board.idle == 5.0


# --- locations of every edit tool ----------------------------------------------------


@pytest.mark.parametrize(
    "tool, args, paragraph, action",
    [
        ("replace_text", {"old": "guide.", "new": "manual."}, 1, "edit"),
        ("replace_selection", {"new": "Go"}, 4, "edit"),
        ("insert_paragraphs", {"content": "New.", "heading": "Setup"}, 2, "edit"),
        ("insert_paragraphs", {"content": "New.", "text": "Restart"}, 4, "edit"),
        ("delete_paragraphs", {"paragraph": 1, "expect_hash": h("Welcome to the guide.")}, 1, "edit"),
        ("set_style", {"start": 3, "end": 4, "expect_hashes": [h(DOC[3]), h("Restart.")], "style": "Quote"}, 3, "edit"),
        ("add_comment", {"text": "Why?", "anchor": "installer"}, 3, "comment"),
        ("add_comment", {"text": "Why?", "paragraph": 1, "expect_hash": h("Welcome to the guide.")}, 1, "comment"),
        ("add_comment", {"text": "Agreed.", "reply_to": "C"}, 3, "comment"),
        ("resolve_comment", {"comment_id": "C"}, 3, "comment"),
    ],
)
async def test_every_edit_tool_publishes_its_location(fake, tools, tool, args, paragraph, action):
    fake.user_select("d", 4, 0, 7)
    c = fake.user_comment("d", 3, "Check this.", anchor="installer")
    args = {k: (c.id if v == "C" else v) for k, v in args.items()}
    gate, task = await hold(fake, tools.call(tool, args, HOBBES))
    await wait_until(lambda: fake.cursor("d") is not None and fake.cursor("d").location is not None)
    cur = fake.cursor("d")
    assert (cur.action, cur.state, cur.location.paragraph) == (action, "running", paragraph)
    gate.set()
    await task
    await wait_until(lambda: fake.cursor("d") is None)


async def test_unfound_target_shows_no_location_and_the_edit_decides(fake, tools):
    with pytest.raises(OfficeError) as e:
        await tools.call("replace_text", {"old": "nowhere", "new": "x"}, HOBBES)
    assert e.value.code is ErrorCode.CONFLICT_NOT_FOUND
    await asyncio.sleep(0.05)
    assert fake.cursor("d") is None
    assert all(c is None or c.location is None for c in fake.cursor_log.get("d", []))


async def test_reads_show_no_cursor(fake, tools):
    for tool, args in [("read", {}), ("get_outline", {}), ("find", {"query": "guide"}), ("list_comments", {}),
                       ("get_selection", {}), ("get_track_changes", {})]:
        await tools.call(tool, args, HOBBES)
    assert fake.cursor_log == {}


# --- the cursor never disturbs the edit or the document -------------------------------


async def test_publishing_failure_does_not_fail_the_edit(fake, tools, monkeypatch):
    async def broken(doc, cursor):
        raise OfficeError(ErrorCode.EDITOR_BUSY, "status bar busy")

    monkeypatch.setattr(fake, "show_cursor", broken)
    r = await tools.call("replace_text", {"old": "Restart", "new": "Reboot"}, HOBBES)
    assert r["paragraphs"][0]["text"] == "Reboot."


async def test_slow_publishing_does_not_delay_the_edit(fake, tools, monkeypatch):
    release = asyncio.Event()

    async def slow(doc, cursor):
        await release.wait()

    monkeypatch.setattr(fake, "show_cursor", slow)
    r = await asyncio.wait_for(tools.call("replace_text", {"old": "Restart", "new": "Reboot"}, HOBBES), 1)
    assert r["paragraphs"][0]["text"] == "Reboot."
    release.set()


async def test_cursor_changes_nothing_in_the_document(fake, tools):
    d = fake.docs["d"]
    fake.user_select("d", 1, 0, 7)
    before = (d.snapshot(), list(d.revisions), list(d.comments), d.selection, d.track_changes)
    doc = await tools._resolve({})
    await fake.show_cursor(doc.key, CursorState("Hobbes", "edit", "running", location_of(d.snapshot(), 3)))
    await fake.show_cursor(doc.key, None)
    assert (d.snapshot(), list(d.revisions), list(d.comments), d.selection, d.track_changes) == before


async def test_backend_without_cursor_status_is_never_called(board):
    fake = FakeBackend(capabilities=FAKE_CAPABILITIES - {Capability.CURSOR_STATUS})
    fake.add_document("d", "Doc", list(DOC), track_changes=True)
    tools = ToolSet(DocumentRegistry([fake]), cursors=board)
    await tools.call("replace_text", {"old": "Restart", "new": "Reboot"}, HOBBES)
    assert fake.cursor_log == {}


async def test_toolset_without_board_shows_nothing(fake):
    await ToolSet(DocumentRegistry([fake])).call("replace_text", {"old": "Restart", "new": "Reboot"}, HOBBES)
    assert fake.cursor_log == {}


async def test_daemon_publishes_the_cursor(paths, fake):
    d = Daemon(paths, [fake], idle_timeout=0)
    assert d.tools.cursors is d.cursors
    gate, task = await hold(fake, d.tools.call("replace_text", {"old": "Restart", "new": "Reboot"}, HOBBES))
    await wait_until(lambda: fake.cursor("d") is not None and fake.cursor("d").location is not None)
    assert fake.cursor("d").text == "Hobbes is editing: Setup › Restart."
    gate.set()
    await task
    await wait_until(lambda: fake.cursor("d") is None)
    await d.close()
