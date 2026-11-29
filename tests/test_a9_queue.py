"""A9 acceptance: writes are serialized per document; checks run when an edit executes.

The fake's `edit_gates` hold an edit between its checks and its write, the
way a Word transaction spans a read sync and a final write sync. That is the
window in which a second agent's edit could otherwise interleave.
"""

import asyncio
import contextlib
import uuid

import pytest

from cb_live_office_mcp_server.daemon import Daemon
from cb_live_office_mcp_server.edit_queue import EditQueue
from cb_live_office_mcp_server.errors import ErrorCode, InvalidRequest, OfficeError
from cb_live_office_mcp_server.fake import FakeBackend, FakeDocument
from cb_live_office_mcp_server.model import Editor
from cb_live_office_mcp_server.registry import DocumentRegistry
from cb_live_office_mcp_server.tools import ToolSet

from .conftest import RawClient, wait_until


@pytest.fixture
def writer():
    b = FakeBackend(Editor.WRITER)
    b.add_document("ka", "Report", ["The cat sat on the mat.", "Second paragraph."], track_changes=True)
    b.add_document("kb", "Notes", ["Other cat here."], track_changes=True)
    return b  # Report = lo1, Notes = lo2


@pytest.fixture
def tools(writer):
    return ToolSet(DocumentRegistry([writer]))


def texts(backend, key):
    return [p.text for p in backend.docs[key].paras]


def hold(backend, key) -> asyncio.Event:
    gate = backend.edit_gates[key] = asyncio.Event()
    return gate


def replace(tools, document, old, new, **extra):
    return asyncio.create_task(
        tools.call("replace_text", {"document": document, "old": old, "new": new, **extra})
    )


async def outcome(task):
    try:
        return await task
    except OfficeError as exc:
        return exc.code


# --- serialization -------------------------------------------------------------


async def test_same_old_text_cannot_overwrite(tools, writer):
    gate = hold(writer, "ka")
    a = replace(tools, "lo1", "cat", "tiger")
    await wait_until(lambda: writer.edits_started == 1)  # a passed its checks, has not written
    b = replace(tools, "lo1", "cat", "lion")
    await wait_until(lambda: tools.edits.pending("lo1") == 2)
    await asyncio.sleep(0.05)
    assert writer.edits_started == 1  # b waits; it has not even checked yet
    gate.set()
    assert (await outcome(a))["old_text"] == "cat"
    assert await outcome(b) is ErrorCode.CONFLICT_NOT_FOUND
    assert texts(writer, "ka")[0] == "The tiger sat on the mat."
    assert tools.edits.pending("lo1") == 0


async def test_without_the_queue_the_second_edit_overwrites(writer):
    """Control: the test above fails if edits are not serialized."""

    class NoQueue(EditQueue):
        def turn(self, document):
            return contextlib.nullcontext()

    tools = ToolSet(DocumentRegistry([writer]), NoQueue())
    gate = hold(writer, "ka")
    a = replace(tools, "lo1", "cat", "tiger")
    b = replace(tools, "lo1", "cat", "lion")
    await wait_until(lambda: writer.edits_started == 2)  # both checked against the old text
    gate.set()
    await asyncio.gather(a, b)
    text = texts(writer, "ka")[0]
    assert "tiger" not in text and "lion" in text  # a's edit was overwritten (here even garbled)


async def test_two_daemon_sessions_cannot_overwrite(paths, writer):
    d = Daemon(paths, [writer])
    await d.start()
    clients = []
    try:
        for _ in range(2):
            c = await RawClient.open(paths)
            await c.call("hello", {"session": str(uuid.uuid4()), "name": "Agent"})
            clients.append(c)
        gate = hold(writer, "ka")

        def call(c, new):
            args = {"document": "lo1", "old": "cat", "new": new}
            return asyncio.create_task(c.call("call_tool", {"name": "replace_text", "arguments": args}))

        a = call(clients[0], "tiger")
        await wait_until(lambda: writer.edits_started == 1)
        b = call(clients[1], "lion")
        await wait_until(lambda: d.tools.edits.pending("lo1") == 2)
        gate.set()
        ra, rb = await a, await b
        assert ra["result"]["document"] == "lo1" and ra["result"]["old_text"] == "cat"
        assert rb["error"]["code"] == "CONFLICT_NOT_FOUND"
        assert texts(writer, "ka")[0] == "The tiger sat on the mat."
        results = sorted(s.last_action.result for s in d.sessions.values())
        assert results == ["CONFLICT_NOT_FOUND", "ok"]
    finally:
        for c in clients:
            await c.close()
        await d.close()


async def test_queued_edits_run_in_arrival_order(tools, writer):
    gate = hold(writer, "ka")
    first = replace(tools, "lo1", "cat", "cat1")
    await wait_until(lambda: writer.edits_started == 1)
    rest = []
    for n in (2, 3, 4):
        rest.append(replace(tools, "lo1", f"cat{n - 1}", f"cat{n}"))
        await wait_until(lambda n=n: tools.edits.pending("lo1") == n)
    gate.set()
    await asyncio.gather(first, *rest)  # each succeeds only after the previous one
    assert texts(writer, "ka")[0] == "The cat4 sat on the mat."


async def test_independent_document_is_not_blocked(tools, writer):
    hold(writer, "ka")
    a = replace(tools, "lo1", "cat", "tiger")
    await wait_until(lambda: writer.edits_started == 1)
    other = await asyncio.wait_for(tools.call("replace_text", {"document": "lo2", "old": "cat", "new": "dog"}), 1)
    assert other["document"] == "lo2" and texts(writer, "kb") == ["Other dog here."]
    assert not a.done()
    a.cancel()


async def test_independent_document_in_another_editor_is_not_blocked(writer):
    word = FakeBackend(Editor.WORD)
    word.add_document("wk", "Draft", ["A cat."], track_changes=True)
    tools = ToolSet(DocumentRegistry([word, writer]))
    hold(writer, "ka")
    a = replace(tools, "lo1", "cat", "tiger")
    await wait_until(lambda: writer.edits_started == 1)
    await asyncio.wait_for(tools.call("replace_text", {"document": "w1", "old": "cat", "new": "dog"}), 1)
    assert texts(word, "wk") == ["A dog."]
    a.cancel()


async def test_reads_are_not_serialized(tools, writer):
    hold(writer, "ka")
    a = replace(tools, "lo1", "cat", "tiger")
    await wait_until(lambda: writer.edits_started == 1)
    b = replace(tools, "lo1", "mat", "rug")
    await wait_until(lambda: tools.edits.pending("lo1") == 2)
    read = await asyncio.wait_for(tools.call("read", {"document": "lo1", "format": "json"}), 1)
    assert read["paragraphs"][0].text == "The cat sat on the mat."  # nothing written yet
    tracking = await asyncio.wait_for(tools.call("get_track_changes", {"document": "lo1"}), 1)
    assert tracking["track_changes"] is True
    assert (await asyncio.wait_for(tools.call("list_documents", {}), 1))
    assert tools.edits.pending("lo1") == 2
    a.cancel()
    b.cancel()


async def test_failed_edit_releases_the_queue(tools, writer):
    gate = hold(writer, "ka")
    a = replace(tools, "lo1", "cat", "tiger")
    await wait_until(lambda: writer.edits_started == 1)
    bad = replace(tools, "lo1", "absent", "x")
    after = replace(tools, "lo1", "mat", "rug")
    await wait_until(lambda: tools.edits.pending("lo1") == 3)
    gate.set()
    await a
    assert await outcome(bad) is ErrorCode.CONFLICT_NOT_FOUND
    await after
    assert texts(writer, "ka")[0] == "The tiger sat on the rug."
    assert tools.edits.pending("lo1") == 0


async def test_cancelled_waiter_leaves_the_queue(tools, writer):
    gate = hold(writer, "ka")
    a = replace(tools, "lo1", "cat", "tiger")
    await wait_until(lambda: writer.edits_started == 1)
    gone = replace(tools, "lo1", "mat", "rug")  # its shim disconnects while queued
    await wait_until(lambda: tools.edits.pending("lo1") == 2)
    gone.cancel()
    await wait_until(lambda: tools.edits.pending("lo1") == 1)
    gate.set()
    await a
    assert texts(writer, "ka")[0] == "The tiger sat on the mat."  # the cancelled edit never ran
    assert tools.edits.pending("lo1") == 0
    await asyncio.wait_for(tools.call("replace_text", {"document": "lo1", "old": "mat", "new": "rug"}), 1)


# --- checks run when the edit executes -----------------------------------------


async def test_target_is_resolved_when_the_edit_runs(tools, writer):
    gate = hold(writer, "ka")
    a = replace(tools, "lo1", "cat", "tiger")
    await wait_until(lambda: writer.edits_started == 1)
    b = replace(tools, "lo1", "dog", "wolf")  # "dog" is not in the document yet
    await wait_until(lambda: tools.edits.pending("lo1") == 2)
    writer.user_set_text("ka", 1, "A dog barks.")  # the user types it while b waits
    gate.set()
    await a
    assert (await b)["old_text"] == "dog"
    assert texts(writer, "ka") == ["The tiger sat on the mat.", "A wolf barks."]


async def test_tracking_switched_off_while_queued(tools, writer):
    gate = hold(writer, "ka")
    a = replace(tools, "lo1", "cat", "tiger")
    await wait_until(lambda: writer.edits_started == 1)
    b = replace(tools, "lo1", "mat", "rug")  # tracking is on when b arrives
    await wait_until(lambda: tools.edits.pending("lo1") == 2)
    writer.user_set_tracking("ka", False)
    gate.set()
    await a
    assert await outcome(b) is ErrorCode.TRACKING_OFF
    assert texts(writer, "ka")[0] == "The tiger sat on the mat."
    assert writer.docs["ka"].track_changes is False


async def test_tracking_switched_on_while_queued(tools, writer):
    writer.user_set_tracking("ka", False)
    gate = hold(writer, "ka")
    a = replace(tools, "lo1", "cat", "tiger", track=False)
    await wait_until(lambda: writer.edits_started == 1)
    b = replace(tools, "lo1", "mat", "rug")  # would fail with TRACKING_OFF if checked now
    await wait_until(lambda: tools.edits.pending("lo1") == 2)
    writer.user_set_tracking("ka", True)
    gate.set()
    await a  # a passed its checks before the switch
    assert (await b)["tracked"] is True


# --- the tracking switch -------------------------------------------------------


@pytest.fixture
def switch_writes(monkeypatch):
    """Records every write of a document's tracking switch made after setup."""
    writes = []
    original = FakeDocument.__setattr__

    def spy(self, name, value):
        if name == "track_changes" and "track_changes" in self.__dict__:
            writes.append(value)
        original(self, name, value)

    monkeypatch.setattr(FakeDocument, "__setattr__", spy)
    return writes


async def test_default_track_fails_when_tracking_is_off(tools, writer, switch_writes):
    writer.user_set_tracking("ka", False)
    switch_writes.clear()
    before = (texts(writer, "ka"), list(writer.docs["ka"].revisions))
    with pytest.raises(OfficeError) as e:
        await tools.call("replace_text", {"document": "lo1", "old": "cat", "new": "tiger"})
    assert e.value.code is ErrorCode.TRACKING_OFF
    assert "track=false" in e.value.hint
    assert (texts(writer, "ka"), writer.docs["ka"].revisions) == before
    assert writer.edits_started == 0 and switch_writes == []


async def test_track_false_on_untracked_document(tools, writer, switch_writes):
    writer.user_set_tracking("ka", False)
    switch_writes.clear()
    r = await tools.call("replace_text", {"document": "lo1", "old": "cat", "new": "tiger", "track": False})
    assert r["tracked"] is False and writer.docs["ka"].revisions == []
    assert writer.docs["ka"].track_changes is False and switch_writes == []


async def test_track_false_on_tracked_document_leaves_switch_on(tools, writer, switch_writes):
    r = await tools.call("replace_text", {"document": "lo1", "old": "cat", "new": "tiger", "track": False})
    assert r["tracked"] is True  # the editor records it; the agent does not switch tracking off
    assert writer.docs["ka"].track_changes is True and switch_writes == []


async def test_track_true_on_tracked_document(tools, writer, switch_writes):
    r = await tools.call("replace_text", {"document": "lo1", "old": "cat", "new": "tiger"})
    assert r["tracked"] is True and len(writer.docs["ka"].revisions) == 2
    assert switch_writes == []


# --- replace_text arguments ----------------------------------------------------


@pytest.mark.parametrize(
    "args",
    [
        {"new": "x"},
        {"old": "", "new": "x"},
        {"old": "cat"},
        {"old": "cat", "new": 3},
        {"old": "cat", "new": "x", "track": "yes"},
        {"old": "cat", "new": "x", "occurrence": 0},
        {"old": "cat", "new": "x", "within_paragraph": -1},
    ],
)
async def test_invalid_arguments_write_nothing(tools, writer, args):
    with pytest.raises(InvalidRequest):
        await tools.call("replace_text", {"document": "lo1", **args})
    assert writer.edits_started == 0 and tools.edits.pending("lo1") == 0


async def test_occurrence_scope_and_empty_new(tools, writer):
    r = await tools.call(
        "replace_text", {"document": "lo2", "old": "cat ", "new": "", "occurrence": 1, "within_paragraph": 0}
    )
    assert r["old_text"] == "cat " and r["paragraphs"][0]["text"] == "Other here."
    with pytest.raises(OfficeError) as e:
        await tools.call("replace_text", {"old": "e", "new": "E", "document": "lo1"})
    assert e.value.code is ErrorCode.AMBIGUOUS
