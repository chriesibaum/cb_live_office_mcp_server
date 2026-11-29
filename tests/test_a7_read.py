"""A7 acceptance: the first live read, end to end through an MCP client.

A real MCP client launches a real `serve` shim, which auto-starts a real
daemon process with both editor backends on. In this test process:

* a `FakePane` (tests/test_word.py) connects to that daemon's Word bridge
  over real TLS + WSS with the daemon's per-start token, and
* the real Writer helper module (tests/test_writer.py, UNO stubbed) serves
  `lo-helper.sock` in the daemon's runtime dir.

So `read` and `get_track_changes` cross every hop an agent's call takes:
MCP stdio -> shim -> daemon socket -> registry -> backend -> editor bridge.
"Unsaved typing" is a change to the editor's live model with no document
event and no save; the read must still see it. Tracking is toggled only by
the "user" (the test) and must never be written by a read.
"""

from __future__ import annotations

import asyncio
import json
import os
import signal
import ssl
import sys

import mcp_types as types
import pytest
from mcp import StdioServerParameters

from cb_live_office_mcp_server import word
from cb_live_office_mcp_server.certs import CertPaths
from cb_live_office_mcp_server.model import paragraph_hash

from .conftest import wait_until
from .test_serve_e2e import Agent, daemon_pids
from .test_word import FakePane, free_port, get
from .test_writer import Doc, Paragraph, Portion, helper, helper_mod, office, para  # noqa: F401 (fixtures)


class TrackedDoc(Doc):
    """A Writer document that records every write to its tracking switch."""

    def __init__(self, *args, **kwargs):
        self.tracking_writes: list[bool] = []
        super().__init__(*args, **kwargs)
        self.tracking_writes.clear()  # the constructor's initial value is not a write

    @property
    def RecordChanges(self):  # noqa: N802 (UNO name)
        return self._record

    @RecordChanges.setter
    def RecordChanges(self, value):  # noqa: N802
        self._record = value
        self.tracking_writes.append(value)


def writer_doc() -> TrackedDoc:
    return TrackedDoc(7, "Notes.odt", [
        para("Notes", "Heading 1"),
        Paragraph([
            Portion("Text", "Ship the "),
            Portion("Redline", redline="Delete", start=True),
            Portion("Text", "old "),
            Portion("Redline", redline="Delete", start=False),
            Portion("Redline", redline="Insert", start=True),
            Portion("Text", "new "),
            Portion("Redline", redline="Insert", start=False),
            Portion("Text", "build."),
        ]),
        para("A quote.", "Quotations"),
        para("Closing line.", "Text body"),
    ], tracking=True)


def text_of(result) -> str:
    assert not result.is_error, result.content[0].text
    return result.content[0].text


def json_of(result) -> dict:
    return json.loads(text_of(result))


def lines(markdown: str) -> list[str]:
    return markdown.split("\n")[1:]  # drop the header


@pytest.fixture
async def stack(paths, tmp_path, office, helper):
    """serve + daemon (subprocesses), a connected Word pane and Writer helper."""
    port = free_port()
    config = tmp_path / "config"
    params = StdioServerParameters(
        command=sys.executable,
        args=["-m", "cb_live_office_mcp_server", "serve"],
        env={"CB_LIVE_OFFICE_RUNTIME_DIR": str(paths.dir), "CB_LIVE_OFFICE_CONFIG_DIR": str(config),
             "CB_LIVE_OFFICE_WORD": "1", word.ENV_WORD_PORT: str(port), "CB_LIVE_OFFICE_WRITER": "1",
             "CB_LIVE_OFFICE_IDLE_TIMEOUT": "0"},
    )
    office.docs = [writer_doc()]
    office.current = office.docs[0]
    helper.start()

    agent = Agent(params, types.Implementation(name="a7-agent", version="1"))
    pane = None
    try:
        client = await agent.started()
        # The daemon creates its certificates on first start; trust its CA like Word does.
        ca = CertPaths(config / "certs").ca_cert
        await wait_until(ca.exists, 15)
        client_ssl = ssl.create_default_context(cafile=str(ca))

        async def page():
            try:
                return await asyncio.to_thread(get, f"https://localhost:{port}/taskpane.html", client_ssl)
            except OSError:
                return None

        loop = asyncio.get_running_loop()
        deadline = loop.time() + 15
        while (reply := await page()) is None or reply[0] != 200:
            assert loop.time() < deadline, "Word bridge did not come up"
            await asyncio.sleep(0.1)
        token = json.loads(reply[2].decode().split("window.CBLO_CONFIG = ", 1)[1].split(";</script>", 1)[0])["token"]
        pane = FakePane(port, client_ssl, token=token, key="pane-a7", title="Report.docx", tracking=False,
                        paragraphs=(("Report", "Heading 1", "P1"), ("Intro text.", "Normal", "P2"),
                                    ("Details", "Heading 2", "P3"), ("Line one\vline two", "Normal", "P4")))
        assert (await pane.connect())["type"] == "welcome"
        yield client, pane, office.docs[0]
    finally:
        if pane is not None and pane.ws is not None:
            await pane.close()
        await agent.stop()
        for pid in daemon_pids(paths):
            os.kill(pid, signal.SIGTERM)
        await wait_until(lambda: not daemon_pids(paths), 10)


async def test_mcp_client_reads_both_editors(stack):
    client, pane, odt = stack

    docs = {d["id"]: d for d in json_of(await client.call_tool("list_documents", {}))}
    assert {i: (d["title"], d["editor"], d["track_changes"]) for i, d in docs.items()} == {
        "w1": ("Report.docx", "word", False),
        "lo1": ("Notes.odt", "writer", True),
    }

    # Full body, Markdown-ish: numbers, hashes, headings, styles.
    word_md = text_of(await client.call_tool("read", {"document": "w1"}))
    assert word_md.split("\n")[0] == "document w1: paragraphs 0..3 (the body has 4)"
    assert lines(word_md) == [
        f"0 {paragraph_hash('Report')} | # Report",
        f"1 {paragraph_hash('Intro text.')} | Intro text.",
        f"2 {paragraph_hash('Details')} | ## Details",
        f"3 {paragraph_hash('Line one' + chr(11) + 'line two')} | Line one\\vline two",
    ]
    writer_md = text_of(await client.call_tool("read", {"document": "lo1"}))
    assert lines(writer_md) == [
        f"0 {paragraph_hash('Notes')} | # Notes",
        # visible text: tracked deletion left out, tracked insertion kept (D35)
        f"1 {paragraph_hash('Ship the new build.')} | Ship the new build.",
        f"2 {paragraph_hash('A quote.')} (Quotations) | A quote.",
        f"3 {paragraph_hash('Closing line.')} | Closing line.",
    ]

    # A paragraph interval, in both formats; hashes agree between them.
    part = text_of(await client.call_tool("read", {"document": "lo1", "start": 1, "end": 3}))
    assert part.split("\n")[0] == "document lo1: paragraphs 1..2 (the body has 4)"
    assert lines(part) == lines(writer_md)[1:3]
    data = json_of(await client.call_tool("read", {"document": "w1", "start": 2, "format": "json"}))
    assert (data["document"], data["start"], data["end"], data["total"]) == ("w1", 2, 4, 4)
    assert [(p["index"], p["text"], p["style"], p["hash"], p["id"]) for p in data["paragraphs"]] == [
        (2, "Details", "Heading 2", paragraph_hash("Details"), "P3"),
        (3, "Line one\vline two", "Normal", paragraph_hash("Line one\vline two"), "P4"),
    ]
    past = text_of(await client.call_tool("read", {"document": "w1", "start": 9}))
    assert past == "document w1: no paragraphs in 9.. (the body has 4)"


async def test_reads_see_unsaved_typing(stack):
    client, pane, odt = stack
    before_w = lines(text_of(await client.call_tool("read", {"document": "w1", "start": 1, "end": 2})))
    before_lo = lines(text_of(await client.call_tool("read", {"document": "lo1", "start": 3, "end": 4})))

    # The user types: the live models change, no event is sent, nothing is saved.
    pane.paragraphs[1][0] = "Intro text, edited."
    pane.paragraphs.append(["New last line", "Normal", "P5"])
    odt.body[3] = para("Closing line!", "Text body")

    after_w = text_of(await client.call_tool("read", {"document": "w1", "start": 1}))
    assert after_w.split("\n")[0] == "document w1: paragraphs 1..4 (the body has 5)"
    assert lines(after_w)[0] == f"1 {paragraph_hash('Intro text, edited.')} | Intro text, edited."
    assert lines(after_w)[-1] == f"4 {paragraph_hash('New last line')} | New last line"
    after_lo = lines(text_of(await client.call_tool("read", {"document": "lo1", "start": 3, "end": 4})))
    assert after_lo == [f"3 {paragraph_hash('Closing line!')} | Closing line!"]
    assert after_w != before_w and after_lo != before_lo  # the hash moved with the text


async def test_track_changes_reports_the_user_switch_without_touching_it(stack):
    client, pane, odt = stack
    state = lambda doc: client.call_tool("get_track_changes", {"document": doc})  # noqa: E731

    assert json_of(await state("w1")) == {"document": "w1", "track_changes": False}
    assert json_of(await state("lo1")) == {"document": "lo1", "track_changes": True}

    # The user flips both switches; the next call reports the editor's real state.
    pane.tracking, odt._record = True, False
    assert json_of(await state("w1")) == {"document": "w1", "track_changes": True}
    assert json_of(await state("lo1")) == {"document": "lo1", "track_changes": False}
    # Omitted document: the most recently active one (the Writer helper's current
    # document was registered first, the Word pane's hello marked w1 active later).
    assert json_of(await client.call_tool("get_track_changes", {}))["document"] == "w1"

    await client.call_tool("read", {"document": "w1"})
    await client.call_tool("read", {"document": "lo1"})
    # Reads and state queries never wrote the switch.
    assert odt.tracking_writes == [] and odt.RecordChanges is False
    assert pane.tracking is True
    assert set(pane.calls) <= {"doc_info", "get_track_changes", "get_paragraphs"}


async def test_errors_reach_the_mcp_client(stack):
    client, pane, odt = stack
    bad = await client.call_tool("read", {"document": "w1", "start": 3, "end": 1})
    assert bad.is_error and json.loads(bad.content[0].text)["code"] == "INVALID_REQUEST"
    fmt = await client.call_tool("read", {"document": "w1", "format": "html"})
    assert fmt.is_error
    missing = await client.call_tool("read", {"document": "nope.docx"})
    assert missing.is_error and json.loads(missing.content[0].text)["code"] == "DOCUMENT_NOT_FOUND"
