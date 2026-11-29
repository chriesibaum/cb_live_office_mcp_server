import asyncio
import itertools
import json
import shutil
import tempfile
from pathlib import Path

import pytest

from cb_live_office_mcp_server.daemon import Daemon
from cb_live_office_mcp_server.fake import FakeBackend
from cb_live_office_mcp_server.ipc import RuntimePaths
from cb_live_office_mcp_server.model import Editor


@pytest.fixture(autouse=True)
def _no_real_word_bridge(monkeypatch, tmp_path):
    """Daemons started by tests (also as subprocesses) must not bind the real
    Word port, connect to a real LibreOffice or write certificates into the
    user's config directory."""
    monkeypatch.setenv("CB_LIVE_OFFICE_WORD", "0")
    monkeypatch.setenv("CB_LIVE_OFFICE_WRITER", "0")
    monkeypatch.setenv("CB_LIVE_OFFICE_CONFIG_DIR", str(tmp_path / "config"))


@pytest.fixture
def paths():
    # Short path: AF_UNIX socket paths are limited to ~104 bytes on macOS.
    d = Path(tempfile.mkdtemp(prefix="cblo-", dir="/tmp"))
    yield RuntimePaths(d)
    shutil.rmtree(d, ignore_errors=True)


@pytest.fixture
def fake():
    # Plays Writer, so the registry names its document lo1; the key is the editor's own.
    b = FakeBackend(Editor.WRITER)
    b.add_document("native-a", "Untitled 1", [("Intro", "Heading 1"), "Body text."], track_changes=True)
    return b


@pytest.fixture
async def daemon(paths, fake):
    d = Daemon(paths, [fake])
    await d.start()
    yield d
    await d.close()


class RawClient:
    """Speaks the daemon's line protocol directly, like a minimal shim."""

    def __init__(self, reader, writer):
        self.reader, self.writer = reader, writer
        self._ids = itertools.count(1)

    @classmethod
    async def open(cls, paths: RuntimePaths) -> "RawClient":
        return cls(*await asyncio.open_unix_connection(str(paths.socket)))

    async def call(self, method, params=None) -> dict:
        rid = next(self._ids)
        self.writer.write(json.dumps({"id": rid, "method": method, "params": params or {}}).encode() + b"\n")
        await self.writer.drain()
        reply = json.loads(await asyncio.wait_for(self.reader.readline(), 5))
        assert reply["id"] == rid
        return reply

    async def close(self):
        self.writer.close()
        await self.writer.wait_closed()


async def wait_until(predicate, timeout=5.0):
    loop = asyncio.get_running_loop()
    deadline = loop.time() + timeout
    while not predicate():
        if loop.time() > deadline:
            raise AssertionError("condition not met in time")
        await asyncio.sleep(0.02)
