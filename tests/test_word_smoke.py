"""Failure-path tests for the Word smoke runner, without desktop automation."""

import json
import plistlib
from subprocess import CompletedProcess
from types import SimpleNamespace
from unittest.mock import AsyncMock, Mock
from uuid import UUID

import pytest
from mcp_types import CallToolResult, TextContent

from .manual import word_smoke as smoke

FIXTURE = "Document1"
RUN_ID = UUID(int=1)
TOKEN = f"word-smoke-{RUN_ID.hex}"
ORIGINAL = f"{TOKEN} before"
BUILDS = "macOS 27.2 (26B1), Word 16.115 (16.115.1)"


def reply(value, *, error=False):
    return CallToolResult(content=[TextContent(type="text", text=json.dumps(value))], is_error=error)


def documents(*ids):
    return reply([{"id": doc_id, "editor": "word"} for doc_id in ids])


def read(doc_id="w1", text=ORIGINAL):
    return reply({"document": doc_id, "paragraphs": [{"text": text}]})


@pytest.fixture
def harness(monkeypatch, tmp_path):
    word_plist = tmp_path / "Info.plist"
    word_plist.write_bytes(plistlib.dumps({
        "CFBundleShortVersionString": "16.115", "CFBundleVersion": "16.115.1",
    }))
    client = AsyncMock(spec=smoke.Client)
    client.__aenter__.return_value = client
    tracking = Mock()
    run = Mock(return_value=CompletedProcess([], 0, stdout="true", stderr=""))
    cleanup = Mock()

    def osa(script):
        if "make new document" in script:
            return FIXTURE
        if script.startswith('if exists document '):
            cleanup(script)
            return ""
        if script.startswith('exists document '):
            return "false"
        return {
            "activate": "",
            f'type text selection text "{ORIGINAL}"': "",
            "get saved of active document": "false",
            "get path of active document": "",
            "get track revisions of active document": "true",
        }[script]

    word = Mock(side_effect=osa)
    monkeypatch.setattr(smoke, "WORD_PLIST", word_plist)
    monkeypatch.setattr(smoke.sys, "platform", "darwin")
    monkeypatch.setattr(smoke, "uuid", SimpleNamespace(uuid4=lambda: RUN_ID))
    monkeypatch.setattr(smoke, "shutil", SimpleNamespace(which=lambda _: "/installed/cb-live-office"))
    monkeypatch.setattr(smoke, "Client", Mock(return_value=client))
    monkeypatch.setattr(smoke, "osa", word)
    monkeypatch.setattr(smoke, "paras", lambda: [ORIGINAL])
    monkeypatch.setattr(smoke, "comments", lambda: [])
    monkeypatch.setattr(smoke, "revisions", lambda: 0)
    monkeypatch.setattr(smoke, "set_tracking", tracking)
    monkeypatch.setattr(smoke, "subprocess", SimpleNamespace(
        run=run, check_output=Mock(side_effect=["27.2\n", "26B1\n"]),
    ))
    return SimpleNamespace(client=client, word=word, run=run, tracking=tracking, cleanup=cleanup)


async def test_dialog_aborts_before_creating_fixture(harness, capsys):
    harness.client.call_tool.return_value = documents()
    harness.run.return_value = CompletedProcess([], 1, stdout="", stderr="Unexpected Word dialog or sheet")

    assert await smoke.main() == 1

    assert f"FAIL create and read unsaved fixture ({BUILDS})" in (error := capsys.readouterr().err)
    assert "Unexpected Word dialog or sheet" in error
    harness.word.assert_called_once_with("activate")
    harness.run.assert_called_once()
    harness.tracking.assert_not_called()
    harness.cleanup.assert_not_called()


async def test_ambiguous_pane_aborts_without_reading_or_editing(harness, capsys):
    calls = harness.client.call_tool
    calls.side_effect = [documents("already-open"), documents("already-open", "w1", "w2")]

    assert await smoke.main() == 1

    assert "more than one new Word pane appeared" in capsys.readouterr().err
    assert [call.args[0] for call in calls.await_args_list] == ["list_documents", "list_documents"]
    harness.tracking.assert_called_once_with(False)
    harness.cleanup.assert_called_once()


@pytest.mark.parametrize(("second_read", "message"), [
    (read(doc_id="w2"), "read returned a different document ID"),
    (read(text="not the fixture"), "MCP target no longer matches the fixture"),
])
async def test_changed_mcp_target_aborts_before_enabling_tracking(harness, capsys, second_read, message):
    calls = harness.client.call_tool
    calls.side_effect = [documents(), documents("w1"), read(), second_read]

    assert await smoke.main() == 1

    assert f"FAIL tracked replacement and marker ({BUILDS})" in (error := capsys.readouterr().err)
    assert message in error
    assert [call.args[0] for call in calls.await_args_list] == ["list_documents", "list_documents", "read", "read"]
    harness.tracking.assert_called_once_with(False)
    harness.cleanup.assert_called_once()


async def test_switched_active_word_document_aborts_before_enabling_tracking(harness, capsys):
    calls = harness.client.call_tool
    calls.side_effect = [documents(), documents("w1"), read(), read()]

    def run(*args, **kwargs):
        if calls.await_count == 4:
            return CompletedProcess([], 1, stdout="", stderr="Word's active document is not the fixture")
        return CompletedProcess([], 0, stdout="true", stderr="")

    harness.run.side_effect = run

    assert await smoke.main() == 1

    assert "Word's active document is not the fixture" in capsys.readouterr().err
    assert [call.args[0] for call in calls.await_args_list] == ["list_documents", "list_documents", "read", "read"]
    harness.tracking.assert_called_once_with(False)
    harness.cleanup.assert_called_once()


@pytest.mark.parametrize(("docs", "closed_id", "state"), [
    (reply({"code": "NO_EDITOR_CONNECTED"}, error=True), None, "connect"),
    (documents("w1"), "w1", "disconnect"),
])
async def test_pane_transition_times_out(harness, monkeypatch, docs, closed_id, state):
    harness.client.call_tool.return_value = docs
    monkeypatch.setattr(smoke, "PANE_TIMEOUT", 0)

    with pytest.raises(RuntimeError, match=f"Word pane did not {state} within 0s"):
        await smoke.wait_for_pane(harness.client, FIXTURE, set(), closed_id=closed_id)


async def test_cleanup_refusal_is_reported_without_hiding_original_failure(harness, monkeypatch, capsys):
    harness.client.call_tool.return_value = documents()
    harness.cleanup.side_effect = RuntimeError("Cannot identify fixture for cleanup; leaving it open")
    monkeypatch.setattr(smoke, "PANE_TIMEOUT", 0)

    assert await smoke.main() == 1

    captured = capsys.readouterr()
    assert f"FAIL create and read unsaved fixture ({BUILDS}): RuntimeError: Word pane did not connect" in captured.err
    assert f"FAIL discard fixture ({BUILDS})" in captured.err
    assert "Cannot identify fixture for cleanup; leaving it open" in captured.err
    assert "PASS discard fixture" not in captured.out
    harness.cleanup.assert_called_once()
    assert harness.word.call_args.args[0] == harness.cleanup.call_args.args[0]
