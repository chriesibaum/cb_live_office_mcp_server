"""A10, editor-independent parts: settings, markers, and how editor answers become results.

The editor halves are tested in test_word.py / addin/test/replace.test.mjs
(Word pane) and test_writer.py / test_writer_live.py (Writer helper).
"""

import json
import shutil
import subprocess
import uuid
from pathlib import Path

import pytest

from cb_live_office_mcp_server.addressing import find_text
from cb_live_office_mcp_server.backend import replace_outcome, replace_params
from cb_live_office_mcp_server.cli import agent_settings, build_parser
from cb_live_office_mcp_server.daemon import Daemon
from cb_live_office_mcp_server.errors import ErrorCode, InvalidRequest, OfficeError
from cb_live_office_mcp_server.fake import FAKE_USER, FakeBackend
from cb_live_office_mcp_server.model import (
    DEFAULT_AGENT_LABEL,
    AgentSettings,
    EditMarker,
    Editor,
    Para,
    TextTarget,
    paragraph_hash,
)
from cb_live_office_mcp_server.registry import DocumentRegistry
from cb_live_office_mcp_server.tools import ToolSet

from .conftest import RawClient

ROOT = Path(__file__).parent.parent


@pytest.fixture
def writer():
    b = FakeBackend(Editor.WRITER)
    b.add_document("ka", "Report", ["The cat sat.", "A dog."], track_changes=True)
    return b


@pytest.fixture
def tools(writer):
    return ToolSet(DocumentRegistry([writer]))


# --- settings ----------------------------------------------------------------------


def test_defaults_are_calvin_and_hobbes_with_comment_marking():
    s = AgentSettings()
    assert (s.label, s.mark_edits) == ("Calvin & Hobbes", "comment")
    assert s.marker == EditMarker("Calvin & Hobbes")
    assert s.marker.comment == "[Calvin & Hobbes] edited"
    assert AgentSettings(mark_edits="none").marker is None


@pytest.mark.parametrize("label", ["", "  ", "a\nb", "tab\there", "x" * 65, 3])
def test_bad_labels_are_rejected(label):
    with pytest.raises(InvalidRequest):
        AgentSettings(label)


def test_bad_mark_edits_is_rejected():
    with pytest.raises(InvalidRequest):
        AgentSettings(mark_edits="highlight")


def test_label_is_trimmed():
    assert AgentSettings("  Hobbes ").label == "Hobbes"


def test_serve_options_win_over_environment(monkeypatch):
    monkeypatch.delenv("CB_LIVE_OFFICE_AGENT_LABEL", raising=False)
    monkeypatch.delenv("CB_LIVE_OFFICE_MARK_EDITS", raising=False)
    assert agent_settings(None, None) == AgentSettings()
    monkeypatch.setenv("CB_LIVE_OFFICE_AGENT_LABEL", "Env Label")
    monkeypatch.setenv("CB_LIVE_OFFICE_MARK_EDITS", "none")
    assert agent_settings(None, None) == AgentSettings("Env Label", "none")
    assert agent_settings("Opt", "comment") == AgentSettings("Opt", "comment")
    args = build_parser().parse_args(["serve", "--agent-label", "Hobbes", "--mark-edits", "none"])
    assert (args.agent_label, args.mark_edits) == ("Hobbes", "none")


def test_serve_with_a_bad_label_exits_with_an_error(capsys):
    from cb_live_office_mcp_server.cli import main

    assert main(["serve", "--agent-label", "a" * 100]) == 2
    assert "agent label" in capsys.readouterr().err


# --- the marker in the fake editor ----------------------------------------------------


async def test_default_marker_comment(tools, writer):
    r = await tools.call("replace_text", {"old": "cat", "new": "tiger"})
    [c] = writer.docs["ka"].comments
    assert (c.text, c.author, c.anchor_text) == ("[Calvin & Hobbes] edited", FAKE_USER, "tiger")
    assert r["marker_comment_id"] == c.id and r["tracked"] is True


async def test_custom_label_and_no_marking(tools, writer):
    await tools.call("replace_text", {"old": "cat", "new": "tiger"}, AgentSettings("Hobbes"))
    r = await tools.call("replace_text", {"old": "dog", "new": "fox"}, AgentSettings(mark_edits="none"))
    assert [c.text for c in writer.docs["ka"].comments] == ["[Hobbes] edited"]
    assert "marker_comment_id" not in r


async def test_marker_on_a_deletion_anchors_on_the_removed_text(tools, writer):
    await tools.call("replace_text", {"old": "cat ", "new": ""})
    assert [c.anchor_text for c in writer.docs["ka"].comments] == ["cat "]


async def test_failed_edit_adds_no_marker(tools, writer):
    with pytest.raises(OfficeError):
        await tools.call("replace_text", {"old": "bird", "new": "x"})
    assert writer.docs["ka"].comments == []


@pytest.mark.parametrize("new", ["a\nb", "a\rb", "a\vb", "a b"])
async def test_new_text_stays_in_its_paragraph(tools, writer, new):
    with pytest.raises(InvalidRequest, match="insert_paragraphs"):
        await tools.call("replace_text", {"old": "cat", "new": new})
    assert writer.edits_started == 0


# --- per-session settings through the daemon -------------------------------------------


async def test_each_session_marks_edits_with_its_own_settings(paths, writer):
    d = Daemon(paths, [writer])
    await d.start()
    clients = []
    try:
        for hello in (
            {"name": "A", "agent_label": "Hobbes"},
            {"name": "B", "mark_edits": "none"},
            {"name": "C"},
        ):
            c = await RawClient.open(paths)
            reply = await c.call("hello", {"session": str(uuid.uuid4()), **hello})
            assert reply["ok"], reply
            clients.append(c)
        a, b, c = clients
        assert (await a.call("call_tool", {"name": "replace_text", "arguments": {"old": "cat", "new": "tiger"}}))["ok"]
        assert (await b.call("call_tool", {"name": "replace_text", "arguments": {"old": "dog", "new": "fox"}}))["ok"]
        assert (await c.call("call_tool", {"name": "replace_text", "arguments": {"old": "sat", "new": "lay"}}))["ok"]
        assert [x.text for x in writer.docs["ka"].comments] == ["[Hobbes] edited", "[Calvin & Hobbes] edited"]
        sessions = {s["name"]: s for s in (await a.call("sessions"))["result"]}
        assert sessions["A"]["agent_label"] == "Hobbes" and sessions["B"]["mark_edits"] == "none"
        assert sessions["C"]["agent_label"] == DEFAULT_AGENT_LABEL
    finally:
        for c in clients:
            await c.close()
        await d.close()


async def test_hello_with_bad_settings_is_refused(paths, writer):
    d = Daemon(paths, [writer])
    await d.start()
    try:
        c = await RawClient.open(paths)
        reply = await c.call("hello", {"session": str(uuid.uuid4()), "agent_label": "x\ny"})
        assert not reply["ok"] and d.sessions == {}
        await c.close()
    finally:
        await d.close()


# --- editor answers -------------------------------------------------------------------

TARGET = TextTarget("cat")


def test_ok_answer_becomes_an_edit_result():
    r = replace_outcome("k", TARGET, True, {
        "status": "ok", "paragraph": 2, "old_text": "cat", "text": "The tiger.", "style": "Normal",
        "id": None, "tracked": True, "marker_id": "C1",
    })
    assert r.old_text == "cat" and r.tracked and r.marker_comment_id == "C1"
    assert r.paragraphs[0] == Para.make(2, "The tiger.", "Normal")
    assert r.paragraphs[0].hash == paragraph_hash("The tiger.")


@pytest.mark.parametrize(
    "answer, code",
    [
        ({"status": "tracking_off"}, ErrorCode.TRACKING_OFF),
        ({"status": "no_match", "matches": []}, ErrorCode.CONFLICT_NOT_FOUND),
        ({"status": "no_match", "matches": [[0, 0, 3], [1, 4, 7]]}, ErrorCode.AMBIGUOUS),
        ({"status": "unmappable", "reason": "spans a field"}, ErrorCode.UNSUPPORTED),
    ],
)
def test_refusals_give_the_same_errors_as_the_fake(answer, code):
    with pytest.raises(OfficeError) as e:
        replace_outcome("k", TARGET, True, answer)
    assert e.value.code is code
    if code is ErrorCode.AMBIGUOUS:
        assert e.value.details["paragraphs"] == [0, 1]


def test_occurrence_beyond_the_matches_is_not_found():
    with pytest.raises(OfficeError) as e:
        replace_outcome("k", TextTarget("cat", occurrence=3), True, {"status": "no_match", "matches": [[0, 0, 3]]})
    assert e.value.code is ErrorCode.CONFLICT_NOT_FOUND


@pytest.mark.parametrize(
    "answer",
    [
        None,
        {"status": "weird"},
        {"status": "no_match", "matches": [[0, 0, 3]]},  # names exactly one match: editor bug
        {"status": "tracking_off"},  # for track=False: editor bug
    ],
)
def test_inconsistent_answers_are_bugs_not_document_states(answer):
    with pytest.raises(ValueError):
        replace_outcome("k", TARGET, False, answer)


def test_request_carries_target_marker_and_label():
    assert replace_params(TextTarget("a", 2, 1), "b", False, EditMarker("X")) == {
        "text": "a", "occurrence": 2, "within_paragraph": 1, "new": "b", "track": False,
        "marker": "[X] edited", "label": "X",
    }
    assert replace_params(TARGET, "b", True, None)["marker"] is None


# --- the Word pane matches like the daemon -------------------------------------------

CASES = [
    (["aaa b", "b aa"], "aa", None),
    (["aaa b", "b aa"], "aa", 1),
    (["The cat sat.", "Cat? cat!"], "cat", None),
    (["a", "b"], "a\nb", None),
    (["x x x"], "x x", None),
]


@pytest.mark.skipif(shutil.which("node") is None, reason="node is not installed")
def test_pane_find_text_agrees_with_addressing():
    module = ROOT / "src/cb_live_office_mcp_server/word_addin/text.mjs"
    script = (
        f"import {{ findText }} from {json.dumps(module.as_uri())};"
        "const cases = JSON.parse(process.argv[1]);"
        "console.log(JSON.stringify(cases.map(([t, n, w]) => findText(t, n, w))));"
    )
    out = subprocess.run(
        ["node", "--input-type=module", "-e", script, json.dumps(CASES)],
        capture_output=True, text=True, check=True, timeout=30,
    ).stdout
    expected = [
        [[m.paragraph, m.start, m.end] for m in find_text([Para.make(i, t) for i, t in enumerate(texts)], n, w)]
        for texts, n, w in CASES
    ]
    assert json.loads(out) == expected
