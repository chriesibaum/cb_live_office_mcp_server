"""B8 through the Word bridge: replies and resolution between daemon and a fake pane.

The pane's half (thread lookup, Comment.reply, `resolved`, one write sync)
is tested in addin/test/replies.test.mjs; here a fake pane over real TLS/WSS
answers.
"""

from __future__ import annotations

import pytest

from cb_live_office_mcp_server.errors import ErrorCode, OfficeError
from cb_live_office_mcp_server.model import AgentSettings

from .test_word import backend, cert_paths, client_ssl, connected, pane_factory, tools  # noqa: F401

REPLY = {"status": "ok", "comment": {"id": "C1R2", "author": "Susan", "text": "[Hobbes] Agreed.", "anchor_text": "",
                                     "resolved": False, "paragraph": 1, "date": None, "replies": [],
                                     "parent_id": "C1"}}
RESOLVED = {"status": "ok", "comment": {"id": "C1", "author": "Susan", "text": "Why?", "anchor_text": "cat",
                                        "resolved": True, "paragraph": 1, "date": None, "replies": []}}


async def test_reply_sends_labelled_text_and_parent(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["add_comment"] = REPLY
    r = await tools.call("add_comment", {"text": "Agreed.", "reply_to": "C1"}, AgentSettings("Hobbes"))
    assert pane.params[pane.calls.index("add_comment")] == {"reply_to": "C1", "text": "[Hobbes] Agreed.", "label": "Hobbes"}
    assert (r["document"], r["id"], r["parent_id"], r["author"]) == ("w1", "C1R2", "C1", "Susan")


async def test_resolve_sends_id_and_state(pane_factory, tools):
    pane = await connected(pane_factory())
    pane.answers["resolve_comment"] = RESOLVED
    r = await tools.call("resolve_comment", {"comment_id": "C1"}, AgentSettings("Hobbes"))
    assert pane.params[pane.calls.index("resolve_comment")] == {"comment_id": "C1", "resolved": True, "label": "Hobbes"}
    assert r == {"document": "w1", "id": "C1", "resolved": True}
    await tools.call("resolve_comment", {"comment_id": "C1", "resolved": False})
    assert pane.params[-1]["resolved"] is False


@pytest.mark.parametrize(
    "method, args, answer, code",
    [
        ("add_comment", {"text": "x", "reply_to": "C9"}, {"status": "not_found", "id": "C9"}, ErrorCode.CONFLICT_NOT_FOUND),
        ("resolve_comment", {"comment_id": "C9"}, {"status": "not_found", "id": "C9"}, ErrorCode.CONFLICT_NOT_FOUND),
        ("resolve_comment", {"comment_id": "R1"}, {"status": "is_reply", "root": "C1"}, ErrorCode.UNSUPPORTED),
    ],
)
async def test_pane_refusals_become_structured_errors(pane_factory, tools, method, args, answer, code):
    pane = await connected(pane_factory())
    pane.answers[method] = answer
    with pytest.raises(OfficeError) as e:
        await tools.call(method, args)
    assert e.value.code is code
