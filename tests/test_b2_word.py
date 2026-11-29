"""B2 through the Word bridge: the daemon sends the target, the pane checks it in Word.

The pane's own half (uniqueLocalId, visible-text hash, fallback) is tested in
addin/test/targets.test.mjs; here a fake pane over real TLS/WSS answers.
"""

from __future__ import annotations

from cb_live_office_mcp_server.errors import ErrorCode
from cb_live_office_mcp_server.model import ParagraphRangeTarget, ParagraphTarget, paragraph_hash

from .test_word import backend, cert_paths, client_ssl, connected, office_error, pane_factory  # noqa: F401

h = paragraph_hash


async def test_paragraph_target_goes_to_the_pane(pane_factory, backend):
    pane = await connected(pane_factory())
    pane.answers["check_target"] = {"status": "ok", "start": 3, "end": 3}  # found by id after a move
    t = ParagraphTarget(1, h("Target"), "ID-7")
    assert await backend.resolve_target("pane-1", t) == range(3, 4)
    assert pane.params[pane.calls.index("check_target")] == {"target": t.to_dict()}


async def test_pane_conflicts_become_conflict_changed(pane_factory, backend):
    pane = await connected(pane_factory())
    pane.answers["check_target"] = {"status": "changed", "current_hash": "abcd1234"}
    err = await office_error(backend.resolve_target("pane-1", ParagraphTarget(1, h("Target"))))
    assert err.code is ErrorCode.CONFLICT_CHANGED and err.details["current_hash"] == "abcd1234"
    pane.answers["check_target"] = {"status": "changed", "changed": [2]}
    rng = ParagraphRangeTarget(0, 2, {0: "a", 1: "b", 2: "c"})
    err = await office_error(backend.resolve_target("pane-1", rng))
    assert err.code is ErrorCode.CONFLICT_CHANGED and err.details == {"changed": [2]}
    assert pane.params[-1]["target"]["expect_hashes"] == {"0": "a", "1": "b", "2": "c"}
