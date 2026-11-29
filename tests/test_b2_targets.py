"""B2: paragraph and range guard (D36), pure rules and the fake editor.

Editor halves: `test_b2_writer.py` (helper, stubbed UNO), `test_b2_word.py`
(pane bridge), `addin/test/targets.test.mjs` (pane) and `test_writer_live.py`.
"""

from __future__ import annotations

import pytest

from cb_live_office_mcp_server.addressing import check_target
from cb_live_office_mcp_server.backend import target_outcome, target_params
from cb_live_office_mcp_server.errors import ErrorCode, OfficeError
from cb_live_office_mcp_server.fake import FakeBackend
from cb_live_office_mcp_server.model import Para, ParagraphRangeTarget, ParagraphTarget, TextTarget, paragraph_hash

h = paragraph_hash


def snapshot(fake: FakeBackend) -> list[Para]:
    return fake.docs["d"].snapshot()


@pytest.fixture
def fake() -> FakeBackend:
    f = FakeBackend()
    f.add_document("d", "Doc", ["Intro", "Target", "Other", "Last"], track_changes=True)
    return f


def target_of(fake: FakeBackend, index: int, with_id: bool = True) -> ParagraphTarget:
    p = snapshot(fake)[index]
    return ParagraphTarget(index, p.hash, p.id if with_id else None)


async def conflict(coro) -> OfficeError:
    with pytest.raises(OfficeError) as info:
        await coro
    assert info.value.code is ErrorCode.CONFLICT_CHANGED
    return info.value


async def test_moved_paragraph_is_found_by_id(fake):
    t = target_of(fake, 1)
    fake.user_move_paragraph("d", 1, 3)  # Target now last
    assert await fake.resolve_target("d", t) == range(3, 4)


async def test_enter_at_end_falls_back_to_index_not_the_new_paragraph(fake):
    t = target_of(fake, 1)
    fake.user_enter_at_end("d", 1)  # id moves to the new empty paragraph 2
    assert snapshot(fake)[2].id == t.id
    assert await fake.resolve_target("d", t) == range(1, 2)
    # An edit through the guard changes Target, not the new paragraph.
    await fake.replace_range("d", t, "Edited")
    assert fake.docs["d"].texts == ["Intro", "Edited", "", "Other", "Last"]


async def test_missing_id_uses_index_plus_hash(fake):
    t = ParagraphTarget(1, h("Target"), "no-such-id")
    assert await fake.resolve_target("d", t) == range(1, 2)
    fake.user_delete_paragraph("d", 0)  # id gone stale and index shifted: nothing matches
    err = await conflict(fake.resolve_target("d", ParagraphTarget(1, h("Target"), "no-such-id")))
    assert err.details == {"paragraph": 1, "expect_hash": h("Target"), "current_hash": h("Other")}


async def test_id_resolving_to_changed_text_is_a_conflict(fake):
    t = target_of(fake, 1)
    fake.user_set_text("d", 1, "Target, edited by the user")
    await conflict(fake.resolve_target("d", t))
    with pytest.raises(OfficeError):
        await fake.replace_range("d", t, "agent")
    assert fake.docs["d"].texts[1] == "Target, edited by the user"


async def test_one_changed_paragraph_rejects_the_whole_range(fake):
    t = ParagraphRangeTarget(0, 3, {i: p.hash for i, p in enumerate(snapshot(fake))})
    assert await fake.resolve_target("d", t) == range(0, 4)
    fake.user_set_text("d", 2, "Other!")
    err = await conflict(fake.resolve_target("d", t))
    assert err.details == {"changed": [2]}
    fake.user_set_text("d", 2, "Other")
    fake.user_delete_paragraph("d", 3)  # range now runs past the end
    assert (await conflict(fake.resolve_target("d", t))).details == {"changed": [3]}


async def test_other_targets_are_not_checked_targets(fake):
    with pytest.raises(OfficeError) as info:
        await fake.resolve_target("d", TextTarget("Intro"))
    assert info.value.code is ErrorCode.UNSUPPORTED
    with pytest.raises(OfficeError):
        target_params(TextTarget("Intro"))


def test_check_target_agrees_with_editor_answers(fake):
    """The pure check and the daemon's reading of an editor answer give the same result."""
    paras = snapshot(fake)
    t = ParagraphTarget(1, h("Target"))
    assert check_target(paras, t) == target_outcome(t, {"status": "ok", "start": 1, "end": 1}) == range(1, 2)
    r = ParagraphRangeTarget(1, 2, {1: h("Target"), 2: h("x")})
    with pytest.raises(OfficeError) as a:
        check_target(paras, r)
    with pytest.raises(OfficeError) as b:
        target_outcome(r, {"status": "changed", "changed": [2]})
    assert (a.value.code, a.value.message, a.value.details) == (b.value.code, b.value.message, b.value.details)
    with pytest.raises(OfficeError) as c:
        target_outcome(t, {"status": "changed", "current_hash": "abc"})
    assert c.value.details["current_hash"] == "abc"


@pytest.mark.parametrize(
    "answer",
    [None, {"status": "?"}, {"status": "ok", "start": 1, "end": 2}],
)
def test_bad_editor_answers_are_bugs_not_successes(answer):
    with pytest.raises(ValueError):
        target_outcome(ParagraphTarget(1, "x"), answer)
    with pytest.raises(ValueError):
        target_outcome(ParagraphRangeTarget(0, 1, {0: "a", 1: "b"}), {"status": "ok", "start": 0, "end": 2})
