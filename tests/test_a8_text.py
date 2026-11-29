"""A8 acceptance: text targets resolve against the live text at edit time."""

import copy

import pytest

from cb_live_office_mcp_server.addressing import TextMatch, find_text, resolve_text
from cb_live_office_mcp_server.errors import ErrorCode, OfficeError
from cb_live_office_mcp_server.fake import FakeBackend
from cb_live_office_mcp_server.model import Para, TextTarget, parse_target


@pytest.fixture
def fake() -> FakeBackend:
    b = FakeBackend()
    b.add_document(
        "d1",
        "Untitled 1",
        ["The cat sat.", "A dog and a cat.", "Unique words here."],
        track_changes=True,
    )
    return b


def state(fake):
    d = fake.docs["d1"]
    return copy.deepcopy((d.paras, d.revisions))


async def replace(fake, new="X", track=True, **target):
    return await fake.replace_range("d1", parse_target({"type": "text", **target}), new, track=track)


# --- pure resolver ---------------------------------------------------------

PARAS = [Para.make(0, "aaa b"), Para.make(1, "b aa")]


def test_matches_in_document_order_with_overlaps():
    assert find_text(PARAS, "aa") == [TextMatch(0, 0, 2), TextMatch(0, 1, 3), TextMatch(1, 2, 4)]
    assert find_text(PARAS, "aa", within_paragraph=1) == [TextMatch(1, 2, 4)]


def test_exact_and_case_sensitive():
    with pytest.raises(OfficeError) as e:
        resolve_text(PARAS, TextTarget("AAA"))
    assert e.value.code is ErrorCode.CONFLICT_NOT_FOUND


def test_matches_never_span_paragraphs():
    with pytest.raises(OfficeError) as e:
        resolve_text(PARAS, TextTarget("b\nb"))
    assert e.value.code is ErrorCode.CONFLICT_NOT_FOUND


def test_occurrence_with_scope_counts_within_scope():
    assert resolve_text(PARAS, TextTarget("b", occurrence=1, within_paragraph=1)) == TextMatch(1, 0, 1)


@pytest.mark.parametrize("target", [{"occurrence": 0}, {"text": ""}, {"within_paragraph": -1}])
def test_invalid_text_targets(target):
    with pytest.raises(ValueError):
        parse_target({"type": "text", "text": "a", **target})


# --- through the fake editor -----------------------------------------------


async def test_unique_match_succeeds(fake):
    result = await replace(fake, text="Unique", new="Rare")
    assert result.old_text == "Unique"
    assert fake.docs["d1"].texts[2] == "Rare words here."
    assert result.paragraphs[0].text == "Rare words here."
    assert result.tracked


async def test_missing_match_writes_nothing(fake):
    before = state(fake)
    with pytest.raises(OfficeError) as e:
        await replace(fake, text="bird")
    assert e.value.code is ErrorCode.CONFLICT_NOT_FOUND
    assert state(fake) == before


async def test_duplicate_is_ambiguous_and_writes_nothing(fake):
    before = state(fake)
    with pytest.raises(OfficeError) as e:
        await replace(fake, text="cat")
    assert e.value.code is ErrorCode.AMBIGUOUS
    assert e.value.details["paragraphs"] == [0, 1]
    assert state(fake) == before


@pytest.mark.parametrize(
    "target",
    [
        {"text": "cat", "occurrence": 3},
        {"text": "cat", "within_paragraph": 2},
        {"text": "cat", "within_paragraph": 9},
        {"text": "cat", "within_paragraph": 1, "occurrence": 2},
    ],
)
async def test_narrowing_without_match_writes_nothing(fake, target):
    before = state(fake)
    with pytest.raises(OfficeError) as e:
        await replace(fake, **target)
    assert e.value.code is ErrorCode.CONFLICT_NOT_FOUND
    assert state(fake) == before


async def test_narrowing_still_ambiguous_writes_nothing(fake):
    fake.user_set_text("d1", 1, "a cat, a cat")
    before = state(fake)
    with pytest.raises(OfficeError) as e:
        await replace(fake, text="cat", within_paragraph=1)
    assert e.value.code is ErrorCode.AMBIGUOUS
    assert state(fake) == before


async def test_occurrence_picks_nth_in_document_order(fake):
    await replace(fake, text="cat", occurrence=2, new="cow")
    assert fake.docs["d1"].texts[:2] == ["The cat sat.", "A dog and a cow."]


async def test_within_paragraph_picks_that_paragraph(fake):
    await replace(fake, text="cat", within_paragraph=0, new="cow")
    assert fake.docs["d1"].texts[:2] == ["The cow sat.", "A dog and a cat."]


async def test_resolved_at_edit_time_not_read_time(fake):
    # Agent read "cat" twice; the user deletes one before the edit arrives.
    await fake.get_paragraphs("d1")
    fake.user_set_text("d1", 0, "The mat.")
    result = await replace(fake, text="cat", new="cow")
    assert result.paragraphs[0].index == 1
    assert fake.docs["d1"].texts[1] == "A dog and a cow."
    # And the reverse: the user's edit makes a unique target ambiguous.
    fake.user_set_text("d1", 0, "Unique again.")
    with pytest.raises(OfficeError) as e:
        await replace(fake, text="Unique")
    assert e.value.code is ErrorCode.AMBIGUOUS


async def test_untracked_edit_records_no_revision(fake):
    fake.user_set_tracking("d1", False)
    result = await replace(fake, text="dog", new="fox", track=False)
    assert not result.tracked and fake.docs["d1"].revisions == []
