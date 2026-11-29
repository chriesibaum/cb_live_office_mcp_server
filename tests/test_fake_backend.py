"""A1 acceptance: reads and a changed paragraph through the in-memory backend."""

import pytest

from cb_live_office_mcp_server.backend import Backend, EditorDocument
from cb_live_office_mcp_server.errors import ErrorCode, OfficeError
from cb_live_office_mcp_server.fake import FakeBackend
from cb_live_office_mcp_server.model import (
    Capability,
    Editor,
    ParagraphTarget,
    SelectionTarget,
    paragraph_hash,
)


@pytest.fixture
def fake() -> FakeBackend:
    b = FakeBackend()
    b.add_document(
        "lo1",
        "Untitled 1",
        [("Intro", "Heading 1"), "First paragraph.", "Second paragraph.", "Third."],
        track_changes=True,
    )
    return b


def test_fake_satisfies_backend_protocol(fake):
    backend: Backend = fake  # static check; also exercised at runtime below
    assert Capability.READ in backend.capabilities()


async def test_list_documents(fake):
    assert await fake.list_documents() == [EditorDocument("lo1", "Untitled 1", True)]


async def test_read_full_body_and_interval(fake):
    paras = await fake.get_paragraphs("lo1")
    assert [p.index for p in paras] == [0, 1, 2, 3]
    assert paras[0].style == "Heading 1"
    assert paras[1].hash == paragraph_hash("First paragraph.")
    assert all(p.id for p in paras)

    middle = await fake.get_paragraphs("lo1", 1, 3)
    assert [p.text for p in middle] == ["First paragraph.", "Second paragraph."]
    assert middle == paras[1:3]


async def test_read_sees_unsaved_user_typing(fake):
    before = (await fake.get_paragraphs("lo1", 2, 3))[0]
    fake.user_set_text("lo1", 2, "Second paragraph, edited by hand.")
    after = (await fake.get_paragraphs("lo1", 2, 3))[0]
    assert after.text == "Second paragraph, edited by hand."
    assert after.hash != before.hash
    assert after.id == before.id


async def test_replace_with_current_hash(fake):
    p = (await fake.get_paragraphs("lo1"))[1]
    result = await fake.replace_range("lo1", ParagraphTarget(p.index, p.hash), "New first.")
    assert result.old_text == "First paragraph."
    assert result.tracked is True
    assert [q.text for q in result.paragraphs] == ["New first."]
    assert result.paragraphs[0].hash == paragraph_hash("New first.")
    assert fake.docs["lo1"].texts[1] == "New first."
    assert [r.kind for r in fake.docs["lo1"].revisions] == ["delete", "insert"]


async def test_changed_paragraph_conflicts_and_keeps_user_text(fake):
    p = (await fake.get_paragraphs("lo1"))[2]
    fake.user_set_text("lo1", 2, "User typed here.")

    with pytest.raises(OfficeError) as raised:
        await fake.replace_range("lo1", ParagraphTarget(p.index, p.hash, id=p.id), "Agent text.")

    err = raised.value
    assert err.code is ErrorCode.CONFLICT_CHANGED
    assert err.details["current_hash"] == paragraph_hash("User typed here.")
    assert err.hint
    assert fake.docs["lo1"].texts[2] == "User typed here."
    assert fake.docs["lo1"].revisions == []


async def test_id_follows_paragraph_when_text_moves(fake):
    p = (await fake.get_paragraphs("lo1"))[2]
    fake.user_insert_paragraph("lo1", 0, "Inserted above.")
    # Index is now stale, the id still locates the unchanged paragraph.
    result = await fake.replace_range("lo1", ParagraphTarget(p.index, p.hash, id=p.id), "Moved and replaced.")
    assert result.paragraphs[0].index == 3
    assert fake.docs["lo1"].texts == ["Inserted above.", "Intro", "First paragraph.", "Moved and replaced.", "Third."]


async def test_id_moved_by_enter_falls_back_to_index_and_hash(fake):
    p = (await fake.get_paragraphs("lo1"))[2]
    fake.user_enter_at_end("lo1", 2)  # old id now names the new empty paragraph 3
    paras = await fake.get_paragraphs("lo1")
    assert paras[3].id == p.id and paras[3].text == ""

    result = await fake.replace_range("lo1", ParagraphTarget(p.index, p.hash, id=p.id), "Still the right one.")
    assert result.paragraphs[0].index == 2
    assert fake.docs["lo1"].texts[2:4] == ["Still the right one.", ""]


async def test_untracked_document_records_no_revision(fake):
    fake.user_set_tracking("lo1", False)
    assert await fake.get_track_changes("lo1") is False
    p = (await fake.get_paragraphs("lo1"))[3]
    result = await fake.replace_range("lo1", ParagraphTarget(p.index, p.hash), "x", track=False)
    assert result.tracked is False
    assert fake.docs["lo1"].revisions == []


async def test_selection(fake):
    fake.user_select("lo1", 1, 0, 5)
    sel = await fake.get_selection("lo1")
    assert (sel.text, sel.start_paragraph, sel.end_paragraph) == ("First", 1, 1)


@pytest.mark.parametrize(
    "setup, code",
    [
        (lambda b: setattr(b, "connected", False), ErrorCode.NO_EDITOR_CONNECTED),
        (lambda b: setattr(b, "busy", True), ErrorCode.EDITOR_BUSY),
    ],
)
async def test_editor_state_errors(fake, setup, code):
    setup(fake)
    with pytest.raises(OfficeError) as raised:
        await fake.get_paragraphs("lo1")
    assert raised.value.code is code


async def test_unknown_document(fake):
    with pytest.raises(OfficeError) as raised:
        await fake.get_paragraphs("w9")
    assert raised.value.code is ErrorCode.DOCUMENT_NOT_FOUND


async def test_missing_features_are_unsupported(fake):
    for call in (
        fake.replace_range("lo1", SelectionTarget(), "x"),
        fake.list_comments("lo1"),
        fake.insert("lo1", SelectionTarget(), "after", "x"),
    ):
        with pytest.raises(OfficeError) as raised:
            await call
        assert raised.value.code is ErrorCode.UNSUPPORTED
    assert Capability.COMMENTS not in fake.capabilities()
