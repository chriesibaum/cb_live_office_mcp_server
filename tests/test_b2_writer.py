"""B2 through the real Writer helper with stubbed UNO: paragraph ids and the guard.

The helper names each body paragraph object (SwXParagraph) `lp<n>`; LibreOffice
returns the same object per text node, which the stub mirrors by keeping its
Paragraph objects. On Enter at the end of a paragraph, LibreOffice's original
node keeps the part after the cursor (S3), so the old object becomes the new
empty paragraph. `test_writer_live.py` repeats this in LibreOffice.
"""

from __future__ import annotations

import pytest

from cb_live_office_mcp_server.errors import ErrorCode, OfficeError
from cb_live_office_mcp_server.model import Capability, ParagraphRangeTarget, ParagraphTarget, paragraph_hash

from .test_writer import (  # noqa: F401  (fixtures)
    Doc,
    Paragraph,
    Portion,
    backend,
    helper,
    helper_mod,
    office,
    para,
    tools,
)

h = paragraph_hash


@pytest.fixture
def doc(office, helper):
    d = Doc(1, "Untitled 1", [para("Intro"), para("Target"), para("Other"), para("Last")])
    office.docs.append(d)
    office.current = d
    helper.start()
    return d


async def read(tools):
    return (await tools.call("read", {"format": "json"}))["paragraphs"]


async def test_reads_carry_stable_ids(doc, tools, backend):
    first = await read(tools)
    assert all(p.id and p.id.startswith("lp") for p in first)
    assert len({p.id for p in first}) == 4
    assert [p.id for p in await read(tools)] == [p.id for p in first]
    assert Capability.PARAGRAPH_IDS in backend.capabilities()


async def test_moved_paragraph_is_found_by_id(doc, tools, backend):
    t = await read(tools)
    target = ParagraphTarget(1, t[1].hash, t[1].id)
    doc.body.insert(3, doc.body.pop(1))  # Ctrl+Alt+Down twice: same node
    assert await backend.resolve_target("1", target) == range(3, 4)
    assert (await read(tools))[3].id == t[1].id


async def test_enter_at_end_requires_reread(doc, tools, backend):
    t = await read(tools)
    old = doc.body[1]
    old.portions = []  # the old node keeps the (empty) rest after the cursor
    doc.body.insert(1, para("Target"))  # a new node holds the text before the break
    now = await read(tools)
    assert now[2].id == t[1].id and now[2].text == ""
    with pytest.raises(OfficeError) as info:
        await backend.resolve_target("1", ParagraphTarget(1, t[1].hash, t[1].id))
    assert info.value.code is ErrorCode.CONFLICT_CHANGED and info.value.details["current_hash"] == h("")


async def test_missing_id_does_not_match_recreated_paragraph(doc, tools, backend):
    t = await read(tools)
    del doc.body[1]  # the target's node is gone; its id is released
    await read(tools)
    doc.body.insert(1, para("Target"))  # undo of the deletion: a new node, new id
    now = await read(tools)
    assert now[1].id != t[1].id
    with pytest.raises(OfficeError) as info:
        await backend.resolve_target("1", ParagraphTarget(1, t[1].hash, t[1].id))
    assert info.value.code is ErrorCode.CONFLICT_CHANGED
    assert info.value.details["current_hash"] is None


async def test_hash_is_over_visible_text(doc, tools, backend):
    doc.body[1] = Paragraph([
        Portion("Text", "Kept "),
        Portion("Redline", redline="Delete", start=True),
        Portion("Text", "gone "),
        Portion("Redline", redline="Delete", start=False),
        Portion("Text", "text."),
    ])
    assert await backend.resolve_target("1", ParagraphTarget(1, h("Kept text."))) == range(1, 2)
    with pytest.raises(OfficeError):
        await backend.resolve_target("1", ParagraphTarget(1, h("Kept gone text.")))


async def test_one_changed_paragraph_rejects_the_range(doc, tools, backend):
    t = await read(tools)
    target = ParagraphRangeTarget(0, 3, {p.index: p.hash for p in t})
    assert await backend.resolve_target("1", target) == range(0, 4)
    doc.body[2].portions = [Portion("Text", "Other, typed")]
    with pytest.raises(OfficeError) as info:
        await backend.resolve_target("1", target)
    assert info.value.code is ErrorCode.CONFLICT_CHANGED and info.value.details == {"changed": [2]}


def test_check_rows_matches_addressing(helper_mod):
    rows = [("a", "h0"), ("b", "h1")]
    para_t = lambda i, x, pid=None: {"type": "paragraph", "paragraph": i, "expect_hash": x, "id": pid}  # noqa: E731
    assert helper_mod.check_rows(rows, para_t(0, "h1", "b")) == {"status": "ok", "start": 1, "end": 1}
    assert helper_mod.check_rows(rows, para_t(1, "h1", "a")) == {"status": "changed", "current_hash": "h0"}
    assert helper_mod.check_rows(rows, para_t(5, "h1")) == {"status": "changed", "current_hash": None}
    rng = {"type": "paragraph_range", "start": 0, "end": 2, "expect_hashes": {"0": "h0", "1": "h1", "2": "h2"}}
    assert helper_mod.check_rows(rows, rng) == {"status": "changed", "changed": [2]}
    assert helper_mod.paragraph_hash("Grüße 🎉 – ok") == h("Grüße 🎉 – ok")
    with pytest.raises(helper_mod.RpcError):
        helper_mod.check_rows(rows, {"type": "selection"})
