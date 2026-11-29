"""B1 through the Word bridge: a fake pane over real TLS/WSS answers as the built pane does.

The pane's own half (styleBuiltIn/outlineLevel, selection offsets with
tracked deletions) is tested in addin/test/navigation.test.mjs.
"""

from __future__ import annotations

from cb_live_office_mcp_server.errors import ErrorCode
from cb_live_office_mcp_server.model import paragraph_hash

from .test_word import backend, cert_paths, client_ssl, connected, office_error, pane_factory, tools  # noqa: F401

# German Word: localized style names, levels from styleBuiltIn/outlineLevel.
ROWS = [
    ("Bericht", "Überschrift 1", 1),
    ("Einleitung.", "Standard", 0),
    ("Hintergrund", "Überschrift 2", 2),
    ("Geschichte und mehr Geschichte.", "Standard", 0),
    ("Anhang", "Überschrift 1", 1),
    ("Ende.", "Standard", 0),
]


def rows(start=0, end=None):
    out = [{"index": i, "text": t, "style": s, "level": lvl, "id": f"ID-{i}"} for i, (t, s, lvl) in enumerate(ROWS)]
    return {"count": len(out), "paragraphs": out[start:end]}


async def german(pane_factory):
    pane = await connected(pane_factory())
    pane.answers["get_paragraphs"] = rows()
    return pane


async def test_localized_headings_make_the_outline_and_sections(pane_factory, tools):
    await german(pane_factory)
    out = await tools.call("get_outline", {})
    assert [(h["index"], h["level"], h["text"], h["end"]) for h in out["headings"]] == [
        (0, 1, "Bericht", 4), (2, 2, "Hintergrund", 4), (4, 1, "Anhang", 6),
    ]
    md = await tools.call("read", {"heading": "Hintergrund"})
    assert md.splitlines() == [
        "document w1: section 'Hintergrund', paragraphs 2..3 (the body has 6)",
        f"2 {paragraph_hash('Hintergrund')} | ## Hintergrund",
        f"3 {paragraph_hash('Geschichte und mehr Geschichte.')} | Geschichte und mehr Geschichte.",
    ]


async def test_find_through_the_pane(pane_factory, tools):
    await german(pane_factory)
    r = await tools.call("find", {"query": "Geschichte"})
    assert r["total"] == 2
    assert [(m["paragraph"], m["start"], m["occurrence"]) for m in r["matches"]] == [(3, 0, 1), (3, 20, 2)]
    assert r["matches"][0]["heading"]["text"] == "Hintergrund"


async def test_selection_through_the_pane(pane_factory, tools):
    pane = await german(pane_factory)
    pane.answers["get_selection"] = {
        "status": "ok", "start_paragraph": 3, "end_paragraph": 3, "before": "Geschichte ", "after": " mehr Geschichte.",
        "paragraphs": rows(3, 4)["paragraphs"],
    }
    s = await tools.call("get_selection", {})
    assert s["document"] == "w1" and s["text"] == "und"
    assert s["start"] == {"paragraph": 3, "offset": 11} and s["end"] == {"paragraph": 3, "offset": 14}
    assert [h["text"] for h in s["headings"]] == ["Bericht", "Hintergrund"]
    assert s["paragraphs"][0]["id"] == "ID-3"
    assert pane.calls.count("get_selection") == 1
    # Context read: up to the paragraph after the selection, nothing written.
    assert pane.params[pane.calls.index("get_paragraphs", pane.calls.index("get_selection"))] == {"start": 0, "end": 5}
    assert not set(pane.calls) - {"doc_info", "get_selection", "get_paragraphs"}


async def test_selection_outside_the_body(pane_factory, tools):
    pane = await german(pane_factory)
    pane.answers["get_selection"] = {"status": "outside", "reason": "the selection is not in a body paragraph"}
    err = await office_error(tools.call("get_selection", {}))
    assert err.code is ErrorCode.UNSUPPORTED and "body" in err.hint
