import json

import pytest

from cb_live_office_mcp_server import protocol
from cb_live_office_mcp_server.errors import ErrorCode, InvalidRequest, OfficeError
from cb_live_office_mcp_server.model import (
    WORD_CAPABILITIES,
    WRITER_CAPABILITIES,
    Capability,
    Para,
    ParagraphRangeTarget,
    ParagraphTarget,
    SelectionTarget,
    TextTarget,
    paragraph_hash,
    parse_target,
)


def test_hash_matches_s2_helper():
    # Value recorded by the S2 LibreOffice helper for the same function.
    import hashlib

    assert paragraph_hash("abc") == hashlib.sha1(b"abc").hexdigest()[:8]
    assert len(paragraph_hash("")) == 8
    assert paragraph_hash("Grüezi") != paragraph_hash("Gruezi")


def test_para_hash_ignores_style():
    assert Para.make(0, "x", "Heading 1").hash == Para.make(0, "x", "Normal").hash


@pytest.mark.parametrize(
    "target",
    [
        TextTarget("foo"),
        TextTarget("foo", occurrence=2, within_paragraph=0),
        ParagraphTarget(3, "deadbeef"),
        ParagraphTarget(3, "deadbeef", id="p7"),
        SelectionTarget(),
        ParagraphRangeTarget(1, 2, {1: "aaaaaaaa", 2: "bbbbbbbb"}),
    ],
)
def test_target_round_trip_through_json(target):
    wire = json.loads(json.dumps(target.to_dict()))
    assert parse_target(wire) == target


@pytest.mark.parametrize(
    "data, fragment",
    [
        ({"type": "nope"}, "unknown target type"),
        ({"type": "text"}, "'text' is required"),
        ({"type": "text", "text": ""}, "non-empty"),
        ({"type": "text", "text": "a", "occurrence": 0}, ">= 1"),
        ({"type": "text", "text": "a", "occurrence": True}, "integer"),
        ({"type": "paragraph", "paragraph": 1}, "'expect_hash' is required"),
        ({"type": "paragraph", "paragraph": -1, "expect_hash": "x"}, ">= 0"),
        ({"type": "paragraph_range", "start": 2, "end": 1, "expect_hashes": {}}, "end must be"),
        ({"type": "paragraph_range", "start": 0, "end": 1, "expect_hashes": {"0": "a"}}, "missing"),
        (
            {"type": "paragraph_range", "start": 0, "end": 0, "expect_hashes": {"0": "a", "5": "b"}},
            "outside",
        ),
        ("text", "must be an object"),
    ],
)
def test_parse_target_rejects_malformed(data, fragment):
    with pytest.raises(InvalidRequest, match=fragment):
        parse_target(data)


def test_capability_matrix():
    assert Capability.CURSOR_IN_DOCUMENT in WORD_CAPABILITIES
    assert Capability.CURSOR_IN_DOCUMENT not in WRITER_CAPABILITIES
    assert WRITER_CAPABILITIES < WORD_CAPABILITIES


def test_error_codes_are_the_spec_set():
    assert {c.value for c in ErrorCode} == {
        "NO_EDITOR_CONNECTED", "TRACKING_OFF", "DOCUMENT_NOT_FOUND", "CONFLICT_NOT_FOUND",
        "CONFLICT_CHANGED", "AMBIGUOUS", "UNSUPPORTED", "EDITOR_BUSY", "EDIT_OUTCOME_UNKNOWN", "EDIT_PENDING",
        "EDIT_APPLIED_RESULT_UNAVAILABLE",
    }


def test_wire_envelope_round_trip():
    err = OfficeError(ErrorCode.TRACKING_OFF, "tracking is off", hint="ask the user", details={"doc": "w1"})
    msg = json.loads(protocol.encode(protocol.fail(7, err)))
    assert msg == {"id": 7, "ok": False, "error": err.to_dict()}
    with pytest.raises(OfficeError) as raised:
        protocol.result_of(msg)
    assert (raised.value.code, raised.value.hint, raised.value.details) == (
        ErrorCode.TRACKING_OFF, "ask the user", {"doc": "w1"},
    )

    bad = json.loads(protocol.encode(protocol.fail(8, InvalidRequest("bad target"))))
    assert bad["error"]["code"] == "INVALID_REQUEST"
    with pytest.raises(InvalidRequest):
        protocol.result_of(bad)

    good = json.loads(protocol.encode(protocol.ok(9, [Para.make(0, "hi")])))
    assert protocol.result_of(good) == [Para.make(0, "hi").to_dict()]
