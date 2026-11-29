import pytest

from cb_live_office_mcp_server.addressing import check_paragraph, check_paragraph_range
from cb_live_office_mcp_server.errors import ErrorCode, OfficeError
from cb_live_office_mcp_server.model import Para, ParagraphRangeTarget, ParagraphTarget

PARAS = [Para.make(i, t, id=f"p{i}") for i, t in enumerate(["a", "b", "c"])]


def test_index_and_hash():
    assert check_paragraph(PARAS, ParagraphTarget(1, PARAS[1].hash)) == 1


def test_id_wins_when_hash_matches():
    assert check_paragraph(PARAS, ParagraphTarget(0, PARAS[2].hash, id="p2")) == 2


def test_id_with_wrong_hash_falls_back_to_index():
    target = ParagraphTarget(1, PARAS[1].hash, id="p2")
    assert check_paragraph(PARAS, target) == 1


def test_unknown_id_falls_back_to_index():
    assert check_paragraph(PARAS, ParagraphTarget(1, PARAS[1].hash, id="gone")) == 1


@pytest.mark.parametrize("index", [1, 99])
def test_conflict(index):
    with pytest.raises(OfficeError) as raised:
        check_paragraph(PARAS, ParagraphTarget(index, "00000000"))
    assert raised.value.code is ErrorCode.CONFLICT_CHANGED


def test_range_all_or_nothing():
    good = {i: PARAS[i].hash for i in range(3)}
    assert check_paragraph_range(PARAS, ParagraphRangeTarget(0, 2, good)) == range(3)
    with pytest.raises(OfficeError) as raised:
        check_paragraph_range(PARAS, ParagraphRangeTarget(0, 2, {**good, 1: "00000000"}))
    assert raised.value.details == {"changed": [1]}
