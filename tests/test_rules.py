"""정규화 규칙과 PO 배정 알고리즘 단위 테스트."""
import pytest

import invoice_auto as a


@pytest.mark.parametrize("raw, expected", [
    ("AB-CD12-34EF", "AB-CD12-34EF"),          # 하이픈 3토막 전체
    ("ABC-1234X/YZ", "ABC-1234X/YZ"),          # 슬래시 포함
    ("ABC-U12XY(W)", "ABC-U12XY(W)"),          # 괄호 포함
    ("AB1-10.1-XY", "AB1-10.1-XY"),            # 마침표 포함
    ("(J)-0772ABCD", "(J)-0772ABCD"),          # 괄호로 시작
    ("ABCD-1100XYZ Outdoor unit", "ABCD-1100XYZ"),
    ("abcd-1100xyz indoor unit", "ABCD-1100XYZ"),
    ("MODEL: AB-CD12-34EF (INDOOR)", "AB-CD12-34EF"),
    ("AB-CD12-34EF, 1SET", "AB-CD12-34EF"),
])
def test_normalize_model(raw, expected):
    assert a.normalize_model(raw) == expected


def test_normalize_model_without_hyphen_keeps_text():
    assert a.normalize_model("Quantity") == "QUANTITY"
    assert a.normalize_model(None) == ""


@pytest.mark.parametrize("raw, expected", [
    ("1. ABCU1234567 / 40HQ", ("ABCU1234567", "40HQ")),
    ("1.ABCU1234567/40HQ", ("ABCU1234567", "40HQ")),
    ("2. abcu7654321 / 20gp", ("ABCU7654321", "20GP")),
    ("2. ABCU7654321", ("ABCU7654321", "")),
    ("N/M", ("", "M")),          # 컨테이너 번호가 없으면 호출 측에서 무시
    (None, ("", "")),
])
def test_parse_container(raw, expected):
    assert a.parse_container(raw) == expected


@pytest.mark.parametrize("raw, expected", [
    (4500000001.0, "4500000001"),
    ("4500000001", "4500000001"),
    (" 0045 ", "0045"),
    (None, ""),
])
def test_normalize_po(raw, expected):
    assert a.normalize_po(raw) == expected


@pytest.mark.parametrize("raw, expected", [
    (90, 90), (90.0, 90), ("90", 90), (12.5, 12.5),
    ("", None), (None, None), ("1,200", None), ("ABC", None),
])
def test_valid_quantity(raw, expected):
    assert a.valid_quantity(raw) == expected


# ── PO 배정 ──────────────────────────────────────────────

def test_sequential_assignment_preferred():
    result, ambiguous = a.solve_po_assignment(
        [90, 90, 60, 30, 90, 80], [("P1", 240), ("P2", 200)]
    )
    assert result == ["P1", "P1", "P1", "P2", "P2", "P2"]
    assert ambiguous is False


def test_non_sequential_unique_assignment():
    # PL 순서대로 채우면 안 맞지만, 수량이 맞는 배정은 하나뿐
    result, ambiguous = a.solve_po_assignment([30, 50, 20], [("P1", 50), ("P2", 50)])
    assert sorted(zip([30, 50, 20], result)) == [(20, "P1"), (30, "P1"), (50, "P2")] or \
        sorted(zip([30, 50, 20], result)) == [(20, "P2"), (30, "P2"), (50, "P1")]
    sums = {}
    for qty, po in zip([30, 50, 20], result):
        sums[po] = sums.get(po, 0) + qty
    assert sums == {"P1": 50, "P2": 50}


def test_ambiguous_assignment_flagged():
    result, ambiguous = a.solve_po_assignment([10, 20, 30, 40], [("P1", 50), ("P2", 50)])
    assert result is not None
    assert ambiguous is True


def test_identical_quantities_are_not_ambiguous():
    # 같은 수량 행끼리 자리만 바뀐 조합은 같은 것으로 봄
    result, ambiguous = a.solve_po_assignment([90, 90, 90, 90], [("P1", 180), ("P2", 180)])
    assert result == ["P1", "P1", "P2", "P2"]
    assert ambiguous is False


def test_unsplittable_assignment_returns_none():
    result, _ = a.solve_po_assignment([70, 30], [("P1", 50), ("P2", 50)])
    assert result is None


def test_many_rows_finish_quickly():
    quantities = [90] * 30 + [60] * 10
    result, _ = a.solve_po_assignment(quantities, [("P1", 1800), ("P2", 900), ("P3", 600)])
    assert result is not None
