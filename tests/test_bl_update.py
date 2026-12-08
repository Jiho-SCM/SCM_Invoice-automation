"""신고 계획 → 이송 정보 B/L 갱신 규칙 (메모리 워크북)."""
import pytest
from openpyxl import Workbook

import invoice_auto as a


def make_scm(plan_rows, transfer_rows):
    """plan_rows: [(G Invoice, H B/L)], transfer_rows: [(C 현재값, Y Invoice)]"""
    wb = Workbook()
    transfer = wb.active
    transfer.title = a.SCM_SHEET_NAME
    transfer["C1"], transfer["Y1"] = "B/N-No", "INV"
    for i, (c, y) in enumerate(transfer_rows, start=2):
        transfer.cell(i, 3, c)
        transfer.cell(i, 25, y)

    plan = wb.create_sheet(a.BL_SOURCE_SHEET_NAME)
    plan["G1"], plan["H1"] = "Invoice-No", "B/L-NO"
    for i, (g, h) in enumerate(plan_rows, start=2):
        plan.cell(i, 7, g)
        plan.cell(i, 8, h)
    return wb


def c_values(wb):
    ws = wb[a.SCM_SHEET_NAME]
    return [ws.cell(r, 3).value for r in range(2, ws.max_row + 1)]


def test_raw_value_is_written_to_keep_lookup_format():
    # 숫자형 B/L은 숫자 그대로, 공백이 있는 B/L도 원래 값 그대로
    wb = make_scm(
        [("SAMPLE-INV-1", 12345678), ("SAMPLE-INV-2", "SAMPLEBL0002 ")],
        [(None, "SAMPLE-INV-1"), (None, "SAMPLE-INV-2")],
    )
    changed = a.update_bl_numbers(wb)
    assert c_values(wb) == [12345678, "SAMPLEBL0002 "]
    assert changed == 2


def test_unchanged_rows_are_not_counted():
    wb = make_scm([("SAMPLE-INV-1", "SAMPLEBL0001")], [("SAMPLEBL0001", "SAMPLE-INV-1")])
    assert a.update_bl_numbers(wb) == 0


def test_conflicting_bl_stops():
    wb = make_scm(
        [("SAMPLE-INV-1", "SAMPLEBL0001"), ("SAMPLE-INV-1", "SAMPLEBL0002")],
        [(None, "SAMPLE-INV-1")],
    )
    with pytest.raises(ValueError, match="서로 다른 B/L"):
        a.update_bl_numbers(wb)


def test_formula_rows_are_ignored():
    wb = make_scm([("SAMPLE-INV-1", "=X1")], [(None, "SAMPLE-INV-1")])
    a.update_bl_numbers(wb)
    assert c_values(wb) == [None]
