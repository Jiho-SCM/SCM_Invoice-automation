"""가짜 인보이스로 추출·PO 배정 전체 흐름을 확인합니다."""
import pytest

import invoice_auto as a

M = "ABCD-1100XYZ"
K = "AB-CD12-34EF"


def rows(results):
    return [
        (r["container_no"], r["container_type"], r["model"], r["quantity"], r["po_no"])
        for r in results
    ]


def test_single_po_and_container_carry_over(make_invoice):
    path = make_invoice(
        "single", "SAMPLE-INV-001",
        [
            ("1.ABCU1111111/40HQ", f"{M} Outdoor unit", "4500000001", 90),
            ("2.ABCU2222222/40HQ", f"{M} Outdoor unit", "4500000001", 60),
            (None, f"{M} Outdoor unit", "4500000001", 30),   # 같은 컨테이너 둘째 줄
        ],
        [("4500000001", f"{M} Outdoor unit", 150), ("4500000001", f"{M} Outdoor unit", 30)],
    )
    result = a.extract_invoice(path)
    assert rows(result) == [
        ("ABCU1111111", "40HQ", M, 90, "4500000001"),
        ("ABCU2222222", "40HQ", M, 60, "4500000001"),
        ("ABCU2222222", "40HQ", M, 30, "4500000001"),
    ]
    assert {r["invoice_no"] for r in result} == {"SAMPLE-INV-001"}


def test_address_row_is_not_reported(make_invoice, capsys):
    # 주소 '12 , SAMPLE-RO'는 모델 형태지만 표 머리글 위에 있어 무시됨
    path = make_invoice(
        "address", "SAMPLE-INV-002",
        [("1.ABCU1111111/40HQ", M, None, 10)],
        [("4500000001", M, 10)],
    )
    a.extract_invoice(path)
    assert "SAMPLE-RO" not in capsys.readouterr().out


def test_pl_column_po_is_used(make_invoice, capsys):
    path = make_invoice(
        "plcol", "SAMPLE-INV-003",
        [
            ("1.ABCU1111111/40HQ", M, "4500000001", 90),
            ("2.ABCU2222222/40HQ", M, "4500000002", 90),
            (None, K, "4500000003", 10),
        ],
        [("4500000001", M, 90), ("4500000002", M, 90), ("4500000003", K, 10)],
    )
    result = a.extract_invoice(path)
    assert [r["po_no"] for r in result] == ["4500000001", "4500000002", "4500000003"]
    assert "[PO 배정]" in capsys.readouterr().out


def test_quantity_inference(make_invoice, capsys):
    path = make_invoice(
        "infer", "SAMPLE-INV-004",
        [
            ("1.ABCU1111111/40HQ", M, None, 90),
            ("2.ABCU2222222/40HQ", M, None, 90),
            ("3.ABCU3333333/40HQ", M, None, 60),
            (None, M, None, 30),
            ("4.ABCU4444444/40HQ", M, None, 90),
            ("5.ABCU5555555/40HQ", M, None, 80),
        ],
        [("4500000011", M, 200), ("4500000011", M, 40), ("4500000012", M, 200)],
    )
    result = a.extract_invoice(path)
    assert [r["po_no"] for r in result] == ["4500000011"] * 3 + ["4500000012"] * 3
    assert "[PO 추정]" in capsys.readouterr().out


def test_pl_column_po_mismatch_falls_back_to_inference(make_invoice):
    path = make_invoice(
        "plbad", "SAMPLE-INV-005",
        [("1.ABCU1111111/40HQ", M, "4500000051", 60), (None, M, "4500000051", 40)],
        [("4500000051", M, 60), ("4500000052", M, 40)],
    )
    result = a.extract_invoice(path)
    assert [r["po_no"] for r in result] == ["4500000051", "4500000052"]


@pytest.mark.parametrize("pl, inv, message", [
    ([("1.ABCU1111111/40HQ", M, None, 70), (None, M, None, 30)],
     [("4500000031", M, 50), ("4500000032", M, 50)], "정확히 나눌 수"),
    ([("1.ABCU1111111/40HQ", M, None, 70)],
     [("4500000041", M, 50), ("4500000042", M, 50)], "합계"),
])
def test_assignment_errors_stop_processing(make_invoice, pl, inv, message):
    path = make_invoice("err", "SAMPLE-INV-006", pl, inv)
    with pytest.raises(ValueError, match=message):
        a.extract_invoice(path)


def test_missing_po_for_model_stops(make_invoice):
    path = make_invoice(
        "nopo", "SAMPLE-INV-007",
        [("1.ABCU1111111/40HQ", K, None, 10)],
        [("4500000001", M, 10)],
    )
    with pytest.raises(ValueError, match="PO 번호"):
        a.extract_invoice(path)


def test_container_without_type_does_not_inherit(make_invoice, capsys):
    path = make_invoice(
        "notype", "SAMPLE-INV-008",
        [("1. ABCU1111111 / 40HQ", M, None, 10), ("2. ABCU2222222", M, None, 20)],
        [("4500000001", M, 30)],
    )
    result = a.extract_invoice(path)
    assert [r["container_type"] for r in result] == ["40HQ", ""]
    assert "타입을 찾지 못했습니다" in capsys.readouterr().out


def test_missing_quantity_is_reported(make_invoice, capsys):
    path = make_invoice(
        "noqty", "SAMPLE-INV-009",
        [("1.ABCU1111111/40HQ", M, None, 10), (None, K, None, None)],
        [("4500000001", M, 10)],
    )
    result = a.extract_invoice(path)
    assert len(result) == 1
    assert "수량(G열)" in capsys.readouterr().out
