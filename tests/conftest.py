"""테스트 공용 설정: src 경로 추가, 가짜 인보이스 생성기.

실제 인보이스·SCM 파일은 저장소에 넣지 않습니다. 모든 번호는 가짜입니다.
"""
import sys
from pathlib import Path

import pytest
from openpyxl import Workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))


def build_invoice(path, invoice_no, pl_rows, inv_rows, with_header=True):
    """
    가짜 인보이스(XLSM 확장자)를 만듭니다.

    pl_rows : [(컨테이너 문자열 또는 None, 모델 원문, PL F열 PO 또는 None, 수량), ...]
    inv_rows: [(PO, 모델 원문, 수량), ...]
    """
    wb = Workbook()

    pl = wb.active
    pl.title = "PL"
    pl["A8"] = "Messrs："
    pl["B8"] = "SAMPLE TRADING CO., LTD."
    pl["A10"] = "Address："
    pl["B10"] = "12 , SAMPLE-RO\nSAMPLE-GU, SEOUL"
    if with_header:
        pl["A14"] = "Mark & Container No."
        pl["B14"] = "Description of Goods"
        pl["G14"] = "Quantity"

    row = 20
    for container, model, pl_po, qty in pl_rows:
        pl.cell(row, 1, container)
        pl.cell(row, 2, model)
        pl.cell(row, 6, pl_po)
        pl.cell(row, 7, qty)
        row += 1
    pl.cell(row + 2, 6, "TOTAL:")

    inv = wb.create_sheet("Inv.")
    inv["I8"] = invoice_no
    inv["A10"] = "Address："
    inv["B10"] = "12 , SAMPLE-RO"
    if with_header:
        inv["A14"] = "P/O No."
        inv["B14"] = "Description of Goods"
        inv["G14"] = "Quantity"

    row = 20
    for po, model, qty in inv_rows:
        inv.cell(row, 1, po)
        inv.cell(row, 2, model)
        inv.cell(row, 7, qty)
        row += 1

    wb.save(path)
    return Path(path)


@pytest.fixture
def make_invoice(tmp_path):
    def _make(name, invoice_no, pl_rows, inv_rows, **kwargs):
        return build_invoice(tmp_path / f"{name}.xlsm", invoice_no, pl_rows, inv_rows, **kwargs)
    return _make
