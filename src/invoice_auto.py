import os
import re
import sys
import time
import shutil
import zipfile
import traceback
import xml.etree.ElementTree as ET
from pathlib import Path
from copy import copy
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator

try:
    import msvcrt  # Windows
    fcntl = None
except ImportError:  # pragma: no cover - Windows 외 환경(테스트용)
    msvcrt = None
    import fcntl


# ============================================================
# 1. 기본 경로 및 설정
# ============================================================

DESKTOP = Path.home() / "Desktop"

INVOICE_FOLDER = DESKTOP / "인보이스 모음"
SCM_FOLDER = DESKTOP / "컨테이너 이송"

SCM_FILE_PREFIX = "SCM_수입상품_일정"   # 운영 환경의 SCM 파일 이름 앞부분으로 바꿉니다
# [수정 9] SCM은 매크로 포함 .xlsm으로만 관리합니다. (2026-12-01 결정)
#          .xlsx 파일은 작업 대상에서 제외하며, 대상 .xlsm 파일은 정확히 1개여야 합니다.
SCM_EXTENSIONS = (".xlsm",)

# [수정 14] 신규 행의 A열(이송일자)·B열(물류센터) 기본값 (2026-12-01 결정)
DEFAULT_TRANSFER_DATE = "미정"
DEFAULT_LOGISTICS_CENTER = "미정"
SCM_SHEET_NAME = "이송 정보"
BL_SOURCE_SHEET_NAME = "신고 계획"

INVOICE_PL_SHEET = "PL"
INVOICE_INV_SHEET = "Inv."

# [수정 1] 저장 전 자동 백업 폴더와 보관 개수
#   SCM_FOLDER의 하위 폴더이므로 find_scm_file()의 검색(하위 폴더 미포함)에 잡히지 않습니다.
BACKUP_FOLDER = SCM_FOLDER / "SCM_자동백업"
BACKUP_KEEP_COUNT = 30

# [수정 2] SCM 동시 쓰기 방지 잠금 파일 (감시 프로그램 실행과 수동 실행이 겹칠 때 대비)
SCM_LOCK_FILE = Path(__file__).resolve().parent / "scm_write.lock"
SCM_LOCK_TIMEOUT_SECONDS = 600

# [수정 19] SCM 파일이 열려 있어 저장할 수 없을 때의 종료 코드 (감시 프로그램이 대기 후 재시도)
EXIT_SCM_LOCKED = 3

# [수정 7] B/N-No 변경 내역을 로그에 출력할 최대 줄 수
BL_CHANGE_PRINT_LIMIT = 30


# ============================================================
# 2. 공통 함수
# ============================================================

def text(value):
    """엑셀 값을 문자열로 변환합니다."""
    if value is None:
        return ""

    result = str(value).strip()

    if result.lower() == "none":
        return ""

    return result


def normalize_invoice(value):
    """Invoice 번호의 앞뒤 공백을 제거합니다."""
    return text(value)


# [수정 15] 모델 코드 규칙 (2026-12-01 결정)
#   - 하이픈으로 이어진 '전체'를 모델 코드로 봅니다. (기존: 앞의 두 토막만 → AB-CD12-34EF가 AB-CD12로 잘림)
#   - 토막 안에는 영문 대문자·숫자와 . / ( ) 를 허용합니다.
#     예) AB-CD12-34EF, ABC-1234X/YZ, ABC-U12XY(W), AB1-10.1-XY, (J)-0772ABCD
#   - 공백, 쉼표, 콜론 등에서 끝나므로 'AC-100 Indoor Unit' → AC-100, 'AB-CD12-34EF, 1SET' → AB-CD12-34EF
#   - 검증: 실제 SCM(1130) '이송 정보' F열 6,792행 전체가 이 규칙으로 '그대로' 재현됩니다(불일치 0건).
#   - PL과 Inv. 시트 모두 같은 규칙을 쓰므로 모델-PO 연결 방식은 그대로입니다.
MODEL_PATTERN = r"[A-Z0-9(][A-Z0-9./()]*(?:-[A-Z0-9./()]+)+"


def normalize_model(value):
    """모델명에서 모델 코드만 추출합니다."""
    value = text(value).upper()

    match = re.search(
        MODEL_PATTERN,
        value
    )

    if match:
        return match.group(0)

    return value


def normalize_po(value):
    """PO 번호를 문자열로 정규화합니다."""
    value = text(value)

    if not value:
        return ""

    if re.fullmatch(r"\d+\.0", value):
        value = value[:-2]

    return value


def valid_quantity(value):
    """수량을 숫자로 변환합니다."""
    if value is None or text(value) == "":
        return None

    try:
        number = float(value)

        if number.is_integer():
            return int(number)

        return number

    except (ValueError, TypeError):
        return None


def is_formula_text(value):
    """[수정 7] 문자열이 수식('='로 시작)인지 확인합니다."""
    return isinstance(value, str) and value.strip().startswith("=")


# ============================================================
# 2-1. [수정 2] 파일 잠금 (동시 실행 방지)
# ============================================================

class FileLock:
    """프로세스가 비정상 종료되면 OS가 자동으로 해제하는 파일 잠금."""

    def __init__(self, path):
        self.path = Path(path)
        self.handle = None

    def try_acquire(self):
        self.path.parent.mkdir(parents=True, exist_ok=True)
        handle = open(self.path, "a+")

        try:
            if msvcrt:
                handle.seek(0)
                msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError:
            handle.close()
            return False

        self.handle = handle
        return True

    def acquire(self, timeout_seconds):
        start = time.monotonic()
        notified = False

        while not self.try_acquire():
            if time.monotonic() - start > timeout_seconds:
                raise TimeoutError(
                    "다른 자동화 작업이 SCM 파일을 사용 중이어서 "
                    f"{timeout_seconds}초 동안 기다렸지만 시작하지 못했습니다."
                )

            if not notified:
                print("다른 자동화 작업이 SCM 파일을 사용 중입니다. 끝날 때까지 기다립니다.")
                notified = True

            time.sleep(2)

    def release(self):
        if not self.handle:
            return

        try:
            if msvcrt:
                self.handle.seek(0)
                msvcrt.locking(self.handle.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                fcntl.flock(self.handle.fileno(), fcntl.LOCK_UN)
        except OSError:
            pass
        finally:
            self.handle.close()
            self.handle = None


# ============================================================
# 3. 파일 찾기
# ============================================================

def find_scm_file():
    """작업 대상 SCM 파일을 찾습니다."""

    if not SCM_FOLDER.exists():
        raise FileNotFoundError(
            f"SCM 폴더를 찾을 수 없습니다:\n{SCM_FOLDER}"
        )

    files = [
        file
        for file in SCM_FOLDER.glob(
            f"{SCM_FILE_PREFIX}*"
        )
        if file.suffix.lower() in SCM_EXTENSIONS
        and not file.name.startswith("~$")
        and "_테스트" not in file.stem
    ]

    ignored = [
        file.name
        for file in SCM_FOLDER.glob(f"{SCM_FILE_PREFIX}*.xlsx")
        if not file.name.startswith("~$")
    ]
    if ignored:
        print(
            "[안내] SCM은 .xlsm만 작업 대상입니다. 다음 .xlsx 파일은 사용하지 않습니다: "
            + ", ".join(ignored)
        )

    if not files:
        raise FileNotFoundError(
            "작업할 SCM 파일(.xlsm)을 찾을 수 없습니다.\n"
            f"폴더: {SCM_FOLDER}\n"
            f"파일명은 '{SCM_FILE_PREFIX}'로 시작하고 확장자는 .xlsm이어야 합니다."
        )

    if len(files) > 1:
        names = "\n".join(file.name for file in files)

        raise ValueError(
            "SCM 폴더에 작업 대상 파일이 여러 개 있습니다.\n"
            "작업 대상 파일 하나만 남겨 주세요.\n\n"
            f"{names}"
        )

    return files[0]


def find_invoice_files():
    """인보이스 모음 폴더에서 XLSM 파일을 찾습니다."""

    if not INVOICE_FOLDER.exists():
        raise FileNotFoundError(
            f"인보이스 폴더를 찾을 수 없습니다:\n{INVOICE_FOLDER}"
        )

    files = sorted(
        file
        for file in INVOICE_FOLDER.glob("*.xlsm")
        if not file.name.startswith("~$")
    )

    if not files:
        raise FileNotFoundError(
            "인보이스 모음 폴더에 XLSM 파일이 없습니다."
        )

    return files


# ============================================================
# 4. 컨테이너 정보 추출
# ============================================================

def parse_container(value):
    """
    예시:
    1. ABCD1234567 / 40HQ

    반환:
    컨테이너 번호, 컨테이너 타입
    """

    value = text(value)

    if not value:
        return "", ""

    pattern = (
        r"^\s*\d+\s*\.\s*"
        r"([A-Z]{4}\d{7})\s*/\s*"
        r"([A-Z0-9]+)\s*$"
    )

    match = re.search(
        pattern,
        value,
        re.IGNORECASE
    )

    if match:
        return (
            match.group(1).upper(),
            match.group(2).upper()
        )

    container_match = re.search(
        r"\b([A-Z]{4}\d{7})\b",
        value,
        re.IGNORECASE
    )

    type_match = re.search(
        r"/\s*([A-Z0-9]+)\s*$",
        value,
        re.IGNORECASE
    )

    container_no = (
        container_match.group(1).upper()
        if container_match
        else ""
    )

    container_type = (
        type_match.group(1).upper()
        if type_match
        else ""
    )

    return container_no, container_type


# ============================================================
# 4-1. [수정 16·17] 표 시작 행 찾기 / PO 배정
# ============================================================

# 표 머리글을 찾을 때 확인할 최대 행 수
TABLE_HEADER_SEARCH_ROWS = 60

# 수량 조합 탐색 상한 (넘으면 추정을 포기하고 오류로 멈춥니다)
PO_SEARCH_NODE_LIMIT = 500000
QTY_TOLERANCE = 1e-6


def find_table_start_row(ws):
    """B열에 'DESCRIPTION'(예: Description of Goods)이 처음 나오는 행의 다음 행을 반환합니다."""
    for row in range(1, min(ws.max_row, TABLE_HEADER_SEARCH_ROWS) + 1):
        if "DESCRIPTION" in text(ws.cell(row, 2).value).upper():
            return row + 1
    return 1


def is_label_text(value):
    """'Address：', 'Messrs:'처럼 콜론으로 끝나는 항목명인지 확인합니다."""
    return isinstance(value, str) and value.strip().endswith((":", "："))


def same_qty(a, b):
    return abs(a - b) <= QTY_TOLERANCE


def solve_po_assignment(quantities, po_list):
    """
    PL 행 수량(quantities, PL 순서)을 Inv. 시트의 PO별 수량(po_list=[(PO, 수량)], Inv 순서)에
    정확히 맞도록 배정합니다.

    반환: (행별 PO 목록 또는 None, 수량이 맞는 다른 조합이 있는지 여부)
      1순위: PL 순서대로 Inv의 PO를 차례로 채우는 배정 (제조사 서류 순서가 같을 때의 자연스러운 결과)
      2순위: 수량 합이 정확히 맞는 다른 배정
    """
    n = len(quantities)
    m = len(po_list)
    targets = [qty for _, qty in po_list]

    # 1) PL 순서대로 채우기
    sequential = []
    remaining = list(targets)
    index = 0
    for qty in quantities:
        while index < m and same_qty(remaining[index], 0):
            index += 1
        if index >= m or remaining[index] < qty - QTY_TOLERANCE:
            sequential = None
            break
        remaining[index] -= qty
        sequential.append(po_list[index][0])
    if sequential is not None and not all(same_qty(r, 0) for r in remaining):
        sequential = None

    # 2) 전체 조합 탐색 (같은 수량 행끼리 자리만 바꾼 조합은 하나로 봄)
    previous_same = [None] * n
    last_seen = {}
    for k, qty in enumerate(quantities):
        key = round(qty, 6)
        previous_same[k] = last_seen.get(key)
        last_seen[key] = k

    signatures = set()
    first = [None]
    current = [None] * n
    remaining = list(targets)
    nodes = [0]

    def search(k):
        if nodes[0] > PO_SEARCH_NODE_LIMIT or len(signatures) > 1:
            return
        nodes[0] += 1

        if k == n:
            if all(same_qty(r, 0) for r in remaining):
                signature = tuple(
                    tuple(sorted(quantities[i] for i in range(n) if current[i] == j))
                    for j in range(m)
                )
                signatures.add(signature)
                if first[0] is None:
                    first[0] = list(current)
            return

        qty = quantities[k]
        start = current[previous_same[k]] if previous_same[k] is not None else 0

        for j in range(start, m):
            if remaining[j] >= qty - QTY_TOLERANCE:
                remaining[j] -= qty
                current[k] = j
                search(k + 1)
                remaining[j] += qty
                current[k] = None

    search(0)

    if not signatures:
        return None, False

    ambiguous = len(signatures) > 1 or nodes[0] > PO_SEARCH_NODE_LIMIT

    if sequential is not None:
        return sequential, ambiguous

    return [po_list[j][0] for j in first[0]], ambiguous


def assign_po_numbers(file_name, results, inv_po_qty, warnings):
    """
    [수정 16] 모델별로 PL 행에 PO를 배정합니다.
      - 모델의 PO가 1개: 모든 행에 그 PO (기존과 동일)
      - 모델의 PO가 여러 개:
          ① PL F열에 행별 PO가 있고, PO별 수량 합이 Inv. 시트와 정확히 같으면 그대로 사용
          ② 아니면 모델명과 수량으로 PO를 추정 (PO별 수량 합이 Inv. 시트와 정확히 맞는 배정)
          ③ 어떤 배정으로도 수량이 맞지 않으면 오류로 멈춤 (수동 입력 필요)
    """
    by_model = {}
    for item in results:
        by_model.setdefault(item["model"], []).append(item)

    for model, items in by_model.items():
        po_qty = inv_po_qty[model]
        pos = list(po_qty)
        pl_total = sum(item["quantity"] for item in items)

        if len(pos) == 1:
            po_no = pos[0]
            for item in items:
                item["po_no"] = po_no

            inv_total = po_qty[po_no]
            if inv_total is not None and not same_qty(inv_total, pl_total):
                warnings.append(
                    f"모델 '{model}': PL 수량 합계 {pl_total}와 Inv. 수량 합계 {inv_total}가 "
                    f"다릅니다. (PO {po_no})"
                )
            continue

        if any(qty is None for qty in po_qty.values()):
            raise ValueError(
                f"{file_name}: 모델 '{model}'에 PO가 {len(pos)}개 있지만 Inv. 시트 G열 수량이 "
                "비어 있는 PO가 있어 PO를 배정할 수 없습니다. 수동 입력이 필요합니다."
            )

        inv_total = sum(po_qty.values())
        if not same_qty(inv_total, pl_total):
            raise ValueError(
                f"{file_name}: 모델 '{model}'에 PO가 {len(pos)}개 있지만 PL 수량 합계({pl_total})와 "
                f"Inv. 수량 합계({inv_total})가 달라 PO를 배정할 수 없습니다. 수동 입력이 필요합니다."
            )

        # ① PL F열 PO 확인
        pl_pos = [item["_pl_po"] for item in items]
        if all(po in po_qty for po in pl_pos):
            sums = {po: 0 for po in pos}
            for item in items:
                sums[item["_pl_po"]] += item["quantity"]

            if all(same_qty(sums[po], po_qty[po]) for po in pos):
                for item in items:
                    item["po_no"] = item["_pl_po"]
                print(
                    f"[PO 배정] 모델 '{model}': PL F열의 PO {len(pos)}개를 사용 "
                    f"(PO별 수량이 Inv. 시트와 일치)"
                )
                continue

            warnings.append(
                f"모델 '{model}': PL F열 PO별 수량 합계가 Inv. 시트와 달라 수량 기준으로 추정합니다."
            )

        # ② 수량 기준 추정
        assignment, ambiguous = solve_po_assignment(
            [item["quantity"] for item in items],
            [(po, po_qty[po]) for po in pos]
        )

        if assignment is None:
            detail = ", ".join(f"{po}={qty}" for po, qty in po_qty.items())
            raise ValueError(
                f"{file_name}: 모델 '{model}'의 PL 행 수량을 PO별 수량({detail})에 정확히 나눌 수 "
                "없습니다. (한 PL 행이 PO 여러 개에 걸친 경우) 수동 입력이 필요합니다."
            )

        for item, po_no in zip(items, assignment):
            item["po_no"] = po_no

        detail = ", ".join(
            f"PL {item['_pl_row']}행 {item['quantity']} → {item['po_no']}" for item in items
        )
        message = f"[PO 추정] 모델 '{model}' (PO {len(pos)}개): {detail}"
        if ambiguous:
            message += " ※ 수량이 맞는 다른 조합도 있습니다. SCM에서 PO를 확인해 주세요."
        warnings.append(message)


# ============================================================
# 5. 인보이스 데이터 추출
# ============================================================

def extract_invoice(invoice_file):
    """
    PL 시트:
      A열 = 컨테이너 정보
      B열 = 모델명
      G열 = 수량

    Inv. 시트:
      I8 = Invoice No.
      A열 = PO No.
      B열 = 모델명
    """

    # [수정 13] 인보이스는 값만 읽으므로 매크로 보관이 필요 없습니다.
    #          keep_vba=True는 종료 시 ZipFile 경고를 [오류 출력]으로 남겨 혼란을 줍니다.
    wb = load_workbook(
        invoice_file,
        data_only=True,
        keep_vba=False
    )

    try:
        if INVOICE_PL_SHEET not in wb.sheetnames:
            raise ValueError(
                f"{invoice_file.name}: "
                f"'{INVOICE_PL_SHEET}' 시트가 없습니다."
            )

        if INVOICE_INV_SHEET not in wb.sheetnames:
            raise ValueError(
                f"{invoice_file.name}: "
                f"'{INVOICE_INV_SHEET}' 시트가 없습니다."
            )

        pl_ws = wb[INVOICE_PL_SHEET]
        inv_ws = wb[INVOICE_INV_SHEET]

        invoice_no = normalize_invoice(
            inv_ws["I8"].value
        )

        if not invoice_no:
            raise ValueError(
                f"{invoice_file.name}: "
                "Inv. 시트 I8에서 Invoice No.를 "
                "찾지 못했습니다."
            )

        # [수정 17] 표 머리글('Description of Goods') 아래부터만 데이터로 읽습니다.
        #           위쪽의 주소·거래처 행(예: '12, SAMPLE-RO')이
        #           모델이나 PO로 잘못 인식되지 않게 합니다. 머리글을 못 찾으면 기존처럼 1행부터 읽습니다.
        inv_start = find_table_start_row(inv_ws)
        pl_start = find_table_start_row(pl_ws)

        # [수정 16] 모델별 PO 목록과 PO별 수량 (Inv. 시트 A=PO, B=모델, G=수량)
        #   기존: 모델 하나에 PO 하나만 허용(여러 개면 오류)
        #   변경: 모델 하나에 PO가 여러 개여도 됩니다. 같은 (PO, 모델)이 여러 줄이면 수량을 합칩니다.
        inv_po_qty = {}

        for row in range(inv_start, inv_ws.max_row + 1):
            raw_po = inv_ws.cell(row, 1).value

            if is_label_text(raw_po):
                continue

            po_no = normalize_po(raw_po)

            model = normalize_model(
                inv_ws.cell(row, 2).value
            )

            if not po_no or not model:
                continue

            quantity = valid_quantity(inv_ws.cell(row, 7).value)
            per_po = inv_po_qty.setdefault(model, {})

            if po_no not in per_po:
                per_po[po_no] = 0

            if quantity is None or per_po[po_no] is None:
                per_po[po_no] = None
            else:
                per_po[po_no] += quantity

        results = []

        # [수정 5] 데이터는 바꾸지 않고 확인이 필요한 행만 모아서 경고합니다.
        warnings = []

        current_container_no = ""
        current_container_type = ""

        # PL 시트 데이터 추출
        for row in range(pl_start, pl_ws.max_row + 1):

            container_value = pl_ws.cell(row, 1).value

            if text(container_value):
                container_no, container_type = (
                    parse_container(container_value)
                )

                if container_no:
                    # [수정 4] 새 컨테이너 번호가 나오면 이전 컨테이너의 타입을
                    #          물려받지 않도록 타입을 함께 갱신합니다.
                    #          (기존: 타입이 없는 새 컨테이너가 앞 컨테이너 타입을 그대로 사용)
                    if container_no != current_container_no and not container_type:
                        warnings.append(
                            f"PL {row}행: 컨테이너 {container_no}의 타입을 찾지 못했습니다. "
                            "E열이 비어 있게 입력됩니다."
                        )
                    if container_no != current_container_no:
                        current_container_type = container_type

                    current_container_no = container_no

                if container_type:
                    current_container_type = container_type

            raw_model = text(pl_ws.cell(row, 2).value).upper()

            model = normalize_model(
                pl_ws.cell(row, 2).value
            )

            quantity = valid_quantity(
                pl_ws.cell(row, 7).value
            )

            if not model or quantity is None:
                # [수정 5] 모델 코드 형태인데 수량이 비어 있거나 숫자가 아닌 행은
                #          조용히 빠지지 않도록 경고합니다.
                #          (수식 셀의 계산값이 저장되지 않은 파일도 여기서 드러납니다.)
                if re.search(MODEL_PATTERN, raw_model) and not is_label_text(container_value):
                    warnings.append(
                        f"PL {row}행: 모델 '{model}'의 수량(G열)이 비어 있거나 "
                        f"숫자가 아니어서 제외했습니다. (G열 값: {pl_ws.cell(row, 7).value!r})"
                    )
                continue

            # [수정 18] Indoor/Outdoor 문구는 모델 코드 추출 단계에서 이미 제외됩니다.
            #   (예: 'ABCD-1100XYZ Outdoor unit' → 'ABCD-1100XYZ')
            #   실내기·실외기 행은 인보이스에 있는 그대로 모두 입력합니다.

            if not current_container_no:
                raise ValueError(
                    f"{invoice_file.name}, PL 시트 {row}행: "
                    "컨테이너 번호를 찾지 못했습니다."
                )

            if model not in inv_po_qty:
                raise ValueError(
                    f"{invoice_file.name}: "
                    f"모델 '{model}'의 PO 번호를 "
                    "Inv. 시트에서 찾지 못했습니다."
                )

            results.append({
                "invoice_file": invoice_file.name,
                "invoice_no": invoice_no,
                "container_no": current_container_no,
                "container_type": current_container_type,
                "model": model,
                "quantity": quantity,
                "po_no": None,
                "_pl_row": row,
                "_pl_po": normalize_po(pl_ws.cell(row, 6).value),
            })

        if not results:
            raise ValueError(
                f"{invoice_file.name}: "
                "등록할 제품 데이터를 찾지 못했습니다."
            )

        # [수정 16] 모델별로 PL 행에 PO를 배정합니다.
        assign_po_numbers(invoice_file.name, results, inv_po_qty, warnings)

        for item in results:
            item.pop("_pl_row", None)
            item.pop("_pl_po", None)

        if warnings:
            print(f"[확인 필요] {invoice_file.name}: {len(warnings)}건")
            for message in warnings:
                print(f"  - {message}")

        return results

    finally:
        wb.close()


# ============================================================
# 6. 서로 다른 인보이스 파일 간 중복 검사
# ============================================================

def check_duplicate_invoice_files(all_results):
    """서로 다른 파일의 Invoice No. 중복을 검사합니다."""

    invoice_to_file = {}

    for item in all_results:
        invoice_no = item["invoice_no"]
        invoice_file = item["invoice_file"]

        if invoice_no in invoice_to_file:
            if invoice_to_file[invoice_no] != invoice_file:
                raise ValueError(
                    "서로 다른 인보이스 파일에서 "
                    "동일한 Invoice No.가 발견되었습니다.\n"
                    f"Invoice No.: {invoice_no}\n"
                    f"파일 1: {invoice_to_file[invoice_no]}\n"
                    f"파일 2: {invoice_file}"
                )

        invoice_to_file[invoice_no] = invoice_file


# ============================================================
# 7. SCM 마지막 데이터 행 찾기
# ============================================================

def find_last_data_row(ws):
    """D, F, G, Y, Z열을 기준으로 마지막 데이터 행을 찾습니다."""

    for row in range(ws.max_row, 1, -1):

        values = [
            ws.cell(row, col).value
            for col in (4, 6, 7, 25, 26)
        ]

        if any(value is not None for value in values):
            return row

    return 1


# ============================================================
# 8. 수식 복사용 행 찾기
# ============================================================

def find_formula_source_row(ws, last_data_row):
    """I:X열에 수식이 가장 많은 행을 찾습니다."""

    best_row = None
    best_count = 0

    for row in range(last_data_row, 1, -1):

        formula_count = 0

        for col in range(9, 25):
            value = ws.cell(row, col).value

            if (
                isinstance(value, str)
                and value.startswith("=")
            ):
                formula_count += 1

        if formula_count > best_count:
            best_count = formula_count
            best_row = row

        if formula_count == 16:
            return row

    if best_row is None:
        raise ValueError(
            "SCM에서 I:X열의 수식을 복사할 행을 "
            "찾지 못했습니다."
        )

    # [수정 6] 16개 수식이 모두 있는 행을 찾지 못했으면 일부 열은 값이 복사됩니다.
    print(
        f"[확인 필요] I:X열 16개 수식이 모두 있는 행이 없어 "
        f"{best_row}행(수식 {best_count}개)을 기준으로 사용합니다. "
        "수식이 아닌 열은 기준 행의 값이 그대로 복사됩니다."
    )

    return best_row


# ============================================================
# 9. 서식 및 수식 복사
# ============================================================


def copy_formulas(ws, source_row, target_row):
    """기준 행의 수식과 서식을 복사하되 테두리는 위 행을 따릅니다."""

    previous_row = target_row - 1

    for col in range(1, 27):
        source = ws.cell(source_row, col)
        target = ws.cell(target_row, col)
        previous = ws.cell(previous_row, col)

        # 기존 기준 행의 기본 서식 복사
        if source.has_style:
            target._style = copy(source._style)

        if source.alignment:
            target.alignment = copy(source.alignment)

        if source.protection:
            target.protection = copy(source.protection)

        # 테두리는 바로 위 행의 설정을 사용
        if previous.has_style:
            target.border = copy(previous.border)

        if source.number_format:
            target.number_format = source.number_format

    # I:X열 수식 복사
    for col in range(9, 25):
        source = ws.cell(source_row, col)
        target = ws.cell(target_row, col)

        value = source.value

        if isinstance(value, str) and value.startswith("="):
            try:
                target.value = Translator(
                    value,
                    origin=source.coordinate
                ).translate_formula(
                    target.coordinate
                )
            except Exception as error:
                raise ValueError(
                    f"{source.coordinate} 수식을 "
                    f"{target.coordinate}로 복사하지 못했습니다: "
                    f"{error}"
                )
        elif value is not None and not isinstance(value, (str, int, float, bool)):
            # [수정 6] 배열 수식 등 문자열이 아닌 수식 객체는 그대로 복사하면
            #          원본 행 범위를 가리키게 되므로 중단합니다.
            raise ValueError(
                f"{source.coordinate}에 자동 복사할 수 없는 수식 형식"
                f"({type(value).__name__})이 있습니다. 수동 확인이 필요합니다."
            )
        else:
            target.value = value


def warn_fixed_ranges(ws, last_data_row, new_last_row):
    """
    [수정 6] 엑셀 표(Table)는 openpyxl로 행을 추가해도 범위가 자동으로 늘어나지 않습니다.
    범위를 임의로 바꾸지 않고, 확인이 필요하다는 사실만 알립니다.
    """
    from openpyxl.utils.cell import range_boundaries

    for name in ws.tables:
        ref = ws.tables[name].ref
        try:
            _, _, _, max_row = range_boundaries(ref)
        except ValueError:
            continue

        if max_row is not None and max_row < new_last_row:
            print(
                f"[확인 필요] '{SCM_SHEET_NAME}' 시트의 표 '{name}' 범위({ref})에 "
                f"새 행({last_data_row + 1}~{new_last_row}행)이 포함되지 않습니다."
            )


def extend_auto_filter(ws, last_data_row, new_last_row):
    """
    [수정 12] 자동 필터 범위가 기존 마지막 데이터 행에서 끝나면 새 행까지 늘립니다.
    (실제 SCM: A1:Z6793 = 마지막 데이터 행. 늘리지 않으면 새 행이 필터에서 빠집니다.)
    범위 끝이 마지막 데이터 행과 다르면 건드리지 않습니다.
    """
    from openpyxl.utils.cell import range_boundaries, get_column_letter

    ref = ws.auto_filter.ref
    if not ref:
        return

    try:
        min_col, min_row, max_col, max_row = range_boundaries(ref)
    except ValueError:
        return

    if max_row == last_data_row:
        new_ref = (
            f"{get_column_letter(min_col)}{min_row}:"
            f"{get_column_letter(max_col)}{new_last_row}"
        )
        ws.auto_filter.ref = new_ref
        print(f"자동 필터 범위 확장: {ref} → {new_ref}")


# ============================================================
# 10. B/N-No 자동 갱신
# ============================================================

def update_bl_numbers(wb):
    """
    신고 계획:
      G열 = Invoice No.
      H열 = B/L No.

    이송 정보:
      Y열 = Invoice No.
      C열 = B/N-No

    Invoice No.가 일치하면 C열에 H열의 B/L No.를 입력합니다.

    반환: 실제로 값이 바뀐 행 수
    """

    if BL_SOURCE_SHEET_NAME not in wb.sheetnames:
        raise ValueError(
            f"SCM 파일에 '{BL_SOURCE_SHEET_NAME}' 시트가 없습니다."
        )

    if SCM_SHEET_NAME not in wb.sheetnames:
        raise ValueError(
            f"SCM 파일에 '{SCM_SHEET_NAME}' 시트가 없습니다."
        )

    source_ws = wb[BL_SOURCE_SHEET_NAME]
    target_ws = wb[SCM_SHEET_NAME]

    bl_by_invoice = {}
    # [수정 10] C열에 쓸 값은 신고 계획 H열의 '원래 값'입니다.
    #   이송 정보 J·K·M·O·P·Q·U열이 VLOOKUP/MATCH(C열, 신고 계획 H열)로 조회하므로
    #   C열 값이 H열과 '형식까지' 같아야 합니다. 기존 코드는 문자열로 바꾸고 공백을 지워서
    #   숫자형 B/L은 #N/A가 되고(실제 SCM 5행), 뒤에 공백이 있는 B/L은 조회가 깨졌습니다.
    #   비교·중복 판정은 기존처럼 공백 제거 문자열로 합니다.
    bl_raw_by_invoice = {}
    bl_whitespace_rows = []
    formula_skipped = 0

    # 신고 계획의 G열과 H열을 읽습니다.
    for row in range(1, source_ws.max_row + 1):

        raw_invoice = source_ws.cell(row, 7).value
        raw_bl = source_ws.cell(row, 8).value

        # [수정 7] SCM은 수식 그대로(data_only=False) 읽으므로, G/H열이 수식이면
        #          '=...' 문자열이 B/L 번호로 C열에 들어갈 수 있습니다. 이런 행은 건너뜁니다.
        if is_formula_text(raw_invoice) or is_formula_text(raw_bl):
            formula_skipped += 1
            continue

        invoice_no = normalize_invoice(raw_invoice)

        bl_no = text(raw_bl)

        if not invoice_no or not bl_no:
            continue

        if invoice_no in bl_by_invoice:
            if bl_by_invoice[invoice_no] != bl_no:
                raise ValueError(
                    "신고 계획 시트에서 동일 Invoice No.에 "
                    "서로 다른 B/L 번호가 발견되었습니다.\n"
                    f"Invoice No.: {invoice_no}\n"
                    f"B/L No. 1: {bl_by_invoice[invoice_no]}\n"
                    f"B/L No. 2: {bl_no}"
                )

        bl_by_invoice[invoice_no] = bl_no
        bl_raw_by_invoice.setdefault(invoice_no, raw_bl)

        if isinstance(raw_bl, str) and raw_bl != raw_bl.strip():
            bl_whitespace_rows.append(f"{row}행: {raw_bl!r}")

    matched_count = 0
    unmatched_count = 0
    unmatched_samples = []
    changes = []

    # 이송 정보 Y열을 기준으로 B/N-No를 갱신합니다.
    for row in range(1, target_ws.max_row + 1):

        invoice_no = normalize_invoice(
            target_ws.cell(row, 25).value
        )

        if not invoice_no:
            continue

        bl_no = bl_by_invoice.get(invoice_no)

        if bl_no is None:
            unmatched_count += 1
            if len(unmatched_samples) < 20:
                unmatched_samples.append(f"{row}행: {invoice_no}")
            continue

        # [수정 7] 실제로 다른 경우에만 쓰고 변경 내역을 남깁니다.
        # [수정 10] 신고 계획 H열의 원래 값(숫자형·공백 포함)을 그대로 씁니다.
        new_value = bl_raw_by_invoice[invoice_no]
        cell = target_ws.cell(row, 3)
        if cell.value != new_value:
            changes.append((row, invoice_no, cell.value, new_value))
            cell.value = new_value

        matched_count += 1

    print("\n[B/N-No 자동 갱신 결과]")
    print(f"매칭된 행: {matched_count:,}")
    print(f"매칭되지 않은 행: {unmatched_count:,}")

    for sample in unmatched_samples:
        print(f"  - 미매칭 {sample}")

    print(f"값이 변경된 행: {len(changes):,}")

    for row, invoice_no, old, new in changes[:BL_CHANGE_PRINT_LIMIT]:
        print(f"  - {row}행 ({invoice_no}): {old!r} → {new!r}")

    if len(changes) > BL_CHANGE_PRINT_LIMIT:
        print(f"  ... 외 {len(changes) - BL_CHANGE_PRINT_LIMIT:,}건")

    if bl_whitespace_rows:
        print(
            f"[확인 필요] 신고 계획 H열(B/L)에 앞뒤 공백이 있는 값 {len(bl_whitespace_rows)}건 "
            "(조회가 맞도록 C열에는 원래 값 그대로 씁니다):"
        )
        for sample in bl_whitespace_rows[:20]:
            print(f"  - {sample}")

    if formula_skipped:
        print(
            f"[확인 필요] 신고 계획 G/H열이 수식인 행 {formula_skipped:,}개는 "
            "B/L 갱신에서 제외했습니다."
        )

    return len(changes)


# ============================================================
# 10-1. [수정 1] SCM 저장 보호 (열림 확인, 백업, 안전 저장)
# ============================================================

def check_scm_writable(scm_file):
    """Excel 등에서 열려 있으면 무거운 작업을 시작하기 전에 바로 중단합니다."""
    try:
        with open(scm_file, "r+b"):
            pass
    except PermissionError:
        raise PermissionError(
            "SCM 파일이 Excel 등 다른 프로그램에서 열려 있어 저장할 수 없습니다.\n"
            "파일을 닫은 뒤 다시 시도해 주세요.\n"
            f"{scm_file}"
        )


def backup_scm(scm_file):
    """저장 직전 원본을 백업 폴더에 복사하고 오래된 백업을 정리합니다."""
    BACKUP_FOLDER.mkdir(parents=True, exist_ok=True)

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = BACKUP_FOLDER / f"{scm_file.stem}__{stamp}{scm_file.suffix}"
    shutil.copy2(scm_file, backup_path)

    backups = sorted(
        BACKUP_FOLDER.glob(f"*{scm_file.suffix}"),
        key=lambda file: file.stat().st_mtime
    )

    for old in backups[:-BACKUP_KEEP_COUNT]:
        try:
            old.unlink()
        except OSError:
            pass

    return backup_path


# ------------------------------------------------------------
# [수정 11] openpyxl이 지원하지 않는 '동적 배열 수식' 보존
#   실제 SCM '입고 일정'!C1의 =UNIQUE(...)는 C1:F1897로 펼쳐지는 동적 배열입니다.
#   openpyxl로 저장하면 동적 배열 표시(cm 속성, xl/metadata.xml)가 사라져
#   크기가 고정된 구형 배열 수식으로 바뀝니다. (PO 관리가 늘어나도 결과가 늘지 않음)
#   저장 전 원본에서 해당 정보를 읽어 두었다가 저장된 파일에 그대로 되돌려 넣습니다.
# ------------------------------------------------------------

REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
DOC_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
METADATA_REL_TYPE = DOC_REL_NS + "/sheetMetadata"
METADATA_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"
)


def map_sheet_paths(archive):
    """시트 이름 → zip 내부 경로 (예: '입고 일정' → 'xl/worksheets/sheet1.xml')"""
    workbook = ET.fromstring(archive.read("xl/workbook.xml"))
    rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))

    targets = {}
    for rel in rels.findall(f"{{{REL_NS}}}Relationship"):
        target = rel.get("Target")
        target = target.lstrip("/") if target.startswith("/") else "xl/" + target
        targets[rel.get("Id")] = target

    result = {}
    for sheet in workbook.iter(f"{{{MAIN_NS}}}sheet"):
        rid = sheet.get(f"{{{DOC_REL_NS}}}id")
        if rid in targets:
            result[sheet.get("name")] = targets[rid]

    return result


def read_dynamic_array_info(scm_file):
    """원본 SCM에서 동적 배열 수식 셀과 metadata.xml을 읽습니다. 없으면 None."""
    with zipfile.ZipFile(scm_file) as archive:
        if "xl/metadata.xml" not in archive.namelist():
            return None

        cells = {}
        for sheet_name, path in map_sheet_paths(archive).items():
            xml = archive.read(path).decode("utf-8")
            found = re.findall(r'<c r="([A-Z]+[0-9]+)"[^>]*?\scm="(\d+)"', xml)
            if found:
                cells[sheet_name] = found

        if not cells:
            return None

        return {"metadata": archive.read("xl/metadata.xml"), "cells": cells}


def restore_dynamic_arrays(temp_file, info):
    """저장된 임시 파일에 동적 배열 정보를 되돌려 넣습니다. 복원한 셀 수를 반환합니다."""
    with zipfile.ZipFile(temp_file) as archive:
        entries = [(item, archive.read(item.filename)) for item in archive.infolist()]
        sheet_paths = map_sheet_paths(archive)

    data = {item.filename: content for item, content in entries}
    restored = 0

    for sheet_name, cells in info["cells"].items():
        path = sheet_paths.get(sheet_name)
        if path is None or path not in data:
            raise ValueError(f"동적 배열 복원 대상 시트를 찾지 못했습니다: {sheet_name}")

        xml = data[path].decode("utf-8")
        targets = dict(cells)
        done = set()

        def add_cm(match):
            ref = match.group(1)
            # 저장된 파일에서도 그 셀이 배열 수식(<f t="array")일 때만 복원합니다.
            if ref in targets and match.group(4) and " cm=" not in match.group(2):
                done.add(ref)
                return f'<c r="{ref}"{match.group(2)} cm="{targets[ref]}"{match.group(3)}>'
            return match.group(0)

        # 시트 XML을 한 번만 훑으며 대상 셀에 cm 속성을 붙입니다.
        xml = re.sub(
            r'<c r="([A-Z]+[0-9]+)"([^>]*?)(/?)>(?=(<f t="array")?)',
            add_cm,
            xml
        )

        missing = set(targets) - done
        if missing:
            raise ValueError(
                f"'{sheet_name}' 동적 배열 수식 {len(missing)}개를 저장 파일에서 찾지 못했습니다: "
                + ", ".join(sorted(missing)[:10])
            )

        restored += len(done)
        data[path] = xml.encode("utf-8")

    data["xl/metadata.xml"] = info["metadata"]

    content_types = data["[Content_Types].xml"].decode("utf-8")
    if 'PartName="/xl/metadata.xml"' not in content_types:
        content_types = content_types.replace(
            "</Types>",
            f'<Override PartName="/xl/metadata.xml" ContentType="{METADATA_CONTENT_TYPE}"/></Types>'
        )
        data["[Content_Types].xml"] = content_types.encode("utf-8")

    rels = data["xl/_rels/workbook.xml.rels"].decode("utf-8")
    if METADATA_REL_TYPE not in rels:
        rels = rels.replace(
            "</Relationships>",
            f'<Relationship Type="{METADATA_REL_TYPE}" Target="/xl/metadata.xml" '
            'Id="rIdDynamicArrayMeta"/></Relationships>'
        )
        data["xl/_rels/workbook.xml.rels"] = rels.encode("utf-8")

    rebuilt = temp_file.with_name(temp_file.name + ".2")
    order = [item.filename for item, _ in entries]
    if "xl/metadata.xml" not in order:
        order.append("xl/metadata.xml")

    with zipfile.ZipFile(rebuilt, "w", zipfile.ZIP_DEFLATED) as archive:
        for name in order:
            archive.writestr(name, data[name])

    os.replace(rebuilt, temp_file)
    return restored


def verify_macro_preserved(temp_file):
    """[수정 9] .xlsm이면 매크로와 매크로 통합 문서 형식이 유지됐는지 확인합니다."""
    with zipfile.ZipFile(temp_file) as archive:
        names = archive.namelist()
        content_types = archive.read("[Content_Types].xml").decode("utf-8")

    if "xl/vbaProject.bin" not in names or "macroEnabled" not in content_types:
        raise ValueError(
            "저장 파일에 매크로(VBA)가 없거나 매크로 통합 문서 형식이 아닙니다. "
            "원본 SCM을 보호하기 위해 저장을 중단합니다."
        )


def save_workbook_safely(wb, scm_file, dynamic_array_info=None):
    """
    임시 파일에 먼저 저장하고 정상 여부를 확인한 뒤 원본과 교체합니다.
    저장 도중 오류가 나도 원본 SCM 파일은 그대로 남습니다.
    """
    temp_file = scm_file.with_name(scm_file.name + ".saving.tmp")

    try:
        wb.save(temp_file)

        if scm_file.suffix.lower() == ".xlsm":
            verify_macro_preserved(temp_file)

        if dynamic_array_info:
            restored = restore_dynamic_arrays(temp_file, dynamic_array_info)
            print(f"동적 배열 수식 보존: {restored}개 셀")

        with zipfile.ZipFile(temp_file) as archive:
            broken = archive.testzip()

        if broken:
            raise ValueError(f"임시 저장 파일이 손상되었습니다: {broken}")

        os.replace(temp_file, scm_file)

    except PermissionError:
        raise PermissionError(
            "SCM 파일이 Excel 등 다른 프로그램에서 열려 있어 교체하지 못했습니다.\n"
            "원본 SCM 파일은 변경되지 않았습니다. 파일을 닫은 뒤 다시 시도해 주세요."
        )

    finally:
        for leftover in (temp_file, temp_file.with_name(temp_file.name + ".2")):
            if leftover.exists():
                try:
                    leftover.unlink()
                except OSError:
                    pass


# ============================================================
# 11. SCM 입력 및 B/N-No 갱신
# ============================================================

def write_to_scm(all_results):
    """
    중복 인보이스는 신규 입력에서 제외합니다.
    B/N-No 갱신은 중복 여부와 관계없이 실행합니다.
    """

    # [수정 2] 동시에 두 작업이 SCM을 읽고 저장하면 중복 입력이나
    #          한쪽 입력 유실이 생길 수 있으므로 한 번에 하나만 실행합니다.
    lock = FileLock(SCM_LOCK_FILE)
    lock.acquire(SCM_LOCK_TIMEOUT_SECONDS)

    try:
        _write_to_scm_locked(all_results)
    finally:
        lock.release()


def _write_to_scm_locked(all_results):
    scm_file = find_scm_file()

    # [수정 1] 열려 있는 파일이면 1분 가까이 걸리는 로딩 전에 바로 알립니다.
    check_scm_writable(scm_file)

    # [수정 11] 동적 배열 수식 정보는 openpyxl이 읽지 못하므로 원본에서 따로 읽어 둡니다.
    dynamic_array_info = read_dynamic_array_info(scm_file)

    # [수정 9] .xlsm은 keep_vba=True로 열어야 저장 시 매크로가 남습니다.
    #          (keep_vba 없이 저장하면 매크로가 삭제되고 Excel이 파일을 열지 못합니다.)
    wb = load_workbook(
        scm_file,
        keep_vba=(scm_file.suffix.lower() == ".xlsm")
    )

    try:
        if SCM_SHEET_NAME not in wb.sheetnames:
            raise ValueError(
                f"SCM 파일에 '{SCM_SHEET_NAME}' 시트가 없습니다."
            )

        ws = wb[SCM_SHEET_NAME]

        # ----------------------------------------------------
        # 1. 기존 SCM의 Invoice No. 목록 작성
        # ----------------------------------------------------
        existing_invoices = set()

        for row in range(1, ws.max_row + 1):
            invoice_no = normalize_invoice(
                ws.cell(row, 25).value
            )

            if invoice_no:
                existing_invoices.add(invoice_no)

        # ----------------------------------------------------
        # 2. 신규 입력 대상과 중복 대상을 분리
        # ----------------------------------------------------
        new_results = []
        skipped_invoices = set()


        for item in all_results:
            invoice_no = item["invoice_no"]

            if invoice_no in existing_invoices:
                skipped_invoices.add(invoice_no)
            else:
                # 기존 SCM에 등록되지 않은 인보이스라면
                # 동일 인보이스의 모든 모델 행을 입력 대상으로 유지합니다.
                new_results.append(item)


        print("\n[중복 인보이스 검사 결과]")
        print(f"신규 입력 대상 모델 행: {len(new_results):,}")
        print(f"중복으로 제외된 Invoice No.: {len(skipped_invoices):,}")

        if skipped_invoices:
            print("신규 입력에서 제외된 Invoice No.:")
            for invoice_no in sorted(skipped_invoices):
                print(f"  - {invoice_no}")

        # ----------------------------------------------------
        # 3. 신규 인보이스만 입력
        # ----------------------------------------------------
        inserted_count = 0
        formula_source_row = None

        if new_results:
            last_data_row = find_last_data_row(ws)

            formula_source_row = find_formula_source_row(
                ws,
                last_data_row
            )

            next_row = last_data_row + 1
            previous_container_no = None

            for item in new_results:
                target_row = next_row

                copy_formulas(
                    ws,
                    formula_source_row,
                    target_row
                )

                # [수정 14] A열: 이송일자, B열: 물류센터 → 기본값 "미정"
                ws.cell(target_row, 1).value = DEFAULT_TRANSFER_DATE
                ws.cell(target_row, 2).value = DEFAULT_LOGISTICS_CENTER

                # D열: 컨테이너 번호
                ws.cell(target_row, 4).value = (
                    item["container_no"]
                )

                # E열: 컨테이너 타입
                # 동일 컨테이너의 첫 번째 행에만 입력
                if item["container_no"] != previous_container_no:
                    ws.cell(target_row, 5).value = (
                        item["container_type"]
                    )
                else:
                    ws.cell(target_row, 5).value = None

                # F열: 모델 코드
                ws.cell(target_row, 6).value = item["model"]

                # G열: 수량
                ws.cell(target_row, 7).value = item["quantity"]

                # Y열: Invoice No.
                ws.cell(target_row, 25).value = (
                    item["invoice_no"]
                )

                # Z열: PO No.
                po_no = item["po_no"]

                if re.fullmatch(r"\d+", po_no):
                    # [수정 5] 앞자리 0은 숫자 변환 시 사라집니다. 기존 규칙은 유지하고 경고만 합니다.
                    if len(po_no) > 1 and po_no.startswith("0"):
                        print(
                            f"[확인 필요] {target_row}행 PO '{po_no}'의 앞자리 0이 "
                            f"숫자 변환으로 사라져 {int(po_no)}(으)로 입력됩니다."
                        )
                    ws.cell(target_row, 26).value = int(po_no)
                    ws.cell(target_row, 26).number_format = "0"
                else:
                    ws.cell(target_row, 26).value = po_no

                previous_container_no = item["container_no"]
                next_row += 1
                inserted_count += 1

            warn_fixed_ranges(ws, last_data_row, next_row - 1)
            extend_auto_filter(ws, last_data_row, next_row - 1)

        # ----------------------------------------------------
        # 4. 신규 입력 여부와 무관하게 B/N-No 갱신
        # ----------------------------------------------------
        bl_changed_count = update_bl_numbers(wb)

        print("\n[SCM 작업 결과]")
        print(f"SCM 파일: {scm_file.name}")
        print(f"신규 입력 행: {inserted_count:,}")

        if formula_source_row is not None:
            print(f"수식 기준 행: {formula_source_row}")

        # ----------------------------------------------------
        # [수정 3] 바뀐 내용이 없으면 저장하지 않습니다.
        #          (불필요한 재저장은 시간이 걸리고, openpyxl이 지원하지 않는
        #           서식 요소를 매번 제거할 위험이 있습니다.)
        # ----------------------------------------------------
        if inserted_count == 0 and bl_changed_count == 0:
            print("변경 사항이 없어 SCM 파일을 저장하지 않았습니다.")
            return

        # ----------------------------------------------------
        # 5. 수식 재계산 설정
        # ----------------------------------------------------
        try:
            wb.calculation.fullCalcOnLoad = True
            wb.calculation.forceFullCalc = True
            wb.calculation.calcMode = "auto"
        except AttributeError:
            pass

        # ----------------------------------------------------
        # 6. SCM 파일 저장 ([수정 1] 백업 → 임시 저장 → 교체)
        # ----------------------------------------------------
        backup_path = backup_scm(scm_file)
        print(f"저장 전 백업: {backup_path.name}")

        save_workbook_safely(wb, scm_file, dynamic_array_info)

        print("SCM 원본 저장 완료")

    finally:
        wb.close()


# ============================================================
# 12. 메인 실행
# ============================================================

def main(invoice_file=None):
    print("=" * 60)
    print("Invoice → SCM 자동 입력 시작")
    print("=" * 60)

    if invoice_file:
        # 감시 프로그램이 전달한 신규 인보이스 한 개만 처리합니다.
        target_file = Path(invoice_file).expanduser().resolve()

        if not target_file.exists():
            raise FileNotFoundError(
                f"전달받은 인보이스 파일을 찾을 수 없습니다:\n{target_file}"
            )

        if target_file.suffix.lower() != ".xlsm":
            raise ValueError(
                f"XLSM 파일만 처리할 수 있습니다: {target_file.name}"
            )

        invoice_folder = INVOICE_FOLDER.resolve()
        if target_file.parent != invoice_folder:
            raise ValueError(
                "인보이스 파일이 지정된 인보이스 모음 폴더에 없습니다.\n"
                f"파일 위치: {target_file.parent}\n"
                f"대상 폴더: {invoice_folder}"
            )

        invoice_files = [target_file]
        print("\n실행 모드: 신규 파일 단독 처리")
    else:
        # 인자를 전달하지 않고 직접 실행하면 기존처럼 폴더 전체를 처리합니다.
        invoice_files = find_invoice_files()
        print("\n실행 모드: 폴더 내 전체 파일 처리")

    print(f"인보이스 파일 수: {len(invoice_files)}")

    all_results = []

    for invoice_file in invoice_files:
        print(f"\n읽는 중: {invoice_file.name}")

        results = extract_invoice(invoice_file)
        all_results.extend(results)

        print(f"추출 행 수: {len(results):,}")
        print(f"Invoice No.: {results[0]['invoice_no']}")

    # 한 번의 실행에 여러 파일이 전달되는 경우에도 파일 간 중복 검사는 유지합니다.
    check_duplicate_invoice_files(all_results)

    print("\n전체 추출 모델 행 수:", f"{len(all_results):,}")

    # 신규 입력 및 B/N-No 갱신
    # 신규 행이 없어도 기존 B/L No. 갱신 기능은 그대로 실행합니다.
    write_to_scm(all_results)

    print("\n" + "=" * 60)
    print("모든 작업이 완료되었습니다.")
    print("=" * 60)

    return 0


# ============================================================
# 13. 실행
# ============================================================

if __name__ == "__main__":
    try:
        # 사용법:
        # python invoice_auto.py
        #   -> 기존 방식으로 인보이스 폴더 전체 처리
        #
        # python invoice_auto.py --invoice "파일 전체 경로"
        #   -> 지정한 인보이스 파일 한 개만 처리
        if len(sys.argv) == 1:
            target_invoice = None
        elif len(sys.argv) == 3 and sys.argv[1] == "--invoice":
            target_invoice = sys.argv[2]
        else:
            raise ValueError(
                "실행 인자가 올바르지 않습니다.\n"
                '사용법: invoice_auto.py [--invoice "인보이스 파일 전체 경로"]'
            )

        exit_code = main(target_invoice)

    except PermissionError as error:
        # [수정 19] SCM이 Excel(챗봇 사용 중 등)에서 열려 있는 경우.
        #   감시 프로그램이 '대기 후 재시도'로 구분할 수 있도록 별도 종료 코드를 씁니다.
        print("\n" + "!" * 60)
        print(str(error))
        print("!" * 60)
        exit_code = EXIT_SCM_LOCKED

    except Exception as error:
        print("\n" + "!" * 60)
        print("작업 중 오류가 발생했습니다.")
        print(str(error))
        print("!" * 60)
        # [수정 8] 원인 추적을 위해 상세 오류를 표준 오류로 남깁니다.
        #          (감시 프로그램 로그에 [오류 출력]으로 기록됩니다.)
        traceback.print_exc()
        exit_code = 1

    try:
        input("\n엔터 키를 누르면 종료됩니다...")
    except EOFError:
        pass

    sys.exit(exit_code)
