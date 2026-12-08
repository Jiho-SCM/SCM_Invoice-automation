# 사내 웹 수입물류 시스템 · SAP ERP 도입 설계

이 프로그램의 최종 목적은 **SAP ERP와 API로 연동되는 사내 웹 기반 수입물류 업무 시스템**에 인보이스 자동 처리 기능을 넣는 것입니다. 이 문서는 지금의 엑셀 PoC에서 무엇을 그대로 가져가고 무엇을 바꿔야 하는지 정리합니다.

> 이 문서는 설계 초안입니다. SAP 제품·버전(ECC / S/4HANA 온프레미스 / 클라우드)과 사내 웹 시스템의 기존 SAP 연동 방식은 담당 부서와 확인이 필요합니다.

## 1. 가져갈 것과 바꿀 것

| 구분 | 엑셀 PoC (현재) | 웹 시스템 (목표) |
|---|---|---|
| **업무 규칙** | `invoice_auto.py` 안의 함수 | **그대로 재사용**(순수 Python 모듈로 분리) |
| 입력 | 감시 폴더에 XLSM 투입 | 웹 화면 업로드 → API |
| 저장소 | SCM 엑셀 `이송 정보` 시트 | 웹 시스템 DB 테이블 |
| 중복 방지 | Y열 Invoice No. 검색 | DB 고유 제약(Invoice No.) |
| 동시 쓰기 | 잠금 파일 | DB 트랜잭션 |
| B/L 연결 | `신고 계획` G→H 조회 | 신고·통관 데이터 테이블 조인 |
| PO 검증 | 인보이스 안에서만 확인 | **SAP의 PO 품목·잔량과 대조** |
| 결과 확인 | 로그 파일 | 화면의 검증 결과 + 승인 단계 |

검증이 끝난 업무 규칙은 그대로 가져가고, 엑셀 파일을 읽고 쓰는 부분만 바꾸는 것이 핵심입니다.

| 규칙 | 함수 |
|---|---|
| 인보이스 추출(PL·Inv.) | `extract_invoice` |
| 컨테이너 해석 | `parse_container` |
| 모델 코드 | `normalize_model` |
| PO 배정 | `assign_po_numbers`, `solve_po_assignment` |
| PO·수량 정규화 | `normalize_po`, `valid_quantity` |

## 2. 목표 구조

```mermaid
flowchart LR
    U[사용자<br/>인보이스 업로드] --> W[사내 웹 수입물류 시스템]
    W -->|POST /invoices/parse| S[인보이스 처리 서비스<br/>Python]
    S -->|파싱 결과 JSON<br/>경고·추정 표시| W
    W -->|사용자 확인·승인| DB[(웹 시스템 DB<br/>이송·컨테이너·B/L)]
    W <-->|기존 SAP 연동<br/>OData / RFC| SAP[SAP ERP<br/>PO·입고]
    S -.->|PO 검증 요청| W
```

- 인보이스 처리 서비스는 **파싱과 검증만** 하고 DB나 SAP에 직접 쓰지 않습니다. 저장과 SAP 반영은 웹 시스템이 사용자 승인 후 기존 연동 경로로 합니다.
- 이렇게 나누면 서비스는 상태가 없어 테스트하기 쉽고, SAP 인증 정보도 웹 시스템 한 곳에서만 관리합니다.

## 3. 리팩터링 단계 (2단계)

현재 `invoice_auto.py`는 업무 규칙과 엑셀 입출력이 한 파일에 있습니다. 동작을 바꾸지 않고 아래처럼 나눕니다.

```text
invoice_core/
  models.py        InvoiceLine, ParsedInvoice (dataclass)
  parsing.py       extract_invoice → ParsedInvoice  (openpyxl 읽기만)
  rules.py         normalize_*, parse_container, assign_po_numbers
adapters/
  excel_scm.py     현재 SCM 엑셀 쓰기 (지금의 write_to_scm, 백업·잠금·보존)
  api.py           웹 시스템용 HTTP 엔드포인트 (FastAPI 등)
watcher/
  invoice_watcher.py
```

원칙:

1. 먼저 현재 동작을 고정하는 테스트를 늘립니다(실제 인보이스 사본의 파싱 결과를 가명 처리한 기대값).
2. 함수 이동만 하고 로직은 바꾸지 않습니다. 엑셀 PoC가 같은 결과를 내는지 회귀 테스트로 확인합니다.
3. 그다음 API 어댑터를 추가합니다.

## 4. API 계약 초안

### 요청

```http
POST /invoices/parse
Content-Type: multipart/form-data

file=<인보이스.xlsm>
```

### 응답

```json
{
  "invoice_no": "SAMPLE-INV-001",
  "lines": [
    {
      "container_no": "ABCU1234567",
      "container_type": "40HQ",
      "model": "ABCD-1100XYZ",
      "quantity": 90,
      "po_no": "4500000001",
      "po_source": "single",
      "pl_row": 20
    }
  ],
  "po_assignment": [
    {
      "model": "ABCD-1100XYZ",
      "method": "quantity_inference",
      "ambiguous": false
    }
  ],
  "warnings": [
    "PL 23행: 모델 'AB-CD12'의 수량(G열)이 비어 있거나 숫자가 아니어서 제외했습니다."
  ]
}
```

- `po_source` / `method`: `single`(PO 1개), `pl_column`(PL F열), `quantity_inference`(수량 추정)
- `ambiguous: true`이면 화면에서 사용자가 PO를 확인하게 합니다.
- 배정 불가·합계 불일치는 `422`와 사유를 반환합니다(엑셀 PoC에서 "멈춤"에 해당).

## 5. SAP 연동 후보

웹 시스템이 이미 SAP와 API로 연동되어 있으므로, 가능하면 **웹 시스템의 기존 연동을 재사용**합니다. 아래는 S/4HANA 기준 표준 API 후보이며, 실제 사용할 인터페이스는 SAP 담당 부서와 확정합니다.

| 목적 | 후보 | 비고 |
|---|---|---|
| PO 품목·수량 확인 (인보이스 PO 검증) | Purchase Order OData API (V2 `API_PURCHASEORDER_PROCESS_SRV`, V4 `API_PURCHASEORDER_2`) | 클라우드 기준 V2는 2308 릴리스부터 deprecated, V4 권장 |
| 입고 예정(Inbound Delivery) 생성·조회 | Inbound Delivery OData API (`API_INBOUND_DELIVERY_SRV;v=0002`) | 컨테이너 단위 입고 예정을 만들 경우 |
| 입고 처리 | 입고 시점에 Inbound Delivery의 Goods Receipt 또는 Material Document API | 범위 밖(물류센터 입고 단계) |
| ECC 등 OData가 없는 경우 | RFC/BAPI 또는 사내 미들웨어 | 웹 시스템 기존 방식 따름 |

### PO 검증으로 얻는 것

지금은 PO를 인보이스 안의 정보로만 정합니다. SAP의 PO 품목과 잔량을 조회할 수 있으면 다음을 확인할 수 있습니다.

1. 인보이스의 PO·모델 조합이 실제 PO 품목에 있는지
2. 인보이스 수량이 PO 미입고 잔량 이내인지
3. 수량 추정 결과가 여러 개일 때 잔량으로 후보를 좁히기

## 6. 데이터 매핑 (엑셀 → DB)

| 엑셀 `이송 정보` | DB 컬럼(예시) | SAP 대응(후보) |
|---|---|---|
| Y Invoice No. | `invoice_no` (고유) | 공급사 송장 참조 |
| Z PO No. | `po_no` | PO 번호 |
| F 모델 | `model_code` | 자재 번호(모델 ↔ 자재 매핑 필요) |
| G 수량 | `quantity` | PO 품목 수량 / 입고 예정 수량 |
| D·E 컨테이너·타입 | `container_no`, `container_type` | 운송 단위 / Inbound Delivery 참조 |
| C B/L | `bl_no` | 선하증권 번호(통관·포워더 데이터) |
| A·B 이송일·센터 | `transfer_date`, `logistics_center` | 입고 플랜트·저장위치(매핑 필요) |
| I:X 계산 열 | DB 뷰 또는 조회 시 계산 | — |

**모델 코드 ↔ SAP 자재 번호 매핑표가 필요합니다.** 인보이스에는 제조사 모델명이 오므로, 웹 시스템에서 매핑 테이블을 관리해야 합니다.

## 7. 도입 전 확인 목록

- [ ] SAP 제품·버전과 웹 시스템의 기존 연동 방식(OData / RFC / 미들웨어)
- [ ] PO 품목·잔량 조회 API를 웹 시스템이 이미 갖고 있는지
- [ ] 모델 코드 ↔ 자재 번호 매핑 관리 주체
- [ ] 인보이스 파싱 서비스 배포 위치(웹 시스템 내부 / 별도 서버)와 언어 정책(Python 허용 여부)
- [ ] 사용자 승인 단계와 권한
- [ ] 다른 제조사 양식 지원 범위(양식별 파서 추가 구조)
