# 수입 인보이스 → SCM 자동 입력 (Invoice-to-SCM Automation)

**제조사가 보내는 수입 인보이스를 폴더에 넣기만 하면, 물류 관리 엑셀(SCM)에 컨테이너·모델·수량·주문번호가 자동으로 입력되는 프로그램입니다.**

![인보이스 1건 처리, 3분에서 10초로](docs/img/before_after.png)

| 항목 | 내용 |
|---|---|
| 처리량 | 월 약 100건 |
| 핵심 성과 | 인보이스 1건 입력 **3분 → 10초 이하** (월 약 5시간 → 17분 이하), 입력 오류 **월 2회 → 0회** |
| 안전장치 | 이미 입력한 인보이스는 건너뜀, 주문번호가 애매하면 입력하지 않고 멈춤, 저장 전 자동 백업 |
| 다음 목표 | 사내 웹 수입물류 시스템·SAP ERP 연동 |
| 기술 | Python, openpyxl, pytest |

> 이 저장소에는 회사 데이터가 없습니다. 테스트는 실행할 때 만드는 가짜 인보이스로 합니다.

---

> **이 저장소의 목적**
> 엑셀 업무를 편하게 만드는 데서 끝내지 않습니다. **SAP ERP와 API로 연동되는 사내 웹 기반 수입물류 업무 시스템**에 이 기능을 도입하는 것이 목표입니다.
> 지금 버전은 실제 업무 데이터로 규칙을 검증하는 **1단계(엑셀 기반 PoC)**입니다. 검증된 업무 규칙(추출·PO 배정·중복 방지·B/L 연결)을 웹 시스템의 서비스로 옮기는 계획은 [docs/system-integration.md](docs/system-integration.md)에 정리했습니다.

---

## 1. 무엇을 하나요

| 단계 | 내용 |
|---|---|
| 감지 | `인보이스 모음` 폴더를 감시하다가 새 XLSM이 들어오면 복사가 끝날 때까지 기다린 뒤 처리 |
| 추출 | PL 시트(컨테이너·모델·수량), Inv. 시트(Invoice No.·PO·모델·수량)에서 데이터 추출 |
| PO 배정 | 모델 하나에 PO가 여러 개면 PL F열 PO → 수량 조합 순으로 PO를 정함. 정확히 맞지 않으면 입력하지 않고 멈춤 |
| 중복 방지 | SCM에 같은 Invoice No.가 있으면 그 인보이스 전체를 건너뜀 |
| 입력 | `이송 정보` 시트 마지막 행 아래에 추가하고, 수식(I:X)·서식·테두리를 윗행 기준으로 복사 |
| B/L 연결 | `신고 계획` 시트의 Invoice No. → B/L No.로 `이송 정보` C열 갱신 |
| 보호 | 저장 전 백업, 임시 파일 저장 후 교체, 매크로·동적 배열 수식 보존, 동시 실행 잠금 |

업무 규칙 전체는 [docs/business-rules.md](docs/business-rules.md)에 있습니다.

## 2. 처리 흐름

```mermaid
flowchart TD
    A[인보이스 XLSM 투입] --> B[invoice_watcher.py<br/>신규·변경 파일 감지<br/>복사 완료 확인]
    B --> C[invoice_auto.py --invoice 파일]
    C --> D[추출<br/>PL·Inv. 시트]
    D --> E[PO 배정<br/>PL F열 → 수량 조합]
    E --> F{SCM에 같은<br/>Invoice No.?}
    F -- 있음 --> G[신규 입력 건너뜀]
    F -- 없음 --> H[이송 정보 행 추가<br/>수식·서식 복사]
    G --> I[B/L 갱신<br/>신고 계획 G→H]
    H --> I
    I --> J{변경 있음?}
    J -- 없음 --> K[저장하지 않음]
    J -- 있음 --> L[백업 → 임시 저장 → 검증 → 교체]
    L --> M[결과 로그]
    K --> M
```

## 3. 구성

```text
src/
  invoice_auto.py      인보이스 추출 + SCM 입력 (1회 실행)
  invoice_watcher.py   폴더 감시 + 재시도 + 처리 기록 (상주 실행)
tests/                 가짜 데이터로 만드는 단위 테스트
docs/
  business-rules.md        추출·PO 배정·중복·B/L 규칙
  system-integration.md    사내 웹 시스템·SAP ERP 도입 설계
  operations.md            운영(로그·종료 코드·재시도·백업·잠금)
  excel-compatibility.md   openpyxl 사용 시 엑셀 보존 범위와 한계
CHANGELOG.md
```

## 4. 실행 환경

- Windows 10/11, Python 3.12 이상(운영: 3.14), `openpyxl` 3.1
- SCM 통합 파일: 매크로 포함 `.xlsm`

```bash
pip install -r requirements.txt
```

### 폴더 구조 (운영 PC 기준)

```text
바탕화면
├─ 인보이스 모음/                     ← 인보이스 XLSM을 넣는 곳 (감시 대상)
└─ 컨테이너 이송/
   ├─ SCM_수입상품_일정(MMDD).xlsm    ← SCM 통합 파일 (정확히 1개)
   ├─ SCM_자동백업/                   ← 저장 전 자동 백업 (최근 30개)
   └─ <코드 폴더>/
      ├─ invoice_auto.py
      └─ invoice_watcher.py           ← 두 파일은 같은 폴더에 둡니다
```

경로와 시트 이름은 `src/invoice_auto.py` 위쪽의 설정값(`INVOICE_FOLDER`, `SCM_FOLDER`, `SCM_FILE_PREFIX`, 시트 이름 등)에서 바꿉니다.

### 실행

```bash
# 상주 감시 (운영 방식)
python src/invoice_watcher.py

# 인보이스 1건만 처리
python src/invoice_auto.py --invoice "C:\...\인보이스 모음\파일.xlsm"

# 폴더 전체 처리
python src/invoice_auto.py
```

종료 코드: `0` 성공, `1` 오류, `3` SCM이 Excel 등에서 열려 있음(감시 프로그램이 대기 후 자동 재시도). 자세한 내용은 [docs/operations.md](docs/operations.md)에 있습니다.

## 5. 테스트

실제 인보이스·SCM 파일은 저장소에 넣지 않습니다. 테스트는 실행할 때 가짜 인보이스를 만들어 씁니다.

```bash
pip install pytest
pytest
```

| 범위 | 테스트 방식 |
|---|---|
| 모델 코드·컨테이너·PO·수량 정규화, PO 배정(유일·여러 조합·불가·합계 불일치) | 단위 테스트 |
| 인보이스 추출(머리글 위 주소 행 무시, 같은 PO 여러 줄 합산) | 가짜 인보이스 |
| B/L 갱신(원래 값 유지, 충돌 시 중단, 수식 행 제외) | 메모리 워크북 |
| 실제 SCM 입력·저장·매크로·동적 배열 보존 | 운영 데이터 사본으로 별도 검증(저장소 미포함) |

## 6. 알려진 한계

- **엑셀 파일 형식에 의존합니다.** 인보이스는 특정 제조사의 PL/Inv. 양식을 전제로 합니다. 다른 제조사 양식은 수기 입력 대상입니다.
- **openpyxl은 수식을 계산하지 않습니다.** 저장한 SCM의 수식 계산값은 비어 있고, Excel이 열 때 다시 계산합니다. 보존 범위는 [docs/excel-compatibility.md](docs/excel-compatibility.md)에 정리했습니다.
- **파일을 공유 저장소처럼 씁니다.** 동시 쓰기는 잠금 파일로 막지만, 근본 해결은 웹 시스템의 DB·트랜잭션으로 옮기는 것입니다. 이것이 2단계 목표입니다.

## 7. 성과

| 지표 | 도입 전 | 도입 후 |
|---|---|---|
| 인보이스 1건 입력 시간 | 3분 | 10초 이하 (결과 확인만) |
| 월 입력 시간 (약 100건) | 약 5시간 | 17분 이하 |
| 입력 오류 | 월 2회 | 0회 |

## 8. 로드맵

| 단계 | 내용 | 상태 |
|---|---|---|
| 1 | 엑셀 기반 PoC: 업무 규칙을 실제 데이터로 검증 | 운영 중 |
| 2 | 업무 규칙을 엑셀과 분리한 순수 모듈로 정리(입력·출력 어댑터 분리), 테스트 확대 | 계획 |
| 3 | 사내 웹 수입물류 시스템에 인보이스 업로드 API로 탑재, 결과를 DB에 저장 | 계획 |
| 4 | SAP ERP와 PO·입고 정보 검증/연동(API) | 계획 |

자세한 내용은 [docs/system-integration.md](docs/system-integration.md)를 참고하세요.
