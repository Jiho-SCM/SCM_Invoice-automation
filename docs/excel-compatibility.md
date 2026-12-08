# 엑셀 보존 범위 (openpyxl)

이 프로그램은 Excel 없이 `openpyxl`로 SCM 파일을 읽고 씁니다. Windows·Excel이 없어도 동작하는 대신, openpyxl이 지원하지 않는 요소는 저장할 때 사라질 수 있습니다. 운영 SCM 사본으로 확인한 결과는 다음과 같습니다.

| 요소 | 결과 | 처리 |
|---|---|---|
| VBA 매크로(`vbaProject.bin`) | **바이트 단위 동일** | `.xlsm`은 `keep_vba=True`로 열고, 저장 파일에 매크로와 매크로 형식이 없으면 원본과 교체하지 않음 |
| 시트·통합 문서 코드 이름 | 유지 | VBA와 시트 연결 유지 |
| 동적 배열 수식(`UNIQUE`, `LET`/`XLOOKUP` 등) | openpyxl은 고정 크기 구형 배열로 바꿈 | 저장 전에 원본의 동적 배열 표시(`cm` 속성, `metadata.xml`)를 읽어 두고, 저장 후 되돌려 넣음. 하나라도 못 찾으면 교체 중단 |
| 수식 | 유지 | 계산값은 비어 있음 → 저장 시 `fullCalcOnLoad`·`forceFullCalc`를 켜서 Excel이 다시 계산 |
| 조건부 서식(기본) | 유지 | — |
| 조건부 서식 확장(x14) | **삭제됨** | 경고(`Conditional Formatting extension is not supported`)가 나오면 해당 서식이 사라진 것 |
| 피벗 테이블·캐시 | 유지 | Excel에서 새로 고침 |
| 메모 | 내용 유지, 상자 크기·서식은 기본값 | — |
| 프린터 설정(`printerSettings*.bin`) | 삭제됨 | 기본 페이지 설정(용지·여백)은 유지 |
| 계산 체인(`calcChain.xml`) | 삭제됨 | Excel이 다시 만듦 |
| 웹 추가 기능 연결(`webextensions`) | 삭제됨 | — |
| 표(Table) 범위 | 새 행으로 늘어나지 않음 | 경고만 출력 |
| 자동 필터 범위 | 마지막 데이터 행에서 끝나면 새 행까지 확장 | — |

## 매크로가 있는 SCM을 쓸 때

- 파일을 열 때 매크로가 수식 결과를 읽는다면(예: 캐시 생성), 계산이 끝난 뒤에 읽도록 `Workbook_Open`에서 `Application.Calculate`를 먼저 호출하세요. openpyxl로 저장한 파일은 계산값이 비어 있기 때문입니다.

## 근본 해결

Excel 고유 기능을 모두 보존하려면 Excel을 직접 조작하는 방식(pywin32/xlwings)이나, 데이터를 엑셀이 아닌 DB에 두는 방식이 필요합니다. 이 저장소의 목표는 후자입니다([system-integration.md](system-integration.md)).
