# Excel to JSONL 변환기

Excel 파일을 RAGaaS 메타데이터 필드를 포함한 JSONL 형식으로 변환하는 CLI 도구입니다.

## 기능

- `win32com.client.DispatchEx`를 사용하여 Excel 파일의 첫 번째 시트 읽기
- 데이터를 JSONL 형식으로 변환
- RAGaaS 필수 메타데이터 필드 추가:
  - `doc_id`: 문서 ID (자동 생성된 UUID 또는 사용자 지정)
  - `title`: 문서 제목
  - `permission_groups`: 권한 그룹 목록
  - `created_time`: 생성 타임스탬프 (ISO 형식)
- Excel 시트의 각 행이 별도의 JSONL 항목으로 변환됨

## 요구사항

- Python 3.6 이상
- Windows OS (`win32com` 필요)
- Microsoft Excel 설치 필요

## 설치

```bash
pip install -r requirements.txt
```

## 사용법

### 기본 사용법

Excel 파일을 JSONL로 변환:

```bash
python excel2jsonl.py input.xlsx
```

같은 디렉토리에 `input.jsonl` 파일이 생성됩니다.

### 출력 파일 지정

```bash
python excel2jsonl.py input.xlsx -o output.jsonl
```

### 사용자 지정 메타데이터 사용

```bash
python excel2jsonl.py input.xlsx -t "4분기 매출 보고서" -p "sales,finance,management"
```

### 전체 옵션 사용

```bash
python excel2jsonl.py input.xlsx \
  -o output.jsonl \
  -t "월간 매출 보고서" \
  -p "sales,finance" \
  -d "report-2025-01" \
  -c "2025-01-15T10:00:00"
```

## 명령줄 옵션

```
필수 인자:
  excel_file            변환할 Excel 파일 경로

선택 인자:
  -h, --help            도움말 메시지 표시 후 종료
  -o OUTPUT, --output OUTPUT
                        출력 JSONL 파일 경로 (기본값: 입력 파일과 같은 이름에 .jsonl 확장자)
  -d DOC_ID, --doc-id DOC_ID
                        문서 ID (기본값: 자동 생성된 UUID)
  -t TITLE, --title TITLE
                        문서 제목 (기본값: 확장자를 제외한 Excel 파일명)
  -p PERMISSION_GROUPS, --permission-groups PERMISSION_GROUPS
                        권한 그룹 (쉼표로 구분)
  -c CREATED_TIME, --created-time CREATED_TIME
                        생성 시간 (ISO 형식, 기본값: 현재 시간)
```

## 출력 형식

JSONL 파일의 각 줄은 Excel 시트의 한 행을 나타냅니다:

```json
{"doc_id": "uuid_row_1", "title": "예제", "permission_groups": ["sales", "finance"], "created_time": "2025-11-16T12:00:00", "data": {"Column1": "value1", "Column2": "value2"}}
{"doc_id": "uuid_row_2", "title": "예제", "permission_groups": ["sales", "finance"], "created_time": "2025-11-16T12:00:00", "data": {"Column1": "value3", "Column2": "value4"}}
```

### 출력 구조

- `doc_id`: 각 행의 고유 식별자 (형식: `{기본_doc_id}_row_{행_번호}`)
- `title`: 문서 제목 (모든 행에서 공유)
- `permission_groups`: 권한 그룹 이름 배열
- `created_time`: ISO 8601 형식의 타임스탬프
- `data`: 열 헤더를 키로 사용하는 실제 행 데이터를 포함하는 객체

## 예제

다음과 같은 내용을 가진 `sales.xlsx` Excel 파일:

| Product | Price | Quantity |
|---------|-------|----------|
| Apple   | 1.50  | 100      |
| Banana  | 0.75  | 200      |

다음 명령 실행:

```bash
python excel2jsonl.py sales.xlsx -t "매출 데이터" -p "sales,inventory"
```

`sales.jsonl` 생성:

```json
{"doc_id": "abc123_row_1", "title": "매출 데이터", "permission_groups": ["sales", "inventory"], "created_time": "2025-11-16T12:00:00.000000", "data": {"Product": "Apple", "Price": 1.5, "Quantity": 100}}
{"doc_id": "abc123_row_2", "title": "매출 데이터", "permission_groups": ["sales", "inventory"], "created_time": "2025-11-16T12:00:00.000000", "data": {"Product": "Banana", "Price": 0.75, "Quantity": 200}}
```

## 참고사항

- Excel 파일의 첫 번째 시트만 처리됩니다
- 첫 번째 행은 헤더로 처리됩니다
- 빈 행은 건너뜁니다
- Excel 날짜/시간 값은 자동으로 ISO 형식으로 변환됩니다
- 이 도구는 기존 Excel 인스턴스와의 충돌을 피하기 위해 `DispatchEx`를 사용합니다

## 라이선스

MIT
