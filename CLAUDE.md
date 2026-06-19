# DB 업데이트 시스템

파일(xlsx/xls/csv/txt)을 읽어 MSSQL 테이블에 UPSERT하는 tkinter 데스크톱 앱.

## 파일 구성

| 파일 | 역할 |
|---|---|
| `main.py` | GUI 진입점, UI 구성, 실행 흐름 제어 |
| `file_parser.py` | 파일 읽기 및 데이터 정제 |
| `db_handler.py` | MSSQL 연결 및 UPSERT 처리 |
| `db_config.json` | DB 접속 정보 저장 (서버/DB/계정/테이블) |
| `create_db_table.sql` | Drug 테이블 수동 생성용 SQL (앱과 무관) |
| `logs/` | 실행마다 타임스탬프 로그 파일 생성 |

---

## main.py

### 앱 시작 시
1. ODBC Driver 17 설치 여부 확인 → 없으면 자동 다운로드·설치 (UAC 권한 요청)
2. `db_config.json` 불러와서 UI 입력란에 자동 채움
3. tkinter 윈도우 빌드

### UI 구조 (좌/우 분할)

**왼쪽 패널**
- ① DB 연결 설정 — 서버/DB/계정 입력, Windows 인증 토글, 연결 테스트, 설정 저장
- ② 파일 업로드 — xlsx/xls/csv/txt 선택, xlsx 다중시트면 시트 선택 콤보 표시
- ③ 업로드 설정 — 테이블명, 시작 행(기본 1), PK 컬럼 체크박스 (파일 로드 후 동적 생성)
- ④ 컬럼 매핑 — `파일컬럼명 → DB컬럼명` 입력 (기본값은 파일 컬럼명 그대로)
- 미리보기(Dry Run) / 실행 버튼

**오른쪽 패널**
- 파일 상위 5행 미리보기 테이블
- 진행률 바 + ■ 중지 버튼 (실행 중 활성화)
- 결과 요약 (INSERT/UPDATE/SKIP/오류 건수)
- 컬러 로그 뷰어 (INSERT=초록, UPDATE=주황, SKIP=회색, ERROR=빨강)
- 로그 파일 열기 / 오류 행 엑셀 저장 버튼

### 파일 로드 흐름
```
파일 선택
  → file_parser.parse_file() 로 DataFrame 변환
  → 미리보기 테이블 갱신
  → PK 체크박스 + 컬럼 매핑 위젯 동적 생성
```

### 실행 흐름 (Dry Run / 실제 실행 공통)
```
유효성 검사 (파일·테이블명·PK 체크 여부·서버주소·시작 행)
  → 컬럼 매핑 적용한 DataFrame 생성 (_get_mapped_df)
  → 시작 행 기준으로 df 슬라이싱 (df.iloc[start_row-1:])
  → PK 컬럼도 매핑 후 이름으로 변환 (_get_pk_columns)
  → 별도 스레드에서:
      1. ensure_database  — DB 없으면 자동 생성
      2. ensure_table     — 테이블 없으면 자동 생성
      3. ensure_columns   — DB에 없는 컬럼 자동 추가 (ALTER TABLE)
      4. upsert_dataframe — 행마다 INSERT/UPDATE/SKIP 처리
  → 결과를 UI 스레드로 콜백 전달 (self.after() 사용)
```

- Dry Run은 `dry_run=True`로 넘겨서 실제 DB 쓰기 없이 건수만 집계
- 중지 버튼은 `threading.Event`로 구현, 행 단위로 체크해서 즉시 정지
- DB 작업은 별도 스레드, UI 업데이트는 `self.after(0, lambda: ...)` 로 메인 스레드 위임

---

## file_parser.py

### `parse_file()`
진입점. 확장자 확인 후 적절한 파서 호출, 마지막에 `_clean()` 적용해서 반환.

### `get_excel_sheets()`
xlsx/xls의 시트 목록만 반환. 시트 선택 콤보박스 채울 때 사용.

### `_read_csv_auto()`
인코딩을 `utf-8-sig → utf-8 → cp949 → euc-kr` 순서로 시도.
읽었는데 컬럼이 1개면 구분자가 잘못된 거라 판단하고 탭으로 재시도.

### `_read_txt_auto()`
동일한 인코딩 순서로 파이프(`|`) → 탭 → 쉼표 순서로 구분자 자동 감지.
`on_bad_lines="skip"` 으로 불량 행 건너뜀. 컬럼 수 3개 이상이어야 유효로 판단.

### `_clean()`
공통 데이터 정제:
1. 컬럼명 앞뒤 공백 제거
2. 완전히 빈 행/열 제거
3. 모든 셀 값 앞뒤 공백 제거
4. `"nan"` 문자열 → `None`
5. 빈 문자열 `""` → `None` (DB에 NULL로 들어가게)

### `get_preview()`
상위 5행만 잘라서 반환. UI 미리보기 테이블용.

---

## db_handler.py

### 연결 관련
- `build_connection_string()` — Windows 인증 또는 SQL 인증 연결 문자열 생성. `TrustServerCertificate=yes;Encrypt=no;` 고정
- `test_connection()` — 지정 DB 연결 시도, 실패 시 `master`로 서버 존재 여부만 확인
- `ensure_database()` — DB 없으면 `master` 접속 후 자동 생성
- `ensure_table()` — 테이블 없으면 모든 컬럼 `NVARCHAR(500)`으로 자동 생성 (PK 포함)
- `ensure_columns()` — 파일에 있지만 DB에 없는 컬럼을 `ALTER TABLE`로 자동 추가
- `get_table_columns()` — `INFORMATION_SCHEMA.COLUMNS` 조회로 실제 컬럼 목록 반환

### UPSERT 핵심 로직 (`upsert_dataframe`)
500행씩 배치 처리. 배치 완료마다 `commit()` (중간 실패 시 해당 배치만 롤백).

행마다:
- PK가 DB에 없으면 → **INSERT**
- PK가 있고 값이 달라졌으면 → **UPDATE**
- PK가 있고 값이 동일하면 → **SKIP**

`stop_event` 체크를 행 단위로 수행 → 중지 버튼 즉시 반응.

### 내부 헬퍼
- `_fetch_existing()` — 배치의 PK들을 DB에서 조회. NULL PK는 `IS NULL`로 처리 (`= NULL`은 SQL에서 항상 FALSE)
- `_is_changed()` — 파일 값과 DB 값을 문자열로 정규화(`_normalize`)해서 비교
- `_insert_row()` / `_update_row()` — 실제 INSERT/UPDATE SQL 실행
- `_to_db_value()` — None/NaN/빈문자열 → DB NULL 변환
- `_friendly_error()` — pyodbc 에러를 한글 메시지로 변환

### 주의사항
- 앱에서 선택한 PK와 DB 테이블의 실제 PK 제약(`CONSTRAINT`)이 일치해야 함. 불일치 시 INSERT 시도 → PK 중복 에러 발생
- PK 컬럼에 NULL이 있으면 조회는 가능하나 DB PK 제약상 문제 발생 가능
- 배치 단위 커밋이므로 중간 실패 시 이전 배치는 DB에 유지됨. 시작 행 기능으로 이어서 업로드 가능
