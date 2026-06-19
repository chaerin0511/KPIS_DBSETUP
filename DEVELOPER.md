# DB 업데이트 시스템 — 개발자 문서

## 목차
1. [프로젝트 개요](#1-프로젝트-개요)
2. [기술 스택 및 의존성](#2-기술-스택-및-의존성)
3. [파일 구성](#3-파일-구성)
4. [실행 방법](#4-실행-방법)
5. [아키텍처](#5-아키텍처)
6. [모듈 상세](#6-모듈-상세)
   - [main.py](#mainpy)
   - [file_parser.py](#file_parserpy)
   - [db_handler.py](#db_handlerpy)
7. [데이터 흐름](#7-데이터-흐름)
8. [설정 파일](#8-설정-파일)
9. [로깅](#9-로깅)
10. [UPSERT 핵심 로직](#10-upsert-핵심-로직)
11. [UI 스레드 안전성](#11-ui-스레드-안전성)
12. [오류 처리 정책](#12-오류-처리-정책)
13. [확장 포인트](#13-확장-포인트)
14. [알려진 제약사항](#14-알려진-제약사항)

---

## 1. 프로젝트 개요

xlsx / xls / csv / txt 파일을 읽어 MSSQL 테이블에 UPSERT하는 Windows 데스크톱 애플리케이션.  
비개발자도 GUI 조작만으로 DB 데이터를 정기 갱신할 수 있도록 설계됐다.

**주요 기능**
- 파일 컬럼명을 DB 컬럼명으로 재매핑
- PK 선택 기반 INSERT / UPDATE / SKIP 자동 판단
- Dry Run으로 실제 반영 전 건수 미리 확인
- 처리 중 ■ 중지 (배치 단위 롤백 보장)
- 오류 행만 엑셀로 추출
- ODBC Driver 17 자동 설치

---

## 2. 기술 스택 및 의존성

| 패키지 | 용도 |
|---|---|
| `tkinter` (stdlib) | GUI |
| `pandas` | 파일 파싱, DataFrame 처리 |
| `pyodbc` | MSSQL 연결 |
| `openpyxl` | xlsx 읽기/쓰기 (pandas 백엔드) |
| `xlrd` | xls 읽기 (pandas 백엔드) |

Python 3.10 이상 필요 (Union type hint `X | Y` 사용).

설치:
```
pip install pandas pyodbc openpyxl xlrd
```

---

## 3. 파일 구성

```
dbsetup/
├── main.py            # GUI 진입점
├── file_parser.py     # 파일 읽기 및 정제
├── db_handler.py      # MSSQL UPSERT 처리
├── db_config.json     # DB 접속 정보 (런타임 생성)
├── create_db_table.sql  # 수동 테이블 생성 참고용 SQL
├── CLAUDE.md          # 프로젝트 AI 지시사항
├── DEVELOPER.md       # 이 문서
└── logs/              # 실행마다 upload_YYYYMMDD_HHMMSS.log 생성
```

---

## 4. 실행 방법

```bash
python main.py
```

앱 시작 시 ODBC Driver 17 설치 여부를 확인하고, 없으면 자동 다운로드·설치를 제안한다.

---

## 5. 아키텍처

```
┌────────────────────────────────────────────────────────┐
│                      main.py (App)                     │
│                                                        │
│  UI 스레드 (tkinter mainloop)                           │
│  ┌──────────────┐     ┌────────────────────────────┐   │
│  │  왼쪽 패널    │     │       오른쪽 패널            │   │
│  │  - DB 설정   │     │  - 파일 미리보기             │   │
│  │  - 파일 선택 │     │  - 진행률 바                 │   │
│  │  - PK 선택   │     │  - 결과 요약                 │   │
│  │  - 컬럼 매핑 │     │  - 컬러 로그 뷰어            │   │
│  └──────────────┘     └────────────────────────────┘   │
│                                                        │
│  Worker 스레드 (daemon=True)                            │
│  └─ ensure_database → ensure_table → ensure_columns    │
│     → upsert_dataframe                                 │
│     → self.after(0, callback)  ← UI 콜백               │
└────────────────────────────────────────────────────────┘
         │                          │
         ▼                          ▼
   file_parser.py              db_handler.py
   parse_file()                upsert_dataframe()
   _clean()                    _fetch_existing()
                                _insert_row()
                                _update_row()
```

---

## 6. 모듈 상세

### main.py

#### 클래스: `App(tk.Tk)`

앱 전체 상태를 관리하는 메인 클래스.

| 속성 | 타입 | 설명 |
|---|---|---|
| `self.df` | `pd.DataFrame \| None` | 로드된 파일 데이터 |
| `self._current_file_path` | `str` | 현재 파일 경로 |
| `self.conn_str` | `str` | 연결 테스트 성공 후 저장된 연결 문자열 |
| `self.logger` | `logging.Logger \| None` | 실행 시 생성되는 로거 |
| `self._running` | `bool` | 실행 중 여부 (버튼 중복 실행 방지) |
| `self._last_result` | `UpsertResult \| None` | 마지막 실행 결과 (오류 행 저장용) |
| `self._stop_event` | `threading.Event` | 중지 신호 |
| `self._pk_vars` | `dict[str, BooleanVar]` | 파일 컬럼명 → PK 체크 상태 |
| `self._map_entries` | `dict[str, ttk.Entry]` | 파일 컬럼명 → 매핑 입력란 |

#### 주요 메서드

| 메서드 | 설명 |
|---|---|
| `_build_ui()` | 전체 레이아웃 구성 (PanedWindow 좌/우 분할) |
| `_build_left(parent)` | 4개 설정 그룹 + 실행 버튼 |
| `_build_right(parent)` | 미리보기 트리뷰, 진행률, 로그 |
| `_refresh_column_widgets()` | 파일 로드 후 PK 체크박스·매핑 입력란 동적 재생성 |
| `_get_mapped_df()` | 매핑 적용 후 DataFrame 반환 |
| `_get_pk_columns()` | 체크된 PK 컬럼을 매핑 후 이름으로 반환 |
| `_validate_inputs()` | 실행 전 유효성 검사 (파일·테이블·PK·서버·시작 행) |
| `_dry_run()` / `_run()` | Worker 스레드 시작 |
| `_on_progress(cur, total)` | 진행률 콜백 (Worker → UI) |
| `_on_log(msg)` | 로그 콜백 (Worker → UI) |
| `_request_stop()` | `_stop_event.set()` 으로 중지 신호 전달 |

#### 모듈 수준 함수

| 함수 | 설명 |
|---|---|
| `ensure_odbc_driver()` | ODBC Driver 17 설치 여부 확인·자동 설치 |
| `load_config()` | `db_config.json` 불러오기 |
| `save_config(cfg)` | `db_config.json` 저장 |
| `setup_logger()` | 타임스탬프 로그 파일 생성, Logger 반환 |

---

### file_parser.py

파일 I/O만 담당. pandas 의존. DB나 UI와 결합 없음.

#### 공개 API

```python
get_excel_sheets(file_path: str) -> list[str]
```
xlsx/xls 시트 목록 반환. 시트 선택 콤보박스 데이터 소스.

```python
parse_file(file_path: str, sheet_name: str | None = None) -> pd.DataFrame
```
파일을 읽어 정제된 DataFrame 반환.  
내부적으로 `_read_csv_auto`, `_read_txt_auto`, `pd.read_excel` 중 하나를 선택하고, 마지막에 `_clean()` 적용.

```python
get_preview(df: pd.DataFrame, rows: int = 5) -> pd.DataFrame
```
상위 N행 반환.

#### 인코딩·구분자 자동 감지 전략

| 파일 | 인코딩 시도 순서 | 구분자 시도 순서 |
|---|---|---|
| CSV | utf-8-sig → utf-8 → cp949 → euc-kr | 기본 쉼표, 실패 시 탭 |
| TXT | utf-8-sig → utf-8 → cp949 → euc-kr | 파이프(`\|`) → 탭 → 쉼표 |

TXT는 파싱 결과 컬럼 수가 3개 미만이면 해당 구분자를 유효하지 않다고 판단하고 다음 구분자를 시도한다.

#### `_clean()` 정제 과정

1. 컬럼명 앞뒤 공백 제거
2. 완전히 빈 행 / 열 제거 (`dropna(how="all")`)
3. 모든 문자열 셀 `str.strip()`
4. `"nan"` 문자열 → `None`
5. 빈 문자열 `""` → `None` (DB에 NULL로 저장)

---

### db_handler.py

MSSQL 연결과 UPSERT 처리만 담당. UI 의존 없음.

#### 연결 관련 함수

```python
build_connection_string(server, database, username, password, use_windows_auth) -> str
```
- `TrustServerCertificate=yes;Encrypt=no;` 고정
- Windows 인증 시 `Trusted_Connection=yes;`, SQL 인증 시 `UID=...;PWD=...;`

```python
test_connection(conn_str) -> tuple[bool, str]
```
1. 지정 DB로 연결 시도
2. 실패 시 `master`로 서버 존재 여부만 확인
3. 서버만 연결돼도 `True` 반환 (DB는 실행 시 자동 생성)

```python
ensure_database(server, db_name, username, password, use_windows_auth)
ensure_table(conn_str, table_name, columns, pk_columns)
ensure_columns(conn_str, table_name, columns)
get_table_columns(conn_str, table_name) -> list[str]
```

`ensure_table` 은 테이블이 없을 때만 생성하며, 모든 컬럼을 `NVARCHAR(500)` 으로 선언하고 PK 제약을 건다.  
`ensure_columns` 은 파일에 있지만 DB에 없는 컬럼만 `ALTER TABLE ... ADD` 로 추가한다.

#### `UpsertResult` 클래스

```python
result.inserted   # INSERT 건수
result.updated    # UPDATE 건수
result.skipped    # SKIP 건수
result.errors     # [{"row": int, "reason": str, "data": dict}]
result.total      # 합계
result.summary()  # 요약 문자열
```

---

## 7. 데이터 흐름

```
파일 선택
  └─ file_parser.parse_file()
       └─ DataFrame (정제 완료)
            └─ UI: 미리보기, PK 체크박스, 컬럼 매핑 위젯 생성

실행 버튼 클릭
  └─ _validate_inputs()
       └─ _get_mapped_df()   : 컬럼명 변환
       └─ df.iloc[start-1:]  : 시작 행 슬라이싱
       └─ _get_pk_columns()  : PK 컬럼명 (매핑 후)

Worker 스레드
  ├─ ensure_database()  : DB 없으면 CREATE DATABASE
  ├─ ensure_table()     : 테이블 없으면 CREATE TABLE
  ├─ ensure_columns()   : 누락 컬럼 ALTER TABLE ADD
  └─ upsert_dataframe()
       ├─ 500행 배치 단위로 _fetch_existing() 호출
       └─ 행마다 INSERT / UPDATE / SKIP 판단
            └─ 배치 완료 시 commit()

완료 후 self.after(0, callback) 으로 UI 업데이트
```

---

## 8. 설정 파일

### `db_config.json`

```json
{
  "server": "localhost\\SQLEXPRESS",
  "database": "MyDB",
  "username": "sa",
  "password": "password",
  "win_auth": false,
  "table": "TargetTable"
}
```

- 앱 시작 시 자동 로드, UI 입력란에 채워짐
- "설정 저장" 버튼 클릭 시 덮어씀
- 비밀번호가 평문 저장됨 — 운영 환경에서는 Windows 자격증명 관리자 등으로 대체 고려

---

## 9. 로깅

```
logs/
└── upload_20240615_143022.log
```

- 실행(Dry Run 포함)마다 새 파일 생성
- 포맷: `HH:MM:SS  [INSERT/UPDATE/SKIP/ERROR] 행 N: ...`
- `logging.DEBUG` 레벨로 저장
- "로그 파일 열기" 버튼으로 직접 열기 가능

---

## 10. UPSERT 핵심 로직

### 배치 처리 흐름

```
for batch in df[0:500], df[500:1000], ...:
    existing = _fetch_existing(cursor, batch)   # 배치 PK를 DB에서 일괄 조회
    for row in batch:
        pk_key = (row[pk1], row[pk2], ...)
        if pk_key not in existing:
            INSERT
        elif _is_changed(row, existing[pk_key]):
            UPDATE
        else:
            SKIP
    commit()   # 배치 단위 커밋
```

### NULL PK 처리

`= NULL` 은 SQL에서 항상 FALSE이므로 `_fetch_existing` 에서 `IS NULL` 로 처리:

```python
if val is None:
    where_parts.append(f"[{col}] IS NULL")
else:
    where_parts.append(f"[{col}] = ?")
```

### 변경 감지 (`_is_changed`)

파일 값과 DB 값을 `_normalize()` 로 문자열 정규화 후 비교:
- `None` / `NaN` / `float NaN` → 빈 문자열 `""`
- `str(val).strip()`

타입 불일치 없이 항상 문자열 비교가 이루어지므로 DB 컬럼 타입이 달라도 안전하다.

### Dry Run

`dry_run=True` 이면 INSERT/UPDATE SQL을 실행하지 않고 건수만 집계.  
배치 루프 종료 후 `conn.rollback()` 을 명시적으로 호출해 혹시 모를 부작용을 차단.

---

## 11. UI 스레드 안전성

tkinter는 멀티스레드에서 UI 위젯을 직접 조작하면 크래시가 발생한다.  
모든 UI 업데이트는 Worker 스레드에서 `self.after(0, lambda: ...)` 를 통해 메인 스레드 이벤트 루프에 위임한다.

```python
# Worker 스레드 내부
self.after(0, lambda: self._append_log(msg, "INFO"))
self.after(0, lambda: self._on_done(result))
```

`progress_callback` / `log_callback` 도 내부에서 `self.after(0, ...)` 를 래핑하므로 `db_handler` 에서 직접 호출해도 안전하다.

---

## 12. 오류 처리 정책

| 수준 | 처리 방식 |
|---|---|
| 파일 파싱 오류 | `messagebox.showerror` 후 로드 중단 |
| 유효성 검사 실패 | `messagebox.showwarning` 후 실행 중단 |
| 개별 행 DB 오류 | `result.errors` 에 누적, 나머지 행 계속 처리 |
| 배치 수준 치명 오류 | `conn.rollback()` 후 `_on_error` 콜백으로 전달, 전체 중단 |
| ODBC 에러 | `_friendly_error()` 로 한글 메시지 변환 후 표시 |

오류 행은 실행 완료 후 "오류 행 엑셀 저장" 버튼으로 추출 가능.  
컬럼 구성: `행 번호`, `오류 사유`, 원본 데이터 컬럼들.

---

## 13. 확장 포인트

### 새 파일 형식 추가
`file_parser.py`에서 `SUPPORTED_EXTENSIONS` 에 확장자를 추가하고 `parse_file()` 분기에 파서를 추가.

### 컬럼 타입 지정 기능
현재 `ensure_table` / `ensure_columns` 는 모두 `NVARCHAR(500)` 고정.  
UI에서 컬럼별 타입을 선택할 수 있게 하고 해당 함수에 `column_types: dict[str, str]` 파라미터를 추가하면 된다.

### `update_columns` 활용
`upsert_dataframe` 의 `update_columns` 파라미터로 UPDATE 시 갱신할 컬럼을 제한할 수 있다.  
현재 UI에는 노출되지 않으나 내부 API는 준비돼 있다.

### 배치 크기 조정
`upsert_dataframe(batch_size=500)` 기본값. 대용량 처리 시 낮추면 메모리 사용량을 줄일 수 있다.

---

## 14. 알려진 제약사항

- **모든 DB 컬럼은 `NVARCHAR(500)` 으로 생성됨** — 숫자, 날짜 타입이 필요하면 테이블을 수동으로 미리 생성해야 함
- **앱 선택 PK ↔ DB PK 제약 불일치** 시 INSERT 시도 중 `PK 중복 오류` 발생 — `create_db_table.sql` 로 테이블을 직접 생성하고 쓸 것
- **비밀번호 평문 저장** (`db_config.json`) — 공유 PC 환경에서는 주의
- **xlsx 다중 시트** 에서 시트 변경 시 PK / 컬럼 매핑 위젯이 초기화됨 — 시트 변경 후 다시 설정 필요
- **중지 시 해당 배치(최대 500행)는 이미 커밋됨** — 이전 배치 롤백 불가. 시작 행 기능으로 이어서 업로드 가능
