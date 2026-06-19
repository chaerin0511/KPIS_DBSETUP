"""
db_handler.py
MSSQL 연결 및 INSERT / UPDATE / SKIP UPSERT 처리 모듈
"""

import pyodbc
import pandas as pd
from typing import Callable


# ── 연결 ─────────────────────────────────────────────────────────────────────

def build_connection_string(server: str, database: str,
                             username: str = "", password: str = "",
                             use_windows_auth: bool = False) -> str:
    driver = "ODBC Driver 17 for SQL Server"
    base = f"DRIVER={{{driver}}};SERVER={server};DATABASE={database};TrustServerCertificate=yes;Encrypt=no;"
    if use_windows_auth:
        return base + "Trusted_Connection=yes;"
    return base + f"UID={username};PWD={password};"


def get_connection(conn_str: str) -> pyodbc.Connection:
    """연결 객체 반환. 실패 시 예외 발생."""
    return pyodbc.connect(conn_str, timeout=10)


def test_connection(conn_str: str) -> tuple[bool, str]:
    """연결 테스트. DB가 없어도 서버 연결 여부만 확인한다."""
    try:
        conn = get_connection(conn_str)
        conn.close()
        return True, "연결 성공"
    except pyodbc.Error:
        pass
    try:
        master_str = conn_str.replace(
            f"DATABASE={_extract_db(conn_str)};", "DATABASE=master;"
        )
        conn = pyodbc.connect(master_str, timeout=10)
        conn.close()
        return True, "서버 연결 성공 (DB는 실행 시 자동 생성됩니다)"
    except pyodbc.Error as e:
        return False, f"연결 실패: {_friendly_error(e)}"


def _extract_db(conn_str: str) -> str:
    for part in conn_str.split(";"):
        if part.strip().upper().startswith("DATABASE="):
            return part.strip().split("=", 1)[1]
    return ""


# def ensure_database(server: str, db_name: str, username: str = "",
#                     password: str = "", use_windows_auth: bool = False):
#     """DB가 없으면 master에 접속해서 생성한다."""
#     master_str = build_connection_string(server, "master", username, password, use_windows_auth)
#     conn = pyodbc.connect(master_str, timeout=10, autocommit=True)
#     try:
#         cursor = conn.cursor()
#         cursor.execute("SELECT COUNT(*) FROM sys.databases WHERE name = ?", (db_name,))
#         if cursor.fetchone()[0] == 0:
#             cursor.execute(f"CREATE DATABASE [{db_name}]")
#     finally:
#         conn.close()


def ensure_table(conn_str: str, table_name: str, columns: list[str], pk_columns: list[str]):
    """테이블이 없으면 생성한다. 컬럼은 모두 NVARCHAR(500), PK 지정."""
    conn = get_connection(conn_str)
    try:
        cursor = conn.cursor()
        cursor.execute(
            "SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_NAME = ?",
            (table_name,)
        )
        if cursor.fetchone()[0] == 0:
            col_defs = []
            for c in columns:
                not_null = " NOT NULL" if c in pk_columns else ""
                col_defs.append(f"[{c}] NVARCHAR(500){not_null}")
            pk_def = f", CONSTRAINT PK_{table_name} PRIMARY KEY ({', '.join(f'[{c}]' for c in pk_columns)})"
            sql = f"CREATE TABLE [{table_name}] ({', '.join(col_defs)}{pk_def})"
            cursor.execute(sql)
            conn.commit()
    finally:
        conn.close()


def ensure_columns(conn_str: str, table_name: str, columns: list[str]):
    """파일에 있지만 DB 테이블에 없는 컬럼을 NVARCHAR(500)으로 추가한다."""
    existing = set(get_table_columns(conn_str, table_name))
    conn = get_connection(conn_str)
    try:
        cursor = conn.cursor()
        for col in columns:
            if col not in existing:
                cursor.execute(f"ALTER TABLE [{table_name}] ADD [{col}] NVARCHAR(500)")
        conn.commit()
    finally:
        conn.close()


def get_table_columns(conn_str: str, table_name: str) -> list[str]:
    """DB 테이블의 실제 컬럼 목록을 반환한다."""
    sql = """
        SELECT COLUMN_NAME
        FROM INFORMATION_SCHEMA.COLUMNS
        WHERE TABLE_NAME = ?
        ORDER BY ORDINAL_POSITION
    """
    conn = get_connection(conn_str)
    try:
        cursor = conn.cursor()
        cursor.execute(sql, (table_name,))
        rows = cursor.fetchall()
        return [r[0] for r in rows]
    finally:
        conn.close()


# ── UPSERT 처리 ───────────────────────────────────────────────────────────────

class UpsertResult:
    """처리 결과 집계"""
    def __init__(self):
        self.inserted = 0
        self.updated = 0
        self.skipped = 0
        self.errors: list[dict] = []   # {"row": int, "reason": str, "data": dict}

    @property
    def total(self):
        return self.inserted + self.updated + self.skipped + len(self.errors)

    def summary(self) -> str:
        return (
            f"총 {self.total}건  |  "
            f"신규 INSERT: {self.inserted}  |  "
            f"변경 UPDATE: {self.updated}  |  "
            f"중복 SKIP: {self.skipped}  |  "
            f"오류: {len(self.errors)}"
        )


def upsert_dataframe(
    conn_str: str,
    table_name: str,
    df: pd.DataFrame,
    pk_columns: list[str],
    progress_callback: Callable[[int, int], None] | None = None,
    log_callback: Callable[[str], None] | None = None,
    batch_size: int = 500,
    dry_run: bool = False,
    update_columns: list[str] | None = None,
    stop_event=None,
) -> UpsertResult:
    """
    DataFrame의 모든 행을 MSSQL 테이블에 UPSERT한다.

    dry_run=True 이면 DB에 실제로 쓰지 않고 INSERT/UPDATE/SKIP 건수만 집계한다.
    update_columns 가 지정되면 해당 컬럼만 UPDATE 한다 (None 이면 PK 외 전체).
    """
    result = UpsertResult()
    total_rows = len(df)
    data_columns = list(df.columns)

    missing_pk = [c for c in pk_columns if c not in data_columns]
    if missing_pk:
        raise ValueError(f"PK 컬럼이 파일에 없습니다: {missing_pk}")

    # update_columns 검증
    if update_columns:
        bad = [c for c in update_columns if c not in data_columns]
        if bad:
            raise ValueError(f"UPDATE 컬럼이 파일에 없습니다: {bad}")

    conn = get_connection(conn_str)
    conn.autocommit = False

    try:
        cursor = conn.cursor()

        for batch_start in range(0, total_rows, batch_size):
            if stop_event and stop_event.is_set():
                if log_callback:
                    log_callback(f"[INFO] 중지 요청으로 {batch_start}행에서 정지했습니다.")
                break
            batch = df.iloc[batch_start: batch_start + batch_size]
            existing = _fetch_existing(cursor, table_name, pk_columns, batch, data_columns)

            for local_idx, (_, row) in enumerate(batch.iterrows()):
                if stop_event and stop_event.is_set():
                    if log_callback:
                        log_callback(f"[INFO] 중지 요청으로 {batch_start + local_idx}행에서 정지했습니다.")
                    if not dry_run:
                        conn.commit()
                    return result

                global_idx = batch_start + local_idx
                pk_key = _make_pk_key(row, pk_columns)

                try:
                    if pk_key not in existing:
                        if not dry_run:
                            _insert_row(cursor, table_name, data_columns, row)
                        result.inserted += 1
                        if log_callback:
                            log_callback(f"[INSERT] 행 {global_idx + 1}: PK={pk_key}")
                    else:
                        db_row = existing[pk_key]
                        cols_to_check = update_columns if update_columns else data_columns
                        if _is_changed(row, db_row, cols_to_check):
                            if not dry_run:
                                _update_row(cursor, table_name, data_columns, pk_columns, row,
                                            update_columns=update_columns)
                            result.updated += 1
                            if log_callback:
                                log_callback(f"[UPDATE] 행 {global_idx + 1}: PK={pk_key}")
                        else:
                            result.skipped += 1
                            if log_callback:
                                log_callback(f"[SKIP]   행 {global_idx + 1}: PK={pk_key}")

                except pyodbc.Error as e:
                    row_data = row.to_dict()
                    result.errors.append({"row": global_idx + 1, "reason": _friendly_error(e), "data": row_data})
                    if log_callback:
                        log_callback(f"[ERROR]  행 {global_idx + 1}: {_friendly_error(e)}")

                if progress_callback:
                    progress_callback(global_idx + 1, total_rows)

            if not dry_run:
                conn.commit()

        if dry_run:
            conn.rollback()

    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

    return result


# ── 내부 헬퍼 ─────────────────────────────────────────────────────────────────

def _fetch_existing(
    cursor, table_name: str, pk_columns: list[str],
    batch: pd.DataFrame, data_columns: list[str]
) -> dict:
    """
    배치 내 PK 값에 해당하는 DB 행을 dict로 반환.
    key: PK 튜플, value: {column: value} dict
    """
    if batch.empty:
        return {}

    select_cols = ", ".join(f"[{c}]" for c in data_columns)

    existing = {}
    for _, row in batch.iterrows():
        pk_vals = [_to_db_value(row[c]) for c in pk_columns]
        where_parts = []
        params = []
        for col, val in zip(pk_columns, pk_vals):
            if val is None:
                where_parts.append(f"[{col}] IS NULL")
            else:
                where_parts.append(f"[{col}] = ?")
                params.append(val)
        sql = f"SELECT {select_cols} FROM [{table_name}] WHERE {' AND '.join(where_parts)}"
        try:
            cursor.execute(sql, params)
            db_row = cursor.fetchone()
            if db_row:
                pk_key = _make_pk_key(row, pk_columns)
                existing[pk_key] = {col: db_row[i] for i, col in enumerate(data_columns)}
        except pyodbc.Error as e:
            raise RuntimeError(
                f"DB 조회 실패 — 컬럼명이나 테이블 구조를 확인하세요.\n{_friendly_error(e)}"
            ) from e

    return existing


def _make_pk_key(row: pd.Series, pk_columns: list[str]) -> tuple:
    return tuple(str(row[c]).strip() if row[c] is not None else "" for c in pk_columns)


def _is_changed(file_row: pd.Series, db_row: dict, columns: list[str]) -> bool:
    for col in columns:
        file_val = _normalize(file_row.get(col))
        db_val = _normalize(db_row.get(col))
        if file_val != db_val:
            return True
    return False


def _normalize(val) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    return str(val).strip()


def _to_db_value(val):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    return str(val).strip() if str(val).strip() != "" else None


def _insert_row(cursor, table_name: str, columns: list[str], row: pd.Series):
    cols = ", ".join(f"[{c}]" for c in columns)
    placeholders = ", ".join(["?" for _ in columns])
    values = tuple(_to_db_value(row[c]) for c in columns)
    cursor.execute(f"INSERT INTO [{table_name}] ({cols}) VALUES ({placeholders})", values)


def _update_row(cursor, table_name: str, columns: list[str],
                pk_columns: list[str], row: pd.Series,
                update_columns: list[str] | None = None):
    target = update_columns if update_columns else columns
    non_pk = [c for c in target if c not in pk_columns]
    if not non_pk:
        return
    set_clause = ", ".join([f"[{c}] = ?" for c in non_pk])
    where_clause = " AND ".join([f"[{c}] = ?" for c in pk_columns])
    values = tuple(_to_db_value(row[c]) for c in non_pk)
    pk_values = tuple(_to_db_value(row[c]) for c in pk_columns)
    cursor.execute(
        f"UPDATE [{table_name}] SET {set_clause} WHERE {where_clause}",
        values + pk_values
    )


def _friendly_error(e: pyodbc.Error) -> str:
    msg = str(e)
    if "Login failed" in msg:
        return "DB 로그인 실패 — 아이디/비밀번호를 확인하세요."
    if "Cannot open database" in msg:
        return "DB를 열 수 없습니다 — 데이터베이스 이름을 확인하세요."
    if "SQL Server" in msg and "network" in msg.lower():
        return "서버에 연결할 수 없습니다 — 서버 주소와 네트워크를 확인하세요."
    if "Invalid object name" in msg:
        return "테이블이 존재하지 않습니다 — 테이블 이름을 확인하세요."
    if "2627" in msg or "PRIMARY KEY" in msg:
        return "PK 중복 — DB 테이블의 실제 PK 컬럼과 앱에서 선택한 PK가 일치하는지 확인하세요."
    return msg[:200]
