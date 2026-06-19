"""
file_parser.py
파일(.xlsx / .csv / .txt) 읽기 및 데이터 정제 모듈
"""

import pandas as pd
from pathlib import Path


SUPPORTED_EXTENSIONS = {".xlsx", ".xls", ".csv", ".txt"}


def get_excel_sheets(file_path: str) -> list[str]:
    """xlsx/xls 파일의 시트 목록을 반환한다."""
    try:
        xl = pd.ExcelFile(file_path)
        return xl.sheet_names
    except Exception:
        return []


def parse_file(file_path: str, sheet_name: str | None = None) -> pd.DataFrame:
    """
    파일 경로를 받아 DataFrame으로 반환한다.
    지원 형식: .xlsx, .xls, .csv, .txt (탭/쉼표 구분)
    sheet_name: xlsx/xls 에서 특정 시트 지정 (None 이면 첫 번째 시트)
    """
    path = Path(file_path)
    ext = path.suffix.lower()

    if ext not in SUPPORTED_EXTENSIONS:
        raise ValueError(f"지원하지 않는 파일 형식입니다: {ext}\n지원 형식: {', '.join(SUPPORTED_EXTENSIONS)}")

    if ext in (".xlsx", ".xls"):
        df = pd.read_excel(file_path, dtype=str, sheet_name=sheet_name if sheet_name is not None else 0)
    elif ext == ".csv":
        df = _read_csv_auto(file_path)
    elif ext == ".txt":
        df = _read_txt_auto(file_path)
    else:
        raise ValueError(f"처리할 수 없는 형식: {ext}")

    df = _clean(df)
    return df


def _read_csv_auto(file_path: str) -> pd.DataFrame:
    """인코딩·구분자를 자동 감지하여 CSV 읽기"""
    for encoding in ("utf-8-sig", "utf-8", "cp949", "euc-kr"):
        try:
            df = pd.read_csv(file_path, dtype=str, encoding=encoding)
            if df.shape[1] > 1:
                return df
            # 컬럼이 1개면 구분자가 잘못된 것일 수 있음 → 탭 시도
            df_tab = pd.read_csv(file_path, dtype=str, encoding=encoding, sep="\t")
            if df_tab.shape[1] > 1:
                return df_tab
            return df
        except UnicodeDecodeError:
            continue
    raise ValueError("CSV 파일 인코딩을 인식할 수 없습니다. UTF-8 또는 CP949 로 저장해 주세요.")


def _read_txt_auto(file_path: str) -> pd.DataFrame:
    """탭, 파이프, 쉼표 구분 TXT 파일 자동 읽기"""
    for encoding in ("utf-8-sig", "utf-8", "cp949", "euc-kr"):
        try:
            for sep in ("|", "\t", ","):
                try:
                    df = pd.read_csv(file_path, dtype=str, encoding=encoding,
                                     sep=sep, on_bad_lines="skip", engine="python")
                    if df.shape[1] >= 3:
                        return df
                except Exception:
                    continue
        except UnicodeDecodeError:
            continue
    raise ValueError("TXT 파일 인코딩을 인식할 수 없습니다. UTF-8 또는 CP949 로 저장해 주세요.")


def _clean(df: pd.DataFrame) -> pd.DataFrame:
    """
    공통 데이터 정제:
    - 컬럼명 앞뒤 공백 제거
    - 완전히 빈 행·열 제거
    - 셀 값 앞뒤 공백 제거
    - NaN → None (DB NULL)
    """
    df.columns = [str(c).strip() for c in df.columns]
    df.dropna(how="all", inplace=True)
    df.dropna(axis=1, how="all", inplace=True)
    df = df.apply(lambda col: col.str.strip() if col.dtype == object else col)
    df = df.replace("nan", None)
    df = df.where(df != "", other=None)
    df.reset_index(drop=True, inplace=True)
    return df


def get_columns(df: pd.DataFrame) -> list[str]:
    """DataFrame 컬럼 목록 반환"""
    return list(df.columns)


def get_preview(df: pd.DataFrame, rows: int = 5) -> pd.DataFrame:
    """미리보기용 상위 N행 반환"""
    return df.head(rows)
