"""
main.py
파일 업로드 기반 MSSQL DB 업데이트 시스템
실행: python main.py
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import json
import os
import logging
import subprocess
import sys
import urllib.request
import tempfile
from datetime import datetime
from pathlib import Path

import pandas as pd

import file_parser
import db_handler


# ── ODBC 드라이버 자동 설치 ───────────────────────────────────────────────────

ODBC_DRIVER_NAME = "ODBC Driver 17 for SQL Server"
ODBC_INSTALLER_URL = (
    "https://go.microsoft.com/fwlink/?linkid=2249006"
)

def _is_odbc_installed() -> bool:
    try:
        import pyodbc
        return ODBC_DRIVER_NAME in pyodbc.drivers()
    except Exception:
        return False

def _install_odbc_driver():
    """ODBC Driver 17 다운로드 후 자동 설치"""
    tmp = tempfile.NamedTemporaryFile(suffix=".msi", delete=False)
    tmp.close()
    try:
        def _progress(count, block, total):
            pct = int(count * block * 100 / total)
            print(f"\r다운로드 중... {min(pct,100)}%", end="", flush=True)

        messagebox.showinfo(
            "ODBC 드라이버 설치",
            "ODBC Driver 17 for SQL Server 를 다운로드합니다.\n완료까지 잠시 기다려주세요."
        )
        urllib.request.urlretrieve(ODBC_INSTALLER_URL, tmp.name, _progress)
        subprocess.run(
            ["powershell", "-Command",
             f"Start-Process msiexec -ArgumentList '/i \"{tmp.name}\" /qn /norestart' -Verb RunAs -Wait"],
            check=True
        )
        messagebox.showinfo("설치 완료", "ODBC 드라이버 설치가 완료됐습니다.")
    except Exception as e:
        messagebox.showerror("설치 실패", f"수동 설치가 필요합니다.\n{e}\n\nhttps://aka.ms/odbc17")
    finally:
        try:
            os.unlink(tmp.name)
        except Exception:
            pass

def ensure_odbc_driver():
    if not _is_odbc_installed():
        answer = messagebox.askyesno(
            "ODBC 드라이버 필요",
            "ODBC Driver 17 for SQL Server 가 설치되어 있지 않습니다.\n지금 자동으로 설치할까요?"
        )
        if answer:
            _install_odbc_driver()
        else:
            messagebox.showwarning(
                "드라이버 없음",
                "DB 연결이 불가합니다.\n나중에 수동으로 설치해주세요:\nhttps://aka.ms/odbc17"
            )

# ── 설정 파일 경로 ─────────────────────────────────────────────────────────────
CONFIG_FILE = Path(__file__).parent / "db_config.json"
LOG_DIR = Path(__file__).parent / "logs"


# ══════════════════════════════════════════════════════════════════════════════
# 설정 저장/불러오기
# ══════════════════════════════════════════════════════════════════════════════

def load_config() -> dict:
    if CONFIG_FILE.exists():
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_config(cfg: dict):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


# ══════════════════════════════════════════════════════════════════════════════
# 로거 설정
# ══════════════════════════════════════════════════════════════════════════════

def setup_logger() -> logging.Logger:
    LOG_DIR.mkdir(exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    log_file = LOG_DIR / f"upload_{timestamp}.log"

    logger = logging.getLogger("db_uploader")
    logger.setLevel(logging.DEBUG)
    logger.handlers.clear()

    fh = logging.FileHandler(log_file, encoding="utf-8")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(logging.Formatter("%(asctime)s  %(message)s", "%H:%M:%S"))
    logger.addHandler(fh)

    logger.log_file = str(log_file)
    return logger


# ══════════════════════════════════════════════════════════════════════════════
# 메인 애플리케이션
# ══════════════════════════════════════════════════════════════════════════════

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("DB 업데이트 시스템")
        self.geometry("980x750")
        self.resizable(True, True)
        self.configure(bg="#F0F2F5")

        # 상태
        self.df: pd.DataFrame | None = None
        self._current_file_path: str = ""
        self.conn_str: str = ""
        self.logger: logging.Logger | None = None
        self._running = False
        self._last_result: db_handler.UpsertResult | None = None
        self._stop_event = threading.Event()

        # 설정 불러오기
        self.cfg = load_config()

        self._build_ui()
        self._load_saved_config()

    # ── UI 구성 ────────────────────────────────────────────────────────────────

    def _build_ui(self):
        # 헤더
        header = tk.Frame(self, bg="#1A56DB", pady=10)
        header.pack(fill="x")
        tk.Label(
            header, text="파일 업로드 기반 DB 업데이트 시스템",
            font=("맑은 고딕", 14, "bold"), fg="white", bg="#1A56DB"
        ).pack()

        # 메인 컨테이너
        paned = tk.PanedWindow(self, orient="horizontal", bg="#CBD5E1",
                               sashwidth=5, sashrelief="flat", sashpad=0)
        paned.pack(fill="both", expand=True, padx=0, pady=10)

        # 왼쪽: 스크롤 가능한 캔버스
        left_outer = tk.Frame(paned, bg="#F0F2F5")
        left_canvas = tk.Canvas(left_outer, bg="#F0F2F5", highlightthickness=0)
        left_scroll = ttk.Scrollbar(left_outer, orient="vertical", command=left_canvas.yview)
        left_canvas.configure(yscrollcommand=left_scroll.set)
        left_scroll.pack(side="right", fill="y")
        left_canvas.pack(side="left", fill="both", expand=True)

        left = tk.Frame(left_canvas, bg="#F0F2F5")
        left_canvas.create_window((0, 0), window=left, anchor="nw")
        left.bind("<Configure>", lambda e: left_canvas.configure(
            scrollregion=left_canvas.bbox("all")))
        left_canvas.bind("<MouseWheel>", lambda ev: left_canvas.yview_scroll(-1*(ev.delta//120), "units"))

        right = tk.Frame(paned, bg="#F0F2F5")

        paned.add(left_outer, minsize=300, width=460)
        paned.add(right, minsize=300)

        self._build_left(left)
        self._build_right(right)

        # 하단 상태바
        self._status_var = tk.StringVar(value="준비")
        status_bar = tk.Label(self, textvariable=self._status_var,
                               anchor="w", relief="sunken",
                               bg="#E2E8F0", font=("맑은 고딕", 9))
        status_bar.pack(fill="x", side="bottom")

    def _build_left(self, parent):
        # ── 1. DB 연결 설정 ──────────────────────────────────────────────────
        grp1 = self._group(parent, "① DB 연결 설정")
        grp1.columnconfigure(1, weight=1)

        def _field(row, label, attr, default="", show=""):
            tk.Label(grp1, text=label, bg="white", font=("맑은 고딕", 9)).grid(
                row=row, column=0, sticky="w", padx=6, pady=3)
            e = ttk.Entry(grp1, width=22, font=("맑은 고딕", 9), show=show)
            e.insert(0, default)
            e.grid(row=row, column=1, sticky="ew", padx=6, pady=3)
            setattr(self, attr, e)

        _field(0, "서버 주소",   "server_entry",   self.cfg.get("server", ""))
        _field(1, "데이터베이스", "database_entry", self.cfg.get("database", ""))

        self._win_auth_var = tk.BooleanVar(value=self.cfg.get("win_auth", False))
        tk.Checkbutton(
            grp1, text="Windows 인증 사용", variable=self._win_auth_var,
            bg="white", font=("맑은 고딕", 9), command=self._toggle_auth
        ).grid(row=2, column=0, columnspan=2, sticky="w", padx=6, pady=2)

        _field(3, "사용자 ID", "username_entry", self.cfg.get("username", ""))
        _field(4, "비밀번호",  "password_entry", self.cfg.get("password", ""), show="*")

        btn_frame = tk.Frame(grp1, bg="white")
        btn_frame.grid(row=5, column=0, columnspan=2, pady=(6, 4))
        self._btn(btn_frame, "연결 테스트", self._test_connection, "#2563EB").pack(side="left", padx=4)
        self._btn(btn_frame, "설정 저장", self._save_db_config, "#6B7280").pack(side="left", padx=4)

        self._conn_label = tk.Label(grp1, text="", bg="white", font=("맑은 고딕", 9))
        self._conn_label.grid(row=6, column=0, columnspan=2, pady=2)

        # ── 2. 파일 업로드 ────────────────────────────────────────────────────
        grp2 = self._group(parent, "② 파일 업로드")
        grp2.columnconfigure(1, weight=1)

        self._file_var = tk.StringVar(value="파일을 선택하세요")
        file_disp = tk.Label(grp2, textvariable=self._file_var, bg="white",
                              font=("맑은 고딕", 9), wraplength=300, justify="left",
                              fg="#374151")
        file_disp.grid(row=0, column=0, columnspan=2, sticky="w", padx=6, pady=4)

        self._btn(grp2, "파일 찾아보기…", self._browse_file, "#059669").grid(
            row=1, column=0, columnspan=2, pady=(2, 4))

        # 시트 선택 (xlsx 다중 시트일 때만 표시)
        self._sheet_frame = tk.Frame(grp2, bg="white")
        self._sheet_frame.grid(row=2, column=0, columnspan=2, sticky="ew", padx=6, pady=(0, 4))
        self._sheet_frame.grid_remove()  # 기본 숨김

        tk.Label(self._sheet_frame, text="시트 선택", bg="white",
                  font=("맑은 고딕", 9)).pack(side="left", padx=(0, 6))
        self._sheet_var = tk.StringVar()
        self._sheet_combo = ttk.Combobox(self._sheet_frame, textvariable=self._sheet_var,
                                          state="readonly", font=("맑은 고딕", 9), width=18)
        self._sheet_combo.pack(side="left")
        self._sheet_combo.bind("<<ComboboxSelected>>", self._on_sheet_changed)

        # ── 3. 업로드 설정 ────────────────────────────────────────────────────
        grp3 = self._group(parent, "③ 업로드 설정")
        grp3.columnconfigure(1, weight=1)

        tk.Label(grp3, text="테이블 이름", bg="white", font=("맑은 고딕", 9)).grid(
            row=0, column=0, sticky="w", padx=6, pady=3)
        self.table_entry = ttk.Entry(grp3, width=22, font=("맑은 고딕", 9))
        self.table_entry.insert(0, self.cfg.get("table", ""))
        self.table_entry.grid(row=0, column=1, sticky="ew", padx=6, pady=3)

        tk.Label(grp3, text="시작 행 (1부터)", bg="white", font=("맑은 고딕", 9)).grid(
            row=1, column=0, sticky="w", padx=6, pady=3)
        self.start_row_entry = ttk.Entry(grp3, width=22, font=("맑은 고딕", 9))
        self.start_row_entry.insert(0, "1")
        self.start_row_entry.grid(row=1, column=1, sticky="ew", padx=6, pady=3)

        # PK 컬럼 선택 (헤더)
        col_hdr = tk.Frame(grp3, bg="white")
        col_hdr.grid(row=3, column=0, columnspan=2, sticky="ew", padx=6, pady=(6, 0))
        tk.Label(col_hdr, text="PK", bg="white", font=("맑은 고딕", 8, "bold"),
                  fg="#1A56DB", width=4).pack(side="left")
        tk.Label(col_hdr, text="컬럼명 (파일 로드 후 체크)", bg="white",
                  font=("맑은 고딕", 8), fg="#6B7280").pack(side="left", padx=4)

        # 컬럼 체크박스 스크롤 영역
        col_outer = tk.Frame(grp3, bg="white", bd=1, relief="solid")
        col_outer.grid(row=4, column=0, columnspan=2, sticky="ew", padx=6, pady=3)
        self._col_canvas = tk.Canvas(col_outer, bg="white", height=160, highlightthickness=0)
        col_scroll = ttk.Scrollbar(col_outer, orient="vertical", command=self._col_canvas.yview)
        self._col_frame = tk.Frame(self._col_canvas, bg="white")
        self._col_canvas.configure(yscrollcommand=col_scroll.set)
        self._col_canvas.pack(side="left", fill="both", expand=True)
        col_scroll.pack(side="right", fill="y")
        self._col_canvas.create_window((0, 0), window=self._col_frame, anchor="nw")
        self._col_frame.bind("<Configure>",
                              lambda e: self._col_canvas.configure(
                                  scrollregion=self._col_canvas.bbox("all")))
        self._col_canvas.bind("<MouseWheel>",
                               lambda e: self._col_canvas.yview_scroll(-1*(e.delta//120), "units"))

        self._pk_vars: dict[str, tk.BooleanVar] = {}

        # ── 4. 컬럼 매핑 ─────────────────────────────────────────────────────
        grp4 = self._group(parent, "④ 컬럼 매핑  (파일 컬럼명 → DB 컬럼명)")

        tk.Label(grp4, text="파일에 없는 DB 컬럼명으로 바꾸려면 오른쪽에 입력하세요.",
                  bg="white", font=("맑은 고딕", 8), fg="#6B7280").pack(
            anchor="w", padx=6, pady=(2, 0))

        map_outer = tk.Frame(grp4, bg="white", bd=1, relief="solid")
        map_outer.pack(fill="x", padx=6, pady=4)
        self._map_canvas = tk.Canvas(map_outer, bg="white", height=120, highlightthickness=0)
        map_scroll = ttk.Scrollbar(map_outer, orient="vertical", command=self._map_canvas.yview)
        self._map_frame = tk.Frame(self._map_canvas, bg="white")
        self._map_canvas.configure(yscrollcommand=map_scroll.set)
        self._map_canvas.pack(side="left", fill="both", expand=True)
        map_scroll.pack(side="right", fill="y")
        self._map_canvas.create_window((0, 0), window=self._map_frame, anchor="nw")
        self._map_frame.bind("<Configure>",
                              lambda _: self._map_canvas.configure(
                                  scrollregion=self._map_canvas.bbox("all")))
        self._map_canvas.bind("<MouseWheel>",
                               lambda ev: self._map_canvas.yview_scroll(-1*(ev.delta//120), "units"))

        self._map_entries: dict[str, ttk.Entry] = {}

        # ── 실행 버튼 ─────────────────────────────────────────────────────────
        run_frame = tk.Frame(parent, bg="#F0F2F5")
        run_frame.pack(fill="x", pady=8)

        self._dry_btn = self._btn(run_frame, "🔍 미리보기 (Dry Run)", self._dry_run,
                                   "#7C3AED", font=("맑은 고딕", 10, "bold"), pady=7)
        self._dry_btn.pack(fill="x", expand=True, pady=(0, 4))

        self._run_btn = self._btn(run_frame, "▶  DB 업데이트 실행", self._run, "#DC2626",
                                   font=("맑은 고딕", 11, "bold"), pady=8)
        self._run_btn.pack(fill="x", expand=True)

    def _build_right(self, parent):
        # ── 미리보기 ──────────────────────────────────────────────────────────
        tk.Label(parent, text="파일 미리보기 (상위 5행)", bg="#F0F2F5",
                  font=("맑은 고딕", 10, "bold")).pack(anchor="w")

        preview_frame = tk.Frame(parent, bg="white", bd=1, relief="solid")
        preview_frame.pack(fill="x", pady=(2, 8))

        self._tree = ttk.Treeview(preview_frame, show="headings", height=5)
        tree_scroll_x = ttk.Scrollbar(preview_frame, orient="horizontal",
                                        command=self._tree.xview)
        tree_scroll_y = ttk.Scrollbar(preview_frame, orient="vertical",
                                        command=self._tree.yview)
        self._tree.configure(xscrollcommand=tree_scroll_x.set,
                              yscrollcommand=tree_scroll_y.set)
        tree_scroll_y.pack(side="right", fill="y")
        tree_scroll_x.pack(side="bottom", fill="x")
        self._tree.pack(fill="both", expand=True)

        # ── 진행률 ────────────────────────────────────────────────────────────
        prog_frame = tk.Frame(parent, bg="#F0F2F5")
        prog_frame.pack(fill="x", pady=(0, 4))
        self._prog_label = tk.Label(prog_frame, text="대기 중", bg="#F0F2F5",
                                     font=("맑은 고딕", 9))
        self._prog_label.pack(anchor="w")
        self._progress = ttk.Progressbar(prog_frame, mode="determinate", length=400)
        self._progress.pack(fill="x")

        # ── 결과 요약 ──────────────────────────────────────────────────────────
        self._result_var = tk.StringVar(value="")
        tk.Label(parent, textvariable=self._result_var, bg="#F0F2F5",
                  font=("맑은 고딕", 10, "bold"), fg="#1D4ED8").pack(anchor="w", pady=2)

        # ── 로그 뷰어 ─────────────────────────────────────────────────────────
        tk.Label(parent, text="처리 로그", bg="#F0F2F5",
                  font=("맑은 고딕", 10, "bold")).pack(anchor="w")
        self._log_text = scrolledtext.ScrolledText(
            parent, height=12, font=("Consolas", 8), bg="#1E1E2E", fg="#CDD6F4",
            state="disabled", wrap="none"
        )
        self._log_text.pack(fill="both", expand=True)

        self._log_text.tag_config("INSERT", foreground="#A6E3A1")
        self._log_text.tag_config("UPDATE", foreground="#FAB387")
        self._log_text.tag_config("SKIP",   foreground="#6C7086")
        self._log_text.tag_config("ERROR",  foreground="#F38BA8")
        self._log_text.tag_config("INFO",   foreground="#89B4FA")
        self._log_text.tag_config("DRYRUN", foreground="#CBA6F7")

        # 하단 버튼 영역
        btn_row = tk.Frame(parent, bg="#F0F2F5")
        btn_row.pack(fill="x", pady=2)

        self._stop_btn = tk.Button(
            btn_row, text="■ 중지", command=self._request_stop,
            bg="#DC2626", fg="white", relief="flat", font=("맑은 고딕", 9),
            cursor="hand2", state="disabled"
        )
        self._stop_btn.pack(side="left", padx=(0, 4))

        self._log_file_btn = tk.Button(
            btn_row, text="로그 파일 열기", command=self._open_log_file,
            bg="#374151", fg="white", relief="flat", font=("맑은 고딕", 9),
            cursor="hand2", state="disabled"
        )
        self._log_file_btn.pack(side="right", padx=(4, 0))

        self._save_errors_btn = tk.Button(
            btn_row, text="오류 행 엑셀 저장", command=self._save_error_rows,
            bg="#374151", fg="white", relief="flat", font=("맑은 고딕", 9),
            cursor="hand2", state="disabled"
        )
        self._save_errors_btn.pack(side="right", padx=(4, 0))

    # ── 헬퍼 ──────────────────────────────────────────────────────────────────

    def _group(self, parent, title: str) -> tk.Frame:
        outer = tk.LabelFrame(parent, text=title, bg="white", font=("맑은 고딕", 9, "bold"),
                               fg="#1A56DB", bd=1, relief="groove")
        outer.pack(fill="x", pady=4)
        outer.columnconfigure(1, weight=1)
        return outer

    def _btn(self, parent, text, cmd, bg, font=("맑은 고딕", 9), pady=4):
        return tk.Button(parent, text=text, command=cmd, bg=bg, fg="white",
                          relief="flat", cursor="hand2", font=font,
                          activebackground=bg, pady=pady)

    def _load_saved_config(self):
        self._toggle_auth()

    def _toggle_auth(self):
        state = "disabled" if self._win_auth_var.get() else "normal"
        self.username_entry.configure(state=state)
        self.password_entry.configure(state=state)

    # ── DB 연결 ────────────────────────────────────────────────────────────────

    def _get_conn_str(self) -> str:
        return db_handler.build_connection_string(
            server=self.server_entry.get().strip(),
            database=self.database_entry.get().strip(),
            username=self.username_entry.get().strip(),
            password=self.password_entry.get().strip(),
            use_windows_auth=self._win_auth_var.get(),
        )

    def _test_connection(self):
        self._status("연결 테스트 중…")
        conn_str = self._get_conn_str()

        def _run():
            ok, msg = db_handler.test_connection(conn_str)
            self.after(0, lambda: self._on_test_done(ok, msg))

        threading.Thread(target=_run, daemon=True).start()

    def _on_test_done(self, ok: bool, msg: str):
        if ok:
            self.conn_str = self._get_conn_str()
            self._conn_label.config(text="✔ " + msg, fg="#059669")
            self._status("DB 연결 성공")
        else:
            self._conn_label.config(text="✘ " + msg, fg="#DC2626")
            self._status("연결 실패")

    def _save_db_config(self):
        cfg = {
            "server": self.server_entry.get().strip(),
            "database": self.database_entry.get().strip(),
            "username": self.username_entry.get().strip(),
            "password": self.password_entry.get().strip(),
            "win_auth": self._win_auth_var.get(),
            "table": self.table_entry.get().strip(),
        }
        save_config(cfg)
        self._status("설정이 저장되었습니다.")

    # ── 파일 업로드 ────────────────────────────────────────────────────────────

    def _browse_file(self):
        path = filedialog.askopenfilename(
            title="업로드할 파일 선택",
            filetypes=[
                ("지원 파일", "*.xlsx *.xls *.csv *.txt"),
                ("Excel", "*.xlsx *.xls"),
                ("CSV", "*.csv"),
                ("텍스트", "*.txt"),
                ("모든 파일", "*.*"),
            ]
        )
        if not path:
            return

        self._current_file_path = path
        ext = Path(path).suffix.lower()

        # xlsx/xls: 시트 목록 확인
        if ext in (".xlsx", ".xls"):
            sheets = file_parser.get_excel_sheets(path)
            if len(sheets) > 1:
                self._sheet_combo["values"] = sheets
                self._sheet_combo.current(0)
                self._sheet_frame.grid()
            else:
                self._sheet_frame.grid_remove()
                self._sheet_var.set(sheets[0] if sheets else "")
        else:
            self._sheet_frame.grid_remove()
            self._sheet_var.set("")

        self._load_file(path, self._sheet_var.get() or None)

    def _on_sheet_changed(self, *_):
        if self._current_file_path:
            self._load_file(self._current_file_path, self._sheet_var.get() or None)

    def _load_file(self, path: str, sheet_name: str | None):
        try:
            self.df = file_parser.parse_file(path, sheet_name=sheet_name)
        except Exception as e:
            messagebox.showerror("파일 오류", str(e))
            return

        self._file_var.set(
            os.path.basename(path) + (f"  [{sheet_name}]" if sheet_name else "")
        )
        self._refresh_preview()
        self._refresh_column_widgets()
        self._status(f"파일 로드 완료: {len(self.df)}행 × {len(self.df.columns)}열")

    def _refresh_preview(self):
        if self.df is None:
            return
        preview = file_parser.get_preview(self.df)
        cols = list(preview.columns)

        self._tree.delete(*self._tree.get_children())
        self._tree["columns"] = cols
        for c in cols:
            self._tree.heading(c, text=c)
            self._tree.column(c, width=max(80, min(150, len(c) * 12)), anchor="w")

        for _, row in preview.iterrows():
            self._tree.insert("", "end", values=[str(v) if v is not None else "" for v in row])

    def _refresh_column_widgets(self):
        """PK/UPDATE 체크박스와 컬럼 매핑 위젯을 파일 컬럼에 맞게 갱신한다."""
        if self.df is None:
            return

        # ── PK 체크박스 ──
        for widget in self._col_frame.winfo_children():
            widget.destroy()
        self._pk_vars.clear()

        for col in self.df.columns:
            pk_var = tk.BooleanVar(value=False)

            row_frame = tk.Frame(self._col_frame, bg="white")
            row_frame.pack(fill="x", padx=2, pady=1)

            tk.Checkbutton(row_frame, variable=pk_var, bg="white",
                            activebackground="white").pack(side="left")
            tk.Label(row_frame, text=col, bg="white",
                      font=("맑은 고딕", 9), anchor="w").pack(side="left", padx=4)

            self._pk_vars[col] = pk_var

        self._col_canvas.configure(scrollregion=self._col_canvas.bbox("all"))

        # ── 컬럼 매핑 ──
        for widget in self._map_frame.winfo_children():
            widget.destroy()
        self._map_entries.clear()

        for col in self.df.columns:
            row_frame = tk.Frame(self._map_frame, bg="white")
            row_frame.pack(fill="x", padx=4, pady=1)

            tk.Label(row_frame, text=col, bg="white", font=("맑은 고딕", 9),
                      width=18, anchor="w").pack(side="left")
            tk.Label(row_frame, text="→", bg="white",
                      font=("맑은 고딕", 9), fg="#6B7280").pack(side="left", padx=4)
            entry = ttk.Entry(row_frame, width=18, font=("맑은 고딕", 9))
            entry.insert(0, col)
            entry.pack(side="left")
            self._map_entries[col] = entry

        self._map_canvas.configure(scrollregion=self._map_canvas.bbox("all"))

    # ── 컬럼 매핑 적용 ────────────────────────────────────────────────────────

    def _get_mapped_df(self) -> pd.DataFrame:
        """컬럼 매핑을 적용한 DataFrame 복사본을 반환한다."""
        if self.df is None:
            raise ValueError("파일이 로드되지 않았습니다.")
        rename_map = {}
        for file_col, entry in self._map_entries.items():
            db_col = entry.get().strip()
            if db_col and db_col != file_col:
                rename_map[file_col] = db_col
        df = self.df.copy()
        if rename_map:
            df.rename(columns=rename_map, inplace=True)
        return df

    def _get_pk_columns(self) -> list[str]:
        """체크된 PK 컬럼 목록을 매핑 적용 후 이름으로 반환한다."""
        result = []
        for file_col, var in self._pk_vars.items():
            if var.get():
                db_col = self._map_entries[file_col].get().strip() or file_col
                result.append(db_col)
        return result

    # ── 실행 공통 유효성 검사 ─────────────────────────────────────────────────

    def _validate_inputs(self) -> tuple[pd.DataFrame, str, list[str], list[str] | None] | None:
        if self.df is None:
            messagebox.showwarning("파일 없음", "업로드할 파일을 먼저 선택하세요.")
            return None

        table = self.table_entry.get().strip()
        if not table:
            messagebox.showwarning("테이블 없음", "테이블 이름을 입력하세요.")
            return None

        try:
            start_row = int(self.start_row_entry.get().strip() or "1")
            if start_row < 1:
                raise ValueError
        except ValueError:
            messagebox.showwarning("시작 행 오류", "시작 행은 1 이상의 숫자여야 합니다.")
            return None

        df = self._get_mapped_df()
        df = df.iloc[start_row - 1:].reset_index(drop=True)

        pk_columns = self._get_pk_columns()
        if not pk_columns:
            messagebox.showwarning("PK 없음", "PK 컬럼을 하나 이상 체크하세요.")
            return None

        if not self.server_entry.get().strip():
            messagebox.showwarning("연결 없음", "DB 연결 정보를 입력하고 연결 테스트를 해주세요.")
            return None

        return df, table, pk_columns, None

    # ── Dry Run ───────────────────────────────────────────────────────────────

    def _dry_run(self):
        if self._running:
            return
        validated = self._validate_inputs()
        if validated is None:
            return
        df, table, pk_columns, update_columns = validated

        conn_str = self._get_conn_str()

        if not messagebox.askyesno(
            "Dry Run 확인",
            f"테이블: {table}\nPK: {', '.join(pk_columns)}\n"
            f"총 {len(df)}건을 미리보기합니다. (DB 변경 없음)"
        ):
            return

        self._running = True
        self._run_btn.configure(state="disabled")
        self._dry_btn.configure(state="disabled", text="미리보기 중…")
        self._clear_log()
        self._result_var.set("")
        self._progress["value"] = 0
        self._progress["maximum"] = len(df)

        self.logger = setup_logger()
        self._append_log(f"[DRY RUN] 시작: 테이블={table}, PK={pk_columns}, 총 {len(df)}건", "DRYRUN")

        server = self.server_entry.get().strip()
        database = self.database_entry.get().strip()
        username = self.username_entry.get().strip()
        password = self.password_entry.get().strip()
        win_auth = self._win_auth_var.get()

        def _worker():
            try:
                # db_handler.ensure_database(server, database, username, password, win_auth)
                db_handler.ensure_table(conn_str, table, list(df.columns), pk_columns)
                db_handler.ensure_columns(conn_str, table, list(df.columns))
                result = db_handler.upsert_dataframe(
                    conn_str=conn_str,
                    table_name=table,
                    df=df,
                    pk_columns=pk_columns,
                    progress_callback=self._on_progress,
                    log_callback=self._on_log,
                    dry_run=True,
                    update_columns=update_columns,
                )
                self.after(0, lambda: self._on_dry_run_done(result))
            except Exception as e:
                self.after(0, lambda: self._on_error(str(e)))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_dry_run_done(self, result: db_handler.UpsertResult):
        self._running = False
        self._run_btn.configure(state="normal")
        self._dry_btn.configure(state="normal", text="🔍 미리보기 (Dry Run)")
        self._prog_label.configure(text="미리보기 완료")
        self._progress["value"] = self._progress["maximum"]

        summary = "[DRY RUN] " + result.summary()
        self._result_var.set(summary)
        self._append_log("─" * 50, "DRYRUN")
        self._append_log(summary, "DRYRUN")
        self._status("미리보기 완료 — DB에는 변경 없음")

        if self.logger:
            self.logger.info(summary)
            self._log_file_btn.configure(state="normal")

    # ── 실행 ───────────────────────────────────────────────────────────────────

    def _run(self):
        if self._running:
            return
        validated = self._validate_inputs()
        if validated is None:
            return
        df, table, pk_columns, update_columns = validated

        conn_str = self._get_conn_str()

        if not messagebox.askyesno(
            "실행 확인",
            f"테이블: {table}\nPK: {', '.join(pk_columns)}\n"
            f"총 {len(df)}건을 처리합니다. 계속하시겠습니까?"
        ):
            return

        self._running = True
        self._stop_event.clear()
        self._run_btn.configure(state="disabled", text="처리 중…")
        self._dry_btn.configure(state="disabled")
        self._save_errors_btn.configure(state="disabled")
        self._stop_btn.configure(state="normal")
        self._clear_log()
        self._result_var.set("")
        self._progress["value"] = 0
        self._progress["maximum"] = len(df)

        self.logger = setup_logger()
        self._append_log(f"처리 시작: 테이블={table}, PK={pk_columns}, 총 {len(df)}건", "INFO")
        self.logger.info(f"처리 시작: 테이블={table}, PK={pk_columns}, 총 {len(df)}건")

        server = self.server_entry.get().strip()
        database = self.database_entry.get().strip()
        username = self.username_entry.get().strip()
        password = self.password_entry.get().strip()
        win_auth = self._win_auth_var.get()

        def _worker():
            try:
                # self.after(0, lambda: self._append_log(f"DB '{database}' 존재 확인 중…", "INFO"))
                # db_handler.ensure_database(server, database, username, password, win_auth)

                self.after(0, lambda: self._append_log(f"테이블 '{table}' 존재 확인 중…", "INFO"))
                db_handler.ensure_table(conn_str, table, list(df.columns), pk_columns)
                db_handler.ensure_columns(conn_str, table, list(df.columns))

                result = db_handler.upsert_dataframe(
                    conn_str=conn_str,
                    table_name=table,
                    df=df,
                    pk_columns=pk_columns,
                    progress_callback=self._on_progress,
                    log_callback=self._on_log,
                    dry_run=False,
                    update_columns=update_columns,
                    stop_event=self._stop_event,
                )
                self.after(0, lambda: self._on_done(result))
            except Exception as e:
                self.after(0, lambda: self._on_error(str(e)))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_progress(self, current: int, total: int):
        def _upd():
            self._progress["value"] = current
            self._prog_label.configure(text=f"{current} / {total} 처리 중…")
        self.after(0, _upd)

    def _on_log(self, message: str):
        def _upd():
            tag = "INFO"
            for t in ("INSERT", "UPDATE", "SKIP", "ERROR"):
                if t in message:
                    tag = t
                    break
            self._append_log(message, tag)
            if self.logger:
                self.logger.info(message)
        self.after(0, _upd)

    def _request_stop(self):
        self._stop_event.set()
        self._stop_btn.configure(state="disabled", text="중지 요청됨…")
        self._append_log("중지 요청됨 — 현재 배치 완료 후 정지합니다.", "INFO")

    def _on_done(self, result: db_handler.UpsertResult):
        self._running = False
        self._last_result = result
        self._run_btn.configure(state="normal", text="▶  DB 업데이트 실행")
        self._dry_btn.configure(state="normal")
        self._stop_btn.configure(state="disabled", text="■ 중지")
        self._prog_label.configure(text="완료")
        self._progress["value"] = self._progress["maximum"]

        summary = result.summary()
        self._result_var.set(summary)
        self._append_log("─" * 50, "INFO")
        self._append_log("완료: " + summary, "INFO")

        if self.logger:
            self.logger.info("완료: " + summary)
            self._log_file_btn.configure(state="normal")

        self._status("처리 완료")

        if result.errors:
            self._save_errors_btn.configure(state="normal")
            messagebox.showwarning(
                "오류 발생",
                f"{len(result.errors)}건 오류가 발생했습니다.\n'오류 행 엑셀 저장' 버튼으로 확인하세요."
            )

    def _on_error(self, msg: str):
        self._running = False
        self._run_btn.configure(state="normal", text="▶  DB 업데이트 실행")
        self._dry_btn.configure(state="normal", text="🔍 미리보기 (Dry Run)")
        self._stop_btn.configure(state="disabled", text="■ 중지")
        self._append_log(f"[FATAL] {msg}", "ERROR")
        if self.logger:
            self.logger.error(f"FATAL: {msg}")
        self._status("오류 발생")
        messagebox.showerror("오류", msg)

    # ── 오류 행 엑셀 저장 ─────────────────────────────────────────────────────

    def _save_error_rows(self):
        if not self._last_result or not self._last_result.errors:
            return

        path = filedialog.asksaveasfilename(
            title="오류 행 저장 위치",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile=f"errors_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        )
        if not path:
            return

        try:
            rows = []
            for err in self._last_result.errors:
                row = {"행 번호": err["row"], "오류 사유": err["reason"]}
                row.update(err.get("data", {}))
                rows.append(row)
            pd.DataFrame(rows).to_excel(path, index=False)
            self._status(f"오류 행 저장 완료: {os.path.basename(path)}")
            if messagebox.askyesno("저장 완료", f"{len(rows)}건 저장됐습니다.\n파일을 여시겠습니까?"):
                os.startfile(path)
        except Exception as e:
            messagebox.showerror("저장 실패", str(e))

    # ── 로그 UI 헬퍼 ──────────────────────────────────────────────────────────

    def _append_log(self, text: str, tag: str = "INFO"):
        self._log_text.configure(state="normal")
        ts = datetime.now().strftime("%H:%M:%S")
        self._log_text.insert("end", f"[{ts}] {text}\n", tag)
        self._log_text.see("end")
        self._log_text.configure(state="disabled")

    def _clear_log(self):
        self._log_text.configure(state="normal")
        self._log_text.delete("1.0", "end")
        self._log_text.configure(state="disabled")

    def _open_log_file(self):
        if self.logger and hasattr(self.logger, "log_file"):
            os.startfile(self.logger.log_file)

    def _status(self, msg: str):
        self._status_var.set(f"  {msg}")


# ══════════════════════════════════════════════════════════════════════════════
# 진입점
# ══════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    root = tk.Tk()
    root.withdraw()
    root.lift()
    root.attributes("-topmost", True)
    ensure_odbc_driver()
    root.destroy()
    app = App()
    app.mainloop()
