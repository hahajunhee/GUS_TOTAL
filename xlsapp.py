# -*- coding: utf-8 -*-
"""
GUS-12팀 엑셀 검증/통합 도구

사용 패키지(모두 기존 환경에 이미 있음):
    - tkinter (표준 라이브러리)
    - pandas
    - openpyxl
    - pywin32 (pythoncom, win32com)

실행:
    python 엑셀통합도구.py
"""

import os
import sys
import shutil
import tempfile
import threading
import queue
import traceback
import subprocess

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import pythoncom
import win32com.client as win32


# ============================================================
# 상수
# ============================================================
TEMPLATE_FILE_NAME = "열제목.xlsx"
DEFAULT_OUTPUT_NAME = "mergefile.xlsx"
EXCEL_EXTS = (".xlsx", ".xlsm", ".xls", ".xlsb")
EXCLUDE_FILES = {DEFAULT_OUTPUT_NAME, TEMPLATE_FILE_NAME}
REQUIRED_CHECK_COLS = ["IDRC/IDC_1", "IDRC/IDC_5"]
YELLOW_FILL = PatternFill(fill_type="solid", fgColor="FFFF00")

# 색상 팔레트
COLOR_BG = "#F5F7FA"
COLOR_CARD = "#FFFFFF"
COLOR_BORDER = "#E1E5EB"
COLOR_TEXT = "#1F2937"
COLOR_MUTED = "#6B7280"
COLOR_PRIMARY = "#2563EB"
COLOR_SUCCESS = "#10B981"
COLOR_WARN = "#F59E0B"
COLOR_ERROR = "#EF4444"
COLOR_LOG_BG = "#0F172A"
COLOR_LOG_FG = "#E2E8F0"


# ============================================================
# 공용 유틸
# ============================================================
def normalize_text(v):
    if v is None:
        return ""
    # pandas가 숫자 컬럼의 빈 셀을 float('nan')으로 변환하는 경우
    if isinstance(v, float):
        import math
        if math.isnan(v):
            return ""
    return str(v).strip()


def is_blank_series(series):
    """None/NaN/빈문자열/공백만 있는 셀을 True로 반환."""
    return series.isna() | series.map(lambda v: normalize_text(v) == "")


def is_excel_file(path):
    name = os.path.basename(path)
    return name.lower().endswith(EXCEL_EXTS) and not name.startswith("~$")


def col_num_to_letter(n):
    s = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def make_unique_headers(headers):
    result = []
    counts = {}
    for h in headers:
        h = normalize_text(h)
        if h == "":
            h = "빈열"
        if h not in counts:
            counts[h] = 1
            result.append(h)
        else:
            counts[h] += 1
            result.append(f"{h}_{counts[h]}")
    return result


def open_in_explorer(path):
    if not path:
        return
    try:
        if os.path.isdir(path):
            os.startfile(path)
        else:
            subprocess.Popen(f'explorer /select,"{path}"')
    except Exception:
        pass


# ============================================================
# Excel COM 헬퍼
# ============================================================
class ExcelApp:
    def __init__(self):
        self.excel = None

    def __enter__(self):
        pythoncom.CoInitialize()
        self.excel = win32.DispatchEx("Excel.Application")
        self.excel.Visible = False
        self.excel.DisplayAlerts = False
        self.excel.ScreenUpdating = False
        self.excel.EnableEvents = False
        try:
            self.excel.AskToUpdateLinks = False
        except Exception:
            pass
        try:
            self.excel.AutomationSecurity = 3
        except Exception:
            pass
        return self.excel

    def __exit__(self, exc_type, exc_val, exc_tb):
        try:
            if self.excel is not None:
                self.excel.Quit()
        except Exception:
            pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def open_workbook_readonly(excel, file_path):
    return excel.Workbooks.Open(
        Filename=os.path.abspath(file_path),
        UpdateLinks=0,
        ReadOnly=True,
        IgnoreReadOnlyRecommended=True,
        Notify=False,
        AddToMru=False,
        CorruptLoad=0,
    )


# ============================================================
# 검증 로직
# ============================================================
def find_template_file(root_folder):
    path = os.path.join(root_folder, TEMPLATE_FILE_NAME)
    return path if os.path.exists(path) else ""


def get_last_used_col_row2(ws):
    return ws.Cells(2, ws.Columns.Count).End(-4159).Column


def extract_headers_with_position(ws):
    last_col = get_last_used_col_row2(ws)
    headers = []
    for c in range(1, last_col + 1):
        headers.append(normalize_text(ws.Cells(2, c).Value))
    return headers


def get_duplicate_headers(headers):
    pos_map = {}
    duplicates = []
    for idx, header in enumerate(headers, start=1):
        if header == "":
            continue
        pos_map.setdefault(header, []).append(idx)
    for header, cols in pos_map.items():
        if len(cols) > 1:
            duplicates.append((header, cols))
    return duplicates


def highlight_duplicate_headers_in_template(template_path, duplicates):
    wb = load_workbook(template_path)
    ws = wb.worksheets[0]
    for _, cols in duplicates:
        for col in cols:
            ws.cell(row=2, column=col).fill = YELLOW_FILL
    wb.save(template_path)
    wb.close()


def compare_headers_exact(template_headers, actual_headers):
    max_len = max(len(template_headers), len(actual_headers))
    mismatches = []
    for i in range(max_len):
        expected = template_headers[i] if i < len(template_headers) else ""
        actual = actual_headers[i] if i < len(actual_headers) else ""
        if expected != actual:
            mismatches.append(
                {
                    "열순번": i + 1,
                    "열위치": col_num_to_letter(i + 1),
                    "기준열제목": expected,
                    "실제열제목": actual,
                }
            )
    return mismatches


def gather_excel_files(root_folder, exclude_paths=()):
    exclude_abs = {os.path.abspath(p).lower() for p in exclude_paths if p}
    files = []
    for current_root, _, file_names in os.walk(root_folder):
        for file_name in file_names:
            full_path = os.path.join(current_root, file_name)
            if not is_excel_file(full_path):
                continue
            if os.path.abspath(full_path).lower() in exclude_abs:
                continue
            if file_name in EXCLUDE_FILES:
                continue
            files.append(full_path)
    return files


# ============================================================
# 통합 로직
# ============================================================
def export_unfiltered_first_sheet(excel, file_path, temp_dir):
    wb = None
    try:
        wb = excel.Workbooks.Open(
            Filename=os.path.abspath(file_path),
            UpdateLinks=0,
            ReadOnly=True,
            IgnoreReadOnlyRecommended=True,
            Notify=False,
            AddToMru=False,
            CorruptLoad=0,
        )
        ws = wb.Worksheets(1)
        try:
            if ws.FilterMode:
                ws.ShowAllData()
        except Exception:
            pass
        try:
            if ws.AutoFilterMode and ws.FilterMode:
                ws.ShowAllData()
        except Exception:
            pass
        try:
            ws.UsedRange.EntireRow.Hidden = False
        except Exception:
            pass

        base_name = os.path.splitext(os.path.basename(file_path))[0]
        temp_file = os.path.join(temp_dir, f"{base_name}__temp_export.xlsx")
        if os.path.exists(temp_file):
            os.remove(temp_file)

        wb.SaveAs(temp_file, FileFormat=51)
        wb.Close(SaveChanges=False)
        wb = None
        return temp_file
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass


def read_sheet_data_from_xlsx(file_path):
    wb = load_workbook(filename=file_path, read_only=True, data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    if len(rows) < 2:
        return None

    headers = make_unique_headers(rows[1])
    data_rows = rows[2:] if len(rows) >= 3 else []

    cleaned_rows = []
    for row in data_rows:
        row = list(row) if row is not None else []
        if len(row) < len(headers):
            row += [None] * (len(headers) - len(row))
        else:
            row = row[: len(headers)]
        if normalize_text(row[0]) == "":
            continue
        if not any(normalize_text(v) != "" for v in row):
            continue
        cleaned_rows.append(row)

    if not cleaned_rows:
        return None

    df = pd.DataFrame(cleaned_rows, columns=headers)
    for col in REQUIRED_CHECK_COLS:
        if col not in df.columns:
            return None

    mask = is_blank_series(df["IDRC/IDC_1"]) | is_blank_series(df["IDRC/IDC_5"])
    df = df.loc[mask].copy()
    if df.empty:
        return None
    return df


def autosize_excel_columns(excel, save_path):
    wb = None
    try:
        wb = excel.Workbooks.Open(os.path.abspath(save_path))
        ws = wb.Worksheets(1)
        ws.Cells.EntireColumn.AutoFit()
        wb.Save()
        wb.Close(SaveChanges=True)
        wb = None
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass


def delete_existing_output_files(root_folder):
    removed = []
    target = os.path.join(root_folder, DEFAULT_OUTPUT_NAME)
    if os.path.exists(target):
        try:
            os.remove(target)
            removed.append(target)
        except Exception:
            pass
    return removed


# ============================================================
# 워커 (백그라운드 작업)
# ============================================================
class Worker(threading.Thread):
    """검증 또는 통합 작업을 백그라운드에서 실행."""

    def __init__(self, job, event_queue, **params):
        super().__init__(daemon=True)
        self.job = job
        self.q = event_queue
        self.params = params

    def emit(self, kind, **data):
        self.q.put({"kind": kind, **data})

    def log(self, msg, level="info"):
        self.emit("log", message=msg, level=level)

    def progress(self, current, total, label=""):
        self.emit("progress", current=current, total=total, label=label)

    def run(self):
        try:
            if self.job == "validate":
                self._run_validate()
            elif self.job == "merge":
                self._run_merge()
        except Exception as e:
            self.log(f"오류: {e}", "error")
            self.log(traceback.format_exc(), "error")
            self.emit("done", job=self.job, success=False, error=str(e))

    # ---------------- Validate ----------------
    def _run_validate(self):
        folder = self.params["folder"]

        template_path = find_template_file(folder)
        if not template_path:
            raise Exception(f'선택한 폴더 최상위에 "{TEMPLATE_FILE_NAME}" 파일이 없습니다.')

        self.log(f"폴더: {folder}")
        self.log(f"기준파일: {TEMPLATE_FILE_NAME}")

        with ExcelApp() as excel:
            # 기준 파일 열제목 읽기 + 중복 검사
            wb = None
            try:
                wb = open_workbook_readonly(excel, template_path)
                if wb.Worksheets.Count != 1:
                    raise Exception(f'"{TEMPLATE_FILE_NAME}" 파일의 시트 개수가 1개가 아닙니다.')
                ws = wb.Worksheets(1)
                template_headers = extract_headers_with_position(ws)
                if not any(h != "" for h in template_headers):
                    raise Exception(f'"{TEMPLATE_FILE_NAME}"의 2행에 열제목이 없습니다.')
                duplicates = get_duplicate_headers(template_headers)
            finally:
                if wb is not None:
                    try:
                        wb.Close(SaveChanges=False)
                    except Exception:
                        pass

            if duplicates:
                self.log("기준파일에 중복 열제목이 있습니다. 노란색 표시 후 중단합니다.", "warn")

        if duplicates:
            highlight_duplicate_headers_in_template(template_path, duplicates)
            lines = []
            for header, cols in duplicates:
                pos_text = ", ".join([f"{col_num_to_letter(c)}열({c})" for c in cols])
                lines.append(f"  • {header} → {pos_text}")
                self.log(f"중복: {header} / {pos_text}", "warn")
            self.emit(
                "done",
                job="validate",
                success=False,
                error=(
                    f'"{TEMPLATE_FILE_NAME}" 2행에 중복 열제목이 있습니다.\n'
                    "중복 셀을 노란색으로 표시했습니다. 파일 수정 후 다시 실행해주세요.\n\n"
                    + "\n".join(lines)
                ),
                template_path=template_path,
            )
            return

        # 실제 검사
        with ExcelApp() as excel:
            files = gather_excel_files(folder, exclude_paths=[template_path])
            if not files:
                raise Exception("검사할 엑셀 파일이 없습니다.")

            self.log(f"검사대상 파일 수: {len(files)}")
            self.progress(0, len(files), "검사 준비 중...")

            mismatch_results = []
            skipped_results = []
            checked_count = 0

            for i, file_path in enumerate(files, start=1):
                file_name = os.path.basename(file_path)
                self.progress(i - 1, len(files), f"검사중: {file_name}")
                self.log(f"[{i}/{len(files)}] {file_name}")

                wb = None
                try:
                    wb = open_workbook_readonly(excel, file_path)
                    checked_count += 1
                    best_sheet_name = ""
                    best_mismatches = None
                    best_count = None
                    for ws in wb.Worksheets:
                        actual_headers = extract_headers_with_position(ws)
                        mismatches = compare_headers_exact(template_headers, actual_headers)
                        if best_count is None or len(mismatches) < best_count:
                            best_count = len(mismatches)
                            best_mismatches = mismatches
                            best_sheet_name = ws.Name

                    if best_count is None:
                        skipped_results.append({"파일명": file_name, "전체경로": file_path, "사유": "시트 읽기 실패"})
                    elif best_count > 0:
                        self.log(f"  → 불일치 {best_count}건 (시트: {best_sheet_name})", "warn")
                        for mm in best_mismatches:
                            mismatch_results.append(
                                {
                                    "파일명": file_name, "전체경로": file_path, "시트명": best_sheet_name,
                                    "열순번": mm["열순번"], "열위치": mm["열위치"],
                                    "기준열제목": mm["기준열제목"], "실제열제목": mm["실제열제목"],
                                }
                            )
                    else:
                        self.log("  → 일치", "success")

                    wb.Close(SaveChanges=False)
                    wb = None
                except Exception as e:
                    skipped_results.append({"파일명": file_name, "전체경로": file_path, "사유": str(e)})
                    self.log(f"  → 건너뜀: {e}", "warn")
                finally:
                    if wb is not None:
                        try:
                            wb.Close(SaveChanges=False)
                        except Exception:
                            pass

            self.progress(len(files), len(files), "검사 완료")

        # 불일치 목록 요약 로그
        if mismatch_results:
            grouped = {}
            for row in mismatch_results:
                key = (row["파일명"], row["시트명"])
                grouped.setdefault(key, []).append(row)
            self.log("--- 불일치 상세 ---", "warn")
            shown = 0
            for (file_name, sheet_name), items in grouped.items():
                self.log(f"· {file_name} / {sheet_name}", "warn")
                for item in items:
                    self.log(
                        f"    [{item['열위치']}열] 기준='{item['기준열제목']}' / 실제='{item['실제열제목']}'",
                        "warn",
                    )
                    shown += 1
                    if shown >= 50:
                        self.log(f"  (외 {len(mismatch_results) - shown}건 생략)", "warn")
                        break
                if shown >= 50:
                    break

        self.emit(
            "done",
            job="validate",
            success=(len(mismatch_results) == 0),
            total_files=len(files),
            checked=checked_count,
            mismatch_count=len(mismatch_results),
            skipped_count=len(skipped_results),
            error=(
                None
                if len(mismatch_results) == 0
                else f"열위치 또는 열제목이 기준파일과 다릅니다. 불일치 {len(mismatch_results)}건. 로그에서 상세 내용을 확인하세요."
            ),
        )

    # ---------------- Merge ----------------
    def _run_merge(self):
        folder = self.params["folder"]
        save_path = self.params["save_path"]

        removed = delete_existing_output_files(folder)
        for t in removed:
            self.log(f"기존 파일 삭제: {t}")

        files = gather_excel_files(folder)
        if not files:
            raise Exception("통합할 엑셀 파일이 없습니다.")

        self.log(f"통합대상 파일 수: {len(files)}")
        self.progress(0, len(files), "통합 준비 중...")

        temp_dir = tempfile.mkdtemp(prefix="merge_excel_")
        result_list = []
        success_count = 0
        skipped_count = 0
        matched_row_count = 0

        try:
            with ExcelApp() as excel:
                for i, file_path in enumerate(files, start=1):
                    file_name = os.path.basename(file_path)
                    self.progress(i - 1, len(files), f"처리중: {file_name}")
                    self.log(f"[{i}/{len(files)}] {file_name}")
                    try:
                        temp_file = export_unfiltered_first_sheet(excel, file_path, temp_dir)
                        if not temp_file or not os.path.exists(temp_file):
                            raise Exception("임시 파일 생성 실패")
                        df = read_sheet_data_from_xlsx(temp_file)

                        if df is None or df.empty:
                            self.log("  → 조건일치 데이터 없음")
                            continue

                        df.insert(0, "파일명", file_name)
                        result_list.append(df)
                        success_count += 1
                        matched_row_count += len(df)
                        self.log(f"  → 완료 / 조건일치 {len(df)}건", "success")
                    except Exception as e:
                        skipped_count += 1
                        self.log(f"  → 건너뜀: {e}", "warn")

                if not result_list:
                    raise Exception("IDRC/IDC_1 또는 IDRC/IDC_5 중 하나라도 빈 행이 없습니다.")

                self.progress(len(files), len(files), "파일 저장 중...")
                result_df = pd.concat(result_list, ignore_index=True, sort=False)
                result_df.to_excel(save_path, index=False)

                self.log("열 너비 자동 조정 중...")
                autosize_excel_columns(excel, save_path)
        finally:
            shutil.rmtree(temp_dir, ignore_errors=True)

        self.log(f"통합 완료: {save_path}", "success")
        self.emit(
            "done",
            job="merge",
            success=True,
            total_files=len(files),
            success_count=success_count,
            skipped_count=skipped_count,
            matched_row_count=matched_row_count,
            result_path=save_path,
        )


# ============================================================
# UI
# ============================================================
class StepCard(tk.Frame):
    """단계 상태 카드."""

    def __init__(self, parent, number, title, desc):
        super().__init__(parent, bg=COLOR_CARD, highlightbackground=COLOR_BORDER, highlightthickness=1)
        self.number = number
        self.state = "pending"

        self.dot = tk.Label(self, text="○", font=("Segoe UI", 18, "bold"), bg=COLOR_CARD, fg=COLOR_MUTED, width=2)
        self.dot.grid(row=0, column=0, rowspan=2, padx=(14, 10), pady=12, sticky="ns")

        self.title_lbl = tk.Label(
            self, text=f"{number}. {title}", font=("Malgun Gothic", 11, "bold"),
            bg=COLOR_CARD, fg=COLOR_TEXT, anchor="w",
        )
        self.title_lbl.grid(row=0, column=1, sticky="w", pady=(10, 0))

        self.desc_lbl = tk.Label(
            self, text=desc, font=("Malgun Gothic", 9), bg=COLOR_CARD, fg=COLOR_MUTED, anchor="w",
        )
        self.desc_lbl.grid(row=1, column=1, sticky="w", pady=(2, 10))

        self.columnconfigure(1, weight=1)

    def set_state(self, state, desc=None):
        self.state = state
        mapping = {
            "pending": ("○", COLOR_MUTED),
            "running": ("◐", COLOR_PRIMARY),
            "success": ("●", COLOR_SUCCESS),
            "warn":    ("▲", COLOR_WARN),
            "error":   ("●", COLOR_ERROR),
        }
        symbol, color = mapping.get(state, mapping["pending"])
        self.dot.config(text=symbol, fg=color)
        if desc is not None:
            self.desc_lbl.config(text=desc)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("GUS-12팀 엑셀 검증/통합 도구")
        self.geometry("820x680")
        self.minsize(760, 620)
        self.configure(bg=COLOR_BG)

        # 스타일
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("TButton", font=("Malgun Gothic", 10), padding=8)
        style.configure(
            "Primary.TButton",
            font=("Malgun Gothic", 10, "bold"),
            padding=10,
            background=COLOR_PRIMARY,
            foreground="#FFFFFF",
        )
        style.map("Primary.TButton", background=[("active", "#1D4ED8"), ("disabled", "#93C5FD")])
        style.configure(
            "Success.TButton",
            font=("Malgun Gothic", 10, "bold"),
            padding=10,
            background=COLOR_SUCCESS,
            foreground="#FFFFFF",
        )
        style.map("Success.TButton", background=[("active", "#059669"), ("disabled", "#A7F3D0")])
        style.configure("TProgressbar", troughcolor="#E5E7EB", background=COLOR_PRIMARY, thickness=18)

        # 상태
        self.folder = tk.StringVar(value="")
        self.status = tk.StringVar(value="폴더를 선택하세요.")
        self.validation_ok = False
        self.worker = None
        self.event_queue = queue.Queue()
        self.last_merge_result = None

        self._build_ui()
        self.after(80, self._poll_queue)

    # ---------------- UI 빌드 ----------------
    def _build_ui(self):
        header = tk.Frame(self, bg=COLOR_BG)
        header.pack(fill="x", padx=20, pady=(18, 8))
        tk.Label(
            header, text="엑셀 검증 · 통합 도구", font=("Malgun Gothic", 17, "bold"),
            bg=COLOR_BG, fg=COLOR_TEXT,
        ).pack(anchor="w")
        tk.Label(
            header,
            text="폴더 선택 → 열제목 검증 → 자동 통합. 검증 실패 시 통합은 진행되지 않습니다.",
            font=("Malgun Gothic", 9), bg=COLOR_BG, fg=COLOR_MUTED,
        ).pack(anchor="w", pady=(2, 0))

        # 폴더 선택 영역
        folder_frame = tk.Frame(self, bg=COLOR_CARD, highlightbackground=COLOR_BORDER, highlightthickness=1)
        folder_frame.pack(fill="x", padx=20, pady=10)

        tk.Label(
            folder_frame, text="📁 대상 폴더", font=("Malgun Gothic", 10, "bold"),
            bg=COLOR_CARD, fg=COLOR_TEXT,
        ).grid(row=0, column=0, padx=14, pady=(12, 2), sticky="w")

        path_row = tk.Frame(folder_frame, bg=COLOR_CARD)
        path_row.grid(row=1, column=0, padx=14, pady=(0, 12), sticky="ew")
        folder_frame.columnconfigure(0, weight=1)

        self.path_entry = tk.Entry(
            path_row, textvariable=self.folder, font=("Malgun Gothic", 10),
            bg="#F9FAFB", relief="flat", bd=0, highlightthickness=1,
            highlightbackground=COLOR_BORDER, highlightcolor=COLOR_PRIMARY,
        )
        self.path_entry.pack(side="left", fill="x", expand=True, ipady=7, padx=(0, 8))

        ttk.Button(path_row, text="찾아보기", command=self.on_choose_folder).pack(side="left")

        # 단계 카드
        steps_frame = tk.Frame(self, bg=COLOR_BG)
        steps_frame.pack(fill="x", padx=20, pady=8)

        self.step1 = StepCard(steps_frame, 1, "열제목 검증", "기준파일(열제목.xlsx)과 모든 엑셀의 열 일치 여부 확인")
        self.step1.pack(fill="x", pady=4)
        self.step2 = StepCard(steps_frame, 2, "엑셀 통합", "IDRC/IDC_1 또는 IDRC/IDC_5가 빈 행만 추출하여 하나로 통합")
        self.step2.pack(fill="x", pady=4)

        # 진행률 + 상태
        progress_frame = tk.Frame(self, bg=COLOR_BG)
        progress_frame.pack(fill="x", padx=20, pady=(8, 4))

        self.progress_label = tk.Label(
            progress_frame, textvariable=self.status, font=("Malgun Gothic", 9),
            bg=COLOR_BG, fg=COLOR_MUTED, anchor="w",
        )
        self.progress_label.pack(fill="x", pady=(0, 4))

        self.progress = ttk.Progressbar(progress_frame, mode="determinate", maximum=100)
        self.progress.pack(fill="x")

        # 로그
        log_wrap = tk.Frame(self, bg=COLOR_BG)
        log_wrap.pack(fill="both", expand=True, padx=20, pady=(10, 6))

        tk.Label(log_wrap, text="진행 로그", font=("Malgun Gothic", 9, "bold"), bg=COLOR_BG, fg=COLOR_TEXT).pack(
            anchor="w", pady=(0, 4)
        )

        self.log_text = scrolledtext.ScrolledText(
            log_wrap, bg=COLOR_LOG_BG, fg=COLOR_LOG_FG, font=("Consolas", 9),
            relief="flat", bd=0, height=12, wrap="word", insertbackground=COLOR_LOG_FG,
        )
        self.log_text.pack(fill="both", expand=True)
        self.log_text.tag_config("info", foreground=COLOR_LOG_FG)
        self.log_text.tag_config("success", foreground="#86EFAC")
        self.log_text.tag_config("warn", foreground="#FCD34D")
        self.log_text.tag_config("error", foreground="#FCA5A5")
        self.log_text.config(state="disabled")

        # 하단 버튼
        btn_bar = tk.Frame(self, bg=COLOR_BG)
        btn_bar.pack(fill="x", padx=20, pady=(4, 16))

        self.btn_start = ttk.Button(btn_bar, text="검증 및 통합 시작", style="Primary.TButton", command=self.on_start)
        self.btn_start.pack(side="left")

        self.btn_open_result = ttk.Button(
            btn_bar, text="결과 파일 열기", command=self.on_open_result, state="disabled"
        )
        self.btn_open_result.pack(side="left", padx=(8, 0))

        self.btn_open_folder = ttk.Button(
            btn_bar, text="폴더 열기", command=self.on_open_folder, state="disabled"
        )
        self.btn_open_folder.pack(side="left", padx=(8, 0))

        self.btn_clear = ttk.Button(btn_bar, text="로그 지우기", command=self.clear_log)
        self.btn_clear.pack(side="right")

        self._log("준비 완료. 대상 폴더를 선택한 뒤 [검증 및 통합 시작]을 눌러주세요.", "info")

    # ---------------- 로그/상태 ----------------
    def _log(self, msg, level="info"):
        self.log_text.config(state="normal")
        self.log_text.insert("end", msg + "\n", level)
        self.log_text.see("end")
        self.log_text.config(state="disabled")

    def clear_log(self):
        self.log_text.config(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.config(state="disabled")

    def set_status(self, text):
        self.status.set(text)

    def set_progress(self, current, total):
        if total <= 0:
            self.progress["value"] = 0
        else:
            self.progress["value"] = (current / total) * 100

    # ---------------- 이벤트 ----------------
    def on_choose_folder(self):
        path = filedialog.askdirectory(title="폴더 선택")
        if path:
            self.folder.set(path)
            self._log(f"폴더 선택: {path}", "info")
            self.step1.set_state("pending", "기준파일(열제목.xlsx)과 모든 엑셀의 열 일치 여부 확인")
            self.step2.set_state("pending", "IDRC/IDC_1 또는 IDRC/IDC_5가 빈 행만 추출하여 하나로 통합")
            self.btn_open_result.config(state="disabled")
            self.btn_open_folder.config(state="normal")
            self.last_merge_result = None

    def on_start(self):
        folder = self.folder.get().strip()
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("폴더 미선택", "먼저 대상 폴더를 선택해주세요.")
            return
        if self.worker and self.worker.is_alive():
            return

        self.clear_log()
        self.btn_start.config(state="disabled")
        self.btn_open_result.config(state="disabled")
        self.step1.set_state("running", "검증 진행 중...")
        self.step2.set_state("pending", "검증 후 자동 진행")
        self.set_progress(0, 1)
        self.set_status("검증 시작...")
        self._log("=" * 60)
        self._log("1단계: 열제목 검증 시작")
        self._log("=" * 60)

        self.worker = Worker("validate", self.event_queue, folder=folder)
        self.worker.start()

    def _start_merge(self, folder, save_path):
        self.step2.set_state("running", "통합 진행 중...")
        self.set_progress(0, 1)
        self.set_status("통합 시작...")
        self._log("=" * 60)
        self._log("2단계: 엑셀 통합 시작")
        self._log("=" * 60)
        self.worker = Worker("merge", self.event_queue, folder=folder, save_path=save_path)
        self.worker.start()

    def on_open_result(self):
        path = self.last_merge_result
        if path and os.path.exists(path):
            open_in_explorer(path)
        else:
            messagebox.showinfo("안내", "열 결과 파일이 없습니다.")

    def on_open_folder(self):
        folder = self.folder.get().strip()
        if folder and os.path.isdir(folder):
            open_in_explorer(folder)

    # ---------------- 큐 처리 ----------------
    def _poll_queue(self):
        try:
            while True:
                ev = self.event_queue.get_nowait()
                self._handle_event(ev)
        except queue.Empty:
            pass
        self.after(80, self._poll_queue)

    def _handle_event(self, ev):
        kind = ev.get("kind")
        if kind == "log":
            self._log(ev["message"], ev.get("level", "info"))
        elif kind == "progress":
            self.set_progress(ev["current"], ev["total"])
            label = ev.get("label", "")
            if label:
                self.set_status(f"{ev['current']}/{ev['total']} · {label}")
        elif kind == "done":
            self._on_done(ev)

    def _on_done(self, ev):
        job = ev.get("job")
        success = ev.get("success", False)

        if job == "validate":
            if success:
                self.step1.set_state(
                    "success",
                    f"일치 · {ev.get('checked', 0)}/{ev.get('total_files', 0)} 파일 통과",
                )
                self.set_progress(1, 1)
                self.set_status("검증 통과 · 통합 시작 여부 확인 중")
                self._log("검증 통과. 통합을 바로 진행할까요?", "success")

                folder = self.folder.get().strip()
                proceed = messagebox.askyesno(
                    "검증 통과",
                    f"검증 결과 이상이 없습니다.\n\n"
                    f"· 검사 파일: {ev.get('total_files', 0)}개\n"
                    f"· 건너뜀: {ev.get('skipped_count', 0)}개\n\n"
                    f"바로 통합을 진행할까요?",
                )
                if not proceed:
                    self.step2.set_state("pending", "사용자가 통합을 중단함")
                    self.btn_start.config(state="normal")
                    self.set_status("대기 중")
                    self._log("사용자가 통합을 취소했습니다.", "warn")
                    return

                save_path = filedialog.asksaveasfilename(
                    title="통합 파일 저장 위치",
                    initialdir=folder,
                    initialfile=DEFAULT_OUTPUT_NAME,
                    defaultextension=".xlsx",
                    filetypes=[("Excel files", "*.xlsx")],
                )
                if not save_path:
                    self.step2.set_state("pending", "저장 경로를 선택하지 않음")
                    self.btn_start.config(state="normal")
                    self.set_status("대기 중")
                    self._log("저장 경로 미선택으로 통합이 취소되었습니다.", "warn")
                    return

                self._start_merge(folder, save_path)
            else:
                # 검증 실패
                err = ev.get("error") or "검증에 실패했습니다."
                mismatch = ev.get("mismatch_count", 0)
                self.step1.set_state("error", f"불일치 {mismatch}건 · 통합 중단")
                self.step2.set_state("pending", "검증 실패로 진행 불가")
                self.btn_start.config(state="normal")
                self.set_progress(0, 1)
                self.set_status("검증 실패")
                self._log(err, "error")
                messagebox.showwarning("검증 실패", err)

        elif job == "merge":
            if success:
                self.step2.set_state(
                    "success",
                    f"완료 · {ev.get('success_count', 0)}개 파일 · {ev.get('matched_row_count', 0)}건",
                )
                self.last_merge_result = ev.get("result_path")
                self.btn_open_result.config(state="normal")
                self.btn_start.config(state="normal")
                self.set_progress(1, 1)
                self.set_status("통합 완료")
                messagebox.showinfo(
                    "통합 완료",
                    f"통합이 완료되었습니다.\n\n"
                    f"저장 위치:\n{ev.get('result_path')}\n\n"
                    f"· 성공 파일: {ev.get('success_count', 0)}개\n"
                    f"· 건너뜀: {ev.get('skipped_count', 0)}개\n"
                    f"· 총 조건일치 행: {ev.get('matched_row_count', 0)}건",
                )
            else:
                err = ev.get("error") or "통합에 실패했습니다."
                self.step2.set_state("error", "통합 실패")
                self.btn_start.config(state="normal")
                self.set_progress(0, 1)
                self.set_status("통합 실패")
                self._log(err, "error")
                messagebox.showerror("통합 실패", err)


def main():
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
