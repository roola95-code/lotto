"""
lotto_excel_utils.py
─────────────────────────────────────────────
lotto_data.xlsx 파일의 서식 정리(추첨일, 1등당첨금) 및
다른 시트(그룹별_당첨통계 등)를 유지하면서 안전하게 저장하는 공용 유틸리티입니다.
"""

import os
import re
import sys
import pandas as pd
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


def format_draw_date(val) -> str | None:
    """추첨일을 'YYYY년 M월 D일' 형식으로 변환합니다."""
    if val is None or (isinstance(val, float) and pd.isna(val)) or pd.isna(val):
        return None

    s = str(val).strip()
    if not s or s.lower() == "nan":
        return None

    # 이미 'YYYY년 M월 D일' 형태인 경우 공백/0 정규화
    m_kr = re.match(r"^(\d{4})\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일$", s)
    if m_kr:
        y, m, d = int(m_kr.group(1)), int(m_kr.group(2)), int(m_kr.group(3))
        return f"{y}년 {m}월 {d}일"

    # 20261205.0 -> 20261205
    if re.match(r"^\d+\.0$", s):
        s = s[:-2]

    digits = re.sub(r"\D", "", s)
    if len(digits) == 8:
        y, m, d = int(digits[:4]), int(digits[4:6]), int(digits[6:8])
        if 1 <= m <= 12 and 1 <= d <= 31:
            return f"{y}년 {m}월 {d}일"

    return s


def format_prize_amount(val) -> str | None:
    """1등 당첨금을 '1,681,434,985원' 형식으로 변환합니다."""
    if val is None or (isinstance(val, float) and pd.isna(val)) or pd.isna(val):
        return None

    s = str(val).strip()
    if not s or s.lower() == "nan":
        return None

    if re.match(r"^-?\d+\.0$", s):
        s = s[:-2]

    cleaned = s.replace(",", "").replace("원", "").strip()
    if re.match(r"^-?\d+$", cleaned):
        return f"{int(cleaned):,}원"

    return s


def _to_excel_cell_value(val):
    """pandas/numpy 값을 openpyxl이 저장 가능한 파이썬 기본 타입으로 변환합니다."""
    if val is None or pd.isna(val):
        return None
    if hasattr(val, "item"):
        return val.item()
    return val


def apply_display_formats(df: pd.DataFrame) -> pd.DataFrame:
    """DataFrame의 추첨일, 1등당첨금 및 정수 컬럼을 보기 좋게 정리합니다."""
    out = df.copy()

    if "추첨일" in out.columns:
        out["추첨일"] = out["추첨일"].map(format_draw_date).astype(object)

    if "1등당첨금" in out.columns:
        out["1등당첨금"] = out["1등당첨금"].map(format_prize_amount).astype(object)

    int_cols = [
        "회차", "번호1", "번호2", "번호3", "번호4", "번호5", "번호6",
        "번호합", "앞수합", "뒷수합", "첫수합", "끝수합",
        "보너스", "1등당첨인원",
    ]
    for col in int_cols:
        if col in out.columns:
            out[col] = pd.to_numeric(out[col], errors="coerce").astype("Int64")

    return out


def auto_fit_sheet_columns(ws, min_width: int = 8, max_width: int = 44):
    """한글/영문 길이를 고려해 시트 열 너비를 자동으로 맞춥니다."""
    for col_idx in range(1, ws.max_column + 1):
        max_len = 0
        for row_idx in range(1, ws.max_row + 1):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val is None:
                continue
            text = str(val)
            # 한글 등 전각 문자는 폭을 2칸으로 근사 계산
            width = sum(2 if ord(ch) > 127 else 1 for ch in text)
            if width > max_len:
                max_len = width
        adjusted = max(min_width, min(max_len + 3, max_width))
        ws.column_dimensions[get_column_letter(col_idx)].width = adjusted


def save_main_sheet_preserving_others(df: pd.DataFrame, file_path: str):
    """
    lotto_data.xlsx의 첫 번째 시트(회차 데이터)를 업데이트하면서
    기존의 다른 시트(그룹별_당첨통계 등)는 그대로 보존합니다.
    """
    formatted_df = apply_display_formats(df)

    if os.path.exists(file_path):
        try:
            wb = openpyxl.load_workbook(file_path)
        except Exception:
            wb = openpyxl.Workbook()
        ws = wb[wb.sheetnames[0]]
        if ws.max_row > 0:
            ws.delete_rows(1, ws.max_row)
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Sheet1"

    headers = list(formatted_df.columns)
    ws.append(headers)

    # 헤더 스타일
    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    header_font = Font(bold=True)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # 데이터 행 기록
    for row_tuple in formatted_df.itertuples(index=False, name=None):
        ws.append([_to_excel_cell_value(v) for v in row_tuple])

    # 열별 정렬 정리
    col_names = {name: idx + 1 for idx, name in enumerate(headers)}
    right_cols = {"1등당첨금"}
    left_cols = {"연속미발생_Top10", "추천당첨결과"}
    for r in range(2, ws.max_row + 1):
        for name, c_idx in col_names.items():
            cell = ws.cell(row=r, column=c_idx)
            if name in right_cols:
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif name in left_cols:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center")

    auto_fit_sheet_columns(ws)
    wb.active = 0

    try:
        wb.save(file_path)
    except PermissionError:
        print()
        print("=" * 50)
        print("[오류] 파일 저장 실패!")
        print(f"  '{file_path}' 파일이 현재 Excel에서 열려 있습니다.")
        print("  Excel을 닫은 후 다시 실행해 주세요.")
        print("=" * 50)
        sys.exit(1)
