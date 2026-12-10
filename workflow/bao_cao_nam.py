# -*- coding: utf-8 -*-
"""
TỔNG HỢP BÁO CÁO DOANH SỐ NĂM 2026 SO SÁNH 2025 & MỤC TIÊU 2027
==================================================================
- Đọc dữ liệu thô 2025 từ thư mục DL tho 2025 (*.xls)
- Đọc dữ liệu thô 2026 từ Bao_cao_doanh_so_nam_2026_Tong_ket.xlsx
- Dùng file cường.xlsx làm template:
  + Giữ nguyên Bảng 1 (MỤC TIÊU PHÁT TRIỂN SỐ LƯỢNG CỬA HÀNG)
  + Cập nhật Bảng 2 (MỤC TIÊU DOANH THU & DOANH SỐ SO VỚI CÙNG KỲ 2026):
    mỗi mã NQ 1 dòng, bỏ cột Mục tiêu 2026, KQKD 2026 đếm Số Tháng KD từ dữ liệu thô,
    Mục Tiêu Dự Kiến 2027: Số Tháng KD = 12, Sản Lượng & Doanh Thu = 2026 + 4%
  + Cập nhật Bảng 3 (THỰC TẾ DOANH THU & DOANH SỐ SO VỚI CÙNG KỲ 2025)
  + Thêm biểu đồ trực quan hóa trên từng sheet quản lý (Cường, Thế, Tuyết)
  + Thêm 2 sheet dữ liệu thô: DuLieuTho_2025 và DuLieuTho_2026
"""
from __future__ import annotations

import os
import sys
from collections import defaultdict
from typing import Dict, List, Tuple

import openpyxl
import xlrd
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.axis import ChartLines
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

THIS_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT_DIR = os.path.dirname(THIS_DIR)
if THIS_DIR not in sys.path:
    sys.path.insert(0, THIS_DIR)

from viet_restore import detect_encoding, to_unicode  # noqa: E402

# Paths
DIR_2025 = r"c:\Users\Admin\Downloads\DL tho 2025\DL tho 2025"
FILE_2026 = os.path.join(ROOT_DIR, "Bao_cao_doanh_so_nam_2026_Tong_ket.xlsx")
TEMPLATE_FILE = r"C:\Users\Admin\Downloads\cường.xlsx"
OUTPUT_FILE = os.path.join(ROOT_DIR, "output", "Bao_cao_doanh_so_nam_2026_2027_v7.xlsx")

NO_TARGET_2027 = {"F5-174", "F5-274", "F6-285", "F3-078"}
SHARED_PAIR = ("F3-097", "F3-203")

# Styling
FONT_NAME = "Calibri"
FILL_NAVY = PatternFill("solid", fgColor="1F4E78", bgColor="1F4E78")
FILL_SUBHDR = PatternFill("solid", fgColor="2F5597", bgColor="2F5597")
FILL_ICE = PatternFill("solid", fgColor="D9E1F2", bgColor="D9E1F2")
FILL_ZEBRA = PatternFill("solid", fgColor="F7F9FC", bgColor="F7F9FC")
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF", bgColor="FFFFFF")
FILL_GREEN = PatternFill("solid", fgColor="E2EFDA", bgColor="E2EFDA")
FILL_AMBER = PatternFill("solid", fgColor="FFF2CC", bgColor="FFF2CC")

FONT_TITLE = Font(name=FONT_NAME, size=14, bold=True, color="FFFFFF")
FONT_SECTION = Font(name=FONT_NAME, size=11, bold=True, color="1F4E78")
FONT_HDR = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
FONT_SUBHDR = Font(name=FONT_NAME, size=10, bold=True, color="1F4E78")
FONT_DATA = Font(name=FONT_NAME, size=10, bold=False, color="1E293B")
FONT_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="1E293B")
FONT_NOTE_HDR = Font(name=FONT_NAME, size=10, bold=True, color="1F4E78")

THIN_SIDE = Side(style="thin", color="BFBFBF")
MED_NAVY = Side(style="medium", color="1F4E78")
DOUBLE_SIDE = Side(style="double", color="1F4E78")

BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_TOTAL = Border(left=THIN_SIDE, right=THIN_SIDE, top=MED_NAVY, bottom=DOUBLE_SIDE)

FMT_INT = "#,##0"
FMT_DEC = "#,##0.0"
FMT_PCT = "0.0%"
FMT_MONTH = '"Tháng "0'


def style_cell(cell, font=None, fill=None, alignment=None, border=None, num_fmt=None):
    if font is not None:
        cell.font = font
    if fill is not None:
        cell.fill = fill
    if alignment is not None:
        cell.alignment = alignment
    if border is not None:
        cell.border = border
    if num_fmt is not None:
        cell.number_format = num_fmt


def load_2026_data() -> Tuple[Dict[str, Tuple[str, str]], List[dict]]:
    """
    Returns:
      - store_meta: {ma_nq: (ten_nq, quan_ly_nq)} from 'Tổng kết'
      - raw_2026: list of dicts for each (month, ma_nq) row across Tháng 01..12
    """
    wb = openpyxl.load_workbook(FILE_2026, data_only=False)
    ws_tk = wb["Tổng kết"]
    store_meta: Dict[str, Tuple[str, str]] = {}
    for r in range(5, ws_tk.max_row + 1):
        code = ws_tk.cell(r, 2).value
        name = ws_tk.cell(r, 3).value
        sup = ws_tk.cell(r, 4).value
        if code and not str(code).strip().upper().startswith("TỔNG"):
            c = str(code).strip()
            n = str(name).strip() if name else ""
            s = str(sup).strip() if sup else ""
            store_meta[c] = (n, s)

    raw_2026: List[dict] = []
    for m in range(1, 13):
        ws = wb[f"Tháng {m:02d}"]
        for r in range(2, ws.max_row + 1):
            name = ws.cell(r, 1).value
            code = ws.cell(r, 2).value
            sup_row = ws.cell(r, 3).value
            if not code or str(name or "").strip().upper() == "TỔNG":
                continue
            c = str(code).strip()
            n = to_unicode(str(name).strip()) if name else store_meta.get(c, ("", ""))[0]
            # Use authoritative supporter from Tổng kết if available
            s = store_meta[c][1] if c in store_meta and store_meta[c][1] else (to_unicode(str(sup_row).strip()) if sup_row else "")
            ham = float(ws.cell(r, 4).value or 0)
            sw = float(ws.cell(r, 5).value or 0)
            pita = float(ws.cell(r, 6).value or 0)
            hd = float(ws.cell(r, 7).value or 0)
            rev = float(ws.cell(r, 9).value or 0)
            raw_2026.append({
                "month": m,
                "code": c,
                "name": n,
                "sup": s,
                "ham": ham,
                "sw": sw,
                "pita": pita,
                "hd": hd,
                "rev": rev,
            })
    return store_meta, raw_2026


def load_2025_data(store_meta: Dict[str, Tuple[str, str]]) -> List[dict]:
    """
    Reads all 12 monthly .xls files from DIR_2025, converts TCVN3 -> Unicode,
    maps Quản lý NQ from 2026 store_meta, calculates bread equivalent & active store flag.
    """
    raw_2025: List[dict] = []
    # First pass: collect rows and track which (month, code) has >0 sales
    month_code_has_sales: Dict[Tuple[int, str], bool] = defaultdict(bool)
    temp_rows: List[dict] = []

    for m in range(1, 13):
        fpath = os.path.join(DIR_2025, f"thang {m:02d}.xls")
        if not os.path.exists(fpath):
            continue
        wb = xlrd.open_workbook(fpath)
        ws = wb.sheet_by_index(0)
        # Detect encoding from sample text in this sheet (2025 .xls files use TCVN3)
        sample_texts = []
        for sr in range(1, min(ws.nrows, 100)):
            sample_texts.append(str(ws.cell_value(sr, 1) or ""))
            sample_texts.append(str(ws.cell_value(sr, 3) or ""))
        enc = detect_encoding(sample_texts)
        for r in range(1, ws.nrows):
            code = str(ws.cell_value(r, 0) or "").strip()
            if not code:
                continue
            ten_nhom = to_unicode(str(ws.cell_value(r, 1) or ""), enc).strip()
            ma_vt = str(ws.cell_value(r, 2) or "").strip()
            ten_vt = to_unicode(str(ws.cell_value(r, 3) or ""), enc).strip()
            dv_vt = to_unicode(str(ws.cell_value(r, 4) or ""), enc).strip()
            so_luong = float(ws.cell_value(r, 5) or 0)
            thanh_tien = float(ws.cell_value(r, 6) or 0)
            don_gia = (thanh_tien / so_luong) if so_luong else 0.0

            bread = 0.0
            if ma_vt in ("1001", "1003", "1004"):
                bread = so_luong
            elif ma_vt == "1002":
                bread = so_luong / 2.0

            sup = store_meta[code][1] if code in store_meta else "(không có trong 2026)"
            if thanh_tien > 0 or bread > 0:
                month_code_has_sales[(m, code)] = True

            temp_rows.append({
                "month": m,
                "code": code,
                "name": ten_nhom,
                "sup": sup,
                "ma_vt": ma_vt,
                "ten_vt": ten_vt,
                "dv_vt": dv_vt,
                "qty": so_luong,
                "price": don_gia,
                "rev": thanh_tien,
                "bread": bread,
            })

    seen_active = set()
    for row in temp_rows:
        key = (row["month"], row["code"])
        if month_code_has_sales.get(key, False) and key not in seen_active:
            row["is_active"] = 1
            seen_active.add(key)
        else:
            row["is_active"] = 0
        raw_2025.append(row)

    return raw_2025


def extract_notes(ws, start_row: int) -> List[List[str]]:
    """Extracts qualitative note blocks from template sheet starting at start_row."""
    notes = []
    for r in range(start_row, ws.max_row + 1):
        a = ws.cell(r, 1).value
        b = ws.cell(r, 2).value
        txt = ""
        if b is not None and str(b).strip():
            txt = str(b).strip()
        elif a is not None and str(a).strip():
            txt = str(a).strip()
        if txt:
            notes.append(txt)
    return notes


def clear_below_row(ws, from_row: int):
    """Unmerges all merged ranges starting at or below from_row and clears cell values/styles."""
    to_unmerge = [rng for rng in list(ws.merged_cells.ranges) if rng.min_row >= from_row]
    for rng in to_unmerge:
        ws.unmerge_cells(str(rng))

    empty_border = Border()
    empty_fill = PatternFill(fill_type=None)
    for r in range(from_row, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            cell.value = None
            cell.border = empty_border
            cell.fill = empty_fill
            cell.number_format = "General"


def style_title_and_table1(ws, table1_end_row: int):
    """Applies the same corporate styling as Tables 2 & 3 to the sheet title and Table 1."""
    # Row 1: Main Title Banner
    ws.row_dimensions[1].height = 30
    if "A1:AA1" not in [str(m) for m in ws.merged_cells.ranges]:
        # Unmerge any partial merge on row 1 first
        for rng in list(ws.merged_cells.ranges):
            if rng.min_row == 1 and rng.max_row == 1:
                ws.unmerge_cells(str(rng))
        ws.merge_cells("A1:AA1")
    for cc in range(1, 28):
        style_cell(
            ws.cell(1, cc),
            font=FONT_TITLE,
            fill=FILL_NAVY,
            alignment=Alignment(horizontal="center", vertical="center"),
        )

    # Row 2: Section 1 Header
    ws.row_dimensions[2].height = 22
    style_cell(ws.cell(2, 1), font=FONT_SECTION, alignment=Alignment(horizontal="center", vertical="center"))
    style_cell(ws.cell(2, 2), font=FONT_SECTION, alignment=Alignment(horizontal="left", vertical="center"))

    # Rows 3..5: Table 1 Multi-row Headers
    for rr in (3, 4, 5):
        ws.row_dimensions[rr].height = 22
        fill = FILL_NAVY if rr == 3 else FILL_SUBHDR
        for cc in range(1, 28):
            style_cell(
                ws.cell(rr, cc),
                font=FONT_HDR,
                fill=fill,
                alignment=Alignment(horizontal="center", vertical="center", wrap_text=True),
                border=BORDER_CELL,
            )

    # Rows 6..(table1_end_row - 1): Data rows
    for idx, rr in enumerate(range(6, table1_end_row), start=1):
        ws.row_dimensions[rr].height = 20
        fill = FILL_ZEBRA if idx % 2 == 0 else FILL_WHITE
        for cc in range(1, 28):
            if cc == 2:
                align = Alignment(horizontal="left", vertical="center")
                font = FONT_BOLD
                nfmt = None
            elif cc == 27:
                align = Alignment(horizontal="left", vertical="center", wrap_text=True)
                font = FONT_DATA
                nfmt = None
            else:
                align = Alignment(horizontal="center", vertical="center")
                font = FONT_DATA
                nfmt = FMT_INT
            style_cell(ws.cell(rr, cc), font=font, fill=fill, alignment=align, border=BORDER_CELL, num_fmt=nfmt)

    # Total row (table1_end_row)
    ws.row_dimensions[table1_end_row].height = 22
    for cc in range(1, 28):
        align = Alignment(horizontal="left" if cc in (2, 27) else "center", vertical="center")
        nfmt = None if cc in (1, 2, 27) else FMT_INT
        style_cell(ws.cell(table1_end_row, cc), font=FONT_BOLD, fill=FILL_ICE, alignment=align, border=BORDER_TOTAL, num_fmt=nfmt)


def build_supporter_sheet(
    ws,
    supporter: str,
    table1_end_row: int,
    notes_start_row: int,
    stores: List[Tuple[str, str]],
):
    """
    Keeps Table 1 (rows 1..table1_end_row) data/formulas as is and applies uniform styling.
    Rebuilds Table 2, Table 3, qualitative notes, and adds optimized monthly charts.
    """
    notes = extract_notes(ws, notes_start_row)
    style_title_and_table1(ws, table1_end_row)
    clear_below_row(ws, table1_end_row + 1)

    # ------------------------------------------------------------------
    # TABLE 2: MỤC TIÊU DOANH THU & DOANH SỐ SO VỚI CÙNG KỲ 2026 :
    # ------------------------------------------------------------------
    r = table1_end_row + 2
    ws.row_dimensions[r].height = 22
    ws.cell(r, 1, 2)
    style_cell(ws.cell(r, 1), font=FONT_SECTION, alignment=Alignment(horizontal="center", vertical="center"))
    ws.cell(r, 2, "MỤC TIÊU DOANH THU & DOANH SỐ SO VỚI CÙNG KỲ 2026 :")
    style_cell(ws.cell(r, 2), font=FONT_SECTION, alignment=Alignment(horizontal="left", vertical="center"))

    hdr1_r = r + 1
    hdr2_r = r + 2

    # Headers Row 1 (removed 4% column; Ghi chú is now col 10)
    ws.cell(hdr1_r, 1, "STT")
    ws.cell(hdr1_r, 2, "Mã NQ")
    ws.cell(hdr1_r, 3, "Cửa Hàng NQ Đã Có")
    ws.cell(hdr1_r, 4, "KQKD 2026")
    ws.cell(hdr1_r, 7, "Mục Tiêu Dự Kiến 2027")
    ws.cell(hdr1_r, 10, "Ghi chú")

    # Headers Row 2
    sub_hdrs = {
        4: "Sản Lượng",
        5: "Số Tháng KD",
        6: "Thực tế\nDoanh Thu",
        7: "SẢN LƯỢNG",
        8: "Số Tháng KD",
        9: "Doanh Thu",
    }
    for c, txt in sub_hdrs.items():
        ws.cell(hdr2_r, c, txt)

    # Merge headers
    ws.merge_cells(start_row=hdr1_r, start_column=1, end_row=hdr2_r, end_column=1)
    ws.merge_cells(start_row=hdr1_r, start_column=2, end_row=hdr2_r, end_column=2)
    ws.merge_cells(start_row=hdr1_r, start_column=3, end_row=hdr2_r, end_column=3)
    ws.merge_cells(start_row=hdr1_r, start_column=4, end_row=hdr1_r, end_column=6)
    ws.merge_cells(start_row=hdr1_r, start_column=7, end_row=hdr1_r, end_column=9)
    ws.merge_cells(start_row=hdr1_r, start_column=10, end_row=hdr2_r, end_column=10)

    for rr in (hdr1_r, hdr2_r):
        ws.row_dimensions[rr].height = 24
        for cc in range(1, 11):
            fill = FILL_NAVY if rr == hdr1_r else FILL_SUBHDR
            style_cell(
                ws.cell(rr, cc),
                font=FONT_HDR,
                fill=fill,
                alignment=Alignment(horizontal="center", vertical="center", wrap_text=True),
                border=BORDER_CELL,
            )

    t2_start = hdr2_r + 1
    for idx, (code, name) in enumerate(stores, start=1):
        rr = t2_start + idx - 1
        fill = FILL_ZEBRA if idx % 2 == 0 else FILL_WHITE
        ws.row_dimensions[rr].height = 20

        ws.cell(rr, 1, idx)
        ws.cell(rr, 2, code)
        ws.cell(rr, 3, name)

        if code in SHARED_PAIR:
            other = SHARED_PAIR[1] if code == SHARED_PAIR[0] else SHARED_PAIR[0]
            ws.cell(rr, 4, f'=(SUMIFS(DuLieuTho_2026!$I:$I, DuLieuTho_2026!$B:$B, "{SHARED_PAIR[0]}")+SUMIFS(DuLieuTho_2026!$I:$I, DuLieuTho_2026!$B:$B, "{SHARED_PAIR[1]}"))/2')
            ws.cell(rr, 5, f'=COUNTIFS(DuLieuTho_2026!$B:$B, $B{rr}, DuLieuTho_2026!$I:$I, ">0")')
            ws.cell(rr, 6, f'=(SUMIFS(DuLieuTho_2026!$J:$J, DuLieuTho_2026!$B:$B, "{SHARED_PAIR[0]}")+SUMIFS(DuLieuTho_2026!$J:$J, DuLieuTho_2026!$B:$B, "{SHARED_PAIR[1]}"))/2')
            note_txt = f"Chia sẻ 50/50 với {other}"
        else:
            ws.cell(rr, 4, f"=SUMIFS(DuLieuTho_2026!$I:$I, DuLieuTho_2026!$B:$B, $B{rr})")
            ws.cell(rr, 5, f'=COUNTIFS(DuLieuTho_2026!$B:$B, $B{rr}, DuLieuTho_2026!$I:$I, ">0")')
            ws.cell(rr, 6, f"=SUMIFS(DuLieuTho_2026!$J:$J, DuLieuTho_2026!$B:$B, $B{rr})")
            note_txt = None

        if code in NO_TARGET_2027:
            ws.cell(rr, 7, 0)
            ws.cell(rr, 8, None)
            ws.cell(rr, 9, 0)
            note_txt = "Không tính mục tiêu 2027"
        else:
            ws.cell(rr, 7, f"=ROUND(D{rr}*1.04,-2)")
            ws.cell(rr, 8, 12)
            ws.cell(rr, 9, f"=ROUND(F{rr}*1.04,-6)")
        ws.cell(rr, 10, note_txt)

        style_cell(ws.cell(rr, 1), font=FONT_DATA, fill=fill, alignment=Alignment(horizontal="center", vertical="center"), border=BORDER_CELL, num_fmt=FMT_INT)
        style_cell(ws.cell(rr, 2), font=FONT_BOLD, fill=fill, alignment=Alignment(horizontal="center", vertical="center"), border=BORDER_CELL)
        style_cell(ws.cell(rr, 3), font=FONT_DATA, fill=fill, alignment=Alignment(horizontal="left", vertical="center"), border=BORDER_CELL)
        style_cell(ws.cell(rr, 4), font=FONT_DATA, fill=fill, alignment=Alignment(horizontal="right", vertical="center"), border=BORDER_CELL, num_fmt=FMT_INT)
        style_cell(ws.cell(rr, 5), font=FONT_DATA, fill=fill, alignment=Alignment(horizontal="center", vertical="center"), border=BORDER_CELL, num_fmt=FMT_INT)
        style_cell(ws.cell(rr, 6), font=FONT_DATA, fill=fill, alignment=Alignment(horizontal="right", vertical="center"), border=BORDER_CELL, num_fmt=FMT_INT)
        style_cell(ws.cell(rr, 7), font=FONT_DATA, fill=FILL_GREEN, alignment=Alignment(horizontal="right", vertical="center"), border=BORDER_CELL, num_fmt=FMT_INT)
        style_cell(ws.cell(rr, 8), font=FONT_DATA, fill=FILL_GREEN, alignment=Alignment(horizontal="center", vertical="center"), border=BORDER_CELL, num_fmt=FMT_INT)
        style_cell(ws.cell(rr, 9), font=FONT_DATA, fill=FILL_GREEN, alignment=Alignment(horizontal="right", vertical="center"), border=BORDER_CELL, num_fmt=FMT_INT)
        style_cell(ws.cell(rr, 10), font=FONT_DATA, fill=fill, alignment=Alignment(horizontal="left", vertical="center"), border=BORDER_CELL)

    t2_end = t2_start + len(stores) - 1
    t2_tot = t2_end + 1
    ws.row_dimensions[t2_tot].height = 22
    ws.cell(t2_tot, 1, None)
    ws.cell(t2_tot, 2, "Tổng")
    ws.cell(t2_tot, 3, f"{len(stores)} cửa hàng")
    ws.cell(t2_tot, 4, f"=SUM(D{t2_start}:D{t2_end})")
    ws.cell(t2_tot, 5, f"=AVERAGE(E{t2_start}:E{t2_end})")
    ws.cell(t2_tot, 6, f"=SUM(F{t2_start}:F{t2_end})")
    ws.cell(t2_tot, 7, f"=SUM(G{t2_start}:G{t2_end})")
    ws.cell(t2_tot, 8, f"=AVERAGE(H{t2_start}:H{t2_end})")
    ws.cell(t2_tot, 9, f"=SUM(I{t2_start}:I{t2_end})")
    ws.cell(t2_tot, 10, None)

    for cc in range(1, 11):
        align = Alignment(horizontal="center" if cc in (1, 2, 5, 8) else ("left" if cc in (3, 10) else "right"), vertical="center")
        nfmt = FMT_DEC if cc in (5, 8) else (FMT_INT if cc in (4, 6, 7, 9) else None)
        style_cell(ws.cell(t2_tot, cc), font=FONT_BOLD, fill=FILL_ICE, alignment=align, border=BORDER_TOTAL, num_fmt=nfmt)

    # ------------------------------------------------------------------
    # TABLE 3: THỰC TẾ DOANH THU & DOANH SỐ SO VỚI CÙNG KỲ 2025
    # ------------------------------------------------------------------
    t3_title_r = t2_tot + 2
    ws.cell(t3_title_r, 1, 3)
    style_cell(ws.cell(t3_title_r, 1), font=FONT_SECTION, alignment=Alignment(horizontal="center", vertical="center"))
    ws.cell(t3_title_r, 2, "THỰC TẾ DOANH THU & DOANH SỐ SO VỚI CÙNG KỲ 2025")
    style_cell(ws.cell(t3_title_r, 2), font=FONT_SECTION, alignment=Alignment(horizontal="left", vertical="center"))

    t3_h1 = t3_title_r + 1
    t3_h2 = t3_title_r + 2

    ws.cell(t3_h1, 1, "STT")
    ws.cell(t3_h1, 2, "Tháng")
    ws.cell(t3_h1, 3, "2025")
    ws.cell(t3_h1, 7, "2026")
    ws.cell(t3_h1, 11, "Mục tiêu 2027")
    ws.cell(t3_h1, 15, "So sánh cùng kì %")

    t3_sub = {
        3: "SL bán", 4: "SL CH", 5: "Doanh Thu", 6: "BQ SL trong tháng",
        7: "SL bán", 8: "SL CH", 9: "Doanh Thu", 10: "BQ SL trong tháng",
        11: "SL bán", 12: "SL CH", 13: "Doanh Thu", 14: "BQ SL trong tháng",
        15: "% SL", 16: "% CH", 17: "% DT",
    }
    for c, txt in t3_sub.items():
        ws.cell(t3_h2, c, txt)

    ws.merge_cells(start_row=t3_h1, start_column=1, end_row=t3_h2, end_column=1)
    ws.merge_cells(start_row=t3_h1, start_column=2, end_row=t3_h2, end_column=2)
    ws.merge_cells(start_row=t3_h1, start_column=3, end_row=t3_h1, end_column=6)
    ws.merge_cells(start_row=t3_h1, start_column=7, end_row=t3_h1, end_column=10)
    ws.merge_cells(start_row=t3_h1, start_column=11, end_row=t3_h1, end_column=14)
    ws.merge_cells(start_row=t3_h1, start_column=15, end_row=t3_h1, end_column=17)

    for rr in (t3_h1, t3_h2):
        ws.row_dimensions[rr].height = 24
        for cc in range(1, 18):
            fill = FILL_NAVY if rr == t3_h1 else FILL_SUBHDR
            style_cell(
                ws.cell(rr, cc),
                font=FONT_HDR,
                fill=fill,
                alignment=Alignment(horizontal="center", vertical="center", wrap_text=True),
                border=BORDER_CELL,
            )

    excl_25 = ', '.join(f'DuLieuTho_2025!$B:$B, "<>{c}"' for c in sorted(NO_TARGET_2027))
    excl_26 = ', '.join(f'DuLieuTho_2026!$B:$B, "<>{c}"' for c in sorted(NO_TARGET_2027))

    t3_start = t3_h2 + 1
    t3_end = t3_start + 11
    for m in range(1, 13):
        rr = t3_start + m - 1
        fill = FILL_ZEBRA if m % 2 == 0 else FILL_WHITE
        ws.row_dimensions[rr].height = 20

        ws.cell(rr, 1, m)
        ws.cell(rr, 2, m)
        # 2025 (C..F) - excluding NO_TARGET_2027, 24 sale days/month, rounded
        ws.cell(rr, 3, f'=SUMIFS(DuLieuTho_2025!$K:$K, DuLieuTho_2025!$A:$A, $B{rr}, DuLieuTho_2025!$D:$D, "{supporter}", {excl_25})')
        ws.cell(rr, 4, f'=SUMIFS(DuLieuTho_2025!$L:$L, DuLieuTho_2025!$A:$A, $B{rr}, DuLieuTho_2025!$D:$D, "{supporter}", {excl_25})')
        ws.cell(rr, 5, f'=SUMIFS(DuLieuTho_2025!$J:$J, DuLieuTho_2025!$A:$A, $B{rr}, DuLieuTho_2025!$D:$D, "{supporter}", {excl_25})')
        ws.cell(rr, 6, f"=IF(D{rr}>0,ROUND(C{rr}/D{rr}/24,0),0)")
        # 2026 (G..J) - excluding NO_TARGET_2027, 24 sale days/month, rounded
        ws.cell(rr, 7, f'=SUMIFS(DuLieuTho_2026!$I:$I, DuLieuTho_2026!$A:$A, $B{rr}, DuLieuTho_2026!$D:$D, "{supporter}", {excl_26})')
        ws.cell(rr, 8, f'=COUNTIFS(DuLieuTho_2026!$A:$A, $B{rr}, DuLieuTho_2026!$D:$D, "{supporter}", DuLieuTho_2026!$I:$I, ">0", {excl_26})')
        ws.cell(rr, 9, f'=SUMIFS(DuLieuTho_2026!$J:$J, DuLieuTho_2026!$A:$A, $B{rr}, DuLieuTho_2026!$D:$D, "{supporter}", {excl_26})')
        ws.cell(rr, 10, f"=IF(H{rr}>0,ROUND(G{rr}/H{rr}/24,0),0)")
        # 2027 Target (K..N): Month 1..11 rounded; Month 12 reconciles exact total with Table 2
        if m < 12:
            ws.cell(rr, 11, f"=ROUND(G{rr}*1.04,-2)")
            ws.cell(rr, 13, f"=ROUND(I{rr}*1.04,-6)")
        else:
            ws.cell(rr, 11, f"=G{t2_tot}-SUM(K{t3_start}:K{t3_end - 1})")
            ws.cell(rr, 13, f"=I{t2_tot}-SUM(M{t3_start}:M{t3_end - 1})")
        ws.cell(rr, 12, f"=H{rr}")
        ws.cell(rr, 14, f"=IF(L{rr}>0,ROUND(K{rr}/L{rr}/24,0),0)")
        # YoY % (2026 vs 2025) (O..Q)
        ws.cell(rr, 15, f"=IF(C{rr}>0,(G{rr}-C{rr})/C{rr},0)")
        ws.cell(rr, 16, f"=IF(D{rr}>0,(H{rr}-D{rr})/D{rr},0)")
        ws.cell(rr, 17, f"=IF(E{rr}>0,(I{rr}-E{rr})/E{rr},0)")

        style_cell(ws.cell(rr, 1), font=FONT_DATA, fill=fill, alignment=Alignment(horizontal="center", vertical="center"), border=BORDER_CELL, num_fmt=FMT_INT)
        style_cell(ws.cell(rr, 2), font=FONT_BOLD, fill=fill, alignment=Alignment(horizontal="center", vertical="center"), border=BORDER_CELL, num_fmt=FMT_MONTH)
        for cc in range(3, 18):
            c_fill = FILL_GREEN if cc in (11, 12, 13, 14) else (FILL_AMBER if cc in (15, 16, 17) else fill)
            nfmt = FMT_PCT if cc in (15, 16, 17) else FMT_INT
            align = Alignment(horizontal="center" if cc in (4, 8, 12) else "right", vertical="center")
            style_cell(ws.cell(rr, cc), font=FONT_DATA, fill=c_fill, alignment=align, border=BORDER_CELL, num_fmt=nfmt)

    t3_tot = t3_end + 1
    ws.row_dimensions[t3_tot].height = 22
    ws.cell(t3_tot, 1, "Tổng")
    ws.merge_cells(start_row=t3_tot, start_column=1, end_row=t3_tot, end_column=2)
    ws.cell(t3_tot, 3, f"=SUM(C{t3_start}:C{t3_end})")
    ws.cell(t3_tot, 4, f"=AVERAGE(D{t3_start}:D{t3_end})")
    ws.cell(t3_tot, 5, f"=SUM(E{t3_start}:E{t3_end})")
    ws.cell(t3_tot, 6, f"=ROUND(AVERAGE(F{t3_start}:F{t3_end}),0)")
    ws.cell(t3_tot, 7, f"=SUM(G{t3_start}:G{t3_end})")
    ws.cell(t3_tot, 8, f"=AVERAGE(H{t3_start}:H{t3_end})")
    ws.cell(t3_tot, 9, f"=SUM(I{t3_start}:I{t3_end})")
    ws.cell(t3_tot, 10, f"=ROUND(AVERAGE(J{t3_start}:J{t3_end}),0)")
    ws.cell(t3_tot, 11, f"=SUM(K{t3_start}:K{t3_end})")
    ws.cell(t3_tot, 12, f"=AVERAGE(L{t3_start}:L{t3_end})")
    ws.cell(t3_tot, 13, f"=SUM(M{t3_start}:M{t3_end})")
    ws.cell(t3_tot, 14, f"=ROUND(AVERAGE(N{t3_start}:N{t3_end}),0)")
    ws.cell(t3_tot, 15, f"=IF(C{t3_tot}>0,(G{t3_tot}-C{t3_tot})/C{t3_tot},0)")
    ws.cell(t3_tot, 16, f"=IF(D{t3_tot}>0,(H{t3_tot}-D{t3_tot})/D{t3_tot},0)")
    ws.cell(t3_tot, 17, f"=IF(E{t3_tot}>0,(I{t3_tot}-E{t3_tot})/E{t3_tot},0)")

    for cc in range(1, 18):
        nfmt = FMT_PCT if cc in (15, 16, 17) else (FMT_DEC if cc in (4, 8, 12) else (FMT_INT if cc >= 3 else None))
        align = Alignment(horizontal="center" if cc in (1, 2, 4, 8, 12) else "right", vertical="center")
        style_cell(ws.cell(t3_tot, cc), font=FONT_BOLD, fill=FILL_ICE, alignment=align, border=BORDER_TOTAL, num_fmt=nfmt)

    # ------------------------------------------------------------------
    # CHARTS (3 charts below Table 3 with generous spacing)
    # ------------------------------------------------------------------
    chart_row1 = t3_tot + 2
    chart_row2 = chart_row1 + 24
    cats = Reference(ws, min_col=2, min_row=t3_start, max_row=t3_end)

    # Chart 1 (Top-Left): Monthly Revenue (2025 vs 2026 vs 2027 Target)
    c_rev = BarChart()
    c_rev.type = "col"
    c_rev.grouping = "clustered"
    c_rev.overlap = -20
    c_rev.gapWidth = 150
    c_rev.title = f"Doanh Thu Theo Tháng (Triệu VND): 2025 - 2026 - 2027 ({supporter})"
    c_rev.title.overlay = False
    c_rev.legend.position = "t"
    c_rev.legend.overlay = False
    c_rev.x_axis.delete = False
    c_rev.x_axis.tickLblPos = "low"
    c_rev.y_axis.delete = False
    c_rev.y_axis.number_format = '#,##0,,'
    c_rev.y_axis.majorGridlines = ChartLines()
    c_rev.width = 18
    c_rev.height = 11
    for col_idx, title, color in [(5, "2025", "5B9BD5"), (9, "2026", "1F4E78"), (13, "Mục tiêu 2027 (+4%)", "70AD47")]:
        data_ref = Reference(ws, min_col=col_idx, min_row=t3_start, max_row=t3_end)
        s = openpyxl.chart.Series(data_ref, title=title)
        s.graphicalProperties.solidFill = color
        c_rev.series.append(s)
    c_rev.set_categories(cats)
    ws.add_chart(c_rev, f"A{chart_row1}")

    # Chart 2 (Top-Right): Monthly Bread Quantity (2025 vs 2026 vs 2027 Target)
    c_qty = BarChart()
    c_qty.type = "col"
    c_qty.grouping = "clustered"
    c_qty.overlap = -20
    c_qty.gapWidth = 150
    c_qty.title = f"Sản Lượng Bánh Theo Tháng (Cái): 2025 - 2026 - 2027 ({supporter})"
    c_qty.title.overlay = False
    c_qty.legend.position = "t"
    c_qty.legend.overlay = False
    c_qty.x_axis.delete = False
    c_qty.x_axis.tickLblPos = "low"
    c_qty.y_axis.delete = False
    c_qty.y_axis.number_format = "#,##0"
    c_qty.y_axis.majorGridlines = ChartLines()
    c_qty.width = 18
    c_qty.height = 11
    for col_idx, title, color in [(3, "2025", "A5A5A5"), (7, "2026", "2E75B6"), (11, "Mục tiêu 2027 (+4%)", "ED7D31")]:
        data_ref = Reference(ws, min_col=col_idx, min_row=t3_start, max_row=t3_end)
        s = openpyxl.chart.Series(data_ref, title=title)
        s.graphicalProperties.solidFill = color
        c_qty.series.append(s)
    c_qty.set_categories(cats)
    ws.add_chart(c_qty, f"I{chart_row1}")

    # Chart 3 (Bottom-Left): Trending BQ SL trong tháng (24 ngày): 2025 vs 2026 vs 2027
    c_avg_qty = LineChart()
    c_avg_qty.title = f"Xu Hướng BQ SL Trong Tháng (24 ngày - Cái): 2025 vs 2026 vs 2027 ({supporter})"
    c_avg_qty.title.overlay = False
    c_avg_qty.legend.position = "t"
    c_avg_qty.legend.overlay = False
    c_avg_qty.x_axis.delete = False
    c_avg_qty.x_axis.tickLblPos = "low"
    c_avg_qty.y_axis.delete = False
    c_avg_qty.y_axis.number_format = "#,##0"
    c_avg_qty.y_axis.majorGridlines = ChartLines()
    c_avg_qty.width = 18
    c_avg_qty.height = 11
    for col_idx, title, color in [(6, "BQ SL 2025", "A5A5A5"), (10, "BQ SL 2026", "ED7D31"), (14, "BQ SL Mục tiêu 2027", "70AD47")]:
        data_ref = Reference(ws, min_col=col_idx, min_row=t3_start, max_row=t3_end)
        s = openpyxl.chart.Series(data_ref, title=title)
        s.graphicalProperties.line.solidFill = color
        s.graphicalProperties.line.width = 25400
        s.marker.symbol = "diamond"
        s.marker.size = 6
        c_avg_qty.series.append(s)
    c_avg_qty.set_categories(cats)
    ws.add_chart(c_avg_qty, f"A{chart_row2}")

    # ------------------------------------------------------------------
    # QUALITATIVE NOTES (pushed below charts)
    # ------------------------------------------------------------------
    curr_r = chart_row2 + 24
    for txt in notes:
        ws.cell(curr_r, 2, txt)
        is_hdr = any(k in txt for k in ("NHỮNG KHÓ KHĂN", "PHƯƠNG PHÁP PHÁT TRIỂN", "ĐỀ XUẤT GIẢI PHÁP"))
        style_cell(ws.cell(curr_r, 2), font=FONT_NOTE_HDR if is_hdr else FONT_DATA, alignment=Alignment(horizontal="left", vertical="center", wrap_text=False))
        curr_r += 1

    # Adjust key column widths cleanly (preserving Table 1 readability)
    ws.column_dimensions["A"].width = max(ws.column_dimensions["A"].width or 0, 7)
    ws.column_dimensions["B"].width = max(ws.column_dimensions["B"].width or 0, 16)
    ws.column_dimensions["C"].width = max(ws.column_dimensions["C"].width or 0, 42)
    for col_let in ["D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R"]:
        ws.column_dimensions[col_let].width = max(ws.column_dimensions[col_let].width or 0, 14)


def write_raw_2025_sheet(wb: openpyxl.Workbook, raw_2025: List[dict]):
    ws = wb.create_sheet("DuLieuTho_2025")
    headers = [
        "Tháng", "Mã NQ", "Tên Nhượng Quyền", "Quản lý NQ",
        "Mã VT", "Tên VT", "ĐVT", "Số lượng", "Đơn giá",
        "Thành tiền", "SL Bánh (quy đổi)", "Đếm CH",
    ]
    ws.append(headers)
    ws.row_dimensions[1].height = 24
    for c in range(1, len(headers) + 1):
        style_cell(
            ws.cell(1, c),
            font=FONT_HDR,
            fill=FILL_NAVY,
            alignment=Alignment(horizontal="center", vertical="center", wrap_text=True),
            border=BORDER_CELL,
        )

    for row in raw_2025:
        ws.append([
            row["month"], row["code"], row["name"], row["sup"],
            row["ma_vt"], row["ten_vt"], row["dv_vt"], row["qty"], row["price"],
            row["rev"], row["bread"], row["is_active"],
        ])

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:L{len(raw_2025) + 1}"
    widths = [8, 12, 42, 22, 10, 38, 10, 12, 14, 16, 16, 10]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_raw_2026_sheet(wb: openpyxl.Workbook, raw_2026: List[dict]):
    ws = wb.create_sheet("DuLieuTho_2026")
    headers = [
        "Tháng", "Mã NQ", "Tên Nhượng Quyền", "Quản lý NQ",
        "Bánh mì Hamburger", "Bánh mì Sandwich (÷2)", "Bánh mì Pita",
        "Bánh mì Hotdog", "Tổng số bánh", "Tổng tiền nhập hàng (VND)",
    ]
    ws.append(headers)
    ws.row_dimensions[1].height = 24
    for c in range(1, len(headers) + 1):
        style_cell(
            ws.cell(1, c),
            font=FONT_HDR,
            fill=FILL_NAVY,
            alignment=Alignment(horizontal="center", vertical="center", wrap_text=True),
            border=BORDER_CELL,
        )

    for idx, row in enumerate(raw_2026, start=2):
        ws.append([
            row["month"], row["code"], row["name"], row["sup"],
            row["ham"], row["sw"], row["pita"], row["hd"],
            f"=SUM(E{idx}:H{idx})", row["rev"],
        ])
        for c in range(5, 11):
            ws.cell(idx, c).number_format = FMT_INT

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:J{len(raw_2026) + 1}"
    widths = [8, 12, 42, 22, 16, 18, 14, 14, 15, 22]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def main():
    print("Loading 2026 data...")
    store_meta, raw_2026 = load_2026_data()
    print(f"  2026 stores: {len(store_meta)}, monthly rows: {len(raw_2026)}")

    print("Loading 2025 raw data...")
    raw_2025 = load_2025_data(store_meta)
    print(f"  2025 detail rows: {len(raw_2025)}")

    print("Loading template:", TEMPLATE_FILE)
    wb = openpyxl.load_workbook(TEMPLATE_FILE)

    # Map template sheets -> supporters
    # Sheet1 = Cường (T1 ends row 18, notes start row 55)
    # Sheet2 = Tuyết (T1 ends row 13, notes start row 45)
    # Sheet3 = Thế   (T1 ends row 14, notes start row 47)
    sheet_cfg = [
        ("Sheet1", "Cường", 18, 55),
        ("Sheet3", "Thế", 14, 47),
        ("Sheet2", "Tuyết", 13, 45),
    ]

    for old_name, sup, t1_end, notes_start in sheet_cfg:
        ws = wb[old_name]
        ws.title = sup
        stores = sorted(
            [(code, meta[0]) for code, meta in store_meta.items() if meta[1] == sup],
            key=lambda x: x[0],
        )
        print(f"Building sheet '{sup}' ({len(stores)} franchise codes)...")
        build_supporter_sheet(ws, sup, t1_end, notes_start, stores)

    print("Writing DuLieuTho_2025 and DuLieuTho_2026...")
    write_raw_2025_sheet(wb, raw_2025)
    write_raw_2026_sheet(wb, raw_2026)

    # Reorder sheets: Cường, Thế, Tuyết, DuLieuTho_2025, DuLieuTho_2026
    desired_order = ["Cường", "Thế", "Tuyết", "DuLieuTho_2025", "DuLieuTho_2026"]
    wb._sheets = [wb[name] for name in desired_order]

    os.makedirs(os.path.dirname(OUTPUT_FILE), exist_ok=True)
    wb.save(OUTPUT_FILE)
    print("Saved:", OUTPUT_FILE)


if __name__ == "__main__":
    main()
