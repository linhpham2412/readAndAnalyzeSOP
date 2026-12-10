# -*- coding: utf-8 -*-
"""
Cập nhật Bao_cao_doanh_so_nam_2026_Tong_ket.xlsx:
Thêm 4 cột thịt (1200, 1201, 1203, 1214) từ thư mục C:\\Users\\Admin\\Downloads\\monthly report
vào các sheet Tháng 01..12 và Tổng kết, giữ cột Tổng tiền nhập hàng (VND) ở cuối cùng.
"""
from __future__ import annotations

import os
from collections import defaultdict
from copy import copy
from typing import Dict, Tuple

import openpyxl
import xlrd
from openpyxl.utils import get_column_letter

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DIR_2026_RAW = r"C:\Users\Admin\Downloads\monthly report"
FILE_2026 = r"C:\Users\Admin\Downloads\Bao_cao_doanh_so_nam_2026_Tong_ket.xlsx"

MEAT_COLS = [
    ("1200", "Miếng thịt burger gà (60 miếng/thùng)"),
    ("1201", "Miếng thịt hamburger (90 miếng/thùng)"),
    ("1203", "Miếng thịt burger Tôm (30 miếng/thùng)"),
    ("1214", "Miếng thịt bò thượng hạng (30 miếng/thùng)"),
]
TARGET_CODES = {code for code, _ in MEAT_COLS}


def copy_style(src, dst) -> None:
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format


def load_2026_meat_data() -> Dict[Tuple[int, str], Dict[str, float]]:
    """Returns {(month, ma_nq): {'1200': qty, '1201': qty, '1203': qty, '1214': qty}}."""
    data: Dict[Tuple[int, str], Dict[str, float]] = defaultdict(lambda: defaultdict(float))
    for m in range(1, 13):
        p_xls = os.path.join(DIR_2026_RAW, f"thang{m}.xls")
        p_xlsx = os.path.join(DIR_2026_RAW, f"thang{m}.xlsx")
        if os.path.exists(p_xls):
            wb = xlrd.open_workbook(p_xls)
            sh = wb.sheet_by_index(0)
            is_tx = sh.ncols >= 11
            col_code = 2 if is_tx else 0
            col_ma = 5 if is_tx else 2
            col_qty = 8 if is_tx else 5
            for r in range(1, sh.nrows):
                code = str(sh.cell_value(r, col_code) or "").strip()
                ma = str(sh.cell_value(r, col_ma) or "").strip()
                if code and ma in TARGET_CODES:
                    data[(m, code)][ma] += float(sh.cell_value(r, col_qty) or 0)
        elif os.path.exists(p_xlsx):
            wb = openpyxl.load_workbook(p_xlsx, read_only=True, data_only=True)
            sh = wb.active
            for row in sh.iter_rows(min_row=2, values_only=True):
                code = str(row[2] or "").strip()
                ma = str(row[5] or "").strip()
                if code and ma in TARGET_CODES:
                    data[(m, code)][ma] += float(row[8] or 0)
            wb.close()
    return data


def update_month_sheet(ws, month: int, meat_data: Dict[Tuple[int, str], Dict[str, float]]) -> None:
    # Find total row (last row with 'TỔNG' in col A)
    tot_row = ws.max_row
    for r in range(ws.max_row, 1, -1):
        val = str(ws.cell(r, 1).value or "").strip().upper()
        if val == "TỔNG":
            tot_row = r
            break

    # Move col I (9, Tổng tiền nhập hàng (VND)) -> col M (13)
    for r in range(1, tot_row + 1):
        src = ws.cell(r, 9)
        dst = ws.cell(r, 13)
        if r == tot_row:
            dst.value = f"=SUM(M2:M{tot_row - 1})"
        else:
            dst.value = src.value
        copy_style(src, dst)
    ws.column_dimensions["M"].width = ws.column_dimensions["I"].width or 22.0

    # Fill cols I..L (9..12) with 4 meat patty columns
    for offset, (ma_vt, label) in enumerate(MEAT_COLS):
        col_idx = 9 + offset
        col_l = get_column_letter(col_idx)

        # Header (copy style from col H = 8)
        hdr = ws.cell(1, col_idx, label)
        copy_style(ws.cell(1, 8), hdr)

        # Data rows
        for r in range(2, tot_row):
            code = str(ws.cell(r, 2).value or "").strip()
            qty = meat_data.get((month, code), {}).get(ma_vt, 0.0)
            cell = ws.cell(r, col_idx, qty)
            copy_style(ws.cell(r, 8), cell)

        # Total row
        tot_cell = ws.cell(tot_row, col_idx, f"=SUM({col_l}2:{col_l}{tot_row - 1})")
        copy_style(ws.cell(tot_row, 8), tot_cell)

        ws.column_dimensions[col_l].width = 20.0

    ws.auto_filter.ref = f"A1:M{tot_row - 1}"


def update_summary_sheet(ws) -> None:
    # Re-merge title and subtitle A1:N1, A2:N2
    for rng_str in ["A1:J1", "A2:J2"]:
        if rng_str in [str(r) for r in ws.merged_cells.ranges]:
            ws.unmerge_cells(rng_str)
    if "A1:N1" not in [str(r) for r in ws.merged_cells.ranges]:
        ws.merge_cells("A1:N1")
    if "A2:N2" not in [str(r) for r in ws.merged_cells.ranges]:
        ws.merge_cells("A2:N2")

    # Find total row
    tot_row = ws.max_row
    for r in range(ws.max_row, 4, -1):
        val = str(ws.cell(r, 1).value or "").strip().upper()
        if val.startswith("TỔNG"):
            tot_row = r
            break

    def sumif_formula(row_num: int, src_col: str) -> str:
        parts = [
            f"SUMIF('Tháng {m:02d}'!$B:$B, $B{row_num}, 'Tháng {m:02d}'!${src_col}:${src_col})"
            for m in range(1, 13)
        ]
        return "=" + " + ".join(parts)

    # Move col J (10, Tổng tiền nhập hàng (VND)) -> col N (14)
    for r in range(4, tot_row + 1):
        src = ws.cell(r, 10)
        dst = ws.cell(r, 14)
        if r == 4:
            dst.value = src.value
        elif r == tot_row:
            dst.value = f"=SUM(N5:N{tot_row - 1})"
        else:
            dst.value = sumif_formula(r, "M")
        copy_style(src, dst)
    ws.column_dimensions["N"].width = ws.column_dimensions["J"].width or 26.0

    # Fill cols J..M (10..13) with 4 meat patty columns
    monthly_src_cols = ["I", "J", "K", "L"]
    for offset, ((_, label), m_col) in enumerate(zip(MEAT_COLS, monthly_src_cols)):
        col_idx = 10 + offset
        col_l = get_column_letter(col_idx)

        hdr = ws.cell(4, col_idx, label)
        copy_style(ws.cell(4, 9), hdr)

        for r in range(5, tot_row):
            cell = ws.cell(r, col_idx, sumif_formula(r, m_col))
            copy_style(ws.cell(r, 9), cell)

        tot_cell = ws.cell(tot_row, col_idx, f"=SUM({col_l}5:{col_l}{tot_row - 1})")
        copy_style(ws.cell(tot_row, 9), tot_cell)

        ws.column_dimensions[col_l].width = 22.0

    ws.auto_filter.ref = f"A4:N{tot_row - 1}"


def main() -> None:
    meat_data = load_2026_meat_data()
    wb = openpyxl.load_workbook(FILE_2026, data_only=False)

    for m in range(1, 13):
        sname = f"Tháng {m:02d}"
        if sname in wb.sheetnames:
            update_month_sheet(wb[sname], m, meat_data)

    if "Tổng kết" in wb.sheetnames:
        update_summary_sheet(wb["Tổng kết"])

    wb.save(FILE_2026)
    print(f"Updated: {FILE_2026}")


if __name__ == "__main__":
    main()
