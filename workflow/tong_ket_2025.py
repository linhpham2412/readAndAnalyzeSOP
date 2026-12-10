# -*- coding: utf-8 -*-
"""
TỔNG HỢP BÁO CÁO DOANH SỐ & TIỀN HÀNG CẢ NĂM 2025
=================================================
Đọc dữ liệu thô 12 tháng năm 2025 từ thư mục DL tho 2025 (*.xls),
chuyển mã TCVN3 -> Unicode, ánh xạ Quản lý NQ từ báo cáo 2026,
và xuất file Bao_cao_doanh_so_nam_2025_Tong_ket.xlsx theo đúng cấu trúc
và định dạng của Bao_cao_doanh_so_nam_2026_Tong_ket.xlsx.
"""
from __future__ import annotations

import os
import sys
from collections import defaultdict
from typing import Dict, List, Tuple

import openpyxl
import xlrd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

THIS_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT_DIR = os.path.dirname(THIS_DIR)
if THIS_DIR not in sys.path:
    sys.path.insert(0, THIS_DIR)

from viet_restore import detect_encoding, to_unicode  # noqa: E402

DIR_2025 = r"C:\Users\Admin\Downloads\DL tho 2025\DL tho 2025"
FILE_2026 = os.path.join(ROOT_DIR, "Bao_cao_doanh_so_nam_2026_Tong_ket.xlsx")
OUTPUT_2025 = os.path.join(ROOT_DIR, "Bao_cao_doanh_so_nam_2025_Tong_ket.xlsx")

SUP_ORDER = {
    "Cường": 0,
    "Tuyết": 1,
    "Thế": 2,
    "Duyên": 3,
    "Quỳnh": 4,
    "(chưa có trong ds-QLNQ)": 5,
}

# Styles matching Bao_cao_doanh_so_nam_2026_Tong_ket.xlsx
THIN_BORDER_SIDE = Side(style="thin", color="D1D5DB")
BORDER_DATA = Border(
    left=THIN_BORDER_SIDE,
    right=THIN_BORDER_SIDE,
    top=THIN_BORDER_SIDE,
    bottom=THIN_BORDER_SIDE,
)
BORDER_HDR = Border(
    left=Side(style="thin", color="FFFFFF"),
    right=Side(style="thin", color="FFFFFF"),
    top=Side(style="thin", color="1F4E78"),
    bottom=Side(style="thin", color="1F4E78"),
)
BORDER_TOTAL_TK = Border(
    left=THIN_BORDER_SIDE,
    right=THIN_BORDER_SIDE,
    top=Side(style="medium", color="1F4E78"),
    bottom=Side(style="double", color="1F4E78"),
)
BORDER_MONTH = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)


def load_2026_store_meta() -> Dict[str, Tuple[str, str]]:
    """Load {ma_nq: (ten_nq, quan_ly_nq)} from Bao_cao_doanh_so_nam_2026_Tong_ket.xlsx."""
    meta: Dict[str, Tuple[str, str]] = {}
    if not os.path.exists(FILE_2026):
        return meta
    wb = openpyxl.load_workbook(FILE_2026, data_only=True)
    if "Tổng kết" not in wb.sheetnames:
        return meta
    ws = wb["Tổng kết"]
    for r in range(5, ws.max_row + 1):
        code = ws.cell(r, 2).value
        if not code or str(code).strip().upper().startswith("TỔNG"):
            continue
        c = str(code).strip()
        name = str(ws.cell(r, 3).value or "").strip()
        sup = str(ws.cell(r, 4).value or "").strip() or "(chưa có trong ds-QLNQ)"
        meta[c] = (name, sup)
    return meta


def load_2025_monthly_aggregates(
    store_meta: Dict[str, Tuple[str, str]],
) -> Tuple[Dict[int, List[dict]], Dict[str, Tuple[str, str]]]:
    """
    Read thang 01.xls .. thang 12.xls and aggregate per (month, ma_nq).
    Returns:
      - monthly_rows: {month: [dict, ...]}
      - all_stores: {ma_nq: (ten_nq, quan_ly_nq)}
    """
    monthly_rows: Dict[int, List[dict]] = {}
    all_stores: Dict[str, Tuple[str, str]] = {}

    for m in range(1, 13):
        fpath = os.path.join(DIR_2025, f"thang {m:02d}.xls")
        if not os.path.exists(fpath):
            monthly_rows[m] = []
            continue

        wb = xlrd.open_workbook(fpath)
        ws = wb.sheet_by_index(0)

        sample_texts = []
        for sr in range(1, min(ws.nrows, 120)):
            sample_texts.append(str(ws.cell_value(sr, 1) or ""))
            sample_texts.append(str(ws.cell_value(sr, 3) or ""))
        enc = detect_encoding(sample_texts)

        agg: Dict[str, dict] = {}
        for r in range(1, ws.nrows):
            code = str(ws.cell_value(r, 0) or "").strip()
            if not code:
                continue
            ten_nhom = to_unicode(str(ws.cell_value(r, 1) or ""), enc).strip()
            ma_vt = str(ws.cell_value(r, 2) or "").strip()
            so_luong = float(ws.cell_value(r, 5) or 0)
            thanh_tien = float(ws.cell_value(r, 6) or 0)

            if code not in agg:
                sup = store_meta[code][1] if code in store_meta else "(chưa có trong ds-QLNQ)"
                name = ten_nhom or (store_meta[code][0] if code in store_meta else "")
                agg[code] = {
                    "code": code,
                    "name": name,
                    "sup": sup,
                    "ham": 0.0,
                    "sw": 0.0,
                    "pita": 0.0,
                    "hd": 0.0,
                    "rev": 0.0,
                    "thit_ga": 0.0,
                    "thit_ham": 0.0,
                    "thit_tom": 0.0,
                    "bo_th": 0.0,
                }
            elif not agg[code]["name"] and ten_nhom:
                agg[code]["name"] = ten_nhom

            if ma_vt == "1001":
                agg[code]["ham"] += so_luong
            elif ma_vt == "1002":
                agg[code]["sw"] += so_luong / 2.0
            elif ma_vt == "1003":
                agg[code]["pita"] += so_luong
            elif ma_vt == "1004":
                agg[code]["hd"] += so_luong
            elif ma_vt == "1200":
                agg[code]["thit_ga"] += so_luong
            elif ma_vt == "1201":
                agg[code]["thit_ham"] += so_luong
            elif ma_vt == "1203":
                agg[code]["thit_tom"] += so_luong
            elif ma_vt == "1214":
                agg[code]["bo_th"] += so_luong

            agg[code]["rev"] += thanh_tien

        rows = sorted(
            agg.values(),
            key=lambda x: (SUP_ORDER.get(x["sup"], 99), x["sup"], x["code"]),
        )
        monthly_rows[m] = rows

        for item in rows:
            c = item["code"]
            if c not in all_stores:
                all_stores[c] = (item["name"], item["sup"])

    return monthly_rows, all_stores


def build_month_sheet(wb: openpyxl.Workbook, month: int, rows: List[dict]) -> None:
    ws = wb.create_sheet(title=f"Tháng {month:02d}")
    headers = [
        "Tên Nhượng Quyền",
        "Mã NQ",
        "Quản lý NQ",
        "Bánh mì hamburger",
        "Bánh mì sandwich (÷2)",
        "Bánh mì pita",
        "Bánh mì Hotdog",
        "Tổng số bánh",
        "Miếng thịt burger gà (60 miếng/thùng)",
        "Miếng thịt hamburger (90 miếng/thùng)",
        "Miếng thịt burger Tôm (30 miếng/thùng)",
        "Miếng thịt bò thượng hạng (30 miếng/thùng)",
        "Tổng tiền nhập hàng (VND)",
    ]
    ws.row_dimensions[1].height = 31.5
    fill_hdr = PatternFill("solid", fgColor="C0504D", bgColor="C0504D")
    font_hdr = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_data = Font(name="Calibri", size=11, bold=False, color="000000")
    font_tot = Font(name="Calibri", size=11, bold=True, color="000000")

    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(1, c_idx, h)
        cell.font = font_hdr
        cell.fill = fill_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_MONTH

    for idx, item in enumerate(rows, start=2):
        ws.row_dimensions[idx].height = 14.4
        ws.cell(idx, 1, item["name"]).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(idx, 2, item["code"]).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(idx, 3, item["sup"]).alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(idx, 4, item["ham"])
        ws.cell(idx, 5, item["sw"])
        ws.cell(idx, 6, item["pita"])
        ws.cell(idx, 7, item["hd"])
        ws.cell(idx, 8, f"=SUM(D{idx}:G{idx})")
        ws.cell(idx, 9, item["thit_ga"])
        ws.cell(idx, 10, item["thit_ham"])
        ws.cell(idx, 11, item["thit_tom"])
        ws.cell(idx, 12, item["bo_th"])
        ws.cell(idx, 13, item["rev"])

        for c_idx in range(1, 14):
            cell = ws.cell(idx, c_idx)
            cell.font = font_data
            cell.border = BORDER_MONTH
            if c_idx >= 4:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    tot_row = len(rows) + 2
    ws.row_dimensions[tot_row].height = 15.75
    ws.cell(tot_row, 1, "TỔNG").font = font_tot
    for c_idx in range(1, 14):
        cell = ws.cell(tot_row, c_idx)
        cell.font = font_tot
        cell.border = BORDER_MONTH
        if c_idx >= 4:
            col_l = get_column_letter(c_idx)
            if tot_row > 2:
                cell.value = f"=SUM({col_l}2:{col_l}{tot_row - 1})"
            else:
                cell.value = 0
            cell.number_format = "#,##0.0" if c_idx <= 7 else "#,##0"
            cell.alignment = Alignment(horizontal="right", vertical="center")

    widths = {
        1: 55.0, 2: 10.0, 3: 14.0, 4: 13.0, 5: 13.0, 6: 13.0, 7: 13.0, 8: 13.0,
        9: 20.0, 10: 20.0, 11: 20.0, 12: 20.0, 13: 22.0,
    }
    for c_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(c_idx)].width = w

    ws.freeze_panes = "D2"
    if tot_row > 2:
        ws.auto_filter.ref = f"A1:M{tot_row - 1}"


def build_summary_sheet(
    wb: openpyxl.Workbook,
    all_stores: Dict[str, Tuple[str, str]],
) -> None:
    ws = wb.active
    ws.title = "Tổng kết"

    ws.merge_cells("A1:N1")
    ws.row_dimensions[1].height = 30.0
    c1 = ws.cell(1, 1, "BÁO CÁO TỔNG KẾT DOANH SỐ & TIỀN HÀNG CẢ NĂM 2025")
    c1.font = Font(name="Arial", size=16, bold=True, color="1F4E78")
    c1.alignment = Alignment(horizontal="center", vertical="center")

    ws.merge_cells("A2:N2")
    ws.row_dimensions[2].height = 19.5
    c2 = ws.cell(2, 1, "Tổng hợp dữ liệu 12 tháng theo từng điểm nhượng quyền")
    c2.font = Font(name="Arial", size=11, bold=False, color="595959")
    c2.alignment = Alignment(horizontal="center", vertical="center")

    ws.row_dimensions[3].height = 9.75

    headers = [
        "STT",
        "Mã NQ",
        "Tên Nhượng Quyền",
        "Quản lý NQ",
        "Bánh mì Hamburger",
        "Bánh mì Sandwich (÷2)",
        "Bánh mì Pita",
        "Bánh mì Hotdog",
        "Tổng số bánh",
        "Miếng thịt burger gà (60 miếng/thùng)",
        "Miếng thịt hamburger (90 miếng/thùng)",
        "Miếng thịt burger Tôm (30 miếng/thùng)",
        "Miếng thịt bò thượng hạng (30 miếng/thùng)",
        "Tổng tiền nhập hàng (VND)",
    ]
    ws.row_dimensions[4].height = 30.0
    fill_hdr = PatternFill("solid", fgColor="1F4E78", bgColor="1F4E78")
    font_hdr = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(4, c_idx, h)
        cell.font = font_hdr
        cell.fill = fill_hdr
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_HDR

    sorted_codes = sorted(all_stores.keys())
    font_data = Font(name="Arial", size=10, bold=False, color="000000")
    fill_zebra = PatternFill("solid", fgColor="F9FAFB", bgColor="F9FAFB")

    def sumif_formula(row_num: int, src_col: str) -> str:
        parts = [
            f"SUMIF('Tháng {m:02d}'!$B:$B, $B{row_num}, 'Tháng {m:02d}'!${src_col}:${src_col})"
            for m in range(1, 13)
        ]
        return "=" + " + ".join(parts)

    for stt, code in enumerate(sorted_codes, start=1):
        r = stt + 4
        name, sup = all_stores[code]
        ws.row_dimensions[r].height = 19.5

        ws.cell(r, 1, stt)
        ws.cell(r, 2, code)
        ws.cell(r, 3, name)
        ws.cell(r, 4, sup)
        ws.cell(r, 5, sumif_formula(r, "D"))
        ws.cell(r, 6, sumif_formula(r, "E"))
        ws.cell(r, 7, sumif_formula(r, "F"))
        ws.cell(r, 8, sumif_formula(r, "G"))
        ws.cell(r, 9, f"=SUM(E{r}:H{r})")
        ws.cell(r, 10, sumif_formula(r, "I"))
        ws.cell(r, 11, sumif_formula(r, "J"))
        ws.cell(r, 12, sumif_formula(r, "K"))
        ws.cell(r, 13, sumif_formula(r, "L"))
        ws.cell(r, 14, sumif_formula(r, "M"))

        for c_idx in range(1, 15):
            cell = ws.cell(r, c_idx)
            cell.font = font_data
            cell.border = BORDER_DATA
            if r % 2 == 0:
                cell.fill = fill_zebra
            if c_idx in (1, 2, 4):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx == 3:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "#,##0"

    tot_row = len(sorted_codes) + 5
    ws.row_dimensions[tot_row].height = 24.0
    ws.merge_cells(f"A{tot_row}:D{tot_row}")
    ws.cell(tot_row, 1, "TỔNG CỘNG TOÀN HỆ THỐNG")

    font_tot = Font(name="Arial", size=11, bold=True, color="1F4E78")
    fill_tot = PatternFill("solid", fgColor="D9E1F2", bgColor="D9E1F2")
    for c_idx in range(1, 15):
        cell = ws.cell(tot_row, c_idx)
        cell.font = font_tot
        cell.fill = fill_tot
        cell.border = BORDER_TOTAL_TK
        if c_idx <= 4:
            cell.alignment = Alignment(horizontal="center", vertical="center")
        else:
            col_l = get_column_letter(c_idx)
            cell.value = f"=SUM({col_l}5:{col_l}{tot_row - 1})"
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="right", vertical="center")

    widths = {
        1: 8.0, 2: 14.0, 3: 46.0, 4: 22.0, 5: 20.0, 6: 22.0, 7: 16.0, 8: 13.0, 9: 18.0,
        10: 22.0, 11: 22.0, 12: 22.0, 13: 22.0, 14: 26.0,
    }
    for c_idx, w in widths.items():
        ws.column_dimensions[get_column_letter(c_idx)].width = w

    ws.freeze_panes = "E5"
    ws.auto_filter.ref = f"A4:N{tot_row - 1}"


def main() -> None:
    store_meta = load_2026_store_meta()
    monthly_rows, all_stores = load_2025_monthly_aggregates(store_meta)

    wb = openpyxl.Workbook()
    build_summary_sheet(wb, all_stores)
    for m in range(1, 13):
        build_month_sheet(wb, m, monthly_rows[m])

    wb.save(OUTPUT_2025)
    print(f"Saved: {OUTPUT_2025}")
    print(f"Unique stores in 2025: {len(all_stores)}")
    for m in range(1, 13):
        tot_rev = sum(x["rev"] for x in monthly_rows[m])
        tot_bread = sum(x["ham"] + x["sw"] + x["pita"] + x["hd"] for x in monthly_rows[m])
        print(f"  Tháng {m:02d}: {len(monthly_rows[m]):3d} stores | bread={tot_bread:,.1f} | rev={tot_rev:,.0f} VND")


if __name__ == "__main__":
    main()
