# -*- coding: utf-8 -*-
"""
KIỂM TRA NHẬP HÀNG NHƯỢNG QUYỀN THEO TUẦN
==========================================
Thay thế quy trình thủ công:  báo cáo thô (.xls) -> Pivot Table -> CHECK_2026.xlsx
(ChiTiet / SOP_Banh / SOP_Nuoc / QuyDoi_DonVi / KIỂM TRA).

Cách dùng:
    python workflow/kiem_tra_nhap_hang.py "19 - 25.10.xls"
    python workflow/kiem_tra_nhap_hang.py "19 - 25.10.xls" --per-nq
    python workflow/kiem_tra_nhap_hang.py --validate        # đối chiếu với kết quả có sẵn trong CHECK_2026.xlsx

Quy ước % (giống file CHECK_2026):  % = thực nhập * 100 / định mức SOP - 100
    Âm = nhập thiếu, dương = nhập dư.
Ngưỡng cảnh báo từng nguyên liệu lấy đúng theo Conditional Formatting của sheet KIỂM TRA.
"""
import argparse
import os
import re
import sys
import tempfile
import zipfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from viet_restore import Restorer, detect_encoding, to_unicode  # noqa: E402
from collections import OrderedDict, defaultdict

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

# --------------------------------------------------------------------------------------
# CẤU HÌNH
# --------------------------------------------------------------------------------------
if getattr(sys, "frozen", False):
    ROOT = os.path.dirname(os.path.abspath(sys.executable))
    HERE = os.path.join(ROOT, "workflow")
else:
    HERE = os.path.dirname(os.path.abspath(__file__))
    ROOT = os.path.dirname(HERE)
DEFAULT_MASTER = os.path.join(ROOT, "CHECK_2026.xlsx")
DEFAULT_OUT_DIR = os.path.join(ROOT, "output")

# Ngưỡng cảnh báo thiếu (%), lấy từ Conditional Formatting sheet "KIỂM TRA" của CHECK_2026.xlsx
TH_NUOC_LY = -30  # Tổng ly nước quy đổi từ NVL so với ly theo SOP (sheet SOP_Nuoc, cột "Chênh lệch")

# Mã hàng trong báo cáo thô (cột "Mã HH-VT")
BANH = dict(hamburger="1001", hotdog="1004", pita="1003", sandwich="1002")
MA = dict(
    thit_hamburger="1201", thit_ga="1200", thit_tom="1203", thit_bo="1214",
    xuc_xich="1205", pate="1234", cha_bong="1204", jambon="1208",
    sua_bot="1403", tra_den="1405", cacao="1401", pepsi="1209", bot_chanh="1421", duong="1402",
    ca="1102", mayo="1101", dau_an="1104",
    giay_goi="2008", hop_burger="2017", hop_pita="2021", hop_sandwich="2064",
    tui_pita="2019", tui_hotdog="2027", ly="2068", mang_ep="2012", ong_hut="2066", tui_dung_ly="2067",
)

# Hệ số quy đổi (sheet QuyDoi_DonVi / SOP_Nuoc)
PATE_G_PER_UNIT = 500          # Pate 0.5kg/bịch -> 500g
GRAM_PER_KG = 1000
JAMBON_PIECE_PER_KG = 1000 / 250 * 16   # 1 bịch 250g làm 16 bánh
TUI_DUNG_LY_PER_KG = 192
MANG_EP_LY_PER_ROLL = 3600
ONG_HUT_PER_BAO = 250
LY_TRA_SUA_PER_KG_SUA = (1 / 1.1) * 12 * 6   # 1.1kg sữa bột -> 12 lít trà sữa -> 6 ly/lít
LY_CACAO_PER_KG = (1 / 1.5) * 6 * 8
LY_PEPSI_PER_CHAI = 9
LY_CHANH_PER_KG = 1 * 10 * 7
TRA_DEN_KG_PER_KG_SUA = 200 / 1100            # 200g trà đen / 1.1kg sữa bột
DUONG_KG_PER_KG_SUA = 1100 / 1100             # 1.1kg đường / 1.1kg sữa bột


# --------------------------------------------------------------------------------------
# ĐỌC DỮ LIỆU
# --------------------------------------------------------------------------------------
def _read_single_weekly_df(path):
    """Đọc 1 file báo cáo thô (.xls / .xlsx) thành DataFrame chuẩn hóa."""
    df = pd.read_excel(path, header=0)
    # Định dạng thô thứ 2 (header không dấu): map sang các cột chuẩn của quy trình
    alt_map = {"ten_nhom": "ten_kh", "chi_tieu": "ma_kh", "ma_vt": "ma_hh", "ten_vt": "ten_hh",
               "dv_tv": "dvt", "dv_vt": "dvt", "so_luong": "sl", "thanh_tien": "tien"}
    norm = {c: str(c).strip().lower() for c in df.columns}
    if {"chi_tieu", "ma_vt", "so_luong"} <= set(norm.values()):
        df = df.rename(columns={c: alt_map[n] for c, n in norm.items() if n in alt_map})
        for col in ("ngay", "so_ct", "dia_chi", "gia", "dvt", "tien"):
            if col not in df.columns:
                df[col] = None
        df = df[["ngay", "so_ct", "ma_kh", "ten_kh", "dia_chi", "ma_hh", "ten_hh", "dvt", "sl", "gia", "tien"]]
    else:
        if df.shape[1] < 11:
            raise ValueError(f"File '{os.path.basename(path)}' phải có >= 11 cột (Ngày CT, Số CT, Mã KH, Tên KH, Địa chỉ, "
                             "Mã HH, Tên HH, ĐVT, Số lượng, Giá, Số tiền)")
        df = df.iloc[:, :11]
        df.columns = ["ngay", "so_ct", "ma_kh", "ten_kh", "dia_chi", "ma_hh", "ten_hh", "dvt", "sl", "gia", "tien"]
    df = df[df["ma_kh"].notna() & df["ma_hh"].notna()].copy()
    df["ma_kh"] = df["ma_kh"].astype(str).str.strip()
    df["ma_hh"] = df["ma_hh"].apply(lambda v: str(int(v)) if isinstance(v, (int, float)) else str(v).strip())
    df["sl"] = pd.to_numeric(df["sl"], errors="coerce").fillna(0)
    df["ngay"] = pd.to_datetime(df["ngay"], errors="coerce")
    return df


def load_weekly_report(path_or_paths):
    """Đọc 1 hoặc nhiều file báo cáo thô (.xls, .xlsx, .zip) -> gộp thành (DataFrame chi tiết, pivot {mã KH: {mã HH: tổng SL}})."""
    paths = [path_or_paths] if isinstance(path_or_paths, str) else list(path_or_paths)
    if not paths:
        raise ValueError("Chưa có file báo cáo tuần nào được chọn.")

    frames = []
    for p in paths:
        ext = os.path.splitext(p)[1].lower()
        if ext == ".zip":
            with tempfile.TemporaryDirectory() as tmpdir:
                with zipfile.ZipFile(p, "r") as zf:
                    members = [
                        n for n in zf.namelist()
                        if not n.endswith("/")
                        and "__MACOSX" not in n
                        and not os.path.basename(n).startswith("~$")
                        and os.path.splitext(n)[1].lower() in (".xls", ".xlsx")
                    ]
                    if not members:
                        raise ValueError(f"Không tìm thấy file .xls / .xlsx nào trong file zip: {p}")
                    for member in sorted(members):
                        extracted = zf.extract(member, tmpdir)
                        frames.append(_read_single_weekly_df(extracted))
        elif ext in (".xls", ".xlsx"):
            frames.append(_read_single_weekly_df(p))
        else:
            raise ValueError(f"Định dạng file không được hỗ trợ: {ext} (chỉ nhận .xls, .xlsx, .zip)")

    df = pd.concat(frames, ignore_index=True)
    pv = df.groupby(["ma_kh", "ma_hh"])["sl"].sum()
    pivot = defaultdict(dict)
    for (kh, hh), v in pv.items():
        pivot[kh][hh] = float(v)
    return df, pivot


def load_master(path):
    """Danh mục nhượng quyền (Quản lý, Mã NQ, Tên NQ) từ sheet 'KIỂM TRA' của CHECK_2026.xlsx."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb["KIỂM TRA"]
    master = OrderedDict()
    for row in ws.iter_rows(min_row=3, max_col=3, values_only=True):
        ql, ma, ten = row
        if ma:
            master[str(ma).strip()] = (ql or "", ten or "")
    wb.close()
    return master


NGOAI_DM = "Ngoài danh mục"


def fix_vietnamese(df, master_path=None, master=None):
    """Sửa chữ Việt bị mất dấu ('?') trong báo cáo thô (xem viet_restore.py). Giữ tên gốc ở cột *_goc."""
    cols = ("ten_kh", "ten_hh", "dvt")
    df["ten_kh_goc"] = df["ten_kh"]
    df["ten_hh_goc"] = df["ten_hh"]
    sample = []
    for c in cols:
        sample += list(df[c].dropna().unique())[:5000]
    enc = detect_encoding(sample)
    if enc != "unicode":
        print(f"Phát hiện bảng mã font cũ: {enc.upper()} -> chuyển sang Unicode")
    for c in cols:
        df[c] = df[c].map(lambda v: to_unicode(v, enc))
    if enc not in ("unicode", "vnsans"):
        return df      # đã chuyển mã đầy đủ dấu, không còn '?' cần khôi phục
    harvest = []
    if master:
        for v in master.values():
            if isinstance(v, dict):
                if v.get("ten"):
                    harvest.append(v["ten"])
            elif isinstance(v, (tuple, list)) and len(v) >= 2 and v[1]:
                harvest.append(v[1])
    if master_path and os.path.isfile(master_path):
        wb = openpyxl.load_workbook(master_path, read_only=True, data_only=True)
        for name in ("Dữ liệu thô", "ChiTiet", "SOP_Banh", "SOP_Nuoc", "QuyDoi_DonVi", "Tổng hợp T5"):
            if name in wb.sheetnames:
                for row in wb[name].iter_rows(max_row=8, values_only=True):
                    harvest += [v for v in row if isinstance(v, str)]
        wb.close()
    rs = Restorer(harvest)
    is_vns = enc == "vnsans"
    for c in cols:
        df[c] = df[c].map(lambda v: rs.restore(v, vnsans=is_vns))
    return df




def best_name(series):
    """Tên ít ký tự '?' nhất; nếu bằng nhau thì tên xuất hiện nhiều nhất."""
    vals = [str(v).strip() for v in series if isinstance(v, str)]
    if not vals:
        return ""
    cnt = pd.Series(vals).value_counts()
    return sorted(cnt.index, key=lambda n: (n.count("?"), -cnt[n]))[0]


def _norm_code(val):
    if val is None:
        return ""
    s = str(val).strip()
    s = re.sub(r"\s*-\s*", "-", s)
    return s.upper()


def _parse_bool_active(val):
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return bool(val)
    if isinstance(val, str):
        import unicodedata
        s = "".join(
            ch for ch in unicodedata.normalize("NFD", val.strip())
            if unicodedata.category(ch) != "Mn"
        ).replace("đ", "d").replace("Đ", "D").lower()
        if s in ("true", "1", "co", "yes", "x", "dang hoat dong"):
            return True
        if s in ("false", "0", "khong", "no", "off", "ngung", "ngung hoat dong"):
            return False
    return None


def _norm_group_id(val):
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def load_ds_nhuong_quyen(root_dir=ROOT):
    """Đọc danh mục NQ (Quản lý, Mã NQ, Tên NQ, Khu vực, Còn hoạt động, Gom nhóm) từ sheet 'Ds_nhuong_quyen' của templates/BC_TONG_base.xlsx."""
    ds_map = OrderedDict()
    tpl_path = os.path.join(root_dir, "templates", "BC_TONG_base.xlsx")
    if not os.path.isfile(tpl_path):
        return ds_map
    wb = openpyxl.load_workbook(tpl_path, read_only=True, data_only=True)
    ds_name = next((s for s in wb.sheetnames if s.lower() == "ds_nhuong_quyen"), None)
    if ds_name:
        ws = wb[ds_name]
        kv_col = None
        act_col = None
        gn_col = None
        for c in range(1, (ws.max_column or 6) + 1):
            h = ws.cell(1, c).value
            if not isinstance(h, str):
                continue
            hl = h.strip().lower()
            if "khu vực" in hl and kv_col is None:
                kv_col = c
            elif "hoạt động" in hl and act_col is None:
                act_col = c
            elif "gom" in hl and gn_col is None:
                gn_col = c
        if act_col is None:
            act_col = 5 if kv_col == 4 else 4
        if gn_col is None:
            gn_col = 6 if kv_col == 4 else 5
        max_c = max(5, kv_col or 0, act_col, gn_col)
        for row in ws.iter_rows(min_row=2, max_col=max_c, values_only=True):
            vals = list(row) + [None] * max_c
            ql, ma, ten = vals[0], vals[1], vals[2]
            kv_raw = vals[kv_col - 1] if kv_col else None
            act_raw = vals[act_col - 1]
            gn_raw = vals[gn_col - 1]
            ma_key = _norm_code(ma)
            if not ma_key:
                continue
            ql_str = str(ql).strip() if ql is not None else ""
            ten_str = str(ten).strip() if ten is not None else ""
            kv_str = str(kv_raw).strip() if kv_raw is not None and str(kv_raw).strip() else ""
            act_val = _parse_bool_active(act_raw)
            ds_map[ma_key] = {
                "ql": ql_str or NGOAI_DM,
                "ma": ma_key,
                "ten": ten_str,
                "kv": kv_str,
                "active": bool(act_val) if act_val is not None else False,
                "group": _norm_group_id(gn_raw),
            }
    wb.close()
    return ds_map


def _split_total_across_group(total, n):
    if n <= 1 or total == 0:
        return [total] + [0.0] * max(0, n - 1)
    if abs(total - round(total)) < 1e-6:
        t_int = int(round(total))
        q, rem = divmod(t_int, n)
        return [float(q + rem)] + [float(q)] * (n - 1)
    q = round(total / n, 2)
    first = round(total - q * (n - 1), 2)
    return [first] + [q] * (n - 1)


def apply_group_value_split(ds_map, pivot, rev_map=None):
    """Gom tổng số lượng hàng (và doanh thu nếu có) theo 'Gom nhóm' rồi chia đều (dư dồn về mã đầu nhóm)."""
    by_group = defaultdict(list)
    for ma, info in ds_map.items():
        gid = info.get("group", "")
        if gid:
            by_group[gid].append(ma)

    for gid, members in by_group.items():
        n = len(members)
        if n <= 1:
            continue
        all_codes = sorted({c for m in members for c in pivot.get(m, {})})
        for code in all_codes:
            tot_qty = sum(pivot.get(m, {}).get(code, 0.0) for m in members)
            qty_parts = _split_total_across_group(tot_qty, n)
            for m, part in zip(members, qty_parts):
                if part:
                    pivot.setdefault(m, {})[code] = part
                elif m in pivot and code in pivot[m]:
                    del pivot[m][code]
        if rev_map is not None:
            tot_rev = sum(rev_map.get(m, 0.0) for m in members)
            if tot_rev:
                rev_parts = _split_total_across_group(tot_rev, n)
                for m, part in zip(members, rev_parts):
                    if part:
                        rev_map[m] = part
                    else:
                        rev_map.pop(m, None)


# --------------------------------------------------------------------------------------
# TÍNH TOÁN SOP VÀ SO SÁNH
# --------------------------------------------------------------------------------------
# (khóa, nhóm, tên hiển thị, đơn vị so sánh, ngưỡng thiếu %)
BANH_ITEMS = [
    ("thit", "Bánh", "Thịt / Gà / Tôm / Bò hỗn hợp", "miếng", -10),
    ("ca", "Bánh", "Tương cà", "g", -20),
    ("mayo", "Bánh", "Mayonaise", "g", -20),
    ("dau", "Bánh", "Dầu ăn", "lít", -20),
    ("hop", "Bánh", "Hộp giấy Pita / Hamburger", "cái", -10),
    ("tui_hd", "Bánh", "Túi giấy Hotdog", "cái", -10),
    ("hop_sw", "Bánh", "Hộp giấy Sandwich", "cái", -10),
    ("pate", "Bánh", "Pate", "g", -20),
    ("jam", "Bánh", "Jambon", "miếng", -20),
    ("chabong", "Bánh", "Chà bông", "g", -20),
    ("xucxich", "Bánh", "Xúc xích", "cây", -10),
    ("bao", "Nước", "Túi dựng ly (bao)", "cái", -20),
    ("ly", "Nước", "Ly giấy", "cái", -30),
    ("mang", "Nước", "Màng ép ly", "ly", -30),
    ("ong", "Nước", "Ống hút", "cây", -30),
]
ITEM_META = {k: (g, n, u, th) for k, g, n, u, th in BANH_ITEMS}


def compute_nq(pivot_row):
    """Trả về dict kết quả cho 1 nhượng quyền từ {mã HH: SL}."""
    q = lambda code: float(pivot_row.get(code, 0) or 0)
    E, F, G, H = q(BANH["hamburger"]), q(BANH["hotdog"]), q(BANH["pita"]), q(BANH["sandwich"])

    # ---- SOP theo số lượng bánh nhập (sheet SOP_Banh) ----
    ly_sop = E + G + F + H / 2
    sop = {
        "thit": E + G,
        "ca": (E + F + G) * 5,
        "mayo": (E + G) * 5 + H / 2 * 5,
        "dau": (q(MA["thit_ga"]) + q(MA["thit_tom"])) / 80,
        "hop": E + G,
        "tui_hd": F,
        "hop_sw": H / 2,
        "pate": H / 2 * 5,
        "jam": H / 2,  # = (H/2/16 bịch) * 16
        "chabong": H / 2 * 5,
        "xucxich": F,
        "bao": ly_sop,
        "ly": ly_sop,
        "mang": ly_sop,
        "ong": ly_sop,
    }
    # ---- Thực nhập đã quy đổi (sheet QuyDoi_DonVi + ChiTiet) ----
    act = {
        "thit": q(MA["thit_hamburger"]) + q(MA["thit_ga"]) + q(MA["thit_tom"]) + q(MA["thit_bo"]),
        "ca": q(MA["ca"]) * GRAM_PER_KG,
        "mayo": q(MA["mayo"]) * GRAM_PER_KG,
        "dau": q(MA["dau_an"]),
        "hop": q(MA["hop_burger"]) + q(MA["hop_pita"]),
        "tui_hd": q(MA["tui_hotdog"]),
        "hop_sw": q(MA["hop_sandwich"]),
        "pate": q(MA["pate"]) * PATE_G_PER_UNIT,
        "jam": q(MA["jambon"]) * JAMBON_PIECE_PER_KG,
        "chabong": q(MA["cha_bong"]) * GRAM_PER_KG,
        "xucxich": q(MA["xuc_xich"]),
        "bao": q(MA["tui_dung_ly"]) * TUI_DUNG_LY_PER_KG,
        "ly": q(MA["ly"]),
        "mang": q(MA["mang_ep"]) * MANG_EP_LY_PER_ROLL,
        "ong": q(MA["ong_hut"]) * ONG_HUT_PER_BAO,
    }
    pct = {}
    for k in sop:
        pct[k] = (act[k] * 100 / sop[k] - 100) if sop[k] > 0 else None

    # ---- SOP nước (sheet SOP_Nuoc) ----
    sua, tra, cacao, pepsi, chanh, duong = (q(MA[x]) for x in ("sua_bot", "tra_den", "cacao", "pepsi", "bot_chanh", "duong"))
    ly_nvl = {
        "Trà sữa": sua * LY_TRA_SUA_PER_KG_SUA,
        "Cacao": cacao * LY_CACAO_PER_KG,
        "Pepsi": pepsi * LY_PEPSI_PER_CHAI,
        "Hồng trà chanh": chanh * LY_CHANH_PER_KG,
    }
    ly_nvl_tong = sum(ly_nvl.values())
    nuoc = {
        "sua": sua, "tra": tra, "duong": duong, "cacao": cacao, "pepsi": pepsi, "chanh": chanh,
        "ly_nvl": ly_nvl, "ly_nvl_tong": ly_nvl_tong, "ly_sop": ly_sop,
        "pct_ly": (ly_nvl_tong * 100 / ly_sop - 100) if ly_sop > 0 else None,
        "tra_sop": sua * TRA_DEN_KG_PER_KG_SUA,
        "duong_sop": sua * DUONG_KG_PER_KG_SUA,
        "pct_tra": (tra * 100 / (sua * TRA_DEN_KG_PER_KG_SUA) - 100) if sua > 0 else 0,
    }
    return dict(banh=dict(hamburger=E, hotdog=F, pita=G, sandwich=H), sop=sop, act=act, pct=pct, nuoc=nuoc)


def build_findings(res):
    """Danh sách cảnh báo [(nhóm, nguyên liệu, mô tả, % , mức)] cho 1 NQ. mức: 'THIẾU' / 'KHÔNG NHẬP'."""
    out = []
    for k, g, name, unit, th in BANH_ITEMS:
        p = res["pct"][k]
        if p is None:
            continue
        if res["act"][k] == 0:
            out.append((g, name, "KHÔNG NHẬP", p, th))
        elif p < th:
            out.append((g, name, "THIẾU", p, th))
    n = res["nuoc"]
    for key, label in (("sua", "Sữa bột"), ("duong", "Đường"), ("cacao", "Bột kem sữa cacao"), ("pepsi", "Nước ngọt Pepsi")):
        if n[key] == 0:
            out.append(("Nước", label, "KHÔNG NHẬP", -100.0, 0))
    if n["sua"] > 0 and n["pct_tra"] < -20:
        out.append(("Nước", "Trà đen (so với lượng sữa bột)", "THIẾU", n["pct_tra"], -20))
    if n["pct_ly"] is not None and n["pct_ly"] < TH_NUOC_LY:
        out.append(("Nước", "Tổng ly nước quy đổi từ NVL (so với ly SOP)", "THIẾU", n["pct_ly"], TH_NUOC_LY))
    return out


def run_check(pivot, master):
    results = OrderedDict()
    kv_map = load_kv_map(ROOT)
    for ma, info in master.items():
        if isinstance(info, dict):
            ql = info.get("ql", "")
            ten = info.get("ten", "")
            kv = info.get("kv", "") or kv_map.get(_norm_code(ma), "Khác")
            active = info.get("active", True)
            group = info.get("group", "")
        else:
            ql, ten = info
            kv = kv_map.get(_norm_code(ma), "Khác")
            active, group = True, ""
        row = pivot.get(ma, {})
        res = compute_nq(row)
        res["ql"], res["ten"], res["kv"], res["co_don"] = ql, ten, kv, bool(row)
        res["active"], res["group"] = active, group
        res["findings"] = build_findings(res) if row else []
        total_banh = sum(res["banh"].values())
        if not row:
            res["status"] = "KHÔNG CÓ ĐƠN NHẬP"
        elif total_banh == 0:
            res["status"] = "KHÔNG NHẬP BÁNH"
        elif res["findings"]:
            res["status"] = "THIẾU HÀNG"
        else:
            res["status"] = "ĐỦ HÀNG"
        results[ma] = res
    return results


# --------------------------------------------------------------------------------------
# XUẤT EXCEL
# --------------------------------------------------------------------------------------
RED = PatternFill("solid", bgColor="FFC7CE", fgColor="FFC7CE")
GREEN = PatternFill("solid", bgColor="C6EFCE", fgColor="C6EFCE")
YELLOW = PatternFill("solid", bgColor="FFEB9C", fgColor="FFEB9C")
GREY = PatternFill("solid", bgColor="D9D9D9", fgColor="D9D9D9")
HEAD = PatternFill("solid", bgColor="1F4E78", fgColor="1F4E78")
REDFONT = Font(color="9C0006", bold=True)
HFONT = Font(color="FFFFFF", bold=True)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
STATUS_FILL = {"ĐỦ HÀNG": GREEN, "THIẾU HÀNG": RED, "KHÔNG CÓ ĐƠN NHẬP": GREY, "KHÔNG NHẬP BÁNH": YELLOW}


def _header(ws, row, headers, widths=None):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row, i, h)
        c.fill, c.font, c.border = HEAD, HFONT, BORDER
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[row].height = 45
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w


def _fmt_pct(p):
    return "" if p is None else f"{p:+.0f}%"


def findings_text(res):
    parts = []
    for g, name, lvl, p, th in res["findings"]:
        short = name.split(" (")[0]
        parts.append(f"{short}: không nhập" if lvl == "KHÔNG NHẬP" else f"{short} {p:+.0f}%")
    return "; ".join(parts)


def findings_bullets(res):
    """Mỗi cảnh báo 1 dòng, bắt đầu bằng dấu •."""
    lines = []
    for g, name, lvl, p, th in res["findings"]:
        short = name.split(" (")[0]
        lines.append(f"• {short}: không nhập" if lvl == "KHÔNG NHẬP" else f"• {short}: {p:+.0f}%")
    return "\n".join(lines)


def sheet_summary(wb, results, title_info):
    ws = wb.active
    ws.title = "Tổng quan"
    ws["A1"] = f"BÁO CÁO KIỂM TRA NHẬP HÀNG NHƯỢNG QUYỀN - {title_info}"
    ws["A1"].font = Font(bold=True, size=14)
    n_ok = sum(r["status"] == "ĐỦ HÀNG" for r in results.values())
    n_th = sum(r["status"] == "THIẾU HÀNG" for r in results.values())
    n_other = len(results) - n_ok - n_th
    ws["A2"] = (f"Tổng {len(results)} NQ  |  Đủ hàng: {n_ok}  |  Thiếu hàng: {n_th}  |  "
                f"Không có đơn / không nhập bánh: {n_other}")
    ws["A3"] = "% = thực nhập*100/định mức SOP - 100 (âm = thiếu, dương = dư). Ngưỡng cảnh báo xem sheet 'Tham số'."
    hdr = ["STT", "Quản lý", "Mã NQ", "Nhượng quyền", "Khu vực / Tỉnh", "Hoạt động?", "Gom nhóm", "Tình trạng",
           "Số mục thiếu", "Nội dung cảnh báo", "Hamburger", "Hotdog", "Pita", "Sandwich", "Tổng ly SOP"]
    _header(ws, 5, hdr, [5, 10, 9, 46, 16, 15, 10, 20, 9, 80, 11, 9, 9, 10, 11])
    order = {"THIẾU HÀNG": 0, "KHÔNG CÓ ĐƠN NHẬP": 1, "KHÔNG NHẬP BÁNH": 2, "ĐỦ HÀNG": 3}
    rows = sorted(results.items(), key=lambda kv: (order[kv[1]["status"]], -len(kv[1]["findings"]), kv[0]))
    for i, (ma, r) in enumerate(rows, 1):
        act_str = "Đang hoạt động" if r.get("active", True) else "Ngưng / Off"
        vals = [i, r["ql"], ma, r["ten"], r.get("kv", "Khác"), act_str, r.get("group") or "", r["status"],
                len(r["findings"]), findings_bullets(r),
                round(r["banh"]["hamburger"]), round(r["banh"]["hotdog"]), round(r["banh"]["pita"]),
                round(r["banh"]["sandwich"]), round(r["nuoc"]["ly_sop"])]
        for j, v in enumerate(vals, 1):
            c = ws.cell(5 + i, j, v)
            c.border = BORDER
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if j >= 11:
                c.number_format = "#,##0"
        ws.row_dimensions[5 + i].height = max(15, 15 * len(r["findings"]))
        ws.cell(5 + i, 8).fill = STATUS_FILL[r["status"]]
    ws.freeze_panes = "F6"
    ws.auto_filter.ref = f"A5:{get_column_letter(len(hdr))}{5 + len(rows)}"


def sheet_matrix(wb, results):
    ws = wb.create_sheet("Ma trận %")
    ws["A1"] = "% nhập so với SOP bánh/nước (âm = thiếu, dương = dư). Ô đỏ = vượt ngưỡng cảnh báo."
    ws["A1"].font = Font(bold=True)
    hdr = ["Quản lý", "Mã NQ", "Nhượng quyền", "Khu vực / Tỉnh"] + [n for _, _, n, _, _ in BANH_ITEMS] + \
          ["Sữa bột (kg)", "Trà đen %", "Đường (kg)", "Cacao (kg)", "Pepsi (chai)", "Ly NVL quy đổi vs SOP %"]
    _header(ws, 3, hdr, [10, 9, 44, 16] + [13] * (len(hdr) - 4))
    ths = [t for *_, t in BANH_ITEMS]
    for i, (ma, r) in enumerate(results.items()):
        row = 4 + i
        ws.cell(row, 1, r["ql"]); ws.cell(row, 2, ma); ws.cell(row, 3, r["ten"]); ws.cell(row, 4, r.get("kv", "Khác"))
        for j, (k, *_x) in enumerate(BANH_ITEMS):
            p = r["pct"][k]
            c = ws.cell(row, 5 + j)
            if p is None or not r["co_don"]:
                c.value = None
            else:
                c.value = round(p)
                c.number_format = '0"%"'
                if p < ths[j]:
                    c.fill, c.font = RED, REDFONT
        n = r["nuoc"]
        base = 5 + len(BANH_ITEMS)
        vals = [n["sua"], n["pct_tra"] if n["sua"] > 0 else None, n["duong"], n["cacao"], n["pepsi"], n["pct_ly"]]
        for j, v in enumerate(vals):
            c = ws.cell(row, base + j, None if v is None or not r["co_don"] else round(v))
            if j == 1 or j == 5:
                c.number_format = '0"%"'
            else:
                c.number_format = "#,##0"
            bad = False
            if r["co_don"]:
                if j in (0, 2, 3, 4) and v == 0:
                    bad = True
                if j == 1 and v is not None and v < -20:
                    bad = True
                if j == 5 and v is not None and v < TH_NUOC_LY:
                    bad = True
            if bad:
                c.fill, c.font = RED, REDFONT
    ws.freeze_panes = "E4"


def detail_rows(ma, r):
    rows = []
    for k, g, name, unit, th in BANH_ITEMS:
        p = r["pct"][k]
        if p is None:
            st = "Không có SOP (không nhập bánh)"
        elif r["act"][k] == 0:
            st = "KHÔNG NHẬP"
        elif p < th:
            st = "THIẾU"
        else:
            st = "Đủ"
        rows.append([r["ql"], ma, r["ten"], r.get("kv", "Khác"), g, name, unit, round(r["act"][k]), round(r["sop"][k]),
                     None if p is None else round(p), th, st])
    n = r["nuoc"]
    def add(name, unit, a, s, p, th, flag_zero=False):
        if flag_zero and a == 0:
            st = "KHÔNG NHẬP"
        elif p is not None and th is not None and p < th:
            st = "THIẾU"
        else:
            st = "Đủ"
        rows.append([r["ql"], ma, r["ten"], r.get("kv", "Khác"), "Nước", name, unit, round(a), None if s is None else round(s),
                     None if p is None else round(p), th, st])
    add("Sữa bột", "kg", n["sua"], None, None, 0, True)
    add("Trà đen (so với lượng sữa bột)", "kg", n["tra"], n["tra_sop"], n["pct_tra"] if n["sua"] > 0 else None, -20)
    add("Đường", "kg", n["duong"], n["duong_sop"], None, 0, True)
    add("Bột kem sữa cacao", "kg", n["cacao"], None, None, 0, True)
    add("Nước ngọt Pepsi", "chai", n["pepsi"], None, None, 0, True)
    add("Bột chanh", "kg", n["chanh"], None, None, None)
    add("Tổng ly nước quy đổi từ NVL (so với ly SOP)", "ly", n["ly_nvl_tong"], n["ly_sop"], n["pct_ly"], TH_NUOC_LY)
    return rows


DETAIL_HDR = ["Quản lý", "Mã NQ", "Nhượng quyền", "Khu vực / Tỉnh", "Nhóm", "Nguyên liệu", "ĐVT so sánh", "Thực nhập (quy đổi)",
              "Định mức SOP", "% chênh", "Ngưỡng cảnh báo %", "Kết quả"]


def _write_detail(ws, start_row, rows):
    _header(ws, start_row, DETAIL_HDR, [10, 9, 44, 16, 8, 44, 11, 14, 13, 10, 12, 28])
    for i, rw in enumerate(rows):
        for j, v in enumerate(rw, 1):
            c = ws.cell(start_row + 1 + i, j, v)
            c.border = BORDER
        st = rw[-1]
        c = ws.cell(start_row + 1 + i, len(rw))
        if st in ("THIẾU", "KHÔNG NHẬP"):
            c.fill, c.font = RED, REDFONT
        elif st == "Đủ":
            c.fill = GREEN
        else:
            c.fill = GREY


def sheet_detail(wb, results):
    ws = wb.create_sheet("Chi tiết từng NQ")
    rows = []
    for ma, r in results.items():
        if r["co_don"]:
            rows += detail_rows(ma, r)
    _write_detail(ws, 1, rows)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(DETAIL_HDR))}{1 + len(rows)}"


def sheet_nuoc(wb, results):
    ws = wb.create_sheet("SOP nước")
    hdr = ["Quản lý", "Mã NQ", "Nhượng quyền", "Khu vực / Tỉnh", "Ly theo SOP (từ bánh)", "Ly Trà sữa (từ sữa bột)", "Ly Cacao",
           "Ly Pepsi", "Ly Hồng trà chanh", "Tổng ly từ NVL", "% chênh so SOP", "Sữa bột (kg)", "Trà đen (kg)",
           "Trà đen theo SOP (kg)", "Đường (kg)", "Đường theo SOP (kg)", "Kết quả"]
    _header(ws, 1, hdr, [10, 9, 44, 16] + [13] * 12 + [16])
    i = 0
    for ma, r in results.items():
        if not r["co_don"]:
            continue
        n = r["nuoc"]
        lv = n["ly_nvl"]
        ok = n["pct_ly"] is None or n["pct_ly"] >= TH_NUOC_LY
        vals = [r["ql"], ma, r["ten"], r.get("kv", "Khác"), round(n["ly_sop"]), round(lv["Trà sữa"]), round(lv["Cacao"]), round(lv["Pepsi"]),
                round(lv["Hồng trà chanh"]), round(n["ly_nvl_tong"]),
                None if n["pct_ly"] is None else round(n["pct_ly"]),
                round(n["sua"]), round(n["tra"]), round(n["tra_sop"]), round(n["duong"]), round(n["duong_sop"]),
                "Đủ" if ok else "THIẾU"]
        for j, v in enumerate(vals, 1):
            ws.cell(2 + i, j, v).border = BORDER
        ws.cell(2 + i, 17).fill = GREEN if ok else RED
        i += 1
    ws.freeze_panes = "E2"
    ws.auto_filter.ref = f"A1:Q{1 + i}"


def _text(ws, row, col, v):
    """Ghi giá trị; chuỗi bắt đầu bằng '=' được lưu dạng text (như gõ ' trước dấu =) để không thành công thức."""
    c = ws.cell(row, col, v)
    if isinstance(v, str) and v.startswith("="):
        c.data_type = "s"
        c.quotePrefix = True
    return c


def sheet_params(wb):
    ws = wb.create_sheet("Tham số")
    _header(ws, 1, ["Nguyên liệu", "Nhóm", "Ngưỡng cảnh báo thiếu (%)", "Công thức SOP"], [48, 10, 22, 90])
    formulas = {
        "thit": "Thịt = Hamburger + Pita (miếng). Thực nhập = thịt hamburger + gà + tôm + bò hỗn hợp",
        "ca": "(Hamburger+Hotdog+Pita) x 5g",
        "mayo": "(Hamburger+Pita) x 5g + Sandwich/2 x 5g",
        "dau": "(Thịt gà + thịt tôm) / 80  (lít)",
        "hop": "Hamburger + Pita (cái). Thực nhập = Hộp Burger Gà + Hộp Pita Gà",
        "tui_hd": "= số bánh Hotdog",
        "hop_sw": "= Sandwich / 2",
        "pate": "Sandwich/2 x 5g. Pate 0.5kg/bịch -> x500g",
        "jam": "Sandwich/2 miếng. Jambon 1kg nhập = 1000/250*16 = 64 miếng",
        "chabong": "Sandwich/2 x 5g. Nhập kg x1000",
        "xucxich": "= số bánh Hotdog (cây)",
        "bao": "Hamburger+Hotdog+Pita+Sandwich/2 (ly). Túi dựng ly: 1kg = 192 cái",
        "ly": "Hamburger+Hotdog+Pita+Sandwich/2",
        "mang": "như ly. 1 cuộn = 3600 ly",
        "ong": "như ly. 1 bao = 250 cây",
    }
    for i, (k, g, n, u, th) in enumerate(BANH_ITEMS):
        for j, v in enumerate([n, g, th, formulas[k]], 1):
            _text(ws, 2 + i, j, v)
    r0 = 3 + len(BANH_ITEMS)
    extra = [
        ("Sữa bột / Đường / Cacao / Pepsi", "Nước", "= 0 là KHÔNG NHẬP", "Cảnh báo khi không nhập"),
        ("Trà đen (vs sữa bột)", "Nước", -20, "Trà đen SOP = sữa bột x 200/1100 (kg); chỉ xét khi có nhập sữa bột"),
        ("Tổng ly nước quy đổi từ NVL", "Nước", TH_NUOC_LY,
         "Trà sữa: 1kg sữa = 65.45 ly; Cacao: 1kg = 32 ly; Pepsi: 1 chai = 9 ly; Chanh: 1kg = 70 ly. So với ly SOP"),
    ]
    for i, rw in enumerate(extra):
        for j, v in enumerate(rw, 1):
            _text(ws, r0 + i, j, v)


FALLBACK_KV = {
    "F1-021": "Q7",
    "F2-283": "Q6",
    "F3-122": "Q9",
    "F5-187": "Q11",
    "FBDN-14": "Đà Nẵng",
}


def load_kv_map(root_dir=ROOT):
    """Đọc bảng tra 'Khu vực / Tỉnh' từ sheet 'Ds_nhuong_quyen' của templates/BC_TONG_base.xlsx (nếu có) + FALLBACK_KV."""
    kv_map = {}
    tpl_path = os.path.join(root_dir, "templates", "BC_TONG_base.xlsx")
    if os.path.isfile(tpl_path):
        try:
            wb = openpyxl.load_workbook(tpl_path, read_only=True, data_only=True)
            ds_name = next((s for s in wb.sheetnames if s.lower() == "ds_nhuong_quyen"), None)
            if ds_name:
                ws = wb[ds_name]
                kv_col = None
                for c in range(1, ws.max_column + 1):
                    h = ws.cell(1, c).value
                    if isinstance(h, str) and "khu vực" in h.lower():
                        kv_col = c
                        break
                if kv_col is not None:
                    for row in ws.iter_rows(min_row=2, max_col=max(2, kv_col), values_only=True):
                        ma = _norm_code(row[1] if len(row) > 1 else None)
                        kv = row[kv_col - 1] if len(row) >= kv_col else None
                        if ma and isinstance(kv, str) and kv.strip():
                            kv_map[ma] = kv.strip()
            wb.close()
        except Exception:
            pass
    for ma, kv in FALLBACK_KV.items():
        kv_map.setdefault(ma, kv)
    return kv_map


def sheet_du_lieu_tho(wb, df, pivot, results, kv_map=None, rev_override=None):
    """Tạo sheet 'DuLieuTho' giống 'DuLieuTho(tuan_nay)' trong BaoCaoThangNQ."""
    ws = wb.create_sheet("DuLieuTho")
    font_name = "Calibri"
    font_hdr = Font(name=font_name, size=10, bold=True, color="FFFFFF")
    font_data = Font(name=font_name, size=10, bold=False, color="1E293B")
    font_bold = Font(name=font_name, size=10, bold=True, color="1E293B")

    fill_navy = PatternFill("solid", fgColor="1F4E78", bgColor="1F4E78")
    fill_ice = PatternFill("solid", fgColor="D9E1F2", bgColor="D9E1F2")
    fill_zebra = PatternFill("solid", fgColor="F7F9FC", bgColor="F7F9FC")
    fill_white = PatternFill("solid", fgColor="FFFFFF", bgColor="FFFFFF")

    thin_side = Side(style="thin", color="D1D5DB")
    med_navy = Side(style="medium", color="1F4E78")
    double_side = Side(style="double", color="1F4E78")
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(left=thin_side, right=thin_side, top=med_navy, bottom=double_side)

    fmt_int = "#,##0"
    fmt_dec = "#,##0.0"

    def style_cell(cell, font=font_data, fill=None, border=border_cell, align=None, num_fmt=None):
        cell.font = font
        if fill is not None:
            cell.fill = fill
        if border is not None:
            cell.border = border
        if align is not None:
            cell.alignment = align
        if num_fmt is not None:
            cell.number_format = num_fmt

    tien_num = pd.to_numeric(df["tien"], errors="coerce").fillna(0.0)
    rev = rev_override if rev_override is not None else df.assign(_tien=tien_num).groupby("ma_kh")["_tien"].sum().to_dict()
    item_names = {hh: best_name(grp["ten_hh"]) for hh, grp in df.groupby("ma_hh")}

    fixed_set = {"1001", "1004", "1003", "1002", "1214", "1200", "1203", "1201"}
    other_codes = sorted(c for c in item_names.keys() if c not in fixed_set)

    headers = [
        "Mã NQ", "NHƯỢNG QUYỀN", "Quản lý", "Khu vực / Tỉnh",
        "Tổng tiền gốc (VNĐ)", "Doanh thu (+4%) (VNĐ)",
        "Hamburger (1001)", "Hotdog (1004)", "Pita (1003)", "Sandwich miếng (1002)", "Sandwich phần (÷2)",
        "Bò thượng hạng (1214)", "Miếng gà (1200)", "Miếng tôm (1203)", "Miếng thịt (1201)",
    ] + [f"{item_names[c]} ({c})" for c in other_codes]

    for col_idx, h in enumerate(headers, 1):
        c = ws.cell(1, col_idx, h)
        style_cell(
            c,
            font=font_hdr,
            fill=fill_navy,
            align=Alignment(horizontal="center", vertical="center", wrap_text=True),
        )
        ws.column_dimensions[get_column_letter(col_idx)].width = (
            62 if col_idx == 2 else (18 if col_idx in (5, 6) else (16 if col_idx <= 15 else 18))
        )
    ws.row_dimensions[1].height = 36

    ordered_codes = sorted(pivot.keys())
    for idx, ma in enumerate(ordered_codes, start=2):
        r = results.get(ma, {})
        ten = r.get("ten") or best_name(df.loc[df["ma_kh"] == ma, "ten_kh"]) or ma
        ql = r.get("ql") or NGOAI_DM
        kv = (kv_map or {}).get(_norm_code(ma), "Khác")
        fill = fill_zebra if idx % 2 == 0 else fill_white
        p_row = pivot[ma]

        style_cell(ws.cell(idx, 1, ma), font=font_bold, fill=fill, align=Alignment(horizontal="center", vertical="center"))
        style_cell(ws.cell(idx, 2, ten), font=font_data, fill=fill, align=Alignment(horizontal="left", vertical="center"))
        style_cell(ws.cell(idx, 3, ql), font=font_data, fill=fill, align=Alignment(horizontal="center", vertical="center"))
        style_cell(ws.cell(idx, 4, kv), font=font_data, fill=fill, align=Alignment(horizontal="center", vertical="center"))
        style_cell(ws.cell(idx, 5, round(float(rev.get(ma, 0.0)))), font=font_data, fill=fill, num_fmt=fmt_int)
        style_cell(ws.cell(idx, 6, f"=ROUND(E{idx}*1.04,0)"), font=font_bold, fill=fill, num_fmt=fmt_int)

        style_cell(ws.cell(idx, 7, round(p_row.get("1001", 0.0))), fill=fill, num_fmt=fmt_int)
        style_cell(ws.cell(idx, 8, round(p_row.get("1004", 0.0))), fill=fill, num_fmt=fmt_int)
        style_cell(ws.cell(idx, 9, round(p_row.get("1003", 0.0))), fill=fill, num_fmt=fmt_int)
        style_cell(ws.cell(idx, 10, round(p_row.get("1002", 0.0))), fill=fill, num_fmt=fmt_int)
        style_cell(ws.cell(idx, 11, f"=ROUND(J{idx}/2,0)"), font=font_bold, fill=fill, num_fmt=fmt_int)
        style_cell(ws.cell(idx, 12, round(p_row.get("1214", 0.0))), fill=fill, num_fmt=fmt_int)
        style_cell(ws.cell(idx, 13, round(p_row.get("1200", 0.0))), fill=fill, num_fmt=fmt_int)
        style_cell(ws.cell(idx, 14, round(p_row.get("1203", 0.0))), fill=fill, num_fmt=fmt_int)
        style_cell(ws.cell(idx, 15, round(p_row.get("1201", 0.0))), fill=fill, num_fmt=fmt_int)

        for j, code in enumerate(other_codes, start=16):
            val = p_row.get(code, 0.0)
            style_cell(ws.cell(idx, j, round(val) if val else 0), fill=fill, num_fmt=fmt_int)
        ws.row_dimensions[idx].height = 19

    if ordered_codes:
        tot_row = 2 + len(ordered_codes)
        style_cell(
            ws.cell(tot_row, 1, "TỔNG CỘNG"),
            font=font_bold,
            fill=fill_ice,
            border=border_total,
            align=Alignment(horizontal="center", vertical="center"),
        )
        style_cell(
            ws.cell(tot_row, 2, f'=COUNTA(A2:A{tot_row - 1})&" cửa hàng có đơn"'),
            font=font_bold,
            fill=fill_ice,
            border=border_total,
        )
        style_cell(ws.cell(tot_row, 3, ""), font=font_bold, fill=fill_ice, border=border_total)
        style_cell(ws.cell(tot_row, 4, ""), font=font_bold, fill=fill_ice, border=border_total)
        for col_idx in range(5, len(headers) + 1):
            cl = get_column_letter(col_idx)
            style_cell(
                ws.cell(tot_row, col_idx, f"=ROUND(SUM({cl}2:{cl}{tot_row - 1}),0)"),
                font=font_bold,
                fill=fill_ice,
                border=border_total,
                num_fmt=fmt_int,
            )
        ws.row_dimensions[tot_row].height = 22
        ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{tot_row - 1}"
    ws.freeze_panes = "C2"


def write_report(path, results, df, master, title_info, pivot=None, ds_map=None, rev_override=None):
    if pivot is None:
        pv = df.groupby(["ma_kh", "ma_hh"])["sl"].sum()
        pivot = defaultdict(dict)
        for (kh, hh), v in pv.items():
            pivot[kh][hh] = float(v)
    wb = openpyxl.Workbook()
    sheet_summary(wb, results, title_info)
    sheet_matrix(wb, results)
    sheet_detail(wb, results)
    sheet_nuoc(wb, results)
    sheet_params(wb)
    sheet_du_lieu_tho(wb, df, pivot, results, load_kv_map(ROOT), rev_override=rev_override)
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    wb.save(path)
    return 0


def write_per_nq(folder, results, title_info):
    os.makedirs(folder, exist_ok=True)
    for ma, r in results.items():
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = ma[:31]
        ws["A1"] = f"{r['ten']} ({ma}) - QL: {r['ql']} - {title_info}"
        ws["A1"].font = Font(bold=True, size=13)
        ws["A2"] = "Tình trạng:"
        ws["B2"] = r["status"]
        ws["B2"].fill = STATUS_FILL[r["status"]]
        ws["B2"].font = Font(bold=True)
        ws["A3"] = "Cảnh báo:"
        ws["B3"] = findings_bullets(r) or "Không có"
        ws["B3"].alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[3].height = max(15, 15 * len(r["findings"]))
        ws["A4"] = (f"Bánh nhập: Hamburger {r['banh']['hamburger']:.0f} | Hotdog {r['banh']['hotdog']:.0f} | "
                    f"Pita {r['banh']['pita']:.0f} | Sandwich {r['banh']['sandwich']:.0f}")
        if r["co_don"]:
            _write_detail(ws, 6, detail_rows(ma, r))
        safe = re.sub(r'[\\/:*?"<>|]', "", f"{ma} {r['ten']}")[:90]
        wb.save(os.path.join(folder, f"{safe}.xlsx"))


# --------------------------------------------------------------------------------------
# ĐỐI CHIẾU VỚI CHECK_2026.xlsx (kiểm chứng logic)
# --------------------------------------------------------------------------------------
def validate(master_path):
    """Dựng lại pivot từ sheet 'Dữ liệu thô' của CHECK_2026 rồi so với giá trị đã tính sẵn ở sheet KIỂM TRA."""
    wbf = openpyxl.load_workbook(master_path, data_only=False)
    wbv = openpyxl.load_workbook(master_path, data_only=True)
    ct, raw = wbf["ChiTiet"], wbf["Dữ liệu thô"]
    code_col = {}
    for c in range(6, 42):
        code, idx = ct.cell(1, c).value, ct.cell(2, c).value
        if code and idx:
            code_col[str(int(code))] = int(idx)
    pivot = {}
    for r in range(3, raw.max_row + 1):
        kh = raw.cell(r, 1).value
        if not kh or kh == "(trống)":
            continue
        pivot[kh] = {code: (raw.cell(r, col).value or 0) for code, col in code_col.items()}
    master = load_master(master_path)
    results = run_check(pivot, master)
    kt = wbv["KIỂM TRA"]
    cols = {"thit": 4, "ca": 5, "mayo": 6, "dau": 7, "hop": 8, "tui_hd": 9, "hop_sw": 10, "pate": 11, "jam": 12,
            "chabong": 13, "xucxich": 14, "bao": 15, "ly": 16, "mang": 17, "ong": 18}
    bad = n = 0
    for r in range(3, 97):
        ma = kt.cell(r, 2).value
        if ma not in results:
            continue
        for k, c in cols.items():
            exp, got = kt.cell(r, c).value, results[ma]["pct"][k]
            if got is None or not isinstance(exp, (int, float)):
                continue
            n += 1
            if abs(exp - got) > 0.01:
                bad += 1
                print(f"LỆCH {ma} {k}: Excel={exp:.3f} Python={got:.3f}")
    print(f"Đối chiếu {n} ô: lệch {bad}")
    return bad == 0


def _safe_save_path(path):
    """Nếu file đang mở (PermissionError), tự động tăng hậu tố (v2), (v3)... để không lỗi."""
    if not os.path.exists(path):
        return path
    try:
        with open(path, "ab"):
            return path
    except PermissionError:
        base, ext = os.path.splitext(path)
        for v in range(2, 100):
            cand = f"{base} (v{v}){ext}"
            if not os.path.exists(cand):
                return cand
            try:
                with open(cand, "ab"):
                    return cand
            except PermissionError:
                continue
        return path


def process_report(report_path, master_path=None, out_path=None, per_nq=False):
    """Chạy toàn bộ quy trình kiểm tra từ file báo cáo tuần và trả về đường dẫn file output."""
    df, pivot = load_weekly_report(report_path)
    ds_map = load_ds_nhuong_quyen(ROOT)
    if not ds_map:
        raise FileNotFoundError("Không tìm thấy sheet 'Ds_nhuong_quyen' trong templates/BC_TONG_base.xlsx")

    allowed = set(ds_map.keys())
    df["ma_kh"] = df["ma_kh"].map(_norm_code)
    df = df[df["ma_kh"].isin(allowed)].copy()
    pivot_norm = defaultdict(dict)
    for k, v in pivot.items():
        nk = _norm_code(k)
        if nk in allowed:
            for hh, qty in v.items():
                pivot_norm[nk][hh] = pivot_norm[nk].get(hh, 0.0) + qty
    pivot = pivot_norm

    df = fix_vietnamese(df, master_path=None, master=ds_map)
    tien_num = pd.to_numeric(df["tien"], errors="coerce").fillna(0.0)
    rev_map = df.assign(_tien=tien_num).groupby("ma_kh")["_tien"].sum().to_dict()
    apply_group_value_split(ds_map, pivot, rev_map)

    results = run_check(pivot, ds_map)

    paths = [report_path] if isinstance(report_path, str) else list(report_path)
    d0, d1 = df["ngay"].min(), df["ngay"].max()
    first_base = os.path.splitext(os.path.basename(paths[0]))[0]
    title = f"Tuần {d0:%d/%m} - {d1:%d/%m/%Y}" if pd.notna(d0) else first_base
    if len(paths) == 1:
        base = first_base
    else:
        base = f"{first_base}_gop_{len(paths)}file"
    out = out_path or os.path.join(DEFAULT_OUT_DIR, f"BaoCao_NhapHang_{base}.xlsx")
    out = _safe_save_path(out)
    n_unk = write_report(out, results, df, ds_map, title, pivot=pivot, ds_map=ds_map, rev_override=rev_map)
    if per_nq:
        write_per_nq(os.path.splitext(out)[0] + "_NQ", results, title)

    cnt = defaultdict(int)
    for r in results.values():
        cnt[r["status"]] += 1
    print(f"{title}: {len(df)} dòng hàng, {len(pivot)} khách hàng có đơn, {len(ds_map)} NQ trong Ds_nhuong_quyen")
    for k, v in cnt.items():
        print(f"  {k}: {v}")
    print("Đã xuất:", out)
    return out


# --------------------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="Kiểm tra nhập hàng nhượng quyền theo tuần")
    ap.add_argument("report", nargs="*", help="1 hoặc nhiều file báo cáo tuần (.xls/.xlsx/.zip)")
    ap.add_argument("--master", default=DEFAULT_MASTER, help="Tham số giữ tương thích (không còn dùng)")
    ap.add_argument("--out", default=None, help="File Excel kết quả")
    ap.add_argument("--per-nq", action="store_true", help="Xuất thêm 1 file Excel riêng cho từng NQ")
    ap.add_argument("--validate", action="store_true", help="Đối chiếu logic với CHECK_2026.xlsx")
    a = ap.parse_args()

    if a.validate:
        sys.exit(0 if validate(a.master) else 1)
    if not a.report:
        ap.error("Cần truyền ít nhất 1 file báo cáo tuần")

    report_arg = a.report[0] if len(a.report) == 1 else a.report
    process_report(report_arg, a.master, a.out, a.per_nq)


if __name__ == "__main__":
    main()


