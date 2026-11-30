# -*- coding: utf-8 -*-
"""
Công cụ chuyển đổi bảng mã tiếng Việt cũ (TCVN3/ABC, VNI-Windows, VIQR, Unicode NFD)
sang Unicode dựng sẵn (NFC) cho nhiều định dạng file (.txt, .csv, .xlsx, .xlsm, .xls, .docx, ...).
"""
import copy
import os
import re
import unicodedata
from typing import Callable, Dict, List, Optional, Tuple

# ==============================================================================
# 1. BẢNG ÁNH XẠ TCVN3 (ABC) -> UNICODE
# ==============================================================================
TCVN3_MAP: Dict[str, str] = {
    # Chữ hoa cơ bản trong TCVN3
    "\u00a1": "Ă",  # ¡
    "\u00a2": "Â",  # ¢
    "\u00a7": "Đ",  # §
    "\u00a3": "Ê",  # £
    "\u00a4": "Ô",  # ¤
    "\u00a5": "Ơ",  # ¥
    "\u00a6": "Ư",  # ¦
    # a
    "\u00b8": "á",  # ¸
    "\u00b5": "à",  # µ
    "\u00b6": "ả",  # ¶
    "\u00b7": "ã",  # ·
    "\u00b9": "ạ",  # ¹
    # ă
    "\u00a8": "ă",  # ¨
    "\u00be": "ắ",  # ¾
    "\u00bb": "ằ",  # »
    "\u00bc": "ẳ",  # ¼
    "\u00bd": "ẵ",  # ½
    "\u00c6": "ặ",  # Æ
    # â
    "\u00a9": "â",  # ©
    "\u00ca": "ấ",  # Ê
    "\u00c7": "ầ",  # Ç
    "\u00c8": "ẩ",  # È
    "\u00c9": "ẫ",  # É
    "\u00cb": "ậ",  # Ë
    # đ
    "\u00ae": "đ",  # ®
    # e
    "\u00d0": "é",  # Ð
    "\u00cc": "è",  # Ì
    "\u00ce": "ẻ",  # Î
    "\u00cf": "ẽ",  # Ï
    "\u00d1": "ẹ",  # Ñ
    # ê
    "\u00aa": "ê",  # ª
    "\u00d5": "ế",  # Õ
    "\u00d2": "ề",  # Ò
    "\u00d3": "ể",  # Ó
    "\u00d4": "ễ",  # Ô
    "\u00d6": "ệ",  # Ö
    # i
    "\u00dd": "í",  # Ý
    "\u00d7": "ì",  # ×
    "\u00d8": "ỉ",  # Ø
    "\u00dc": "ĩ",  # Ü
    "\u00de": "ị",  # Þ
    # o
    "\u00e3": "ó",  # ã
    "\u00df": "ò",  # ß
    "\u00e1": "ỏ",  # á
    "\u00e2": "õ",  # â
    "\u00e4": "ọ",  # ä
    # ô
    "\u00ab": "ô",  # «
    "\u00e8": "ố",  # è
    "\u00e5": "ồ",  # å
    "\u00e6": "ổ",  # æ
    "\u00e7": "ỗ",  # ç
    "\u00e9": "ộ",  # é
    # ơ
    "\u00ac": "ơ",  # ¬
    "\u00ed": "ớ",  # í
    "\u00ea": "ờ",  # ê
    "\u00eb": "ở",  # ë
    "\u00ec": "ỡ",  # ì
    "\u00ee": "ợ",  # î
    # u
    "\u00f3": "ú",  # ó
    "\u00ef": "ù",  # ï
    "\u00f1": "ủ",  # ñ
    "\u00f2": "ũ",  # ò
    "\u00f4": "ụ",  # ô
    # ư
    "\u00ad": "ư",  # soft hyphen
    "\u00f8": "ứ",  # ø
    "\u00f5": "ừ",  # õ
    "\u00f6": "ử",  # ö
    "\u00f7": "ữ",  # ÷
    "\u00f9": "ự",  # ù
    # y
    "\u00fd": "ý",  # ý
    "\u00fa": "ỳ",  # ú
    "\u00fb": "ỷ",  # û
    "\u00fc": "ỹ",  # ü
    "\u00fe": "ỵ",  # þ
}

TCVN3_TRANS = str.maketrans(TCVN3_MAP)
TCVN3_HINT_CHARS = set("µ¸¹¶·¨»¼½¾Æ®ÌÎÏÐÑªÒÓÔÕÖ×ØÜÞß«¬­ø÷ùýþ¡¢£¤¥¦§")

# ==============================================================================
# 2. BẢNG ÁNH XẠ VNI-WINDOWS -> UNICODE
# ==============================================================================
# Ký tự ghép 2 byte (nguyên âm + dấu/mũ)
_VNI_TWO_CHAR_BASE: Dict[str, str] = {
    # a + dấu thường
    "aù": "á", "aø": "à", "aû": "ả", "aõ": "ã", "aï": "ạ",
    # a + mũ (â)
    "aâ": "â", "aá": "ấ", "aà": "ầ", "aå": "ẩ", "aã": "ẫ", "aä": "ậ",
    # a + trăng (ă)
    "aê": "ă", "aé": "ắ", "aè": "ằ", "aú": "ẳ", "aü": "ẵ", "aë": "ặ",
    # e + dấu thường
    "eù": "é", "eø": "è", "eû": "ẻ", "eõ": "ẽ", "eï": "ẹ",
    # e + mũ (ê)
    "eâ": "ê", "eá": "ế", "eà": "ề", "eå": "ể", "eã": "ễ", "eä": "ệ",
    # o + dấu thường
    "où": "ó", "oø": "ò", "oû": "ỏ", "oõ": "õ", "oï": "ọ",
    # o + mũ (ô)
    "oâ": "ô", "oá": "ố", "oà": "ồ", "oå": "ổ", "oã": "ỗ", "oä": "ộ",
    # ô (ơ trong VNI) + dấu
    "ôù": "ớ", "ôø": "ờ", "ôû": "ở", "ôõ": "ỡ", "ôï": "ợ",
    # u + dấu thường
    "uù": "ú", "uø": "ù", "uû": "ủ", "uõ": "ũ", "uï": "ụ",
    # ö (ư trong VNI) + dấu
    "öù": "ứ", "öø": "ừ", "öû": "ử", "öõ": "ữ", "öï": "ự",
    # y + dấu
    "yù": "ý", "yø": "ỳ", "yû": "ỷ", "yõ": "ỹ", "yï": "ỵ",
}

VNI_TWO_CHAR_MAP: Dict[str, str] = {}
for _k, _v in _VNI_TWO_CHAR_BASE.items():
    VNI_TWO_CHAR_MAP[_k] = _v
    _up_k_all = _k[0].upper() + _k[1].upper()
    _up_k_mix = _k[0].upper() + _k[1]
    VNI_TWO_CHAR_MAP[_up_k_all] = _v.upper()
    VNI_TWO_CHAR_MAP[_up_k_mix] = _v.upper()

VNI_SINGLE_CHAR_MAP: Dict[str, str] = {
    "ñ": "đ", "Ñ": "Đ",
    "ô": "ơ", "Ô": "Ơ",
    "ö": "ư", "Ö": "Ư",
    "í": "í", "Í": "Í",
    "ì": "ì", "Ì": "Ì",
    "æ": "ỉ", "Æ": "Ỉ",
    "ó": "ĩ", "Ó": "Ĩ",
    "ò": "ị", "Ò": "Ị",
    "î": "ỵ", "Î": "Ỵ",
}

_VNI_ALL_MAP: Dict[str, str] = {**VNI_SINGLE_CHAR_MAP, **VNI_TWO_CHAR_MAP}
_VNI_ALL_RE = re.compile(
    "|".join(re.escape(k) for k in sorted(_VNI_ALL_MAP.keys(), key=len, reverse=True))
)

_VNI_HINT_PATTERNS = re.compile(
    r"(?:[aAeEoOuUyY][ùøûõïÙØÛÕÏ]"
    r"|[aAeEoO][âáàåãäÂÁÀÅÃÄ]"
    r"|[aA][êéèúüëÊÉÈÚÜË]"
    r"|[ôÔöÖ][ùøûõïÙØÛÕÏ]"
    r"|[ñÑæÆîÎ])"
)

# ==============================================================================
# 3. BẢNG ÁNH XẠ VIQR -> UNICODE
# ==============================================================================
_VIQR_MAP: List[Tuple[str, str]] = [
    ("a('", "ắ"), ("a(`", "ằ"), ("a(?", "ẳ"), ("a(~", "ẵ"), ("a(.", "ặ"), ("a(", "ă"),
    ("A('", "Ắ"), ("A(`", "Ằ"), ("A(?", "Ẳ"), ("A(~", "Ẵ"), ("A(.", "Ặ"), ("A(", "Ă"),
    ("a^'", "ấ"), ("a^`", "ầ"), ("a^?", "ẩ"), ("a^~", "ẫ"), ("a^.", "ậ"), ("a^", "â"),
    ("A^'", "Ấ"), ("A^`", "Ầ"), ("A^?", "Ẩ"), ("A^~", "Ẫ"), ("A^.", "Ậ"), ("A^", "Â"),
    ("e^'", "ế"), ("e^`", "ề"), ("e^?", "ể"), ("e^~", "ễ"), ("e^.", "ệ"), ("e^", "ê"),
    ("E^'", "Ế"), ("E^`", "Ề"), ("E^?", "Ể"), ("E^~", "Ễ"), ("E^.", "Ệ"), ("E^", "Ê"),
    ("o^'", "ố"), ("o^`", "ồ"), ("o^?", "ổ"), ("o^~", "ỗ"), ("o^.", "ộ"), ("o^", "ô"),
    ("O^'", "Ố"), ("O^`", "Ồ"), ("O^?", "Ổ"), ("O^~", "Ỗ"), ("O^.", "Ộ"), ("O^", "Ô"),
    ("o+'", "ớ"), ("o+`", "ờ"), ("o+?", "ở"), ("o+~", "ỡ"), ("o+.", "ợ"), ("o+", "ơ"),
    ("O+'", "Ớ"), ("O+`", "Ờ"), ("O+?", "Ở"), ("O+~", "Ỡ"), ("O+.", "Ợ"), ("O+", "Ơ"),
    ("u+'", "ứ"), ("u+`", "ừ"), ("u+?", "ử"), ("u+~", "ữ"), ("u+.", "ự"), ("u+", "ư"),
    ("U+'", "Ứ"), ("U+`", "Ừ"), ("U+?", "Ử"), ("U+~", "Ữ"), ("U+.", "Ự"), ("U+", "Ư"),
    ("a'", "á"), ("a`", "à"), ("a?", "ả"), ("a~", "ã"), ("a.", "ạ"),
    ("A'", "Á"), ("A`", "À"), ("A?", "Ả"), ("A~", "Ã"), ("A.", "Ạ"),
    ("e'", "é"), ("e`", "è"), ("e?", "ẻ"), ("e~", "ẽ"), ("e.", "ẹ"),
    ("E'", "É"), ("E`", "È"), ("E?", "Ẻ"), ("E~", "Ẽ"), ("E.", "Ẹ"),
    ("i'", "í"), ("i`", "ì"), ("i?", "ỉ"), ("i~", "ĩ"), ("i.", "ị"),
    ("I'", "Í"), ("I`", "Ì"), ("I?", "Ỉ"), ("I~", "Ĩ"), ("I.", "Ị"),
    ("o'", "ó"), ("o`", "ò"), ("o?", "ỏ"), ("o~", "õ"), ("o.", "ọ"),
    ("O'", "Ó"), ("O`", "Ò"), ("O?", "Ỏ"), ("O~", "Õ"), ("O.", "Ọ"),
    ("u'", "ú"), ("u`", "ù"), ("u?", "ủ"), ("u~", "ũ"), ("u.", "ụ"),
    ("U'", "Ú"), ("U`", "Ù"), ("U?", "Ủ"), ("U~", "Ũ"), ("U.", "Ụ"),
    ("y'", "ý"), ("y`", "ỳ"), ("y?", "ỷ"), ("y~", "ỹ"), ("y.", "ỵ"),
    ("Y'", "Ý"), ("Y`", "Ỳ"), ("Y?", "Ỷ"), ("Y~", "Ỹ"), ("Y.", "Ỵ"),
    ("dd", "đ"), ("DD", "Đ"), ("Dd", "Đ"),
]
_VIQR_DICT = dict(_VIQR_MAP)
_VIQR_RE = re.compile("|".join(re.escape(k) for k, _ in _VIQR_MAP))

# ==============================================================================
# 4. HÀM CHUYỂN ĐỔI & NHẬN DIỆN
# ==============================================================================
LEGACY_FONT_PREFIXES = (".vn", "vni-", "vni ", "vn-", "abc")


def is_legacy_font_name(font_name: Optional[str]) -> bool:
    if not font_name:
        return False
    low = font_name.strip().lower()
    return low.startswith(LEGACY_FONT_PREFIXES)


def tcvn3_to_unicode(text: str) -> str:
    if not text:
        return text
    return unicodedata.normalize("NFC", text.translate(TCVN3_TRANS))


def vni_to_unicode(text: str) -> str:
    if not text:
        return text
    converted = _VNI_ALL_RE.sub(lambda m: _VNI_ALL_MAP[m.group(0)], text)
    return unicodedata.normalize("NFC", converted)


def viqr_to_unicode(text: str) -> str:
    if not text:
        return text
    return unicodedata.normalize("NFC", _VIQR_RE.sub(lambda m: _VIQR_DICT[m.group(0)], text))


def nfd_to_unicode(text: str) -> str:
    if not text:
        return text
    return unicodedata.normalize("NFC", text)


def detect_encoding(text: str) -> str:
    """Tự động nhận diện bảng mã: 'tcvn3', 'vni', 'nfd', hoặc 'unicode'."""
    if not text:
        return "unicode"

    sample = text[:50000]
    # Kiểm tra Unicode tổ hợp (NFD): có dấu thanh tách rời
    if any("\u0300" <= ch <= "\u036f" for ch in sample):
        # Có thể là NFD (tổ hợp), kiểm tra thêm nếu không có ký tự TCVN3/VNI
        pass

    vni_hits = len(_VNI_HINT_PATTERNS.findall(sample))
    tcvn3_hits = sum(1 for ch in sample if ch in TCVN3_HINT_CHARS)

    # Nếu đã có nhiều ký tự Unicode tiếng Việt đặc trưng (ă, đ, ơ, ư, ấ, ệ, ...)
    unicode_vi_hits = sum(1 for ch in sample if "\u0102" <= ch <= "\u01b0" or "\u1ea0" <= ch <= "\u1ef9")

    if tcvn3_hits > vni_hits and tcvn3_hits >= 2 and tcvn3_hits >= unicode_vi_hits:
        return "tcvn3"
    if vni_hits > tcvn3_hits and vni_hits >= 2 and vni_hits >= unicode_vi_hits:
        return "vni"
    if tcvn3_hits >= 2 and unicode_vi_hits == 0:
        return "tcvn3"
    if vni_hits >= 2 and unicode_vi_hits == 0:
        return "vni"
    if any("\u0300" <= ch <= "\u036f" for ch in sample):
        return "nfd"
    return "unicode"


def convert_text(text: str, source_encoding: str = "auto") -> Tuple[str, str]:
    """Chuyển đổi chuỗi văn bản sang Unicode NFC. Trả về (chuỗi_mới, bảng_mã_đã_dùng)."""
    if not text:
        return text, "unicode"
    enc = detect_encoding(text) if source_encoding == "auto" else source_encoding
    if enc == "tcvn3":
        return tcvn3_to_unicode(text), "tcvn3"
    if enc == "vni":
        return vni_to_unicode(text), "vni"
    if enc == "viqr":
        return viqr_to_unicode(text), "viqr"
    if enc == "nfd":
        return nfd_to_unicode(text), "nfd"
    return unicodedata.normalize("NFC", text), "unicode"


# ==============================================================================
# 5. XỬ LÝ TỪNG ĐỊNH DẠNG FILE
# ==============================================================================
TEXT_EXTENSIONS = {".txt", ".csv", ".tsv", ".md", ".json", ".xml", ".html", ".htm", ".srt", ".log"}
EXCEL_OPENPYXL_EXTENSIONS = {".xlsx", ".xlsm"}
EXCEL_LEGACY_EXTENSIONS = {".xls"}
WORD_EXTENSIONS = {".docx"}
SUPPORTED_EXTENSIONS = TEXT_EXTENSIONS | EXCEL_OPENPYXL_EXTENSIONS | EXCEL_LEGACY_EXTENSIONS | WORD_EXTENSIONS


def _read_text_smart(path: str) -> str:
    raw = open(path, "rb").read()
    # Thử UTF-8 trước (nếu có BOM hoặc UTF-8 hợp lệ)
    if raw.startswith(b"\xef\xbb\xbf"):
        return raw.decode("utf-8-sig")
    try:
        return raw.decode("utf-8")
    except UnicodeDecodeError:
        pass
    try:
        return raw.decode("cp1252")
    except UnicodeDecodeError:
        return raw.decode("latin-1")


def _convert_text_file(in_path: str, out_path: str, source_encoding: str) -> str:
    content = _read_text_smart(in_path)
    converted, used_enc = convert_text(content, source_encoding)
    ext = os.path.splitext(out_path)[1].lower()
    # Với .csv dùng utf-8-sig để Excel mở không lỗi font
    encoding_out = "utf-8-sig" if ext == ".csv" else "utf-8"
    with open(out_path, "w", encoding=encoding_out, newline="") as f:
        f.write(converted)
    return used_enc


def _replace_openpyxl_font(cell, target_font: Optional[str]):
    if not target_font:
        return
    cur_font = cell.font
    if cur_font is None:
        return
    if is_legacy_font_name(cur_font.name) or target_font:
        new_font = copy.copy(cur_font)
        new_font.name = target_font
        cell.font = new_font


def _convert_xlsx_file(in_path: str, out_path: str, source_encoding: str, target_font: Optional[str]) -> str:
    import openpyxl

    keep_vba = in_path.lower().endswith(".xlsm")
    wb = openpyxl.load_workbook(in_path, keep_vba=keep_vba)

    # Thu thập mẫu text để auto-detect nhất quán trên cả workbook
    samples: List[str] = []
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str) and not val.startswith("="):
                    samples.append(val)
                    if len(samples) >= 500:
                        break
            if len(samples) >= 500:
                break

    used_enc = detect_encoding("\n".join(samples)) if source_encoding == "auto" else source_encoding

    for ws in wb.worksheets:
        # Đổi tên sheet nếu cần
        new_title, _ = convert_text(ws.title, used_enc)
        if new_title and new_title != ws.title:
            ws.title = new_title[:31]

        for row in ws.iter_rows():
            for cell in row:
                val = cell.value
                if isinstance(val, str) and not val.startswith("="):
                    cell.value, _ = convert_text(val, used_enc)
                if target_font and cell.has_style:
                    if is_legacy_font_name(getattr(cell.font, "name", None)) or used_enc in ("tcvn3", "vni"):
                        _replace_openpyxl_font(cell, target_font)

    wb.save(out_path)
    return used_enc


def _convert_xls_file(in_path: str, out_path: str, source_encoding: str, target_font: Optional[str]) -> str:
    import openpyxl
    from openpyxl.styles import Font
    import xlrd

    book = xlrd.open_workbook(in_path)
    samples: List[str] = []
    for s_idx in range(book.nsheets):
        sh = book.sheet_by_index(s_idx)
        for r in range(min(sh.nrows, 200)):
            for c in range(sh.ncols):
                val = sh.cell_value(r, c)
                if isinstance(val, str):
                    samples.append(val)

    used_enc = detect_encoding("\n".join(samples)) if source_encoding == "auto" else source_encoding

    out_wb = openpyxl.Workbook()
    out_wb.remove(out_wb.active)
    font_name = target_font or "Arial"

    for s_idx in range(book.nsheets):
        sh = book.sheet_by_index(s_idx)
        title, _ = convert_text(sh.name, used_enc)
        ws = out_wb.create_sheet(title=(title or f"Sheet{s_idx + 1}")[:31])
        for r in range(sh.nrows):
            for c in range(sh.ncols):
                cell_obj = sh.cell(r, c)
                val = cell_obj.value
                if cell_obj.ctype == xlrd.XL_CELL_TEXT and isinstance(val, str):
                    val, _ = convert_text(val, used_enc)
                elif cell_obj.ctype == xlrd.XL_CELL_DATE:
                    try:
                        val = xlrd.xldate_as_datetime(val, book.datemode)
                    except Exception:
                        pass
                out_cell = ws.cell(row=r + 1, column=c + 1, value=val)
                out_cell.font = Font(name=font_name, size=11)

    out_wb.save(out_path)
    return used_enc


def _set_docx_run_font(run, font_name: str):
    from docx.oxml.ns import qn

    run.font.name = font_name
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        from docx.oxml import OxmlElement
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)


def _convert_docx_file(in_path: str, out_path: str, source_encoding: str, target_font: Optional[str]) -> str:
    from docx import Document

    doc = Document(in_path)

    def iter_all_paragraphs():
        for p in doc.paragraphs:
            yield p
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        yield p
        for section in doc.sections:
            for hf in (section.header, section.footer, section.first_page_header, section.first_page_footer):
                if hf is not None:
                    for p in hf.paragraphs:
                        yield p
                    for table in hf.tables:
                        for row in table.rows:
                            for cell in row.cells:
                                for p in cell.paragraphs:
                                    yield p

    samples: List[str] = []
    for p in iter_all_paragraphs():
        if p.text:
            samples.append(p.text)
            if len(samples) >= 300:
                break

    used_enc = detect_encoding("\n".join(samples)) if source_encoding == "auto" else source_encoding

    for p in iter_all_paragraphs():
        for run in p.runs:
            if run.text:
                run.text, _ = convert_text(run.text, used_enc)
            if target_font:
                if is_legacy_font_name(run.font.name) or used_enc in ("tcvn3", "vni"):
                    _set_docx_run_font(run, target_font)

    doc.save(out_path)
    return used_enc


def build_output_path(in_path: str, output_dir: str) -> str:
    base = os.path.basename(in_path)
    stem, ext = os.path.splitext(base)
    if ext.lower() == ".xls":
        ext = ".xlsx"
    out_name = f"{stem}_unicode{ext}"
    candidate = os.path.join(output_dir, out_name)
    # Tránh ghi đè nếu có 2 file trùng tên từ 2 thư mục khác nhau
    idx = 2
    while os.path.exists(candidate) and os.path.abspath(candidate) == os.path.abspath(in_path):
        candidate = os.path.join(output_dir, f"{stem}_unicode_{idx}{ext}")
        idx += 1
    return candidate


def convert_file(
    in_path: str,
    output_dir: str,
    source_encoding: str = "auto",
    target_font: Optional[str] = "Arial",
) -> Dict[str, str]:
    """Chuyển đổi một file và trả về dict thông tin kết quả."""
    if not os.path.exists(in_path):
        return {"input_path": in_path, "output_path": "", "encoding": "", "status": "error", "error": "Không tìm thấy file."}

    os.makedirs(output_dir, exist_ok=True)
    ext = os.path.splitext(in_path)[1].lower()
    out_path = build_output_path(in_path, output_dir)

    try:
        if ext in TEXT_EXTENSIONS:
            used_enc = _convert_text_file(in_path, out_path, source_encoding)
        elif ext in EXCEL_OPENPYXL_EXTENSIONS:
            used_enc = _convert_xlsx_file(in_path, out_path, source_encoding, target_font)
        elif ext in EXCEL_LEGACY_EXTENSIONS:
            used_enc = _convert_xls_file(in_path, out_path, source_encoding, target_font)
        elif ext in WORD_EXTENSIONS:
            used_enc = _convert_docx_file(in_path, out_path, source_encoding, target_font)
        else:
            return {
                "input_path": in_path,
                "output_path": "",
                "encoding": "",
                "status": "error",
                "error": f"Định dạng chưa hỗ trợ: {ext}",
            }
        return {
            "input_path": in_path,
            "output_path": out_path,
            "encoding": used_enc,
            "status": "ok",
            "error": "",
        }
    except Exception as exc:
        return {
            "input_path": in_path,
            "output_path": "",
            "encoding": "",
            "status": "error",
            "error": str(exc),
        }


def convert_files(
    file_paths: List[str],
    output_dir: str,
    source_encoding: str = "auto",
    target_font: Optional[str] = "Arial",
    progress_cb: Optional[Callable[[int, int, Dict[str, str]], None]] = None,
) -> List[Dict[str, str]]:
    """Chuyển đổi hàng loạt nhiều file và trả về danh sách kết quả."""
    results: List[Dict[str, str]] = []
    total = len(file_paths)
    for idx, path in enumerate(file_paths, start=1):
        res = convert_file(path, output_dir, source_encoding=source_encoding, target_font=target_font)
        results.append(res)
        if progress_cb is not None:
            progress_cb(idx, total, res)
    return results
