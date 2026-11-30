# -*- coding: utf-8 -*-
"""
Giao diện kéo-thả / chọn nhiều file để chuyển đổi font/bảng mã tiếng Việt cũ
(TCVN3/ABC, VNI-Windows, VIQR, Unicode NFD) sang Unicode dựng sẵn (NFC).
"""
import os
import re
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import List

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
    HAS_DND = True
except Exception:
    HAS_DND = False

if getattr(sys, "frozen", False):
    ROOT_DIR = os.path.dirname(os.path.abspath(sys.executable))
else:
    ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

_WF_DIR = os.path.join(ROOT_DIR, "workflow")
if os.path.isdir(_WF_DIR) and _WF_DIR not in sys.path:
    sys.path.insert(0, _WF_DIR)

import font_converter as fc  # noqa: E402


ENCODING_OPTIONS = [
    ("Tự động nhận diện (TCVN3 / VNI / NFD)", "auto"),
    ("TCVN3 (ABC / .VnTime, .VnArial...)", "tcvn3"),
    ("VNI-Windows (VNI-Times, VNI-Helve...)", "vni"),
    ("VIQR (a^', d-a~...)", "viqr"),
    ("Unicode Tổ hợp (NFD -> NFC)", "nfd"),
]

FONT_OPTIONS = [
    ("Arial", "Arial"),
    ("Times New Roman", "Times New Roman"),
    ("Calibri", "Calibri"),
    ("Tahoma", "Tahoma"),
    ("Giữ nguyên tên font gốc", ""),
]


def parse_dropped_items(raw_data: str, root: tk.Tk = None) -> List[str]:
    raw = (raw_data or "").strip()
    if not raw:
        return []
    if root is not None:
        try:
            items = list(root.tk.splitlist(raw))
            if items:
                return [s.strip().strip('"') for s in items if s and s.strip()]
        except Exception:
            pass
    tokens = re.findall(r"\{([^}]+)\}|(\S+)", raw)
    return [a or b for a, b in tokens if (a or b)]


def expand_paths(paths: List[str]) -> List[str]:
    """Mở rộng thư mục thành danh sách các file được hỗ trợ."""
    collected: List[str] = []
    for p in paths:
        if os.path.isdir(p):
            for dirpath, _, filenames in os.walk(p):
                for fn in sorted(filenames):
                    ext = os.path.splitext(fn)[1].lower()
                    if ext in fc.SUPPORTED_EXTENSIONS:
                        collected.append(os.path.join(dirpath, fn))
        elif os.path.isfile(p):
            collected.append(p)
    return collected


class FontConverterApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Chuyển Đổi Font Cũ Sang Unicode - Batch Converter")
        self.root.geometry("720x580")
        self.root.minsize(640, 520)
        self.root.configure(bg="#F5F7FA")

        self.files: List[str] = []
        self.is_running = False

        self.encoding_var = tk.StringVar(value=ENCODING_OPTIONS[0][0])
        self.font_var = tk.StringVar(value=FONT_OPTIONS[0][0])
        self.output_dir_var = tk.StringVar(value=os.path.join(ROOT_DIR, "output_unicode"))
        self.status_var = tk.StringVar(
            value="Sẵn sàng. Kéo thả nhiều file hoặc thư mục vào vùng bên dưới."
        )

        self._build_ui()
        self._center_window()

    def _center_window(self):
        self.root.update_idletasks()
        w = self.root.winfo_width()
        h = self.root.winfo_height()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        self.root.geometry(f"{w}x{h}+{(sw - w) // 2}+{(sh - h) // 2}")

    def _build_ui(self):
        pad = 14
        header = tk.Frame(self.root, bg="#1E3A8A", pady=12)
        header.pack(fill="x")
        tk.Label(
            header,
            text="CHUYỂN ĐỔI FONT CŨ SANG UNICODE",
            font=("Segoe UI", 14, "bold"),
            fg="white",
            bg="#1E3A8A",
        ).pack()
        tk.Label(
            header,
            text="Hỗ trợ nhiều file cùng lúc: .xlsx, .xlsm, .xls, .docx, .txt, .csv, .md, .srt...",
            font=("Segoe UI", 9),
            fg="#DBEAFE",
            bg="#1E3A8A",
        ).pack(pady=(2, 0))

        body = tk.Frame(self.root, bg="#F5F7FA", padx=pad, pady=10)
        body.pack(fill="both", expand=True)

        # Vùng kéo thả / danh sách file
        drop_frame = tk.LabelFrame(
            body,
            text=" 1. Danh sách file đầu vào (hỗ trợ kéo thả nhiều file / thư mục) ",
            font=("Segoe UI", 9, "bold"),
            bg="#F5F7FA",
            fg="#1E293B",
            padx=8,
            pady=8,
        )
        drop_frame.pack(fill="both", expand=True)

        list_container = tk.Frame(drop_frame, bg="#FFFFFF", highlightbackground="#CBD5E1", highlightthickness=1)
        list_container.pack(fill="both", expand=True)

        self.file_listbox = tk.Listbox(
            list_container,
            selectmode=tk.EXTENDED,
            font=("Segoe UI", 9),
            bg="#FFFFFF",
            fg="#0F172A",
            borderwidth=0,
            highlightthickness=0,
        )
        sb = ttk.Scrollbar(list_container, orient="vertical", command=self.file_listbox.yview)
        self.file_listbox.configure(yscrollcommand=sb.set)
        self.file_listbox.pack(side="left", fill="both", expand=True, padx=4, pady=4)
        sb.pack(side="right", fill="y")

        if HAS_DND:
            for widget in (drop_frame, list_container, self.file_listbox):
                widget.drop_target_register(DND_FILES)
                widget.dnd_bind("<<Drop>>", self._on_drop)

        btn_row = tk.Frame(drop_frame, bg="#F5F7FA")
        btn_row.pack(fill="x", pady=(8, 0))
        ttk.Button(btn_row, text="+ Thêm nhiều file...", command=self._add_files).pack(side="left")
        ttk.Button(btn_row, text="+ Thêm thư mục...", command=self._add_folder).pack(side="left", padx=(6, 0))
        ttk.Button(btn_row, text="Xóa dòng chọn", command=self._remove_selected).pack(side="left", padx=(6, 0))
        ttk.Button(btn_row, text="Xóa tất cả", command=self._clear_files).pack(side="left", padx=(6, 0))
        self.count_label = tk.Label(btn_row, text="0 file", font=("Segoe UI", 9, "bold"), bg="#F5F7FA", fg="#334155")
        self.count_label.pack(side="right")

        # Tùy chọn chuyển đổi
        opt_frame = tk.LabelFrame(
            body,
            text=" 2. Tùy chọn chuyển đổi & thư mục kết quả ",
            font=("Segoe UI", 9, "bold"),
            bg="#F5F7FA",
            fg="#1E293B",
            padx=8,
            pady=8,
        )
        opt_frame.pack(fill="x", pady=(10, 0))

        row1 = tk.Frame(opt_frame, bg="#F5F7FA")
        row1.pack(fill="x", pady=2)
        tk.Label(row1, text="Bảng mã nguồn:", width=16, anchor="w", bg="#F5F7FA", font=("Segoe UI", 9)).pack(side="left")
        enc_cb = ttk.Combobox(
            row1,
            textvariable=self.encoding_var,
            values=[label for label, _ in ENCODING_OPTIONS],
            state="readonly",
            width=36,
        )
        enc_cb.pack(side="left", padx=(0, 12))

        tk.Label(row1, text="Font Unicode đích:", anchor="w", bg="#F5F7FA", font=("Segoe UI", 9)).pack(side="left")
        font_cb = ttk.Combobox(
            row1,
            textvariable=self.font_var,
            values=[label for label, _ in FONT_OPTIONS],
            state="readonly",
            width=22,
        )
        font_cb.pack(side="left", padx=(6, 0), fill="x", expand=True)

        row2 = tk.Frame(opt_frame, bg="#F5F7FA")
        row2.pack(fill="x", pady=(6, 2))
        tk.Label(row2, text="Thư mục đầu ra:", width=16, anchor="w", bg="#F5F7FA", font=("Segoe UI", 9)).pack(side="left")
        ttk.Entry(row2, textvariable=self.output_dir_var).pack(side="left", fill="x", expand=True, padx=(0, 6))
        ttk.Button(row2, text="Chọn...", command=self._choose_output_dir).pack(side="left")

        # Nút chạy & tiến trình
        action_frame = tk.Frame(body, bg="#F5F7FA")
        action_frame.pack(fill="x", pady=(10, 0))

        self.run_btn = tk.Button(
            action_frame,
            text="CHUYỂN ĐỔI SANG UNICODE",
            command=self._start_convert,
            font=("Segoe UI", 10, "bold"),
            bg="#16A34A",
            fg="white",
            activebackground="#15803D",
            activeforeground="white",
            relief="flat",
            padx=18,
            pady=8,
            cursor="hand2",
        )
        self.run_btn.pack(side="left")

        self.open_out_btn = ttk.Button(
            action_frame, text="Mở thư mục kết quả", command=self._open_output_dir
        )
        self.open_out_btn.pack(side="right")

        self.progress = ttk.Progressbar(body, mode="determinate")
        self.progress.pack(fill="x", pady=(8, 4))

        tk.Label(
            body,
            textvariable=self.status_var,
            font=("Segoe UI", 9),
            bg="#F5F7FA",
            fg="#1E293B",
            anchor="w",
        ).pack(fill="x")

        # Log kết quả
        self.log_text = tk.Text(
            body,
            height=6,
            font=("Consolas", 9),
            bg="#0F172A",
            fg="#E2E8F0",
            relief="flat",
            state="disabled",
        )
        self.log_text.pack(fill="both", expand=False, pady=(4, 0))

    def _append_files(self, paths: List[str]):
        expanded = expand_paths(paths)
        existing = set(self.files)
        added = 0
        for p in expanded:
            norm = os.path.abspath(p)
            if norm not in existing:
                self.files.append(norm)
                self.file_listbox.insert(tk.END, norm)
                existing.add(norm)
                added += 1
        if self.files and self.output_dir_var.get() == os.path.join(ROOT_DIR, "output_unicode"):
            first_dir = os.path.dirname(self.files[0])
            self.output_dir_var.set(os.path.join(first_dir, "output_unicode"))
        self.count_label.config(text=f"{len(self.files)} file")
        if added:
            self.status_var.set(f"Đã thêm {added} file. Tổng cộng {len(self.files)} file sẵn sàng chuyển đổi.")

    def _on_drop(self, event):
        items = parse_dropped_items(event.data, self.root)
        self._append_files(items)

    def _add_files(self):
        ext_list = " ".join(f"*{ext}" for ext in sorted(fc.SUPPORTED_EXTENSIONS))
        chosen = filedialog.askopenfilenames(
            title="Chọn nhiều file cần chuyển đổi font",
            filetypes=[
                ("Tất cả file hỗ trợ", ext_list),
                ("Excel", "*.xlsx *.xlsm *.xls"),
                ("Word", "*.docx"),
                ("Văn bản / CSV", "*.txt *.csv *.tsv *.md *.srt *.json *.xml *.html"),
                ("Mọi file", "*.*"),
            ],
        )
        if chosen:
            self._append_files(list(chosen))

    def _add_folder(self):
        folder = filedialog.askdirectory(title="Chọn thư mục chứa các file cần chuyển đổi")
        if folder:
            self._append_files([folder])

    def _remove_selected(self):
        indices = list(self.file_listbox.curselection())
        for idx in reversed(indices):
            self.file_listbox.delete(idx)
            del self.files[idx]
        self.count_label.config(text=f"{len(self.files)} file")

    def _clear_files(self):
        self.file_listbox.delete(0, tk.END)
        self.files.clear()
        self.count_label.config(text="0 file")

    def _choose_output_dir(self):
        chosen = filedialog.askdirectory(title="Chọn thư mục lưu file sau khi chuyển đổi")
        if chosen:
            self.output_dir_var.set(chosen)

    def _open_output_dir(self):
        out_dir = self.output_dir_var.get().strip()
        if out_dir and os.path.isdir(out_dir):
            os.startfile(out_dir)
        else:
            messagebox.showinfo("Thông báo", "Thư mục kết quả chưa tồn tại. Hãy chạy chuyển đổi trước.")

    def _log(self, msg: str):
        self.log_text.configure(state="normal")
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)
        self.log_text.configure(state="disabled")

    def _start_convert(self):
        if self.is_running:
            return
        if not self.files:
            messagebox.showwarning("Chưa có file", "Vui lòng kéo thả hoặc chọn ít nhất 1 file để chuyển đổi.")
            return

        out_dir = self.output_dir_var.get().strip()
        if not out_dir:
            messagebox.showwarning("Thiếu thư mục", "Vui lòng chọn thư mục đầu ra.")
            return

        enc_label = self.encoding_var.get()
        src_enc = dict(ENCODING_OPTIONS).get(enc_label, "auto")

        font_label = self.font_var.get()
        target_font = dict(FONT_OPTIONS).get(font_label, "Arial") or None

        self.is_running = True
        self.run_btn.config(state="disabled", text="ĐANG CHUYỂN ĐỔI...")
        self.progress["maximum"] = len(self.files)
        self.progress["value"] = 0
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", tk.END)
        self.log_text.configure(state="disabled")

        files_snapshot = list(self.files)

        def worker():
            def on_progress(idx, total, res):
                self.root.after(0, lambda: self._on_file_done(idx, total, res))

            results = fc.convert_files(
                files_snapshot,
                out_dir,
                source_encoding=src_enc,
                target_font=target_font,
                progress_cb=on_progress,
            )
            self.root.after(0, lambda: self._on_all_done(results, out_dir))

        threading.Thread(target=worker, daemon=True).start()

    def _on_file_done(self, idx: int, total: int, res: dict):
        self.progress["value"] = idx
        name = os.path.basename(res["input_path"])
        if res["status"] == "ok":
            self._log(f"[OK] ({res['encoding'].upper()}) {name} -> {res['output_path']}")
        else:
            self._log(f"[LỖI] {name}: {res['error']}")
        self.status_var.set(f"Đang xử lý {idx}/{total} file...")

    def _on_all_done(self, results: list, out_dir: str):
        self.is_running = False
        self.run_btn.config(state="normal", text="CHUYỂN ĐỔI SANG UNICODE")
        ok_count = sum(1 for r in results if r["status"] == "ok")
        err_count = len(results) - ok_count
        self.status_var.set(f"Hoàn tất: {ok_count} thành công, {err_count} lỗi. Lưu tại: {out_dir}")
        if ok_count > 0:
            if messagebox.askyesno(
                "Hoàn tất",
                f"Đã chuyển đổi xong {ok_count}/{len(results)} file!\nThư mục kết quả: {out_dir}\n\nBạn có muốn mở thư mục kết quả ngay không?",
            ):
                os.startfile(out_dir)


def main():
    root = TkinterDnD.Tk() if HAS_DND else tk.Tk()
    FontConverterApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
