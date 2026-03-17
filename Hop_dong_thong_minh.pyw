"""
TOOL SETUP HỢP ĐỒNG THÔNG MINH - VTD SMARTHOME v3.2
======================================================
Tính năng mới:
• Giữ nguyên file .doc đã fill để chỉnh sửa sau
• Xuất PDF hợp đồng riêng + ghép thành file Full PDF
• Không tự động xóa file tạm

Yêu cầu: pip install pywin32 PyPDF2
         Microsoft Word phải được cài trên máy
"""
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import os
import re
from datetime import datetime
import win32com.client as win32
import pythoncom
from PyPDF2 import PdfMerger

# ── MÀU SẮC ────────────────────────────────────────
BG_MAIN   = "#1A1A2E"
BG_CARD   = "#16213E"
BG_INPUT  = "#0F3460"
BG_AUTO   = "#0a2240"
ACCENT_GOLD  = "#E2B96F"
ACCENT_BLUE  = "#4A90D9"
ACCENT_GREEN = "#2ECC71"
TEXT_WHITE = "#F0F0F0"
TEXT_GRAY  = "#A0A8B8"
TEXT_AUTO  = "#7EC8A4"
BTN_GREEN  = "#27AE60"
BTN_HOVER  = "#2ECC71"

# ── ĐƯỜNG DẪN MẶC ĐỊNH ─────────────────────────────
DEFAULT_SOURCE_DOC = r"D:\TU_VTD_SMART_HOME\HD_Mau.doc"
DEST_FOLDER = r"D:\TU_VTD_SMART_HOME\HD"

# ════════════════════════════════════════════════════
# SỐ → CHỮ TIẾNG VIỆT (giữ nguyên)
# ════════════════════════════════════════════════════
_DON_VI = ["", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín"]
_HANG   = ["", "nghìn", "triệu", "tỷ"]

def _doc_3chu(n, dau_tien=True):
    tram = n // 100
    chuc = (n % 100) // 10
    dv   = n % 10
    result = []
    if tram:
        result.append(_DON_VI[tram] + " trăm")
        if chuc == 0 and dv != 0: result.append("lẻ")
    elif not dau_tien:
        if chuc or dv:
            result.append("không trăm")
            if chuc == 0 and dv != 0: result.append("lẻ")
    if chuc == 1:
        result.append("mười")
        if dv == 5: result.append("lăm")
        elif dv: result.append(_DON_VI[dv])
    elif chuc > 1:
        result.append(_DON_VI[chuc] + " mươi")
        if dv == 1: result.append("mốt")
        elif dv == 5: result.append("lăm")
        elif dv: result.append(_DON_VI[dv])
    else:
        if dv: result.append(_DON_VI[dv])
    return " ".join(result)

def so_thanh_chu(so):
    if so == 0: return "không đồng"
    nhom = []
    tmp = so
    while tmp:
        nhom.append(tmp % 1000)
        tmp //= 1000
    parts = []
    for i in range(len(nhom)-1, -1, -1):
        n = nhom[i]
        if n == 0: continue
        chu = _doc_3chu(n, dau_tien=(i == len(nhom)-1))
        if _HANG[i]: chu += " " + _HANG[i]
        parts.append(chu)
    result = " ".join(parts).strip()
    return (result[0].upper() + result[1:] if result else "") + " đồng"

def parse_so_tien(text):
    if not text: return None
    text = text.strip().upper()
    for s in ["VND", "VNĐ", "ĐỒNG", "VND.", ".", ",", " "]:
        text = text.replace(s, "")
    try: return int(text)
    except: return None

def format_tien(so):
    return f"{so:,}".replace(",", ".")

# ════════════════════════════════════════════════════
# XỬ LÝ WORD & PDF
# ════════════════════════════════════════════════════
def fill_doc_with_word(src_path, dest_doc_path, replacements):
    pythoncom.CoInitialize()
    word = win32.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = False
    try:
        doc = word.Documents.Open(os.path.abspath(src_path))
        for find_txt, replace_txt in replacements:
            if not find_txt or replace_txt is None: continue
            find = doc.Content.Find
            find.ClearFormatting()
            find.Replacement.ClearFormatting()
            find.Execute(FindText=find_txt, MatchCase=False, MatchWholeWord=False,
                         MatchWildcards=False, MatchSoundsLike=False, MatchAllWordForms=False,
                         Forward=True, Wrap=1, Format=False, ReplaceWith=replace_txt, Replace=2)
        doc.SaveAs2(os.path.abspath(dest_doc_path), FileFormat=0)  # wdFormatDocument
        doc.Close(False)
    finally:
        word.Quit()
        pythoncom.CoUninitialize()

def word_to_pdf(word_path, pdf_path):
    pythoncom.CoInitialize()
    word = win32.Dispatch("Word.Application")
    word.Visible = False
    try:
        doc = word.Documents.Open(os.path.abspath(word_path))
        doc.SaveAs2(os.path.abspath(pdf_path), FileFormat=17)  # wdFormatPDF
        doc.Close(False)
    finally:
        word.Quit()
        pythoncom.CoUninitialize()

def merge_pdfs(pdf_paths, output_pdf):
    if not pdf_paths: return False
    merger = PdfMerger()
    try:
        for pdf in pdf_paths:
            if os.path.exists(pdf):
                merger.append(pdf)
        merger.write(output_pdf)
        merger.close()
        return True
    except Exception as e:
        print("Lỗi ghép PDF:", str(e))
        return False

# ════════════════════════════════════════════════════
# GIAO DIỆN
# ════════════════════════════════════════════════════
class ContractApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("⚡ VTD SmartHome – Hợp Đồng Thông Minh v3.2")
        self.configure(bg=BG_MAIN)
        self.minsize(760, 900)
        w, h = 820, 980
        ws = self.winfo_screenwidth()
        hs = self.winfo_screenheight()
        x = (ws - w) // 2
        y = (hs - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.vars = {}
        self.selected_files = {
            "mau_doc": tk.StringVar(value=DEFAULT_SOURCE_DOC),
            "bia_pdf": tk.StringVar(value=""),
            "pdf_sau": []
        }
        self._build_ui()

    def _build_ui(self):
        hdr = tk.Frame(self, bg=BG_CARD, pady=14)
        hdr.pack(fill="x")
        tk.Label(hdr, text="VTD SMARTHOME", font=("Segoe UI", 20, "bold"), fg=ACCENT_GOLD, bg=BG_CARD).pack()
        tk.Label(hdr, text="⚡ CÔNG CỤ TẠO & GHÉP HỢP ĐỒNG THÔNG MINH ⚡", font=("Segoe UI", 11), fg=TEXT_GRAY, bg=BG_CARD).pack()

        outer = tk.Frame(self, bg=BG_MAIN)
        outer.pack(fill="both", expand=True)
        canvas = tk.Canvas(outer, bg=BG_MAIN, highlightthickness=0)
        sb = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        sf = tk.Frame(canvas, bg=BG_MAIN)
        sf.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0,0), window=sf, anchor="nw")
        canvas.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)
        canvas.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(-1 * int(e.delta / 120), "units"))

        self._build_form(sf)

    def _sec(self, parent, title):
        f = tk.Frame(parent, bg=BG_MAIN)
        f.pack(fill="x", padx=20, pady=(18,4))
        tk.Frame(f, bg=ACCENT_BLUE, width=4, height=22).pack(side="left")
        tk.Label(f, text=f" {title}", font=("Segoe UI", 11, "bold"), fg=ACCENT_BLUE, bg=BG_MAIN).pack(side="left")

    def _row(self, parent, label):
        row = tk.Frame(parent, bg=BG_CARD, padx=14, pady=8)
        row.pack(fill="x", padx=20, pady=3)
        row.columnconfigure(1, weight=1)
        tk.Label(row, text=label, font=("Segoe UI", 10), fg=TEXT_WHITE, bg=BG_CARD, width=34, anchor="w").grid(row=0, column=0, sticky="nw", padx=(0,10))
        return row

    def _entry(self, row, var, hint="", readonly=False):
        bg = BG_AUTO if readonly else BG_INPUT
        fg = TEXT_AUTO if readonly else TEXT_WHITE
        e = tk.Entry(row, textvariable=var, font=("Segoe UI", 10),
                     bg=bg, fg=fg, readonlybackground=bg,
                     insertbackground=TEXT_WHITE, relief="flat", bd=4,
                     state="readonly" if readonly else "normal")
        e.grid(row=0, column=1, sticky="ew", ipady=5)
        if hint:
            tk.Label(row, text=hint, font=("Segoe UI", 8, "italic"),
                     fg=TEXT_AUTO if readonly else TEXT_GRAY, bg=BG_CARD).grid(row=1, column=1, sticky="w")
        return e

    def _build_form(self, p):
        v = self.vars
        self._sec(p, "CHỌN FILE MẪU & BỔ SUNG")
        row_mau = self._row(p, "File mẫu hợp đồng (.doc/.docx): *")
        self._entry(row_mau, self.selected_files["mau_doc"], "Nhấn nút bên phải để chọn")
        tk.Button(row_mau, text="Chọn", font=("Segoe UI", 9, "bold"), bg=ACCENT_BLUE, fg="white", relief="flat", padx=12,
                  command=self._select_mau_doc).grid(row=0, column=2, padx=8, sticky="e")

        row_bia = self._row(p, "Trang bìa (PDF - chèn đầu):")
        self._entry(row_bia, self.selected_files["bia_pdf"], "Để trống nếu không cần")
        tk.Button(row_bia, text="Chọn", font=("Segoe UI", 9, "bold"), bg=ACCENT_BLUE, fg="white", relief="flat", padx=12,
                  command=self._select_bia_pdf).grid(row=0, column=2, padx=8, sticky="e")

        row_pdf = self._row(p, "File PDF ghép sau (BKL...):")
        self.pdf_listbox = tk.Listbox(row_pdf, height=5, font=("Consolas", 10), bg=BG_INPUT, fg=TEXT_WHITE, selectbackground=ACCENT_BLUE)
        self.pdf_listbox.grid(row=0, column=1, sticky="ew", rowspan=2)
        btn_frame = tk.Frame(row_pdf, bg=BG_CARD)
        btn_frame.grid(row=0, column=2, rowspan=2, padx=8, sticky="ns")
        tk.Button(btn_frame, text="Thêm", width=8, command=self._add_pdf_sau).pack(pady=4)
        tk.Button(btn_frame, text="Xoá", width=8, command=self._remove_pdf_sau).pack(pady=4)

        self._sec(p, "THÔNG TIN HỢP ĐỒNG")
        v["so"] = tk.StringVar()
        v["du_an"] = tk.StringVar()
        self._entry(self._row(p, "Số hợp đồng: *"), v["so"], "VD: 2062/HĐCC/VTD")
        self._entry(self._row(p, "Dự án:"), v["du_an"])

        self._sec(p, "THÔNG TIN BÊN MUA (BÊN A)")
        for k, lbl, h in [("ben_mua", "Bên Mua (Bên A): *", "Họ tên đầy đủ"),
                          ("dia_chi", "Địa chỉ:", "Có thể bỏ trống"),
                          ("cccd", "CCCD / CMND:", "Có thể bỏ trống")]:
            v[k] = tk.StringVar()
            self._entry(self._row(p, lbl), v[k], h)

        self._sec(p, "GIÁ TRỊ HỢP ĐỒNG")
        v["gia_tri_raw"] = tk.StringVar()
        v["bang_chu_1"] = tk.StringVar()
        self._entry(self._row(p, "Giá trị HĐ (đã gồm VAT):"), v["gia_tri_raw"], "VD: 250000000")
        v["gia_tri_raw"].trace_add("write", self._on_gia_tri_change)
        self._entry(self._row(p, "⚡ Bằng chữ:"), v["bang_chu_1"], readonly=True)

        self._sec(p, "THANH TOÁN ĐỢT 1")
        pct_row = tk.Frame(p, bg=BG_CARD, padx=14, pady=10)
        pct_row.pack(fill="x", padx=20, pady=3)
        pct_row.columnconfigure(1, weight=1)
        tk.Label(pct_row, text="Tỷ lệ Đợt 1:", font=("Segoe UI", 10), fg=TEXT_WHITE, bg=BG_CARD, width=34, anchor="w").grid(row=0, column=0, sticky="w", padx=(0,10))
        inner = tk.Frame(pct_row, bg=BG_CARD)
        inner.grid(row=0, column=1, sticky="w")
        v["pct_dot1"] = tk.StringVar(value="40")
        v["pct_custom"] = tk.StringVar()
        for pct in ["30","40","50","60","70"]:
            tk.Radiobutton(inner, text=f"{pct}%", variable=v["pct_dot1"], value=pct, command=self._on_pct_change).pack(side="left", padx=5)
        tk.Label(inner, text=" Khác:").pack(side="left")
        tk.Entry(inner, textvariable=v["pct_custom"], width=6).pack(side="left", padx=3)
        tk.Label(inner, text="%").pack(side="left")
        v["pct_custom"].trace_add("write", self._on_pct_change)

        v["dot1_tien_fmt"] = tk.StringVar()
        v["bang_chu_2"] = tk.StringVar()
        self._entry(self._row(p, "⚡ Số tiền Đợt 1:"), v["dot1_tien_fmt"], readonly=True)
        self._entry(self._row(p, "⚡ Bằng chữ Đợt 1:"), v["bang_chu_2"], readonly=True)

        self._sec(p, "ĐỊA ĐIỂM GIAO HÀNG")
        for k, lbl, h in [("dia_chi_ct", "Địa chỉ chân CT (Đ.1.3):", ""),
                          ("dia_diem_gh", "3.2 – Địa điểm giao hàng:", "")]:
            v[k] = tk.StringVar()
            self._entry(self._row(p, lbl), v[k], h)

        tk.Button(p, text="✅ TẠO & GHÉP PDF HỢP ĐỒNG",
                  font=("Segoe UI", 13, "bold"), bg=BTN_GREEN, fg="white",
                  relief="flat", padx=30, pady=16, command=self._run).pack(fill="x", padx=20, pady=30)

        self.status_var = tk.StringVar(value="Sẵn sàng... (* = bắt buộc)")
        tk.Label(p, textvariable=self.status_var, font=("Segoe UI", 9, "italic"),
                 fg=TEXT_GRAY, bg=BG_MAIN, wraplength=700).pack(pady=10)

    def _select_mau_doc(self):
        f = filedialog.askopenfilename(filetypes=[("Word files", "*.doc;*.docx")])
        if f: self.selected_files["mau_doc"].set(f)

    def _select_bia_pdf(self):
        f = filedialog.askopenfilename(filetypes=[("PDF files", "*.pdf")])
        if f: self.selected_files["bia_pdf"].set(f)

    def _add_pdf_sau(self):
        files = filedialog.askopenfilenames(filetypes=[("PDF files", "*.pdf")])
        for f in files:
            if f not in self.selected_files["pdf_sau"]:
                self.selected_files["pdf_sau"].append(f)
                self.pdf_listbox.insert("end", os.path.basename(f))

    def _remove_pdf_sau(self):
        sel = self.pdf_listbox.curselection()
        if sel:
            idx = sel[0]
            del self.selected_files["pdf_sau"][idx]
            self.pdf_listbox.delete(idx)

    def _on_gia_tri_change(self, *_):
        so = parse_so_tien(self.vars["gia_tri_raw"].get())
        if so and so > 0:
            self.vars["bang_chu_1"].set(so_thanh_chu(so))
            self._calc_dot1(so)
        else:
            self.vars["bang_chu_1"].set("")
            self.vars["dot1_tien_fmt"].set("")
            self.vars["bang_chu_2"].set("")

    def _on_pct_change(self, *_):
        so = parse_so_tien(self.vars["gia_tri_raw"].get())
        self._calc_dot1(so)

    def _calc_dot1(self, so_hd):
        try:
            pct = float(self.vars["pct_custom"].get() or self.vars["pct_dot1"].get())
        except:
            pct = 0
        if so_hd and pct > 0 and pct <= 100:
            dot1 = int(so_hd * pct / 100)
            self.vars["dot1_tien_fmt"].set(f"{format_tien(dot1)} VNĐ")
            self.vars["bang_chu_2"].set(so_thanh_chu(dot1))
        else:
            self.vars["dot1_tien_fmt"].set("")
            self.vars["bang_chu_2"].set("")

    def _run(self):
        d = {k: v.get().strip() for k, v in self.vars.items()}
        if not d.get("so") or not d.get("ben_mua"):
            messagebox.showwarning("Thiếu thông tin", "Vui lòng điền Số hợp đồng và Bên Mua!")
            return

        mau_doc = self.selected_files["mau_doc"].get()
        if not os.path.exists(mau_doc):
            messagebox.showerror("Lỗi", f"Không tìm thấy file mẫu:\n{mau_doc}")
            return

        os.makedirs(DEST_FOLDER, exist_ok=True)
        safe_so = re.sub(r'[\\/*?"<>|:]', "_", d["so"])
        today = datetime.now().strftime("%d%m%Y")
        base_name = f"HD_{safe_so}_{today}"

        final_doc  = os.path.join(DEST_FOLDER, f"{base_name}.doc")               # Giữ file Word này
        contract_pdf = os.path.join(DEST_FOLDER, f"{base_name}_HopDong.pdf")     # PDF chỉ hợp đồng
        final_pdf  = os.path.join(DEST_FOLDER, f"{base_name}_Full.pdf")          # PDF đã ghép đầy đủ

        # ── replacements (giữ nguyên) ──
        so_hd = parse_so_tien(d.get("gia_tri_raw", ""))
        gia_tri_fmt = f"{format_tien(so_hd)} VNĐ" if so_hd else ""
        today_str = datetime.now().strftime("ngày %d tháng %m năm %Y")

        replacements = [
            ("Số:", f"Số: {d['so']}"),
            ("ngày tháng năm", today_str),
        ]
        if d.get("du_an"): replacements.append(("Dự án:", f"Dự án: {d['du_an']}"))
        replacements.append(("Bên Mua (Bên A):", f"Bên Mua (Bên A): {d['ben_mua']}"))
        if d.get("dia_chi"): replacements.append(("Địa chỉ             :", f"Địa chỉ             : {d['dia_chi']}"))
        if d.get("cccd"): replacements.append(("CCCD             :", f"CCCD             : {d['cccd']}"))
        if gia_tri_fmt:
            replacements.append(("1.2 Giá trị hợp đồng:  (đã bao gồm VAT)", f"1.2 Giá trị hợp đồng: {gia_tri_fmt} (đã bao gồm VAT)"))
        if d.get("bang_chu_1"): replacements.append(("Bằng chữ:", f"Bằng chữ: {d['bang_chu_1']}"))
        if d.get("dot1_tien_fmt"):
            replacements.append(("Số tiền tương ứng là: (Đã bao gồm VAT)", f"Số tiền tương ứng là: {d['dot1_tien_fmt']} (Đã bao gồm VAT)"))
        if d.get("dia_chi_ct"): replacements.append(("công trình ở địa chỉ:", f"công trình ở địa chỉ: {d['dia_chi_ct']}"))
        if d.get("dia_diem_gh"): replacements.append(("3.2. Địa điểm giao hàng:", f"3.2. Địa điểm giao hàng: {d['dia_diem_gh']}"))

        self.status_var.set("1/4 Đang tạo file Word...")
        self.update()
        try:
            fill_doc_with_word(mau_doc, final_doc, replacements)
        except Exception as e:
            messagebox.showerror("Lỗi Word", f"Không thể xử lý Word:\n{str(e)}")
            return

        self.status_var.set("2/4 Xuất PDF hợp đồng...")
        self.update()
        try:
            word_to_pdf(final_doc, contract_pdf)
        except Exception as e:
            messagebox.showerror("Lỗi xuất PDF", str(e))
            return

        pdf_list = []
        bia = self.selected_files["bia_pdf"].get()
        if bia and os.path.exists(bia):
            pdf_list.append(bia)
        pdf_list.append(contract_pdf)
        pdf_list.extend([f for f in self.selected_files["pdf_sau"] if os.path.exists(f)])

        self.status_var.set("3/4 Ghép thành file PDF đầy đủ...")
        self.update()

        if merge_pdfs(pdf_list, final_pdf):
            self.status_var.set(f"Hoàn tất!\nWord: {final_doc}\nPDF đầy đủ: {final_pdf}")
            self._show_success(final_doc, final_pdf)
        else:
            messagebox.showerror("Lỗi ghép PDF", "Không ghép được PDF. Kiểm tra các file nguồn.")

    def _show_success(self, doc_path, pdf_path):
        top = tk.Toplevel(self)
        top.title("Hoàn tất!")
        top.configure(bg=BG_CARD)
        top.geometry("560x380")
        top.transient(self)
        top.grab_set()

        tk.Label(top, text="🎉 XONG!", font=("Segoe UI", 28, "bold"), fg=ACCENT_GOLD, bg=BG_CARD).pack(pady=20)

        tk.Label(top, text="File Word (chỉnh sửa được):", font=("Segoe UI", 10), fg=TEXT_GRAY, bg=BG_CARD).pack()
        tk.Label(top, text=doc_path, font=("Consolas", 10), fg=ACCENT_BLUE, bg=BG_CARD, wraplength=520).pack(padx=20)

        tk.Label(top, text="\nFile PDF đầy đủ (đã ghép):", font=("Segoe UI", 10), fg=TEXT_GRAY, bg=BG_CARD).pack()
        tk.Label(top, text=pdf_path, font=("Consolas", 10), fg=ACCENT_BLUE, bg=BG_CARD, wraplength=520).pack(padx=20)

        btn_frame = tk.Frame(top, bg=BG_CARD)
        btn_frame.pack(pady=20)
        tk.Button(btn_frame, text="Mở thư mục", command=lambda: os.startfile(DEST_FOLDER)).pack(side="left", padx=10)
        tk.Button(btn_frame, text="Đóng", command=top.destroy).pack(side="left", padx=10)

if __name__ == "__main__":
    ContractApp().mainloop()