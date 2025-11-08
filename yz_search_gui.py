# -*- coding: utf-8 -*-
"""
yz_search_gui_fixed.py — Tkinter arama motoru arayüzü

Özellikler:
- yzlst.txt (virgülle ayrılmış) veri tabanını yükler
- "Tür", "Yazar", "Başlık", "Yayın Adı", "Yıl" alanlarına göre filtreler (kısmi eşleşme, büyük/küçük harf duyarsız)
- Sonuçları tabloda gösterir; çoklu seçim destekli
- Seçilenleri ya da filtreli tüm sonuçları DOCX'e aktarır
- CSV'ye aktar seçeneği
Not: DOC yerine DOCX üretir (Microsoft Word ile tam uyumlu)
"""

import os
import csv
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# DOCX yazımı
try:
    from docx import Document
except Exception:
    Document = None

APP_TITLE = "obelgelik — Yazı Listesi Arama Motoru"
COLS = ["No", "Tür", "Yazar", "Başlık", "Yayın Adı", "Cilt(Sayı):Sayfa", "Yıl", "Bağlantı"]

def parse_line(line: str):
    """Veri satırını 8 kolona normalleştirir (fazla virgülleri son kolona birleştirir)."""
    parts = [p.strip() for p in line.strip().split(",")]
    if len(parts) < 8:
        parts += [""] * (8 - len(parts))
    elif len(parts) > 8:
        parts = parts[:7] + [", ".join(parts[7:])]
    return parts

class SearchApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1100x640")
        self.minsize(980, 560)

        self.file_path = None
        self.rows = []
        self.filtered = []

        self._build_ui()
        self._setup_bindings()

        # Varsayılan otomatik yükleme (sandbox yolu)
        default_path = "/mnt/data/yzlst.txt"
        if os.path.exists(default_path):
            self.load_file(default_path)

    # ---------- UI ----------
    def _build_ui(self):
        # Menüler
        menubar = tk.Menu(self)

        m_file = tk.Menu(menubar, tearoff=0)
        m_file.add_command(label="Aç... (TXT)", command=self.open_dialog, accelerator="Ctrl+O")
        m_file.add_command(label="CSV'ye Aktar...", command=self.export_csv)
        m_file.add_separator()
        m_file.add_command(label="Çıkış", command=self.destroy, accelerator="Ctrl+Q")
        menubar.add_cascade(label="Dosya", menu=m_file)

        m_export = tk.Menu(menubar, tearoff=0)
        m_export.add_command(label="Seçili Kayıtları DOCX'e Aktar...", command=self.export_selected_docx)
        m_export.add_command(label="Filtreli Tüm Kayıtları DOCX'e Aktar...", command=self.export_all_docx)
        menubar.add_cascade(label="Dışa Aktar", menu=m_export)

        self.config(menu=menubar)

        # Filtre paneli
        f = ttk.LabelFrame(self, text="Filtreler", padding=8)
        f.pack(side=tk.TOP, fill=tk.X, padx=8, pady=(8, 4))

        self.var_tur = tk.StringVar()
        self.var_yazar = tk.StringVar()
        self.var_baslik = tk.StringVar()
        self.var_yayin = tk.StringVar()
        self.var_yil = tk.StringVar()

        ttk.Label(f, text="Tür:").grid(row=0, column=0, sticky="w")
        self.cb_tur = ttk.Combobox(f, textvariable=self.var_tur, width=18)
        self.cb_tur.grid(row=0, column=1, sticky="we", padx=(4, 12))

        ttk.Label(f, text="Yazar:").grid(row=0, column=2, sticky="w")
        self.cb_yazar = ttk.Combobox(f, textvariable=self.var_yazar, width=22)
        self.cb_yazar.grid(row=0, column=3, sticky="we", padx=(4, 12))

        ttk.Label(f, text="Başlık:").grid(row=0, column=4, sticky="w")
        self.ent_baslik = ttk.Entry(f, textvariable=self.var_baslik, width=36)
        self.ent_baslik.grid(row=0, column=5, sticky="we", padx=(4, 12))

        ttk.Label(f, text="Yayın Adı:").grid(row=1, column=0, sticky="w", pady=(6, 0))
        self.cb_yayin = ttk.Combobox(f, textvariable=self.var_yayin, width=22)
        self.cb_yayin.grid(row=1, column=1, sticky="we", padx=(4, 12), pady=(6, 0))

        ttk.Label(f, text="Yıl:").grid(row=1, column=2, sticky="w", pady=(6, 0))
        self.ent_yil = ttk.Entry(f, textvariable=self.var_yil, width=12)
        self.ent_yil.grid(row=1, column=3, sticky="we", padx=(4, 12), pady=(6, 0))

        btns = ttk.Frame(f)
        btns.grid(row=0, column=6, rowspan=2, sticky="e")
        ttk.Button(btns, text="Filtrele", command=self.apply_filters).pack(side=tk.LEFT, padx=6)
        ttk.Button(btns, text="Temizle", command=self.clear_filters).pack(side=tk.LEFT)

        for i in range(7):
            f.grid_columnconfigure(i, weight=1)

        # Sonuç tablosu
        self.tree = ttk.Treeview(self, columns=COLS, show="headings", selectmode="extended", height=16)
        self.tree.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=8, pady=(4, 0))

        widths = {
            "No": 60, "Tür": 110, "Yazar": 160, "Başlık": 360, "Yayın Adı": 160, "Cilt(Sayı):Sayfa": 140, "Yıl": 60, "Bağlantı": 240
        }
        for c in COLS:
            self.tree.heading(c, text=c, command=lambda cc=c: self.sort_by(cc, False))
            self.tree.column(c, width=widths.get(c, 120), anchor=tk.W, stretch=True)

        # Alt çubuk
        bottom = ttk.Frame(self)
        bottom.pack(side=tk.BOTTOM, fill=tk.X, padx=8, pady=8)
        self.status = tk.StringVar(value="Hazır.")
        ttk.Label(bottom, textvariable=self.status).pack(side=tk.LEFT)
        act = ttk.Frame(bottom)
        act.pack(side=tk.RIGHT)
        ttk.Button(act, text="Seçili → DOCX", command=self.export_selected_docx).pack(side=tk.LEFT, padx=6)
        ttk.Button(act, text="Filtreli Tümü → DOCX", command=self.export_all_docx).pack(side=tk.LEFT)

    def _setup_bindings(self):
        """Klavye kısayolları ve canlı filtre bağları."""
        self.bind("<Control-o>", lambda e: self.open_dialog())
        self.bind("<Control-q>", lambda e: self.destroy())
        for v in (self.var_tur, self.var_yazar, self.var_baslik, self.var_yayin, self.var_yil):
            v.trace_add("write", lambda *a: self.apply_filters(live=True))

    # ---------- Dosya ----------
    def open_dialog(self):
        p = filedialog.askopenfilename(
            title="yzlst.txt seçiniz",
            filetypes=[("Text Files", "*.txt"), ("All Files", "*.*")]
        )
        if p:
            self.load_file(p)

    def load_file(self, p: str):
        try:
            with open(p, "r", encoding="utf-8") as f:
                lines = [l for l in f.readlines() if l.strip()]
        except UnicodeDecodeError:
            with open(p, "r", encoding="cp1254", errors="replace") as f:
                lines = [l for l in f.readlines() if l.strip()]

        self.rows = [parse_line(l) for l in lines]
        self.filtered = self.rows[:]
        self.file_path = p
        self.refresh_tree()
        self.populate_filters()
        self.status.set(f"Açıldı: {os.path.basename(p)} | {len(self.rows)} kayıt")

    def populate_filters(self):
        self.cb_tur["values"]   = [""] + sorted({r[1] for r in self.rows if r[1]})
        self.cb_yazar["values"] = [""] + sorted({r[2] for r in self.rows if r[2]})
        self.cb_yayin["values"] = [""] + sorted({r[4] for r in self.rows if r[4]})

    # ---------- Filtre / Sıralama ----------
    def apply_filters(self, live: bool = False):
        def has(cell, token): return token in (cell or "").lower()

        t   = (self.var_tur.get() or "").lower().strip()
        y   = (self.var_yazar.get() or "").lower().strip()
        b   = (self.var_baslik.get() or "").lower().strip()
        ya  = (self.var_yayin.get() or "").lower().strip()
        yil = (self.var_yil.get() or "").lower().strip()

        def ok(r):
            return ((has(r[1], t)   if t   else True) and
                    (has(r[2], y)   if y   else True) and
                    (has(r[3], b)   if b   else True) and
                    (has(r[4], ya)  if ya  else True) and
                    (has(r[6], yil) if yil else True))

        self.filtered = [r for r in self.rows if ok(r)]
        self.refresh_tree()
        self.status.set(f"{len(self.filtered)} sonuç (toplam {len(self.rows)})")

    def clear_filters(self):
        self.var_tur.set("")
        self.var_yazar.set("")
        self.var_baslik.set("")
        self.var_yayin.set("")
        self.var_yil.set("")
        self.apply_filters()

    def refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        for i, r in enumerate(self.filtered):
            self.tree.insert("", tk.END, iid=str(i), values=r)

    def sort_by(self, col, desc: bool):
        idx = COLS.index(col)
        def keyf(r):
            v = r[idx] or ""
            if col in ("No", "Yıl"):
                try:
                    return int(v)
                except:
                    return 10**9
            return v.lower()

        self.filtered.sort(key=keyf, reverse=desc)
        self.refresh_tree()
        self.tree.heading(col, command=lambda: self.sort_by(col, not desc))

    # ---------- Export ----------
    def _selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Bilgi", "Lütfen tabloda bir veya daha fazla satır seçin.")
            return None
        return [self.filtered[int(iid)] for iid in sel]

    def export_selected_docx(self):
        rows = self._selected()
        if rows:
            self._export_docx(rows)

    def export_all_docx(self):
        if not self.filtered:
            messagebox.showinfo("Bilgi", "Aktarılacak sonuç yok.")
            return
        self._export_docx(self.filtered)

    def _export_docx(self, rows):
        if Document is None:
            messagebox.showerror("Hata", "python-docx yüklü değil. 'pip install python-docx' kurun.")
            return
        p = filedialog.asksaveasfilename(
            title="DOCX olarak kaydet",
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx")]
        )
        if not p:
            return

        doc = Document()
        doc.core_properties.title = "Yazı Listesi Arama Sonuçları"
        doc.add_heading("Yazı Listesi — Arama Sonuçları", level=1)
        if self.file_path:
            doc.add_paragraph(f"Kaynak: {os.path.basename(self.file_path)}")

        # Filtre özeti
        fs = []
        if self.var_tur.get().strip():    fs.append("Tür: "   + self.var_tur.get().strip())
        if self.var_yazar.get().strip():  fs.append("Yazar: " + self.var_yazar.get().strip())
        if self.var_baslik.get().strip(): fs.append("Başlık: "+ self.var_baslik.get().strip())
        if self.var_yayin.get().strip():  fs.append("Yayın: " + self.var_yayin.get().strip())
        if self.var_yil.get().strip():    fs.append("Yıl: "   + self.var_yil.get().strip())
        if fs:
            doc.add_paragraph("Filtreler: " + " | ".join(fs))

        # Tablo
        table = doc.add_table(rows=1, cols=len(COLS))
        hdr = table.rows[0].cells
        for i, c in enumerate(COLS):
            hdr[i].text = c

        for r in rows:
            cells = table.add_row().cells
            for i, v in enumerate(r):
                cells[i].text = str(v or "")

        doc.add_paragraph(f"Toplam kayıt: {len(rows)}")
        try:
            doc.save(p)
            messagebox.showinfo("Tamam", "DOCX oluşturuldu: " + os.path.basename(p))
        except Exception as e:
            messagebox.showerror("Hata", "Kaydedilemedi:\n" + str(e))

    def export_csv(self):
        if not self.filtered:
            messagebox.showinfo("Bilgi", "Aktarılacak sonuç yok.")
            return
        p = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV Files", "*.csv")])
        if not p:
            return
        try:
            with open(p, "w", encoding="utf-8", newline="") as f:
                w = csv.writer(f)
                w.writerow(COLS)
                for r in self.filtered:
                    w.writerow(r)
            messagebox.showinfo("Tamam", "CSV oluşturuldu: " + os.path.basename(p))
        except Exception as e:
            messagebox.showerror("Hata", "CSV yazılamadı:\n" + str(e))

if __name__ == "__main__":
    SearchApp().mainloop()

