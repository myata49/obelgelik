# Copyright Ekim2025, Mustafa Y. Ata
# -*- coding: utf-8 -*-
# yz_GUI.py — Tkinter ile yzlst.txt düzenleyici
# Özellikler:
# - TXT dosyasını (virgülle ayrılmış) aç / görüntüle / ara
# - Kayıt ekle / düzenle / sil
# - Kaydet (aynı TXT formatında), Farklı Kaydet, CSV'ye aktar
# - Sıralama için sütun başlıklarına tıkla

import os
import csv
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

APP_TITLE = "obelgelik Veri Tabanı Düzenleyicisi - Yazı Listesi "
COLS = ["No", "Tür",  "Yazar", "Başlık", "Yayın Adı", "Cilt(Sayı):Sayfa", "Yayınlandığı Yıl", "Bağlantı"]

def parse_line(line):
    # "1, Şiir, Ahmed Hilmi, Karanlıkdan Güneşe, İtilaf, 1(48):1, 1919,  https://www.osmanlicagazeteler.org/incele.php?id=2179" -> 8 alan
    parts = [p.strip() for p in line.strip().split(",")]
    # Bozuk/missing alanları 8'ye tamamla
    if len(parts) < 8:
        parts += [""] * (8 - len(parts))
    elif len(parts) > 8:
        # Fazlaysa: son alanlara birleştir (nadir durumlar için koruma)
        parts = parts[:7] + [", ".join(parts[7:])]
    return parts

def join_line(parts):
    # TXT dosya biçimini koru: ", " ile
    norm = [p.strip() for p in parts]
    return ", ".join(norm)

class DnmEditor(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1000x600")
        self.minsize(900, 520)

        self.file_path = None
        self.rows = []   # her kayıt: [ID, Col2, Title, Col4, Col5, Years]
        self.filtered_rows = []  # arama için

        self.create_widgets()
        self.create_menu()
        self.bind_events()

    # ---------- UI ----------
    def create_widgets(self):
        # Üst araç çubuğu
        toolbar = ttk.Frame(self, padding=(6, 6))
        toolbar.pack(side=tk.TOP, fill=tk.X)

        self.btn_open = ttk.Button(toolbar, text="Aç", command=self.open_file)
        self.btn_save = ttk.Button(toolbar, text="Kaydet", command=self.save_file)
        self.btn_save_as = ttk.Button(toolbar, text="Farklı Kaydet", command=self.save_file_as)
        self.btn_export_csv = ttk.Button(toolbar, text="CSV'ye Aktar", command=self.export_csv)

        for b in (self.btn_open, self.btn_save, self.btn_save_as, self.btn_export_csv):
            b.pack(side=tk.LEFT, padx=(0, 6))

        ttk.Separator(toolbar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=6)

        ttk.Label(toolbar, text="Ara:").pack(side=tk.LEFT)
        self.var_search = tk.StringVar()
        self.ent_search = ttk.Entry(toolbar, textvariable=self.var_search, width=32)
        self.ent_search.pack(side=tk.LEFT, padx=(4, 6))
        self.btn_clear = ttk.Button(toolbar, text="Temizle", command=self.clear_search)
        self.btn_clear.pack(side=tk.LEFT)

        # Ağaç (tablo)
        self.tree = ttk.Treeview(self, columns=COLS, show="headings", height=16)
        for col in COLS:
            self.tree.heading(col, text=col, command=lambda c=col: self.sort_by(c, False))
            self.tree.column(col, width=140 if col != "Title" else 280, anchor=tk.W, stretch=True)
        self.tree.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=6, pady=(6, 0))

        # Alt düzenleme formu
        frm = ttk.LabelFrame(self, text="Kayıt Düzenle / Ekle", padding=6)
        frm.pack(side=tk.BOTTOM, fill=tk.X, padx=6, pady=6)

        self.vars = {c: tk.StringVar() for c in COLS}
        grid_cols = [("No", 5), ("Tür", 5), ("Yazar", 15), ("Başlık", 40), ("Yayın Adı", 15), ("Cilt(Sayı):Sayfa", 15), ("Yayınlandığı Yıl", 5), ("Bağlantı", 20)]
        for i, (label, width) in enumerate(grid_cols):
            ttk.Label(frm, text=label + ":").grid(row=0, column=i, sticky="w", padx=(0, 2))
            ttk.Entry(frm, textvariable=self.vars[label], width=width).grid(row=1, column=i, sticky="we", padx=(0, 8))

        # Butonlar
        btns = ttk.Frame(frm)
        btns.grid(row=2, column=0, columnspan=len(grid_cols), sticky="we", pady=(8, 0))
        self.btn_add = ttk.Button(btns, text="Ekle (Yeni)", command=self.add_record)
        self.btn_update = ttk.Button(btns, text="Seçileni Güncelle", command=self.update_record)
        self.btn_delete = ttk.Button(btns, text="Seçileni Sil", command=self.delete_record)
        self.btn_renumber = ttk.Button(btns, text="ID'leri Yeniden Numarala", command=self.renumber_ids)
        for b in (self.btn_add, self.btn_update, self.btn_delete, self.btn_renumber):
            b.pack(side=tk.LEFT, padx=6)

        # Durum çubuğu
        self.status = tk.StringVar(value="Hazır")
        ttk.Label(self, textvariable=self.status, relief=tk.SUNKEN, anchor="w").pack(side=tk.BOTTOM, fill=tk.X)

    def create_menu(self):
        menubar = tk.Menu(self)
        m_file = tk.Menu(menubar, tearoff=0)
        m_file.add_command(label="Aç...", command=self.open_file, accelerator="Ctrl+O")
        m_file.add_command(label="Kaydet", command=self.save_file, accelerator="Ctrl+S")
        m_file.add_command(label="Farklı Kaydet...", command=self.save_file_as)
        m_file.add_separator()
        m_file.add_command(label="CSV'ye Aktar...", command=self.export_csv)
        m_file.add_separator()
        m_file.add_command(label="Çıkış", command=self.destroy, accelerator="Ctrl+Q")
        menubar.add_cascade(label="Dosya", menu=m_file)
        self.config(menu=menubar)

    def bind_events(self):
        self.tree.bind("<<TreeviewSelect>>", self.on_select_row)
        self.var_search.trace_add("write", lambda *args: self.apply_search())
        self.bind("<Control-o>", lambda e: self.open_file())
        self.bind("<Control-s>", lambda e: self.save_file())
        self.bind("<Control-q>", lambda e: self.destroy())

    # ---------- Dosya İşleri ----------
    def open_file(self):
        path = filedialog.askopenfilename(
            title="dnm.txt seçiniz",
            filetypes=[("Text Files", "*.txt"), ("All Files", "*.*")]
        )
        if not path:
            return
        try:
            # Not: Dosyada bozuk Türkçe karakterler olabilir; yine de UTF-8 deniyoruz.
            with open(path, "r", encoding="utf-8") as f:
                raw_lines = f.readlines()
        except UnicodeDecodeError:
            # Alternatif kodlama dene
            with open(path, "r", encoding="cp1254", errors="replace") as f:
                raw_lines = f.readlines()

        rows = []
        for line in raw_lines:
            if line.strip():
                rows.append(parse_line(line))

        self.file_path = path
        self.rows = rows
        self.filtered_rows = rows[:]
        self.refresh_tree()
        self.status.set(f"Açıldı: {os.path.basename(path)} | {len(self.rows)} kayıt")

    def save_file(self):
        if not self.file_path:
            return self.save_file_as()
        try:
            with open(self.file_path, "w", encoding="utf-8") as f:
                for r in self.rows:
                    f.write(join_line(r) + "\n")
            self.status.set(f"Kaydedildi: {os.path.basename(self.file_path)}")
        except Exception as e:
            messagebox.showerror("Hata", f"Kaydedilemedi:\n{e}")

    def save_file_as(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("Text Files", "*.txt"), ("All Files", "*.*")]
        )
        if not path:
            return
        self.file_path = path
        self.save_file()

    def export_csv(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV Files", "*.csv")]
        )
        if not path:
            return
        try:
            with open(path, "w", encoding="utf-8", newline="") as f:
                w = csv.writer(f)
                w.writerow(COLS)
                for r in self.rows:
                    w.writerow(r)
            self.status.set(f"CSV oluşturuldu: {os.path.basename(path)}")
        except Exception as e:
            messagebox.showerror("Hata", f"CSV yazılamadı:\n{e}")

    # ---------- Görünüm ----------
    def refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        for i, r in enumerate(self.filtered_rows):
            self.tree.insert("", tk.END, iid=str(i), values=r)

    def on_select_row(self, event=None):
        sel = self.tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        row = self.filtered_rows[idx]
        for c, v in zip(COLS, row):
            self.vars[c].set(v)

    # ---------- Kayıt İşlemleri ----------
    def add_record(self):
        new = [self.vars[c].get().strip() for c in COLS]
        # ID boşsa, en sona eklenecek yeni ID ver
        if not new[0]:
            new_id = str(self.next_id())
            new[0] = new_id
        self.rows.append(new)
        self.apply_search()  # filtreli listeyi güncelle
        self.status.set("Yeni kayıt eklendi.")

    def update_record(self):
        sel = self.tree.selection()
        if not sel:
            return messagebox.showinfo("Bilgi", "Güncellenecek bir satır seçiniz.")
        idx = int(sel[0])
        new = [self.vars[c].get().strip() for c in COLS]

        # filtered'da görünen satırın gerçek satır index'ini bul
        old_row = self.filtered_rows[idx]
        real_idx = self.rows.index(old_row)
        self.rows[real_idx] = new
        self.apply_search()
        self.status.set("Kayıt güncellendi.")

    def delete_record(self):
        sel = self.tree.selection()
        if not sel:
            return messagebox.showinfo("Bilgi", "Silinecek bir satır seçiniz.")
        if not messagebox.askyesno("Onay", "Seçili kaydı silmek istiyor musunuz?"):
            return
        idx = int(sel[0])
        real_row = self.filtered_rows[idx]
        self.rows.remove(real_row)
        self.apply_search()
        self.status.set("Kayıt silindi.")

    def renumber_ids(self):
        # ID alanını 1..N olacak şekilde yeniden numarala
        self.rows.sort(key=lambda r: (self.safe_int(r[0]), r[2].lower() if r[2] else ""))
        for i, r in enumerate(self.rows, start=1):
            r[0] = str(i)
        self.apply_search()
        self.status.set("ID'ler yeniden numaralandırıldı.")

    # ---------- Arama / Sıralama ----------
    def apply_search(self):
        q = (self.var_search.get() or "").strip().lower()
        if not q:
            self.filtered_rows = self.rows[:]
        else:
            def match(row):
                return any((q in (cell or "").lower()) for cell in row)
            self.filtered_rows = [r for r in self.rows if match(r)]
        self.refresh_tree()

    def clear_search(self):
        self.var_search.set("")

    def sort_by(self, col, descending):
        # Sütun adına göre sıralama (filtered_rows)
        idx = COLS.index(col)
        def keyf(r):
            if col == "ID":
                return self.safe_int(r[idx])
            return (r[idx] or "").lower()
        self.filtered_rows.sort(key=keyf, reverse=descending)
        self.refresh_tree()
        # Başlığa yeniden tıklamada yön değişimi
        self.tree.heading(col, command=lambda: self.sort_by(col, not descending))

    # ---------- Yardımcılar ----------
    @staticmethod
    def safe_int(x):
        try:
            return int(str(x).strip())
        except Exception:
            return 10**9

    def next_id(self):
        mx = 0
        for r in self.rows:
            try:
                mx = max(mx, int(str(r[0]).strip()))
            except Exception:
                continue
        return mx + 1

if __name__ == "__main__":
    app = DnmEditor()
    # İstersen otomatik bir başlangıç yolu verebilirsin:
    # app.file_path = "dnm.txt"; app.open_file()  # gibi değil, open_file dialog açar.
    app.mainloop()
