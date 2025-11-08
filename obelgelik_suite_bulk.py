# Retry writing the updated suite with "Toplu Alan Ekle" feature.

# -*- coding: utf-8 -*-

# obelgelik_suite_bulk.py — Osmanlıca BELGELİK (Toplu Alan Ekle özellikli)

import os, csv, tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    from docx import Document
except Exception:
    Document = None

try:
    import matplotlib
    matplotlib.use("TkAgg")
    import matplotlib.pyplot as plt
except Exception:
    plt = None

APP_TITLE = "obelgelik suite — Yazı Listesi (Toplu Alan Ekle)"
COLS = ["No", "Tür", "Yazar", "Başlık", "Yayın Adı", "Cilt(Sayı):Sayfa", "Yıl", "Bağlantı"]
IDX = {c:i for i,c in enumerate(COLS)}

def parse_line(line):
    parts = [p.strip() for p in line.strip().split(",")]
    if len(parts) < 8: parts += [""] * (8 - len(parts))
    elif len(parts) > 8: parts = parts[:7] + [", ".join(parts[7:])]
    return parts

def rows_to_lines(rows):
    return [", ".join(r) for r in rows]

def compute_extra_fields(rec):
    baslik = (rec[IDX["Başlık"]] or "").strip()
    if "Karanlıkdan Güneşe" in baslik:
        return ("Umuttan aydınlığa; siyasal/ahlaki arınma",
                "İntikam yerine affı ve adaleti yücelterek karanlıktan aydınlığa çıkışı toplumsal–siyasal bir olgunlaşma olarak işler; birlik ve insaniyet çağrısı yapar.",
                "umut, adalet, af, siyaset, toplumsal barış")
    if "Mersin Akşamları" in baslik:
        return ("Doğa ve şehir manzarasında duygusal lirizm",
                "Mersin’in yaz akşamlarını renk, koku ve seslerle betimleyen lirik dizeler; anımsama ve özlem baskındır.",
                "Mersin, akşam, lirizm, doğa, özlem")
    if "Gazel" in baslik:
        return ("Klasik aşk ve rindâne söyleyiş",
                "Geleneksel gazel formunda aşkın mest edici ve yakıcı yönleri mazmunlarla işlenir; musikî ve ritim öne çıkar.",
                "gazel, aşk, rindlik, mazmun, klasik şiir")
    if "Piyer Loti" in baslik or "Piyer" in baslik:
        return ("Pierre Loti’ye hayranlık ve İstanbul nostaljisi",
                "Pierre Loti’nin Doğu/İstanbul imgesine duyulan hayranlık ve hatıraları çağrıştıran dizeler; şükran ve nostalji tonları belirgindir.",
                "Pierre Loti, İstanbul, nostalji, hayranlık, hatıra")
    if "Ayşe Türküsünden" in baslik:
        return ("Halk ezgisi tadında aşk ve yurt duygusu",
                "Halk türküsü havasında kısa bir parça; sevda söyleyişi ile millî duyarlık iç içe verilir.",
                "türkü, aşk, millî duygu, folklor, ezgi")
    return ("", "", "")

class Model:
    def __init__(self):
        self.file_path = None
        self.rows = []
        self.filtered = []

    def load_file(self, path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                lines = [l for l in f.readlines() if l.strip()]
        except UnicodeDecodeError:
            with open(path, "r", encoding="cp1254", errors="replace") as f:
                lines = [l for l in f.readlines() if l.strip()]
        self.rows = [parse_line(l) for l in lines]
        self.filtered = list(self.rows)
        self.file_path = path

    def save_file(self, path=None):
        if path is None: path = self.file_path
        if not path: raise ValueError("Dosya yolu yok.")
        with open(path, "w", encoding="utf-8", newline="") as f:
            for line in rows_to_lines(self.rows):
                f.write(line + "\n")
        self.file_path = path

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1200x720")
        self.minsize(1100, 640)

        self.m = Model()

        self._build_menu()
        self._build_notebook()

        default_path = "/mnt/data/yzlst.txt"
        if os.path.exists(default_path):
            self._do_load(default_path)

    def _build_menu(self):
        menubar = tk.Menu(self)
        m_file = tk.Menu(menubar, tearoff=0)
        m_file.add_command(label="Aç... (TXT)", command=self.open_dialog, accelerator="Ctrl+O")
        m_file.add_command(label="Farklı Kaydet... (TXT)", command=self.save_as, accelerator="Ctrl+Shift+S")
        m_file.add_separator()
        m_file.add_command(label="Çıkış", command=self.destroy, accelerator="Ctrl+Q")
        menubar.add_cascade(label="Dosya", menu=m_file)

        m_export = tk.Menu(menubar, tearoff=0)
        m_export.add_command(label="Seçili → DOCX", command=lambda: self.search_tab.export_selected_docx())
        m_export.add_command(label="Filtreli Tümü → DOCX", command=lambda: self.search_tab.export_all_docx())
        m_export.add_command(label="Filtreli Tümü → CSV", command=lambda: self.search_tab.export_csv())
        m_export.add_separator()
        m_export.add_command(label="Toplu Alan Ekle → DOCX", command=lambda: self.search_tab.export_with_extras_docx())
        menubar.add_cascade(label="Dışa Aktar", menu=m_export)

        self.config(menu=menubar)

        bottom = ttk.Frame(self); bottom.pack(side=tk.BOTTOM, fill=tk.X)
        self.status = tk.StringVar(value="Hazır.")
        ttk.Label(bottom, textvariable=self.status, anchor="w").pack(side=tk.LEFT, padx=8, pady=4)

        self.bind("<Control-o>", lambda e: self.open_dialog())
        self.bind("<Control-q>", lambda e: self.destroy())
        self.bind("<Control-Shift-S>", lambda e: self.save_as())

    def set_status(self, text):
        self.status.set(text)

    def _build_notebook(self):
        nb = ttk.Notebook(self)
        nb.pack(fill=tk.BOTH, expand=True)
        self.search_tab = SearchTab(nb, self)
        self.edit_tab   = EditTab(nb, self)
        self.stats_tab  = StatsTab(nb, self)
        nb.add(self.search_tab, text="Arama")
        nb.add(self.edit_tab, text="Düzenleme")
        nb.add(self.stats_tab, text="İstatistik")

    def open_dialog(self):
        path = filedialog.askopenfilename(title="yzlst.txt seçiniz", filetypes=[("Text Files","*.txt"), ("All Files","*.*")])
        if path: self._do_load(path)

    def _do_load(self, path):
        self.m.load_file(path)
        self.search_tab.on_loaded()
        self.edit_tab.on_loaded()
        self.stats_tab.on_loaded()
        self.set_status(f"Açıldı: {os.path.basename(path)} | {len(self.m.rows)} kayıt")

    def save_as(self):
        if not self.m.rows:
            messagebox.showinfo("Bilgi", "Kaydedilecek veri yok."); return
        path = filedialog.asksaveasfilename(title="Farklı kaydet", defaultextension=".txt", filetypes=[("Text Files","*.txt")])
        if not path: return
        try:
            self.m.save_file(path); self.set_status(f"Kaydedildi: {os.path.basename(path)}")
        except Exception as e:
            messagebox.showerror("Hata", f"Kaydedilemedi:\n{e}")

class SearchTab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent); self.app = app; self._build_ui()

    def _build_ui(self):
        f = ttk.LabelFrame(self, text="Filtreler", padding=8)
        f.pack(side=tk.TOP, fill=tk.X, padx=8, pady=(8, 4))
        self.var_tur=tk.StringVar(); self.var_yazar=tk.StringVar(); self.var_baslik=tk.StringVar(); self.var_yayin=tk.StringVar(); self.var_yil=tk.StringVar()
        ttk.Label(f, text="Tür:").grid(row=0,column=0,sticky="w"); self.cb_tur=ttk.Combobox(f,textvariable=self.var_tur,width=18); self.cb_tur.grid(row=0,column=1,sticky="we",padx=(4,12))
        ttk.Label(f, text="Yazar:").grid(row=0,column=2,sticky="w"); self.cb_yazar=ttk.Combobox(f,textvariable=self.var_yazar,width=22); self.cb_yazar.grid(row=0,column=3,sticky="we",padx=(4,12))
        ttk.Label(f, text="Başlık:").grid(row=0,column=4,sticky="w"); self.ent_baslik=ttk.Entry(f,textvariable=self.var_baslik,width=36); self.ent_baslik.grid(row=0,column=5,sticky="we",padx=(4,12))
        ttk.Label(f, text="Yayın Adı:").grid(row=1,column=0,sticky="w",pady=(6,0)); self.cb_yayin=ttk.Combobox(f,textvariable=self.var_yayin,width=22); self.cb_yayin.grid(row=1,column=1,sticky="we",padx=(4,12),pady=(6,0))
        ttk.Label(f, text="Yıl:").grid(row=1,column=2,sticky="w",pady=(6,0)); self.ent_yil=ttk.Entry(f,textvariable=self.var_yil,width=12); self.ent_yil.grid(row=1,column=3,sticky="we",padx=(4,12),pady=(6,0))

        btns=ttk.Frame(f); btns.grid(row=0,column=6,rowspan=2,sticky="e")
        ttk.Button(btns,text="Filtrele",command=self.apply_filters).pack(side=tk.LEFT,padx=6)
        ttk.Button(btns,text="Temizle",command=self.clear_filters).pack(side=tk.LEFT)

        for i in range(7): f.grid_columnconfigure(i,weight=1)

        self.tree=ttk.Treeview(self, columns=COLS, show="headings", selectmode="extended", height=18)
        self.tree.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=8, pady=(4,0))
        widths={"No":60,"Tür":110,"Yazar":170,"Başlık":420,"Yayın Adı":180,"Cilt(Sayı):Sayfa":160,"Yıl":70,"Bağlantı":260}
        for c in COLS:
            self.tree.heading(c,text=c,command=lambda cc=c:self.sort_by(cc,False))
            self.tree.column(c,width=widths.get(c,120),anchor=tk.W,stretch=True)

        bottom=ttk.Frame(self); bottom.pack(side=tk.BOTTOM, fill=tk.X, padx=8, pady=8)
        ttk.Button(bottom,text="Seçili → DOCX",command=self.export_selected_docx).pack(side=tk.LEFT,padx=6)
        ttk.Button(bottom,text="Filtreli Tümü → DOCX",command=self.export_all_docx).pack(side=tk.LEFT,padx=6)
        ttk.Button(bottom,text="Filtreli Tümü → CSV",command=self.export_csv).pack(side=tk.LEFT,padx=6)
        ttk.Button(bottom,text="Toplu Alan Ekle → DOCX",command=self.export_with_extras_docx).pack(side=tk.RIGHT)

        for var in (self.var_tur,self.var_yazar,self.var_baslik,self.var_yayin,self.var_yil):
            var.trace_add("write", lambda *a:self.apply_filters(live=True))

    def on_loaded(self):
        self.populate_filters(); self.refresh_tree()
        self.app.set_status(f"{len(self.app.m.filtered)} sonuç (toplam {len(self.app.m.rows)})")

    def populate_filters(self):
        rows=self.app.m.rows
        self.cb_tur["values"]=[""]+sorted({r[IDX["Tür"]] for r in rows if r[IDX["Tür"]]})
        self.cb_yazar["values"]=[""]+sorted({r[IDX["Yazar"]] for r in rows if r[IDX["Yazar"]]})
        self.cb_yayin["values"]=[""]+sorted({r[IDX["Yayın Adı"]] for r in rows if r[IDX["Yayın Adı"]]})

    def _contains(self, cell, token): return token in (cell or "").lower()

    def apply_filters(self, live=False):
        t=(self.var_tur.get() or "").lower().strip()
        y=(self.var_yazar.get() or "").lower().strip()
        b=(self.var_baslik.get() or "").lower().strip()
        ya=(self.var_yayin.get() or "").lower().strip()
        yil=(self.var_yil.get() or "").lower().strip()
        def ok(r):
            return ((self._contains(r[IDX["Tür"]],t) if t else True) and
                    (self._contains(r[IDX["Yazar"]],y) if y else True) and
                    (self._contains(r[IDX["Başlık"]],b) if b else True) and
                    (self._contains(r[IDX["Yayın Adı"]],ya) if ya else True) and
                    (self._contains(r[IDX["Yıl"]],yil) if yil else True))
        self.app.m.filtered=[r for r in self.app.m.rows if ok(r)]
        self.refresh_tree(); self.app.set_status(f"{len(self.app.m.filtered)} sonuç (toplam {len(self.app.m.rows)})")

    def clear_filters(self):
        self.var_tur.set(""); self.var_yazar.set(""); self.var_baslik.set(""); self.var_yayin.set(""); self.var_yil.set("")
        self.apply_filters()

    def refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        for i,r in enumerate(self.app.m.filtered): self.tree.insert("", tk.END, iid=str(i), values=r)

    def sort_by(self, col, desc):
        idx=IDX[col]
        def keyf(r):
            v=r[idx] or ""
            if col in ("No","Yıl"):
                try: return int(v)
                except: return 10**9
            return v.lower()
        self.app.m.filtered.sort(key=keyf, reverse=desc)
        self.refresh_tree(); self.tree.heading(col, command=lambda:self.sort_by(col, not desc))

    def _ask_docx_path(self, suggested=""):
        return filedialog.asksaveasfilename(title="DOCX olarak kaydet", initialfile=suggested, defaultextension=".docx", filetypes=[("Word Document","*.docx")])

    def export_selected_docx(self):
        if not self.app.m.filtered: messagebox.showinfo("Bilgi","Seçim yok."); return
        sel=self.tree.selection()
        if not sel: messagebox.showinfo("Bilgi","Tabloda satır seçin."); return
        rows=[self.app.m.filtered[int(iid)] for iid in sel]; self._export_docx(rows)

    def export_all_docx(self):
        if not self.app.m.filtered: messagebox.showinfo("Bilgi","Aktarılacak sonuç yok."); return
        self._export_docx(self.app.m.filtered)

    def _export_docx(self, rows):
        if Document is None: messagebox.showerror("Hata","python-docx yüklü değil. 'pip install python-docx'"); return
        suggested="arama_sonuclari.docx"; path=self._ask_docx_path(suggested)
        if not path: return
        doc=Document(); doc.core_properties.title="Yazı Listesi Arama Sonuçları"
        doc.add_heading("Yazı Listesi — Arama Sonuçları", level=1)
        if self.app.m.file_path: doc.add_paragraph(f"Kaynak: {os.path.basename(self.app.m.file_path)}")
        table=doc.add_table(rows=1, cols=len(COLS)); hdr=table.rows[0].cells
        for i,c in enumerate(COLS): hdr[i].text=c
        for r in rows:
            cells=table.add_row().cells
            for i,v in enumerate(r): cells[i].text=str(v or "")
        doc.add_paragraph(f"Toplam kayıt: {len(rows)}"); doc.save(path)
        messagebox.showinfo("Tamam", f"DOCX oluşturuldu:\n{os.path.basename(path)}")

    def export_csv(self):
        if not self.app.m.filtered: messagebox.showinfo("Bilgi","Aktarılacak sonuç yok."); return
        path=filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV Files","*.csv")])
        if not path: return
        with open(path,"w",encoding="utf-8",newline="") as f:
            w=csv.writer(f); w.writerow(COLS); [w.writerow(r) for r in self.app.m.filtered]
        messagebox.showinfo("Tamam", f"CSV oluşturuldu:\n{os.path.basename(path)}")

    # NEW: Export with extra computed columns
    def export_with_extras_docx(self):
        if Document is None: messagebox.showerror("Hata","python-docx yüklü değil. 'pip install python-docx'"); return
        rows=self.app.m.filtered
        if not rows: messagebox.showinfo("Bilgi","Aktarılacak sonuç yok."); return
        suggested="arama_sonuclari_toplu_alan.docx"; path=self._ask_docx_path(suggested)
        if not path: return
        doc=Document()
        doc.core_properties.title="Yazı Listesi — Toplu Alan Ekle"
        doc.add_heading("Yazı Listesi — Tema / Özet / Anahtar Kelimeler", level=1)
        if self.app.m.file_path: doc.add_paragraph(f"Kaynak: {os.path.basename(self.app.m.file_path)}")
        extras=["Tema","Özet","Anahtar Kelimeler"]
        table=doc.add_table(rows=1, cols=len(COLS)+len(extras)); hdr=table.rows[0].cells
        for i,c in enumerate(COLS+extras): hdr[i].text=c
        for rec in rows:
            tema, ozet, anahtar = compute_extra_fields(rec)
            vals = rec + [tema, ozet, anahtar]
            cells=table.add_row().cells
            for i,v in enumerate(vals): cells[i].text=str(v or "")
        doc.add_paragraph(f"Toplam kayıt: {len(rows)}")
        try:
            doc.save(path)
        except Exception as e:
            messagebox.showerror("Hata", f"Kaydedilemedi:\n{e}"); return
        messagebox.showinfo("Tamam", f"Toplu alan eklenmiş DOCX oluşturuldu:\n{os.path.basename(path)}")

class EditTab(ttk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent); self.app=app; self._build_ui()

    def _build_ui(self):
        top=ttk.Frame(self); top.pack(side=tk.TOP, fill=tk.X, padx=8, pady=8)
        ttk.Button(top,text="Yeni Kayıt",command=self.add_row).pack(side=tk.LEFT)
        ttk.Button(top,text="Seçileni Düzenle",command=self.edit_row).pack(side=tk.LEFT,padx=6)
        ttk.Button(top,text="Seçileni Sil",command=self.delete_rows).pack(side=tk.LEFT)
        ttk.Button(top,text="Kaydet (TXT)",command=self.save_rows).pack(side=tk.LEFT,padx=12)

        self.tree=ttk.Treeview(self, columns=COLS, show="headings", selectmode="extended", height=20)
        self.tree.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=8, pady=(0,8))
        widths={"No":70,"Tür":120,"Yazar":200,"Başlık":460,"Yayın Adı":200,"Cilt(Sayı):Sayfa":160,"Yıl":80,"Bağlantı":280}
        for c in COLS:
            self.tree.heading(c,text=c)
            self.tree.column(c,width=widths.get(c,120),anchor=tk.W,stretch=True)

    def on_loaded(self): self.refresh_tree()

    def refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        for i,r in enumerate(self.app.m.rows): self.tree.insert("", tk.END, iid=str(i), values=r)

    def add_row(self): self._open_form(title="Yeni Kayıt Ekle")

    def edit_row(self):
        sel=self.tree.selection()
        if not sel: messagebox.showinfo("Bilgi","Düzenlemek için bir satır seçin."); return
        idx=int(sel[0]); row=list(self.app.m.rows[idx])
        self._open_form(title="Kayıt Düzenle", index=idx, init=row)

    def delete_rows(self):
        sel=self.tree.selection()
        if not sel: messagebox.showinfo("Bilgi","Silmek için satır seçin."); return
        if not messagebox.askyesno("Onay", f"{len(sel)} kayıt silinsin mi?"): return
        for iid in sorted(sel, key=lambda x:int(x), reverse=True): del self.app.m.rows[int(iid)]
        self.refresh_tree(); self.app.set_status(f"Silindi. Toplam {len(self.app.m.rows)} kayıt kaldı.")

    def save_rows(self):
        path=filedialog.asksaveasfilename(title="TXT olarak kaydet", defaultextension=".txt", filetypes=[("Text Files","*.txt")])
        if not path: return
        try:
            self.app.m.save_file(path); self.app.set_status(f"Kaydedildi: {os.path.basename(path)}")
        except Exception as e:
            messagebox.showerror("Hata", f"Kaydedilemedi:\n{e}")

    def _open_form(self, title="Kayıt", index=None, init=None):
        win=tk.Toplevel(self); win.title(title); win.transient(self); win.grab_set()
        entries=[]
        for i,col in enumerate(COLS):
            ttk.Label(win,text=col+":").grid(row=i,column=0,sticky="e",padx=6,pady=4)
            var=tk.StringVar(value=(init[i] if init else ""))
            ent=ttk.Entry(win,textvariable=var,width=70); ent.grid(row=i,column=1,sticky="we",padx=6,pady=4)
            entries.append(var)
        btns=ttk.Frame(win); btns.grid(row=len(COLS), column=0, columnspan=2, pady=8)
        def save_and_close():
            data=[v.get().strip() for v in entries]
            if index is None: self.app.m.rows.append(data)
            else: self.app.m.rows[index]=data
            self.refresh_tree(); win.destroy()
        ttk.Button(btns,text="Kaydet",command=save_and_close).pack(side=tk.LEFT,padx=6)
        ttk.Button(btns,text="İptal",command=win.destroy).pack(side=tk.LEFT)

class StatsTab(ttk.Frame):
    def __init__(self,parent,app):
        super().__init__(parent); self.app=app; self._build_ui()

    def _build_ui(self):
        top=ttk.Frame(self); top.pack(side=tk.TOP, fill=tk.X, padx=8, pady=8)
        ttk.Button(top,text="Yenile",command=self.refresh_stats).pack(side=tk.LEFT)
        if plt:
            ttk.Button(top,text="Tür Grafiği",command=lambda:self.plot_bar("Tür")).pack(side=tk.LEFT,padx=6)
            ttk.Button(top,text="Yıl Grafiği",command=lambda:self.plot_bar("Yıl")).pack(side=tk.LEFT)
        body=ttk.Frame(self); body.pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=8, pady=8)
        self.tv1=self._mk_table(body,"Tür","Adet")
        self.tv2=self._mk_table(body,"Yıl","Adet")
        self.tv3=self._mk_table(body,"Yazar (ilk 20)","Adet")

    def _mk_table(self,parent,col1,col2):
        frame=ttk.Labelframe(parent, text=col1, padding=6)
        frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=4)
        tv=ttk.Treeview(frame, columns=[col1,col2], show="headings", height=16)
        tv.pack(fill=tk.BOTH, expand=True)
        tv.heading(col1,text=col1); tv.column(col1,width=160,anchor=tk.W)
        tv.heading(col2,text=col2); tv.column(col2,width=80,anchor=tk.W)
        return tv

    def on_loaded(self): self.refresh_stats()

    def refresh_stats(self):
        rows=self.app.m.rows
        def count_by(idx):
            d={}
            for r in rows:
                key=(r[idx] or "").strip()
                if not key: continue
                d[key]=d.get(key,0)+1
            return sorted(d.items(), key=lambda x:(-x[1], x[0]))
        tur=count_by(IDX["Tür"]); yil=count_by(IDX["Yıl"]); yzr=count_by(IDX["Yazar"])[:20]
        def fill(tv,data):
            tv.delete(*tv.get_children())
            for k,v in data: tv.insert("", tk.END, values=[k,v])
        fill(self.tv1,tur); fill(self.tv2,yil); fill(self.tv3,yzr)

    def plot_bar(self, field):
        if not plt:
            messagebox.showinfo("Bilgi","Matplotlib yok (grafik için: pip install matplotlib)"); return
        idx=IDX[field]; rows=self.app.m.rows; d={}
        for r in rows:
            k=(r[idx] or "").strip()
            if not k: continue
            d[k]=d.get(k,0)+1
        data=sorted(d.items(), key=lambda x:(-x[1], x[0]))[:20]
        labels=[k for k,_ in data]; values=[v for _,v in data]
        import matplotlib.pyplot as plt
        plt.figure(); plt.bar(range(len(values)), values)
        plt.xticks(range(len(values)), labels, rotation=45, ha="right")
        plt.title(f"{field} — İlk 20"); plt.tight_layout(); plt.show()

if __name__=="__main__":
    app=App(); app.mainloop()

 
