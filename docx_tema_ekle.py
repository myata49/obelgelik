# docx_tema_ekle.py
# pip install python-docx
from docx import Document

SRC = "arama_sonuclari_toplu_alan.docx"          # girdi
DST = "arama_sonuclari_toplu_alan_DOLDURULDU.docx"  # çıktı

def compute(title: str):
    t = (title or "").strip()
    if "Karanlıkdan Güneşe" in t:
        return ("Umuttan aydınlığa; siyasal/ahlaki arınma",
                "İntikam yerine affı ve adaleti yücelterek karanlıktan aydınlığa çıkışı toplumsal–siyasal bir olgunlaşma olarak işler; birlik ve insaniyet çağrısı yapar.",
                "umut, adalet, af, siyaset, toplumsal barış")
    if "Mersin Akşamları" in t:
        return ("Doğa ve şehir manzarasında duygusal lirizm",
                "Mersin’in yaz akşamlarını renk, koku ve seslerle betimleyen lirik dizeler; anımsama ve özlem baskındır.",
                "Mersin, akşam, lirizm, doğa, özlem")
    if "Gazel" in t:
        return ("Klasik aşk ve rindâne söyleyiş",
                "Geleneksel gazel formunda aşkın mest edici ve yakıcı yönleri mazmunlarla işlenir; musikî ve ritim öne çıkar.",
                "gazel, aşk, rindlik, mazmun, klasik şiir")
    if "Piyer Loti" in t or "Piyer" in t:
        return ("Pierre Loti’ye hayranlık ve İstanbul nostaljisi",
                "Pierre Loti’nin Doğu/İstanbul imgesine duyulan hayranlık ve hatıraları çağrıştıran dizeler; şükran ve nostalji tonları belirgindir.",
                "Pierre Loti, İstanbul, nostalji, hayranlık, hatıra")
    if "Ayşe Türküsünden" in t:
        return ("Halk ezgisi tadında aşk ve yurt duygusu",
                "Halk türküsü havasında kısa bir parça; sevda söyleyişi ile millî duyarlık iç içe verilir.",
                "türkü, aşk, millî duygu, folklor, ezgi")
    return ("", "", "")

def col_idx(headers, name):
    name = name.strip().lower()
    for i, h in enumerate(headers):
        if (h or "").strip().lower() == name:
            return i
    raise ValueError(f"'{name}' başlığı bulunamadı.")

doc = Document(SRC)
tbl = doc.tables[0]
headers = [c.text for c in tbl.rows[0].cells]
ix_baslik = col_idx(headers, "Başlık")
ix_tema   = col_idx(headers, "Tema")
ix_ozet   = col_idx(headers, "Özet")
ix_ana    = col_idx(headers, "Anahtar Kelimeler")

filled = 0
for r in tbl.rows[1:]:
    title = (r.cells[ix_baslik].text or "").strip()
    tema_cell = r.cells[ix_tema]
    ozet_cell = r.cells[ix_ozet]
    ana_cell  = r.cells[ix_ana]
    if not (tema_cell.text.strip() or ozet_cell.text.strip() or ana_cell.text.strip()):
        tema, ozet, ana = compute(title)
        if tema or ozet or ana:
            tema_cell.text = tema
            ozet_cell.text = ozet
            ana_cell.text  = ana
            filled += 1

doc.save(DST)
print("Doldurulan satır:", filled)
print("Çıktı:", DST)
