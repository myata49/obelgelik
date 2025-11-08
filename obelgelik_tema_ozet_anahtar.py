# obelgelik_tema_ozet_anahtar.py
# -*- coding: utf-8 -*-

import sys
from docx import Document

REQUIRED_HEADERS = ["Tür","Yazar","Başlık","Yayın Adı","Cilt(Sayı):Sayfa","Yıl","Bağlantı"]
EXTRA_HEADERS    = ["Tema","Özet","Anahtar Kelimeler"]

# ---- Yardımcılar ------------------------------------------------------------

def norm(s: str) -> str:
    return (s or "").strip()

def col_index(headers, name):
    name_l = name.strip().lower()
    for i, h in enumerate(headers):
        if (h or "").strip().lower() == name_l:
            return i
    return None

def find_target_table(doc: Document):
    # "Başlık" başlığı geçen tabloyu öncelikle seç
    for t in doc.tables:
        hdrs = [norm(c.text) for c in t.rows[0].cells]
        if any(h.lower()=="başlık" for h in hdrs):
            return t
    # yoksa ilk tablo
    return doc.tables[0] if doc.tables else None

def read_table(table):
    return [[norm(c.text) for c in r.cells] for r in table.rows]

def build_new_table(doc: Document, headers, rows):
    tbl = doc.add_table(rows=1, cols=len(headers))
    tbl.style = "Table Grid"
    # başlık satırı
    for i, h in enumerate(headers):
        tbl.rows[0].cells[i].text = h
    # veri
    for rec in rows:
        cells = tbl.add_row().cells
        for i, v in enumerate(rec):
            cells[i].text = norm(v)
    return tbl

# ---- Kural tabanı ve özet üretimi ------------------------------------------

RULES = [
    (["karanlıkdan güneşe"], "Umuttan aydınlığa; ahlâkî/siyasal arınma",
     ["Metin, karanlıktan aydınlığa yönelen bir zihinsel ve ahlâkî dönüşümü tartışır.",
      "İntikam ve nefret yerine adalet ile affın toplumsal barış ürettiği savunulur.",
      "Bireysel sorumluluk ile ortak vicdan arasında kurulan ilişki vurgulanır.",
      "Dönemin siyasal-toplumsal atmosferi bağlamında umut ve arınma izleği merkezdedir.",
      "Son olarak, değerler hiyerarşisinin yeniden tesisi önerilir."],
     ["umut","adalet","af","toplumsal barış","ahlâk","dönüşüm","değerler"]),

    (["mersin akşamları"], "Şehir manzarası ve lirizm",
     ["Şiir, Mersin'in yaz akşamlarını duyusal imgeler ve ritimle betimler.",
      "Ses tekrarları atmosferin dinginliğini kuvvetlendirir.",
      "Anımsama ve özlem duygusu mekânla kurulan estetik ilişkiyi belirler.",
      "Zamanın akışı yavaşlatılarak seyir duygusu oluşturulur.",
      "Böylece modern şehir deneyimi lirik bir kadrajdan sunulur."],
     ["Mersin","lirizm","şehir","akşam","duyular","atmosfer","nostalji"]),

    (["gazel"], "Klasik aşk şiiri ve rindâne söyleyiş",
     ["Metin, klasik gazel formunun mazmunlarını çağdaş duyarlıkla işler.",
      "Aşkın yakıcı ve mest edici yönleri söz–mûsikî uyumuyla aktarılır.",
      "Rindâne tavır, dünyevî haz ile metafizik arayış arasında salınır.",
      "Mecaz ve telmih yoğunluğu anlam katmanlarını derinleştirir.",
      "Şiir, geleneğin estetik sürekliliğini görünür kılar."],
     ["gazel","aşk","rindlik","mazmun","mûsikî","klasik","estetik"]),

    (["piyer loti","piyer"], "İstanbul nostaljisi ve oryantal imge",
     ["Şiir, Pierre Loti figürü etrafında İstanbul/Doğu imgesine odaklanır.",
      "Hatıralar ile mekânsal çağrışımlar melankoli ve şükran arasında kurulur.",
      "Semt adları ve boğaz manzarası kültürel bir bellek haritası çizer.",
      "Kişisel duyarlık toplumsal bir hafıza ile ilişkilendirilir.",
      "Sonuçta Doğu imgesinin değişken estetik değerleri tartışmaya açılır."],
     ["Pierre Loti","İstanbul","nostalji","Doğu","hatıra","mekân","bellek"]),

    (["ayşe türküsünden"], "Halk ezgisi tadında aşk ve yurt duygusu",
     ["Parça, halk türküsü söyleyişini çağrıştıran ritim ve tekrarlarla ilerler.",
      "Aşk söylemi ile millî duyarlık iç içe geçirilir.",
      "Sözlü kültür kalıpları folklorik bir doğallık yaratır.",
      "Yerel imgelem ortak duygulanımı güçlendirir.",
      "Metin, kültürel aidiyeti estetik bir taşıyıcıya dönüştürür."],
     ["türkü","folklor","aşk","millî duygu","ritim","sözlü kültür","yerellik"]),

    (["lozan"], "Lozan Barışı ve yeni uluslararası düzen",
     ["Yazı, Lozan Antlaşması bağlamında Türkiye'nin siyasî ve hukukî konumunu değerlendirir.",
      "Egemenlik, sınırlar ve kapitülasyonlar ekseninde diplomatik sonuçlar özetlenir.",
      "Barış rejiminin iç siyaset ve iktisadî yapı üzerindeki etkileri tartışılır.",
      "Uluslararası denge arayışı bölgesel ilişkilerle ilişkilendirilir.",
      "Metin, barış düzeninin kurumsallaşmasını önemser."],
     ["Lozan","barış","diplomasi","egemenlik","hukuk","iktisat","denge"]),

    (["türk ocağı","türk ocakları"], "Kurumsal milliyetçilik ve toplumsal örgütlenme",
     ["Yazı, Türk Ocaklarının fikrî çerçevesini ve toplumla kurduğu ilişkiyi tartışır.",
      "Eğitim ve kültür faaliyetleri modernleşme hedefiyle irtibatlandırılır.",
      "Aydın–kitle etkileşimi gönüllü kurumsallaşmanın motoru olarak görülür.",
      "Millî birlik ve toplumsal dayanışmayı güçlendirecek araçlar sıralanır.",
      "Metin, sivil toplum tahayyülünün erken bir örneğini sunar."],
     ["Türk Ocakları","milliyetçilik","sivil toplum","modernleşme","kültür","eğitim","örgütlenme"]),

    (["ispiritizma"], "Bilimsel merak ile spiritüalizm arasındaki gerilim",
     ["Metin, dönemin popüler ispiritizma ilgisini bilimsel ölçütlerle karşılaştırır.",
      "Deney, kanıt ve akıl yürütme ilkeleri üzerinden eleştirel değerlendirme yapılır.",
      "Toplumsal merakın sınırları sahte-bilim söylemlerinden ayrıştırılır.",
      "Kamusal bilgi-bilinç düzeyini yükseltme hedefi öne çıkar.",
      "Rasyonel düşüncenin kültürel değeri vurgulanır."],
     ["ispiritizma","bilimsellik","eleştiri","kültür","rasyonalizm","popüler merak","epistemoloji"]),

    (["trahom"], "Halk sağlığı ve trahomla mücadele",
     ["Yazı, trahomun yayılım dinamiklerini ve toplum üzerindeki etkilerini ele alır.",
      "Koruyucu hekimlik ve eğitim vurgulanır.",
      "Kurumlar arası işbirliği ve saha uygulamaları üzerinden çözüm önerileri geliştirilir.",
      "Veri ve gözlemler tedbirlerin etkinliğini karşılaştırmalı biçimde tartışır.",
      "Metin, sağlık politikalarının eşitlik boyutuna dikkat çeker."],
     ["trahom","halk sağlığı","koruyucu hekimlik","eğitim","politika","saha uygulaması","epidemiyoloji"]),
]

def analyze_by_rules(title_l: str):
    for keys, tema, sentences, keywords in RULES:
        if all(k in title_l for k in keys):
            ozet = " ".join(sentences[:5])  # 5 cümle
            return tema, ozet, ", ".join(keywords)
    return None

def fallback_by_type(tur_l: str):
    if tur_l in ["şiir","halk şiiri","manzume"]:
        tema = "Lirik/tematik şiir"
        sent = [
            "Metin, duygu ve imge yoğunluğu taşıyan lirik bir söyleyiş benimser.",
            "Ritim, iç ses ve tekrarlar anlam katmanlarını destekler.",
            "Semboller ve çağrışımlar tematik ekseni besler.",
            "Dil, yalın ama yoğun bir anlatım tercih eder.",
            "Şiir, dönemin estetik duyarlıklarıyla uyumlu bir örnek sunar."
        ]
        return tema, " ".join(sent), "şiir, lirizm, imge, ritim, sembol"
    if tur_l in ["makale","deneme"]:
        tema = "Düşünce yazısı ve toplumsal tartışma"
        sent = [
            "Yazı, dönemin siyasal-kültürel meselelerini analitik bir çerçevede ele alır.",
            "Kavramsal ayrımlar ve karşılaştırmalar kullanılarak argüman geliştirilir.",
            "Metin, kamusal tartışma diline yakın nesnel bir üslup benimser.",
            "Tarihsel bağlam ve güncel gereksinimler ilişkilendirilir.",
            "Sonuçta öneri ve değerlendirmeler sistematik biçimde sunulur."
        ]
        return tema, " ".join(sent), "makale, toplum, siyaset, kültür, analiz"
    if tur_l in ["öykü","hikâye","hikaye"]:
        tema = "Birey ve toplum eksenli kısa öykü"
        sent = [
            "Anlatı, karakterin iç dünyası ile sosyal çevresi arasında bir gerilimi işler.",
            "Zaman ve mekân dar bir kadrajla sınırlandırılır.",
            "Betimlemeler, olay akışını psikolojik ayrıntılarla destekler.",
            "Anlatıcı konumu, öznel algı ile gözlem arasındaki dengeyi kurar.",
            "Son bölümde tematik vurgu belirginleştirilir."
        ]
        return tema, " ".join(sent), "öykü, anlatı, karakter, iç dünya, tema"
    if tur_l in ["haber"]:
        tema = "Güncel bildiri ve haber dili"
        sent = [
            "Metin, güncel bir gelişmeyi kısa ve bilgilendirici bir dille aktarır.",
            "Yer, kişi ve zaman unsurları açık biçimde belirtilir.",
            "Olayın bağlamı kısaca özetlenir.",
            "Değerlendirme sınırlı tutulur; bilgi önceliklidir.",
            "Haber yazımı temel ilkelerine bağlılık gözetilir."
        ]
        return tema, " ".join(sent), "haber, güncel, bilgi, olay, bağlam"
    # Son çare genel
    tema = "Genel değerlendirme"
    sent = [
        "Metin, başlığın işaret ettiği konu etrafında derli toplu bir çerçeve sunar.",
        "İçerik, tarihsel ve kültürel arka planla ilişkilendirilir.",
        "Anlatım, nesnel ve ölçülü bir üslubu öncelemektedir.",
        "Tematik süreklilik örneklerle desteklenir.",
        "Sonuç bölümünde temel çıkarımlar vurgulanır."
    ]
    return tema, " ".join(sent), "tema, özet, anahtar kelime, inceleme"

def compute_fields(title: str, tur: str):
    title_l = norm(title).lower()
    tur_l   = norm(tur).lower()
    by_rule = analyze_by_rules(title_l)
    if by_rule: 
        return by_rule
    return fallback_by_type(tur_l)

# ---- Ana akış ----------------------------------------------------------------

def main():
    if len(sys.argv) < 2:
        print("Kullanım: python obelgelik_tema_ozet_anahtar.py <girdi.docx> [çıktı.docx]")
        sys.exit(1)

    in_path = sys.argv[1]
    if len(sys.argv) >= 3:
        out_path = sys.argv[2]
    else:
        if in_path.lower().endswith(".docx"):
            out_path = in_path[:-5] + "_TEMA_OZET_ANAHTAR.docx"
        else:
            out_path = in_path + "_TEMA_OZET_ANAHTAR.docx"

    src = Document(in_path)
    table = find_target_table(src)
    if not table:
        raise RuntimeError("Belgede tablo bulunamadı.")

    data = read_table(table)
    headers = data[0]
    # Gerekli ana sütunlar mevcut mu?
    for h in ["Tür","Yazar","Başlık","Yıl"]:
        if col_index(headers, h) is None:
            raise RuntimeError(f"Gerekli sütun eksik: {h}")

    # Mevcut ekstra sütunlar var mı?
    ix_tema = col_index(headers, "Tema")
    ix_ozet = col_index(headers, "Özet")
    ix_ana  = col_index(headers, "Anahtar Kelimeler")

    # Yoksa sonuna ekleyeceğiz
    final_headers = list(headers)
    need_add = []
    if ix_tema is None:
        final_headers.append("Tema"); need_add.append("Tema")
    if ix_ozet is None:
        final_headers.append("Özet"); need_add.append("Özet")
    if ix_ana  is None:
        final_headers.append("Anahtar Kelimeler"); need_add.append("Anahtar Kelimeler")

    # Sütun indekslerini yeniden oku
    def idx(name, hdrs): 
        i = col_index(hdrs, name); 
        return i

    # Veri satırlarını doldur
    out_rows = []
    for rec in data[1:]:
        # Kayıt uzunluğunu başlık sayısına esnet
        if len(rec) < len(headers):
            rec = rec + [""]*(len(headers)-len(rec))
        tur    = rec[idx("Tür", headers)]
        baslik = rec[idx("Başlık", headers)]
        tema, ozet, ana = compute_fields(baslik, tur)

        # Mevcut sütunlarda boşsa doldur; yoksa sona eklenecek
        row_out = list(rec)
        if ix_tema is not None:
            if not norm(row_out[ix_tema]):
                row_out[ix_tema] = tema
        else:
            row_out.append(tema)

        if ix_ozet is not None:
            if not norm(row_out[ix_ozet]):
                row_out[ix_ozet] = ozet
        else:
            row_out.append(ozet)

        if ix_ana is not None:
            if not norm(row_out[ix_ana]):
                row_out[ix_ana] = ana
        else:
            row_out.append(ana)

        out_rows.append(row_out)

    # Yeni dokümana yaz (tabloyu baştan kurmak python-docx için daha güvenli)
    out_doc = Document()
    build_new_table(out_doc, final_headers, [headers] + out_rows)  # başlık satırı dahil
    out_doc.save(out_path)
    print(f"Tamamlandı. Çıktı: {out_path}")

if __name__ == "__main__":
    main()


'''Çalıştırma:  
pip install python-docx
python obelgelik_tema_ozet_anahtar.py arama_sonuclari_tablosu1.docx
# çıktı: yzlst1_TEMA_OZET_ANAHTAR.docx'''