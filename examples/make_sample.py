#!/usr/bin/env python3
"""Tamamen uydurma örnek veri üretir / Generates fully fictional sample data.

Çıktılar / Outputs (bu klasöre / into this folder):
  ornek_ogrenci_listesi.docx   – örnek öğrenci listesi / sample student list
  ornek_ayarlar.json           – web uygulaması ayarları / web app settings
  ../cli/ayarlar.ornek.json    – komut satırı sürümü ayarları / CLI settings

Adlar rastgele birleştirilmiş, numaralar 2099 ile başlar; gerçek kişilerle ilgisi yoktur.
Names are random combinations and numbers start with 2099; they do not refer to real people.
Gereken paket / requires: python-docx
"""
import json, random, os
from docx import Document
from docx.shared import Pt
from docx.enum.section import WD_ORIENT

random.seed(42)
HERE = os.path.dirname(os.path.abspath(__file__))
ADLAR = ["Deniz", "Ece", "Kaan", "Selin", "Zeynep", "Emre", "Derya", "Can", "Yağmur", "Arda", "Ilgın", "Ozan", "Nehir", "Bora", "Defne", "Tuna", "Ada", "Efe", "Lale"]
SOYADLAR = ["ÖRNEK", "DENEME", "TEST", "KURGU", "SAHTE", "MODEL", "TASLAK", "ÖRNEKOĞLU", "DENEMECİ", "YOKYER"]
DERSLER = {
    "BİL101": "Programlamaya Giriş", "BİL103": "Bilgisayar Bilimlerine Giriş", "BİL201": "Veri Yapıları",
    "BİL203": "Sayısal Tasarım", "BİL205": "Ayrık Matematik", "BİL207": "Mesleki İngilizce",
    "BİL301": "Algoritma Analizi", "BİL303": "İşletim Sistemleri", "BİL305": "Mikroişlemciler",
    "BİL307": "Veritabanı Sistemleri", "BİL401": "Mühendislik Ekonomisi", "BİL403S": "Makine Öğrenmesi",
    "BİL409S": "Görüntü İşleme", "BİL402": "İşyeri Eğitimi",
    "MAT101": "Matematik-I", "FİZ101": "Fizik-I", "TDL101": "Türk Dili-I",
}
YIL = {1: ["BİL101", "BİL103", "MAT101", "FİZ101", "TDL101"], 2: ["BİL201", "BİL203", "BİL205", "BİL207"],
       3: ["BİL301", "BİL303", "BİL305", "BİL307"], 4: ["BİL401", "BİL403S", "BİL409S", "BİL402"]}
GEREKCE = ["Sağlık raporu (örnek)", "Resmî görev (örnek)", "Sistem sorunu (örnek)", "Yönetim kurulu kararı (örnek)"]

rows, used = [], set()
for i in range(36):
    while True:
        ad = f"{random.choice(ADLAR)} {random.choice(SOYADLAR)}"
        if ad not in used: used.add(ad); break
    y = random.choice([1, 1, 2, 2, 3, 3, 4])
    havuz = YIL[y] + (YIL[y - 1] if y > 1 and random.random() < .4 else [])
    dersler = random.sample(havuz, k=min(len(havuz), random.choice([1, 1, 2, 3, 4])))
    rows.append((f"2099{random.randint(100000, 999999)}", ad, sorted(dersler), random.choice(GEREKCE)))

doc = Document()
doc.core_properties.author = ""; doc.core_properties.last_modified_by = ""; doc.core_properties.comments = ""
s = doc.sections[0]; s.orientation = WD_ORIENT.LANDSCAPE; s.page_width, s.page_height = s.page_height, s.page_width
p = doc.add_paragraph(); r = p.add_run("ÖRNEK ÜNİVERSİTESİ – SINAVA GİRECEK ÖĞRENCİLER (UYDURMA VERİ)"); r.bold = True; r.font.size = Pt(12)
t = doc.add_table(rows=1, cols=5); t.style = "Table Grid"
for c, h in zip(t.rows[0].cells, ["Sıra", "Öğrenci No", "Adı Soyadı", "Sınava Gireceği Dersler", "Gerekçe"]):
    c.text = h; c.paragraphs[0].runs[0].bold = True
for i, (no, ad, ds, g) in enumerate(rows, 1):
    c = t.add_row().cells
    c[0].text, c[1].text, c[2].text, c[4].text = str(i), no, ad, g
    c[3].text = ds[0] + " " + DERSLER[ds[0]]
    for d in ds[1:]: c[3].add_paragraph(d + " " + DERSLER[d])
doc.save(os.path.join(HERE, "ornek_ogrenci_listesi.docx"))

GOZ = [("Gözetmen A", "Pzt 13-15; Sal 15-17"), ("Gözetmen B", "Sal 09-12"), ("Gözetmen C", "Çar 13-17")]
web = {
    "settings": {"title": "ÖRNEK ÜNİVERSİTESİ – SINAV PROGRAMI", "startDate": "2027-01-11", "endDate": "2027-01-22", "slotTimes": "10:00, 14:00",
                 "holidays": "", "avoidDays": "22.01.2027", "room": "Salon-1", "capacity": 40, "maxPerDay": 2, "minGap": 30,
                 "twoProctorsAbove": 0, "defaultDuration": 60, "deptPrefixes": "BİL", "weekends": False, "notes": ""},
    "proctors": [{"name": n, "unavail": u} for n, u in GOZ],
    "instructors": [{"name": "Öğretim Üyesi 1", "busy": "Pzt 09-12"}, {"name": "Öğretim Üyesi 2", "busy": "Per 13-17"}],
    "meta": {
        **{c: {"name": n, "instructor": f"Öğretim Üyesi {i % 5 + 1}"} for i, (c, n) in enumerate(DERSLER.items()) if c.startswith("BİL")},
        "BİL101": {"name": DERSLER["BİL101"], "instructor": "Öğretim Üyesi 1", "duration": 75},
        "BİL203": {"name": DERSLER["BİL203"], "instructor": "Öğretim Üyesi 2", "duration": 90},
        "BİL402": {"name": DERSLER["BİL402"], "type": "online", "place": "Çevrimiçi (uzaktan)"},
        "MAT101": {"name": DERSLER["MAT101"], "type": "fixed", "fixedDate": "2027-01-12", "fixedTime": "10:00", "duration": 90, "place": "Matematik Bölümü Salon-2"},
        "FİZ101": {"name": DERSLER["FİZ101"], "type": "fixed", "fixedDate": "2027-01-14", "fixedTime": "14:00", "duration": 90, "place": "Fizik Bölümü Salon-3"},
        "TDL101": {"name": DERSLER["TDL101"], "type": "fixed", "fixedDate": "2027-01-22", "fixedTime": "", "place": "Uzaktan eğitim sistemi"},
    },
}
json.dump(web, open(os.path.join(HERE, "ornek_ayarlar.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)

def span(t):
    g = {"Pzt": "Pazartesi", "Sal": "Salı", "Çar": "Çarşamba", "Per": "Perşembe", "Cum": "Cuma"}
    out = []
    for part in filter(None, [x.strip() for x in t.split(";")]):
        d, h = part.split(); a, b = h.split("-"); out.append([g[d], f"{int(a):02d}:00", f"{int(b):02d}:00"])
    return out
cli = {
    "baslik": web["settings"]["title"],
    "sinav_gunleri": ["2027-01-11", "2027-01-12", "2027-01-13", "2027-01-14", "2027-01-15", "2027-01-18", "2027-01-19", "2027-01-20", "2027-01-21", "2027-01-22"],
    "mumkunse_kullanma_gunleri": ["2027-01-22"], "oturum_saatleri": ["10:00", "14:00"],
    "derslik": "Salon-1", "derslik_kapasitesi": 40, "ogrenci_gunluk_en_fazla_sinav": 2, "varsayilan_sure_dk": 60,
    "sinav_sureleri_dk": {"BİL101": 75, "BİL203": 90},
    "gozetmenler": {n: {"musait_degil": span(u)} for n, u in GOZ},
    "gozetmen_tercihleri": {},
    "sabit_sinavlar": {"MAT101": {"tarih": "2027-01-12", "saat": "10:00", "sure_dk": 90, "yer": "Matematik Bölümü Salon-2", "sorumlu": "Öğretim Üyesi 6"},
                       "FİZ101": {"tarih": "2027-01-14", "saat": "14:00", "sure_dk": 90, "yer": "Fizik Bölümü Salon-3", "sorumlu": "Öğretim Üyesi 7"}},
    "saati_belirsiz_sinavlar": {"TDL101": {"tarih": "2027-01-22", "yer": "Uzaktan eğitim sistemi"}},
    "gozetmen_gerektirmeyen_dersler": {"BİL402": {"yer": "Çevrimiçi (uzaktan)", "gozetmen": "—"}},
    "ders_adlari": {}, "ders_sorumlulari": {c: m["instructor"] for c, m in web["meta"].items() if m.get("instructor")},
    "hoca_ders_saatleri": {i["name"]: span(i["busy"]) for i in web["instructors"]},
    "dipnotlar": ["* Bölüm derslerinin sınavları Salon-1'de yapılacaktır."], "deneme_sayisi": 2,
}
json.dump(cli, open(os.path.join(HERE, "..", "cli", "ayarlar.ornek.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(f"{len(rows)} uydurma öğrenci yazıldı.")
