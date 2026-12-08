#!/usr/bin/env python3
"""
Sınav Programı Oluşturucu (komut satırı)
-------------------------------------
Kullanım:
    python exam_scheduler.py ogrenci_listesi.docx ayarlar.json cikti.docx

Girdi Word dosyasında şu sütunları içeren bir tablo olmalı:
    Sıra | Öğrenci No | Adı Soyadı | Sınava Gireceği Dersler | Gerekçe ...
"Sınava Gireceği Dersler" hücresinde her ders kendi satırında, ders koduyla
başlayarak yazılır (ör. "BİL305 Mikroişlemciler").

Program:
  1. Aynı öğrencinin iki sınavı asla aynı saate gelmeyecek şekilde,
  2. mümkün olan en az sayıda oturum (dolayısıyla en az gözetmenlik) kullanarak,
  3. gözetmenlerin müsait olmadığı saatlere görev yazmadan,
  4. gözetmen tercihlerine, ders sorumlularının ders saatlerine ve öğrencilerin
     günlük sınav yüküne olabildiğince uyarak
sınav programını oluşturur ve örnek formatta bir Word dosyası yazar.

Gereken tek paket: python-docx  (pip install python-docx)
"""
import sys, re, json, math, random, itertools, datetime as dt
from collections import defaultdict, Counter
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

GUNLER = ["Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma", "Cumartesi", "Pazar"]
KOD_RE = re.compile(r"^\s*([A-ZÇĞİÖŞÜ]{2,6}\d{3,4}[A-Z]?)\s*(.*)$")
HARD = 10_000          # kesin kural ihlali cezası


def dk(saat):            # "10:30" -> 630
    h, m = map(int, saat.split(":")); return h * 60 + m


def ss(dakika):          # 630 -> "10:30"
    return f"{dakika // 60:02d}:{dakika % 60:02d}"


def gun_no(gun):         # "Pazartesi" -> 0
    return GUNLER.index(gun)


# --------------------------------------------------------------------------
# 1) Öğrenci listesini oku
# --------------------------------------------------------------------------
def listeyi_oku(yol):
    doc = Document(yol)
    for t in doc.tables:
        bas = [c.text.strip().lower() for c in t.rows[0].cells]
        if any("öğrenci no" in b for b in bas) and any("ders" in b for b in bas):
            i_no = next(i for i, b in enumerate(bas) if "öğrenci no" in b)
            i_ad = next(i for i, b in enumerate(bas) if "adı" in b)
            i_ders = next(i for i, b in enumerate(bas) if "ders" in b)
            break
    else:
        sys.exit("Öğrenci tablosu bulunamadı (başlıkta 'Öğrenci No' ve 'Dersler' olmalı).")
    ogr, ders_adi = {}, {}
    for r in t.rows[1:]:
        c = [x.text for x in r.cells]
        no = c[i_no].strip()
        if not no:
            continue
        dersler = []
        for satir in c[i_ders].splitlines():
            m = KOD_RE.match(satir)
            if not m:
                continue
            kod = m.group(1)
            ad = re.sub(r"\[.*?\]|\(.*?\)", "", m.group(2)).strip()
            if kod not in dersler:
                dersler.append(kod)
            ders_adi.setdefault(kod, ad)
        if no in ogr:                       # aynı öğrenci iki satırdaysa birleştir
            ogr[no] = (ogr[no][0], ogr[no][1] + [d for d in dersler if d not in ogr[no][1]])
        else:
            ogr[no] = (c[i_ad].strip(), dersler)
    return ogr, ders_adi


# --------------------------------------------------------------------------
# 2) Çakışma grafiği ve en az oturum sayısı (tam çözüm, geri izleme)
# --------------------------------------------------------------------------
def en_az_oturum(dersler, komsu):
    def boya(k):
        renk = {}
        def ara():
            kalan = [d for d in dersler if d not in renk]
            if not kalan:
                return True
            d = max(kalan, key=lambda x: (len({renk[y] for y in komsu[x] if y in renk}), len(komsu[x])))
            dolu = {renk[y] for y in komsu[d] if y in renk}
            for v in range(min(k, max(renk.values(), default=-1) + 2)):
                if v not in dolu:
                    renk[d] = v
                    if ara():
                        return True
                    del renk[d]
            return False
        return renk if ara() else None
    for k in range(1, len(dersler) + 1):
        r = boya(k)
        if r is not None:
            return k, r
    return len(dersler), {d: i for i, d in enumerate(dersler)}


# --------------------------------------------------------------------------
# 3) Programı çöz
# --------------------------------------------------------------------------
class Cozucu:
    def __init__(self, ogr, ayar):
        self.ogr, self.A = ogr, ayar
        self.sabit = {k: v for k, v in ayar.get("sabit_sinavlar", {}).items()}
        self.belirsiz = ayar.get("saati_belirsiz_sinavlar", {})
        self.ayri = ayar.get("gozetmen_gerektirmeyen_dersler", {})
        tum = {d for _, ds in ogr.values() for d in ds}
        self.dersler = sorted(tum - set(self.sabit) - set(self.belirsiz))
        self.sure = defaultdict(lambda: ayar.get("varsayilan_sure_dk", 60), ayar.get("sinav_sureleri_dk", {}))
        self.gozetmen = list(ayar["gozetmenler"])
        self.musait_degil = {g: [(gun_no(a), dk(b), dk(c)) for a, b, c in v.get("musait_degil", [])]
                             for g, v in ayar["gozetmenler"].items()}
        self.tercih = ayar.get("gozetmen_tercihleri", {})
        self.hoca = ayar.get("ders_sorumlulari", {})
        self.hoca_dolu = {h: [(gun_no(a), dk(b), dk(c)) for a, b, c in v]
                          for h, v in ayar.get("hoca_ders_saatleri", {}).items()}
        self.zamanlar = [(dt.date.fromisoformat(g), dk(s))
                         for g in ayar["sinav_gunleri"] for s in ayar["oturum_saatleri"]]
        self.sondan = {dt.date.fromisoformat(g) for g in ayar.get("mumkunse_kullanma_gunleri", [])}
        self.maks_gun = ayar.get("ogrenci_gunluk_en_fazla_sinav", 2)
        self.kapasite = ayar.get("derslik_kapasitesi", 10 ** 6)
        self.ogr_ders = [ds for _, ds in ogr.values()]
        self.ders_ogr = defaultdict(set)
        for i, ds in enumerate(self.ogr_ders):
            for d in ds:
                self.ders_ogr[d].add(i)
        self.komsu = {d: set() for d in self.dersler}
        for ds in self.ogr_ders:
            for a, b in itertools.combinations([d for d in ds if d in self.komsu], 2):
                self.komsu[a].add(b); self.komsu[b].add(a)
        self.sabit_iv = {k: (dt.date.fromisoformat(v["tarih"]), dk(v["saat"]),
                             dk(v["saat"]) + v.get("sure_dk", self.sure[k])) for k, v in self.sabit.items()}

    @staticmethod
    def ort(a, b, c, d):
        return a < d and c < b

    def puan(self, ders_ot, ot_zaman, ot_goz, detay=False):
        K = len(ot_zaman)
        oturum = [[] for _ in range(K)]
        for d, o in ders_ot.items():
            oturum[o].append(d)
        sure = [max([self.sure[d] for d in o], default=60) for o in oturum]
        kesin = yumusak = 0; notlar = []
        # öğrenci bazında kontrol
        for ds in self.ogr_ders:
            goruldu = set(); gun = Counter()
            for d in ds:
                if d in self.sabit_iv:
                    gun[self.sabit_iv[d][0]] += 1; continue
                if d in self.belirsiz:
                    continue
                o = ders_ot[d]
                if o in goruldu:
                    kesin += 1
                goruldu.add(o)
                t, s = self.zamanlar[ot_zaman[o]]
                gun[t] += 1
                for f in ds:
                    if f in self.sabit_iv:
                        ft, fa, fb = self.sabit_iv[f]
                        if ft == t and self.ort(s, s + self.sure[d], fa, fb):
                            kesin += 1
            yumusak += sum(max(0, v - self.maks_gun) * 4 for v in gun.values())
        sayac = Counter()
        for o in range(K):
            t, s = self.zamanlar[ot_zaman[o]]
            wd = t.weekday()
            salon = [d for d in oturum[o] if d not in self.ayri]
            if salon:
                g = ot_goz[o]; sayac[g] += 1
                for w, a, b in self.musait_degil[g]:
                    if w == wd and self.ort(s, s + sure[o], a, b):
                        kesin += 1
                n = len(set().union(*(self.ders_ogr[d] for d in salon)))
                if n > self.kapasite:
                    kesin += 1
                for d in salon:
                    if d in self.tercih and self.tercih[d] != g:
                        yumusak += 3; notlar.append(f"{d}: tercih edilen gözetmen {self.tercih[d]}, atanan {g}")
            for d in oturum[o]:
                h = self.hoca.get(d)
                for w, a, b in self.hoca_dolu.get(h, []):
                    if w == wd and self.ort(s, s + self.sure[d], a, b):
                        yumusak += 5; notlar.append(f"{d}: sorumlusunun o saatte dersi var")
            if t in self.sondan:
                yumusak += 2
        if sayac:
            yumusak += (max(sayac.get(g, 0) for g in self.gozetmen) - min(sayac.get(g, 0) for g in self.gozetmen)) * 4
        if detay:
            return kesin, yumusak, notlar, oturum, sure
        return kesin * HARD + yumusak

    def tavlama(self, K, tohum, adim=60000):
        rnd = random.Random(tohum)
        if K > len(self.zamanlar):
            return None
        dzo = {d: rnd.randrange(K) for d in self.dersler}
        zam = rnd.sample(range(len(self.zamanlar)), K)
        goz = [rnd.choice(self.gozetmen) for _ in range(K)]
        cur = self.puan(dzo, zam, goz); en = (cur, dict(dzo), list(zam), list(goz))
        T = 50.0
        for _ in range(adim):
            r = rnd.random()
            if r < 0.5:
                d = rnd.choice(self.dersler); geri = ("d", d, dzo[d]); dzo[d] = rnd.randrange(K)
            elif r < 0.75:
                o = rnd.randrange(K); z = rnd.randrange(len(self.zamanlar))
                if z in zam:
                    j = zam.index(z); geri = ("s", o, j); zam[o], zam[j] = zam[j], zam[o]
                else:
                    geri = ("z", o, zam[o]); zam[o] = z
            else:
                o = rnd.randrange(K); geri = ("g", o, goz[o]); goz[o] = rnd.choice(self.gozetmen)
            yeni = self.puan(dzo, zam, goz)
            if yeni <= cur or rnd.random() < math.exp((cur - yeni) / T):
                cur = yeni
            else:
                k = geri[0]
                if k == "d": dzo[geri[1]] = geri[2]
                elif k == "s": zam[geri[1]], zam[geri[2]] = zam[geri[2]], zam[geri[1]]
                elif k == "z": zam[geri[1]] = geri[2]
                else: goz[geri[1]] = geri[2]
            if cur < en[0]:
                en = (cur, dict(dzo), list(zam), list(goz))
            T = max(0.05, T * 0.9998)
        return en

    def coz(self, deneme=6):
        K, _ = en_az_oturum(self.dersler, self.komsu)
        print(f"Ders sayısı: {len(self.dersler)} | Teorik en az oturum sayısı: {K}")
        while K <= len(self.zamanlar):
            en = None
            for s in range(deneme):
                r = self.tavlama(K, s)
                if r and (en is None or r[0] < en[0]):
                    en = r
                print(f"  {K} oturum, deneme {s + 1}/{deneme}: puan {en[0]}", flush=True)
                if en[0] < HARD and s >= 2:
                    break
            if en and en[0] < HARD:
                return K, en
            print(f"  {K} oturumla tüm kesin kurallar sağlanamadı, {K + 1} deneniyor...")
            K += 1
        sys.exit("Verilen gün ve saatlerle uygun bir program bulunamadı. Gün/saat ekleyin.")


# --------------------------------------------------------------------------
# 4) Word çıktısı
# --------------------------------------------------------------------------
def word_yaz(yol, ogr, ders_adi, cz, sonuc, ayar):
    _, dzo, zam, goz = sonuc
    salon_adi = ayar.get("derslik", "Bölüm Dersliği")
    E = {}
    for d, o in dzo.items():
        t, s = cz.zamanlar[zam[o]]
        if d in cz.ayri:
            E[d] = (t, s, cz.ayri[d].get("yer", ""), cz.ayri[d].get("gozetmen", ""), cz.hoca.get(d, ""))
        else:
            E[d] = (t, s, salon_adi, goz[o], cz.hoca.get(d, ""))
    for d, v in cz.sabit.items():
        E[d] = (dt.date.fromisoformat(v["tarih"]), dk(v["saat"]), v.get("yer", ""), v.get("gozetmen", ""),
                v.get("sorumlu", cz.hoca.get(d, "")))
    for d, v in cz.belirsiz.items():
        E[d] = (dt.date.fromisoformat(v["tarih"]), None, v.get("yer", ""), "", v.get("sorumlu", ""))
    # isimler
    adlar = dict(ders_adi); adlar.update(ayar.get("ders_adlari", {}))

    doc = Document()
    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width, sec.page_height = Cm(29.7), Cm(21.0)
    for m in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(sec, m, Cm(1.2))
    st = doc.styles["Normal"]; st.font.name = "Times New Roman"; st.font.size = Pt(9.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(ayar.get("baslik", "SINAV PROGRAMI")); r.bold = True; r.font.size = Pt(12)

    def golge(cell, renk):
        tcPr = cell._tc.get_or_add_tcPr(); sh = OxmlElement("w:shd")
        sh.set(qn("w:val"), "clear"); sh.set(qn("w:color"), "auto"); sh.set(qn("w:fill"), renk); tcPr.append(sh)

    def yaz(cell, metin, kalin=False, orta=False):
        cell.text = ""; pp = cell.paragraphs[0]
        pp.alignment = WD_ALIGN_PARAGRAPH.CENTER if orta else WD_ALIGN_PARAGRAPH.LEFT
        pp.paragraph_format.space_after = Pt(0)
        rr = pp.add_run(metin); rr.bold = kalin
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    bas = ["Öğrenci No", "Adı Soyadı", "Hangi Sınava Gireceği", "Tarih", "Saat", "Dersi Sorumlusu", "Sınav Yeri", "Gözetmen"]
    W = [Cm(2.3), Cm(4.4), Cm(5.0), Cm(2.3), Cm(2.2), Cm(4.6), Cm(3.8), Cm(3.6)]
    sira = sorted(E, key=lambda d: (E[d][0], E[d][1] if E[d][1] is not None else 9999, E[d][2] != salon_adi, d))
    satirlar = [(d, [(no, a) for no, (a, ds) in ogr.items() if d in ds]) for d in sira]
    t = doc.add_table(rows=1 + sum(len(s) for _, s in satirlar), cols=len(bas))
    t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(bas):
        yaz(t.rows[0].cells[i], h, True, True); golge(t.rows[0].cells[i], "D9E2F3")
    trPr = t.rows[0]._tr.get_or_add_trPr(); th = OxmlElement("w:tblHeader"); th.set(qn("w:val"), "true"); trPr.append(th)
    say = defaultdict(set)
    for no, (_, ds) in ogr.items():
        for d in ds:
            say[(E[d][0], E[d][1], E[d][2])].add(no)
    ri, bant, araliklar = 1, False, []
    for d, ol in satirlar:
        tarih, bas_dk, yer, g, sor = E[d]
        ilk = ri
        for no, ad in ol:
            yaz(t.rows[ri].cells[0], no); yaz(t.rows[ri].cells[1], ad); ri += 1
        son = ri - 1
        anahtar = (tarih, bas_dk, yer)
        saat = ayar.get("saati_belirsiz_metni", "Saati daha sonra duyurulacaktır") if bas_dk is None else ss(bas_dk)
        yer_m = f"{yer} ({len(say[anahtar])} öğrenci)" if (yer == salon_adi or d in cz.ayri) else yer
        araliklar.append((anahtar if yer == salon_adi else (anahtar, d), ilk, son))
        vals = [f"{d} {adlar.get(d, '')}".strip(), f"{tarih.strftime('%d.%m.%Y')}\n{GUNLER[tarih.weekday()]}",
                saat, sor, yer_m, g]
        for k, v in enumerate(vals, start=2):
            cell = t.cell(ilk, k)
            if son > ilk:
                cell = cell.merge(t.cell(son, k))
            yaz(cell, v, kalin=(k == 2), orta=k in (3, 4))
        for r_ in range(ilk, son):
            for cc in t.rows[r_].cells:
                for pp in cc.paragraphs: pp.paragraph_format.keep_with_next = True
        if bant:
            for r_ in range(ilk, son + 1):
                for cc in t.rows[r_].cells: golge(cc, "F2F2F2")
        bant = not bant
    i = 0                                   # aynı oturumdaki dersleri birleştir
    while i < len(araliklar):
        j = i
        while j + 1 < len(araliklar) and araliklar[j + 1][0] == araliklar[i][0]:
            j += 1
        if j > i:
            for r_ in range(araliklar[i][1], araliklar[j][2]):
                for cc in t.rows[r_].cells:
                    for pp in cc.paragraphs: pp.paragraph_format.keep_with_next = True
            for k in (3, 6, 7):
                metin = t.cell(araliklar[i][1], k).paragraphs[0].text
                cl = t.cell(araliklar[i][1], k).merge(t.cell(araliklar[j][2], k))
                for fazla in cl.paragraphs[1:]: fazla._p.getparent().remove(fazla._p)
                yaz(cl, metin, orta=(k == 3))
        i = j + 1
    t.autofit = False
    for i, w in enumerate(W): t.columns[i].width = w
    for row in t.rows:
        for i, w in enumerate(W): row.cells[i].width = w
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    for n in ayar.get("dipnotlar", []):
        pp = doc.add_paragraph(n); pp.paragraph_format.space_after = Pt(0); pp.runs[0].font.size = Pt(9)
    doc.save(yol)
    return E


# --------------------------------------------------------------------------
# 5) Bağımsız doğrulama raporu
# --------------------------------------------------------------------------
def dogrula(ogr, E, cz):
    sorun = 0
    for no, (ad, ds) in ogr.items():
        for a, b in itertools.combinations(ds, 2):
            x, y = E[a], E[b]
            if x[1] is None or y[1] is None or x[0] != y[0]:
                continue
            if x[1] < y[1] + cz.sure[b] and y[1] < x[1] + cz.sure[a]:
                print(f"  ÇAKIŞMA: {no} {ad}: {a} - {b}"); sorun += 1
    for d, (t, s, yer, g, _) in E.items():
        if s is None or g not in cz.musait_degil:
            continue
        for w, a, b in cz.musait_degil[g]:
            if t.weekday() == w and s < b and a < s + cz.sure[d]:
                print(f"  GÖZETMEN MÜSAİT DEĞİL: {d} {g}"); sorun += 1
    print("Doğrulama:", "SORUN YOK - hiçbir öğrencinin sınavı çakışmıyor." if sorun == 0 else f"{sorun} sorun bulundu!")
    return sorun


def main():
    if len(sys.argv) != 4:
        print(__doc__); sys.exit(1)
    liste, ayar_yolu, cikti = sys.argv[1:]
    ayar = json.load(open(ayar_yolu, encoding="utf-8"))
    ogr, ders_adi = listeyi_oku(liste)
    print(f"{len(ogr)} öğrenci, {len({d for _, ds in ogr.values() for d in ds})} ders okundu.")
    cz = Cozucu(ogr, ayar)
    K, sonuc = cz.coz(ayar.get("deneme_sayisi", 6))
    kesin, yumusak, notlar, oturum, sure = cz.puan(*sonuc[1:], detay=True)
    print(f"\n{K} oturumluk program bulundu.")
    for o in sorted(range(K), key=lambda o: cz.zamanlar[sonuc[2][o]]):
        t, s = cz.zamanlar[sonuc[2][o]]
        salon = [d for d in oturum[o] if d not in cz.ayri]
        print(f"  {t.strftime('%d.%m')} {GUNLER[t.weekday()]:<9} {ss(s)}  {', '.join(oturum[o]):<45} "
              f"{sonuc[3][o] if salon else '(gözetmen gerekmez)'}")
    if notlar:
        print("Uyulamayan tercihler:"); [print("  -", n) for n in sorted(set(notlar))]
    E = word_yaz(cikti, ogr, ders_adi, cz, sonuc, ayar)
    dogrula(ogr, E, cz)
    print(f"Word dosyası yazıldı: {cikti}")


if __name__ == "__main__":
    main()
