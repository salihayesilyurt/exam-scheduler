# exam-scheduler

**Türkçe** · [English](#english)

Öğrencilerin gireceği dersleri içeren bir Word listesinden **çakışmasız** ve **olabildiğince az oturumla** (dolayısıyla en az gözetmen göreviyle) sınav programı hazırlar. Mazeret, bütünleme, ek sınav, tek ders, final ya da herhangi bir sınav dönemi için kullanılabilir.

- **Kurulum gerekmez.** `index.html` dosyasını tarayıcıda açmanız yeterli. Dosyalar bilgisayarınızdan dışarı gönderilmez.
- Sonuç **Word (.docx)** olarak indirilir: öğrenci bazlı program, oturum özeti ve gözetmen görev sayıları.
- Elle hazırlanmış bir programı da listeye göre **kontrol eder**: eksik ders, çakışma ya da listede olmayan kayıt varsa gösterir.

## Kullanım

1. `index.html` dosyasını açın (ya da GitHub Pages üzerinden yayınlayın).
2. Öğrenci listesini (.docx) bırakın. Tabloda şu sütunlar olmalı: **Öğrenci No**, **Adı Soyadı**, **Sınava Gireceği Dersler** (isteğe bağlı: Sıra, Gerekçe). Her ders kodla başlar (`BİL305 Mikroişlemciler`). Dersler ayrı satırlarda ya da `/` ile ayrılmış olabilir. Aynı öğrenci iki satırda geçerse dersleri birleştirilir.
3. Takvimi, salonu, gözetmenleri ve müsait olmadıkları saatleri girin. Ders tablosunda her dersin türünü ve süresini ayarlayın:
   - **Bölüm (salon):** salonda gözetmenle yapılır. Çakışmayan dersler aynı oturumda toplanır.
   - **Gözetmensiz:** çevrimiçi ya da hocanın kendi yaptığı sınav. Programa yerleşir, gözetmen gerektirmez.
   - **Başka birim (sabit):** tarih ve saati başka birim belirler. Öğrenciler o saatte başka sınava konmaz.
4. **Programı oluştur** → **Word olarak indir**. Ayarları `.json` olarak kaydedip sonraki dönem geri yükleyebilirsiniz.

Örnek veriyle denemek için `examples/ornek_ogrenci_listesi.docx` ve `examples/ornek_ayarlar.json` dosyalarını kullanın.

## Kurallar

| Kesin kurallar | Mümkün olduğunca uyulanlar |
|---|---|
| Bir öğrencinin iki sınavı aynı anda olmaz (sınav süreleri dikkate alınır) | Öğrenciye günde en fazla N sınav |
| Başka birimin sabit sınavlarıyla çakışma olmaz | Ders sorumlusunun dolu saatleri |
| Gözetmen müsait olmadığı saatte görev almaz | “Mümkünse kullanma” günleri |
| Salon kapasitesi aşılmaz | Tercih edilen gözetmen |

Önce kesin kuralların yanında yumuşak kurallarla da çözüm aranır. Bulunamazsa yumuşak kurallar gevşetilir ve bu ekranda söylenir.

## Nasıl çalışır?

Her bölüm dersi bir düğümdür. Ortak öğrencisi olan iki ders arasında kenar vardır. Program, bu **çakışma çizgesini** en az renkle boyar (her renk bir oturumdur). Bunu kapasite ve zaman kısıtlarıyla birlikte geri izlemeli bir aramayla (DSatur sıralaması, dal-sınır) yapar. Oturum sayısının alt sınırı, bir öğrencinin girdiği en fazla bölüm sınavı sayısıdır. Program bu sınıra ulaştığında bunu ekranda söyler. Gözetmenler müsaitliğe göre atanır ve görev sayıları dengelenir.

## Kişisel veriler (KVKK)

Repoda **yalnızca uydurma örnek veri** vardır. Adlar rastgele birleştirilmiştir, öğrenci numaraları `2099` ile başlar. Gerçek öğrenci listeleri, programlar ve gözetmen/hoca bilgileri içeren ayar dosyaları **repoya eklenmemelidir**. `.gitignore`, `examples/` dışındaki tüm `.docx/.xlsx/.pdf` dosyalarını ve `ayarlar.json`, `*.private.json` dosyalarını zaten dışarıda bırakır. Uygulama verileri yalnızca tarayıcınızda işler ve son ayarları yalnızca o tarayıcının yerel belleğinde tutar.

## Geliştirme

```bash
node build.js            # src/ → index.html (boş varsayılanlar)
node tests/test.js       # örnek veriyle uçtan uca test
python3 examples/make_sample.py   # uydurma örnek dosyaları yeniden üretir (python-docx gerekir)
```

Kendi ayarlarınız gömülü özel bir kopya için `node build.js ayarlarim.private.json program.private.html` komutunu kullanın. Bu dosyalar `.gitignore` nedeniyle repoya girmez.

`cli/` klasöründe aynı işi yapan bir **Python komut satırı** sürümü de var (`cli/KULLANIM.md`).

```
index.html          derlenmiş, tek dosyalık uygulama
src/core.js         docx okuma/yazma, çizelgeleme, kontrol (bağımlılık yok)
src/app.html        arayüz
build.js            src → index.html
tests/test.js       uçtan uca test
examples/           uydurma örnek liste ve ayarlar
cli/                Python komut satırı sürümü
```

Lisans: MIT (`LICENSE`).

---

## English

Builds a **conflict-free** exam timetable that uses **as few sessions as possible** (and so as few proctor duties as possible) from a Word table of students and the courses each one sits. It works for make-up, resit, supplementary or regular exam periods.

- **No install.** Open `index.html` in a browser. Files never leave your computer.
- Download the result as **Word (.docx)**: per-student timetable, session summary and proctor duty counts.
- It can also **check** a hand-made timetable against the list and report missing exams, clashes and extra rows.

**Input:** a .docx table with the columns *Öğrenci No* (student no.), *Adı Soyadı* (name) and *Sınava Gireceği Dersler* (courses). Each course starts with its code, one per line or separated by `/`.

**Course types:** *Bölüm (salon)* = in our room with a proctor, merged into shared sessions. *Gözetmensiz* = online or run by the instructor, scheduled without a proctor. *Başka birim (sabit)* = fixed by another unit; students are kept free at that time.

**Hard rules:** no student clash (durations included), no clash with fixed exams, proctors only when available, room capacity. **Soft rules:** max exams per student per day, instructors' busy hours, avoid-if-possible days, preferred proctor. If no timetable meets the soft rules, they are relaxed and the page says so.

**Method:** courses form a conflict graph (an edge means the two courses share a student). The app finds a minimum colouring under capacity and time constraints with backtracking (DSatur order, branch and bound). Each colour is one session. The lower bound is the largest number of in-room exams any single student sits. Proctors are assigned by availability, and their duty counts are balanced.

**Privacy:** the repository contains only fictional sample data. Never commit real student lists or settings files with staff names; `.gitignore` excludes them by default.

**Dev:** `node build.js`, `node tests/test.js`, `python3 examples/make_sample.py`. Python CLI in `cli/`. Licence: MIT.
