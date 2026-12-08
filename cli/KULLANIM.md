# Sınav Programı Oluşturucu (komut satırı) — Kullanım

## Kurulum (bir kez)
1. Python 3.9 veya üstünü kurun (python.org).
2. Komut satırında: `pip install python-docx`

## Çalıştırma
```
python exam_scheduler.py ogrenci_listesi.docx ayarlar.json program.docx
```
Örnek veriyle denemek için: `python exam_scheduler.py ../examples/ornek_ogrenci_listesi.docx ayarlar.ornek.json program.docx`
- **ogrenci_listesi.docx**: `Sıra | Öğrenci No | Adı Soyadı | Sınava Gireceği Dersler | Gerekçe` sütunlu tablo.
  "Sınava Gireceği Dersler" hücresinde her ders ayrı satırda, kodla başlar (ör. `BİL305 Mikroişlemciler`).
  Aynı öğrenci iki satırda geçerse dersleri birleştirilir.
- **ayarlar.json**: Her dönem değişen bilgiler (aşağıda).
- **program.docx**: Oluşan sınav programı. Program bitince ekrana oturum özeti ve
  bağımsız bir çakışma doğrulaması yazdırılır.

## ayarlar.json içinde neler var?
| Alan | Ne işe yarar |
|---|---|
| `sinav_gunleri`, `oturum_saatleri` | Sınav konabilecek günler ve başlangıç saatleri |
| `mumkunse_kullanma_gunleri` | Zorunlu kalınmadıkça kullanılmayacak günler |
| `derslik`, `derslik_kapasitesi` | Bölüm sınavlarının yapılacağı salon ve kapasitesi |
| `sinav_sureleri_dk`, `varsayilan_sure_dk` | Ders bazında sınav süreleri |
| `gozetmenler` | Gözetmenler ve müsait olmadıkları gün/saatler (kesin kural) |
| `gozetmen_tercihleri` | "Bu derse şu gözetmen olsun" istekleri (mümkün olduğunca) |
| `sabit_sinavlar` | Başka birimlerin belirlediği, değişmeyecek sınavlar (tarih, saat, süre, yer) |
| `saati_belirsiz_sinavlar` | Günü belli, saati sonra duyurulacak sınavlar (ör. EKAMPÜS) |
| `gozetmen_gerektirmeyen_dersler` | Online sınavlar veya hocanın kendi yaptığı sınavlar |
| `ders_sorumlulari`, `hoca_ders_saatleri` | Sorumlu adı; hocanın dersi olan saatlere sınav konmaz (mümkün olduğunca) |
| `ogrenci_gunluk_en_fazla_sinav` | Bir öğrencinin bir günde en fazla kaç sınavı olsun (mümkün olduğunca) |
| `dipnotlar`, `baslik` | Word dosyasının başlığı ve alt notları |

## Nasıl çalışıyor?
1. Listedeki her öğrenci için, birlikte sınava girdiği ders çiftleri "çakışır" diye işaretlenir.
2. Çakışmayan dersler aynı oturumda toplanacak şekilde, gereken **en az oturum sayısı tam olarak hesaplanır**
   (ör. bir öğrencinin 8 bölüm sınavı varsa 8'in altına inilemez).
3. Bu oturum sayısıyla; oturumların gün/saatleri, hangi derslerin hangi oturumda olacağı ve gözetmenler,
   kesin kuralları (öğrenci çakışması, sabit sınavlarla çakışma, gözetmen müsaitliği, salon kapasitesi)
   asla bozmayacak, tercihlere en çok uyacak biçimde arama ile bulunur.
4. Kesin kurallar o oturum sayısıyla sağlanamazsa bir oturum eklenip tekrar denenir.
5. Sonuç ayrıca bağımsız olarak tekrar kontrol edilir.
