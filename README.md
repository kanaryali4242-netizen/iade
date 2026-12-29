# KDV İADE ASİSTANI

Windows masaüstü uygulaması. Yerel SQLite veritabanı kullanır; mükellef verileri GitHub'a gönderilmez.

## Çalıştırma

- Windows 10/11
- Python 3.11
- `pip install -r requirements.txt`
- `python main.py`

GitHub Actions, Windows üzerinde PyInstaller ile uygulama klasörünü paketler.

## Bu geliştirme dalındaki temel modüller

- Mükellef kartları ve ayrı iade dosyaları
- XML ve metin tabanlı PDF fatura içeri alma
- Tekrarlı fatura kontrolü için ETTN / fatura kimliği indeksleri
- İade listeleri için tablo tabanlı çalışma alanı
- Excel şablonlarını tanıma ve yerel şablon envanteri
- Karşıt inceleme kapsam durumu, firma bazlı takip ve kronolojik görüşme/evrak kayıtları
- Kaynak, yürürlük aralığı ve doğrulama durumu bulunan mevzuat kural kütüphanesi
- Temel veri kontrolleri, dosya özeti, manuel yedekleme ve geri yükleme

## Mevzuat güvenliği

Uygulama, mevzuat hükmü veya parasal sınır uydurmaz. Kural kayıtları resmî kaynak, yürürlük başlangıç/bitiş tarihi ve doğrulama bilgisiyle saklanır. Doğrulanmamış kayıtlar otomatik uygunluk kararı üretmez. Mevzuat kurallarının dosya verisine tam uygulanması, resmî kaynakların dönem bazında doğrulanması ve mesleki değerlendirme ayrıca tamamlanmalıdır.

**Bu geliştirme sürümü, tek başına mevzuata uygunluk garantisi, vergi dairesi kabulü veya YMM tasdik raporu üretmez.**

## Bilinen geliştirme alanları

- GİB / vergi dairesi Excel şablonları için kullanıcı onaylı sütun eşleştirme ve biçimi koruyarak gerçek veri aktarımı
- Taranmış PDF için OCR
- XML alanlarının farklı UBL-TR sürümleri ve belge tipleriyle kapsamlı eşleştirilmesi
- İade türü ve dönem bazlı resmî mevzuat kurallarının doğrulanmış içerikle doldurulması
- İndirilecek KDV ile Yüklenilen KDV arasında fatura bağlantısı ve değişiklik onayı
- Daha kapsamlı kontrol, raporlama ve kullanıcı kabul testleri

## Veri güvenliği

Veritabanı varsayılan olarak `%LOCALAPPDATA%\\KDV_Iade_Asistani\\kdv_iade.db` konumundadır. Arşiv klasörü kullanıcı bilgisayarında oluşturulur. Kaynak kod deposuna mükellef/fatura verisi veya yerel veritabanı eklenmemelidir.
