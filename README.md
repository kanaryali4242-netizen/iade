# KDV İADE ASİSTANI

Windows 10/11 üzerinde çalışan, tek bilgisayara yönelik yerel masaüstü uygulaması başlangıç sürümü.

## Bu pakette çalışan özellikler
- Mükellef kaydı ve otomatik artan klasör numarası (01, 02, 03...).
- Mükellef bazında ayrı arşiv klasörü.
- İade dosyası oluşturma ve tarih aralığındaki aylar için ayrı klasörler üretme.
- SQLite yerel veritabanı.
- XML ve metin tabanlı PDF faturaları klasörden toplu içeri alma.
- ETTN üzerinden aynı dosyada mükerrer kontrolü.
- Fatura tablosunda hücreye çift tıklayarak düzenleme; satır ekleme ve arşivleme.
- Uygulama içi `Karalama / Not` alanı (Excel çıktısına dahil edilmez).
- Excel şablonu yükleyip sayfa/başlık satırı envanteri çıkarma.
- Temel fatura Excel çıktısı.
- Karşıt inceleme takip kaydı ve tarihli görüşme notu.
- Kullanıcının seçtiği konuma manuel yedek alma.

## Kurulum
1. Bilgisayara Python 3.10 veya üzerini kurun. Kurulumda **Add Python to PATH** seçeneğini işaretleyin.
2. Bu klasörü bilgisayarınıza çıkarın.
3. Klasörün içinde Komut İstemi açıp şu komutu çalıştırın:

```bat
py -m pip install -r requirements.txt
```

4. Uygulamayı başlatın:

```bat
py main.py
```

## GitHub'a yükleme
Bu ZIP içindeki `main.py`, `requirements.txt` ve `README.md` dosyalarını GitHub deposunun ana dizinine yükleyin. `data/` ve `KDV_IADE_ARSIVI/` çalışma sırasında otomatik oluşur; mükellef verilerini GitHub'a yüklemeyin.

## Önemli kapsam notu
Bu paket, proje için çalışan bir temel uygulamadır; bütün KDV iade mevzuatını veya her GİB/vergi dairesi Excel formatını otomatik ve hatasız uygulayan nihai ürün değildir. Şablon ekranı şu an çalışma kitabının sayfa ve başlıklarını kaydeder; resmî şablona kolon eşleştirme, hücre biçimlerini koruyarak otomatik doldurma, indirilecek KDV–yüklenilen KDV bağlantı motoru, değişiklik onay/izleme ekranları, OCR ile taranmış PDF okuma, mevzuat sürüm motoru ve tam kontrol/raporlama sonraki geliştirme ve gerçek şablonlarla test gerektirir. PDF içe aktarma metin tabanlı PDF'lerle sınırlıdır.

Uygulama yerel veri tutar. Gerçek mükellef verisiyle kullanmadan önce yedek alın ve örnek/anonim belgelerle test edin. Hukuki ve vergisel kontroller insan onayı gerektirir.
