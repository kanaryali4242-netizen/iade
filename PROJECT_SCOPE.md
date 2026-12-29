# KDV İADE ASİSTANI — Bütünleşik proje kapsamı

Bu belge, tek Windows masaüstü uygulamasında bulunması hedeflenen modülleri ve mevcut kaynak kodundaki gerçek durumlarını tanımlar. Bir modülün listede bulunması, henüz tamamlanmamış işlevlerin çalışır olduğu anlamına gelmez.

## Uygulama modülleri

1. Mükellef Yönetimi: mükellef kartları, VKN/TCKN, iletişim ve arşiv numarası.
2. İade Dosyaları: mükellef bazında birden çok iade türü ve dönem; dönem arşivi.
3. Fatura Aktarma Merkezi: toplu XML ve metin tabanlı PDF okuma, alan normalizasyonu, mükerrer kontrolü; taranmış PDF OCR ayrıca tamamlanacak.
4. Satış Faturaları: ayrı liste ve dönem kontrolleri.
5. İndirilecek KDV: fatura kayıtları, doğrulama ve şablon çıktısı.
6. Yüklenilen KDV: İndirilecek KDV kayıtlarından seçerek oluşturma; ortak alanların kontrollü senkronizasyonu ve listeye özgü alanların korunması.
7. Diğer iade listeleri: ihraç kayıtlı satışlar, gümrük beyannameleri ve iade türüne göre gerekli diğer listeler.
8. Excel Şablon Kütüphanesi: çalışma kitabı/sayfa/sütun inceleme, kullanıcı onaylı eşleştirme, orijinal biçimi koruyarak çıktı.
9. Karşıt İnceleme Takip Merkezi: her karşı firma için ayrı dosya; mevzuat kapsam kararı, belge talebi, görüşme, not, kanıt ve sonuç geçmişi.
10. Mevzuat Kütüphanesi ve Motoru: resmî kaynak, yürürlük başlangıç/bitiş tarihi, iade türü, doğrulama durumu ve koşullar. Doğrulanmamış kural otomatik olumlu sonuç vermez.
11. Kontrol Merkezi: mükerrer, eksik alan, dönem dışı belge, toplam mutabakatı ve veri tutarlılığı.
12. Raporlama ve Dışa Aktarım: dönem özeti, kontrol bulguları ve Excel çıktıları.
13. Arşiv Merkezi: mükellef/dosya/ay bazında yerel klasör yapısı; mevcut dosyaları ezmeme.
14. Yedekleme ve Geri Yükleme: kullanıcının başlattığı yerel yedekleme.
15. İşlem Geçmişi: kritik kayıt değişikliklerinde eski/yeni değer ve tarihçe.

## Yeni istekler — fatura görüntüleme ve Word rapor eki

- Yüklenilen KDV listesinde satıra sağ tıklanınca bağlam menüsünde **Faturayı Göster** komutu bulunacak.
- Komut, seçili liste satırının kaynak fatura kaydına (source_invoice_id) bağlı orijinal PDF/XML dosyasını yerel diskten açacak. Kaynak bağlantısı yoksa veya dosya taşınmış/silinmişse kullanıcıya açık uyarı verecek; benzer isimli başka bir belgeyi otomatik açmayacak.
- KDV iade raporuna eklenecek **İlk 10 listesi** Word (.docx) olarak üretilecek. Mükellef, iade dosyası ve dönem bilgileri otomatik alınacak; liste verileri ilgili dosyanın kayıtlarından hazırlanacak; Word belgesi kullanıcı tarafından gözden geçirilip düzenlenebilecek.
- İlk 10 listesinin kesin kapsamı ve sütunları kullanıcı tarafından teyit edilecek. Ön araştırmada 20 Seri No.lu SM, SMMM ve YMM Kanunu Genel Tebliği A-5 kapsamında en yüksek alışlara isabet eden ilk 10 karşıt inceleme tutanağının rapora eklenmesi hususuna atıf bulunduğundan, bu listeyle aynı şey olup olmadığı netleştirilmeden mevzuat kuralı veya otomatik seçim ölçütü kodlanmayacak.

## Yeni istekler — Excel benzeri liste çalışma alanı ve eksik fatura listeleri

- Mali müşavirlerden gelen; fatura numarası, tarih ve tutar gibi sınırlı alanları içeren, açıklama/matrah/KDV gibi alanları boş bırakılmış Excel listeleri içeri alınabilmeli.
- Eksik alanlar nedeniyle içe aktarma sırasında kullanıcı her satırda durdurulmayacak. Kayıtlar aynı İndirilecek KDV / seçilen liste tablosunda boş alanlarla açılacak; eksikler kayıt kontrolü ve resmî dışa aktarma öncesi toplu uyarı olarak sunulacak.
- Aynı Excel benzeri liste ekranı manuel giriş, Excel listesinden gelen satırlar ve fatura kayıtları için ortak çalışma alanı olacak. Ayrı ayrı fatura tamamlama formları zorunlu olmayacak.
- Tablo genelinde arama/filtreleme; tüm liste toplamı ile filtrelenmiş görünüm toplamını ayrı gösterme.
- Uygulama içi kısayollar: Ctrl+C, Ctrl+V (sekme/satır yapısını koruyan çoklu yapıştırma), Ctrl+A, Ctrl+F, Ctrl+S, Ctrl+Z, Ctrl+Y, Delete, çift tık/F2 hücre düzenleme, Tab/Enter hücre hareketi. Uygulama Excel'in tüm özelliklerini birebir taklit etmek zorunda değildir; muhasebe iş akışında kullanılan kısayollar önceliklidir.
- İndirilecek KDV ve Yüklenilen KDV alt toplamları uygulama içi kontrol alanıdır; resmî Excel şablonuna aktarılmaz. Filtreli ve tüm liste toplamları ayrı tutulur.
- Yüklenilen KDV satırındaki sağ tık **Faturayı Göster** yalnızca kaynak faturaya kesin bağlantı varsa orijinal PDF/XML dosyasını açar. Excel özet listesi orijinal fatura dosyası sayılmaz.

Bu bölümdeki arayüz/aktarım değişiklikleri geliştirme dalına eklendi; GitHub Actions kontrolü ve Windows üzerinde gerçek kullanıcı testi tamamlanmadan üretim için hazır kabul edilmez.

## Mimari

- Windows masaüstü arayüzü; yerel SQLite veritabanı.
- Excel, PDF ve XML dosyaları yerel bilgisayarda işlenir.
- Mükellef verileri, faturalar, şablonlar ve veritabanı GitHub'a yüklenmez.
- Mevzuat değerlendirmesi dönem ve iade türü ile sınırlandırılır. Kural kaynağı ve geçerliliği doğrulanmadan uygunluk kararı verilmez.
- Belirsiz/eksik olgu sonucu Kontrol edilmeli olur; yazılım mesleki değerlendirme yerine geçmez.

## Kaynak kodundaki çekirdek servisler

- core/invoice_engine.py: fatura normalizasyonu, tutar okuma, mükerrer anahtarı ve temel doğrulama.
- core/legal_engine.py: tarih aralığı ve doğrulanmış kural değerlendirmesi.
- core/template_engine.py: Excel sayfalarını inceleme, alan eşleştirme önerisi ve biçimi koruyarak doldurma.
- core/counterpart_engine.py: firma bazlı karşıt inceleme kayıtları ve kronolojik olaylar.
- core/reconciliation.py: toplam karşılaştırma ve fatura kontrol bulguları.
- core/archive_engine.py: mükellef/dosya/ay klasörleme.
- tests/test_core.py: çekirdek servis testleri.

## Tamamlanma ölçütü

Bu proje, yalnızca Windows paketi üretildiğinde tamamlanmış sayılmaz. Her modülün arayüzden uçtan uca çalışması, gerçek ve farklı formatlı kullanıcı dosyalarıyla test edilmesi, dönem bazlı mevzuat kaynaklarının doğrulanması, hatalı veri ve kesinti senaryolarının denenmesi ve kullanıcı kabul testlerinin geçmesi gerekir. Bu dal geliştirme dalıdır; resmî mevzuata uygunluk veya vergi dairesi kabul garantisi vermez.