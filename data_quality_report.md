# Veri Kalite Kontrol Raporu

Bu rapor `create_excel_report.py` tarafından otomatik üretilmiştir. Ham CSV dosyaları silinmemiş veya değiştirilmemiştir.

## Genel Durum
- İncelenen CSV dosyası: 5
- Toplam kayıt sayısı: 2,140
- Toplam eksik değer sayısı: 470
- Toplam tekrarlı kayıt sayısı: 29

## Dosya Bazlı Sonuçlar

### karar_matrisi_olcumler.csv
- Satır sayısı: 5
- Kolon sayısı: 21
- Eksik değer sayısı: 31
- Eksik veri oranı: %29.52
- Tekrarlı kayıt sayısı: 0
- Encoding: utf-8-sig
- Veri tipi notu: Uyumsuzluk yok

### kaynaklar.csv
- Satır sayısı: 130
- Kolon sayısı: 8
- Eksik değer sayısı: 0
- Eksik veri oranı: %0.00
- Tekrarlı kayıt sayısı: 0
- Encoding: utf-8-sig
- Veri tipi notu: Uyumsuzluk yok

### ornek_toplu_ulasim_202408_ilk_1000_satir.csv
- Satır sayısı: 1,000
- Kolon sayısı: 13
- Eksik değer sayısı: 439
- Eksik veri oranı: %3.38
- Tekrarlı kayıt sayısı: 29
- Encoding: utf-8-sig
- Veri tipi notu: Uyumsuzluk yok

### ornek_trafik_yogunluk_202501_ilk_1000_satir.csv
- Satır sayısı: 1,000
- Kolon sayısı: 8
- Eksik değer sayısı: 0
- Eksik veri oranı: %0.00
- Tekrarlı kayıt sayısı: 0
- Encoding: utf-8-sig
- Veri tipi notu: Uyumsuzluk yok

### veri_sozlugu.csv
- Satır sayısı: 5
- Kolon sayısı: 3
- Eksik değer sayısı: 0
- Eksik veri oranı: %0.00
- Tekrarlı kayıt sayısı: 0
- Encoding: utf-8-sig
- Veri tipi notu: Uyumsuzluk yok

## Yorum
- Toplu ulaşım örnek dosyasında bazı durak/istasyon alanları boş olduğu için eksik değer vardır; bu ham veri örneğinin doğal yapısından gelir.
- Karar matrisinde özel araç ile toplu ulaşım farklı veri kaynaklarından geldiği için bazı alanlar bilinçli olarak boş bırakılmıştır.
- Maliyet ve çevresel etki kriterleri ayrı, güncel ve doğrulanabilir kaynaklarla tamamlanmalıdır.
