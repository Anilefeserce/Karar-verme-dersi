# İstanbul Ulaşım Veri Paketi

Bu proje, **İstanbul'da en mantıklı ulaşım stratejisi seçimi** konusu için veri toplama adımını düzenli, açıklanabilir ve Excel'de sunuma hazır hale getirir.

Amaç yalnızca ham veriyi göstermek değil; verinin nereden geldiğini, hangi değişkenlerin ne anlama geldiğini, hangi dosyanın projede ne rol oynadığını ve karar destek sistemine nasıl hazırlanabileceğini açıkça göstermektir.

## Kullanılan Dosyalar

- `karar_matrisi_olcumler.csv`: Ulaşım alternatifleri bazında özet ölçümler.
- `kaynaklar.csv`: İBB Açık Veri kaynak kataloğu ve bağlantılar.
- `ornek_toplu_ulasim_202408_ilk_1000_satir.csv`: Toplu ulaşım ham veri örneği.
- `ornek_trafik_yogunluk_202501_ilk_1000_satir.csv`: Trafik yoğunluğu ham veri örneği.
- `veri_sozlugu.csv`: İlk veri sözlüğü ve TOPSIS yön açıklamaları.

Ham dosyalar `01_veri_toplama/outputs` klasöründe korunur. Temizlenmiş, okunabilir kopyalar `cleaned_data` klasörüne yazılır.

## Excel Çıktısı

Ana çıktı dosyası:

`proje_veri_paketi_sunum_hazir.xlsx`

Excel dosyasında şu sayfalar bulunur:

- `README`: Veri setinin genel resmi, dosya rolleri ve kaynaklar.
- `Veri_Sozlugu`: Kolonların anlamı, veri tipi, örnek değeri ve geçtiği dosya.
- `Toplu_Ulasim_Ozet`: İlk 1000 satırlık toplu ulaşım örneğinin tür, hat, ücret segmenti ve yoğunluk özeti.
- `Toplu_Ulasim_Ornek`: Toplu ulaşım verisinin açıklama, kalite notu ve model yorumu eklenmiş örneği.
- `Trafik_Yogunluk_Ozet`: İlk 1000 satırlık trafik örneğinin hız, araç yoğunluğu ve risk özeti.
- `Trafik_Yogunluk_Ornek`: Trafik yoğunluğu verisinin açıklama, kalite notu ve model yorumu eklenmiş örneği.
- `Karar_Matrisi`: AHP/TOPSIS için kullanılabilecek karar değişkenleri ve ölçütler.
- `Kaynaklar`: Resmi İBB kaynakları ve bağlantılar.
- `Ozet_Dashboard`: Kayıt sayıları, eksik veri oranları, dağılımlar ve grafikler.
- `Kalite_Kontrol`: Satır/kolon sayısı, eksik veri, tekrar ve veri tipi kontrolleri.

## Nasıl Çalıştırılır?

Gerekli Python paketleri:

```powershell
python -m pip install pandas openpyxl
```

Excel raporunu ve kalite çıktısını üretmek için:

```powershell
python .\create_excel_report.py
```

Bu komut şunları üretir:

- `proje_veri_paketi_sunum_hazir.xlsx`
- `data_quality_report.md`
- `cleaned_data/` klasöründeki temiz CSV dosyaları

## Not

Maliyet ve çevresel etki kriterleri karar destek modeli için gereklidir; ancak bu iki kriterin güncel ve karşılaştırılabilir sayısal değerleri ayrı kaynaklarla tamamlanmalıdır. Bu nedenle Excel dosyasında bu alanlar açıkça "ek veri gerekli" olarak işaretlenmiştir.
