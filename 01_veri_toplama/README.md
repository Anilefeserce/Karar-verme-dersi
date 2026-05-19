# 1. Adım Veri Toplama

Bu klasör, İstanbul ulaşım türleri için AHP/TOPSIS projesinin 1. adım veri
toplama çıktısını üretir.

## Veri Kaynakları

- İBB Hourly Public Transport Data Set: Ağustos 2024 toplu ulaşım yolcu/geçiş verisi
- İBB Hourly Traffic Density Data Set: Ocak 2025 trafik hız ve araç gözlem verisi
- İBB Public Transportation Ticket Prices: 2017-2022 bilet fiyatları destek dosyası
- İBB Public Transport GTFS Data: Hat/durak/süre bilgisi için destek kaynak

## Çalıştırma

```powershell
python .\01_veri_toplama\build_dataset.py
```

Betik resmi İBB CSV'lerini internet üzerinden okuyup `outputs` klasörüne karar
matrisi, veri sözlüğü, kaynak listesi ve ham veri örnekleri yazar.

Excel'de daha anlaşılır dosyayı üretmek için:

```powershell
python .\01_veri_toplama\make_meaningful_excel.py
```

Bu komut `outputs\istanbul_ulasim_anlamli_veri_seti.xlsx` dosyasını oluşturur.

## Önemli Not

`karar_matrisi_olcumler.csv` final TOPSIS dosyasına temel olacak ölçümleri verir.
Maliyet ve çevresel etki sayısal değerleri, dönemle uyumlu ek kaynakla
tamamlanmalıdır.

Toplu ulaşım türlerinde `gun_sayisi` alanı kontrol edilmelidir. Gün sayısı
farklıysa karşılaştırmada ham `toplam_yolcu` yerine `ortalama_gunluk_yolcu` veya
`konfor_proxy_yolcu_hat_saat` kullanılmalıdır.
