# 1. Adım Veri Toplama Özeti

Bu klasördeki dosyalar İBB Açık Veri kaynaklarından üretilmiştir.

## Üretilen dosyalar
- `outputs/karar_matrisi_olcumler.csv`: Ulaşım türleri bazında TOPSIS ön matrisi.
- `outputs/kaynaklar.csv`: Kullanılan İBB veri paketleri ve kaynak URL'leri.
- `outputs/veri_sozlugu.csv`: Matris alanları ve TOPSIS yönleri.
- `outputs/ornek_toplu_ulasim_202408_ilk_1000_satir.csv`: Ağustos 2024 toplu ulaşım ham veri örneği.
- `outputs/ornek_trafik_yogunluk_202501_ilk_1000_satir.csv`: Ocak 2025 trafik yoğunluğu ham veri örneği.
- `raw/toplu_tasima_bilet_fiyatlari_2017_2022.xlsx`: İBB bilet fiyatları destek dosyası.

## Alternatifler
- Deniz ulaşımı
- Metrobüs
- Otobüs
- Raylı sistem / metro
- Özel araç

## Not
Maliyet ve çevresel etki kriterleri için resmi/doğrulanabilir ek kaynak gerekir. Bu nedenle bu iki alan not olarak tutuldu; sayısal TOPSIS hesabına eklenmeden önce dönemle uyumlu değerlerle tamamlanmalı.

Toplu ulaşım türlerinde `gun_sayisi` alanı mutlaka kontrol edilmeli. Gün sayısı farklıysa karşılaştırmada ham `toplam_yolcu` yerine `ortalama_gunluk_yolcu` veya `konfor_proxy_yolcu_hat_saat` kullanılmalı.
