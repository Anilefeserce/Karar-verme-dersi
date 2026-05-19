"""
Istanbul ulasim projesi icin sunuma hazir Excel veri paketi uretir.

Bu betik ham CSV dosyalarini silmez veya degistirmez. Kaynak CSV'leri okur,
temizlenmis/okunabilir kopyalar uretir, veri kalite metriklerini hesaplar ve
profesyonel bicimlendirilmis tek bir Excel dosyasi olusturur.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo


BASE_DIR = Path(__file__).resolve().parent
SOURCE_DIR = BASE_DIR / "01_veri_toplama" / "outputs"
CLEAN_DIR = BASE_DIR / "cleaned_data"
OUTPUT_XLSX = BASE_DIR / "proje_veri_paketi_sunum_hazir.xlsx"
QUALITY_REPORT = BASE_DIR / "data_quality_report.md"

CSV_FILES = {
    "karar_matrisi": "karar_matrisi_olcumler.csv",
    "kaynaklar": "kaynaklar.csv",
    "toplu_ulasim": "ornek_toplu_ulasim_202408_ilk_1000_satir.csv",
    "trafik_yogunluk": "ornek_trafik_yogunluk_202501_ilk_1000_satir.csv",
    "veri_sozlugu": "veri_sozlugu.csv",
}

METROBUS_CODES = {"34", "34A", "34AS", "34B", "34BZ", "34C", "34G", "34U", "34Z"}

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(color="FFFFFF", bold=True)
SECTION_FILL = PatternFill("solid", fgColor="D9EAF7")
SUBTLE_FILL = PatternFill("solid", fgColor="EAF2F8")
IMPORTANT_FILL = PatternFill("solid", fgColor="FFF2CC")
GOOD_FILL = PatternFill("solid", fgColor="E2F0D9")
WARN_FILL = PatternFill("solid", fgColor="FCE4D6")
THIN_BORDER = Border(
    left=Side(style="thin", color="D9E2F3"),
    right=Side(style="thin", color="D9E2F3"),
    top=Side(style="thin", color="D9E2F3"),
    bottom=Side(style="thin", color="D9E2F3"),
)


@dataclass
class LoadedCsv:
    key: str
    filename: str
    path: Path
    dataframe: pd.DataFrame
    encoding: str


COLUMN_METADATA: dict[str, tuple[str, str, str]] = {
    "alternatif": ("Alternatif", "Karşılaştırılan ulaşım türü", "Karar değişkeni"),
    "veri_kaynagi": ("Veri Kaynağı", "Ölçümün geldiği resmi veri seti", "Kaynak"),
    "donem": ("Veri Dönemi", "Verinin ait olduğu ay/yıl", "Zaman"),
    "kayit_sayisi": ("Kayıt Sayısı", "Analize giren satır/kayıt sayısı", "Kalite kontrol"),
    "toplam_gecis": ("Toplam Geçiş", "Toplu ulaşımda toplam geçiş sayısı", "Ölçüm"),
    "toplam_yolcu": ("Toplam Yolcu", "Toplu ulaşımda toplam yolcu sayısı", "Ölçüm"),
    "toplam_arac_gozlemi": ("Toplam Araç Gözlemi", "Trafik verisindeki toplam araç gözlemi", "Ölçüm"),
    "ortalama_hiz_km_saat": ("Ortalama Hız (km/saat)", "Trafik akışındaki ortalama hız", "Fayda kriteri"),
    "ortalama_min_hiz_km_saat": ("Ortalama Minimum Hız", "Minimum hız alanının ortalaması", "Destek ölçüm"),
    "ortalama_max_hiz_km_saat": ("Ortalama Maksimum Hız", "Maksimum hız alanının ortalaması", "Destek ölçüm"),
    "benzersiz_hat_sayisi": ("Benzersiz Hat Sayısı", "Gözlenen farklı hat sayısı", "Erişilebilirlik kriteri"),
    "benzersiz_ilce_sayisi": ("Benzersiz İlçe Sayısı", "Veride geçen farklı ilçe sayısı", "Kapsama ölçümü"),
    "benzersiz_geohash_sayisi": ("Benzersiz Konum Hücresi", "Trafik verisindeki farklı geohash sayısı", "Kapsama ölçümü"),
    "gun_sayisi": ("Gün Sayısı", "Veri içinde bulunan farklı gün sayısı", "Kalite kontrol"),
    "aktif_saat_sayisi": ("Aktif Saat Sayısı", "Veri içinde bulunan farklı saat sayısı", "Kalite kontrol"),
    "ortalama_gunluk_yolcu": ("Ortalama Günlük Yolcu", "Toplam yolcu / gün sayısı", "Talep kriteri"),
    "ortalama_saatlik_yolcu": ("Ortalama Saatlik Yolcu", "Toplam yolcu / gün / saat", "Talep ölçümü"),
    "konfor_proxy_yolcu_hat_saat": ("Konfor Yükü", "Hat-saat başına yolcu yoğunluğu", "Maliyet kriteri"),
    "arac_gozlemi_geohash_saat": ("Araç Yoğunluk Yükü", "Geohash-saat başına araç gözlemi", "Maliyet kriteri"),
    "maliyet_veri_notu": ("Maliyet Veri Notu", "Maliyet kriteri için veri durumu", "Eksik/tamamlanacak kriter"),
    "cevre_veri_notu": ("Çevresel Etki Notu", "Çevresel etki kriteri için veri durumu", "Eksik/tamamlanacak kriter"),
    "transition_date": ("Tarih", "Toplu ulaşım geçiş tarihi", "Ham veri"),
    "transition_hour": ("Saat", "Toplu ulaşım geçiş saati", "Ham veri"),
    "transport_type_id": ("Ulaşım Türü ID", "İBB ulaşım türü kodu", "Ham veri"),
    "road_type": ("Ana Ulaşım Türü", "Karayolu/raylı/deniz sınıfı", "Sınıflandırma"),
    "line": ("Hat Açıklaması", "Hattın açıklayıcı adı", "Ham veri"),
    "transfer_type": ("Aktarma Türü", "Normal veya aktarma bilgisi", "Ham veri"),
    "number_of_passage": ("Geçiş Sayısı", "İstanbulkart geçiş sayısı", "Talep ölçümü"),
    "number_of_passenger": ("Yolcu Sayısı", "Yolcu sayısı", "Talep ölçümü"),
    "product_kind": ("Bilet Ürün Türü", "Tam/indirimli/ücretsiz gibi ürün bilgisi", "Ham veri"),
    "transaction_type_desc": ("İşlem Türü", "Kontur/abonman/aktarma açıklaması", "Ham veri"),
    "town": ("İlçe", "Kayıtla ilişkili ilçe", "Konum"),
    "line_name": ("Hat Kodu", "Hattın kısa kodu", "Hat bilgisi"),
    "station_poi_desc_cd": ("İstasyon/Durak", "İstasyon veya durak açıklaması", "Konum"),
    "DATE_TIME": ("Tarih Saat", "Trafik ölçüm zamanı", "Zaman"),
    "LATITUDE": ("Enlem", "Trafik ölçüm konumu enlem", "Konum"),
    "LONGITUDE": ("Boylam", "Trafik ölçüm konumu boylam", "Konum"),
    "GEOHASH": ("Konum Hücresi", "Trafik ölçüm geohash hücresi", "Konum"),
    "MINIMUM_SPEED": ("Minimum Hız", "Konum-saat için minimum hız", "Trafik ölçümü"),
    "MAXIMUM_SPEED": ("Maksimum Hız", "Konum-saat için maksimum hız", "Trafik ölçümü"),
    "AVERAGE_SPEED": ("Ortalama Hız", "Konum-saat için ortalama hız", "Trafik ölçümü"),
    "NUMBER_OF_VEHICLES": ("Araç Sayısı", "Konum-saat için gözlenen araç sayısı", "Trafik yoğunluğu"),
    "Tarih": ("Tarih", "Kaydın ait olduğu gün", "Türetilmiş zaman alanı"),
    "Saat": ("Saat", "Kaydın ait olduğu saat", "Türetilmiş zaman alanı"),
    "Gün": ("Gün", "Kaydın haftanın hangi gününe ait olduğu", "Türetilmiş zaman alanı"),
    "Gün Tipi": ("Gün Tipi", "Hafta içi/hafta sonu ayrımı", "Türetilmiş zaman alanı"),
    "Zaman Dilimi": ("Zaman Dilimi", "Saatin operasyonel dönem karşılığı", "Türetilmiş zaman alanı"),
    "Analiz Dönemi": ("Analiz Dönemi", "Kaydın yıl-ay dönemi", "Türetilmiş zaman alanı"),
    "Ulaşım Türü": ("Ulaşım Türü", "Karar problemindeki toplu ulaşım sınıfı", "Türetilmiş sınıflandırma"),
    "Hat ve Güzergah": ("Hat ve Güzergah", "Hat kodu ile güzergah açıklamasının birlikte gösterimi", "Türetilmiş açıklama"),
    "Ücret Segmenti": ("Ücret Segmenti", "Bilet ürününün anlaşılır yolcu/ücret grubu", "Türetilmiş sınıflandırma"),
    "Yolcu/Geçiş Oranı": ("Yolcu/Geçiş Oranı", "Yolcu sayısının geçiş sayısına oranı", "Türetilmiş ölçüm"),
    "Yolcu Yoğunluk Seviyesi": ("Yolcu Yoğunluk Seviyesi", "Örneklem içindeki yolcu sayısı yoğunluk sınıfı", "Türetilmiş ölçüm"),
    "Kayıt Anlamı": ("Kayıt Anlamı", "Satırın düz dille neyi temsil ettiği", "Açıklama"),
    "Modelde Kullanım": ("Modelde Kullanım", "Karar destek modelinde bu kaydın nasıl yorumlanacağı", "Açıklama"),
    "TOPSIS Yorumu": ("TOPSIS Yorumu", "Fayda/maliyet yönüne dair kısa yorum", "Model"),
    "Veri Kalite Notu": ("Veri Kalite Notu", "Satır bazında dikkat edilmesi gereken veri durumu", "Kalite kontrol"),
    "Örneklem Notu": ("Örneklem Notu", "1000 satırlık örneğin kapsam uyarısı", "Kalite kontrol"),
    "Koordinat": ("Koordinat", "Enlem ve boylamın birlikte gösterimi", "Türetilmiş konum alanı"),
    "Hız Aralığı": ("Hız Aralığı", "Minimum ve maksimum hızın birlikte gösterimi", "Türetilmiş trafik ölçümü"),
    "Hız Farkı": ("Hız Farkı", "Maksimum hız ile minimum hız farkı", "Türetilmiş trafik ölçümü"),
    "Trafik Yoğunluk Seviyesi": ("Trafik Yoğunluk Seviyesi", "Örneklem içindeki araç sayısı yoğunluk sınıfı", "Türetilmiş trafik ölçümü"),
    "Hız Risk Seviyesi": ("Hız Risk Seviyesi", "Ortalama hıza göre akış/risk yorumu", "Türetilmiş trafik ölçümü"),
    "Akış Yorumu": ("Akış Yorumu", "Hız ve araç sayısını birlikte yorumlayan kısa açıklama", "Açıklama"),
    "package_id": ("Paket ID", "İBB veri paketi teknik kimliği", "Kaynak"),
    "package_title": ("Kaynak Paketi", "İBB veri paketi adı", "Kaynak"),
    "resource_name": ("Kaynak Dosya Adı", "İBB kaynak dosyasının adı", "Kaynak"),
    "format": ("Dosya Türü", "Kaynak dosya formatı", "Kaynak"),
    "size_bytes": ("Boyut (bayt)", "Kaynak dosya boyutu", "Kaynak"),
    "last_modified": ("Son Güncelleme", "İBB kaynağındaki son güncelleme zamanı", "Kaynak"),
    "license": ("Lisans", "Veri kullanım lisansı", "Kaynak"),
    "url": ("Bağlantı", "Resmi kaynak bağlantısı", "Kaynak"),
    "alan": ("Değişken", "Veri sözlüğündeki teknik alan adı", "Sözlük"),
    "aciklama": ("Açıklama", "Alan açıklaması", "Sözlük"),
    "topsis_yonu": ("TOPSIS Yönü", "Fayda veya maliyet kriteri olarak kullanım", "Model"),
}


def read_csv_safely(path: Path) -> tuple[pd.DataFrame, str]:
    """CSV dosyasini farkli encoding denemeleriyle oku."""
    last_error: Exception | None = None
    for encoding in ("utf-8-sig", "utf-8", "latin1"):
        try:
            return pd.read_csv(path, encoding=encoding, low_memory=False), encoding
        except UnicodeDecodeError as exc:
            last_error = exc
    raise RuntimeError(f"CSV okunamadı: {path}") from last_error


def load_inputs() -> dict[str, LoadedCsv]:
    if not SOURCE_DIR.exists():
        raise FileNotFoundError(f"CSV klasörü bulunamadı: {SOURCE_DIR}")

    loaded: dict[str, LoadedCsv] = {}
    for key, filename in CSV_FILES.items():
        path = SOURCE_DIR / filename
        if not path.exists():
            raise FileNotFoundError(f"Beklenen CSV bulunamadı: {path}")
        df, encoding = read_csv_safely(path)
        loaded[key] = LoadedCsv(key, filename, path, df, encoding)
    return loaded


def friendly_column(column: str) -> str:
    return COLUMN_METADATA.get(column, (column, "Kaynak dosyadaki alan", ""))[0]


def description_for(column: str) -> str:
    return COLUMN_METADATA.get(column, (column, "Kaynak dosyadaki alan", ""))[1]


def role_for(column: str) -> str:
    return COLUMN_METADATA.get(column, (column, "", "Kaynak alan"))[2]


def classify_public_transport(row: pd.Series) -> str:
    road_type = str(row.get("road_type", "")).strip().upper()
    line_code = str(row.get("line_name", "")).strip().upper()
    if road_type == "RAYLI":
        return "Raylı sistem / metro"
    if road_type in {"DENİZ", "DENIZ"}:
        return "Deniz ulaşımı"
    if road_type == "OTOYOL" and line_code in METROBUS_CODES:
        return "Metrobüs"
    if road_type == "OTOYOL":
        return "Otobüs"
    return "Diğer"


def level_from_quantiles(series: pd.Series, value: Any) -> str:
    numeric = pd.to_numeric(series, errors="coerce")
    current = pd.to_numeric(pd.Series([value]), errors="coerce").iloc[0]
    if pd.isna(current):
        return "Bilinmiyor"
    q33 = numeric.quantile(0.33)
    q66 = numeric.quantile(0.66)
    if current <= q33:
        return "Düşük"
    if current <= q66:
        return "Orta"
    return "Yüksek"


def traffic_risk(speed: Any) -> str:
    value = pd.to_numeric(pd.Series([speed]), errors="coerce").iloc[0]
    if pd.isna(value):
        return "Bilinmiyor"
    if value < 30:
        return "Yüksek risk / yavaş akış"
    if value < 50:
        return "Orta risk"
    return "Düşük risk / akıcı"


DAY_NAMES = {
    0: "Pazartesi",
    1: "Salı",
    2: "Çarşamba",
    3: "Perşembe",
    4: "Cuma",
    5: "Cumartesi",
    6: "Pazar",
}


def day_name(value: Any) -> str:
    timestamp = pd.to_datetime(value, errors="coerce")
    if pd.isna(timestamp):
        return "Bilinmiyor"
    return DAY_NAMES.get(int(timestamp.dayofweek), "Bilinmiyor")


def day_type(value: Any) -> str:
    timestamp = pd.to_datetime(value, errors="coerce")
    if pd.isna(timestamp):
        return "Bilinmiyor"
    return "Hafta sonu" if int(timestamp.dayofweek) >= 5 else "Hafta içi"


def time_bucket(hour: Any) -> str:
    value = pd.to_numeric(pd.Series([hour]), errors="coerce").iloc[0]
    if pd.isna(value):
        return "Bilinmiyor"
    hour_int = int(value)
    if 0 <= hour_int <= 5:
        return "Gece"
    if 6 <= hour_int <= 9:
        return "Sabah zirvesi"
    if 10 <= hour_int <= 15:
        return "Gündüz"
    if 16 <= hour_int <= 20:
        return "Akşam zirvesi"
    return "Geç akşam"


def period_label(value: Any) -> str:
    timestamp = pd.to_datetime(value, errors="coerce")
    if pd.isna(timestamp):
        return "Bilinmiyor"
    return timestamp.strftime("%Y-%m")


def fare_segment(product_kind: Any) -> str:
    text = str(product_kind or "").strip().upper()
    if not text or text == "NAN":
        return "Belirtilmemiş"
    if "UCRETSIZ" in text or "ÜCRETSIZ" in text or "ÜCRETSİZ" in text:
        return "Ücretsiz"
    if "INDIRIM" in text or "İNDİRİM" in text:
        return "İndirimli"
    if "TAM" in text:
        return "Tam ücretli"
    if "ABONMAN" in text:
        return "Abonman"
    return text.title()


def public_quality_note(row: pd.Series) -> str:
    notes = []
    if str(row.get("İstasyon/Durak", "")).strip() == "Belirtilmemiş":
        notes.append("durak/istasyon bilgisi yok")
    if str(row.get("İlçe", "")).strip() in {"", "nan", "NaN"}:
        notes.append("ilçe bilgisi yok")
    if str(row.get("Bilet Ürün Türü", "")).strip() in {"", "nan", "NaN"}:
        notes.append("bilet ürün türü yok")
    if not notes:
        return "Temel alanlar dolu"
    return "; ".join(notes)


def public_record_meaning(row: pd.Series) -> str:
    return (
        f"{row['Tarih']} {int(row['Saat']):02d}:00 saatinde {row['Hat ve Güzergah']} "
        f"kaydı; {row['İlçe']} ilçesinde {row['Yolcu Sayısı']} yolcu ve "
        f"{row['Geçiş Sayısı']} geçiş gösterir."
    )


def safe_ratio(numerator: Any, denominator: Any) -> float | None:
    top = numeric_value(numerator)
    bottom = numeric_value(denominator)
    if top is None or bottom in (None, 0):
        return None
    return round(top / bottom, 3)


def traffic_flow_comment(row: pd.Series) -> str:
    speed = numeric_value(row.get("Ortalama Hız"))
    vehicles = numeric_value(row.get("Araç Sayısı"))
    if speed is None or vehicles is None:
        return "Yorum için hız ve araç sayısı gerekir"
    if speed < 30 and vehicles >= 50:
        return "Yavaş akış ve yüksek araç yoğunluğu"
    if speed < 30:
        return "Yavaş akış"
    if vehicles >= 100:
        return "Yüksek araç gözlemi"
    if speed >= 50:
        return "Akıcı trafik"
    return "Orta düzey akış"


def traffic_record_meaning(row: pd.Series) -> str:
    return (
        f"{row['Tarih Saat']} zamanında {row['Konum Hücresi']} konum hücresinde "
        f"ortalama hız {row['Ortalama Hız']} km/saat, araç gözlemi {row['Araç Sayısı']}."
    )


def clean_public_transport(df: pd.DataFrame) -> pd.DataFrame:
    clean = df.copy()
    clean["Tarih"] = pd.to_datetime(clean["transition_date"], errors="coerce")
    clean["Saat"] = pd.to_numeric(clean["transition_hour"], errors="coerce").fillna(0).astype(int)
    clean["Gün"] = clean["Tarih"].apply(day_name)
    clean["Gün Tipi"] = clean["Tarih"].apply(day_type)
    clean["Zaman Dilimi"] = clean["Saat"].apply(time_bucket)
    clean["Analiz Dönemi"] = clean["Tarih"].apply(period_label)
    clean["Ulaşım Türü"] = clean.apply(classify_public_transport, axis=1)
    clean["Yolcu Yoğunluk Seviyesi"] = clean["number_of_passenger"].apply(
        lambda value: level_from_quantiles(clean["number_of_passenger"], value)
    )
    clean["İstasyon/Durak"] = clean["station_poi_desc_cd"].fillna("Belirtilmemiş")
    clean["İlçe"] = clean["town"].fillna("Belirtilmemiş")
    clean["Bilet Ürün Türü"] = clean["product_kind"].fillna("Belirtilmemiş")
    clean["Ücret Segmenti"] = clean["Bilet Ürün Türü"].apply(fare_segment)
    clean["Hat Kodu"] = clean["line_name"].fillna("Belirtilmemiş")
    clean["Hat Açıklaması"] = clean["line"].fillna("Belirtilmemiş")
    clean["Hat ve Güzergah"] = clean["Hat Kodu"].astype(str) + " - " + clean["Hat Açıklaması"].astype(str)
    clean["Yolcu/Geçiş Oranı"] = [
        safe_ratio(passenger, passage)
        for passenger, passage in zip(clean["number_of_passenger"], clean["number_of_passage"])
    ]

    output = pd.DataFrame(
        {
            "Tarih": clean["Tarih"].dt.date,
            "Saat": clean["Saat"],
            "Gün": clean["Gün"],
            "Gün Tipi": clean["Gün Tipi"],
            "Zaman Dilimi": clean["Zaman Dilimi"],
            "Analiz Dönemi": clean["Analiz Dönemi"],
            "Ulaşım Türü": clean["Ulaşım Türü"],
            "Ulaşım Türü ID": clean["transport_type_id"],
            "Ana Ulaşım Türü": clean["road_type"],
            "Hat Kodu": clean["Hat Kodu"],
            "Hat Açıklaması": clean["Hat Açıklaması"],
            "Hat ve Güzergah": clean["Hat ve Güzergah"],
            "İlçe": clean["İlçe"],
            "Aktarma Türü": clean["transfer_type"],
            "Bilet Ürün Türü": clean["Bilet Ürün Türü"],
            "Ücret Segmenti": clean["Ücret Segmenti"],
            "İşlem Türü": clean["transaction_type_desc"],
            "Geçiş Sayısı": clean["number_of_passage"],
            "Yolcu Sayısı": clean["number_of_passenger"],
            "Yolcu/Geçiş Oranı": clean["Yolcu/Geçiş Oranı"],
            "Yolcu Yoğunluk Seviyesi": clean["Yolcu Yoğunluk Seviyesi"],
            "İstasyon/Durak": clean["İstasyon/Durak"],
        }
    )
    output["Kayıt Anlamı"] = output.apply(public_record_meaning, axis=1)
    output["Modelde Kullanım"] = (
        "Talep/kullanım ve hat-ilçe erişilebilirliği için özetlenir; yoğunluk yorumunda maliyet kriterine dönüşebilir."
    )
    output["TOPSIS Yorumu"] = (
        "Yolcu/geçiş talebi yüksek değer olarak fayda, kalabalıklaşma yorumu yapıldığında maliyet göstergesi olabilir."
    )
    output["Veri Kalite Notu"] = output.apply(public_quality_note, axis=1)
    output["Örneklem Notu"] = "Ağustos 2024 dosyasının ilk 1000 satırı; nihai karşılaştırmada aylık özetler kullanılmalı."
    return output


def clean_traffic(df: pd.DataFrame) -> pd.DataFrame:
    clean = df.copy()
    clean["Tarih Saat"] = pd.to_datetime(clean["DATE_TIME"], errors="coerce")
    clean["Tarih"] = clean["Tarih Saat"].dt.date
    clean["Saat"] = clean["Tarih Saat"].dt.hour
    clean["Gün"] = clean["Tarih Saat"].apply(day_name)
    clean["Gün Tipi"] = clean["Tarih Saat"].apply(day_type)
    clean["Zaman Dilimi"] = clean["Saat"].apply(time_bucket)
    clean["Analiz Dönemi"] = clean["Tarih Saat"].apply(period_label)
    clean["Trafik Yoğunluk Seviyesi"] = clean["NUMBER_OF_VEHICLES"].apply(
        lambda value: level_from_quantiles(clean["NUMBER_OF_VEHICLES"], value)
    )
    clean["Hız Risk Seviyesi"] = clean["AVERAGE_SPEED"].apply(traffic_risk)
    clean["Koordinat"] = clean.apply(
        lambda row: f"{row['LATITUDE']:.6f}, {row['LONGITUDE']:.6f}",
        axis=1,
    )
    clean["Hız Aralığı"] = (
        clean["MINIMUM_SPEED"].astype(str) + "-" + clean["MAXIMUM_SPEED"].astype(str) + " km/saat"
    )
    clean["Hız Farkı"] = clean["MAXIMUM_SPEED"] - clean["MINIMUM_SPEED"]

    output = pd.DataFrame(
        {
            "Tarih Saat": clean["Tarih Saat"].dt.strftime("%Y-%m-%d %H:%M:%S"),
            "Tarih": clean["Tarih"],
            "Saat": clean["Saat"],
            "Gün": clean["Gün"],
            "Gün Tipi": clean["Gün Tipi"],
            "Zaman Dilimi": clean["Zaman Dilimi"],
            "Analiz Dönemi": clean["Analiz Dönemi"],
            "Enlem": clean["LATITUDE"],
            "Boylam": clean["LONGITUDE"],
            "Koordinat": clean["Koordinat"],
            "Konum Hücresi": clean["GEOHASH"],
            "Minimum Hız": clean["MINIMUM_SPEED"],
            "Maksimum Hız": clean["MAXIMUM_SPEED"],
            "Hız Aralığı": clean["Hız Aralığı"],
            "Hız Farkı": clean["Hız Farkı"],
            "Ortalama Hız": clean["AVERAGE_SPEED"],
            "Araç Sayısı": clean["NUMBER_OF_VEHICLES"],
            "Trafik Yoğunluk Seviyesi": clean["Trafik Yoğunluk Seviyesi"],
            "Hız Risk Seviyesi": clean["Hız Risk Seviyesi"],
        }
    )
    output["Akış Yorumu"] = output.apply(traffic_flow_comment, axis=1)
    output["Kayıt Anlamı"] = output.apply(traffic_record_meaning, axis=1)
    output["Modelde Kullanım"] = (
        "Ortalama hız fayda kriteri; araç sayısı ve yoğunluk ise trafik yükü/maliyet kriteri olarak özetlenir."
    )
    output["TOPSIS Yorumu"] = "Yüksek hız olumlu, yüksek araç yoğunluğu olumsuz yönde değerlendirilir."
    output["Veri Kalite Notu"] = "Temel hız, araç ve konum alanları dolu"
    output["Örneklem Notu"] = "Ocak 2025 trafik dosyasının ilk 1000 satırı; nihai karşılaştırmada aylık özetler kullanılmalı."
    return output


def numeric_value(value: Any) -> float | None:
    converted = pd.to_numeric(pd.Series([value]), errors="coerce").iloc[0]
    if pd.isna(converted):
        return None
    return float(converted)


def clean_decision_matrix(df: pd.DataFrame) -> pd.DataFrame:
    rows: list[dict[str, Any]] = []
    for _, row in df.iterrows():
        alternative = row["alternatif"]
        is_car = alternative == "Özel araç"
        days = numeric_value(row.get("gun_sayisi")) or 0

        if is_car:
            total_vehicle = numeric_value(row.get("toplam_arac_gozlemi"))
            usage = round(total_vehicle / days, 2) if total_vehicle and days else None
            usage_unit = "araç gözlemi/gün"
            access = row.get("benzersiz_geohash_sayisi")
            access_unit = "konum hücresi"
            density = row.get("arac_gozlemi_geohash_saat")
            density_unit = "araç/geohash-saat"
            speed = row.get("ortalama_hiz_km_saat")
            evidence = "Trafik yoğunluğu ölçümü"
        else:
            usage = row.get("ortalama_gunluk_yolcu")
            usage_unit = "yolcu/gün"
            access = row.get("benzersiz_hat_sayisi")
            access_unit = "hat sayısı"
            density = row.get("konfor_proxy_yolcu_hat_saat")
            density_unit = "yolcu/hat-saat"
            speed = None
            evidence = "İstanbulkart toplu ulaşım geçiş/yolcu ölçümü"

        rows.append(
            {
                "Alternatif": alternative,
                "Veri Dönemi": row.get("donem"),
                "Gün Sayısı": row.get("gun_sayisi"),
                "Veri Kaynağı": row.get("veri_kaynagi"),
                "Verinin Temsil Ettiği Şey": evidence,
                "Kayıt Sayısı": row.get("kayit_sayisi"),
                "Talep / Kullanım": usage,
                "Talep Birimi": usage_unit,
                "Erişim / Kapsama": access,
                "Erişim Birimi": access_unit,
                "Yoğunluk / Konfor Yükü": density,
                "Yoğunluk Birimi": density_unit,
                "Ortalama Hız (km/saat)": speed if pd.notna(speed) else "Toplu taşıma için GTFS/güzergah süresi eklenmeli",
                "Maliyet Durumu": "Güncel maliyet verisi eklenmeli",
                "Çevresel Etki Durumu": "Emisyon katsayısı eklenmeli",
                "TOPSIS Yön Notu": "Talep ve erişim fayda; yoğunluk, maliyet ve çevresel etki maliyet kriteridir.",
            }
        )
    return pd.DataFrame(rows)


def clean_sources(df: pd.DataFrame) -> pd.DataFrame:
    clean = df.copy()
    clean["Boyut (MB)"] = (pd.to_numeric(clean["size_bytes"], errors="coerce") / 1024 / 1024).round(2)
    clean["Son Güncelleme"] = pd.to_datetime(clean["last_modified"], errors="coerce")
    return pd.DataFrame(
        {
            "Kaynak Paketi": clean["package_title"],
            "Paket ID": clean["package_id"],
            "Kaynak Dosya Adı": clean["resource_name"],
            "Dosya Türü": clean["format"],
            "Boyut (MB)": clean["Boyut (MB)"],
            "Son Güncelleme": clean["Son Güncelleme"],
            "Lisans": clean["license"],
            "Bağlantı": clean["url"],
        }
    )


def clean_old_dictionary(df: pd.DataFrame) -> pd.DataFrame:
    return pd.DataFrame(
        {
            "Değişken": df["alan"],
            "Açıklama": df["aciklama"],
            "TOPSIS Yönü": df["topsis_yonu"],
        }
    )


def build_data_dictionary(
    loaded: dict[str, LoadedCsv],
    cleaned: dict[str, pd.DataFrame] | None = None,
) -> pd.DataFrame:
    records: list[dict[str, Any]] = []
    for item in loaded.values():
        for column in item.dataframe.columns:
            sample = item.dataframe[column].dropna()
            records.append(
                {
                    "Kolon Adı": friendly_column(column),
                    "Orijinal Kolon Adı": column,
                    "Açıklama": description_for(column),
                    "Veri Tipi": str(item.dataframe[column].dtype),
                    "Örnek Değer": "" if sample.empty else str(sample.iloc[0])[:120],
                    "Hangi Dosyada Geçtiği": item.filename,
                    "Rol": role_for(column),
                }
            )
    if cleaned:
        cleaned_filenames = {
            "karar_matrisi": "cleaned_data/karar_matrisi_temiz.csv",
            "kaynaklar": "cleaned_data/kaynaklar_temiz.csv",
            "toplu_ulasim": "cleaned_data/toplu_ulasim_ornek_temiz.csv",
            "trafik_yogunluk": "cleaned_data/trafik_yogunluk_ornek_temiz.csv",
            "veri_sozlugu": "cleaned_data/veri_sozlugu_temiz.csv",
        }
        for key, df in cleaned.items():
            for column in df.columns:
                sample = df[column].dropna()
                records.append(
                    {
                        "Kolon Adı": friendly_column(column),
                        "Orijinal Kolon Adı": column,
                        "Açıklama": description_for(column),
                        "Veri Tipi": str(df[column].dtype),
                        "Örnek Değer": "" if sample.empty else str(sample.iloc[0])[:120],
                        "Hangi Dosyada Geçtiği": cleaned_filenames.get(key, f"cleaned_data/{key}.csv"),
                        "Rol": role_for(column),
                    }
                )
    return pd.DataFrame(records)


def quality_summary(loaded: dict[str, LoadedCsv]) -> pd.DataFrame:
    records: list[dict[str, Any]] = []
    for item in loaded.values():
        df = item.dataframe
        total_cells = max(df.shape[0] * df.shape[1], 1)
        missing = int(df.isna().sum().sum())
        duplicate_rows = int(df.duplicated().sum())
        numeric_cols = len(df.select_dtypes(include="number").columns)
        text_cols = len(df.select_dtypes(exclude="number").columns)
        records.append(
            {
                "Dosya": item.filename,
                "Satır Sayısı": len(df),
                "Kolon Sayısı": len(df.columns),
                "Eksik Değer Sayısı": missing,
                "Eksik Veri Oranı": round(missing / total_cells, 4),
                "Tekrarlı Kayıt Sayısı": duplicate_rows,
                "Sayısal Kolon Sayısı": numeric_cols,
                "Metin/Tarih Kolon Sayısı": text_cols,
                "Encoding": item.encoding,
                "Veri Tipi Notu": detect_type_issues(item),
            }
        )
    return pd.DataFrame(records)


def detect_type_issues(item: LoadedCsv) -> str:
    expected_numeric = {
        "kayit_sayisi",
        "toplam_gecis",
        "toplam_yolcu",
        "toplam_arac_gozlemi",
        "ortalama_hiz_km_saat",
        "benzersiz_hat_sayisi",
        "benzersiz_ilce_sayisi",
        "gun_sayisi",
        "aktif_saat_sayisi",
        "transition_hour",
        "transport_type_id",
        "number_of_passage",
        "number_of_passenger",
        "LATITUDE",
        "LONGITUDE",
        "MINIMUM_SPEED",
        "MAXIMUM_SPEED",
        "AVERAGE_SPEED",
        "NUMBER_OF_VEHICLES",
        "size_bytes",
    }
    issues = []
    for column in item.dataframe.columns:
        if column in expected_numeric:
            converted = pd.to_numeric(item.dataframe[column], errors="coerce")
            bad_count = int(converted.isna().sum() - item.dataframe[column].isna().sum())
            if bad_count > 0:
                issues.append(f"{column}: {bad_count} sayısal olmayan değer")
    return "Uyumsuzluk yok" if not issues else "; ".join(issues)


def write_clean_csvs(cleaned: dict[str, pd.DataFrame]) -> None:
    CLEAN_DIR.mkdir(exist_ok=True)
    mapping = {
        "karar_matrisi": "karar_matrisi_temiz.csv",
        "kaynaklar": "kaynaklar_temiz.csv",
        "toplu_ulasim": "toplu_ulasim_ornek_temiz.csv",
        "trafik_yogunluk": "trafik_yogunluk_ornek_temiz.csv",
        "veri_sozlugu": "veri_sozlugu_temiz.csv",
    }
    for key, filename in mapping.items():
        cleaned[key].to_csv(CLEAN_DIR / filename, index=False, encoding="utf-8-sig")


def safe_cell_value(value: Any) -> Any:
    if pd.isna(value):
        return None
    if hasattr(value, "to_pydatetime"):
        return value.to_pydatetime()
    return value


def add_title(ws, title: str, subtitle: str | None = None) -> int:
    ws["A1"] = title
    ws["A1"].font = Font(size=18, bold=True, color="1F4E78")
    if subtitle:
        ws["A2"] = subtitle
        ws["A2"].font = Font(size=11, italic=True, color="666666")
        ws["A2"].alignment = Alignment(wrap_text=True)
        return 4
    return 3


def table_name(base: str, index: int) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9_]", "_", base)
    return f"{cleaned[:20]}_{index}"


def write_table(
    ws,
    df: pd.DataFrame,
    start_row: int,
    start_col: int = 1,
    title: str | None = None,
    add_excel_table: bool = True,
    table_index: int = 1,
) -> tuple[int, int]:
    if title:
        end_col = start_col + max(len(df.columns), 1) - 1
        ws.merge_cells(start_row=start_row, start_column=start_col, end_row=start_row, end_column=end_col)
        cell = ws.cell(start_row, start_col, title)
        cell.fill = SECTION_FILL
        cell.font = Font(bold=True, color="1F4E78")
        cell.alignment = Alignment(wrap_text=True)
        start_row += 1

    header_row = start_row
    for col_offset, column in enumerate(df.columns):
        cell = ws.cell(header_row, start_col + col_offset, column)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.border = THIN_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row_offset, (_, row) in enumerate(df.iterrows(), start=1):
        for col_offset, value in enumerate(row):
            cell = ws.cell(header_row + row_offset, start_col + col_offset, safe_cell_value(value))
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    end_row = header_row + len(df)
    end_col = start_col + len(df.columns) - 1
    if len(df) > 0:
        ws.auto_filter.ref = f"{get_column_letter(start_col)}{header_row}:{get_column_letter(end_col)}{end_row}"
    if add_excel_table and len(df) > 0:
        ref = f"{get_column_letter(start_col)}{header_row}:{get_column_letter(end_col)}{end_row}"
        tab = Table(displayName=table_name(ws.title, table_index), ref=ref)
        style = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True, showColumnStripes=False)
        tab.tableStyleInfo = style
        ws.add_table(tab)
    return header_row, end_row


def autosize_and_common_style(ws, freeze_cell: str | None = "A2") -> None:
    if freeze_cell:
        ws.freeze_panes = freeze_cell
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        width = 12
        for cell in ws[letter]:
            if cell.value is not None:
                width = max(width, min(len(str(cell.value)) + 2, 55))
        ws.column_dimensions[letter].width = width
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)


def highlight_headers(ws, header_row: int, important_headers: set[str]) -> None:
    for cell in ws[header_row]:
        if cell.value in important_headers:
            cell.fill = IMPORTANT_FILL
            cell.font = Font(bold=True, color="7F6000")


def add_color_scale(ws, header_row: int, header_name: str, start_row: int, end_row: int) -> None:
    col = None
    for cell in ws[header_row]:
        if cell.value == header_name:
            col = cell.column
            break
    if not col or end_row <= start_row:
        return
    letter = get_column_letter(col)
    ws.conditional_formatting.add(
        f"{letter}{start_row}:{letter}{end_row}",
        ColorScaleRule(
            start_type="min",
            start_color="F8696B",
            mid_type="percentile",
            mid_value=50,
            mid_color="FFEB84",
            end_type="max",
            end_color="63BE7B",
        ),
    )


def build_dashboard_frames(
    loaded: dict[str, LoadedCsv],
    cleaned: dict[str, pd.DataFrame],
    quality: pd.DataFrame,
) -> dict[str, pd.DataFrame]:
    file_summary = quality[
        [
            "Dosya",
            "Satır Sayısı",
            "Kolon Sayısı",
            "Eksik Değer Sayısı",
            "Eksik Veri Oranı",
            "Tekrarlı Kayıt Sayısı",
        ]
    ].copy()

    traffic = cleaned["trafik_yogunluk"]
    toplu = cleaned["toplu_ulasim"]
    karar = cleaned["karar_matrisi"]

    traffic_distribution = (
        traffic["Trafik Yoğunluk Seviyesi"]
        .value_counts()
        .rename_axis("Trafik Yoğunluk Seviyesi")
        .reset_index(name="Kayıt Sayısı")
    )
    public_distribution = (
        toplu["Ulaşım Türü"].value_counts().rename_axis("Ulaşım Türü").reset_index(name="Kayıt Sayısı")
    )
    decision_usage = karar[["Alternatif", "Talep / Kullanım", "Talep Birimi"]].copy()

    summary_cards = pd.DataFrame(
        [
            ["CSV dosyası", len(loaded), "Ham dosyalar korunuyor"],
            ["Toplam kayıt", sum(len(item.dataframe) for item in loaded.values()), "Tüm CSV satır toplamı"],
            ["Temiz çıktı dosyası", len(cleaned), "cleaned_data klasörü"],
            ["Excel sayfası", 10, "README + analiz ve örneklem özetleri"],
            ["Genel eksik veri oranı", round(quality["Eksik Değer Sayısı"].sum() / max(sum(len(item.dataframe) * len(item.dataframe.columns) for item in loaded.values()), 1), 4), "Tüm hücreler üzerinden"],
        ],
        columns=["Gösterge", "Değer", "Açıklama"],
    )
    return {
        "summary_cards": summary_cards,
        "file_summary": file_summary,
        "traffic_distribution": traffic_distribution,
        "public_distribution": public_distribution,
        "decision_usage": decision_usage,
    }


def build_public_transport_summary_frames(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    sample_context = pd.DataFrame(
        [
            ["Örnek kapsamı", f"{len(df):,} satır", "Ağustos 2024 toplu ulaşım CSV dosyasının ilk 1000 satırı."],
            ["Tarih aralığı", f"{df['Tarih'].min()} - {df['Tarih'].max()}", "Örnek dosyada görülen tarih aralığı."],
            ["Saatler", ", ".join(map(str, sorted(df["Saat"].dropna().unique()))), "Örnek dosyada görülen saatler."],
            ["Kullanım uyarısı", "Örneklem", "Nihai AHP/TOPSIS karşılaştırmasında tüm ay özetleri esas alınmalıdır."],
        ],
        columns=["Başlık", "Değer", "Yorum"],
    )

    mode_summary = (
        df.groupby("Ulaşım Türü", dropna=False)
        .agg(
            **{
                "Kayıt Sayısı": ("Ulaşım Türü", "size"),
                "Toplam Geçiş": ("Geçiş Sayısı", "sum"),
                "Toplam Yolcu": ("Yolcu Sayısı", "sum"),
                "Ortalama Yolcu/Kayıt": ("Yolcu Sayısı", "mean"),
                "Hat Sayısı": ("Hat Kodu", "nunique"),
                "İlçe Sayısı": ("İlçe", "nunique"),
            }
        )
        .reset_index()
    )
    mode_summary["Ortalama Yolcu/Kayıt"] = mode_summary["Ortalama Yolcu/Kayıt"].round(2)

    density_distribution = (
        df.groupby(["Ulaşım Türü", "Yolcu Yoğunluk Seviyesi"], dropna=False)
        .size()
        .reset_index(name="Kayıt Sayısı")
        .sort_values(["Ulaşım Türü", "Yolcu Yoğunluk Seviyesi"])
    )

    fare_summary = (
        df.groupby("Ücret Segmenti", dropna=False)
        .agg(
            **{
                "Kayıt Sayısı": ("Ücret Segmenti", "size"),
                "Toplam Yolcu": ("Yolcu Sayısı", "sum"),
                "Ortalama Yolcu/Kayıt": ("Yolcu Sayısı", "mean"),
            }
        )
        .reset_index()
        .sort_values("Toplam Yolcu", ascending=False)
    )
    fare_summary["Ortalama Yolcu/Kayıt"] = fare_summary["Ortalama Yolcu/Kayıt"].round(2)

    top_routes = (
        df.groupby(["Ulaşım Türü", "Hat Kodu", "Hat Açıklaması"], dropna=False)
        .agg(
            **{
                "Kayıt Sayısı": ("Hat Kodu", "size"),
                "Toplam Yolcu": ("Yolcu Sayısı", "sum"),
                "Toplam Geçiş": ("Geçiş Sayısı", "sum"),
                "İlçe Sayısı": ("İlçe", "nunique"),
            }
        )
        .reset_index()
        .sort_values("Toplam Yolcu", ascending=False)
        .head(15)
    )

    return {
        "sample_context": sample_context,
        "mode_summary": mode_summary,
        "density_distribution": density_distribution,
        "fare_summary": fare_summary,
        "top_routes": top_routes,
    }


def build_traffic_summary_frames(df: pd.DataFrame) -> dict[str, pd.DataFrame]:
    sample_context = pd.DataFrame(
        [
            ["Örnek kapsamı", f"{len(df):,} satır", "Ocak 2025 trafik yoğunluğu CSV dosyasının ilk 1000 satırı."],
            ["Tarih-saat aralığı", f"{df['Tarih Saat'].min()} - {df['Tarih Saat'].max()}", "Örnek dosyada görülen zaman aralığı."],
            ["Konum hücresi", f"{df['Konum Hücresi'].nunique():,}", "İlk 1000 satırdaki farklı geohash sayısı."],
            ["Kullanım uyarısı", "Örneklem", "Nihai AHP/TOPSIS karşılaştırmasında tüm ay özetleri esas alınmalıdır."],
        ],
        columns=["Başlık", "Değer", "Yorum"],
    )

    risk_summary = (
        df.groupby("Hız Risk Seviyesi", dropna=False)
        .agg(
            **{
                "Kayıt Sayısı": ("Hız Risk Seviyesi", "size"),
                "Ortalama Hız": ("Ortalama Hız", "mean"),
                "Toplam Araç Sayısı": ("Araç Sayısı", "sum"),
                "Ortalama Araç/Konum": ("Araç Sayısı", "mean"),
            }
        )
        .reset_index()
        .sort_values("Kayıt Sayısı", ascending=False)
    )
    risk_summary["Ortalama Hız"] = risk_summary["Ortalama Hız"].round(2)
    risk_summary["Ortalama Araç/Konum"] = risk_summary["Ortalama Araç/Konum"].round(2)

    density_summary = (
        df.groupby("Trafik Yoğunluk Seviyesi", dropna=False)
        .agg(
            **{
                "Kayıt Sayısı": ("Trafik Yoğunluk Seviyesi", "size"),
                "Ortalama Araç Sayısı": ("Araç Sayısı", "mean"),
                "Ortalama Hız": ("Ortalama Hız", "mean"),
                "Ortalama Hız Farkı": ("Hız Farkı", "mean"),
            }
        )
        .reset_index()
        .sort_values("Kayıt Sayısı", ascending=False)
    )
    for column in ["Ortalama Araç Sayısı", "Ortalama Hız", "Ortalama Hız Farkı"]:
        density_summary[column] = density_summary[column].round(2)

    slowest_locations = (
        df[
            [
                "Tarih Saat",
                "Konum Hücresi",
                "Koordinat",
                "Ortalama Hız",
                "Araç Sayısı",
                "Hız Risk Seviyesi",
                "Akış Yorumu",
            ]
        ]
        .sort_values(["Ortalama Hız", "Araç Sayısı"], ascending=[True, False])
        .head(15)
    )

    busiest_locations = (
        df[
            [
                "Tarih Saat",
                "Konum Hücresi",
                "Koordinat",
                "Ortalama Hız",
                "Araç Sayısı",
                "Trafik Yoğunluk Seviyesi",
                "Akış Yorumu",
            ]
        ]
        .sort_values(["Araç Sayısı", "Ortalama Hız"], ascending=[False, True])
        .head(15)
    )

    return {
        "sample_context": sample_context,
        "risk_summary": risk_summary,
        "density_summary": density_summary,
        "slowest_locations": slowest_locations,
        "busiest_locations": busiest_locations,
    }


def build_readme_frames() -> dict[str, pd.DataFrame]:
    overview = pd.DataFrame(
        [
            ["Veri setinin konusu", "İstanbul ulaşım türleri için karar destek sistemi veri paketi."],
            ["Karar problemi", "Metro/raylı sistem, metrobüs, otobüs, deniz ulaşımı ve özel araç alternatiflerini karşılaştırmak."],
            ["Yöntemle ilişkisi", "AHP kriter ağırlıklarını, TOPSIS ise alternatif sıralamasını kullanacak. Bu dosya 1. adım veri altyapısıdır."],
            ["Ana kaynak", "İBB Açık Veri Portalı."],
            ["Neden anlamlı?", "Ham veriler korunur, temiz versiyonlar üretilir, veri sözlüğü ve kalite kontrol ile açıklanabilir hale getirilir."],
        ],
        columns=["Başlık", "Açıklama"],
    )
    file_roles = pd.DataFrame(
        [
            ["karar_matrisi_olcumler.csv", "Ulaşım türleri bazında özet ölçümler", "Karar_Matrisi sayfasının temel girdisi"],
            ["kaynaklar.csv", "İBB veri paketleri ve kaynak URL'leri", "Kaynak doğrulama ve atıf"],
            ["ornek_toplu_ulasim_202408_ilk_1000_satir.csv", "Toplu ulaşım ham veri örneği", "Yolcu, geçiş, hat ve tür analizi"],
            ["ornek_trafik_yogunluk_202501_ilk_1000_satir.csv", "Trafik yoğunluğu ham veri örneği", "Hız, araç sayısı ve trafik riski analizi"],
            ["veri_sozlugu.csv", "Ön veri sözlüğü", "Kolon açıklamalarını genişletmek için başlangıç noktası"],
        ],
        columns=["Dosya", "Ne temsil ediyor?", "Projede rolü"],
    )
    sources = pd.DataFrame(
        [
            ["Hourly Public Transport Data Set", "Toplu ulaşım yolcu/geçiş verileri", "https://data.ibb.gov.tr/en/dataset/hourly-public-transport-data-set"],
            ["Hourly Traffic Density Data Set", "Trafik hızı ve araç yoğunluğu", "https://data.ibb.gov.tr/en/dataset/hourly-traffic-density-data-set"],
            ["Public Transportation Ticket Prices", "Maliyet kriteri için destek kaynak", "https://data.ibb.gov.tr/en/dataset/toplu-tasima-bilet-fiyatlari"],
            ["Public Transport GTFS Data", "Hat/durak/süre bilgisi için destek kaynak", "https://data.ibb.gov.tr/en/dataset/public-transport-gtfs-data"],
        ],
        columns=["Kaynak", "Kullanım amacı", "Bağlantı"],
    )
    return {"overview": overview, "file_roles": file_roles, "sources": sources}


def write_workbook(
    loaded: dict[str, LoadedCsv],
    cleaned: dict[str, pd.DataFrame],
    dictionary: pd.DataFrame,
    quality: pd.DataFrame,
) -> None:
    wb = Workbook()
    wb.remove(wb.active)

    # README
    ws = wb.create_sheet("README")
    row = add_title(ws, "İstanbul Ulaşım Veri Paketi", "Profesyonel, açıklanabilir ve karar destek sistemine hazır veri paketi.")
    readme_frames = build_readme_frames()
    _, end = write_table(ws, readme_frames["overview"], row, title="Genel Resim", table_index=1)
    _, end = write_table(ws, readme_frames["file_roles"], end + 3, title="Dosyaların Projedeki Rolü", table_index=2)
    write_table(ws, readme_frames["sources"], end + 3, title="Resmi Veri Kaynakları", table_index=3)
    autosize_and_common_style(ws, "A4")

    # Veri Sozlugu
    ws = wb.create_sheet("Veri_Sozlugu")
    row = add_title(ws, "Veri Sözlüğü", "Kolonların Türkçe karşılığı, anlamı, veri tipi, örnek değeri ve geçtiği dosya.")
    header, end = write_table(ws, dictionary, row, title="Kolon Açıklamaları", table_index=4)
    autosize_and_common_style(ws, f"A{header + 1}")

    # Toplu Ulasim Ozet
    ws = wb.create_sheet("Toplu_Ulasim_Ozet")
    row = add_title(ws, "Toplu Ulaşım Özet", "İlk 1000 satırlık toplu ulaşım örneğinin karar destek bağlamında okunabilir özeti.")
    public_frames = build_public_transport_summary_frames(cleaned["toplu_ulasim"])
    _, end = write_table(ws, public_frames["sample_context"], row, title="Örneklem Bağlamı", table_index=5)
    header, end = write_table(ws, public_frames["mode_summary"], end + 3, title="Ulaşım Türü Bazlı Özet", table_index=6)
    highlight_headers(ws, header, {"Ulaşım Türü", "Toplam Yolcu", "Toplam Geçiş", "Hat Sayısı", "İlçe Sayısı"})
    add_color_scale(ws, header, "Toplam Yolcu", header + 1, end)
    density_header, density_end = write_table(ws, public_frames["density_distribution"], row, 9, "Yolcu Yoğunluk Dağılımı", table_index=7)
    add_color_scale(ws, density_header, "Kayıt Sayısı", density_header + 1, density_end)
    fare_header, fare_end = write_table(ws, public_frames["fare_summary"], density_end + 3, 9, "Ücret Segmenti Özeti", table_index=8)
    add_color_scale(ws, fare_header, "Toplam Yolcu", fare_header + 1, fare_end)
    route_header, route_end = write_table(ws, public_frames["top_routes"], end + 3, title="En Yoğun Hatlar", table_index=9)
    highlight_headers(ws, route_header, {"Ulaşım Türü", "Hat Kodu", "Toplam Yolcu", "Toplam Geçiş"})
    add_color_scale(ws, route_header, "Toplam Yolcu", route_header + 1, route_end)
    autosize_and_common_style(ws, "A4")

    # Toplu Ulasim
    ws = wb.create_sheet("Toplu_Ulasim_Ornek")
    row = add_title(ws, "Toplu Ulaşım Örneği", "Ağustos 2024 İBB toplu ulaşım örneğinin açıklama, kalite notu ve model yorumu eklenmiş hali.")
    header, end = write_table(ws, cleaned["toplu_ulasim"], row, title="Anlamlandırılmış Toplu Ulaşım Kayıtları", table_index=10)
    highlight_headers(ws, header, {"Tarih", "Saat", "Zaman Dilimi", "Ulaşım Türü", "Hat Kodu", "Yolcu Sayısı", "Yolcu Yoğunluk Seviyesi", "Kayıt Anlamı", "Modelde Kullanım"})
    add_color_scale(ws, header, "Yolcu Sayısı", header + 1, end)
    autosize_and_common_style(ws, f"A{header + 1}")

    # Trafik Ozet
    ws = wb.create_sheet("Trafik_Yogunluk_Ozet")
    row = add_title(ws, "Trafik Yoğunluğu Özet", "İlk 1000 satırlık trafik örneğinin hız, araç yoğunluğu ve risk açısından okunabilir özeti.")
    traffic_frames = build_traffic_summary_frames(cleaned["trafik_yogunluk"])
    _, end = write_table(ws, traffic_frames["sample_context"], row, title="Örneklem Bağlamı", table_index=11)
    risk_header, risk_end = write_table(ws, traffic_frames["risk_summary"], end + 3, title="Hız Risk Özeti", table_index=12)
    highlight_headers(ws, risk_header, {"Hız Risk Seviyesi", "Kayıt Sayısı", "Ortalama Hız", "Toplam Araç Sayısı"})
    add_color_scale(ws, risk_header, "Ortalama Hız", risk_header + 1, risk_end)
    density_header, density_end = write_table(ws, traffic_frames["density_summary"], row, 8, "Trafik Yoğunluğu Özeti", table_index=13)
    add_color_scale(ws, density_header, "Ortalama Araç Sayısı", density_header + 1, density_end)
    slow_header, slow_end = write_table(ws, traffic_frames["slowest_locations"], risk_end + 3, title="En Yavaş Konumlar", table_index=14)
    highlight_headers(ws, slow_header, {"Konum Hücresi", "Ortalama Hız", "Araç Sayısı", "Hız Risk Seviyesi", "Akış Yorumu"})
    busy_header, busy_end = write_table(ws, traffic_frames["busiest_locations"], density_end + 3, 8, "En Yoğun Konumlar", table_index=15)
    highlight_headers(ws, busy_header, {"Konum Hücresi", "Ortalama Hız", "Araç Sayısı", "Trafik Yoğunluk Seviyesi", "Akış Yorumu"})
    add_color_scale(ws, slow_header, "Ortalama Hız", slow_header + 1, slow_end)
    add_color_scale(ws, busy_header, "Araç Sayısı", busy_header + 1, busy_end)
    autosize_and_common_style(ws, "A4")

    # Trafik
    ws = wb.create_sheet("Trafik_Yogunluk_Ornek")
    row = add_title(ws, "Trafik Yoğunluğu Örneği", "Ocak 2025 trafik yoğunluğu verisinin açıklama, kalite notu ve model yorumu eklenmiş hali.")
    header, end = write_table(ws, cleaned["trafik_yogunluk"], row, title="Anlamlandırılmış Trafik Yoğunluğu Kayıtları", table_index=16)
    highlight_headers(ws, header, {"Tarih Saat", "Saat", "Zaman Dilimi", "Konum Hücresi", "Ortalama Hız", "Araç Sayısı", "Trafik Yoğunluk Seviyesi", "Hız Risk Seviyesi", "Akış Yorumu", "Kayıt Anlamı", "Modelde Kullanım"})
    add_color_scale(ws, header, "Ortalama Hız", header + 1, end)
    add_color_scale(ws, header, "Araç Sayısı", header + 1, end)
    autosize_and_common_style(ws, f"A{header + 1}")

    # Karar Matrisi
    ws = wb.create_sheet("Karar_Matrisi")
    row = add_title(ws, "Karar Matrisi", "AHP/TOPSIS için kullanılabilecek alternatifler, ölçümler ve tamamlanması gereken kriterler.")
    criteria = pd.DataFrame(
        [
            ["Talep / Kullanım", "Fayda veya yoğunluk yorumu", "Veri hazır", "AHP ile belirlenecek"],
            ["Erişim / Kapsama", "Fayda", "Veri hazır", "AHP ile belirlenecek"],
            ["Yoğunluk / Konfor Yükü", "Maliyet; düşük daha iyi", "Veri hazır", "AHP ile belirlenecek"],
            ["Hız / Seyahat Süresi", "Fayda/hız veya maliyet/süre", "Özel araç hazır; toplu taşıma için GTFS gerekir", "AHP ile belirlenecek"],
            ["Maliyet", "Maliyet; düşük daha iyi", "Güncel maliyet verisi gerekir", "AHP ile belirlenecek"],
            ["Çevresel Etki", "Maliyet; düşük daha iyi", "Emisyon katsayısı gerekir", "AHP ile belirlenecek"],
        ],
        columns=["Ölçüt", "TOPSIS Yönü", "Veri Durumu", "Ağırlık"],
    )
    _, end = write_table(ws, criteria, row, title="Ölçütler ve Model Mantığı", table_index=7)
    header, end = write_table(ws, cleaned["karar_matrisi"], end + 3, title="Alternatif Bazlı Karar Matrisi", table_index=8)
    highlight_headers(ws, header, {"Alternatif", "Talep / Kullanım", "Erişim / Kapsama", "Yoğunluk / Konfor Yükü", "Ortalama Hız (km/saat)", "Maliyet Durumu", "Çevresel Etki Durumu"})
    autosize_and_common_style(ws, f"A{header + 1}")

    # Kaynaklar
    ws = wb.create_sheet("Kaynaklar")
    row = add_title(ws, "Kaynaklar", "İBB Açık Veri kaynakları, dosya türleri, güncelleme bilgileri ve bağlantılar.")
    header, end = write_table(ws, cleaned["kaynaklar"], row, title="Resmi Kaynak Kataloğu", table_index=9)
    highlight_headers(ws, header, {"Kaynak Paketi", "Kaynak Dosya Adı", "Dosya Türü", "Son Güncelleme", "Bağlantı"})
    autosize_and_common_style(ws, f"A{header + 1}")

    # Ozet Dashboard
    ws = wb.create_sheet("Ozet_Dashboard")
    row = add_title(ws, "Özet Dashboard", "Dosya kapsamı, kalite metrikleri, dağılımlar ve karar matrisi özetleri.")
    dashboard = build_dashboard_frames(loaded, cleaned, quality)
    _, end_a = write_table(ws, dashboard["summary_cards"], row, 1, "Ana Göstergeler", table_index=10)
    _, end_b = write_table(ws, dashboard["file_summary"], end_a + 3, 1, "Dosya Bazlı Kalite Özeti", table_index=11)
    traffic_header, traffic_end = write_table(ws, dashboard["traffic_distribution"], row, 8, "Trafik Yoğunluğu Dağılımı", table_index=12)
    public_header, public_end = write_table(ws, dashboard["public_distribution"], traffic_end + 3, 8, "Toplu Ulaşım Kayıt Dağılımı", table_index=13)
    usage_header, usage_end = write_table(ws, dashboard["decision_usage"], public_end + 3, 8, "Karar Matrisi Talep/Kullanım Özeti", table_index=14)

    bar = BarChart()
    bar.title = "Dosya Bazlı Satır Sayısı"
    bar.y_axis.title = "Satır"
    bar.x_axis.title = "Dosya"
    data = Reference(ws, min_col=2, min_row=end_a + 4, max_row=end_b)
    cats = Reference(ws, min_col=1, min_row=end_a + 5, max_row=end_b)
    bar.add_data(data, titles_from_data=True)
    bar.set_categories(cats)
    bar.height = 7
    bar.width = 14
    ws.add_chart(bar, "A18")

    pie = PieChart()
    pie.title = "Trafik Yoğunluk Seviyesi"
    data = Reference(ws, min_col=9, min_row=traffic_header, max_row=traffic_end)
    labels = Reference(ws, min_col=8, min_row=traffic_header + 1, max_row=traffic_end)
    pie.add_data(data, titles_from_data=True)
    pie.set_categories(labels)
    pie.height = 7
    pie.width = 10
    ws.add_chart(pie, "H18")

    public_bar = BarChart()
    public_bar.title = "Toplu Ulaşım Türü Dağılımı"
    data = Reference(ws, min_col=9, min_row=public_header, max_row=public_end)
    cats = Reference(ws, min_col=8, min_row=public_header + 1, max_row=public_end)
    public_bar.add_data(data, titles_from_data=True)
    public_bar.set_categories(cats)
    public_bar.height = 7
    public_bar.width = 12
    ws.add_chart(public_bar, "H33")
    autosize_and_common_style(ws, None)

    # Kalite Kontrol
    ws = wb.create_sheet("Kalite_Kontrol")
    row = add_title(ws, "Kalite Kontrol", "Satır/kolon sayısı, eksik değer, tekrar ve veri tipi kontrolleri.")
    header, end = write_table(ws, quality, row, title="Dosya Bazlı Kontrol Sonuçları", table_index=15)
    highlight_headers(ws, header, {"Dosya", "Satır Sayısı", "Kolon Sayısı", "Eksik Değer Sayısı", "Eksik Veri Oranı", "Tekrarlı Kayıt Sayısı", "Veri Tipi Notu"})
    add_color_scale(ws, header, "Eksik Veri Oranı", header + 1, end)
    autosize_and_common_style(ws, f"A{header + 1}")

    wb.save(OUTPUT_XLSX)


def write_quality_report(quality: pd.DataFrame, loaded: dict[str, LoadedCsv]) -> None:
    lines = [
        "# Veri Kalite Kontrol Raporu",
        "",
        "Bu rapor `create_excel_report.py` tarafından otomatik üretilmiştir. Ham CSV dosyaları silinmemiş veya değiştirilmemiştir.",
        "",
        "## Genel Durum",
        f"- İncelenen CSV dosyası: {len(loaded)}",
        f"- Toplam kayıt sayısı: {sum(len(item.dataframe) for item in loaded.values()):,}",
        f"- Toplam eksik değer sayısı: {int(quality['Eksik Değer Sayısı'].sum()):,}",
        f"- Toplam tekrarlı kayıt sayısı: {int(quality['Tekrarlı Kayıt Sayısı'].sum()):,}",
        "",
        "## Dosya Bazlı Sonuçlar",
        "",
    ]
    for _, row in quality.iterrows():
        lines.extend(
            [
                f"### {row['Dosya']}",
                f"- Satır sayısı: {row['Satır Sayısı']:,}",
                f"- Kolon sayısı: {row['Kolon Sayısı']:,}",
                f"- Eksik değer sayısı: {row['Eksik Değer Sayısı']:,}",
                f"- Eksik veri oranı: %{row['Eksik Veri Oranı'] * 100:.2f}",
                f"- Tekrarlı kayıt sayısı: {row['Tekrarlı Kayıt Sayısı']:,}",
                f"- Encoding: {row['Encoding']}",
                f"- Veri tipi notu: {row['Veri Tipi Notu']}",
                "",
            ]
        )
    lines.extend(
        [
            "## Yorum",
            "- Toplu ulaşım örnek dosyasında bazı durak/istasyon alanları boş olduğu için eksik değer vardır; bu ham veri örneğinin doğal yapısından gelir.",
            "- Karar matrisinde özel araç ile toplu ulaşım farklı veri kaynaklarından geldiği için bazı alanlar bilinçli olarak boş bırakılmıştır.",
            "- Maliyet ve çevresel etki kriterleri ayrı, güncel ve doğrulanabilir kaynaklarla tamamlanmalıdır.",
            "",
        ]
    )
    QUALITY_REPORT.write_text("\n".join(lines), encoding="utf-8-sig")


def main() -> None:
    loaded = load_inputs()
    cleaned = {
        "toplu_ulasim": clean_public_transport(loaded["toplu_ulasim"].dataframe),
        "trafik_yogunluk": clean_traffic(loaded["trafik_yogunluk"].dataframe),
        "karar_matrisi": clean_decision_matrix(loaded["karar_matrisi"].dataframe),
        "kaynaklar": clean_sources(loaded["kaynaklar"].dataframe),
        "veri_sozlugu": clean_old_dictionary(loaded["veri_sozlugu"].dataframe),
    }
    dictionary = build_data_dictionary(loaded, cleaned)
    quality = quality_summary(loaded)

    write_clean_csvs(cleaned)
    write_workbook(loaded, cleaned, dictionary, quality)
    write_quality_report(quality, loaded)

    print(f"Excel oluşturuldu: {OUTPUT_XLSX}")
    print(f"Kalite raporu oluşturuldu: {QUALITY_REPORT}")
    print(f"Temiz CSV klasörü: {CLEAN_DIR}")


if __name__ == "__main__":
    main()
