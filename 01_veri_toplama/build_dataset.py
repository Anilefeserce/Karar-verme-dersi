import csv
import io
import json
import urllib.request
from collections import defaultdict
from pathlib import Path


BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "outputs"
RAW_DIR = BASE_DIR / "raw"

PUBLIC_TRANSPORT_URL = (
    "https://data.ibb.gov.tr/dataset/a6855ce7-4092-40a5-82b5-34cf3c7e36e3/"
    "resource/2705d01c-4f2c-4ed3-8e6a-0a25696a5678/download/"
    "hourly_transportation_202408.csv"
)
TRAFFIC_DENSITY_URL = (
    "https://data.ibb.gov.tr/dataset/3ee6d744-5da2-40c8-9cd6-0e3e41f1928f/"
    "resource/57cb067b-1a0b-460b-8342-7884bd4537e8/download/"
    "traffic_density_202501.csv"
)
TICKET_PRICE_URL = (
    "https://data.ibb.gov.tr/dataset/902ccd71-c2dc-4d1c-9a80-5dd6de9fa175/"
    "resource/8e132527-2eb7-4d68-a549-d224d233ab16/download/"
    "toplu-tama-bilet-fiyatlar-2017-2022.xlsx"
)

SOURCE_PACKAGES = [
    "hourly-public-transport-data-set",
    "hourly-traffic-density-data-set",
    "toplu-tasima-bilet-fiyatlari",
    "public-transport-gtfs-data",
]

METROBUS_CODES = {
    "34",
    "34A",
    "34AS",
    "34B",
    "34BZ",
    "34C",
    "34G",
    "34U",
    "34Z",
}


def fetch_json(url):
    with urllib.request.urlopen(url, timeout=60) as response:
        return json.load(response)


def as_int(value):
    try:
        return int(float((value or "0").strip() or "0"))
    except ValueError:
        return 0


def as_float(value):
    try:
        return float((value or "0").strip() or "0")
    except ValueError:
        return 0.0


def classify_public_transport(row):
    road_type = (row.get("road_type") or "").strip().upper()
    line_code = (row.get("line_name") or "").strip().upper()

    if road_type == "RAYLI":
        return "Raylı sistem / metro"
    if road_type in {"DENİZ", "DENIZ"}:
        return "Deniz ulaşımı"
    if road_type == "OTOYOL" and line_code in METROBUS_CODES:
        return "Metrobüs"
    if road_type == "OTOYOL":
        return "Otobüs"
    return f"Diğer ({road_type or 'bilinmiyor'})"


def write_rows(path, rows, fieldnames):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.DictWriter(file, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)


def collect_source_metadata():
    rows = []
    for package_id in SOURCE_PACKAGES:
        data = fetch_json(
            f"https://data.ibb.gov.tr/api/3/action/package_show?id={package_id}"
        )
        package = data["result"]
        for resource in package["resources"]:
            rows.append(
                {
                    "package_id": package_id,
                    "package_title": package.get("title", ""),
                    "resource_name": resource.get("name", ""),
                    "format": resource.get("format", ""),
                    "size_bytes": resource.get("size", ""),
                    "last_modified": resource.get("last_modified", ""),
                    "license": package.get("license_title", ""),
                    "url": resource.get("url", ""),
                }
            )
    write_rows(
        OUTPUT_DIR / "kaynaklar.csv",
        rows,
        [
            "package_id",
            "package_title",
            "resource_name",
            "format",
            "size_bytes",
            "last_modified",
            "license",
            "url",
        ],
    )


def aggregate_public_transport(sample_limit=1000):
    aggregate = defaultdict(
        lambda: {
            "record_count": 0,
            "total_passage": 0,
            "total_passenger": 0,
            "lines": set(),
            "towns": set(),
            "dates": set(),
            "hours": set(),
        }
    )
    sample_rows = []

    with urllib.request.urlopen(PUBLIC_TRANSPORT_URL, timeout=60) as response:
        text = io.TextIOWrapper(response, encoding="utf-8-sig", newline="")
        reader = csv.DictReader(text)
        sample_fieldnames = reader.fieldnames or []
        for row in reader:
            if len(sample_rows) < sample_limit:
                sample_rows.append(row)

            mode = classify_public_transport(row)
            item = aggregate[mode]
            item["record_count"] += 1
            item["total_passage"] += as_int(row.get("number_of_passage"))
            item["total_passenger"] += as_int(row.get("number_of_passenger"))

            if row.get("line_name"):
                item["lines"].add(row["line_name"].strip())
            if row.get("town"):
                item["towns"].add(row["town"].strip())
            if row.get("transition_date"):
                item["dates"].add(row["transition_date"].strip())
            if row.get("transition_hour"):
                item["hours"].add(row["transition_hour"].strip())

    write_rows(
        OUTPUT_DIR / "ornek_toplu_ulasim_202408_ilk_1000_satir.csv",
        sample_rows,
        sample_fieldnames,
    )

    rows = []
    for mode, item in sorted(aggregate.items()):
        days = max(len(item["dates"]), 1)
        hours = max(len(item["hours"]), 1)
        line_count = max(len(item["lines"]), 1)
        rows.append(
            {
                "alternatif": mode,
                "veri_kaynagi": "Hourly Public Transport Data Set",
                "donem": "2024-08",
                "kayit_sayisi": item["record_count"],
                "toplam_gecis": item["total_passage"],
                "toplam_yolcu": item["total_passenger"],
                "benzersiz_hat_sayisi": len(item["lines"]),
                "benzersiz_ilce_sayisi": len(item["towns"]),
                "gun_sayisi": len(item["dates"]),
                "aktif_saat_sayisi": len(item["hours"]),
                "ortalama_gunluk_yolcu": round(item["total_passenger"] / days, 2),
                "ortalama_saatlik_yolcu": round(
                    item["total_passenger"] / (days * hours), 2
                ),
                "konfor_proxy_yolcu_hat_saat": round(
                    item["total_passenger"] / (days * hours * line_count), 2
                ),
            }
        )
    return rows


def aggregate_traffic_density(sample_limit=1000):
    rows_read = 0
    total_average_speed = 0.0
    total_minimum_speed = 0.0
    total_maximum_speed = 0.0
    total_vehicle_observations = 0
    geohashes = set()
    dates = set()
    hours = set()
    sample_rows = []

    with urllib.request.urlopen(TRAFFIC_DENSITY_URL, timeout=60) as response:
        text = io.TextIOWrapper(response, encoding="utf-8-sig", newline="")
        reader = csv.DictReader(text)
        sample_fieldnames = reader.fieldnames or []
        for row in reader:
            if len(sample_rows) < sample_limit:
                sample_rows.append(row)

            rows_read += 1
            total_average_speed += as_float(row.get("AVERAGE_SPEED"))
            total_minimum_speed += as_float(row.get("MINIMUM_SPEED"))
            total_maximum_speed += as_float(row.get("MAXIMUM_SPEED"))
            total_vehicle_observations += as_int(row.get("NUMBER_OF_VEHICLES"))

            if row.get("GEOHASH"):
                geohashes.add(row["GEOHASH"].strip())
            date_time = row.get("DATE_TIME") or ""
            if date_time:
                dates.add(date_time[:10])
                if len(date_time) >= 13:
                    hours.add(date_time[11:13])

    write_rows(
        OUTPUT_DIR / "ornek_trafik_yogunluk_202501_ilk_1000_satir.csv",
        sample_rows,
        sample_fieldnames,
    )

    days = max(len(dates), 1)
    active_hours = max(len(hours), 1)
    geohash_count = max(len(geohashes), 1)
    return {
        "alternatif": "Özel araç",
        "veri_kaynagi": "Hourly Traffic Density Data Set",
        "donem": "2025-01",
        "kayit_sayisi": rows_read,
        "toplam_gecis": "",
        "toplam_yolcu": "",
        "benzersiz_hat_sayisi": "",
        "benzersiz_ilce_sayisi": "",
        "gun_sayisi": len(dates),
        "aktif_saat_sayisi": len(hours),
        "ortalama_gunluk_yolcu": "",
        "ortalama_saatlik_yolcu": "",
        "konfor_proxy_yolcu_hat_saat": "",
        "ortalama_hiz_km_saat": round(total_average_speed / rows_read, 2),
        "ortalama_min_hiz_km_saat": round(total_minimum_speed / rows_read, 2),
        "ortalama_max_hiz_km_saat": round(total_maximum_speed / rows_read, 2),
        "toplam_arac_gozlemi": total_vehicle_observations,
        "benzersiz_geohash_sayisi": len(geohashes),
        "arac_gozlemi_geohash_saat": round(
            total_vehicle_observations / (days * active_hours * geohash_count), 2
        ),
    }


def add_missing_matrix_fields(rows):
    fieldnames = [
        "alternatif",
        "veri_kaynagi",
        "donem",
        "kayit_sayisi",
        "toplam_gecis",
        "toplam_yolcu",
        "toplam_arac_gozlemi",
        "ortalama_hiz_km_saat",
        "ortalama_min_hiz_km_saat",
        "ortalama_max_hiz_km_saat",
        "benzersiz_hat_sayisi",
        "benzersiz_ilce_sayisi",
        "benzersiz_geohash_sayisi",
        "gun_sayisi",
        "aktif_saat_sayisi",
        "ortalama_gunluk_yolcu",
        "ortalama_saatlik_yolcu",
        "konfor_proxy_yolcu_hat_saat",
        "arac_gozlemi_geohash_saat",
        "maliyet_veri_notu",
        "cevre_veri_notu",
    ]

    completed = []
    for row in rows:
        item = {field: row.get(field, "") for field in fieldnames}
        if item["alternatif"] == "Özel araç":
            item["maliyet_veri_notu"] = (
                "Yakıt/otopark/ücretli yol maliyeti ayrı kaynakla eklenmeli."
            )
            item["cevre_veri_notu"] = (
                "Emisyon katsayısı literatür veya resmi envanterden eklenmeli."
            )
        else:
            item["maliyet_veri_notu"] = (
                "İBB bilet fiyatları 2017-2022 XLSX indirildi; 2024 maliyeti "
                "aynı dönemde olmadığı için sayısal matrise yazılmadı."
            )
            item["cevre_veri_notu"] = (
                "Ulaşım türü bazlı emisyon katsayısı literatürden eklenmeli."
            )
        completed.append(item)
    return completed, fieldnames


def write_data_dictionary():
    rows = [
        {
            "alan": "toplam_yolcu",
            "aciklama": "Ağustos 2024 toplu ulaşım verisindeki number_of_passenger toplamı.",
            "topsis_yonu": "Talep/yoğunluk yoruma göre fayda veya maliyet olabilir.",
        },
        {
            "alan": "benzersiz_hat_sayisi",
            "aciklama": "Ulaşım türü için gözlenen farklı line_name sayısı.",
            "topsis_yonu": "Fayda; daha çok hat daha geniş erişim demektir.",
        },
        {
            "alan": "konfor_proxy_yolcu_hat_saat",
            "aciklama": "Toplam yolcu / gün / saat / hat sayısı. Doluluk için yaklaşık göstergedir.",
            "topsis_yonu": "Maliyet; daha düşük değer daha konforlu kabul edilebilir.",
        },
        {
            "alan": "ortalama_hiz_km_saat",
            "aciklama": "Ocak 2025 trafik yoğunluk verisindeki AVERAGE_SPEED ortalaması.",
            "topsis_yonu": "Fayda; daha yüksek hız daha kısa seyahat süresi anlamına gelir.",
        },
        {
            "alan": "arac_gozlemi_geohash_saat",
            "aciklama": "Özel araç için toplam NUMBER_OF_VEHICLES / gün / saat / geohash.",
            "topsis_yonu": "Maliyet; daha yüksek değer daha yoğun trafik demektir.",
        },
    ]
    write_rows(
        OUTPUT_DIR / "veri_sozlugu.csv",
        rows,
        ["alan", "aciklama", "topsis_yonu"],
    )


def download_ticket_prices():
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    target = RAW_DIR / "toplu_tasima_bilet_fiyatlari_2017_2022.xlsx"
    if not target.exists():
        urllib.request.urlretrieve(TICKET_PRICE_URL, target)


def write_summary(matrix_rows):
    lines = [
        "# 1. Adım Veri Toplama Özeti",
        "",
        "Bu klasördeki dosyalar İBB Açık Veri kaynaklarından üretilmiştir.",
        "",
        "## Üretilen dosyalar",
        "- `outputs/karar_matrisi_olcumler.csv`: Ulaşım türleri bazında TOPSIS ön matrisi.",
        "- `outputs/kaynaklar.csv`: Kullanılan İBB veri paketleri ve kaynak URL'leri.",
        "- `outputs/veri_sozlugu.csv`: Matris alanları ve TOPSIS yönleri.",
        "- `outputs/ornek_toplu_ulasim_202408_ilk_1000_satir.csv`: Ağustos 2024 toplu ulaşım ham veri örneği.",
        "- `outputs/ornek_trafik_yogunluk_202501_ilk_1000_satir.csv`: Ocak 2025 trafik yoğunluğu ham veri örneği.",
        "- `raw/toplu_tasima_bilet_fiyatlari_2017_2022.xlsx`: İBB bilet fiyatları destek dosyası.",
        "",
        "## Alternatifler",
    ]
    for row in matrix_rows:
        lines.append(f"- {row['alternatif']}")

    lines.extend(
        [
            "",
            "## Not",
            "Maliyet ve çevresel etki kriterleri için resmi/doğrulanabilir ek kaynak gerekir. "
            "Bu nedenle bu iki alan not olarak tutuldu; sayısal TOPSIS hesabına "
            "eklenmeden önce dönemle uyumlu değerlerle tamamlanmalı.",
            "",
            "Toplu ulaşım türlerinde `gun_sayisi` alanı mutlaka kontrol edilmeli. "
            "Gün sayısı farklıysa karşılaştırmada ham `toplam_yolcu` yerine "
            "`ortalama_gunluk_yolcu` veya `konfor_proxy_yolcu_hat_saat` kullanılmalı.",
            "",
        ]
    )
    (OUTPUT_DIR / "veri_toplama_ozeti.md").write_text(
        "\n".join(lines), encoding="utf-8-sig"
    )


def main():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    collect_source_metadata()
    public_rows = aggregate_public_transport()
    traffic_row = aggregate_traffic_density()
    matrix_rows, fieldnames = add_missing_matrix_fields(public_rows + [traffic_row])
    write_rows(OUTPUT_DIR / "karar_matrisi_olcumler.csv", matrix_rows, fieldnames)
    write_data_dictionary()
    download_ticket_prices()
    write_summary(matrix_rows)
    print(f"Wrote outputs to {OUTPUT_DIR}")


if __name__ == "__main__":
    main()
