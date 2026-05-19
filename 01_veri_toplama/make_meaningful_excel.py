import csv
import math
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape


BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "outputs"
INPUT_MATRIX = OUTPUT_DIR / "karar_matrisi_olcumler.csv"
WORKBOOK_PATH = OUTPUT_DIR / "istanbul_ulasim_anlamli_veri_seti.xlsx"


PUBLIC_TRANSPORT_PAGE = "https://data.ibb.gov.tr/en/dataset/hourly-public-transport-data-set"
TRAFFIC_DENSITY_PAGE = "https://data.ibb.gov.tr/en/dataset/hourly-traffic-density-data-set"
TICKET_PRICE_PAGE = "https://data.ibb.gov.tr/en/dataset/toplu-tasima-bilet-fiyatlari"
GTFS_PAGE = "https://data.ibb.gov.tr/en/dataset/public-transport-gtfs-data"

PUBLIC_TRANSPORT_DOWNLOAD = (
    "https://data.ibb.gov.tr/dataset/a6855ce7-4092-40a5-82b5-34cf3c7e36e3/"
    "resource/2705d01c-4f2c-4ed3-8e6a-0a25696a5678/download/"
    "hourly_transportation_202408.csv"
)
TRAFFIC_DENSITY_DOWNLOAD = (
    "https://data.ibb.gov.tr/dataset/3ee6d744-5da2-40c8-9cd6-0e3e41f1928f/"
    "resource/57cb067b-1a0b-460b-8342-7884bd4537e8/download/"
    "traffic_density_202501.csv"
)


def to_number(value):
    if value in (None, ""):
        return None
    try:
        number = float(str(value).replace(",", "."))
    except ValueError:
        return None
    if math.isfinite(number):
        return number
    return None


def fmt_number(value):
    number = to_number(value)
    if number is None:
        return ""
    if abs(number - round(number)) < 0.000001:
        return int(round(number))
    return round(number, 2)


def read_matrix():
    with INPUT_MATRIX.open("r", encoding="utf-8-sig", newline="") as file:
        return list(csv.DictReader(file))


def daily_vehicle_observation(row):
    total = to_number(row.get("toplam_arac_gozlemi"))
    days = to_number(row.get("gun_sayisi"))
    if not total or not days:
        return ""
    return round(total / days, 2)


def build_decision_rows(raw_rows):
    rows = []
    for row in raw_rows:
        alternative = row["alternatif"]
        is_car = alternative == "Özel araç"
        if is_car:
            usage_value = daily_vehicle_observation(row)
            usage_unit = "araç gözlemi/gün"
            access_value = fmt_number(row.get("benzersiz_geohash_sayisi"))
            access_unit = "geohash hücresi"
            load_value = fmt_number(row.get("arac_gozlemi_geohash_saat"))
            load_unit = "araç/geohash-saat"
            speed_value = fmt_number(row.get("ortalama_hiz_km_saat"))
            data_note = "Trafik verisi tam ay: 31 gün."
            evidence = "Trafik yoğunluğu sensör/geohash verisi"
        else:
            usage_value = fmt_number(row.get("ortalama_gunluk_yolcu"))
            usage_unit = "yolcu/gün"
            access_value = fmt_number(row.get("benzersiz_hat_sayisi"))
            access_unit = "hat sayısı"
            load_value = fmt_number(row.get("konfor_proxy_yolcu_hat_saat"))
            load_unit = "yolcu/hat-saat"
            speed_value = ""
            days = fmt_number(row.get("gun_sayisi"))
            data_note = (
                "Toplu ulaşım verisi 31 gün."
                if days == 31
                else f"Toplu ulaşım verisi {days} gün; günlük ortalama kullanılmalı."
            )
            evidence = "İstanbulkart geçiş/yolcu verisi"

        rows.append(
            [
                alternative,
                row.get("donem", ""),
                fmt_number(row.get("gun_sayisi")),
                evidence,
                usage_value,
                usage_unit,
                access_value,
                access_unit,
                load_value,
                load_unit,
                speed_value,
                "km/saat" if is_car else "GTFS ile tamamlanacak",
                "Ek veri gerekir",
                "Ek veri gerekir",
                data_note,
            ]
        )
    return rows


def build_long_rows(raw_rows):
    rows = []
    for row in raw_rows:
        alternative = row["alternatif"]
        is_car = alternative == "Özel araç"
        period = row.get("donem", "")

        if is_car:
            rows.extend(
                [
                    [
                        alternative,
                        "Talep / kullanım",
                        "ortalama_gunluk_arac_gozlemi",
                        daily_vehicle_observation(row),
                        "araç gözlemi/gün",
                        "Fayda veya yoğunluk yorumuna göre maliyet",
                        "toplam_arac_gozlemi / gun_sayisi",
                        "Gerçek veri",
                        period,
                    ],
                    [
                        alternative,
                        "Erişilebilirlik / kapsama",
                        "benzersiz_geohash_sayisi",
                        fmt_number(row.get("benzersiz_geohash_sayisi")),
                        "geohash hücresi",
                        "Fayda",
                        "Trafik verisindeki farklı GEOHASH sayısı",
                        "Gerçek veri",
                        period,
                    ],
                    [
                        alternative,
                        "Yoğunluk / konfor",
                        "arac_gozlemi_geohash_saat",
                        fmt_number(row.get("arac_gozlemi_geohash_saat")),
                        "araç/geohash-saat",
                        "Maliyet; düşük daha iyi",
                        "toplam araç gözlemi / gün / saat / geohash",
                        "Gerçek veri",
                        period,
                    ],
                    [
                        alternative,
                        "Hız / akış",
                        "ortalama_hiz_km_saat",
                        fmt_number(row.get("ortalama_hiz_km_saat")),
                        "km/saat",
                        "Fayda; yüksek daha iyi",
                        "AVERAGE_SPEED ortalaması",
                        "Gerçek veri",
                        period,
                    ],
                ]
            )
        else:
            rows.extend(
                [
                    [
                        alternative,
                        "Talep / kullanım",
                        "ortalama_gunluk_yolcu",
                        fmt_number(row.get("ortalama_gunluk_yolcu")),
                        "yolcu/gün",
                        "Fayda veya yoğunluk yorumuna göre maliyet",
                        "toplam_yolcu / gun_sayisi",
                        "Gerçek veri",
                        period,
                    ],
                    [
                        alternative,
                        "Erişilebilirlik / kapsama",
                        "benzersiz_hat_sayisi",
                        fmt_number(row.get("benzersiz_hat_sayisi")),
                        "hat sayısı",
                        "Fayda",
                        "Farklı line_name sayısı",
                        "Gerçek veri",
                        period,
                    ],
                    [
                        alternative,
                        "Yoğunluk / konfor",
                        "konfor_proxy_yolcu_hat_saat",
                        fmt_number(row.get("konfor_proxy_yolcu_hat_saat")),
                        "yolcu/hat-saat",
                        "Maliyet; düşük daha iyi",
                        "toplam yolcu / gün / saat / hat sayısı",
                        "Gerçek veri",
                        period,
                    ],
                    [
                        alternative,
                        "Hız / seyahat süresi",
                        "seyahat_suresi_dakika",
                        "Veri eklenecek",
                        "dakika",
                        "Maliyet; düşük daha iyi",
                        "GTFS veya seçilen güzergah hesabı ile tamamlanır",
                        "Sonraki adım",
                        period,
                    ],
                ]
            )

        rows.extend(
            [
                [
                    alternative,
                    "Maliyet",
                    "tahmini_yolculuk_maliyeti_tl",
                    "Veri eklenecek",
                    "TL/yolculuk",
                    "Maliyet; düşük daha iyi",
                    "Güncel bilet/yakıt/otopark/ücretli yol bilgisi gerekir",
                    "Sonraki adım",
                    period,
                ],
                [
                    alternative,
                    "Çevresel etki",
                    "emisyon_proxy",
                    "Veri eklenecek",
                    "gCO2e/yolcu-km veya benzeri",
                    "Maliyet; düşük daha iyi",
                    "Ulaşım türü bazlı emisyon katsayısı gerekir",
                    "Sonraki adım",
                    period,
                ],
            ]
        )
    return rows


def build_parameter_rows():
    return [
        [
            "Alternatifler",
            "Karar seçenekleri",
            "Deniz, Metrobüs, Otobüs, Raylı sistem/metro, Özel araç",
            "Model bu 5 seçeneği karşılaştırır.",
        ],
        [
            "Analiz dönemi",
            "Zaman kapsamı",
            "Toplu ulaşım: Ağustos 2024; trafik: Ocak 2025",
            "Tarihler kaynak dosyalarının veri kalitesine göre seçildi.",
        ],
        [
            "Talep / kullanım",
            "Kriter",
            "ortalama_gunluk_yolcu veya ortalama_gunluk_arac_gozlemi",
            "Kullanım büyüklüğünü gösterir; yorumlanışına göre fayda veya yoğunluk maliyeti olabilir.",
        ],
        [
            "Erişilebilirlik / kapsama",
            "Kriter",
            "benzersiz_hat_sayisi veya benzersiz_geohash_sayisi",
            "Daha yüksek değer daha geniş kapsama anlamına gelir.",
        ],
        [
            "Yoğunluk / konfor",
            "Kriter",
            "konfor_proxy_yolcu_hat_saat veya arac_gozlemi_geohash_saat",
            "Düşük değer daha konforlu/az yoğun kabul edilir.",
        ],
        [
            "Hız / seyahat süresi",
            "Kriter",
            "ortalama_hiz_km_saat veya seyahat_suresi_dakika",
            "Özel araç için hız hazır; toplu taşıma için GTFS/güzergah süresi eklenmeli.",
        ],
        [
            "Maliyet",
            "Kriter",
            "tahmini_yolculuk_maliyeti_tl",
            "Güncel bilet/yakıt/otopark/ücretli yol verisi ile tamamlanmalı.",
        ],
        [
            "Çevresel etki",
            "Kriter",
            "emisyon_proxy",
            "Ulaşım türü bazlı emisyon katsayısı ile tamamlanmalı.",
        ],
        [
            "AHP ağırlıkları",
            "Model parametresi",
            "w_talep, w_erisilebilirlik, w_konfor, w_hiz, w_maliyet, w_cevre",
            "2. adımda ikili karşılaştırma matrisi ile belirlenecek.",
        ],
    ]


def build_dictionary_rows():
    return [
        [
            "alternatif",
            "Karşılaştırılan ulaşım türü",
            "Türetilmiş",
            "Metin",
            "Tüm sayfalar",
        ],
        [
            "donem",
            "Verinin ait olduğu dönem",
            "Kaynak dosya adı",
            "YYYY-AA",
            "Karar Matrisi",
        ],
        [
            "gun_sayisi",
            "Veri içinde gözlenen farklı gün sayısı",
            "transition_date veya DATE_TIME",
            "gün",
            "Veri kalitesi kontrolü",
        ],
        [
            "ortalama_gunluk_yolcu",
            "Toplu ulaşım için günlük ortalama yolcu",
            "number_of_passenger",
            "yolcu/gün",
            "Talep/kullanım",
        ],
        [
            "ortalama_gunluk_arac_gozlemi",
            "Özel araç için günlük ortalama araç gözlemi",
            "NUMBER_OF_VEHICLES",
            "araç gözlemi/gün",
            "Talep/kullanım",
        ],
        [
            "benzersiz_hat_sayisi",
            "Toplu ulaşımda gözlenen farklı hat sayısı",
            "line_name",
            "hat",
            "Erişilebilirlik",
        ],
        [
            "benzersiz_geohash_sayisi",
            "Trafik verisinde gözlenen farklı konum hücresi",
            "GEOHASH",
            "hücre",
            "Erişilebilirlik/kapsama",
        ],
        [
            "konfor_proxy_yolcu_hat_saat",
            "Toplu ulaşımda hat-saat başına yolcu yoğunluğu",
            "number_of_passenger, line_name, transition_hour",
            "yolcu/hat-saat",
            "Konfor; maliyet kriteri",
        ],
        [
            "arac_gozlemi_geohash_saat",
            "Trafikte geohash-saat başına araç yoğunluğu",
            "NUMBER_OF_VEHICLES, GEOHASH, DATE_TIME",
            "araç/geohash-saat",
            "Yoğunluk; maliyet kriteri",
        ],
        [
            "ortalama_hiz_km_saat",
            "Trafik akışındaki ortalama hız",
            "AVERAGE_SPEED",
            "km/saat",
            "Hız; fayda kriteri",
        ],
    ]


def build_source_rows():
    return [
        [
            "Saatlik toplu ulaşım verisi",
            "İBB Açık Veri",
            "Ağustos 2024",
            "Yolcu/geçiş, hat, ilçe, ulaşım türü",
            PUBLIC_TRANSPORT_PAGE,
            PUBLIC_TRANSPORT_DOWNLOAD,
        ],
        [
            "Saatlik trafik yoğunluğu verisi",
            "İBB Açık Veri",
            "Ocak 2025",
            "Ortalama hız, araç gözlemi, geohash konumu",
            TRAFFIC_DENSITY_PAGE,
            TRAFFIC_DENSITY_DOWNLOAD,
        ],
        [
            "Toplu taşıma bilet fiyatları",
            "İBB Açık Veri",
            "2017-2022",
            "Maliyet kriteri için destek kaynak; 2024 için güncel değer gerekir",
            TICKET_PRICE_PAGE,
            "",
        ],
        [
            "Public Transport GTFS Data",
            "İBB Açık Veri",
            "Destek kaynak",
            "Hat/durak/süre bilgisi; seyahat süresi hesabında kullanılabilir",
            GTFS_PAGE,
            "",
        ],
    ]


def column_name(index):
    result = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        result = chr(65 + remainder) + result
    return result


def cell_xml(row_index, col_index, value, style=0):
    ref = f"{column_name(col_index)}{row_index}"
    style_attr = f' s="{style}"' if style else ""
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}"{style_attr}><v>{value}</v></c>'
    text = "" if value is None else str(value)
    preserve = ' xml:space="preserve"' if text.strip() != text else ""
    return (
        f'<c r="{ref}" t="inlineStr"{style_attr}><is><t{preserve}>'
        f"{escape(text)}</t></is></c>"
    )


def worksheet_xml(headers, rows, freeze=True):
    all_rows = [headers] + rows if headers else rows
    max_cols = max((len(row) for row in all_rows), default=1)

    widths = []
    for col in range(max_cols):
        max_len = 10
        for row in all_rows:
            if col < len(row):
                max_len = max(max_len, min(len(str(row[col])), 60))
        widths.append(max_len + 2)

    cols_xml = "".join(
        f'<col min="{idx}" max="{idx}" width="{width}" customWidth="1"/>'
        for idx, width in enumerate(widths, start=1)
    )

    sheet_view = (
        '<sheetViews><sheetView workbookViewId="0">'
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
        '<selection pane="bottomLeft"/>'
        "</sheetView></sheetViews>"
        if freeze and headers
        else '<sheetViews><sheetView workbookViewId="0"/></sheetViews>'
    )

    row_xml = []
    for row_index, row in enumerate(all_rows, start=1):
        style = 1 if headers and row_index == 1 else 0
        cells = "".join(
            cell_xml(row_index, col_index, value, style=style)
            for col_index, value in enumerate(row, start=1)
        )
        row_xml.append(f'<row r="{row_index}">{cells}</row>')

    dimension = f"A1:{column_name(max_cols)}{len(all_rows)}"
    auto_filter = (
        f'<autoFilter ref="A1:{column_name(max_cols)}1"/>'
        if headers and len(all_rows) > 1
        else ""
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<dimension ref="{dimension}"/>'
        f"{sheet_view}"
        f"<cols>{cols_xml}</cols>"
        f"<sheetData>{''.join(row_xml)}</sheetData>"
        f"{auto_filter}"
        "</worksheet>"
    )


def workbook_xml(sheet_names):
    sheet_entries = []
    for idx, name in enumerate(sheet_names, start=1):
        sheet_entries.append(
            f'<sheet name="{escape(name)}" sheetId="{idx}" r:id="rId{idx}"/>'
        )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<sheets>{''.join(sheet_entries)}</sheets>"
        "</workbook>"
    )


def workbook_rels_xml(sheet_count):
    relationships = []
    for idx in range(1, sheet_count + 1):
        relationships.append(
            f'<Relationship Id="rId{idx}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{idx}.xml"/>'
        )
    style_id = sheet_count + 1
    relationships.append(
        f'<Relationship Id="rId{style_id}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f"{''.join(relationships)}"
        "</Relationships>"
    )


def root_rels_xml():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        "</Relationships>"
    )


def content_types_xml(sheet_count):
    sheet_overrides = "".join(
        f'<Override PartName="/xl/worksheets/sheet{idx}.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for idx in range(1, sheet_count + 1)
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        f"{sheet_overrides}"
        "</Types>"
    )


def styles_xml():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>'
        "</fonts>"
        '<fills count="3">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E78"/><bgColor indexed="64"/></patternFill></fill>'
        "</fills>"
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
        "</cellXfs>"
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        '<dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/>'
        "</styleSheet>"
    )


def write_xlsx(sheets):
    sheet_names = [sheet["name"] for sheet in sheets]
    with zipfile.ZipFile(WORKBOOK_PATH, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml(len(sheets)))
        zf.writestr("_rels/.rels", root_rels_xml())
        zf.writestr("xl/workbook.xml", workbook_xml(sheet_names))
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml(len(sheets)))
        zf.writestr("xl/styles.xml", styles_xml())
        for idx, sheet in enumerate(sheets, start=1):
            zf.writestr(
                f"xl/worksheets/sheet{idx}.xml",
                worksheet_xml(sheet["headers"], sheet["rows"], sheet.get("freeze", True)),
            )


def main():
    raw_rows = read_matrix()
    decision_rows = build_decision_rows(raw_rows)
    long_rows = build_long_rows(raw_rows)

    readme_rows = [
        ["Dosyanın amacı", "İstanbul ulaşım türleri için veri toplama adımını anlaşılır karar matrisi haline getirmek."],
        ["Ana çıktı", "01_Karar_Matrisi sayfası."],
        ["Değişkenler", "02_Parametreler ve 03_Degisken_Sozlugu sayfalarında tanımlandı."],
        ["Veri satırları", "04_Uzun_Format sayfasında her alternatif-kriter ayrı satırdır."],
        ["Eksik kalan alanlar", "Maliyet, çevresel etki ve toplu taşıma seyahat süresi sonraki adımda güncel kaynakla tamamlanmalı."],
        ["Veri kalitesi notu", "Gün sayısı farklı olan türlerde ham toplam yerine günlük ortalama kullanılmalı."],
    ]

    sheets = [
        {
            "name": "README",
            "headers": ["Başlık", "Açıklama"],
            "rows": readme_rows,
        },
        {
            "name": "01_Karar_Matrisi",
            "headers": [
                "Alternatif",
                "Veri dönemi",
                "Gün sayısı",
                "Verinin anlamı",
                "Talep / kullanım değeri",
                "Talep birimi",
                "Erişim / kapsama değeri",
                "Erişim birimi",
                "Yoğunluk / konfor yükü",
                "Yoğunluk birimi",
                "Ortalama hız",
                "Hız birimi",
                "Maliyet",
                "Çevresel etki",
                "Veri kalite notu",
            ],
            "rows": decision_rows,
        },
        {
            "name": "02_Parametreler",
            "headers": ["Parametre", "Rol", "Değer / Değişken", "Açıklama"],
            "rows": build_parameter_rows(),
        },
        {
            "name": "03_Degisken_Sozlugu",
            "headers": ["Değişken", "Anlamı", "Kaynak sütun / hesap", "Birim", "Modelde kullanım"],
            "rows": build_dictionary_rows(),
        },
        {
            "name": "04_Uzun_Format",
            "headers": [
                "Alternatif",
                "Kriter",
                "Değişken",
                "Değer",
                "Birim",
                "TOPSIS yönü",
                "Hesaplama / kaynak alan",
                "Durum",
                "Dönem",
            ],
            "rows": long_rows,
        },
        {
            "name": "05_Kaynaklar",
            "headers": ["Kaynak", "Kurum", "Dönem", "Ne için kullanıldı?", "Kaynak sayfası", "Doğrudan dosya"],
            "rows": build_source_rows(),
        },
    ]

    write_xlsx(sheets)
    print(WORKBOOK_PATH)


if __name__ == "__main__":
    main()
