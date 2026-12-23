"""Ayar dosyası ve kaynak dosyalar Türkçe ya da İngilizce olabilir; hesap kodu yalnız Türkçe adlarla çalışır.

Sayfa adı, alan, ayar kodu ve kaynak dosyalardaki işaret yazıları ("Bütçe", "Opex Toplamı"…) burada Türkçe karşılığına
çevrilir. Bölüm, müdürlük ve gider adları veridir, çevrilmez. Dosya kendi dilinde kalır: ayar kaydedilirken yalnız değer
hücresi değişir. Makro (MakroDilSozluk.AyarSozlugu) ve Power Query (Butce_Veri.pq › AyarIng) aynı listeyi kullanır; üçünün
aynı kaldığını python/tests/test_ingilizce.py denetler.
"""

SHEETS = {
    "Bölüm Eşleştirme": "Department Mapping",
    "Gider Grupları": "Cost Groups",
    "Ortak Sayfalar": "Shared Sheets",
    "Dosya ve Konum Ayarları": "File and Location Settings",
    "Gider Eşleştirme": "Cost Line Mapping",
    "Tanımlar": "Definitions",
}
AREAS = {
    "Dosyalar": "Files", "Maliyet": "Cost", "Kontrol": "Control", "Endeks": "Index", "Rapor": "Report",
    "Seviye": "Level", "Kaynak": "Source",
}
CODES = {
    "maliyet_klasoru": "cost_folder", "kontrol_dosyasi": "control_file", "endeks_dosyasi": "index_file",
    "sayfa": "sheet", "tolerans": "tolerance",
    "yil_satiri": "year_row", "ay_satiri": "month_row", "ilk_gider_satiri": "first_cost_row",
    "dip_toplam_satiri": "total_row", "indeks_sutunu": "code_column", "gider_sutunu": "cost_name_column",
    "ilk_donem_sutunu": "first_period_column", "islem_adedi_satiri": "transaction_count_row",
    "gerceklesen_araligi": "actual_range", "butce_araligi": "budget_range", "tarih_baslangici": "actual_start",
    "butce_etiketi": "budget_label", "gider_kalem_sayisi": "cost_line_count", "gosterge_adi_sutunu": "driver_name_column",
    "ciro_satiri": "revenue_row", "ilk_blok_satiri": "first_block_row", "etiket_sutunu": "label_column",
    "ilk_ay_sutunu": "first_month_column", "ciro_araligi": "revenue_range", "ciro_baslangici": "revenue_start",
    "butce_ciro_baslangici": "budget_revenue_start",
    "ilk_veri_satiri": "first_data_row", "baslik_satiri": "header_row", "endeks_araligi": "index_range",
    "onemlilik_tutari": "materiality_amount", "onemlilik_orani": "materiality_rate",
    "ozet_kalem_sayisi": "summary_line_count", "arsiv_saklama_adedi": "archive_keep_count",
    "karsilastirma_butcesi": "comparison_budget", "trend_aylik_esik": "trend_monthly_threshold",
    "trend_en_az_ay": "trend_min_months",
    "direktorluk": "directorate", "mudurluk": "division", "mudurluk_alti": "subdivision", "lokasyon": "location",
    "kontrol": "control", "endeks": "index", "adinda_ay_olmayan_dosya": "file_without_month",
}
HEADERS = {
    "Maliyet sayfası / bölüm": "Cost sheet / department", "Müdürlük": "Division", "Kontrol direktörlüğü": "Control directorate",
    "Endeks dosyasındaki bölüm": "Department in the index file", "Lokasyon": "Location", "Kontrol bölümü": "Control department",
    "Müdürlük altı": "Sub-division", "İlk indeks": "First index", "Son indeks": "Last index", "Gider grubu": "Cost group",
    "Sayfa adı": "Sheet name", "Alan": "Area", "Ayar kodu": "Setting code", "Kod": "Code", "Değer": "Value",
    "Açıklama": "Description", "Kaynak sıra indeksi": "Source line index", "Rapor indeksi": "Report index",
    "Rapor gider adı": "Report cost name",
}
# Ayar değerleri: sabit seçenekler (serbest metin değil).
VALUES = {
    "Güncel bütçe": "Current budget", "İlk bütçe": "Original budget", "Kullanılmıyor": "Not used", "Ayrı dosya": "Separate file",
    "Kapanış ayının dosyası": "Closing month's file", "Yok": "None", "Kullanma": "Do not use",
}
# Kaynak dosyalarda aranan işaret yazıları: İngilizcesi → Türkçesinin key() hâli.
LABELS = {
    "Budget": "bütçe", "Opex Total": "opex toplamı", "Total Opex": "opex toplamı",
    "Department Cost Index": "bölüm gider endeksi", "Department Name": "bölüm adı", "Department": "bölüm",
    "Transactions": "işlem adedi", "Transaction Count": "işlem adedi", "Number of Transactions": "işlem adedi",
}
MONTHS = ("January February March April May June July August September October November December").split()


def key(value):
    return str(value or "").strip().translate(str.maketrans("İI", "iı")).casefold()


def plain(value):
    """İngilizce sözcük karşılaştırması: "INDEX" Türkçe kuralla "ındex" olduğundan ı ve i bir sayılır."""
    return key(value).replace("ı", "i")


_SHEETS = {plain(v): k for k, v in SHEETS.items()}
_AREAS = {plain(v): k for k, v in AREAS.items()}
_CODES = {plain(v): k for k, v in CODES.items()}
_VALUES = {plain(v): k for k, v in VALUES.items()}
_LABELS = {plain(k): v for k, v in LABELS.items()}
_MONTHS = {plain(form): i for i, name in enumerate(MONTHS, 1) for form in (name, name[:3])}


def sheet_name(book, name):
    """Kitaptaki sayfanın gerçek adı (Türkçe ya da İngilizce); yoksa None."""
    if name in book.sheetnames:
        return name
    return next((t for t in book.sheetnames if _SHEETS.get(plain(t)) == name), None)


def sheet(book, name):
    return book[sheet_name(book, name) or name]


def is_english(book):
    return any(plain(t) in _SHEETS for t in book.sheetnames)


def area(value):
    return _AREAS.get(plain(value), value) if isinstance(value, str) else value


def code(value):
    return _CODES.get(plain(value), value) if isinstance(value, str) else value


def option(value):
    return _VALUES.get(plain(value), value) if isinstance(value, str) else value


def label(value):
    """key() ile aynı; İngilizce işaret yazısı Türkçe karşılığına döner."""
    return _LABELS.get(plain(value), key(value))


def month(value):
    """İngilizce ay adının numarası; değilse None."""
    return _MONTHS.get(plain(value))


def to_english(text):
    """Programın ayar dosyasına yazdığı sabit metin (sayfa, başlık, alan, kod, seçenek)."""
    for table in (SHEETS, HEADERS, AREAS, CODES, VALUES):
        if text in table:
            return table[text]
    return text
