"""Power Query yolunun İngilizce sözlüğü: sorgu çıktısı, şablon formülleri ve Python benzetimi aynı listeyi kullanır.

`python tools/pq_sozluk.py` Türkçe sorgulardan İngilizcelerini üretir (powerquery/Budget_Data.pq, Budget_Explanations.pq);
`python tools/pq_sozluk.py kontrol` güncel olduklarını denetler. Şablon çevirisi: tools/pq_dil.py.

Kural: Türkçe sorgu tek kaynaktır, İngilizcesi elle düzenlenmez. Butce_Veri'de okuma ve hesap adımları aynen kalır; yalnız
uyarı metinleri çevrilir ve sona, çıkan tablonun sabit sözcüklerini (sütun adı, anahtar, satır türü, durum) çeviren adım
eklenir. Butce_Aciklama kendi önceki tablosunu okuduğundan sütun ve durum adlarının tamamı çevrilir. Bölüm, müdürlük ve
gider adları veridir; çevrilmez. M dilindeki adım adları (Kapsamda, KalemBlok…) kod olduğundan Türkçe kalır.
"""

from __future__ import annotations

import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "python"))
import ayar_dili  # noqa: E402

TABLES = {
    "Kapanis": "Close", "Kimlik": "Identity", "Girdi": "Input", "Ayar": "Setting", "Bolum": "Department",
    "Mudurluk": "Division", "Duzen": "Layout", "KGrup": "ControlGroup", "Kalem": "Line", "GrupAd": "GroupName",
    "Satir": "Row", "Gider": "Cost", "Toplam": "Total", "Adet": "Count", "OncekiGider": "PreviousCost",
    "OncekiToplam": "PreviousTotal", "Kontrol": "Control", "Ciro": "Revenue", "Endeks": "Index", "Revizyon": "Revision",
    "Uyari": "Warning",
}
COLUMNS = {
    "Anahtar": "Key", "Tablo": "Table", "Direktörlük": "Directorate", "Müdürlük": "Division", "Bölüm": "Department",
    "Ad": "Name", "Kod": "Code", "Grup": "Group", "Yıl": "Year", "Kaynak": "Source", "Metin": "Text", "Sayı": "Number",
}
# Tablonun sabit sözcükleri: (blok, sütun) → karşılıklar. Aynı sözcük bölüm ya da gider adı da olabildiğinden yalnız
# bu bloklarda çevrilir.
VALUES = {
    ("Duzen", "Grup"): {
        "Bölüm": "Department", "Müdürlük toplamı": "Division total", "Direktörlük toplamı": "Directorate total",
        "Genel toplam": "Grand total",
    },
    ("Duzen", "Ad"): {"Tüm direktörlükler": "All directorates"},
    ("Satir", "Metin"): {"grup": "group", "kalem": "line", "toplam": "total"},
    ("Satir", "Grup"): {"TOPLAM": "TOTAL"},
    ("Satir", "Ad"): {"Grup toplamı": "Group total", "Tüm giderler": "All costs"},
    ("Kimlik", "Ad"): {"Müdürlük": "Division", "Direktörlük": "Directorate"},
    ("Kimlik", "Grup"): {"Hızlı": "Fast", "Tam": "Full"},
    ("Girdi", "Grup"): {"Ayarlar": "Settings", "Kontrol": "Control", "Endeks": "Index", "Maliyet": "Cost"},
    ("Girdi", "Kaynak"): {
        "Okundu": "Read", "Okunamadı": "Could not be read", "Bulunamadı": "Not found", "Kapsam dışı": "Out of scope",
        "Dönem bulunamadı": "Period not found",
    },
    ("Revizyon", "Grup"): {"Gerçekleşen": "Actual", "Bütçe": "Budget"},
    ("Kontrol", "Ad"): {"opex toplamı": "opex total"},
    ("KGrup", "Metin"): {"opex toplamı": "opex total"},
}
# Bu bloklarda ad, eşleştirme anahtarıdır (Türkçe küçük harf: "Inventory" → "ınventory"); İngilizcede i yazılır.
LOWERED = {"Kontrol": ("Anahtar", "Ad", "Grup"), "Endeks": ("Anahtar", "Ad"), "KGrup": ("Metin", "Grup"), "Bolum": ("Ad",)}

# Uyarı ve hata metinleri (Butce_Veri.pq'deki parçalarıyla). python/butce.py'nin aynı uyarıları da bununla çevrilir.
MESSAGES = {
    "Ardışık dosya eksik. Bu kapanış için revizyon karşılaştırması yapılamadı.":
        "Consecutive file missing. No revision comparison was possible for this close.",
    "Konum dosyadan bulunamadı; Ayarlar › Dosya ve Konum Ayarları'na girin: Maliyet › ":
        "The position was not found in the file; enter it in Settings › File and Location Settings: Cost › ",
    "Konum dosyadan bulunamadı; Ayarlar › Dosya ve Konum Ayarları'na girin: Kontrol › etiket_sutunu":
        "The position was not found in the file; enter it in Settings › File and Location Settings: Control › label_column",
    "Müdürlük bulunamadı: ": "Division not found: ",
    "Bütçe başlığı bulunamadı": "Budget heading not found",
    "Gerçekleşen başlıklarında kapanış ayı (": "The closing month (",
    ") bulunamadı": ") was not found in the actual headings",
    "Kapanış yılının tek 12 aylık bütçe bloğu bulunamadı": "No single 12-month budget block was found for the closing year",
    "Gider adı bulunamadı: ": "Cost name not found: ",
    " rapor indeksinde gider adları farklı. Eşleştirmeyi tamamlayın.":
        ": cost names differ for this report index. Complete the mapping.",
    "Metin olarak girilmiş ": "",
    " tutar sayıya çevrildi (": " amounts entered as text were converted to numbers (",
    "). Kaynakta sayı biçimine çevirin.": "). Change them to numbers in the source.",
    "Sayıya çevrilemeyen ": "",
    " hücre boş sayıldı (": " cells could not be read as numbers and count as empty (",
    "Dosya adında yıl ve ay yan yana bulunamadı": "The file name does not contain a year and month side by side",
    "Bölüm eşleştirmesi bulunamadı": "Department mapping not found",
    "Aynı bölüm ve kapanış için birden fazla kaynak": "More than one source for the same department and close",
    "Ciro tarihleri bulunamadı": "Revenue dates not found",
    "Geçersiz ciro tarihi: ": "Invalid revenue date: ",
    "Ciro için gerçekleşenden sonraki tek 12 aylık bütçe bloğu bulunamadı":
        "No single 12-month budget block was found after the actuals for revenue",
    "Kontrol dosyası okunamadı: ": "The control file could not be read: ",
    "Bölüm Adı veya Bölüm Gider Endeksi başlığı bulunamadı": "Department Name or Department Cost Index heading not found",
    "Geçersiz endeks tarihi: ": "Invalid index date: ",
    "İkinci endeks tablosunda ay başlığı bulunamadı": "No month heading in the second index table",
    "Endeks ayları ardışık değil": "Index months are not consecutive",
    "Mükerrer endeks bölümü": "Duplicate index department",
    "Endeks dosyası okunamadı: ": "The index file could not be read: ",
    "Eşleşmeyen": "Unmatched", "Tanımsız": "Not defined",
    ": Birleşik bölüm kontrolü direktörlük raporunda yer alır": ": The merged department check is in the directorate report",
}

# Butce_Aciklama: sütunlar, durumlar ve notlar
A_COLUMNS = {
    "Anahtar": "Key", "Müdürlük": "Division", "Bölüm": "Department", "Gider kodu": "Cost code", "Gider kalemi": "Cost line",
    "Açıklama": "Explanation", "Yazan": "Written by", "Yazma tarihi": "Written on", "Kapanış": "Close", "Aylar": "Months",
    "Gerçekleşen (dosyada)": "Actual (in the file)", "Bütçe (dosyada)": "Budget (in the file)", "Kaynak dosya": "Source file",
    "Dosya tarihi": "File date", "Okuma notu": "Read note", "Kaynakta": "In source", "Durum": "Status",
    "Onay notu": "Approval note", "Son işlem": "Last action", "İşlemi yapan": "Action by", "İşlem zamanı": "Action time",
    "İşlem geçmişi": "Action history", "Kayıtlı durum": "Saved status",
    # müdürlük dosyasındaki Açıklamalar sayfası
    "Tarih": "Date", "Gerçekleşen (seçili aylar)": "Actual (selected months)", "Bütçe (seçili aylar)": "Budget (selected months)",
    "Dosya müdürlüğü": "File division",
}
STATUS = {"Bekliyor": "Waiting", "Onaylandı": "Approved", "Reddedildi": "Rejected", "Bu döneme aktar": "Carry to this period"}
A_VALUES = {
    **STATUS,
    "Açıklamalar": "Explanations", "Var": "Yes", "Yok": "No", "Aktarıldı": "Carried over", "Dosya|": "File|",
    "(Kontrol Paneli'nde ad yok)": "(no name on the Control Panel)",
    "Açıklamalar sayfası yok; dosya rapor şablonundan hazırlanmamış":
        "No Explanations sheet; the file was not prepared from the report template",
    "Açıklamalar sayfasında sütun eksik: ": "Columns missing on the Explanations sheet: ",
    "Bölüm Ayarlar'da yok": "The department is not in the settings", "Gider kodu sayı değil": "The cost code is not a number",
    "Bu bölümde bu kod yok": "This code is not in this department",
    "Bölüm dosyanın müdürlüğünde değil (": "The department is not in the file's division (",
    "Kapanış/ay bilgisi yok: dosya hesaplanmadan kaydedilmiş": "No close/month information: the file was saved before calculating",
    "Dosya okunamadı: ": "The file could not be read: ",
    "Çakışma: farklı açıklamalar (": "Conflict: different explanations (",
    "); en yeni dosya alındı, düzeltin": "); the newest file was used, please correct",
    "Yeni açıklama": "New explanation",
    "Açıklama değişti, yeniden onay gerekir": "Explanation changed, needs approval again",
    "Bu döneme aktarıldı (": "Carried to this period (", "Kaynak dosyadan kaldırıldı": "Removed from the source file",
    "Durum: ": "Status: ", "Onay notu güncellendi": "Approval note updated",
    "Önceki dönemden aktarıldı ve onaylandı (": "Carried over from the previous period and approved (",
    "Önceki dönemden aktarıldı ve onaylandı": "Carried over from the previous period and approved",
    "Önceki dönemden: ": "From the previous period: ", "Sistem": "System",
}

PARAMETERS = {"AyarDosyasi": "SettingsFile", "KapanisDonemi": "ClosingPeriod", "MudurlukDosyasi": "DivisionFile",
              "HizliMod": "FastMode", "AciklamaKlasoru": "ExplanationFolder"}

FILES = {"Butce_Veri.pq": "Budget_Data.pq", "Butce_Aciklama.pq": "Budget_Explanations.pq"}

HEAD = {
    "Butce_Veri.pq": """// Budget_Data: the route without macros or Python, using Excel's built-in Power Query (no licence needed, Excel 2016+).
// Loads ONE table into cell A1 of the Data sheet in Butce_Rapor_Sablonu_EN.xlsx; the reports and dashboards in the template
// are calculated from that table with formulas. Data › Refresh All updates the whole report.
//
// Reads: Settings.xlsx (Department Mapping, Cost Groups, Cost Line Mapping, Shared Sheets, File and Location Settings),
// the cost folder (all closing files of the closing year), the control file (revenue, control totals) and the index file.
// Settings and source files can be in English or in Turkish.
// Generated from Butce_Veri.pq by tools/pq_sozluk.py; do not edit by hand. Step names in the code stay in Turkish.
let
    // ===================== EDIT ONLY THESE FOUR LINES ==========================
    SettingsFile = "C:\\Budget\\ornek_en\\Settings.xlsx", // full path of the settings file
    ClosingPeriod = "",                             // empty = latest close in the folder; example: "2026-10"
    DivisionFile = "",                              // empty = directorate report; file for one division: "Storage"
    FastMode = false,                               // true = only the close, the previous month and the year's first file
    // ============================================================================
""",
    "Butce_Aciklama.pq": """// Budget_Explanations: collects the explanations returned by the divisions; keeps the approval status and action history.
// Loaded as a table into cell A1 of the Explanation Approval sheet of the main report.
//
// Flow: division file (report prepared with DivisionFile) › the division writes on the Explanations sheet › sends the file back ›
// the file goes into ExplanationFolder › Data › Refresh All.
// Approval: fill in Status (Waiting / Approved / Rejected / Carry to this period) and Approval note by hand on the Explanation
// Approval sheet. The query reads its own previous table on refresh, so they are kept, and every change is added to the action
// history as time · person · action (Control Panel › Approver). If the text changes in the file the status returns to Waiting.
// Generated from Butce_Aciklama.pq by tools/pq_sozluk.py; do not edit by hand. Step names in the code stay in Turkish.
let
    // ===================== EDIT ONLY THESE TWO LINES ===========================
    SettingsFile = "C:\\Budget\\ornek_en\\Settings.xlsx", // same path as in the Budget_Data query
    ExplanationFolder = "pq_aciklama",                // returned files: subfolder next to the settings file, or a full path
    // ============================================================================
""",
}


def message(text):
    """Benzetimdeki (butce.py) uyarının İngilizcesi: sorgudaki parçalarla aynı metin."""
    if not isinstance(text, str):
        return text
    for k in sorted(MESSAGES, key=len, reverse=True):
        text = text.replace(k, MESSAGES[k])
    return text


def key(text):
    head, bar, rest = text.partition("|")
    if head == "Ayar" and bar:
        rest = code(rest)
    return TABLES.get(head, head) + bar + rest


def code(name):
    return ayar_dili.CODES.get(name, name)


def budget_choice(text):
    return None if text in (None, "") else "Original budget" if str(text).strip()[:1] in "iİIı" else "Current budget"


def table_to_english(columns, rows):
    """pq_veri.build çıktısını İngilizce sorgunun çıktısına çevirir."""
    at = {c: i for i, c in enumerate(columns)}
    out = []
    for r in rows:
        r = list(r)
        block = r[at["Tablo"]]
        for (b, column), values in VALUES.items():
            if b == block:
                r[at[column]] = values.get(r[at[column]], r[at[column]])
        if block == "Ayar":
            r[at["Ad"]] = code(r[at["Ad"]])
            if r[at["Ad"]] == code("karsilastirma_butcesi"):
                r[at["Metin"]] = budget_choice(r[at["Metin"]])
        if block == "Uyari":
            r[at["Metin"]] = message(r[at["Metin"]])
        for column in ("Grup", "Metin"):
            if r[at[column]] in ("Eşleşmeyen", "Tanımsız"):
                r[at[column]] = MESSAGES[r[at[column]]]
        if block == "GrupAd" or block == "Uyari":
            r[at["Ad"]] = MESSAGES.get(r[at["Ad"]], r[at["Ad"]])
        if block == "Kontrol":
            r[at["Anahtar"]] = r[at["Anahtar"]].replace("|opex toplamı|", "|opex total|")
        r[at["Anahtar"]] = key(r[at["Anahtar"]])
        for column in LOWERED.get(block, ()):
            if r[at[column]]:
                r[at[column]] = r[at[column]].replace("ı", "i")
        r[at["Tablo"]] = TABLES[block]
        out.append(r)
    return [COLUMNS.get(c, c) for c in columns], out


def _m(text):
    return '"' + text.replace('"', '""') + '"'


def _pairs(values):
    return "{" + ", ".join("{" + _m(a) + ", " + _m(b) + "}" for a, b in values.items()) + "}"


def _strip_comments(body):
    """Türkçe açıklama satırlarını ve satır sonu açıklamalarını kaldırır (metin sabitlerine dokunmaz)."""
    out = []
    for line in body.split("\n"):
        if line.strip().startswith("//"):
            continue
        m = re.match(r'((?:[^"/]|"(?:[^"]|"")*"|/(?!/))*)//.*$', line)
        out.append(m[1].rstrip() if m else line)
    return re.sub(r"\n{3,}", "\n\n", "\n".join(out))


def _literals(body, table):
    """Metin sabitlerini ve #"alan" adlarını sözlükteki karşılığıyla değiştirir."""
    return re.sub(r'"((?:[^"]|"")*)"', lambda m: _m(table[m[1].replace('""', '"')]) if m[1].replace('""', '"') in table else m[0], body)


def query_data(source):
    body = _strip_comments(source.split("// ====", 2)[2].split("\n", 1)[1])
    lists = {m[1]: m[0] for m in re.finditer(r"^    (\w+Ing) = \{.*$", body, re.M)}
    body = _literals(body, MESSAGES)
    for name, line in lists.items():
        assert line in body, name
    head, tail = body.rsplit("\nin\n", 1)
    assert tail.strip() == "Sonuc"
    codes = {c: code(c) for c in re.findall(r'"(\w+)"', head.split("AyarBlok =", 1)[1].split("BolumBlok =", 1)[0]) if code(c) != c}
    values = ",\n        ".join("{" + _m(b) + ", " + _m(c) + ", " + _pairs(v) + "}" for (b, c), v in VALUES.items())
    lowered = ", ".join("{" + _m(b) + ", {" + ", ".join(_m(c) for c in cs) + "}}" for b, cs in LOWERED.items())
    step = f"""

    TabloAdlari = {_pairs(TABLES)},
    TabloKaydi = Record.FromList(List.Transform(TabloAdlari, each _{{1}}), List.Transform(TabloAdlari, each _{{0}})),
    AyarAdlari = {_pairs(codes)},
    Cevir = (liste as list, v) => let i = List.PositionOf(List.Transform(liste, each _{{0}}), v) in if i < 0 then v else liste{{i}}{{1}},
    SabitDegerler = {{
        {values}}},
    KucukAdlar = {{{lowered}}},
    AnahtarIng = (a as text) =>
        let
            bas = Text.BeforeDelimiter(a, "|"),
            son = if Text.Contains(a, "|") then Text.AfterDelimiter(a, "|") else null,
            ek = if son = null then "" else "|" & (if bas = "Ayar" then Cevir(AyarAdlari, son)
                else if bas = "Kontrol" then Text.Replace(Text.Replace(son, "|opex toplamı|", "|opex total|"), "ı", "i")
                else if bas = "Endeks" then Text.Replace(son, "ı", "i") else son)
        in
            Record.FieldOrDefault(TabloKaydi, bas, bas) & ek,
    SatirIng = (r as record) as record =>
        let
            blok = r[Tablo],
            degisen = List.Accumulate(List.Select(SabitDegerler, each _{{0}} = blok), r, (s, d) =>
                Record.TransformFields(s, {{d{{1}}, (v) => Cevir(d{{2}}, v)}})),
            ayar = if blok <> "Ayar" then degisen else Record.TransformFields(degisen, {{
                {{"Ad", (v) => Cevir(AyarAdlari, v)}},
                {{"Metin", (v) => if Bos(v) then null else if List.Contains({{"i", "ı"}}, Text.Start(Kucuk(v), 1)) then "Original budget" else "Current budget"}}}}),
            kucuk = List.Accumulate(List.Combine(List.Transform(List.Select(KucukAdlar, each _{{0}} = blok), each _{{1}})), ayar, (s, k) =>
                if k = "Anahtar" then s else Record.TransformFields(s, {{k, (v) => if v = null then null else Text.Replace(v, "ı", "i")}}))
        in
            Record.TransformFields(kucuk, {{{{"Anahtar", AnahtarIng}}, {{"Tablo", (v) => Record.FieldOrDefault(TabloKaydi, v, v)}}}}),
    SonucIng = Table.RenameColumns(Table.TransformColumnTypes(
        Table.FromRecords(List.Transform(Table.ToRecords(Sonuc), SatirIng), Table.ColumnNames(Sonuc)),
        List.Transform(Table.ColumnNames(Sonuc), each {{_, if List.Contains({{"Kod", "Yıl", "Sayı"}} & AySutunlari, _) then type number else type text}})),
        {_pairs(COLUMNS)})
in
    SonucIng
"""
    return _parameters(HEAD["Butce_Veri.pq"] + head + "," + step)


def query_explanations(source):
    body = _strip_comments(source.split("// ====", 2)[2].split("\n", 1)[1])
    setting = re.compile(r"^    (?:SayfaIng|BaslikIng|DosyaIng|BolumSayfasi|BolumTablosu|Bolumler|BolumAnahtarlari|BolumMudurlugu) =.*?,\n(?=    \w+ =|\n)", re.M | re.S)
    parts, last = [], 0
    table = {**A_COLUMNS, **A_VALUES}
    # Ayar dosyasının okunduğu adımlar Türkçe ada çevirerek çalışır; oradaki adlar değişmez.
    for m in setting.finditer(body):
        parts += [_fields(_literals(body[last:m.start()], table)), m[0]]
        last = m.end()
    parts.append(_fields(_literals(body[last:], table)))
    text = "".join(parts)
    # Dönen dosya öteki dildeki şablondan gelmişse sütunları bu sorgunun diline çevrilir.
    assert _pairs(DOSYA_TR) in text, "Butce_Aciklama.pq > DosyaIng listesi DOSYA_TR ile aynı değil"
    text = text.replace(_pairs(DOSYA_TR), _pairs({v: k for k, v in DOSYA_TR.items()}))
    return _parameters(HEAD["Butce_Aciklama.pq"] + text)


# Müdürlük dosyasındaki Açıklamalar sayfası: İngilizce ad → Türkçe ad (Butce_Aciklama.pq › DosyaIng)
DOSYA_TR = {A_COLUMNS[k]: k for k in ("Bölüm", "Gider kodu", "Gider kalemi", "Açıklama", "Yazan", "Tarih", "Durum", "Aylar", "Kapanış",
                                      "Gerçekleşen (seçili aylar)", "Bütçe (seçili aylar)", "Dosya müdürlüğü")}
DOSYA_TR |= {"Explanations": "Açıklamalar", "This code is not in this department": "Bu bölümde bu kod yok"}


def _fields(text):
    """r[Bölüm], [Durum = …], & [Kaynakta = …] gibi tırnaksız alan adları."""
    def name(value):
        return value if re.fullmatch(r"\w+", value) else f'#"{value}"'

    for k, v in A_COLUMNS.items():
        if re.fullmatch(r"\w+", k):
            text = re.sub(rf"(?<=\[){k}(?=\])", v, text)  # erişim: r[Yazan]
            text = re.sub(rf'(?<![\w"#.]){k}(?= = )(?=[^\n]*)', lambda m: name(v), text) if k in FIELD_ASSIGN else text
    return text


FIELD_ASSIGN = {"Anahtar", "Yazan", "Aylar", "Kaynakta", "Durum"}


def _parameters(text):
    for tr, en in PARAMETERS.items():
        text = re.sub(rf"\b{tr}\b", en, text)
    return text


def build(name):
    source = (ROOT / "powerquery" / name).read_text(encoding="utf-8").replace("\r\n", "\n")
    return (query_data if name == "Butce_Veri.pq" else query_explanations)(source)


def main():
    stale = []
    for tr, en in FILES.items():
        path, text = ROOT / "powerquery" / en, build(tr)
        if "kontrol" in sys.argv[1:]:
            if not path.exists() or path.read_text(encoding="utf-8") != text:
                stale.append(en)
        else:
            path.write_text(text, encoding="utf-8", newline="\n")
            print("yazıldı:", path)
    if stale:
        sys.exit("Güncel değil: " + ", ".join(stale) + " (python tools/pq_sozluk.py)")


if __name__ == "__main__":
    main()
