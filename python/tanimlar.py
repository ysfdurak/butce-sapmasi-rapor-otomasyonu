"""Şirkete özgü tanımlar: organizasyon seviyeleri, kaynakların yeri ve bunların Ayarlar.xlsx'te saklanması.

Hesap kodu sabit iç adlarla çalışır (mudurluk, direktorluk, mudurluk_alti, lokasyon). Başka bir şirkette seviyenin
adı farklı olabilir ya da seviye hiç olmayabilir; bu modül yalnız ekrandaki adı ve görünürlüğü değiştirir.

Ayarlar.xlsx › "Tanımlar" sayfası isteğe bağlıdır (Alan, Kod, Değer, Açıklama). Sayfa yoksa her şey eskisi gibidir.
Power Query şablonu ve makro bu sayfayı henüz okumaz; kapalı seviyeye sabit bir değer yazıldığı için bölüm
eşleştirmesini yine okuyabilirler.
"""

from pathlib import Path
import re

import ayar_dili

SHEET = "Tanımlar"
CLOSED = "Kullanılmıyor"
# iç ad: (arayüz anahtarı, varsayılan ad)
LEVELS = {
    "direktorluk": ("director", "Direktörlük"),
    "mudurluk": ("manager", "Müdürlük"),
    "mudurluk_alti": ("submanager", "Müdürlük altı"),
    "lokasyon": ("location", "Lokasyon"),
}
FILL = {"direktorluk": "Genel", "mudurluk": "Genel", "mudurluk_alti": "Tanımsız", "lokasyon": "Tanımsız"}
SEPARATE, CLOSING, NONE = "Ayrı dosya", "Kapanış ayının dosyası", "Yok"
SOURCES = {"kontrol": "kontrol_dosyasi", "endeks": "endeks_dosyasi"}
UNNAMED = "adinda_ay_olmayan_dosya"
NAME_LIMIT = 20
_LEVEL_EN = "Name shown on screen and in reports. If you do not have it: 'Not used'"
_SOURCE_EN = "'Separate file', 'Closing month's file' or 'None'"
NOTES_EN = {
    **{("Seviye", c): _LEVEL_EN for c in LEVELS},
    ("Kaynak", "kontrol"): "Revenue and totals: " + _SOURCE_EN,
    ("Kaynak", "endeks"): "Index: " + _SOURCE_EN,
    ("Kaynak", UNNAMED): "Cost file with no year and month in its name",
}


def key(value):
    return str(value or "").strip().translate(str.maketrans("İI", "iı")).casefold()


def defaults():
    return {
        "seviyeler": {code: {"ad": name, "acik": True} for code, (_, name) in LEVELS.items()},
        "kaynak": {code: SEPARATE for code in SOURCES},
        "adsiz": False,
        "ozel": False,
    }


def level_name(value, where):
    text = " ".join(str(value or "").split())
    if not text or len(text) > NAME_LIMIT or re.search(r"[\[\]:*?/\\'=]", text):
        raise ValueError(f"{where}: 1–{NAME_LIMIT} karakterlik bir ad yazın; [ ] : * ? / \\ ' = kullanmayın")
    return text


def validate(value):
    names = {"bölüm"}
    for code, level in value["seviyeler"].items():
        if level["acik"]:
            if key(level["ad"]) in names:
                raise ValueError(f"İki seviyenin adı aynı olamaz: {level['ad']}")
            names.add(key(level["ad"]))
    return value


def read(book):
    """Açık Ayarlar kitabından tanımlar; sayfa yoksa varsayılan."""
    value = defaults()
    if not ayar_dili.sheet_name(book, SHEET):
        return value
    value["ozel"] = True
    seen = set()
    for i, row in enumerate(ayar_dili.sheet(book, SHEET).iter_rows(min_row=5, max_col=3, values_only=True), 5):
        area, code, v = [x.strip() if isinstance(x, str) else x for x in (*row, None, None, None)[:3]]
        if area in (None, "") and code in (None, ""):
            continue
        area, code, v = ayar_dili.area(area), ayar_dili.code(code), ayar_dili.option(v)
        where = f"{SHEET}, satır {i}"
        if (area, code) in seen:
            raise ValueError(f"{where}: Tekrarlanan tanım")
        seen.add((area, code))
        if area == "Seviye" and code in LEVELS:
            if key(v) == key(CLOSED):
                value["seviyeler"][code]["acik"] = False
            else:
                value["seviyeler"][code]["ad"] = level_name(v, where)
        elif area == "Kaynak" and code in SOURCES:
            match = next((m for m in (SEPARATE, CLOSING, NONE) if key(m) == key(v)), None)
            if match is None:
                raise ValueError(f"{where}: '{SEPARATE}', '{CLOSING}' veya '{NONE}' yazın")
            value["kaynak"][code] = match
        elif area == "Kaynak" and code == UNNAMED:
            if key(v) not in (key(CLOSING), "kullanma"):
                raise ValueError(f"{where}: '{CLOSING}' veya 'Kullanma' yazın")
            value["adsiz"] = key(v) == key(CLOSING)
        else:
            raise ValueError(f"{where}: Bilinmeyen tanım ({area} / {code})")
    return validate(value)


def rows(value):
    """Tanımlar sayfasının satırları."""
    out = []
    for code, (_, name) in LEVELS.items():
        level = value["seviyeler"][code]
        out.append(("Seviye", code, level["ad"] if level["acik"] else CLOSED, f"Ekranda ve raporda görünen ad. Yoksa '{CLOSED}'"))
    out.append(("Kaynak", "kontrol", value["kaynak"]["kontrol"], f"Ciro ve dip toplam: '{SEPARATE}', '{CLOSING}' veya '{NONE}'"))
    out.append(("Kaynak", "endeks", value["kaynak"]["endeks"], f"Endeks: '{SEPARATE}', '{CLOSING}' veya '{NONE}'"))
    out.append(("Kaynak", UNNAMED, CLOSING if value["adsiz"] else "Kullanma", "Adında yıl ve ay olmayan maliyet dosyası"))
    return out


def write(book, value):
    english = ayar_dili.is_english(book)
    say = ayar_dili.to_english if english else str
    if ayar_dili.sheet_name(book, SHEET):
        sheet = ayar_dili.sheet(book, SHEET)
        for row in sheet.iter_rows(min_row=5, max_col=4):
            for c in row:
                c.value = None
    else:
        from openpyxl.styles import Font

        sheet = book.create_sheet(say(SHEET))
        sheet["A1"], sheet["A2"] = say(SHEET), "Written by the Definitions screen." if english else "Programın Tanımlar ekranı bu sayfayı yazar."
        sheet["A1"].font = Font(bold=True, size=15)
        for c, title in enumerate(("Alan", "Kod", "Değer", "Açıklama"), 1):
            sheet.cell(4, c, say(title)).font = Font(bold=True)
        for column, width in zip("ABCD", (12, 26, 26, 70)):
            sheet.column_dimensions[column].width = width
    for r, row in enumerate(rows(value), 5):
        for c, v in enumerate(row, 1):
            sheet.cell(r, c, NOTES_EN.get((row[0], row[1])) if english and c == 4 else say(v))


def resolve(config, root, closing):
    """Kaynakların yerini kapanışa göre belirler.

    "Kapanış ayının dosyası": ciro/endeks sayfası o ayın maliyet dosyasındadır; her ay konum değiştirmek gerekmez.
    "Yok": yol boş (None) olur; okuyucular boş sonuç döndürür ve ilgili ekranlar gizlenir.
    """
    config["kapanis"] = tuple(closing) if closing else None
    modes = config["tanimlar"]["kaynak"]
    for code, setting in SOURCES.items():
        if modes[code] == NONE:
            config[setting] = None
        elif modes[code] == CLOSING:
            config[setting] = closing_file(config, root, config[code]["sayfa"], closing)
    return config


def closing_file(config, root, title, closing):
    from openpyxl import load_workbook

    import butce

    folder = root / config["maliyet_klasoru"]
    found = []
    for path in butce.cost_files(folder):
        try:
            period = butce.file_period(path, config)
        except ValueError as error:
            # Kapanış seçilmeden (yalnız ayar önizlemesi) aysız dosya son ay sayılır.
            if closing or not config["tanimlar"]["adsiz"] or "birden fazla" in str(error):
                continue
            period = (9999, 12)
        if closing is None or period == tuple(closing):
            found.append((period, path))
    if closing is None and found:
        last = max(p for p, _ in found)
        found = [f for f in found if f[0] == last]
    matches = []
    for _, path in found:
        book = load_workbook(path, read_only=True)
        try:
            if any(key(s) == key(title) for s in book.sheetnames):
                matches.append(path)
        finally:
            book.close()
    if not matches:
        when = butce.label(tuple(closing)) if closing else "kapanış"
        raise ValueError(f"{when} dosyalarında '{title}' sayfası bulunamadı. Tanımlar › Dosyalar adımını kontrol edin.")
    if len(matches) > 1:
        raise ValueError(f"'{title}' sayfası birden fazla dosyada var: " + ", ".join(p.name for p in matches))
    return str(Path(config["maliyet_klasoru"]) / matches[0].name)


def ui(config):
    """Arayüzün kullandığı özet: seviye adları, açık seviyeler ve verisi olan ekranlar."""
    value = config.get("tanimlar") or defaults()
    return {
        "levels": {ui_key: {**value["seviyeler"][code], "varsayilan": name} for code, (ui_key, name) in LEVELS.items()},
        "sourceModes": value["kaynak"],
        "unnamed": value["adsiz"],
        "custom": value["ozel"],
    }


def renames(config):
    """{varsayılan ad: şirketteki ad}; hiçbiri değişmediyse boş. Değişmeyenler de döner: yalnız "Müdürlük"
    değişince "Müdürlük altı" sözcüğü bölünmesin."""
    value = config.get("tanimlar") or defaults()
    own = {name: value["seviyeler"][code]["ad"] for code, (_, name) in LEVELS.items() if value["seviyeler"][code]["acik"]}
    return own if any(a != b for a, b in own.items()) else {}


# Kapalı seviye raporda kendi adıyla geçmez: tek grup kalır, o da şirketin tamamıdır.
CLOSED_WORDS = {
    "tr": {
        "direktorluk": {"Direktörlük toplamı": "Genel toplam", "Direktörlük": "Genel"},
        "mudurluk": {"Müdürlük toplamı": "Bölümler toplamı", "Müdürlük": "Tüm bölümler"},
    },
    "en": {
        "direktorluk": {"Directorate total": "Grand total", "Directorate": "Overall"},
        "mudurluk": {"Division total": "Departments total", "Division": "All departments"},
    },
}


def closed_words(config, lang):
    levels = (config.get("tanimlar") or defaults())["seviyeler"]
    out = {}
    for code, words in CLOSED_WORDS[lang].items():
        if not levels[code]["acik"]:
            out.update(words)
    return out


def rename_text(text, names):
    """Metindeki seviye adını tam sözcük olarak değiştirir (büyük/küçük harf korunur)."""
    words = {a: b for old, new in names.items() for a, b in ((lower(old), lower(new)), (old, new))}
    if not words:
        return text
    # Tek geçişte, uzun ad önce: "Müdürlük altı" eşleşince içindeki "Müdürlük" ayrıca değişmez.
    pattern = "|".join(map(re.escape, sorted(words, key=len, reverse=True)))
    return re.sub(rf"(?<!\w)(?:{pattern})(?!\w)", lambda m: words[m[0]], text)


def rename_files(paths, config, lang="tr"):
    """Rapor dosya adlarının başındaki seviye: Mudurluk_01_… → Bolge_01_…; kapalı seviyede Genel/Rapor."""
    levels = (config.get("tanimlar") or defaults())["seviyeler"]
    plain = str.maketrans("çğıöşüÇĞİÖŞÜâîû", "cgiosuCGIOSUaiu")
    out = []
    for path in map(Path, paths):
        name = path.name
        for code, prefix, closed in (("mudurluk", "Mudurluk_", "Rapor_"), ("direktorluk", "Direktorluk_", "")):
            if name.startswith(prefix):
                level = levels[code]
                own = re.sub(r"[^\w-]", "_", level["ad"].translate(plain)) + "_" if level["acik"] else closed
                if level["acik"] and level["ad"] == LEVELS[code][1]:
                    own = prefix
                name = own + name[len(prefix):]
                break
        if lang == "en":
            for a, b in (("Mudurluk_", "Division_"), ("Direktorluk_Genel_", "Directorate_General_"), ("Direktorluk_", "Directorate_"),
                         ("Genel_", "General_"), ("Rapor_", "Report_")):
                if name.startswith(a):
                    name = b + name[len(a):]
                    break
            name = name.replace("_Aylar_", "_Months_")
        out.append(path.rename(path.with_name(name)) if name != path.name else path)
    return out


def lower(text):
    return text.translate(str.maketrans("İI", "iı")).lower()


def renames_report(config, lang="tr"):
    """rename_report raporu yeniden kaydedecek mi?"""
    return bool(renames(config) or closed_words(config, lang))


def rename_report(path, config, lang="tr"):
    """Yazılmış raporda seviye adları; kaynak adları (bölüm, müdürlük…) ve kimlik sayfası değişmez."""
    names = renames(config)
    closed = closed_words(config, lang)
    if not names and not closed:
        return
    from openpyxl import load_workbook

    import butce, rapor_dili

    if lang == "en":
        names = {rapor_dili.tr(a): b for a, b in names.items()}
    names |= closed

    own = set(config["bolumler"])
    for m in config["bolumler"].values():
        own.update(v for v in m.values() if isinstance(v, str))

    def convert(text):
        return text if text in own else rename_text(text, names)

    book = load_workbook(path)
    try:
        sheets = {s.title: rename_text(s.title, names)[:31] for s in book.worksheets if s.title != rapor_dili.INTERNAL}
        rapor_dili.apply(book, {a: b for a, b in sheets.items() if a != b}, convert)
        butce.save_report(book, Path(path))
    finally:
        book.close()
