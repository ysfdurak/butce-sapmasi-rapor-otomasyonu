"""Tanımlar ekranının arkası: dosyaları tarar, önerir, denetler ve Ayarlar.xlsx'e yazar.

Akış: scan (hangi sayfa ne) → kullanıcı düzeltir → check (geçici kopyayla tam okuma, toplamlar) → save (yedek, atomik).
Kaynak dosyalar yalnız okunur. Program tahmin eder, kullanıcı onaylar: hiçbir öneri onaysız kaydedilmez.
"""

from datetime import datetime
from pathlib import Path
from tempfile import NamedTemporaryFile, TemporaryDirectory
import os, shutil

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

import ayar_dili, butce, configuration, konum, tanimlar

ROLES = ("cost", "control", "index", "ignore")
TITLE_HINTS = {"control": ("ciro", "kontrol", "gelir", "satış", "satis", "hasılat"), "index": ("endeks", "enflasyon", "tüfe", "üfe")}
GROUP_HINTS = (
    ("Personel Giderleri", ("ücret", "maaş", "prim", "mesai", "sgk", "kıdem", "ihbar", "yemek", "servis", "yan hak", "personel", "işveren")),
    ("Tesis Giderleri", ("kira", "elektrik", "su ", "doğalgaz", "ısınma", "güvenlik", "temizlik", "aidat", "sigorta")),
    ("Bakım Giderleri", ("bakım", "onarım", "yedek parça")),
    ("Taşıma Giderleri", ("taşıma", "nakliye", "akaryakıt", "kargo", "navlun")),
)
OTHER_GROUP = "Operasyon Giderleri"
MAX_FILES, MAX_ROWS = 200, 1000


def suggest_group(name):
    text = konum.key(name) + " "
    if "forklift" in text or "ekipman" in text:
        return OTHER_GROUP
    return next((g for g, words in GROUP_HINTS if any(w in text for w in words)), OTHER_GROUP)


def _folder(value):
    path = Path(str(value or "").strip()).expanduser()
    if not str(value or "").strip() or not path.is_dir():
        raise ValueError("Maliyet klasörü bulunamadı: " + str(value or ""))
    return path.resolve()


def _last_month(sheet_cells, layout):
    """Gerçekleşen bloğunda tutarı olan son ay: adında ay olmayan dosya için kapanış önerisi."""
    left, header, _, _ = butce.excel_bounds(layout["tarih_baslangici"], "Tarih", allow_cell=True)
    last = None
    col = left
    while konum.is_date(sheet_cells.get((header, col))):
        rows = range(layout["ilk_gider_satiri"], layout["ilk_gider_satiri"] + layout.get("gider_kalem_sayisi", 1))
        if any(konum.is_number(sheet_cells.get((r, col))) and sheet_cells[r, col] for r in rows):
            last = max(filter(None, (last, butce.index_period(sheet_cells[header, col]))))
        col += 1
    return last


def _guess(title, cells):
    cost = konum.cost_layout(None, cells)
    if cost.get("ilk_gider_satiri") and cost.get("gider_kalem_sayisi"):
        n = cost["gider_kalem_sayisi"]
        return "cost", f"{n} gider satırı, gerçekleşen ve bütçe ayları bulundu", cost
    index = konum.index_layout(None, cells)
    if index:
        return "index", f"Endeks tablosu: {index['endeks_araligi']}", index
    control = konum.control_layout(None, cells)
    if control.get("ciro_baslangici"):
        return "control", f"Aylık tutarların başladığı hücre: {control['ciro_baslangici']}", control
    if "tarih_baslangici" in cost:
        return "ignore", "Aylar var ama gider satırları bulunamadı", {}
    return "ignore", "Tanınan bir tablo yok", {}


def scan(folder, extra=()):
    """Klasördeki ve ayrıca seçilen dosyaların sayfaları, önerilen rolleri ve gider adları."""
    if not str(folder or "").strip():
        raise ValueError("Önce maliyet dosyalarının klasörünü seçin.")
    folder = _folder(folder)
    files = list(butce.cost_files(folder))
    if len(files) > MAX_FILES:
        raise ValueError(f"Klasörde {len(files)} Excel dosyası var; yalnız bütçe dosyalarının olduğu klasörü seçin.")
    paths = [(p, True) for p in files]
    for value in extra:
        path = Path(str(value or "").strip()).expanduser()
        if not str(value or "").strip():
            continue
        if not path.is_file() or path.suffix.lower() != ".xlsx":
            raise ValueError("Excel dosyası bulunamadı: " + str(value))
        if path.resolve() not in {p.resolve() for p, _ in paths}:
            paths.append((path.resolve(), False))
    if not files:
        raise ValueError("Klasörde .xlsx dosyası yok: " + str(folder))
    sheets, listing, periods, guessed = {}, [], [], []
    names = {}
    for path, inside in paths:
        try:
            period = butce.filename_period(path)
        except ValueError:
            period = None
        try:
            book = load_workbook(path, read_only=True, data_only=True)
        except Exception:
            raise ValueError("Dosya okunamadı (bozuk, parolalı ya da başka programda kilitli): " + path.name) from None
        try:
            for ws in book.worksheets:
                if ws.sheet_state != "visible":
                    continue
                ws.reset_dimensions()
                cells = konum.grid(ws)
                role, reason, layout = _guess(ws.title, cells)
                entry = sheets.setdefault(konum.key(ws.title), {"title": ws.title, "files": [], "guesses": []})
                entry["files"].append({"name": path.name, "path": str(path.resolve()), "inside": inside,
                                       "period": list(period) if period else None})
                entry["guesses"].append((role, reason))
                if role == "cost":
                    if period:
                        periods.append(period)
                    last = _last_month(cells, layout)
                    if last:
                        guessed.append(last)
                    if period is None or period == max(periods):
                        first = layout["ilk_gider_satiri"]
                        names[ws.title] = [cells[r, layout["gider_sutunu"]].strip()
                                           for r in range(first, first + layout["gider_kalem_sayisi"])]
        finally:
            book.close()
        listing.append({"name": path.name, "inside": inside, "period": list(period) if period else None})
    result = []
    for entry in sheets.values():
        roles = [g[0] for g in entry["guesses"]]
        role = max(set(roles), key=lambda r: (roles.count(r), -ROLES.index(r)))
        reason = next(g[1] for g in entry["guesses"] if g[0] == role)
        del entry["guesses"]
        result.append({**entry, "role": role, "reason": reason})
    # Ciro ve endeks tek sayfadır; birden çok aday varsa adından seçilir, kalanlar kullanıcıya bırakılır.
    for role in ("control", "index"):
        found = [s for s in result if s["role"] == role]
        if len(found) > 1:
            best = next((s for s in found if any(h in konum.key(s["title"]) for h in TITLE_HINTS[role])), None)
            for s in found:
                if s is not best:
                    s["role"], s["reason"] = "ignore", "Birden çok aday var; doğruysa siz seçin"
    closing = max(periods) if periods else (max(guessed) if guessed else None)
    return {
        "folder": str(folder),
        "files": listing,
        "sheets": result,
        "closing": list(closing) if closing else None,
        "unnamed": [f["name"] for f in listing if f["inside"] and f["period"] is None],
        **_items(names),
    }


def _items(names):
    """Gider satırları sırayla kodlanır; bölümler arasında sıra farklıysa toplam yanlış olur, bu yüzden söylenir."""
    if not names:
        return {"items": [], "conflicts": []}
    first, base = next(iter(names.items()))
    conflicts = []
    for title, own in names.items():
        if [konum.key(n) for n in own] != [konum.key(n) for n in base]:
            i = next((i for i, (a, b) in enumerate(zip(own, base)) if konum.key(a) != konum.key(b)), min(len(own), len(base)))
            conflicts.append(
                f"{title}: {i + 1}. gider '{own[i] if i < len(own) else 'yok'}', {first} sayfasında "
                f"'{base[i] if i < len(base) else 'yok'}'"
            )
    return {"items": [{"code": i, "source": n} for i, n in enumerate(base, 1)], "conflicts": conflicts}


def state(data):
    """Yüklü ayarın Tanımlar ekranındaki hâli."""
    cfg = data.config
    sources = cfg["tanimlar"]["kaynak"]
    extra = [str((data.root / cfg[k]).resolve()) for c, k in tanimlar.SOURCES.items() if sources[c] == tanimlar.SEPARATE and cfg[k]]
    found = scan(data.root / cfg["maliyet_klasoru"], extra)
    key = butce.key
    roles = {key(n): "cost" for n in cfg["bolumler"]}
    if cfg["kontrol_dosyasi"]:
        roles[key(cfg["kontrol"]["sayfa"])] = "control"
    if cfg["endeks_dosyasi"]:
        roles[key(cfg["endeks"]["sayfa"])] = "index"
    ignored = {key(n) for n in cfg["ortak_sayfalar"]}
    for s in found["sheets"]:
        k = key(s["title"])
        s["new"] = k not in roles and k not in ignored
        if not s["new"]:
            s["role"] = roles.get(k, "ignore")
    labels = {code: label for code, (label, _) in data.catalog.items()}
    items = found["items"] or [{"code": c, "source": n} for c, n in labels.items()]
    for item in items:
        target, name = cfg["gider_eslestirme"].get(item["code"], (item["code"], item["source"]))
        item["name"] = name
        item["group"] = next((g for a, b, g in cfg["gider_gruplari"] if a <= target <= b), "")
    levels = {ui: cfg["tanimlar"]["seviyeler"][code] for code, (ui, _) in tanimlar.LEVELS.items()}
    return {
        **found,
        "mode": "edit",
        "settings": str(data.settings),
        "fingerprint": configuration.digest(data.settings),
        "closing": list(data.closing),
        "extra": extra,
        "levels": levels,
        "departments": [
            {"name": n, "director": m["direktorluk"], "manager": m["mudurluk"], "submanager": m["mudurluk_alti"],
             "location": m["lokasyon"], "control": m["kontrol_bolumu"], "index": m["endeks"]}
            for n, m in cfg["bolumler"].items()
        ],
        "items": items,
        "controlNames": sorted({name for _, name in data.controls}),
        "indexNames": sorted({name for name, _ in data.indices}),
    }


def blank(result, settings):
    """Yeni şirket: taramadan çıkan ilk öneriler."""
    for item in result["items"]:
        item["name"], item["group"] = item["source"], suggest_group(item["source"])
    return {
        **result,
        "mode": "new",
        "settings": str(settings),
        "levels": {ui: {"ad": name, "acik": ui == "manager"} for ui, name in tanimlar.LEVELS.values()},
        "departments": [],
    }


def _text(value, where, required=True, limit=100):
    text = " ".join(str(value if value is not None else "").split())
    if required and not text:
        raise ValueError(where + " boş bırakılamaz")
    if len(text) > limit or text.startswith("="):
        raise ValueError(f"{where}: en çok {limit} karakterlik, '=' ile başlamayan bir ad yazın")
    return text


def _normalize(payload):
    """Ekrandan gelen tanımı doğrular; dönen sözlük yalnız bilinen alanları taşır."""
    if not isinstance(payload, dict) or not all(isinstance(payload.get(k), list) for k in ("sheets", "departments", "items")):
        raise ValueError("Tanım eksik. Dosyaları yeniden tarayın.")
    if max(len(payload[k]) for k in ("sheets", "departments", "items")) > MAX_ROWS:
        raise ValueError(f"En çok {MAX_ROWS} satır tanımlanabilir.")
    closing = payload.get("closing")
    if not isinstance(closing, list) or len(closing) != 2 or any(type(v) is not int for v in closing) or not 1 <= closing[1] <= 12:
        raise ValueError("Kapanış yılı ve ayını yazın.")
    folder = _folder(payload.get("folder"))
    definitions = tanimlar.defaults()
    definitions["ozel"] = True
    for code, (ui, default) in tanimlar.LEVELS.items():
        level = (payload.get("levels") or {}).get(ui) or {}
        is_open = level.get("acik") is True
        definitions["seviyeler"][code] = {
            "ad": tanimlar.level_name(level.get("ad"), default) if is_open else default, "acik": is_open,
        }
    tanimlar.validate(definitions)
    roles = {}
    for s in payload["sheets"]:
        if s.get("role") not in ROLES:
            raise ValueError("Sayfa için bir seçim yapın: " + str(s.get("title")))
        roles[_text(s.get("title"), "Sayfa adı")] = s["role"]
    cost = [t for t, r in roles.items() if r == "cost"]
    if not cost:
        raise ValueError("En az bir sayfayı 'Bölüm gideri' olarak seçin.")
    for role, name in (("control", "Ciro"), ("index", "Endeks")):
        if sum(r == role for r in roles.values()) > 1:
            raise ValueError(f"{name} için yalnız bir sayfa seçilebilir.")
    departments = {}
    for row in payload["departments"]:
        name = _text(row.get("name"), "Bölüm adı")
        if name in departments:
            raise ValueError("Bölüm iki kez yazılmış: " + name)
        departments[name] = row
    missing = [t for t in cost if t not in departments]
    if missing:
        raise ValueError("Organizasyon adımında tanımsız bölüm: " + ", ".join(missing))
    rows = []
    for name in [n for n in departments if n in cost]:
        row = departments[name]
        values = {}
        for code, (ui, default) in tanimlar.LEVELS.items():
            level = definitions["seviyeler"][code]
            values[code] = _text(row.get(ui), f"{name} › {level['ad']}") if level["acik"] else tanimlar.FILL[code]
        rows.append([name, values["mudurluk"], values["direktorluk"], _text(row.get("index"), "Endeks adı", False) or None,
                     values["lokasyon"], _text(row.get("control"), "Kontrol adı", False) or name, values["mudurluk_alti"]])
    return {"ingilizce": payload.get("lang") == "en", "closing": tuple(closing), "folder": folder, "tanimlar": definitions, "roles": roles, "departments": rows,
            "items": _expenses(payload["items"])}


def _expenses(items):
    """Aynı adı alan giderler birleşir: küçük kod hedef olur. Gruplar kod aralığına çevrilir."""
    seen, targets, groups, mapping = set(), {}, {}, []
    clean = []
    for item in sorted(items, key=lambda x: x.get("code") if type(x.get("code")) is int else 0):
        code = item.get("code")
        if type(code) is not int or code < 1 or code in seen:
            raise ValueError("Gider listesi geçersiz. Dosyaları yeniden tarayın.")
        seen.add(code)
        source = _text(item.get("source"), f"{code}. gider")
        clean.append((code, source, _text(item.get("name") or source, f"{code}. gider"),
                      _text(item.get("group"), f"{source} › Gider grubu", False)))
    for code, _, name, group in clean:
        target = targets.setdefault(name, code)
        if target != code and group and groups.get(target) and groups[target] != group:
            raise ValueError(f"'{name}' altında birleşen giderlerin grubu aynı olmalı.")
        groups[target] = groups.get(target) or group
    shared = {t for t in targets.values() if sum(targets[n] == t for _, _, n, _ in clean) > 1}
    for code, source, name, _ in clean:
        if name != source or targets[name] in shared:
            mapping.append([code, targets[name], name])
    ranges = []
    for code in sorted(groups):
        if not groups[code]:
            continue
        if ranges and ranges[-1][2] == groups[code] and not any(ranges[-1][1] < c < code and groups.get(c) != groups[code] for c in groups):
            ranges[-1][1] = code
        else:
            ranges.append([code, code, groups[code]])
    return {"mapping": mapping, "groups": ranges}


def _locate(value, found):
    """Ciro ve endeksin yeri: kapanış ayının maliyet dosyası, ayrı dosya ya da yok."""
    cost_files = set()
    for s in found["sheets"]:
        if value["roles"].get(s["title"]) == "cost":
            cost_files.update(f["path"] for f in s["files"])
    unnamed = any(f["period"] is None for s in found["sheets"] for f in s["files"] if f["path"] in cost_files)
    value["tanimlar"]["adsiz"] = unnamed
    places = {}
    for code, role in (("kontrol", "control"), ("endeks", "index")):
        title = next((t for t, r in value["roles"].items() if r == role), None)
        sheet = next((s for s in found["sheets"] if s["title"] == title), None)
        if title is None or sheet is None:
            value["tanimlar"]["kaynak"][code] = tanimlar.NONE
            places[code] = (None, None)
            continue
        own = [f for f in sheet["files"] if f["path"] not in cost_files]
        if own:
            value["tanimlar"]["kaynak"][code] = tanimlar.SEPARATE
            places[code] = (title, Path(max(own, key=lambda f: (f["period"] or [0, 0], f["name"]))["path"]))
        else:
            value["tanimlar"]["kaynak"][code] = tanimlar.CLOSING
            places[code] = (title, None)
    return places


def _relative(path, base):
    try:
        return path.relative_to(base).as_posix() if base else str(path)
    except ValueError:
        return str(path)


def _fill(sheet, rows, width):
    for row in sheet.iter_rows(min_row=5, max_col=width):
        for c in row:
            c.value = None
    for r, row in enumerate(rows, 5):
        for c, v in enumerate(row, 1):
            sheet.cell(r, c, v)


TEMPLATE = {
    "Bölüm Eşleştirme": ("Her maliyet sayfası için bir satır.", ("Maliyet sayfası / bölüm", "Müdürlük", "Kontrol direktörlüğü",
                         "Endeks dosyasındaki bölüm", "Lokasyon", "Kontrol bölümü", "Müdürlük altı")),
    "Gider Grupları": ("Başlangıç ve bitiş indeksleri aralığa dahildir.", ("İlk indeks", "Son indeks", "Gider grubu")),
    "Ortak Sayfalar": ("Rapor dışında bırakılacak sayfalar.", ("Sayfa adı",)),
    "Dosya ve Konum Ayarları": ("Konum satırı yoksa yerler dosyadan bulunur.", ("Alan", "Ayar kodu", "Değer", "Açıklama")),
    "Gider Eşleştirme": ("Aynı rapor indeksine bağlanan kaynak giderler toplanır.", ("Kaynak sıra indeksi", "Rapor indeksi", "Rapor gider adı")),
}

TEMPLATE_EN = {
    "Bölüm Eşleştirme": "One row for each cost sheet.",
    "Gider Grupları": "The first and last index are included.",
    "Ortak Sayfalar": "Sheets left out of the report.",
    "Dosya ve Konum Ayarları": "Without a location row, the position is found in the file.",
    "Gider Eşleştirme": "Source costs with the same report index are added together.",
}


def _new_book(english=False):
    book = Workbook()
    book.remove(book.active)
    for title, (note, headers) in TEMPLATE.items():
        if english:
            note, title, headers = TEMPLATE_EN[title], ayar_dili.to_english(title), [ayar_dili.to_english(h) for h in headers]
        sheet = book.create_sheet(title)
        sheet["A1"], sheet["A2"] = title, note
        sheet["A1"].font = Font(bold=True, size=15)
        for c, h in enumerate(headers, 1):
            sheet.cell(4, c, h).font = Font(bold=True)
            sheet.column_dimensions[get_column_letter(c)].width = 28
        sheet.freeze_panes = "A5"
    return book


def _build(value, found, original, base):
    """Tanımları kitaba yazar; var olan ayar dosyasında yalnız ilgili satırlar değişir."""
    places = _locate(value, found)
    book = load_workbook(original) if original else _new_book(value.get("ingilizce"))
    _fill(ayar_dili.sheet(book, "Bölüm Eşleştirme"), value["departments"], 7)
    _fill(ayar_dili.sheet(book, "Gider Grupları"), value["items"]["groups"], 3)
    _fill(ayar_dili.sheet(book, "Ortak Sayfalar"), [[t] for t, r in value["roles"].items() if r != "cost"], 1)
    say = ayar_dili.to_english if ayar_dili.is_english(book) else (lambda text: text)
    if not ayar_dili.sheet_name(book, "Gider Eşleştirme"):
        book.create_sheet(say("Gider Eşleştirme"))
    _fill(ayar_dili.sheet(book, "Gider Eşleştirme"), value["items"]["mapping"], 3)
    sheet = ayar_dili.sheet(book, "Dosya ve Konum Ayarları")
    old = [list(r) for r in sheet.iter_rows(min_row=5, max_col=4, values_only=True) if r[1] not in (None, "")]
    for r in old:
        r[0], r[1] = ayar_dili.area(r[0]), ayar_dili.code(r[1])
    current = {(r[0], r[1]): r[2] for r in old}
    root = Path(original).parent if original else None

    def absolute(v):
        path = Path(str(v or ""))
        return (path if path.is_absolute() or root is None else root / path).resolve()

    wanted = {("Dosyalar", "maliyet_klasoru"): _relative(value["folder"], base)}
    stale = set()
    if root and absolute(current.get(("Dosyalar", "maliyet_klasoru"))) != value["folder"]:
        stale.add("Maliyet")  # başka klasör, başka düzen olabilir: konumlar yeniden bulunur
    elif root:
        wanted["Dosyalar", "maliyet_klasoru"] = current["Dosyalar", "maliyet_klasoru"]
    for code, section in (("kontrol", "Kontrol"), ("endeks", "Endeks")):
        title, path = places[code]
        k = ("Dosyalar", tanimlar.SOURCES[code])
        before = current.get((section, "sayfa"))
        if path is not None:
            same = root and absolute(current.get(k)) == path
            wanted[k] = current[k] if same else _relative(path, base)
        else:
            wanted[k] = current.get(k) or value["tanimlar"]["kaynak"][code]
        wanted[section, "sayfa"] = title or before or section
        if root and title and butce.key(before) != butce.key(title):
            stale.add(section)
    wanted["Kontrol", "tolerans"] = current.get(("Kontrol", "tolerans"), 0.01)
    rows = [r for r in old if not (r[0] in stale and r[1] not in ("sayfa", "tolerans"))]
    for (section, code), v in wanted.items():
        row = next((r for r in rows if (r[0], r[1]) == (section, code)), None)
        if row:
            row[2] = v
        else:
            rows.append([section, code, v, None])
    _fill(sheet, [[say(r[0]), say(r[1]), say(r[2]) if r[2] in tuple(ayar_dili.VALUES) else r[2], *r[3:]] for r in rows], 4)
    tanimlar.write(book, value["tanimlar"])
    return book


def _rescan(value, payload):
    return scan(value["folder"], payload.get("extra") or [])


def check(payload, factory):
    """Geçici ayarla tam okuma: kaydetmeden önce kullanıcının göreceği toplamlar."""
    value = _normalize(payload)
    found = _rescan(value, payload)
    original = Path(payload["settings"]) if payload.get("mode") == "edit" else None
    with TemporaryDirectory(prefix="butce_tanim_") as folder:
        book = _build(value, found, original, None)
        path = Path(folder) / "Ayarlar.xlsx"
        if original:  # göreli kaynak yolları geçici klasörde de aynı dosyayı göstersin
            for row in ayar_dili.sheet(book, "Dosya ve Konum Ayarları").iter_rows(min_row=5, max_col=3):
                if ayar_dili.area(row[0].value) == "Dosyalar" and row[2].value and ayar_dili.option(row[2].value) != tanimlar.NONE:
                    p = Path(str(row[2].value))
                    row[2].value = str(p if p.is_absolute() else (original.parent / p).resolve())
        book.save(path)
        data = factory(path, value["closing"])
        return summary(data, found)


def summary(data, found=None):
    result = data.query({})
    names = data.departments
    months = list(range(1, data.closing_month + 1))
    year = data.budget_year
    rows = []
    for n in names:
        rows.append([n, data.config["bolumler"][n]["mudurluk"], data.aggregate([n], [year], months),
                     data.aggregate([n], [year], months, "budget"), (data.closing, n) in data.snapshots])
    meta = data.meta()
    checks = result["audit"]["checks"]
    # Otomatik bulunan hücre adresleri ayar kodudur; burada yalnız kullanıcıyı ilgilendiren notlar gösterilir.
    notes = [w for w in data.warnings if "Konum otomatik bulundu" not in str(w[-1])]
    return {
        "departments": rows,
        "actual": data.aggregate(names, [year], months),
        "budget": data.aggregate(names, [year], months, "budget"),
        "revenue": butce.total(data.revenue.get((year, m)) for m in months),
        "closing": list(data.closing),
        "features": meta["features"],
        "levels": meta["levels"],
        "filters": [k for k, v in meta["options"].items() if k not in ("year", "month") and len(v) > 1],
        "checks": [sum(r[7] == "Doğrulandı" for r in checks), len(checks)],
        "warnings": [" · ".join(str(x) for x in w if x) for w in notes][:30],
        "warningCount": len(notes),
        "conflicts": (found or {}).get("conflicts", []),
    }


def save(payload, factory):
    """Doğrular, yedekler ve atomik olarak yazar. Yeni şirkette var olan dosyanın üzerine yazmaz."""
    value = _normalize(payload)
    raw = str(payload.get("settings") or "").strip()
    target = Path(raw).expanduser()
    if not raw or target.suffix.lower() != ".xlsx" or not target.is_absolute():
        raise ValueError("Ayar dosyasının tam yolunu .xlsx uzantısıyla yazın.")
    target = target.resolve()
    edit = payload.get("mode") == "edit"
    if edit and (not target.is_file() or configuration.digest(target) != payload.get("fingerprint")):
        raise ValueError("Ayar dosyası siz düzenlerken değişti. Tanımlar ekranını yeniden açın; dosyanın üzerine yazılmadı.")
    if not edit and target.exists():
        raise ValueError("Bu adda bir dosya var; üzerine yazılmadı. Başka bir ad verin: " + target.name)
    if target.parent == value["folder"]:
        raise ValueError("Ayar dosyasını maliyet klasörünün dışına kaydedin; içinde olursa gider dosyası sanılır.")
    found = _rescan(value, payload)
    target.parent.mkdir(parents=True, exist_ok=True)
    book = _build(value, found, target if edit else None, target.parent)
    temp = backup = None
    try:
        with NamedTemporaryFile(dir=target.parent, prefix=".butce_tanim_", suffix=".xlsx", delete=False) as f:
            temp = Path(f.name)
        book.save(temp)
        candidate = factory(temp, value["closing"])
        if edit:
            if configuration.digest(target) != payload["fingerprint"]:
                raise ValueError("Ayar dosyası işlem sırasında değişti; üzerine yazılmadı.")
            folder = target.parent / "Ayar_Yedekleri"
            folder.mkdir(exist_ok=True)
            backup = folder / (target.stem + "_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f") + ".xlsx")
            shutil.copy2(target, backup)
            configuration.replace_settings(temp, target)
        else:
            if target.exists():
                raise ValueError("Bu adda bir dosya var; üzerine yazılmadı: " + target.name)
            os.replace(temp, target)
        temp = None
        configuration.adopt(candidate, target)
        return candidate, str(backup) if backup else None
    finally:
        book.close()
        if temp is not None:
            temp.unlink(missing_ok=True)
