"""Kaynak dosyaların salt okunur önizlemesi ve "Excel'de aç" (yalnız Python sürümü).

Arayüz dosya yolu göndermez; yalnız bu modülün verdiği kimliği gönderir. Böylece uygulamanın kullanmadığı
bir dosya önizlenemez ve açılamaz. Önizleme dosyayı değiştirmez.

"Okunan" işaretleri hesap okumasıyla aynı konum fonksiyonlarından gelir (butce.sheet_columns,
butce.control_cells, butce.index_cells); önizleme için ayrı bir konum kuralı yazılmaz.
"""

from datetime import date, datetime
from pathlib import Path
import hashlib, os, subprocess, sys, zipfile

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

import ayar_dili
import butce
import configuration

SCAN_ROWS, SCAN_COLS = 2000, 1500  # taranan alan (konum.MAX_COLS ile aynı genişlik)
SHOW_CELLS = 15000  # ekrana gönderilen en çok tablo hücresi
EXCEL = {".xlsx", ".xlsm"}
SETTINGS_SHEETS = (
    "Bölüm Eşleştirme", "Gider Grupları", "Ortak Sayfalar", "Dosya ve Konum Ayarları", "Gider Eşleştirme",
)


def source_paths(data):
    """Uygulamanın kullandığı dosyalar: [(roller, yol, dönem)] (tek kaynaklar, maliyet dosyaları).

    Maliyet, ciro ve endeks aynı kitabın ayrı sayfalarında olabilir; dosya bir kez listelenir, rolleri birleşir.
    """
    root, cfg = data.root, data.config
    paths = [
        ("settings", data.settings, None),
        *((role, root / cfg[k], None) for role, k in (("control", "kontrol_dosyasi"), ("index", "endeks_dosyasi")) if cfg[k]),
    ]
    cost = []
    for path in sorted((root / cfg["maliyet_klasoru"]).glob("*.xlsx")):
        if path.name.startswith("~$"):
            continue
        try:
            period = butce.file_period(path, cfg)
        except ValueError:
            continue
        if butce.in_closing_scope(period, data.closing):
            cost.append(("cost", path, period))
    merged = {}
    for role, path, period in [*paths, *cost]:
        roles, _, old = merged.get(path.resolve(), ((), path, None))
        merged[path.resolve()] = ((*roles, role), path, period or old)
    values = list(merged.values())
    return [v for v in values if "cost" not in v[0]], [v for v in values if "cost" in v[0]]


def file_id(path):
    return hashlib.sha256(str(Path(path).resolve()).encode()).hexdigest()[:16]


def catalog(data):
    loaded = {f["path"]: f["sha256"] for f in data.fingerprint}
    single, cost = source_paths(data)
    departments = {}
    for (closing, name), snap in data.source_snapshots.items():
        departments.setdefault(snap[3], set()).add(name)
    files, seen = [], set()
    for roles, path, period in [*single, *sorted(cost, key=lambda x: (-x[2][0], -x[2][1], x[1].name))]:
        full = str(path.resolve())
        seen.add(full)
        version = None
        try:
            version = configuration.digest(path)
            status = "same" if version == loaded.get(full) else "changed"
            if full not in loaded:
                status = "new"
        except FileNotFoundError:
            status = "missing"
        except OSError:
            status = "locked"
        files.append(
            {
                "id": file_id(path),
                "role": "cost" if "cost" in roles else roles[0],
                "roles": list(roles),
                "name": path.name,
                "folder": str(path.resolve().parent),
                "period": list(period) if period else None,
                "departments": sorted(departments.get(path.name, ())),
                "status": status,
                "version": version,
            }
        )
    # Okunduktan sonra silinen ya da adı değişen maliyet dosyası da listede görünür.
    for f in data.fingerprint:
        if f["path"] not in seen:
            seen.add(f["path"])
            files.append(
                {"id": file_id(f["path"]), "role": f["role"], "roles": [f["role"]], "name": f["name"],
                 "folder": str(Path(f["path"]).parent), "period": None, "departments": [], "status": "missing",
                 "version": None}
            )
    return {"files": files, "closing": list(data.closing), "canOpen": can_open(), "loadedAt": data.loaded_at}


def resolve(data, ident):
    single, cost = source_paths(data)
    for roles, path, period in [*single, *cost]:
        if file_id(path) == ident:
            if not path.is_file():
                raise ValueError("Dosya bulunamadı. Kaynaklar'dan konumu kontrol edin: " + path.name)
            return roles, path.resolve(), period
    raise ValueError("Bu dosya uygulamanın kaynakları arasında değil. Listeyi yenileyin.")


def can_open():
    """Tarayıcı demosunda (Pyodide) Excel açılamaz; arayüz indirme gösterir."""
    return sys.platform != "emscripten"


def open_in_excel(path):
    if path.suffix.lower() not in EXCEL:
        raise ValueError("Yalnız Excel dosyaları açılabilir.")
    try:
        if sys.platform == "win32":
            os.startfile(str(path))
        else:
            subprocess.Popen(
                ["open" if sys.platform == "darwin" else "xdg-open", str(path)],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            )
    except OSError:
        raise ValueError(
            "Dosya Excel'de açılamadı. Bu bilgisayarda .xlsx dosyalarını açan bir program olmayabilir. Klasör: "
            + str(path.parent)
        ) from None


def _load(path, **options):
    try:
        return load_workbook(path, read_only=True, **options)
    except PermissionError:
        raise ValueError("Dosya şu anda okunamıyor; başka bir program kilitlemiş olabilir: " + path.name) from None
    except (zipfile.BadZipFile, KeyError, OSError):
        raise ValueError("Dosya geçerli bir Excel dosyası değil ya da bozuk: " + path.name) from None


def _sheet(data, roles, title):
    """(kullanım, rol): sayfayı okuyan ilk rol; hiçbiri okumuyorsa dosyanın ana rolü."""
    uses = [(_usage(data, role, title), role) for role in roles]
    return next((u for u in uses if u[0] == "read"), next((u for u in uses if u[0] == "ignored"), uses[-1]))


def _usage(data, role, title):
    """Sayfa programda nasıl kullanılıyor: read / ignored / unused."""
    k = butce.key(title)
    if role == "settings":
        return "read" if k in {butce.key(t) for s in SETTINGS_SHEETS for t in (s, ayar_dili.to_english(s))} else "unused"
    if role in ("control", "index"):
        section = "kontrol" if role == "control" else "endeks"
        return "read" if k == butce.key(data.config[section]["sayfa"]) else "unused"
    if k in {butce.key(s) for s in data.config["ortak_sayfalar"]}:
        return "ignored"
    return "read" if k in {butce.key(s) for s in data.config["bolumler"]} else "unused"


def _marks(data, role, sheet, period):
    """{(satır, sütun): anlam} — hesabın okuduğu hücreler."""
    marks = {}

    def put(rows, cols, meaning):
        for r in rows:
            for c in cols:
                marks[r, c] = meaning

    if role == "cost":
        cfg, actual, budget = butce.sheet_columns(sheet, data.config["maliyet"], period)
        live = [c for p, c in actual.items() if p <= period]
        _, header, _, _ = butce.excel_bounds(cfg["tarih_baslangici"], "Tarih", allow_cell=True)
        first = cfg["ilk_gider_satiri"]
        rows = range(first, first + butce.item_count(cfg))
        count = cfg.get("islem_adedi_satiri")
        put([header], [*live, *budget.values()], "date")
        put(rows, [cfg["gider_sutunu"]], "name")
        put(rows, live, "actual")
        put(rows, budget.values(), "budget")
        if not count:
            return marks
        indicators = [*data.staff_rows(sheet, cfg), count] if period == data.closing else [count]
        put(indicators, [cfg.get("gosterge_adi_sutunu", cfg["gider_sutunu"])], "name")
        put(indicators, [*live, *budget.values()], "count")
    elif role == "control":
        directors = butce.control_directors(data.config)
        area = butce.control_cells(sheet, data.config["kontrol"], data.budget_year, directors)
        title = data.config["kontrol"].get("etiket_sutunu")
        put([area["header"]], [*area["actual"].values(), *area["budget"].values()], "date")
        put([area["header"] + 1], area["actual"].values(), "actual")
        put([area["header"] + 1], area["budget"].values(), "budget")
        lines = [r for _, _, r in area["rows"]]
        put(lines, [title], "name")
        put(lines, area["actual"].values(), "actual")
    elif role == "index":
        top, left, cols, rows = butce.index_cells(sheet, data.config["endeks"])
        put([top], cols, "date")
        put(rows, [left], "name")
        put(rows, cols, "actual")
    return marks


def _value(cell):
    """[tür, değer]: n sayı, p yüzde, d tarih, m ay başlığı, e Excel hatası, b mantıksal, s metin."""
    v = cell.value
    if isinstance(v, bool):
        return "b", v
    if isinstance(v, (int, float)):
        return ("p" if "%" in (cell.number_format or "") else "n"), v
    if isinstance(v, (date, datetime)):
        if isinstance(v, datetime) and (v.hour or v.minute or v.second):
            return "s", v.strftime("%d.%m.%Y %H:%M")
        day = "d" in (cell.number_format or "").lower()
        return ("d" if day else "m"), v.strftime("%Y-%m-%d")
    text = str(v)
    return ("e" if cell.data_type == "e" else "s"), text[:500]


def preview(data, ident, title=None):
    roles, path, period = resolve(data, ident)
    book = _load(path, data_only=True)
    try:
        sheets = [
            {"name": s.title, "usage": _sheet(data, roles, s.title)[0]}
            for s in book.worksheets
            if s.sheet_state == "visible" or _sheet(data, roles, s.title)[0] == "read"
        ]
        if not sheets:
            raise ValueError("Dosyada görünen çalışma sayfası yok: " + path.name)
        names = [s["name"] for s in sheets]
        if title is not None and title not in names:
            raise ValueError("Sayfa dosyada bulunamadı. Listeyi yenileyin: " + str(title))
        title = title or next((s["name"] for s in sheets if s["usage"] == "read"), names[0])
        usage, role = _sheet(data, roles, title)
        source = book[title]
        source.reset_dimensions()  # Dosyada yazan boyut yanlış olabilir
        copy = Workbook().active
        copy.title = "Onizleme"
        cells, more_rows, more_cols = {}, False, False
        for r, row in enumerate(source.iter_rows(max_row=SCAN_ROWS + 1), 1):
            if r > SCAN_ROWS:
                more_rows = True
                break
            for cell in row:
                if cell.value is None or cell.value == "":
                    continue
                if cell.column > SCAN_COLS:
                    more_cols = True
                    break
                cells[cell.row, cell.column] = _value(cell)
                copy.cell(cell.row, cell.column).value = None if cell.data_type == "e" else cell.value
    finally:
        book.close()

    marks, note = {}, None
    if usage == "read" and role != "settings":
        try:
            marks = _marks(data, role, copy, period)
        except (ValueError, KeyError, TypeError, StopIteration) as error:
            note = "Okunan hücreler bu sayfada işaretlenemedi: " + (
                str(error) if isinstance(error, ValueError) else "eski satır/sütun düzeni kullanılıyor."
            )

    # Formülü olup sonucu kaydedilmemiş okunan hücreler: ekranda boş görünmesinin nedeni söylenir.
    pending = {p for p in marks if p not in cells}
    uncached = set()
    if pending:
        formulas = _load(path, data_only=False)
        try:
            sheet = formulas[title]
            sheet.reset_dimensions()
            lo, hi = min(r for r, _ in pending), max(r for r, _ in pending)
            for row in sheet.iter_rows(min_row=lo, max_row=hi):
                for cell in row:
                    if cell.value is not None and (cell.row, cell.column) in pending and cell.data_type == "f":
                        uncached.add((cell.row, cell.column))
        finally:
            formulas.close()
    for p in uncached:
        cells[p] = ("f", "")

    cols = sorted({c for _, c in cells})
    rows = sorted({r for r, _ in cells})
    limit = max(1, SHOW_CELLS // max(1, len(cols)))
    if len(rows) > limit:
        rows, more_rows = rows[:limit], True
    shown = set(rows)
    table = {r: [] for r in rows}
    for (r, c), (kind, value) in sorted(cells.items()):
        if r in shown:
            table[r].append([c, kind, value, marks.get((r, c), "")])
    return {
        "id": ident,
        "role": role,
        "name": path.name,
        "sheets": sheets,
        "sheet": title,
        "usage": usage,
        "columns": [[c, get_column_letter(c)] for c in cols],
        "rows": [[r, table[r]] for r in rows],
        "truncated": more_rows or more_cols,
        "uncached": len(uncached),
        "marked": sum(1 for p in marks if p in cells and p[0] in shown),
        "note": note,
    }
