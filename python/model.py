"""Excel-independent dashboard calculations. Monetary arithmetic stays Decimal."""

from pathlib import Path
from decimal import Decimal
from datetime import datetime
from collections import defaultdict
import hashlib
import butce
import tanimlar
from openpyxl import load_workbook
from personel import budget_values

D = Decimal
MONTHS = butce.MONTHS


def total(values):
    return butce.total(values)


def sub(a, b):
    return butce.delta(a, b)


def div(a, b):
    return butce.ratio(a, b)


def mul(a, b):
    return a * b if a is not None and b is not None else None


def million(a):
    return a / D(1000000) if a is not None else None


def positive(a):
    return a is not None and a > 0


def present(a):
    return a is not None


def change(a, b):
    gap = sub(a, b)
    return {"value": gap, "rate": div(gap, b)}


def finding(department, period, file, sheet, cell, message, action, kind="Kaynak"):
    """Kontrol merkezi satırı: sorunun dosyası, sayfası ve hücresi ayrı alanlarda durur."""
    return {
        "kind": kind,
        "department": department,
        "period": period,
        "file": str(file),
        "sheet": sheet,
        "cell": cell,
        "message": message,
        "action": action,
    }


class Dataset:
    def __init__(self, settings, closing, progress=None):
        progress = progress or (lambda message: None)
        progress("Ayarlar okunuyor")
        self.settings = Path(settings).expanduser().resolve()
        self.root = self.settings.parent
        self.closing = tuple(closing)
        self.config = butce.read_settings(self.settings, self.closing)
        self.budget_year, self.closing_month = self.closing
        if not (1901 <= self.budget_year <= 9998 and 1 <= self.closing_month <= 12):
            raise ValueError("Geçersiz kaynak kapanışı.")
        from workspace import inventory

        before = inventory(self)
        self.warnings = butce.auto_layout_warnings(self.config)
        progress("Maliyet dosyaları okunuyor")
        self.snapshots = butce.read_snapshots(
            self.root / self.config["maliyet_klasoru"],
            self.config,
            self.closing,
            self.warnings,
            progress=progress,
        )
        # Karşılaştırma bütçesi (Ayarlar › Rapor › karsilastirma_butcesi) Excel raporlarıyla aynı uygulanır:
        # "İlk bütçe" seçiliyse panodaki bütçe de ilk kapanış dosyasınınkidir. Revizyonlar kaynak dosyalardan hesaplanır.
        import analiz, surum

        self.budget_basis = surum.comparison(analiz.settings(self.config))
        self.source_snapshots = self.snapshots
        if self.budget_basis == surum.FIRST:
            self.snapshots = surum.with_first_budget(self.config, self.source_snapshots, self.closing)
        progress("Ciro ve dip toplam kaynakları okunuyor")
        self.control_cells = {}
        self.revenue, self.controls, self.revenue_budget = butce.read_control(
            butce.source_file(self.root, self.config, "kontrol_dosyasi"),
            self.config["kontrol"],
            self.budget_year,
            butce.control_directors(self.config),
            self.control_cells,
        )
        progress("Endeks okunuyor")
        self.indices = butce.read_indices(butce.source_file(self.root, self.config, "endeks_dosyasi"), self.config["endeks"])
        self.departments = list(self.config["bolumler"])
        self.years = sorted(
            {
                y
                for (closing, name), snap in self.snapshots.items()
                if closing == self.closing
                for _, a, _ in snap[0].values()
                for y, m in a
                if y <= self.budget_year
            }
        )
        if not self.years:
            raise ValueError("Seçilen kapanışta okunabilir gerçekleşen veri yok.")
        self.catalog = {}
        self.records = {}
        self.sources = []
        self.staff_mismatch = []
        self.findings = []
        self.indicator_labels = {}
        for name in self.departments:
            snap = self.snapshots.get((self.closing, name))
            if not snap:
                self.warnings.append([butce.label(self.closing), name, "", "Kapanış kaynağı eksik."])
                continue
            self.sources.append({"department": name, "file": snap[3]})
            for code, (label, a, b) in snap[0].items():
                group = next(
                    (g for lo, hi, g in self.config["gider_gruplari"] if lo <= code <= hi), "Eşleşmeyen"
                )
                if code in self.catalog and self.catalog[code] != (label, group):
                    raise ValueError(f"{code}: Bölümler arasında gider adı/grubu farklı.")
                self.catalog[code] = (label, group)
        self.catalog = dict(sorted(self.catalog.items()))
        self.groups = list(dict.fromkeys(g for _, g in self.catalog.values()))
        if not self.catalog:
            raise ValueError("Gider kalemi bulunamadı.")
        progress("Personel ve işlem göstergeleri hazırlanıyor")
        self._read_indicators()
        self._check_revenue()
        progress("Geriye dönük değişiklikler karşılaştırılıyor")
        self.revisions = list(butce.revisions(self.source_snapshots, self.config, self.closing))
        if inventory(self) != before:
            raise ValueError("Kaynaklar okunurken değişti; yeniden yenileyin.")
        self.fingerprint = before
        self.loaded_at = datetime.now().isoformat(timespec="seconds")
        self.identity = hashlib.sha256(str(self.settings).encode()).hexdigest()

    def staff_rows(self, sheet, cfg):
        """İşlem adedinin üstündeki dört personel satırı; tablo başlığına taşıyor ya da hiç adı yoksa boş liste."""
        count = cfg.get("islem_adedi_satiri")
        if not count:
            return []
        rows = list(range(count - 4, count))
        if not self.config["tanimlar"]["ozel"]:
            return rows
        start = cfg.get("tarih_baslangici")
        header = butce.excel_bounds(start, "Tarih", allow_cell=True)[1] if start else 0
        column = cfg.get("gosterge_adi_sutunu", cfg.get("gider_sutunu"))
        if rows[0] <= header or not any(isinstance(sheet.cell(r, column).value, str) for r in rows):
            return []
        return rows

    def _read_indicators(self):
        self.has_count = self.has_staff = False
        books = {}
        try:
            for name in self.departments:
                snap = self.snapshots.get((self.closing, name))
                actual_cols = {}
                budget_cols = {}
                sheet = None
                if snap:
                    path = self.root / self.config["maliyet_klasoru"] / snap[3]
                    if path not in books:
                        books[path] = load_workbook(path, data_only=True)
                    sheet = books[path][name]
                    sheet_cfg, actual_cols, budget_cols = butce.sheet_columns(
                        sheet, self.config["maliyet"], self.closing
                    )
                    # İşlem adedi ve personel satırları her şirkette yoktur; olmayan gösterge boş kalır.
                    indicator_row = sheet_cfg.get("islem_adedi_satiri")
                    staff_rows = self.staff_rows(sheet, sheet_cfg)
                    self.has_count |= bool(indicator_row)
                    self.has_staff |= bool(staff_rows)
                    label_column = sheet_cfg.get("gosterge_adi_sutunu", sheet_cfg.get("gider_sutunu"))
                    labels = []
                    for r in range(indicator_row - 4, indicator_row + 1) if indicator_row else ():
                        if r != indicator_row and r not in staff_rows:
                            labels.append("")
                            continue
                        value = sheet.cell(r, label_column).value
                        label = value.strip() if isinstance(value, str) else ""
                        if not label:
                            label = f"Başlığı eksik gösterge ({sheet.cell(r,label_column).coordinate})"
                            self.warnings.append([butce.label(self.closing), name, snap[3], label])
                        labels.append(label)
                    if labels:
                        self.indicator_labels[name] = labels
                    self._check_sheet(name, sheet, path, sheet_cfg, actual_cols, budget_cols, staff_rows)
                for year in self.years:
                    for month in range(1, 13):
                        p = (year, month)
                        live = p <= self.closing
                        items = {
                            code: (
                                item[1].get(p) if live else None,
                                item[2].get(p) if year == self.budget_year else None,
                            )
                            for code, item in (snap[0] if snap else {}).items()
                        }
                        cost = total(v[0] for v in items.values())
                        budget = total(v[1] for v in items.values())
                        counts = snap[2].get(p) if snap and live else None
                        budget_count = None
                        staff = [None] * 4
                        staff_budget = [None] * 4
                        staff_filled = [0, 0]
                        if sheet is not None and indicator_row:
                            row = indicator_row
                            if staff_rows and p in actual_cols and live:
                                staff = [
                                    butce.number(sheet.cell(row - 4 + i, actual_cols[p]).value)
                                    for i in range(4)
                                ]
                            if p in budget_cols and year == self.budget_year:
                                budget_count = butce.number(sheet.cell(row, budget_cols[p]).value)
                                raw = [
                                    sheet.cell(row - 4 + i, budget_cols[p]).value if staff_rows else None
                                    for i in range(4)
                                ]
                                vals = [butce.number(v) for v in raw]
                                if any(v not in (None, "") and n is None for v, n in zip(raw, vals)):
                                    raise ValueError(
                                        f"{name} {year}-{month:02d}: Personel bütçesinde sayı dışında değer var."
                                    )
                                staff_budget, mismatch, staff_filled = budget_values(vals)
                                if mismatch:
                                    self.staff_mismatch.append([name, year, month])
                        self.records[name, year, month] = {
                            "actual": cost,
                            "budget": budget,
                            "count": counts,
                            "count_budget": budget_count,
                            "staff": staff,
                            "staff_budget": staff_budget,
                            "staff_filled": [0, 0, *staff_filled],
                            "items": items,
                        }
        finally:
            for b in books.values():
                b.close()

    def _check_sheet(self, name, sheet, path, cfg, actual_cols, budget_cols, staff_rows):
        """Kapanış sayfasındaki sessiz hataları hücre adresiyle toplar.

        Boş tutar, negatif adet, sıfır işlem adedi ve sayfanın kendi dip toplamıyla tutmayan kalemler. Değerler
        değiştirilmez; yalnız gösterilir. Kapsam: kapanış yılının kapanışa kadarki gerçekleşeni ve 12 ay bütçesi.
        """
        year, last = self.closing
        first, size, column = cfg["ilk_gider_satiri"], butce.item_count(cfg), butce.get_column_letter
        noted = " ".join(str(w[3]) for w in self.warnings if w[1] == name and w[0] == butce.label(self.closing))
        tolerance = D(str(self.config["kontrol"]["tolerans"]))
        count_row = cfg.get("islem_adedi_satiri")  # yeni şirkette olmayabilir (Tanımlar)
        labels = self.indicator_labels.get(name) or []

        def add(period, row, col, message, action):
            cell = f"{column(col)}{row}"
            self.findings.append(finding(name, butce.label(period), path, sheet.title, cell, message, action))

        def title(row):
            value = sheet.cell(row, cfg.get("gider_sutunu") or butce.excel_bounds(
                cfg["tarih_baslangici"], "Gerçekleşen", allow_cell=True)[0] - 1).value
            return str(value or "").strip()

        # Sayfanın kendi dip toplam satırı: ayarda tanımlıysa ya da kalemlerin hemen altındaki satır "toplam" diyorsa.
        base = self.config["maliyet"]
        configured = base.get("dip_toplam_satiri") == (base.get("ilk_gider_satiri") or 0) + butce.item_count(base)
        bottom = first + size
        has_total = configured or "toplam" in butce.key(title(bottom))
        for kind, cols, months in (
            ("Gerçekleşen", actual_cols, range(1, last + 1)),
            ("Bütçe", budget_cols, range(1, 13)),
        ):
            for m in months:
                p = (year, m)
                col = cols.get(p)
                if col is None:
                    continue
                values = [butce.number(sheet.cell(r, col).value) for r in range(first, first + size)]
                for i, value in enumerate(values):
                    cell = f"{column(col)}{first + i}"
                    if sheet.cell(first + i, col).value is None and not any(
                        token.strip("(),.:") == cell for token in noted.split()
                    ):
                        add(p, first + i, col, f"Tutar hücresi boş · {kind} · {title(first + i)}",
                            "Hücreye tutarı (gider yoksa 0) yazıp kaynakları yenileyin.")
                own = butce.number(sheet.cell(bottom, col).value) if has_total else None
                lines = total(values)
                if own is not None and lines is not None and abs(own - lines) > tolerance:
                    add(p, bottom, col,
                        f"Dip toplam satırı kalemlerin toplamından farklı · {kind} · Fark TL: {butce.tl(own - lines)}",
                        "Kalem tutarlarından birinde yazım hatası olabilir; sütunu dip toplamla karşılaştırın.")
        for p, col in actual_cols.items() if count_row else ():
            if p > self.closing or p[0] < year - 1:
                continue
            for i in range(5):
                row = count_row - 4 + i
                if row != count_row and row not in staff_rows:
                    continue
                value = butce.number(sheet.cell(row, col).value)
                if value is not None and value < 0:
                    add(p, row, col, f"Adet negatif: {value.normalize():f} · {labels[i]}",
                        "Adet negatif olamaz; kaynak hücreyi düzeltin. Değer toplamlara olduğu gibi girer.")
            count = butce.number(sheet.cell(count_row, col).value)
            if count == 0 and any(butce.number(sheet.cell(r, col).value) for r in range(first, first + size)):
                add(p, count_row, col, "Gider var, işlem adedi 0 · bölüm birim maliyet hesabına girmez",
                    "İşlem adedini kontrol edin; gerçekten işlem yoksa değişiklik gerekmez.")

    def _check_revenue(self):
        """Kapanış yılında boş ciro ayı ve diğer ayların onda birinden küçük / on katından büyük ciro.

        On kat sınırı yalnız birim hatasını (TL yerine milyar yazmak gibi) yakalar; iş eşiği değildir.
        """
        if not self.config["kontrol_dosyasi"]:
            return
        year, last = self.closing
        cells = (self.control_cells.get(butce.REVENUE) or [{}])[0]
        path, sheet = self.root / self.config["kontrol_dosyasi"], self.config["kontrol"]["sayfa"]
        months = [(y, m) for y in (year - 1, year) for m in range(1, 13) if (y, m) <= self.closing]
        known = sorted(v for p in months if positive(v := self.revenue.get(p)))
        middle = known[len(known) // 2] if known else None
        for p in months:
            value = self.revenue.get(p)
            if value is None:
                if p[0] == year:
                    self.findings.append(finding(
                        "", butce.label(p), path, sheet, cells.get(p, ""), "Şirket cirosu boş",
                        "Ciroyu yazıp kaynakları yenileyin; OPEX / ciro oranı bu ay olmadan hesaplanmaz."))
            elif middle and len(known) >= 4 and (value * 10 < middle or value > middle * 10):
                self.findings.append(finding(
                    "", butce.label(p), path, sheet, cells.get(p, ""),
                    f"Şirket cirosu diğer aylardan 10 kattan fazla farklı · Ciro TL: {butce.tl(value)}",
                    "Birimi (TL, bin TL, milyon TL) kontrol edin."))

    def finding_warnings(self, names=None):
        """Bulgular, Uyarılar tablosunun [dönem, bölüm, dosya, uyarı] biçiminde."""
        return [
            [f["period"], f["department"] or None, Path(f["file"]).name, f"{f['sheet']}!{f['cell']} · {f['message']}"]
            for f in self.findings
            if names is None or not f["department"] or f["department"] in names
        ]

    def unread(self, names, years, months):
        """Seçimde gerçekleşen gideri eksik bölümler (kaynağı yok ya da boş tutar var)."""
        return [n for n in names if any(self.aggregate([n], [y], months) is None for y in years)]

    def meta(self):
        fields = {"director": "direktorluk", "manager": "mudurluk", "submanager": "mudurluk_alti", "location": "lokasyon"}
        options = {
            k: list(dict.fromkeys(m.get(field) or "Tanımsız" for m in self.config["bolumler"].values()))
            for k, field in fields.items()
        }
        options.update(department=self.departments, year=self.years, month=list(range(1, 13)))
        files = []
        for path in sorted((self.root / self.config["maliyet_klasoru"]).glob("*.xlsx")):
            if path.name.startswith("~$"):
                continue
            try:
                period = butce.file_period(path, self.config)
                status = (
                    "Rapor kaynağı"
                    if period == self.closing
                    else (
                        "Revizyon karşılaştırması"
                        if period[0] == self.budget_year and period < self.closing
                        else "Seçim dışında"
                    )
                )
                files.append([path.name, butce.label(period), status])
            except ValueError as error:
                files.append([path.name, "", str(error)])
        latest = max((butce.period(r[1]) for r in files if r[1]), default=self.closing)
        mappings = [
            {"department": name, **meta, "hasSource": (self.closing, name) in self.snapshots}
            for name, meta in self.config["bolumler"].items()
        ]
        return {
            "settings": str(self.settings),
            "closing": list(self.closing),
            "latestClosing": list(latest),
            "budgetYear": self.budget_year,
            "options": options,
            "files": files,
            "mappings": mappings,
            "loadedAt": self.loaded_at,
            "sources": self.sources,
            "warnings": self.warnings,
            "revisionCount": len(self.revisions),
            **tanimlar.ui(self.config),
            "features": {
                "count": self.has_count,
                "staff": self.has_staff,
                "revenue": bool(self.revenue),
                "unit": self.has_count and bool(self.indices),
                "controls": bool(self.controls),
            },
            "budgetBasis": "first" if self.budget_basis != "Güncel bütçe" else "current",
            "defaults": {"year": [self.budget_year], "month": list(range(1, self.closing_month + 1))},
        }

    def budget_source(self, name):
        """Bölümün karşılaştırma bütçesinin geldiği kaynak: (kapanış dönemi, dosya adı) ya da (None, None).

        Güncel bütçe: kapanış dosyası. İlk bütçe: bölümün kapanış yılındaki ilk kapanış dosyası.
        """
        import surum

        if self.budget_basis == surum.FIRST:
            v = surum.versions(self.config, self.source_snapshots, self.closing).get(name, {})
            if v.get("first"):
                return v["first_period"], v["first"][3]
            return None, None
        snap = self.source_snapshots.get((self.closing, name))
        return (self.closing, snap[3]) if snap else (None, None)

    def selection(self, state):
        options = self.meta()["options"]
        filters = state.get("filters", {})
        selected = {}
        for key, values in options.items():
            value = filters.get(key, None)
            if value is None:
                value = (
                    values
                    if key not in ("year", "month")
                    else ([self.budget_year] if key == "year" else list(range(1, self.closing_month + 1)))
                )
            if not isinstance(value, list) or any(v not in values for v in value):
                raise ValueError(f"Geçersiz seçim: {key}")
            selected[key] = list(dict.fromkeys(value))
        names = []
        for name in self.departments:
            meta = self.config["bolumler"][name]
            if (
                name in selected["department"]
                and meta["mudurluk"] in selected["manager"]
                and meta["direktorluk"] in selected["director"]
                and (meta.get("mudurluk_alti") or "Tanımsız") in selected["submanager"]
                and (meta.get("lokasyon") or "Tanımsız") in selected["location"]
            ):
                names.append(name)
        return names, sorted(selected["year"]), sorted(selected["month"])

    def aggregate(self, names, years, months, key="actual", code=None, staff=None, positive_only=False):
        vals = []
        for name in names:
            for year in years:
                for month in months:
                    rec = self.records.get((name, year, month), {})
                    if code is not None:
                        value = rec.get("items", {}).get(code, (None, None))[0 if key == "actual" else 1]
                    elif staff is not None:
                        value = rec.get(key, [None] * 4)[staff]
                    else:
                        value = rec.get(key)
                    if positive_only and not positive(value):
                        value = None
                    vals.append(value)
        return total(vals)

    def _cards(self, names, years, months, counts=False):
        key = "count" if counts else "actual"
        bkey = "count_budget" if counts else "budget"
        a = self.aggregate(names, years, months, key)
        # Bütçe tamsa eksik gerçekleşen onu gizlemez; kapanıştan sonraki ayda karşılaştırma yapılmaz.
        comparable = years == [self.budget_year] and (a is not None or self._closed(months))
        b = self.aggregate(names, years, months, bkey) if comparable else None
        complete = [n for n in names if self.aggregate([n], years, months, key) is not None]
        partial = None
        if a is None and complete:
            value = self.aggregate(complete, years, months, key)
            partial = {
                "actual": value if counts else million(value),
                "departments": len(complete),
                "expected": len(names),
                "missing": [n for n in names if n not in complete],
            }
        return {
            "partial": partial,
            "actual": a if counts else million(a),
            "budget": b if counts else million(b),
            "gap": sub(b, a) if counts else million(sub(b, a)),
            "rate": div(sub(b, a), b),
            "unit": "adet" if counts else "Milyon TL",
        }

    def _closed(self, months):
        return bool(months) and max(months) <= self.closing_month

    def indicator_title(self, names, index):
        variants = {}
        for name in names:
            values = self.indicator_labels.get(name)
            if values:
                variants.setdefault(values[index], []).append(name)
        title = " / ".join(variants) if variants else f"Kaynak başlığı bulunamadı ({index+1}. gösterge)"
        return title, [{"name": label, "departments": depts} for label, depts in variants.items()]

    def _filled_source(self, names, months):
        """Boş personel bütçesinin hangi göstergeden tamamlandığı (kaynak başlığıyla)."""
        first_two = [self.indicator_title(names, i)[0] for i in (0, 1)]
        second = any(self.records[n, self.budget_year, m]["staff_budget"][1] is not None for n in names for m in months)
        return first_two[1 if second else 0]

    def _entities(self, names):
        result = []
        for manager in dict.fromkeys(self.config["bolumler"][n]["mudurluk"] for n in names):
            local = [n for n in names if self.config["bolumler"][n]["mudurluk"] == manager]
            result.extend((n, "department", [n]) for n in local)
            result.append((manager + " Toplamı", "manager", local))
        if names:
            open_level = self.config["tanimlar"]["seviyeler"]["direktorluk"]["acik"]
            result.append(("Direktörlük Genel Toplamı" if open_level else "Genel toplam", "total", names))
        return result

    def _unit_info(self, name, year, months):
        meta = self.config["bolumler"][name]
        alias = meta.get("endeks") or ""
        mapped = bool(alias and any(k == butce.key(alias) for k, p in self.indices))
        a = self.aggregate([name], [year], months)
        b = self.aggregate([name], [year - 1], months)
        x = self.aggregate([name], [year], months, "count", positive_only=True)
        y = self.aggregate([name], [year - 1], months, "count", positive_only=True)
        f = butce.period_index(self.indices, alias, [(year, m) for m in months]) if months else None
        actual = div(a, x)
        prior = div(b, y)
        adjusted = mul(prior, f)
        rate = div(sub(adjusted, actual), adjusted)
        return {
            "actual": actual,
            "prior": prior,
            "budget": (
                div(
                    self.aggregate([name], [year], months, "budget"),
                    self.aggregate([name], [year], months, "count_budget", positive_only=True),
                )
                if year == self.budget_year
                else None
            ),
            "factor": f,
            "inflation": sub(f, D(1)),
            "adjusted": adjusted,
            "rate": rate,
            "cost": a,
            "count": x,
            "eligible": bool(
                mapped
                and a is not None
                and a >= 0
                and positive(prior)
                and positive(x)
                and positive(y)
                and rate is not None
            ),
            "visible": bool(mapped and actual is not None),
        }

    def query(self, state):
        names, years, months = self.selection(state)
        cards = self._cards(names, years, months)
        manager_rows = []
        for manager in dict.fromkeys(self.config["bolumler"][n]["mudurluk"] for n in names):
            local = [n for n in names if self.config["bolumler"][n]["mudurluk"] == manager]
            manager_rows.append({"name": manager, **self._cards(local, years, months)})
        trends = [
            {
                "year": y,
                "month": m,
                "actual": million(self.aggregate(names, [y], [m])),
                "budget": (
                    million(self.aggregate(names, [y], [m], "budget"))
                    if years == [self.budget_year]
                    else None
                ),
            }
            for y in years
            for m in months
        ]
        staff = []
        for person in range(4):
            monthly = [
                {
                    "year": y,
                    "month": m,
                    "actual": self.aggregate(names, [y], [m], "staff", staff=person),
                    "budget": (
                        self.aggregate(names, [y], [m], "staff_budget", staff=person)
                        if y == self.budget_year
                        else None
                    ),
                }
                for y in years
                for m in months
            ]
            totals = [
                {
                    "year": y,
                    "actual": self.aggregate(names, [y], months, "staff", staff=person),
                    "budget": (
                        self.aggregate(names, [y], months, "staff_budget", staff=person)
                        if y == self.budget_year
                        else None
                    ),
                }
                for y in years
            ]
            title, variants = self.indicator_title(names, person)
            averages = [
                {"year": t["year"], **{k: div(t[k], D(len(months))) if months else None for k in ("actual", "budget")}}
                for t in totals
            ]
            filled = [
                n for n in names
                if self.budget_year in years
                and any(self.records[n, self.budget_year, m]["staff_filled"][person] for m in months)
            ]
            staff.append(
                {
                    "name": title,
                    "titleVariants": variants,
                    "monthly": monthly,
                    "totals": totals,
                    "averages": averages,
                    # personel.budget_values: boş bütçe 2. (o da boşsa 1.) göstergenin bütçesiyle tamamlanır
                    "budgetFilled": (
                        {"source": self._filled_source(filled, months), "departments": len(filled)} if filled else None
                    ),
                }
            )
        transaction = []
        for year in sorted(years, reverse=True):
            vals = []
            for m in [*months, None]:
                span = [m] if m else months
                a = self.aggregate(names, [year], span, "count")
                prev = self.aggregate(names, [year - 1], span, "count")
                b = self.aggregate(names, [year], span, "count_budget") if year == self.budget_year else None
                vals.append(
                    {
                        "month": m,
                        "actual": a,
                        "budget": b,
                        "annual": change(a, prev),
                        "gap": change(b, a),
                        "gapRate": div(sub(b, a), b),
                    }
                )
            transaction.append({"year": year, "values": vals})
        detail = []
        for code, (label, group) in self.catalog.items():
            a = self.aggregate(names, years, months, "actual", code=code)
            b = (
                self.aggregate(names, years, months, "budget", code=code)
                if years == [self.budget_year] and (a is not None or self._closed(months))
                else None
            )
            detail.append(
                {
                    "code": code,
                    "name": label,
                    "group": group,
                    "actual": million(a),
                    "budget": million(b),
                    "gap": million(sub(b, a)),
                    "rate": div(sub(b, a), b),
                    "history": [
                        {
                            "year": y,
                            "actual": million(self.aggregate(names, [y], months, "actual", code=code)),
                        }
                        for y in years
                    ],
                }
            )
        groups = []
        for group in self.groups:
            items = [r for r in detail if r["group"] == group]
            a = total(r["actual"] for r in items)
            b = total(r["budget"] for r in items)
            groups.append(
                {
                    "name": group,
                    "actual": a,
                    "budget": b,
                    "gap": sub(b, a),
                    "rate": div(sub(b, a), b),
                    "items": items,
                    "history": [
                        {"year": y, "actual": total(r["history"][i]["actual"] for r in items)}
                        for i, y in enumerate(years)
                    ],
                }
            )
        expense = []
        for label, kind, local in self._entities(names):
            vals = []
            for y in years:
                a = self.aggregate(local, [y], months)
                b = self.aggregate(local, [y], months, "budget") if y == self.budget_year else None
                vals.append(
                    {
                        "year": y,
                        "actual": million(a),
                        "budget": million(b),
                        "gap": million(sub(b, a)),
                        "rate": div(sub(b, a), b),
                    }
                )
            expense.append({"name": label, "kind": kind, "values": vals})
        opex_names = opex_scope = self.local_scope(state, "opexLocal", names)

        def opex_ok(n, y):
            a = self.aggregate([n], [y], months)
            b = self.aggregate([n], [y - 1], months)
            ra = total(self.revenue.get((y, m)) for m in months)
            rb = total(self.revenue.get((y - 1, m)) for m in months)
            return a is not None and positive(b) and positive(ra) and positive(rb)

        active = self.budget_year in years
        if active:
            opex_names = [n for n in opex_names if opex_ok(n, self.budget_year)]
        else:
            opex_names = [n for n in opex_names if any(opex_ok(n, y) for y in years)]
        # Verisi eksik bölüm, payda şirket cirosunun tamamıyken oranı olduğundan düşük gösterir: onu içeren toplam
        # boş kalır. Önceki yılı olmayan bölüm ise kural gereği kıyas dışıdır; adı ayrıca bildirilir.
        unread = self.unread(opex_scope, [self.budget_year] if active else years, months)
        blocked = {self.config["bolumler"][n]["mudurluk"] for n in unread}
        opex = []
        for label, kind, local in self._entities(opex_names):
            vals = []
            for y in years:
                scope = local if active else [n for n in local if opex_ok(n, y)]
                a = div(self.aggregate(scope, [y], months), total(self.revenue.get((y, m)) for m in months))
                b = (
                    div(
                        self.aggregate(scope, [y], months, "budget"),
                        total(self.revenue_budget.get((y, m)) for m in months),
                    )
                    if y == self.budget_year
                    else None
                )
                prior = div(
                    self.aggregate(scope, [y - 1], months),
                    total(self.revenue.get((y - 1, m)) for m in months),
                )
                if unread and (kind == "total" or (kind == "manager" and label[: -len(" Toplamı")] in blocked)):
                    a = b = prior = None
                vals.append(
                    {
                        "year": y,
                        "actual": a,
                        "budget": b,
                        "annualImprovement": div(sub(prior, a), prior),
                        "budgetImprovement": div(sub(b, a), b) if y == self.budget_year else None,
                    }
                )
            opex.append({"name": label, "kind": kind, "values": vals})
        bm_names = bm_scope = self.local_scope(state, "bmLocal", names)
        infos = {
            (n, y): self._unit_info(n, y, months) for n in bm_names for y in set(years + [self.budget_year])
        }
        # Önceki yılıyla karşılaştırılan yıl: bütçe yılı seçiliyse o, değilse seçilen son yıl. Önceki yılı kaynakta
        # olmayan yılda (ör. ilk yıl) karşılaştırma yapılmaz, birim maliyetler yine listelenir.
        compared = self.budget_year if active else max(years, default=None)
        eligible = [n for n in bm_names if compared and infos[n, compared]["eligible"]]
        if active or eligible:
            bm_names = eligible
        else:
            compared = None
            bm_names = [n for n in bm_names if any(infos[n, y]["visible"] for y in years)]
        bm = []
        active_cost = total(infos[n, compared]["cost"] for n in bm_names) if compared else None
        for label, kind, local in self._entities(bm_names):
            vals = []
            for y in years:
                visible = [n for n in local if infos[n, y]["visible"]]
                cost = total(infos[n, y]["cost"] for n in visible)
                counts = total(infos[n, y]["count"] for n in visible)
                info = {"year": y, "actual": div(cost, counts)}
                if y == compared:
                    info.update(
                        prior=div(
                            total(self.aggregate([n], [y - 1], months) for n in local),
                            total(
                                self.aggregate([n], [y - 1], months, "count", positive_only=True)
                                for n in local
                            ),
                        ),
                        inflation=infos[local[0], y]["inflation"] if kind == "department" else None,
                        adjusted=div(
                            total(
                                mul(
                                    infos[n, y]["adjusted"],
                                    self.aggregate([n], [y - 1], months, "count", positive_only=True),
                                )
                                for n in local
                            ),
                            total(
                                self.aggregate([n], [y - 1], months, "count", positive_only=True)
                                for n in local
                            ),
                        ),
                        rate=div(total(mul(infos[n, y]["cost"], infos[n, y]["rate"]) for n in local), cost),
                        weight=div(cost, active_cost),
                        managerWeight=(
                            div(
                                cost,
                                total(
                                    infos[n, y]["cost"]
                                    for n in bm_names
                                    if self.config["bolumler"][n]["mudurluk"]
                                    == self.config["bolumler"][local[0]]["mudurluk"]
                                ),
                            )
                            if kind == "department"
                            else None
                        ),
                    )
                if y == compared == self.budget_year:
                    info["budget"] = div(
                        total(self.aggregate([n], [y], months, "budget") for n in local),
                        total(self.aggregate([n], [y], months, "count_budget", positive_only=True) for n in local),
                    )
                vals.append(info)
            bm.append({"name": label, "kind": kind, "values": vals})
        priority = []
        priority_incomplete = 0
        priority_missing = []
        if years == [self.budget_year]:
            for name in names:
                for code, (label, group) in self.catalog.items():
                    a = self.aggregate([name], years, months, "actual", code=code)
                    b = self.aggregate([name], years, months, "budget", code=code)
                    if a is None or b is None:
                        priority_incomplete += 1
                        priority_missing.append(name)
                        continue
                    over = a - b
                    if round(over, 2) > 0:
                        priority.append(
                            {
                                "department": name,
                                "manager": self.config["bolumler"][name]["mudurluk"],
                                "code": code,
                                "item": label,
                                "group": group,
                                "actual": million(a),
                                "budget": million(b),
                                "gap": million(b - a),
                                "overrun": million(over),
                                "rate": div(b - a, b),
                            }
                        )
        priority.sort(key=lambda r: (-r["overrun"], r["department"], r["code"]))
        gross = total(r["overrun"] for r in priority) or D(0)
        net_count = (
            sum(
                1
                for n in names
                if (lambda a, b: a is not None and b is not None and a > b)(
                    self.aggregate([n], years, months), self.aggregate([n], years, months, "budget")
                )
            )
            if years == [self.budget_year] and len(self.unread(names, years, months)) < max(len(names), 1)
            else None
        )
        checks = []
        if months:
            for selected_year in years:
                _, year_checks, _ = butce.make_report(
                    self.config,
                    self.closing,
                    (selected_year, months[-1]),
                    months,
                    self.snapshots,
                    self.revenue,
                    self.controls,
                    self.indices,
                    [],
                )
                checks.extend(r[:10] for r in year_checks if set(r[-1]) & set(names))
        messages = []
        if not names or not years or not months:
            messages.append("Seçime uygun bölüm ve dönem yok.")
        elif cards["actual"] is None:
            late = [m for m in months if (max(years), m) > self.closing]
            if late:
                messages.append(
                    f"Kapanıştan sonraki ay seçili: {', '.join(MONTHS[m - 1] for m in late)}. "
                    "Bu ayların gerçekleşeni henüz yok; toplamlar boş bırakıldı."
                )
            else:
                messages.append(
                    f"Gerçekleşen gideri eksik bölüm: {', '.join(self.unread(names, years, months))}. "
                    "Toplamlar boş bırakıldı; eksik hücreler Çalışma merkezi › Kontrol merkezi’nde."
                )
        if len(years) > 1:
            messages.append(
                "Birden fazla yıl seçili. Genel kartlar ve Detay Durum yalnız gerçekleşenleri toplar; yıl bazlı tablolarda bütçe yılı korunur."
            )
        elif years != [self.budget_year]:
            messages.append("Seçili yılın bütçesi bu kaynakta bulunmuyor; bütçe alanları boş.")
        if self.staff_mismatch:
            messages.append(
                "İlk iki personel göstergesinin bütçesi farklı olan kayıtlar var; ilgili son iki boş bütçe hücresi tamamlanmadı."
            )
        if any(len(s["titleVariants"]) > 1 for s in staff):
            messages.append(
                "Seçili bölümlerde aynı satırdaki personel göstergelerinin adları farklı. Grafiklerde kaynak adları birlikte gösteriliyor; tek bölüm seçerek ilgili adı görebilirsiniz."
            )
        invalid = sum(r[7] != "Doğrulandı" for r in checks)
        if invalid:
            messages.append(
                f"{invalid} bölüm/ay dip toplamı doğrulanamadı. Doğrulama ve revizyonlar bölümünde eşleşmeyen bölümü veya tutar farkını inceleyin."
            )
        return {
            "selection": {"departments": names, "years": years, "months": months},
            "messages": messages,
            "general": {"cards": cards, "managers": manager_rows, "trend": trends},
            "staff": staff,
            "transactions": {
                "name": self.indicator_title(names, 4)[0],
                "cards": self._cards(names, years, months, True),
                "rows": transaction,
            },
            "detail": {
                "groups": groups,
                "total": {
                    "actual": cards["actual"],
                    "budget": cards["budget"],
                    "gap": cards["gap"],
                    "rate": cards["rate"],
                },
            },
            "departments": {
                "expense": expense,
                "opex": opex,
                "opexEligible": opex_names,
                "opexScope": len(opex_scope),
                "opexMissing": unread,
                "opexExcluded": [n for n in opex_scope if n not in opex_names and n not in unread],
                "opexReason": self._opex_reason(opex_scope, years, months, unread),
            },
            "unit": {
                "year": compared,
                "rows": bm,
                "eligible": bm_names,
                "scope": len(bm_scope),
                "excluded": [[n, self._unit_reason(n, years, months)] for n in bm_scope if n not in bm_names],
                "rate": (
                    next(
                        (
                            r["values"][years.index(compared)].get("rate")
                            for r in bm
                            if r["kind"] == "total"
                        ),
                        None,
                    )
                    if compared
                    else None
                ),
            },
            "priority": {
                "rows": priority,
                "gross": gross if years == [self.budget_year] and not priority_incomplete else None,
                "netDepartments": net_count,
                "top5": None if priority_incomplete else div(total(r["overrun"] for r in priority[:5]), gross),
                "incomplete": priority_incomplete,
                "incompleteDepartments": list(dict.fromkeys(priority_missing)),
            },
            "audit": {
                "checks": checks,
                "warnings": self.warnings + self.finding_warnings(names),
                "revisions": [r for r in self.revisions if r[3] in names],
            },
        }

    def _opex_reason(self, names, years, months, unread):
        """OPEX / ciro neden hesaplanamadı? Ekran, sorunun gerçek yerini söyler."""
        if not names or not years or not months:
            return None
        year = self.budget_year if self.budget_year in years else max(years)
        cells = (self.control_cells.get(butce.REVENUE) or [{}])[0]
        sheet = self.config["kontrol"]["sayfa"]
        for y in (year, year - 1):
            gap = [m for m in months if not positive(self.revenue.get((y, m)))]
            if gap and (y, gap[0]) <= self.closing and (y == year or y in self.years):
                return "Şirket cirosu eksik · " + ", ".join(
                    butce.label((y, m)) + (f" ({sheet}!{cells[y, m]})" if (y, m) in cells else "") for m in gap
                )
        if unread:
            return "Gerçekleşen gideri eksik bölüm: " + ", ".join(unread)
        if year - 1 not in self.years:
            return f"{year} için önceki yıl ({year - 1}) gideri kaynakta yok; oran önceki yılla birlikte hesaplanır."
        return None

    def _unit_reason(self, name, years, months):
        """Bölüm birim maliyet kıyasına neden girmedi?"""
        year = self.budget_year if self.budget_year in years else max(years or [self.budget_year])
        info = self._unit_info(name, year, months)
        if info["cost"] is None:
            return "Gerçekleşen gider eksik"
        if info["count"] is None:
            return "İşlem adedi eksik ya da 0"
        if info["prior"] is None:
            return "Önceki yılın gideri veya işlem adedi eksik"
        return "Endeks eşleşmesi eksik"

    def local_scope(self, state, key, names):
        values = state.get(key)
        if values is None:
            return names[:]
        if not isinstance(values, list) or any(n not in self.departments for n in values):
            raise ValueError("Geçersiz yerel bölüm seçimi.")
        return [n for n in names if n in values]
