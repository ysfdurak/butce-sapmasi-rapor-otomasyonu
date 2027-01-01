"""Önemli sapmalar, yıl sonu tahmini, hacim/birim maliyet ayrıştırması ve yönetici özeti.

Hesap kuralları VBA'daki MakroAnaliz modülüyle birebir aynıdır (bkz. docs/VERI_VE_HESAP.md):

* Sapma = gerçekleşen − bütçe. Pozitif sapma bütçe aşımıdır (Aleyhte), negatif sapma bütçe altıdır (Lehte).
* Önemli sapma: |sapma| ≥ önemlilik tutarı VE |sapma / bütçe| ≥ önemlilik oranı. Bütçe sıfırsa oran
  tanımsızdır ve yalnız tutar eşiği uygulanır.
* Yıl sonu tahmini (kapanış yılı): Ocak–kapanış ayı gerçekleşen + kalan ayların bütçesi. İkinci yöntem
  olarak aylık ortalama gidiş (Ocak–kapanış gerçekleşen / kapanış ayı × 12) gösterilir.
* Hacim etkisi = (gerçekleşen adet − bütçe adet) × bütçe birim maliyeti.
  Birim maliyet etkisi = gerçekleşen gider − bütçe birim maliyeti × gerçekleşen adet.
  İki etkinin toplamı gerçekleşen − bütçe farkına eşittir.
"""

from decimal import Decimal

ZERO = Decimal(0)

DEFAULTS = {
    "onemlilik_tutari": Decimal("1000000"),
    "onemlilik_orani": Decimal("0.10"),
    "ozet_kalem_sayisi": 5,
    "arsiv_saklama_adedi": 20,
    # V5.4 (isteğe bağlı): karşılaştırma bütçesi ve trend eşikleri; bkz. surum.py
    "karsilastirma_butcesi": "Güncel bütçe",
    "trend_aylik_esik": None,
    "trend_en_az_ay": 3,
}

LEVEL_TOTALS = {"Müdürlük toplamı", "Direktörlük toplamı", "Genel toplam"}


def settings(config):
    """Rapor ayarlarını varsayılanlarla birleştirir (Ayarlar.xlsx › Dosya ve Konum Ayarları › Rapor)."""
    values = dict(DEFAULTS)
    values.update(config.get("rapor") or {})
    values["onemlilik_tutari"] = Decimal(str(values["onemlilik_tutari"]))
    values["onemlilik_orani"] = Decimal(str(values["onemlilik_orani"]))
    values["ozet_kalem_sayisi"] = int(values["ozet_kalem_sayisi"])
    values["arsiv_saklama_adedi"] = int(values["arsiv_saklama_adedi"])
    return values


def _total(values):
    values = list(values)
    return sum(values, ZERO) if values and None not in values else None


def _delta(a, b):
    return None if a is None or b is None else a - b


def _ratio(a, b):
    return None if a is None or b is None or b == ZERO else a / b


def direction(variance):
    """Gerçekleşen − bütçe farkının finansal yönü."""
    if variance is None:
        return None
    if variance > ZERO:
        return "Aleyhte"
    if variance < ZERO:
        return "Lehte"
    return "Bütçede"


def threshold_text(rules):
    """'≥ 1.000.000 TL ve ≥ %10' biçiminde eşik metni (VBA: MakroAnaliz.ThresholdText)."""
    amount = f"{rules['onemlilik_tutari']:,.0f}".replace(",", ".")
    rate = f"{(rules['onemlilik_orani'] * 100).normalize():f}".replace(".", ",")
    return f"≥ {amount} TL ve ≥ %{rate}"


def is_material(variance, budget, rules):
    if variance is None or budget is None:
        return False
    if abs(variance) < rules["onemlilik_tutari"]:
        return False
    rate = _ratio(variance, budget)
    return rate is None or abs(rate) >= rules["onemlilik_orani"]


def material_rows(detail, rules):
    """detail: butce.make_report satırları. Dönüş: önem sırasına göre önemli sapmalar."""
    rows = []
    for name, manager, code, item, group, actual, _, planned, *_ in detail:
        variance = _delta(actual, planned)
        if not is_material(variance, planned, rules):
            continue
        rows.append(
            [
                manager,
                name,
                code,
                item,
                group,
                actual,
                planned,
                variance,
                _ratio(variance, planned),
                direction(variance),
            ]
        )
    rows.sort(key=lambda r: (-abs(r[7]), r[1], r[2]))
    return rows


def _department_month_total(snapshot, slot, period):
    return _total(record[slot].get(period) for record in snapshot[0].values())


def forecast_rows(config, snapshots, closing, layout):
    """Kapanış yılı için bölüm ve toplam satırlarında yıl sonu tahmini."""
    year, last = closing
    done = [(year, m) for m in range(1, last + 1)]
    rest = [(year, m) for m in range(last + 1, 13)]
    values = {}
    for name in config["bolumler"]:
        snap = snapshots.get((closing, name))
        if snap is None:
            values[name] = None
            continue
        ytd = _total(_department_month_total(snap, 1, p) for p in done)
        ytd_budget = _total(_department_month_total(snap, 2, p) for p in done)
        remaining = _total(_department_month_total(snap, 2, p) for p in rest) if rest else ZERO
        values[name] = (
            ytd,
            ytd_budget,
            _total([ytd_budget, remaining]) if ytd_budget is not None else None,
            remaining,
        )
    rows = []
    for title, level, names in layout:
        parts = [values.get(n) for n in names]
        if not parts or any(p is None for p in parts):
            ytd = ytd_budget = annual = remaining = None
        else:
            ytd, ytd_budget, annual, remaining = (_total(p[i] for p in parts) for i in range(4))
        plan = _total([ytd, remaining])
        pace = ytd * 12 / last if ytd is not None else None
        rows.append(
            [
                title,
                level,
                ytd,
                ytd_budget,
                _delta(ytd, ytd_budget),
                annual,
                plan,
                _delta(plan, annual),
                direction(_delta(plan, annual)),
                pace,
                _delta(pace, annual),
            ]
        )
    return rows


def volume_price_rows(config, snapshots, closing, months, budget_counts, layout):
    """Seçili aylarda bütçe farkını hacim ve birim maliyet etkisine ayırır."""
    year = closing[0]
    periods = [(year, m) for m in months]
    base = {}
    for name in config["bolumler"]:
        snap = snapshots.get((closing, name))
        if snap is None:
            base[name] = None
            continue
        actual = _total(_department_month_total(snap, 1, p) for p in periods)
        budget = _total(_department_month_total(snap, 2, p) for p in periods)
        count = _total(v if (v := snap[2].get(p)) is not None and v > ZERO else None for p in periods)
        planned = (budget_counts or {}).get(name, {})
        planned_count = _total(v if (v := planned.get(p)) is not None and v > ZERO else None for p in periods)
        unit_budget = _ratio(budget, planned_count)
        volume = price = None
        if None not in (actual, unit_budget, count):
            volume = (count - planned_count) * unit_budget
            price = actual - unit_budget * count
        base[name] = (actual, budget, count, planned_count, volume, price)
    rows = []
    for title, level, names in layout:
        parts = [base.get(n) for n in names]
        complete = parts and all(p is not None for p in parts)
        if level == "Bölüm":
            actual, budget, count, planned_count, volume, price = parts[0] if complete else (None,) * 6
            rows.append(
                [
                    title,
                    level,
                    actual,
                    budget,
                    _delta(actual, budget),
                    count,
                    planned_count,
                    _ratio(actual, count),
                    _ratio(budget, planned_count),
                    volume,
                    price,
                ]
            )
            continue
        actual = _total(p[0] for p in parts) if complete else None
        budget = _total(p[1] for p in parts) if complete else None
        volume = _total(p[4] for p in parts) if complete else None
        price = _total(p[5] for p in parts) if complete else None
        rows.append(
            [title, level, actual, budget, _delta(actual, budget), None, None, None, None, volume, price]
        )
    return rows


def summary(detail, material, forecast, checks, warnings, rules, missing=()):
    """Yönetici özeti için ana göstergeler. Kapanış kaynağı eksik bölüm varsa toplamlar boş kalır."""
    from butce import actionable

    actual = _total(r[5] for r in detail) if detail and not missing else None
    planned = _total(r[7] for r in detail) if detail and not missing else None
    variance = _delta(actual, planned)
    top = forecast[-1] if forecast else None
    verified = sum(1 for c in checks if c[7] == "Doğrulandı")
    limit = rules["ozet_kalem_sayisi"]
    adverse = [r for r in material if r[9] == "Aleyhte"][:limit]
    favourable = [r for r in material if r[9] == "Lehte"][:limit]
    return {
        "actual": actual,
        "budget": planned,
        "prior": _total(r[6] for r in detail) if detail and not missing else None,
        "variance": variance,
        "rate": _ratio(variance, planned),
        "direction": direction(variance),
        "forecast": top[6] if top else None,
        "annual": top[5] if top else None,
        "forecastGap": top[7] if top else None,
        "checks": (verified, len(checks)),
        "warnings": len(actionable(warnings)),
        "missing": list(missing),
        "blank": list(dict.fromkeys(r[0] for r in detail if r[5] is None)),
        "hasData": bool(detail) or not missing,
        "material": (len(material), sum(1 for r in material if r[9] == "Aleyhte")),
        "adverse": adverse,
        "favourable": favourable,
    }


# --------------------------------------------------------------------------- Excel çıktıları

MONEY = "#,##0.00;-#,##0.00;0.00"
PERCENT = "0.00%"
COUNT = "#,##0"
RED = "BE303A"
GREEN = "1B754C"


def _paint_direction(cell):
    from openpyxl.styles import Font

    if cell.value == "Aleyhte":
        cell.font = Font(color=RED, bold=True)
    elif cell.value == "Lehte":
        cell.font = Font(color=GREEN, bold=True)


def _formats(sheet, formats, first_row=2):
    for col, fmt in formats.items():
        for r in range(first_row, sheet.max_row + 1):
            cell = sheet.cell(r, col)
            if isinstance(cell.value, (int, float, Decimal)):
                cell.number_format = fmt


def note_cells(book):
    """Müdürlük raporunda (bölüm, gider kodu) → Giderler sayfasındaki açıklama hücresi."""
    from openpyxl.utils import get_column_letter

    if "Giderler" not in book.sheetnames:
        return {}
    sheet = book["Giderler"]
    result = {}
    starts = [c for c in range(4, sheet.max_column + 1, 5) if sheet.cell(4, c).value]
    for row in range(6, sheet.max_row + 1):
        code = sheet.cell(row, 2).value
        if not isinstance(code, int):
            continue
        for col in starts:
            result[(sheet.cell(4, col).value, code)] = f"{get_column_letter(col + 4)}{row}"
    return result


def add_material_sheet(book, rows, rules, editable, budget_year, has_data=True):
    from openpyxl.styles import Font, PatternFill
    from butce import TAG_PENDING, TAG_STALE, add_table

    headers = [
        "Müdürlük",
        "Bölüm",
        "Gider kodu",
        "Gider kalemi",
        "Gider grubu",
        "Gerçekleşen (TL)",
        "Bütçe (TL)",
        "Gerçekleşen − bütçe (TL)",
        "Sapma (%)",
        "Yön",
        "Açıklama durumu",
    ]
    body = [r + [None] for r in rows]
    if not budget_year:
        body = [["Seçili yıl bütçe yılı değil; önemlilik kontrolü uygulanmadı."] + [None] * 10]
    elif not has_data:
        body = [["Kapanış kaynağı eksik; önemlilik kontrolü yapılamadı."] + [None] * 10]
    elif not rows:
        body = [["Önemlilik eşiğini aşan sapma yok."] + [None] * 10]
    add_table(book, "Önemli Sapmalar", headers, body, (9,))
    sheet = book["Önemli Sapmalar"]
    _formats(sheet, {3: "0"})
    if not rows or not budget_year:
        return sheet
    cells = note_cells(book) if editable else {}
    required = PatternFill("solid", fgColor="F8CBAD")
    for r, row in enumerate(rows, 2):
        _paint_direction(sheet.cell(r, 10))
        status = sheet.cell(r, 11)
        address = cells.get((row[1], row[2]))
        if address:
            # Etiketli metin (kontrol bekleyen ya da tutarı değişmiş) açıklanmış sayılmaz; kural butce.note_state.
            text = f"TRIM(Giderler!{address})"
            status.value = (
                f'=IF(LEN({text})=0,"Açıklama gerekli",IF(LEFT({text},LEN("{TAG_PENDING}"))="{TAG_PENDING}",'
                f'"Kontrol bekliyor",IF(LEFT({text},LEN("{TAG_STALE}"))="{TAG_STALE}","Yeniden doğrulanmalı","Açıklandı")))'
            )
            book["Giderler"][address].fill = required
        else:
            status.value = "Müdürlük dosyalarında açıklanır"
    sheet.cell(
        len(rows) + 3,
        1,
        f"Önemlilik eşiği: {threshold_text(rules)} (tutar ve oran birlikte). "
        "Açıklama gerekli hücreler müdürlük dosyalarının Giderler sayfasında turuncudur.",
    )
    sheet.cell(len(rows) + 3, 1).font = Font(italic=True, color="5B6B75")
    return sheet


def add_forecast_sheet(book, rows, closing):
    from butce import MONTHS, add_table, style_subtotals

    span = f"Ocak–{MONTHS[closing[1] - 1]} {closing[0]}"
    headers = [
        "Bölüm / müdürlük / direktörlük",
        "Satır türü",
        f"Gerçekleşen\n{span} (TL)",
        f"Bütçe\n{span} (TL)",
        f"Gerçekleşen − bütçe\n{span} (TL)",
        f"Yıllık bütçe\n{closing[0]} (TL)",
        "Yıl sonu tahmini\ngerçekleşen + kalan bütçe (TL)",
        "Tahmin − yıllık bütçe (TL)",
        "Yön",
        "Yıl sonu tahmini\naylık ortalama gidiş (TL)",
        "Ortalama gidiş − yıllık bütçe (TL)",
    ]
    add_table(book, "Yıl Sonu Tahmini", headers, rows)
    sheet = book["Yıl Sonu Tahmini"]
    for r in range(2, sheet.max_row + 1):
        _paint_direction(sheet.cell(r, 9))
    style_subtotals(sheet, [(r, row[1]) for r, row in enumerate(rows, 2) if row[1] in LEVEL_TOTALS])
    return sheet


def add_volume_sheet(book, rows, caption):
    from butce import add_table, style_subtotals

    headers = [
        "Bölüm / müdürlük / direktörlük",
        "Satır türü",
        f"Gerçekleşen gider\n{caption} (TL)",
        f"Bütçe gider\n{caption} (TL)",
        "Gerçekleşen − bütçe (TL)",
        "Gerçekleşen işlem adedi",
        "Bütçe işlem adedi",
        "Gerçekleşen birim maliyet (TL/işlem)",
        "Bütçe birim maliyet (TL/işlem)",
        "Hacim etkisi (TL)",
        "Birim maliyet etkisi (TL)",
    ]
    add_table(book, "Hacim ve Birim Maliyet", headers, rows)
    sheet = book["Hacim ve Birim Maliyet"]
    _formats(sheet, {6: COUNT, 7: COUNT})
    style_subtotals(sheet, [(r, row[1]) for r, row in enumerate(rows, 2) if row[1] in LEVEL_TOTALS])
    note = sheet.cell(
        len(rows) + 3,
        1,
        (
            "Hacim etkisi = (gerçekleşen adet − bütçe adet) × bütçe birim maliyeti. Birim maliyet etkisi = "
            "gerçekleşen gider − bütçe birim maliyeti × gerçekleşen adet. Toplamları gerçekleşen − bütçe farkını verir."
        ),
    )
    from openpyxl.styles import Font

    note.font = Font(italic=True, color="5B6B75")
    return sheet


def _tl(value, signed=False):
    """Cümle ve kart notlarındaki tutar: 3.449,4 mn TL ya da 812.500 TL.

    Farkta yönü "üstünde / altında" söyler, işaret yazılmaz. Tutarın kendisinde (signed) eksi korunur: iade ağırlıklı
    bölümün −779,9 mn TL'si "Gider 779,9 mn TL" yazılıyordu. VBA: MakroAnaliz.OzetTutar.
    """
    value = float(value) if signed else abs(float(value))
    text = f"{value / 1e6:,.1f} mn TL" if abs(value) >= 1e6 else f"{round(value) + 0:,.0f} TL"  # + 0: "-0 TL" çıkmasın
    return text.translate(str.maketrans(",.", ".,"))


def _pct(value, digits=1):
    return f"%{abs(float(value)) * 100:.{digits}f}".replace(".", ",")


def period_caption(months, year):
    """Ardışık aylar "Ocak–Ekim 2026", dağınık aylar "Ocak, Mart 2026"."""
    from butce import MONTHS

    names = [MONTHS[m - 1] for m in months]
    if len(months) > 2 and list(months) == list(range(months[0], months[-1] + 1)):
        return f"{names[0]}–{names[-1]} {year}"
    return f"{', '.join(names)} {year}"


def _headline(facts, budget_year, departments):
    """Sayfanın başındaki cümleler: sonuç, en çok ayrılan bölümler, yıl sonu."""
    actual, variance = facts["actual"], facts["variance"] if budget_year else None
    lines = []
    if actual is not None and variance is not None:
        if round(variance, 2) == 0:
            lines.append(f"Gider {_tl(actual, True)}, bütçeyle aynı.")
        else:
            rate = f" ({_pct(facts['rate'], 2)})" if facts["rate"] is not None else ""
            lines.append(f"Gider {_tl(actual, True)}, bütçenin {_tl(variance)}{rate} {'üstünde' if variance > 0 else 'altında'}.")
    elif actual is not None:
        lines.append(f"Gider {_tl(actual, True)}.")
    if budget_year:
        over = next((r for r in departments if r[1] > 0), None)
        under = next((r for r in departments if r[1] < 0), None)
        parts = [f"en çok aşan bölüm {over[0]} ({_tl(over[1])})"] if over else []
        parts += [f"en çok altında kalan {'' if over else 'bölüm '}{under[0]} ({_tl(under[1])})"] if under else []
        if parts:
            text = ", ".join(parts)
            lines.append(f"Bütçeyi {text}." if over else f"Bütçenin {text}.")
        if facts["forecast"] is not None and facts["forecastGap"] is not None and round(facts["forecastGap"], 2) != 0:
            side = "üstünde" if facts["forecastGap"] > 0 else "altında"
            lines.append(f"Kalan aylar bütçede kalırsa yıl {_tl(facts['forecast'], True)} ile kapanır; yıllık bütçenin {_tl(facts['forecastGap'])} {side}.")
    return "\n".join(lines) or "Veri yok"


def _bars(pano, index):
    """Bölüm ya da gider grubu bazında bütçe farkı, büyükten küçüğe; eksik tutarı olan ad çizilmez."""
    totals, broken = {}, set()
    for row in pano:
        if row[7] is None or row[8] is None:
            broken.add(row[index])
        else:
            totals[row[index]] = totals.get(row[index], 0) + row[7] - row[8]
    rows = [(name, float(value)) for name, value in totals.items() if name not in broken]
    return sorted(rows, key=lambda r: -abs(r[1]))


def _chart_data(sheet, column, titles, rows):
    import ozet_gorunum as g

    for offset, title in enumerate(titles):
        sheet.cell(g.DATA, column + offset, title)
    for i, row in enumerate(rows, 1):
        for offset, value in enumerate(row):
            cell = sheet.cell(g.DATA + i, column + offset, value)
            if offset:
                cell.number_format = g.LABEL


def add_executive_sheet(book, facts, rules, analysis, extra=None):
    from openpyxl.styles import Alignment, Font

    import ozet_gorunum as g
    from butce import MONTHS, blank_note, missing_note

    closing, budget_year = analysis["closing"], analysis["budgetYear"]
    months, year, pano = list(analysis["months"]), analysis["year"], analysis.get("pano") or []
    sheet = book.create_sheet("Yönetici Özeti", 0)
    g.prepare(sheet)
    g.heading(sheet, "Yönetici özeti", f"{period_caption(months, year)} · Kaynak kapanış {closing[0]:04d}-{closing[1]:02d}")
    checks = facts["checks"]
    count, adverse = facts["material"]
    has_data = facts["hasData"]
    no_data = "Veri yok"
    kpis = [
        ("Gerçekleşen (TL)", facts["actual"], MONEY),
        ("Bütçe (TL)", facts["budget"] if budget_year else None, MONEY),
        ("Gerçekleşen − bütçe (TL)", facts["variance"] if budget_year else None, MONEY),
        ("Sapma oranı (%)", facts["rate"] if budget_year else None, PERCENT),
        ("Yön", (facts["direction"] if has_data else no_data) if budget_year else "Bütçe yılı dışında", None),
        (
            "Yıl sonu tahmini: gerçekleşen + kalan bütçe (TL)",
            facts["forecast"] if budget_year else None,
            MONEY,
        ),
        ("Yıllık bütçe (TL)", facts["annual"] if budget_year else None, MONEY),
        ("Tahmin − yıllık bütçe (TL)", facts["forecastGap"] if budget_year else None, MONEY),
        ("Veri kontrolü", f"{checks[0]} / {checks[1]} kontrol doğrulandı", None),
        ("Uyarı sayısı", facts["warnings"], "0"),
        (
            "Önemli sapma",
            (f"{count} kalem ({adverse} aleyhte)" if has_data else no_data) if budget_year else "Uygulanmadı",
            None,
        ),
        ("Önemlilik eşiği", threshold_text(rules), None),
    ]
    change = _delta(facts["actual"], facts["prior"])
    if not budget_year:
        # Bütçesi bu kaynakta olmayan yıl: boş bütçe satırları yerine önceki yılla karşılaştırma.
        kpis = [
            kpis[0],
            ("Önceki yıl gerçekleşen (TL)", facts["prior"], MONEY),
            ("Gerçekleşen − önceki yıl (TL)", change, MONEY),
            ("Önceki yıla göre değişim (%)", _ratio(change, facts["prior"]), PERCENT),
            ("Bütçe karşılaştırması", "Bütçe yılı dışında", None),
            *kpis[8:],
        ]
    if extra:  # V5.4: bütçe değişimi ve üst üste aleyhte giden kalem (surum.facts)
        kpis += [("Bütçe değişimi (önceki aya göre)", extra["facts"][0], None),
                 ("Üst üste aleyhte giden kalem", extra["facts"][1], None)]
        if extra["mode"].startswith("İlk"):
            sheet["A3"] = "Karşılaştırma bütçesi: ilk bütçe (yıl başı)"
            sheet["A3"].font = Font(name="Calibri", bold=True, color="9C5700")
    notes = [missing_note(facts["missing"])] if facts["missing"] else []
    if facts["blank"]:
        notes.append(blank_note(facts["blank"]))
    if notes:
        sheet["A3"] = " · ".join(([sheet["A3"].value] if sheet["A3"].value else []) + notes)
        sheet["A3"].font = Font(name="Calibri", bold=True, color=RED)
    departments, groups = (_bars(pano, 1), _bars(pano, 2)) if budget_year else ([], [])
    sheet[f"A{g.HEAD}"] = _headline(facts, budget_year, departments)

    # --- kartlar
    growth = _ratio(change, facts["prior"])  # yön farktan okunur: geçen yıl eksiyse oranın işareti ters çıkar
    past = f"Geçen yıl aynı aylar {_tl(facts['prior'], True)}" + (
        f" · {_pct(growth)} {'artış' if change >= 0 else 'azalış'}" if growth is not None else "") if facts["prior"] is not None else None
    if budget_year:
        variance, gap = facts["variance"], facts["forecastGap"]
        side = lambda v: "üstünde" if v > 0 else "altında"  # noqa: E731
        color = lambda v: g.MUTED if not v else g.RED if v > 0 else g.GREEN  # noqa: E731
        g.card(sheet, 0, "Gerçekleşen gider", facts["actual"], past)
        g.card(sheet, 1, "Bütçe", facts["budget"], f"Yıllık bütçe {_tl(facts['annual'], True)}" if facts["annual"] is not None else None)
        g.card(sheet, 2, "Bütçeye göre fark", variance,
               f"Bütçenin {_pct(facts['rate'], 2)} {side(variance)}" if variance and facts["rate"] is not None else None, color(variance))
        g.card(sheet, 3, "Yıl sonu tahmini", facts["forecast"], f"Yıllık bütçenin {_tl(gap)} {side(gap)}" if gap else None, color(gap))
    else:
        g.card(sheet, 0, "Gerçekleşen gider", facts["actual"], None)
        g.card(sheet, 1, "Geçen yıl aynı aylar", facts["prior"], None)
        g.card(sheet, 2, "Geçen yıla göre fark", change, f"{_pct(growth)} {'artış' if change >= 0 else 'azalış'}" if growth is not None else None)
        g.card(sheet, 3, "Bütçe", "Bütçe yılı dışında", None)

    # --- grafikler (verisi gizli K:U sütunlarında; etiketler okunur kalsın diye milyon TL)
    other = 8 if budget_year else 9
    by_month = [(MONTHS[m - 1], *(None if any(r[i] is None for r in pano if r[5] == m) else float(sum(r[i] for r in pano if r[5] == m))
                                  for i in (7, other))) for m in months]
    largest = max([abs(v) for r in by_month for v in r[1:] if v is not None] + [0])
    scale, unit = (1e6, "mn TL") if largest >= 1e6 else (1, "TL")
    _chart_data(sheet, 11, ("Ay", "Gerçekleşen", "Bütçe" if budget_year else "Geçen yıl"),
                [(name, *(None if v is None else v / scale for v in values)) for name, *values in by_month])
    if pano:
        g.monthly_chart(sheet, f"Aylara göre gider ({unit})", len(by_month),
                        from_zero=all(v is None or v >= 0 for r in by_month for v in r[1:]))
    for column, rows, title, first, last in ((15, departments, "Bütçe farkı en büyük bölümler", "A", "D"),
                                               (19, groups, "Gider gruplarının bütçe farkı", "E", "H")):
        if rows:
            small = max(abs(v) for _, v in rows) < 1e6
            div, name = (1, "TL") if small else (1e6, "mn TL")
            rows = rows[:g.TOP_BARS]
            _chart_data(sheet, column, ("Ad", "Bütçenin üstünde", "Bütçenin altında"),
                        [(n, v / div if v > 0 else 0, v / div if v < 0 else 0) for n, v in rows])
            g.variance_chart(sheet, f"{title} ({name})", column, len(rows), first, last)

    # --- tablolar
    row = g.TABLES if departments else g.SPLIT
    columns = ["Müdürlük", "Bölüm", "Kod", "Gider kalemi", "Gerçekleşen (TL)", "Bütçe (TL)", "Fark (TL)", "Sapma (%)"]
    for title, rows, color in (("Bütçeyi en çok aşan kalemler", facts["adverse"], RED),
                               ("Bütçenin en çok altında kalan kalemler", facts["favourable"], GREEN)):
        g.section(sheet, row, title)
        g.table_header(sheet, row + 1, columns, numeric=(5, 6, 7, 8))
        row += 2
        if not rows:
            sheet.cell(row, 1, ("Önemlilik eşiğini aşan kalem yok" if has_data else no_data) if budget_year else "Bütçe yılı dışında")
            row += 1
        for r in rows:
            for column, value in enumerate((r[0], r[1], r[2], r[3], r[5], r[6], r[7], r[8]), 1):
                sheet.cell(row, column, value)
            g.table_row(sheet, row)
            sheet.cell(row, 3).alignment = Alignment(horizontal="left")
            for column in (5, 6, 7):
                sheet.cell(row, column).number_format = g.WHOLE
            sheet.cell(row, 8).number_format = "0.0%"
            sheet.cell(row, 7).font = sheet.cell(row, 8).font = Font(name="Calibri", color=color, bold=True)
            row += 1
        row += 1
    g.section(sheet, row, "Göstergeler (tam tutar)")
    row += 1
    for label, value, fmt in kpis:
        sheet.cell(row, 1, label)
        cell = sheet.cell(row, 4, value)
        cell.alignment = Alignment(horizontal="left")
        g.table_row(sheet, row, 4)
        if fmt and value is not None:
            cell.number_format = fmt
        if label == "Yön" and value in ("Aleyhte", "Lehte"):
            cell.font = Font(name="Calibri", bold=True, color=RED if value == "Aleyhte" else GREEN)
        row += 1
    sheet.print_area = f"A1:H{row - 1}"
    book.active = 0
    for other_sheet in book.worksheets:
        other_sheet.sheet_view.tabSelected = other_sheet is sheet
    return sheet


def add_sheets(book, analysis, editable):
    """butce.write_report içinden çağrılır; mevcut sayfa düzenlerini değiştirmez."""
    rules = analysis["rules"]
    budget_year = analysis["budgetYear"]
    missing = analysis.get("missing", ())
    add_material_sheet(
        book, analysis["material"], rules, editable, budget_year, bool(analysis["detail"]) or not missing
    )
    if budget_year:
        add_forecast_sheet(book, analysis["forecast"], analysis["closing"])
        add_volume_sheet(book, analysis["volume"], analysis["caption"])
    facts = summary(
        analysis["detail"],
        analysis["material"],
        analysis["forecast"],
        analysis["checks"],
        analysis["warnings"],
        rules,
        analysis.get("missing", ()),
    )
    extra = analysis.get("surum")
    add_executive_sheet(book, facts, rules, analysis, extra)
    if extra:
        import surum

        surum.add_sheets(book, extra, budget_year)
    if analysis.get("pano") is not None:
        add_pano_sheet(book, analysis["pano"], analysis["months"], analysis["year"], budget_year, missing)


# --------------------------------------------------------------------------- Pano (filtreli yönetim panosu)
#
# Pivot/dilimleyici yerine formül tabanlıdır: her Excel sürümünde makrosuz çalışır, yenileme gerektirmez. VBA aynı
# düzeni yazar; eksik aylık tutar kuralında ayrılır (bakım modundaki makro onu 0 sayar). Veri satırları bölüm × gider kalemi × seçili ay düzeyindedir.

PANO_COLUMNS = [
    "Müdürlük",
    "Bölüm",
    "Gider grubu",
    "Gider kodu",
    "Gider kalemi",
    "Ay no",
    "Ay",
    "Gerçekleşen (TL)",
    "Bütçe (TL)",
    "Önceki yıl (TL)",
]


def pano_rows(config, snapshots, closing, months, names, year):
    """Pano verisi; boş (eksik) aylık tutarlar boş bırakılır. VBA: MakroAnaliz.PanoRows."""
    from butce import MONTHS

    rows = []
    budget_year = year == closing[0]
    # Kaynağı eksik bölüm, boş tutarlı satırlarla yazılır; onu içeren toplam kısmi kalmaz, boş görünür.
    empty = {code: (item, {}, {}) for (p, _), s in snapshots.items() if p == closing
             for code, (item, _, _) in s[0].items()}
    for name, mapping in config["bolumler"].items():
        if name not in names:
            continue
        snap = snapshots.get((closing, name))
        for code, (item, actual, budget) in sorted((snap[0] if snap else empty).items()):
            group = next((g for lo, hi, g in config["gider_gruplari"] if lo <= code <= hi), "Eşleşmeyen")
            for m in months:
                rows.append(
                    [
                        mapping["mudurluk"],
                        name,
                        group,
                        code,
                        item,
                        m,
                        f"{MONTHS[m - 1]} {year}",
                        actual.get((year, m)),
                        budget.get((year, m)) if budget_year else None,
                        actual.get((year - 1, m)),
                    ]
                )
    return rows


def pano_layout(rows, months, year):
    """Sayfa düzeni: filtre listeleri ve tablo satırları (Python ve VBA aynı sırayı kullanır)."""
    from butce import MONTHS

    def unique(index):
        return list(dict.fromkeys(r[index] for r in rows))

    return {
        "managers": unique(0),
        "departments": unique(1),
        "groups": unique(2),
        "months": [(m, f"{MONTHS[m - 1]} {year}") for m in months],
        "deptManagers": {r[1]: r[0] for r in rows},
    }


def add_pano_sheet(book, rows, months, year, budget_year, missing=()):
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation

    from butce import blank_note, missing_note

    layout = pano_layout(rows, months, year)
    data = book.create_sheet("_Pano Veri")
    data.append(PANO_COLUMNS)
    for row in rows:
        data.append(row)
    data.sheet_state = "hidden"
    lists = book.create_sheet("_Pano Liste")
    for col, values in enumerate((layout["managers"], layout["departments"], layout["groups"]), 1):
        lists.cell(1, col, "Tümü")
        for r, value in enumerate(values, 2):
            lists.cell(r, col, value)
    lists.sheet_state = "hidden"

    sheet = book.create_sheet("Pano", 1)
    last = max(len(rows) + 1, 2)
    ref = {c: f"'_Pano Veri'!${c}$2:${c}${last}" for c in "ABCFHIJ"}

    def crit(cell, column):
        return f'{ref[column]},IF({cell}="Tümü","*",{cell})'

    filters = f"{crit('$B$4', 'A')},{crit('$B$5', 'B')},{crit('$B$6', 'C')}"

    def guarded(value_col, criteria):
        # Boş aylık tutar varsa toplam yazılmaz: kısmi toplam "bütçe altında" gibi yanlış sonuç gösterirdi.
        return (
            f'=IF(OR(COUNTIFS({criteria})=0,COUNTIFS({criteria},{ref[value_col]},"=")>0),"",'
            f"SUMIFS({ref[value_col]},{criteria}))"
        )

    def total(value_col, extra=""):
        return guarded(value_col, filters + extra)

    def budget(extra=""):
        return total("I", extra) if budget_year else '=""'

    sheet["A1"] = "Pano"
    sheet["A1"].font = Font(size=16, bold=True, color="233C57")
    sheet["A2"] = (
        "Filtreleri B4:B6 hücrelerindeki açılır listelerden seçin; tablolar ve grafikler kendiliğinden "
        "güncellenir. Eksik aylık tutar içeren toplamlar boş kalır."
    )
    sheet["A2"].font = Font(color="5B6B75", italic=True)
    blank = [n for n in dict.fromkeys(r[1] for r in rows if r[7] is None) if n not in missing]
    notes = ([missing_note(missing)] if missing else []) + ([blank_note(blank)] if blank else [])
    if notes:
        sheet["A3"] = " · ".join(notes)
        sheet["A3"].font = Font(bold=True, color=RED)
    sheet["A7"] = f'=IF(COUNTIFS({filters})=0,"Filtre seçimleri eşleşmiyor; Müdürlük, Bölüm ve Gider grubunu kontrol edin.","")'
    sheet["A7"].font = Font(bold=True, color=RED)
    filter_fill = PatternFill("solid", fgColor="FFF4DA")
    header_fill = PatternFill("solid", fgColor="E7EEF2")
    for r, (label, column) in enumerate((("Müdürlük", "A"), ("Bölüm", "B"), ("Gider grubu", "C")), 4):
        sheet.cell(r, 1, label).font = Font(bold=True)
        cell = sheet.cell(r, 2, "Tümü")
        cell.fill = filter_fill
        count = len((layout["managers"], layout["departments"], layout["groups"])["ABC".index(column)]) + 1
        rule = DataValidation(
            type="list", formula1=f"'_Pano Liste'!${column}$1:${column}${count}", allow_blank=False,
            showErrorMessage=True, errorTitle="Geçersiz seçim",
        )
        rule.error = "Listeden seçin."
        sheet.add_data_validation(rule)
        rule.add(cell)

    kpis = [
        ("Gerçekleşen (TL)", total("H"), MONEY),
        ("Bütçe (TL)", budget(), MONEY),
        ("Gerçekleşen − bütçe (TL)", '=IF(OR(E4="",E5=""),"",E4-E5)', MONEY),
        ("Sapma (%)", '=IF(OR(E6="",E5=0),"",E6/E5)', PERCENT),
        ("Yön", '=IF(E6="","",IF(E6>0,"Aleyhte",IF(E6<0,"Lehte","Bütçede")))', None),
        ("Önceki yıl aynı aylar (TL)", total("J"), MONEY),
    ]
    for r, (label, formula, fmt) in enumerate(kpis, 4):
        sheet.cell(r, 4, label).font = Font(bold=True)
        cell = sheet.cell(r, 5, formula)
        if fmt:
            cell.number_format = fmt
    sheet["E8"].font = Font(bold=True)

    def header(row, col, titles):
        for i, title in enumerate(titles):
            cell = sheet.cell(row, col + i, title)
            cell.fill = header_fill
            cell.font = Font(bold=True, color="263746")
            cell.alignment = Alignment(wrap_text=True, vertical="center")

    month_row = 12
    header(
        month_row - 1,
        1,
        ["Ay", "Gerçekleşen (TL)", "Bütçe (TL)", "Önceki yıl (TL)", "Gerçekleşen − bütçe (TL)"],
    )
    for i, (m, title) in enumerate(layout["months"]):
        r = month_row + i
        extra = f",{ref['F']},{m}"
        sheet.cell(r, 1, title)
        sheet.cell(r, 2, total("H", extra))
        sheet.cell(r, 3, budget(extra))
        sheet.cell(r, 4, total("J", extra))
        sheet.cell(r, 5, f'=IF(OR(B{r}="",C{r}=""),"",B{r}-C{r})')
    month_end = month_row + len(layout["months"]) - 1

    group_row = month_end + 3
    header(
        group_row - 1,
        1,
        ["Gider grubu", "Gerçekleşen (TL)", "Bütçe (TL)", "Gerçekleşen − bütçe (TL)", "Sapma (%)"],
    )
    for i, group in enumerate(layout["groups"]):
        r = group_row + i
        extra = f',{ref["C"]},A{r}'
        sheet.cell(r, 1, group)
        scope = f"{crit('$B$4', 'A')},{crit('$B$5', 'B')}{extra}"
        sheet.cell(r, 2, guarded("H", scope))
        sheet.cell(r, 3, guarded("I", scope) if budget_year else '=""')
        sheet.cell(r, 4, f'=IF(OR(B{r}="",C{r}=""),"",B{r}-C{r})')
        sheet.cell(r, 5, f'=IF(OR(D{r}="",C{r}=0),"",D{r}/C{r})')
    group_end = group_row + len(layout["groups"]) - 1

    dept_row = group_end + 3
    header(
        dept_row - 1,
        1,
        ["Bölüm", "Müdürlük", "Gerçekleşen (TL)", "Bütçe (TL)", "Gerçekleşen − bütçe (TL)", "Sapma (%)"],
    )
    for i, name in enumerate(layout["departments"]):
        r = dept_row + i
        extra = f',{ref["B"]},A{r}'
        sheet.cell(r, 1, name)
        sheet.cell(r, 2, layout["deptManagers"][name])
        scope = f"{crit('$B$4', 'A')},{crit('$B$6', 'C')}{extra}"
        sheet.cell(r, 3, guarded("H", scope))
        sheet.cell(r, 4, guarded("I", scope) if budget_year else '=""')
        sheet.cell(r, 5, f'=IF(OR(C{r}="",D{r}=""),"",C{r}-D{r})')
        sheet.cell(r, 6, f'=IF(OR(E{r}="",D{r}=0),"",E{r}/D{r})')
    dept_end = dept_row + len(layout["departments"]) - 1

    for r in range(month_row, dept_end + 1):
        for c in range(2, 7):
            cell = sheet.cell(r, c)
            if isinstance(cell.value, str) and cell.value.startswith("="):
                is_rate = (group_row <= r <= group_end and c == 5) or (dept_row <= r <= dept_end and c == 6)
                cell.number_format = PERCENT if is_rate else MONEY
    for column, width in {"A": 24, "B": 20, "C": 20, "D": 26, "E": 22, "F": 14}.items():
        sheet.column_dimensions[column].width = width

    from ozet_gorunum import SHORT, labelled

    trend = BarChart()
    trend.type = "col"
    trend.title = "Aylık gerçekleşen ve bütçe (mn TL)"
    trend.add_data(
        Reference(
            sheet, min_col=2, max_col=3 if budget_year else 2, min_row=month_row - 1, max_row=month_end
        ),
        titles_from_data=True,
    )
    trend.set_categories(Reference(sheet, min_col=1, min_row=month_row, max_row=month_end))
    prior = LineChart()
    prior.add_data(
        Reference(sheet, min_col=4, min_row=month_row - 1, max_row=month_end), titles_from_data=True
    )
    trend += prior
    sheet.add_chart(labelled(trend, 26, 8.2, number_format=SHORT), "H8")  # donmuş ilk 7 satırın altı: bölme çizgisi grafiği kesmesin

    if budget_year:
        groups = BarChart()
        groups.type = "bar"
        groups.title = "Gider grubu: bütçe farkı (TL)"
        groups.add_data(
            Reference(sheet, min_col=4, min_row=group_row - 1, max_row=group_end), titles_from_data=True
        )
        groups.set_categories(Reference(sheet, min_col=1, min_row=group_row, max_row=group_end))
        groups.legend = None
        groups.x_axis.scaling.orientation = "maxMin"  # tablodaki sırayla
        sheet.add_chart(labelled(groups, 18, 8), "H25")
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = "A8"
    book.calculation.fullCalcOnLoad = True
    return sheet
