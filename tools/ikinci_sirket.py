"""İkinci sentetik örnek: ilk örnekten bilerek farklı düzende tek kitap (python/ornek/ikinci_sirket/Butce Takip.xlsx).

Farklar: bütün bilgiler tek dosyada, dosya adında ay yok, seviye adı "Bölge", direktörlük / lokasyon / müdürlük altı yok,
işlem adedi ve personel satırı yok, endeks yok, giderlerin hemen altında "Toplam" satırı var, tablo B4'ten başlar.
Çalıştırma: python tools/ikinci_sirket.py
"""
import random
import sys
from datetime import date
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path[:0] = [str(p) for p in (ROOT / "python" / "wheels").glob("*.whl")]
from openpyxl import Workbook  # noqa: E402
from openpyxl.styles import Font, PatternFill  # noqa: E402

DEPOTS = {"Gebze Depo": 3.1, "Esenyurt Depo": 2.6, "Ankara Depo": 1.7, "İzmir Depo": 1.5, "Nakliye": 4.2, "Genel Merkez": 1.1}
ITEMS = {"Maaşlar": 900, "SGK İşveren Payı": 190, "Fazla Mesai": 70, "Yemek": 85, "Servis": 75, "Kira": 420, "Elektrik": 95,
         "Güvenlik": 60, "Temizlik": 45, "Forklift Kirası": 110, "Bakım Onarım": 55, "Ambalaj": 130, "Akaryakıt": 160, "Diğer": 30}
CLOSING = 10


def main():
    rnd = random.Random(2026)
    book = Workbook()
    cover = book.active
    cover.title = "Özet"
    cover["A1"] = "Bütçe takip dosyası · sentetik veri"
    bold, fill = Font(bold=True), PatternFill("solid", fgColor="DDE6EE")
    actual = [date(y, m, 1) for y in (2025, 2026) for m in range(1, 13) if (y, m) <= (2026, CLOSING)]
    budget = [date(2026, m, 1) for m in range(1, 13)]
    for depot, scale in DEPOTS.items():
        s = book.create_sheet(depot)
        s["B2"] = depot
        s["B2"].font = bold
        s["B4"] = "Gider kalemi"
        first_budget = 3 + len(actual) + 1
        s.cell(3, 3, "Gerçekleşen").font = bold
        s.cell(3, first_budget, "Bütçe").font = bold
        for i, d in enumerate([*actual, None, *budget]):
            if d:
                c = s.cell(4, 3 + i, d)
                c.number_format, c.font, c.fill = "mmm yy", bold, fill
        for r, (item, base) in enumerate(ITEMS.items(), 5):
            s.cell(r, 2, item)
            level = base * scale * rnd.uniform(0.85, 1.15)
            for i, d in enumerate(actual):
                growth = 1.33 if d.year == 2026 else 1
                s.cell(r, 3 + i, round(level * growth * rnd.uniform(0.9, 1.12) * 1000, 2))
            for i in range(12):
                s.cell(r, first_budget + i, round(level * 1.31 * 1000, 2))
        last = 5 + len(ITEMS)
        s.cell(last, 2, "Toplam").font = bold
        for c in [*range(3, 3 + len(actual)), *range(first_budget, first_budget + 12)]:
            s.cell(last, c, round(sum(s.cell(r, c).value for r in range(5, last)), 2)).font = bold
        s.column_dimensions["B"].width = 22
        s.freeze_panes = "C5"
    s = book.create_sheet("Ciro")
    s["A1"] = "Aylık ciro"
    s["A4"] = "Ciro (TL)"
    for i, d in enumerate([*actual, None, *budget]):
        if d:
            s.cell(3, 2 + i, d).number_format = "mmm yy"
            s.cell(4, 2 + i, round((52 if d.year == 2025 else 71) * 1e6 * rnd.uniform(0.94, 1.07), 2))
    path = ROOT / "python" / "ornek" / "ikinci_sirket" / "Butce Takip.xlsx"
    path.parent.mkdir(parents=True, exist_ok=True)
    book.save(path)
    print(path)


if __name__ == "__main__":
    main()
