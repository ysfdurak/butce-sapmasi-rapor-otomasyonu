"""Örnek verinin geçmiş yıllarını gerçek enflasyona (TÜFE) göre yeniden ölçekler. Bir kez çalıştırıldı (22 Aralık 2026).

Neden: örnek veride gider, ciro ve endeks 2020'den 2026'ya yılda yaklaşık %10 artıyordu. Türkiye'de aynı dönemde tüketici
fiyatları yaklaşık 9 katına çıktı; bütçeyle çalışan biri geçen yıl karşılaştırmasını gerçek dışı buluyordu.

Ne yapar:
  - 2026 gerçekleşen ve bütçe tutarları DEĞİŞMEZ (Ocak–Ekim gerçekleşen 3.449.383.390,31 TL, bütçe 3.440.938.980,13 TL).
  - 2020–2025 gider ve ciro: eski veride her yıla gömülü %9,5 fiyat artışı çıkarılır, yerine aynı ayın TÜFE artışı konur.
    İş hacmi ve fiyat dışı gerçek büyüme (yılda yaklaşık %5) aynı kalır. Kişi ve işlem adedi değişmez.
  - Endeks: bölümün Ocak 2021 değeri korunur, sonrası TÜFE ile aynı oranda artar.
  - Toplam satırı ve Kontrol dosyası yeniden toplanır; eskisinde bilerek bırakılmış fark varsa korunur.
Kaynak: TÜİK Tüketici Fiyat Endeksi, 2025=100. Aralık 2026 henüz yayımlanmadı: Kasım'ın yıllık artışı kullanılır.
Kullanım: python tools/ornek_enflasyon.py --uygula   (yalnız eski veride çalışır; dönüştürülmüş veride durur)
Denetim: python/tests/test_ornek_enflasyon.py
"""
import sys
from datetime import datetime
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
ESKI_YILLIK = Decimal("1.095")
TUFE = {
    2020: "14.025066 14.074387 14.154809 14.275755 14.470212 14.634196 14.719644 14.846873 14.991381 15.310868 15.662711 15.858425",
    2021: "16.125135 16.271527 16.446507 16.722641 16.871233 17.198887 17.509264 17.705291 17.927079 18.356203 19.000831 21.580287",
    2022: "23.976596 25.129513 26.502647 28.423653 29.270905 30.720377 31.446998 31.906280 32.887673 34.053470 35.035492 35.449851",
    2023: "37.806892 38.995936 39.888740 40.840289 40.857881 42.459714 46.488642 50.712968 53.123414 54.947662 56.750548 58.411754",
    2024: "62.327275 65.150195 67.210681 69.347819 71.683497 72.859662 75.209791 77.070794 79.358408 81.643823 83.475925 84.334173",
    2025: "88.578291 90.591970 92.820524 95.601977 97.063071 98.395995 100.421925 102.465761 105.780006 108.477581 109.415936 110.386963",
    2026: "115.73 119.16 121.47 126.55 128.72 129.99 132.31 134.75 137.23 140.77 142.33",
}
TUFE = {(y, m): Decimal(v) for y, s in TUFE.items() for m, v in enumerate(s.split(), 1)}
TUFE[2026, 12] = TUFE[2025, 12] * TUFE[2026, 11] / TUFE[2025, 11]
KURUS, SIFIR = Decimal("0.01"), Decimal(0)
ADET = {"Personel 1", "Personel 2", "Personel 3", "Personel 4", "İşlem Adedi"}
KONTROL = {"Ürün Kabul Toplamı": ("Giriş", "Tartım")}


def carpan(yil, ay):
    """Eski tutardan yenisine: gömülü %9,5 yerine TÜFE. 2026 için 1."""
    return ESKI_YILLIK ** (2026 - yil) * TUFE[yil, ay] / TUFE[2026, ay]


def tl(x):
    return Decimal(str(x)).quantize(KURUS, ROUND_HALF_UP)


def tarihli(satir):
    return [(c.column, c.value) for c in satir if isinstance(c.value, datetime)]


def yaz(hucre, deger):
    hucre.value = int(deger) if deger == deger.to_integral_value() and isinstance(hucre.value, int) else float(deger)


def maliyet(yol):
    """Dosyayı dönüştürür, {(bölüm, yıl, ay): (eski toplam, yeni toplam)} döndürür (yalnız gerçekleşen blok)."""
    wb, toplam = openpyxl.load_workbook(yol), {}
    for ws in wb.worksheets:
        baslik = next((r for r in range(1, ws.max_row + 1) if ws.cell(r, 57).value == "Gider / Gösterge"), None)
        if not baslik:
            continue
        for sutun, t in tarihli(ws[baslik]):
            gider = [r for r in range(baslik + 1, ws.max_row + 1) if ws.cell(r, 57).value and ws.cell(r, 57).value not in ADET]
            h, eski, yeni = ws.cell(max(gider) + 1, sutun), SIFIR, SIFIR
            for r in gider:
                c = ws.cell(r, sutun)
                if c.value is None:
                    continue
                e = tl(c.value)
                y = e if t.year == 2026 else (e * carpan(t.year, t.month)).quantize(KURUS, ROUND_HALF_UP)
                eski, yeni = eski + e, yeni + y
                if y != e:
                    yaz(c, y)
            if t.year < 2026 and h.value is not None:
                yaz(h, yeni + tl(h.value) - eski)
            toplam.setdefault((ws.title, t.year, t.month), (eski, yeni))
    wb.save(yol)
    return toplam


def kontrol(yol, toplam):
    wb = openpyxl.load_workbook(yol)
    ws = wb["Kontrol"]
    for sutun, t in tarihli(ws[18]):
        if t.year >= 2026:
            continue
        c = ws.cell(19, sutun)
        if c.value is not None:
            yaz(c, (tl(c.value) * carpan(t.year, t.month)).quantize(KURUS, ROUND_HALF_UP))
        for r in range(25, 36):
            c = ws.cell(r, sutun)
            if c.value is None:
                continue
            parca = [toplam[b, t.year, t.month] for b in KONTROL.get(ws.cell(r, 3).value, (ws.cell(r, 3).value,))]
            yaz(c, tl(c.value) + sum(y - e for e, y in parca))
    wb.save(yol)


def endeks(yol):
    wb = openpyxl.load_workbook(yol)
    ws = wb["Endeks"]
    ay = tarihli(ws[17])
    son = ay[-1][1]
    for r in range(18, 30):
        taban = Decimal(str(ws.cell(r, ay[0][0]).value))
        for sutun, t in ay:
            ws.cell(r, sutun).value = float((taban * TUFE[t.year, t.month] / TUFE[2021, 1]).quantize(Decimal("0.0001"), ROUND_HALF_UP))
        s = ay[-1][0]
        ws.cell(r, s + 2).value = float((TUFE[son.year, son.month] / TUFE[son.year - 1, son.month]).quantize(Decimal("0.000001")))
        ws.cell(r, s + 3).value = float((TUFE[son.year, son.month] / TUFE[son.year, 1]).quantize(Decimal("0.000001")))
    wb.save(yol)


def main():
    if "--uygula" not in sys.argv:
        raise SystemExit(__doc__)
    for klasor in (ROOT / "python" / "ornek", ROOT / "makro" / "ornek"):
        ws = openpyxl.load_workbook(klasor / "Endeks_2026_10.xlsx")["Endeks"]
        if abs(ws["BU18"].value / ws["BI18"].value - 1.095) > 0.001:
            raise SystemExit(f"{klasor}: veri zaten dönüştürülmüş, iki kez uygulanmaz.")
        for ay, kontroller in (("Ekim", ("Kontrol.xlsx", "Kontrol_10.xlsx")), ("Eylül", ("Kontrol_09.xlsx",))):
            toplam = {}
            for yol in sorted((klasor / "maliyet").glob(f"{ay} 2026 - Dosya *.xlsx")):
                toplam.update(maliyet(yol))
            for ad in kontroller:
                kontrol(klasor / ad, toplam)
        for ad in ("Endeks_2026_09.xlsx", "Endeks_2026_10.xlsx"):
            endeks(klasor / ad)
        print(klasor.relative_to(ROOT), "dönüştürüldü")


if __name__ == "__main__":
    main()
