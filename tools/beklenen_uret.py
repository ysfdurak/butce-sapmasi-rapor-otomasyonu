"""Örnek verinin beklenen sonuçlarını Python motorundan yazar: makro/Beklenen_Sonuclar.json ve
makro/Sentetik_Beklenen_Sonuclar.xlsx (makronun Windows'taki karşılaştırma referansı).

Kullanım (depo kökünden):
    python tools/beklenen_uret.py           # örnek veri değişince yeniden yazar
    python tools/beklenen_uret.py --denetle # dosyalar örnek veriyle uyuşmuyorsa hata (python/tests/test_ornek_enflasyon.py de koşar)
"""
import json
import sys
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "python"))
from model import Dataset  # noqa: E402

JSON = ROOT / "makro" / "Beklenen_Sonuclar.json"
XLSX = ROOT / "makro" / "Sentetik_Beklenen_Sonuclar.xlsx"
AYLAR = range(1, 11)


def hesapla(d):
    """(özet satırları, birim satırları, ay seçimi satırları)"""
    ozet, birim, gruplar = [], [], []
    satir = {r["name"]: r["values"][0] for r in d.query({})["unit"]["rows"] if r["kind"] == "department"}
    for m in dict.fromkeys(b["mudurluk"] for b in d.config["bolumler"].values()):
        bolumler = [n for n in d.departments if d.config["bolumler"][n]["mudurluk"] == m]
        gruplar.append((m, bolumler))
    tum = [n for _, b in gruplar for n in b]

    def ekle(ad, duzey, kapsam):
        onceki, fiili, butce = (d.aggregate(kapsam, [y], AYLAR, a) for y, a in ((2025, "actual"), (2026, "actual"), (2026, "budget")))
        ozet.append([ad, duzey, *map(float, (onceki, fiili, butce, butce - fiili, (fiili - butce) / butce))])
        adet, eski_adet = (d.aggregate(kapsam, [y], AYLAR, "count") for y in (2026, 2025))
        toplam = d.aggregate(tum, [2026], AYLAR)
        agirlik = sum(satir[n]["managerWeight"] * satir[n]["rate"] for n in kapsam) if duzey != "Bölüm" else None
        duzeltilmis = sum(d.aggregate([n], [2025], AYLAR) * (1 + satir[n]["inflation"]) for n in kapsam) / eski_adet
        if duzey == "Bölüm":
            s = satir[ad]
            ek = [s["rate"], 1 + s["inflation"], s["managerWeight"], s["managerWeight"] * s["rate"], s["weight"], s["weight"] * s["rate"], s["budget"]]
            grup = d.config["bolumler"][ad]["mudurluk"]
        else:
            grup, genel = duzey, sum(satir[n]["weight"] * satir[n]["rate"] for n in kapsam)
            if ad == "Lojistik Direktörlüğü":
                ek = [genel, None, None, None, 1, genel, None]
            else:
                ek = [agirlik, None, 1, agirlik, fiili / toplam, genel, None]
        birim.append([ad, grup, *(None if v is None else float(v) for v in
                      (fiili, adet, fiili / adet, onceki, eski_adet, onceki / eski_adet, duzeltilmis, *ek))])

    for m, bolumler in gruplar:
        for n in bolumler:
            ekle(n, "Bölüm", [n])
        ekle(m, "Müdürlük toplamı", bolumler)
    ekle("Lojistik Direktörlüğü", "Direktörlük toplamı", tum)
    secim = []
    for aylar in (list(AYLAR), [1, 3, 5], [2]):
        fiili, butce = (d.aggregate(tum, [2026], aylar, a) for a in ("actual", "budget"))
        giris = next(r for r in d.query({"filters": {"month": aylar}, "bmLocal": ["Giriş"]})["unit"]["rows"])["values"][0]
        secim.append({"months": aylar, "actual_TL": str(fiili), "budget_TL": str(butce), "budget_minus_actual_TL": str(butce - fiili),
                      "factor_Giris": str(1 + giris["inflation"])})
    return ozet, birim, secim


def ayni(a, b):
    if isinstance(a, (list, tuple)) and isinstance(b, (list, tuple)):
        return len(a) == len(b) and all(map(ayni, a, b))
    if isinstance(a, dict) and isinstance(b, dict):
        return a.keys() == b.keys() and all(ayni(a[k], b[k]) for k in a)
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) <= 1e-9 * max(1, abs(a), abs(b))
    return a == b


def farklar(d=None):
    d = d or Dataset(ROOT / "python" / "ornek" / "Ayarlar.xlsx", (2026, 10))
    yeni = dict(zip(("summary", "unit_rows", "vectors"), hesapla(d)))
    eski = json.loads(JSON.read_text(encoding="utf-8"))
    ws = openpyxl.load_workbook(XLSX)["Beklenen Genel Özet"]
    kitap = [list(r) for r in ws.iter_rows(min_row=6, max_row=5 + len(yeni["summary"]), values_only=True)]
    fark = [f"Beklenen_Sonuclar.json › {k}[{i}]: {e} ≠ {y}" for k in yeni for i, (e, y) in enumerate(zip(eski[k], yeni[k])) if not ayni(e, y)]
    fark += [f"Sentetik_Beklenen_Sonuclar.xlsx › {y[0]}" for e, y in zip(kitap, yeni["summary"]) if not ayni(e, y)]
    return fark, yeni, eski


def main():
    fark, yeni, eski = farklar()
    if "--denetle" in sys.argv:
        print("\n".join(fark) or "Beklenen sonuçlar örnek veriyle uyuşuyor.")
        raise SystemExit(bool(fark))
    JSON.write_text(json.dumps({**eski, **yeni}, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    kitap = openpyxl.load_workbook(XLSX)
    ws = kitap["Beklenen Genel Özet"]
    for r, satir in enumerate(yeni["summary"], 6):
        for c, v in enumerate(satir, 1):
            ws.cell(r, c).value = v
    kitap.save(XLSX)
    print(len(fark), "satır yenilendi")


if __name__ == "__main__":
    main()
