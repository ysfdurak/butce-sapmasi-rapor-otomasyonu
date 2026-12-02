"""Veri modeli sorgularının gerçek M motoru çıktısını Python benzetimiyle (tools/model_beklenen.py) karşılaştırır.

Kullanım: python tools/pqtest/model_karsilastir.py <model_calistir.ps1 çıktı klasörü> <Ayarlar.xlsx> [--kapanis yyyy-mm] [--mudurluk ad]
Satır sayısı, sütun adları ve sırası, her hücre (sayılar 1e-6 göreli toleransla) birebir aynı olmalı.
"""

import argparse
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
sys.path.insert(0, str(Path(__file__).resolve().parent))
import model_beklenen  # noqa: E402
import model_tanim as T  # noqa: E402
import pq_veri  # noqa: E402
from karsilastir import bul, esit  # noqa: E402


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("klasor")
    ap.add_argument("ayar")
    ap.add_argument("--kapanis", default="")
    ap.add_argument("--mudurluk", default="")
    a = ap.parse_args()
    kapanis = tuple(map(int, a.kapanis.split("-"))) if a.kapanis else None
    beklenen = model_beklenen.uzun_tablolar(pq_veri.build(a.ayar, kapanis, a.mudurluk or None))
    hata = 0
    for ad, tanim in T.TABLOLAR.items():
        sutunlar = [s[0] for s in tanim["sutunlar"]]
        ham = json.loads((Path(a.klasor) / f"{ad}.json").read_text(encoding="utf-8-sig"))
        metin = bul(ham, '[["' + sutunlar[0] + '"')
        if metin is None:
            print(json.dumps(ham, ensure_ascii=False, indent=1)[:4000])
            print(f"HATA {ad}: sorgu sonucu bulunamadı")
            hata += 1
            continue
        tablo = json.loads(metin)
        if tablo[0] != sutunlar:
            print(f"HATA {ad}: sütunlar {tablo[0]} ≠ {sutunlar}")
            hata += 1
            continue
        pq = tablo[1:]
        bek = [[r[s] for s in sutunlar] for r in beklenen[ad]]
        farkli = 0
        for i, (x, y) in enumerate(zip(pq, bek)):
            for s, u, v in zip(sutunlar, x, y):
                if s == "Tarih":
                    u, v = str(u)[:10], str(v)[:10]
                if not esit(u, v):
                    farkli += 1
                    if farkli <= 5:
                        print(f"  {ad} satır {i + 1} {s}: M={u!r} Python={v!r}")
        durum = "tamam" if not farkli and len(pq) == len(bek) else "FARK"
        print(f"{ad}: M {len(pq)} satır, Python {len(bek)} satır, {farkli} hücre farkı → {durum}")
        hata += farkli + (len(pq) != len(bek))
    raise SystemExit(1 if hata else 0)


if __name__ == "__main__":
    main()
