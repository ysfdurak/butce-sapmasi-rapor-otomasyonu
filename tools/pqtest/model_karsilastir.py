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
from karsilastir import esit  # noqa: E402


# Olgu tablolarında satır sırası anlamsızdır (Butce_Veri'nin Gider bloğu M'de ve Python'da farklı sırada gelir);
# bu tablolar anahtara göre sıralanıp karşılaştırılır. Boyutlarda sıra korunur (Kalem Sırası vb. ona bağlı).
SIRALA = {"Gider": ("Bölüm", "Kod", "AyNo"), "Adet": ("Bölüm", "AyNo")}


def tablo_bul(nesne, sutunlar):
    """PQTest çıktısında başlığı `sutunlar` olan tablo metnini bulur. Json.FromValue Türkçe harfleri \\u00f6
    biçiminde kaçırabildiği için metin önekiyle değil, ayrıştırıp başlığa bakarak aranır."""
    if isinstance(nesne, str) and nesne.startswith("[["):
        try:
            tablo = json.loads(nesne)
        except ValueError:
            return None
        return tablo if tablo and tablo[0] == sutunlar else None
    degerler = nesne.values() if isinstance(nesne, dict) else nesne if isinstance(nesne, list) else []
    for x in degerler:
        bulunan = tablo_bul(x, sutunlar)
        if bulunan:
            return bulunan
    return None


def hata_ozeti(ham):
    """Sorgu metnini (Details) atlayıp M motorunun hata iletisini gösterir."""
    def temizle(x):
        if isinstance(x, dict):
            return {k: temizle(v) for k, v in x.items() if k not in ("Details", "DataSourceAnalysis")}
        if isinstance(x, list):
            return [temizle(v) for v in x]
        return x
    return json.dumps(temizle(ham), ensure_ascii=False, indent=1)[:4000]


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
        tablo = tablo_bul(ham, sutunlar)
        if tablo is None:
            print(hata_ozeti(ham))
            print(f"HATA {ad}: başlığı {sutunlar} olan sorgu sonucu bulunamadı")
            hata += 1
            continue
        pq = tablo[1:]
        bek = [[r[s] for s in sutunlar] for r in beklenen[ad]]
        if ad in SIRALA:
            ix = [sutunlar.index(k) for k in SIRALA[ad]]
            pq.sort(key=lambda r: tuple(str(r[i]) for i in ix))
            bek.sort(key=lambda r: tuple(str(r[i]) for i in ix))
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
