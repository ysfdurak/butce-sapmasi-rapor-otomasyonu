"""Veri modelinin Python benzetimi: model tabloları ve DAX ölçülerinin beklenen değerleri.

1. `uzun_tablolar()` powerquery/model/*.pq sorgularının üretmesi gereken tabloları, Butce_Veri'nin Python
   karşılığından (tools/pq_veri.py) üretir. CI'da gerçek M motorunun (PQTest) çıktısı bununla karşılaştırılır.
2. `Model` sınıfı tools/model_tanim.py'deki ölçülerin anlamını (boş ay kuralı, eksik kaynak, önemlilik…) Python'da
   uygular. Python motorunun kendi sonuçlarıyla (analiz.forecast_rows, material_rows) python/tests/test_model.py
   içinde karşılaştırılır.
3. `python tools/model_beklenen.py --yaz` Excel ve Power BI'da elle kontrol için docs/MODEL_BEKLENEN.md yazar.

DAX burada çalıştırılmaz (Linux'ta DAX motoru yok); DAX'ın bu anlamı doğru uyguladığı Windows'ta Excel ve Power BI
Desktop'ta MODEL_BEKLENEN.md tablosuyla doğrulanır.
"""

import argparse
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

import pq_veri  # noqa: E402

AY_ADLARI = ["Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım",
             "Aralık"]


def _kayitlar(rows):
    return [dict(zip(pq_veri.COLUMNS, r)) for r in rows]


def uzun_tablolar(rows):
    """powerquery/model/*.pq sorgularının Python karşılığı (aynı sütun adları ve satır sırası)."""
    k = _kayitlar(rows)
    kap = next(r for r in k if r["Tablo"] == "Kapanis")
    ky, ka = int(kap["Yıl"]), int(kap["Sayı"])

    def kapandi(y, m):
        return y < ky or (y == ky and m <= ka)

    gider = []
    for r in (r for r in k if r["Tablo"] == "Gider"):
        y = int(r["Yıl"])
        for m in range(1, 13):
            satir = {
                "Bölüm": r["Bölüm"],
                "Kod": int(r["Kod"]),
                "AyNo": y * 12 + m - 1,
                "Gerçekleşen Tutar": r[f"G{m}"] if kapandi(y, m) else None,
                "Bütçe Tutar": r[f"B{m}"],
                "İlk Bütçe Tutar": r[f"R{m}"],
                "Kapandı": 1 if kapandi(y, m) else 0,
            }
            if (satir["Gerçekleşen Tutar"] is not None or satir["Bütçe Tutar"] is not None
                    or satir["İlk Bütçe Tutar"] is not None or satir["Kapandı"] == 1):
                gider.append(satir)

    mud_sira = {r["Müdürlük"]: int(r["Sayı"]) for r in k if r["Tablo"] == "Mudurluk"}
    bolum = [{
        "Bölüm": r["Bölüm"], "Müdürlük": r["Müdürlük"], "Direktörlük": r["Direktörlük"], "Lokasyon": r["Metin"],
        "Bölüm Sırası": int(r["Sayı"]), "Müdürlük Sırası": mud_sira.get(r["Müdürlük"], 999),
        "Kaynak Var": 0 if not (r["Kaynak"] or "").strip() else 1,
    } for r in k if r["Tablo"] == "Bolum"]

    grup_sira = {r["Ad"]: int(r["Sayı"]) for r in k if r["Tablo"] == "GrupAd"}
    kalem, gorulen = [], set()
    for r in sorted((r for r in k if r["Tablo"] == "Kalem"), key=lambda r: r["Sayı"]):
        if int(r["Kod"]) in gorulen:
            continue
        gorulen.add(int(r["Kod"]))
        kalem.append({"Kod": int(r["Kod"]), "Gider Kalemi": r["Ad"], "Gider Grubu": r["Grup"],
                      "Kalem Sırası": len(kalem) + 1, "Grup Sırası": grup_sira.get(r["Grup"], 999)})

    yillar = [int(r["Yıl"]) for r in k if r["Tablo"] in ("Gider", "Adet", "Ciro") and r["Yıl"] is not None]
    takvim = []
    for y in range(min(yillar + [ky]), ky + 1):
        for m in range(1, 13):
            takvim.append({
                "AyNo": y * 12 + m - 1, "Tarih": f"{y}-{m:02d}-01", "Yıl": y, "Ay": m, "Ay Adı": AY_ADLARI[m - 1],
                "Ay Kısa": AY_ADLARI[m - 1][:3], "Ay Sıralı": f"{m:02d} {AY_ADLARI[m - 1]}", "Dönem Kodu": f"{y}-{m:02d}",
                "Dönem": "Bu yıl" if y == ky else "Geçen yıl" if y == ky - 1 else "Daha önce",
                "Ay Durumu": "Kapandı" if kapandi(y, m) else "Açık",
                "Kapanış Ayı": 1 if (y, m) == (ky, ka) else 0,
            })

    adet = []
    for r in (r for r in k if r["Tablo"] == "Adet"):
        y = int(r["Yıl"])
        for m in range(1, 13):
            s = {"Bölüm": r["Bölüm"], "AyNo": y * 12 + m - 1,
                 "İşlem Adedi": r[f"G{m}"] if kapandi(y, m) else None, "Bütçe İşlem Adedi": r[f"B{m}"]}
            if s["İşlem Adedi"] is not None or s["Bütçe İşlem Adedi"] is not None:
                adet.append(s)

    ciro = []
    for r in (r for r in k if r["Tablo"] == "Ciro"):
        y = int(r["Yıl"])
        for m in range(1, 13):
            s = {"AyNo": y * 12 + m - 1, "Ciro": r[f"G{m}"] if kapandi(y, m) else None, "Bütçe Ciro": r[f"B{m}"]}
            if s["Ciro"] is not None or s["Bütçe Ciro"] is not None:
                ciro.append(s)

    ayar = [{"Ad": r["Ad"], "Değer": r["Sayı"]} for r in k if r["Tablo"] == "Ayar" and r["Sayı"] is not None]
    return {"Gider": gider, "Bölüm": bolum, "Kalem": kalem, "Takvim": takvim, "Adet": adet, "Ciro": ciro,
            "Ayar": ayar, "_kapanis": (ky, ka)}


class Model:
    """Ölçülerin anlamı. Filtre: aylar (AyNo kümesi), bolumler ve kodlar (None = hepsi)."""

    def __init__(self, tablolar):
        self.t = tablolar
        self.ky, self.ka = tablolar["_kapanis"]
        self.ayar = {r["Ad"]: r["Değer"] for r in tablolar["Ayar"]}

    def aylar(self, yil, ay_listesi):
        return {yil * 12 + m - 1 for m in ay_listesi}

    def _gider(self, aylar, bolumler, kodlar):
        return [r for r in self.t["Gider"] if r["AyNo"] in aylar
                and (bolumler is None or r["Bölüm"] in bolumler) and (kodlar is None or r["Kod"] in kodlar)]

    def _eksik_kaynak(self, bolumler):
        return any(b["Kaynak Var"] == 0 for b in self.t["Bölüm"] if bolumler is None or b["Bölüm"] in bolumler)

    def gerceklesen(self, aylar, bolumler=None, kodlar=None):
        satir = self._gider(aylar, bolumler, kodlar)
        if self._eksik_kaynak(bolumler) or any(r["Kapandı"] == 1 and r["Gerçekleşen Tutar"] is None for r in satir):
            return None
        degerler = [r["Gerçekleşen Tutar"] for r in satir if r["Gerçekleşen Tutar"] is not None]
        return round(sum(degerler), 2) if degerler else None

    def _butce(self, aylar, bolumler, kodlar, sutun):
        satir = self._gider(aylar, bolumler, kodlar)
        if self._eksik_kaynak(bolumler) or any(r[sutun] is None for r in satir) or not satir:
            return None
        return round(sum(r[sutun] for r in satir), 2)

    def butce(self, aylar, bolumler=None, kodlar=None):
        return self._butce(aylar, bolumler, kodlar, "Bütçe Tutar")

    def ilk_butce(self, aylar, bolumler=None, kodlar=None):
        return self._butce(aylar, bolumler, kodlar, "İlk Bütçe Tutar")

    @staticmethod
    def fark(a, b):
        return None if a is None or b is None else round(a - b, 2)

    @staticmethod
    def oran(a, b):
        return None if a is None or b in (None, 0) else a / b

    def bu_yil(self, kapandi=None):
        return {r["AyNo"] for r in self.t["Takvim"] if r["Dönem"] == "Bu yıl"
                and (kapandi is None or (r["Ay Durumu"] == "Kapandı") == kapandi)}

    def olculer(self, aylar, bolumler=None, kodlar=None):
        g = self.gerceklesen(aylar, bolumler, kodlar)
        b = self.butce(aylar, bolumler, kodlar)
        sapma = self.fark(g, b)
        ilk = self.ilk_butce(aylar, bolumler, kodlar)
        onceki = self.gerceklesen({a - 12 for a in aylar}, bolumler, kodlar)
        ytd = self.gerceklesen(self.bu_yil(True), bolumler, kodlar)
        yillik = self.butce(self.bu_yil(), bolumler, kodlar)
        acik = self.bu_yil(False)
        kalan = self.butce(acik, bolumler, kodlar) if acik else None
        tahmin = None if ytd is None else round(ytd + (kalan or 0), 2)
        adet = [r for r in self.t["Adet"] if r["AyNo"] in aylar and (bolumler is None or r["Bölüm"] in bolumler)]
        g_adet = sum(r["İşlem Adedi"] for r in adet if r["İşlem Adedi"] is not None) or None
        b_adet = sum(r["Bütçe İşlem Adedi"] for r in adet if r["Bütçe İşlem Adedi"] is not None) or None
        ciro = sum(r["Ciro"] for r in self.t["Ciro"] if r["AyNo"] in aylar and r["Ciro"] is not None) or None
        return {
            "Gerçekleşen": g,
            "Bütçe": b,
            "Sapma": sapma,
            "Sapma %": self.oran(sapma, b),
            "Yön": None if sapma is None else "Aleyhte" if sapma > 0 else "Lehte" if sapma < 0 else "Bütçede",
            "İlk Bütçe": ilk,
            "Bütçe Değişimi": self.fark(b, ilk),
            "Önceki Yıl Gerçekleşen": onceki,
            "Yıllık Değişim %": self.oran(self.fark(g, onceki), onceki),
            "Yıl Başından Gerçekleşen": ytd,
            "Yıllık Bütçe": yillik,
            "Yıl Sonu Tahmini": tahmin,
            "Yıl Sonu Farkı": self.fark(tahmin, yillik),
            "Gidişe Göre Yıl Sonu": None if ytd is None else round(ytd * 12 / self.ka, 2),
            "Gerçekleşen Adet": g_adet,
            "Birim Maliyet": self.oran(g, g_adet),
            "Bütçe Birim Maliyet": self.oran(b, b_adet),
            "Gider / Ciro": self.oran(g, ciro),
            "Önemli Sapma Sayısı": len(self.onemli_sapmalar(aylar, bolumler, kodlar)),
        }

    def onemli_sapmalar(self, aylar, bolumler=None, kodlar=None):
        """Bölüm × kalem düzeyinde önemli sapmalar (analiz.is_material ile aynı kural)."""
        tutar, oran = self.ayar["onemlilik_tutari"], self.ayar["onemlilik_orani"]
        gruplar = {}
        for r in self._gider(aylar, bolumler, kodlar):
            gruplar.setdefault((r["Bölüm"], r["Kod"]), []).append(r)
        sonuc = []
        for (bolum, kod), satir in sorted(gruplar.items()):
            if self._eksik_kaynak({bolum}):
                continue
            if any(r["Kapandı"] == 1 and r["Gerçekleşen Tutar"] is None for r in satir):
                continue
            if any(r["Bütçe Tutar"] is None for r in satir):
                continue
            g = [r["Gerçekleşen Tutar"] for r in satir if r["Gerçekleşen Tutar"] is not None]
            if not g:
                continue
            b = round(sum(r["Bütçe Tutar"] for r in satir), 2)
            s = round(sum(g) - b, 2)
            if abs(s) < tutar:
                continue
            if b == 0 or abs(s / b) >= oran:
                sonuc.append((bolum, kod, s))
        return sonuc

    def mudurluk_bolumleri(self, mudurluk):
        return {b["Bölüm"] for b in self.t["Bölüm"] if b["Müdürlük"] == mudurluk}

    def grup_kodlari(self, grup):
        return {k["Kod"] for k in self.t["Kalem"] if k["Gider Grubu"] == grup}


def senaryolar(model):
    ky, ka = model.ky, model.ka
    ytd = model.aylar(ky, range(1, ka + 1))
    return [
        ("Direktörlük · Ocak–kapanış (dilimleyiciler boş)", ytd, None, None),
        ("Yalnız kapanış ayı", model.aylar(ky, [ka]), None, None),
        ("Depolama müdürlüğü · Ocak, Mart, Mayıs", model.aylar(ky, [1, 3, 5]), model.mudurluk_bolumleri("Depolama"),
         None),
        ("Personel Giderleri grubu · Ocak–kapanış", ytd, None, model.grup_kodlari("Personel Giderleri")),
    ]


def bicim(deger, tur):
    if deger is None:
        return "(boş)"
    if isinstance(deger, str):
        return deger
    if tur == "yuzde":
        return f"%{deger * 100:,.1f}".replace(",", "X").replace(".", ",").replace("X", ".")
    if tur == "birim":
        return f"{deger:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"{deger:,.0f}".replace(",", ".")


def beklenen_md(model):
    import model_tanim as T

    tur = {o[0]: o[3] for o in T.OLCULER}
    ss = senaryolar(model)
    olcu_listesi = list(model.olculer(ss[0][1]).keys())
    s = [
        "# Veri modeli: beklenen değerler (elle kontrol)",
        "",
        "Bu sayfa `python tools/model_beklenen.py --yaz` ile örnek veriden üretilir; elle düzenlemeyin.",
        "Power Pivot (Excel) ve Power BI'da aynı seçimle aynı sayıları görmelisiniz. Kurulum: [POWER_PIVOT.md](POWER_PIVOT.md).",
        "",
        f"Örnek veri: `python/ornek/Ayarlar.xlsx`, kapanış {model.ky}-{model.ka:02d}. Ölçüler Python motorunun sonuçlarıyla "
        "`python/tests/test_model.py` içinde karşılaştırılır (yıl sonu tahmini, önemli sapma sayısı).",
        "",
        "| Ölçü | " + " | ".join(s_[0] for s_ in ss) + " |",
        "| --- |" + " ---: |" * len(ss),
    ]
    for ad in olcu_listesi:
        s.append(f"| {ad} | " + " | ".join(bicim(model.olculer(a, b, k)[ad], tur.get(ad, "tutar")) for _, a, b, k in ss)
                 + " |")
    s += [
        "",
        "Seçim nasıl yapılır:",
        "",
        "- **Power BI** (`Bütçe sapması` sayfası; sayfa filtresi Dönem = Bu yıl ve Ay Durumu = Kapandı): "
        "Ay Adı, Müdürlük ve Gider Grubu dilimleyicileri.",
        "- **Excel Power Pivot** (`Pano` sayfası): aynı alanların dilimleyicileri. Ay seçimini **Ay Adı** "
        "dilimleyicisinde Ctrl ile çoklu yapın.",
        "",
        "Yıl Başından Gerçekleşen, Yıllık Bütçe, Yıl Sonu Tahmini ve Gidişe Göre Yıl Sonu ay seçiminden bağımsızdır.",
    ]
    return "\n".join(s) + "\n"


def model_olustur(ayar=None):
    rows = pq_veri.build(ayar or ROOT / "python" / "ornek" / "Ayarlar.xlsx")
    return Model(uzun_tablolar(rows))


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--yaz", action="store_true", help="docs/MODEL_BEKLENEN.md dosyasını yaz")
    a = p.parse_args()
    model = model_olustur()
    metin = beklenen_md(model)
    if a.yaz:
        (ROOT / "docs" / "MODEL_BEKLENEN.md").write_text(metin, encoding="utf-8", newline="\n")
        print("docs/MODEL_BEKLENEN.md yazıldı")
    else:
        print(metin)


if __name__ == "__main__":
    main()
