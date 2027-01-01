"""Metin tutar kuralı üç yolda aynı mı: Power Query (gerçek M motoru) ile Python (butce.text_number, butce.lone_dash).

    python tools/pqtest/metin_sayi.py uret <sorgu.pq>             # powerquery/Butce_Veri.pq'daki işlevler + metin listesi
    python tools/pqtest/metin_sayi.py karsilastir <pqtest.json>   # PQTest çıktısını Python ile karşılaştırır

İşlevler sorgudan olduğu gibi alınır, elle kopya tutulmaz. Makro (VBA) eşi: MakroOrtak.TextNumber, LoneDash.
"""

import json
import random
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path[:0] = [str(ROOT / "python"), str(Path(__file__).parent)]
from bootstrap import dependencies  # noqa: E402

dependencies()  # openpyxl paketteki wheels klasöründen
import butce  # noqa: E402

EKSI = ["", "-", "- ", "\u2212", "\u2212 ", "\u2013", "\u2013 ", "\u2010", "\u2011", "\ufe63", "\uff0d", "+", "--", "\u2014"]
DEGER = ["0", "5", "250", "1250", "1.250", "1,250", "1.250,50", "1,250.50", "12.345.678", "12,345,678.9", "0,75", "0.75", "1234.5", "1 250", "1\u00a0250,5", "007", "0.500", "0,500", "0.500,25", "007.500"]
BICIM = ["{e}{d}", "({e}{d})", "{d}{e}", "{e}{d} TL", "{e}₺{d}", "₺{e}{d}", "({e}{d} TL)", "{d}{e} TL", "{d} TL{e}", " {e}{d} ", "({d}{e})", "{e}({d})"]


def metinler():
    tests = ROOT / "python/tests"
    yazim = json.loads((tests / "eksi-yazimlari.json").read_text(encoding="utf-8"))
    iade = json.loads((tests / "iade-raporu.json").read_text(encoding="utf-8"))
    out = [b.format(e=e, d=d) for e in EKSI for d in DEGER for b in BICIM]
    out += [t for t, _ in yazim["eksi"]] + yazim["degil"] + yazim["bos"] + [s[2] for s in iade["satirlar"]]
    r = random.Random(4134)
    out += ["".join(r.choice("0123456789.,-\u2212\u2013() TL₺+") for _ in range(r.randint(1, 9))) for _ in range(2000)]
    return [t for t in dict.fromkeys(out) if t.strip()]


def m_metni(t):
    return '"' + "".join(c if " " <= c <= "~" and c not in '#"' else f"#({ord(c):04X})" for c in t) + '"'


def uret(cikti):
    kod = (ROOT / "powerquery/Butce_Veri.pq").read_text(encoding="utf-8")
    islevler = kod[kod.index("    // Metin olarak girilmiş tutar:"):kod.index("    // Başlık hücresindeki dönem (yyyymm)")]
    liste = ",\n".join(m_metni(t) for t in metinler())
    Path(cikti).write_text(
        "let\n    AyarIngilizce = false,\n" + islevler + "    Liste = {" + liste + "}\nin\n"
        '    #table({"Tutar", "Amount", "Tire"}, List.Transform(Liste, each {MetinSayiTr(_), MetinSayiIng(_), TekTire(_)}))',
        encoding="utf-8")


def karsilastir(cikti):
    from karsilastir import bul
    ham = json.loads(Path(cikti).read_text(encoding="utf-8-sig"))
    metin = bul(ham, '[["Tutar"')
    if metin is None:
        print(json.dumps(ham, ensure_ascii=False, indent=1)[:4000])
        raise SystemExit("Sorgu sonucu bulunamadı (hata yukarıda)")
    pq, liste = json.loads(metin)[1:], metinler()
    if len(pq) != len(liste):
        raise SystemExit(f"Satır sayısı farklı: {len(pq)} / {len(liste)}")
    farkli = []
    for t, satir in zip(liste, pq):
        for ad, m, p in (("TR", satir[0], butce.text_number(t)), ("EN", satir[1], butce.text_number(t, True))):
            if (m is None) != (p is None) or (m is not None and abs(m - float(p)) > 1e-6 * max(1.0, abs(m))):
                farkli.append((ad, t, m, str(p)))
        if satir[2] != butce.lone_dash(t):
            farkli.append(("tire", t, satir[2], butce.lone_dash(t)))
    okunan = sum(s[0] is not None for s in pq)
    print(f"{len(liste)} metin (Türkçe yazımla {okunan} tutar), Power Query ile Python farkı: {len(farkli)}")
    for x in farkli[:20]:
        print("  ", x)
    raise SystemExit(1 if farkli or len(liste) < 4134 or okunan < 500 else 0)


if __name__ == "__main__":
    {"uret": uret, "karsilastir": karsilastir}[sys.argv[1]](sys.argv[2])
