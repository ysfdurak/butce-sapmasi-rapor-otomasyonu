"""Veri modelini tek tanımdan (tools/model_tanim.py) üretir.

Üretilenler (elle düzenlemeyin; bu betiği çalıştırın):
  powerpivot/model.json                       Excel Power Pivot kurulum betiğinin (Model_Kur.ps1) okuduğu tanım
  powerbi/Butce_Sapma.SemanticModel/          Power BI anlamsal modeli (TMDL)
  powerbi/Butce_Sapma.Report/                 Power BI raporu (PBIR): iki sayfa
  docs/OLCULER.md                             Ölçü kataloğu (DAX metinleriyle)

Kullanım:  python tools/model_uret.py          (dosyaları yazar)
CI:        python tools/model_uret.py && git diff --exit-code   (üretilenler güncel mi)
"""

import hashlib
import json
import re
import shutil
import sys
import uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools"))

import model_tanim as T  # noqa: E402

PQ = ROOT / "powerquery"
PBI = ROOT / "powerbi"
MODEL_AD = "Butce_Sapma"
SEMANTIK = PBI / f"{MODEL_AD}.SemanticModel"
RAPOR = PBI / f"{MODEL_AD}.Report"
TEMA = ROOT / "tools" / "pbi" / "CY24SU10.json"

BICIM_TMDL = {
    "tutar": "#,0",
    "birim": "#,0.00",
    "adet": "#,0",
    "yuzde": "0.0%",
    "sayi": "0",
    "metin": None,
}
TUR_TMDL = {"metin": "string", "tamsayi": "int64", "ondalik": "double", "tarih": "dateTime"}

# Power BI parametreleri: Butce_Veri sorgusunun düzenlenen satırları parametreye bağlanır.
PARAMETRELER = [
    ("AyarYolu", "AyarDosyasi", "C:\\Butce\\ornek\\Ayarlar.xlsx",
     "Ayarlar.xlsx dosyasının tam yolu (Dönüştür › Parametreleri düzenle)."),
    ("KapanisParametresi", "KapanisDonemi", "",
     "Boş = klasördeki en son kapanış; belirli bir ay için 2026-09 biçiminde yazın."),
]


def kimlik(*parcalar):
    """Her üretimde aynı kalan kısa kimlik (rapor görsel ve sayfa adları için)."""
    return hashlib.sha1("|".join(parcalar).encode("utf-8")).hexdigest()[:20]


def guid(*parcalar):
    return str(uuid.uuid5(uuid.NAMESPACE_URL, "butce-sapma/" + "/".join(parcalar)))


def tmdl_ad(ad):
    """TMDL nesne adı: harf/rakam/alt çizgi dışı karakter varsa tek tırnak."""
    if re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", ad):
        return ad
    return "'" + ad.replace("'", "''") + "'"


def ascii_ad(ad):
    """Dosya adı için Türkçe harfsiz karşılık (Bölüm → Bolum)."""
    return ad.translate(str.maketrans("çğıöşüÇĞİÖŞÜ", "cgiosuCGIOSU")).replace(" ", "_")


def yaz(yol, metin):
    yol.parent.mkdir(parents=True, exist_ok=True)
    if not metin.endswith("\n"):
        metin += "\n"
    yol.write_text(metin, encoding="utf-8", newline="\n")


def yaz_json(yol, veri):
    yaz(yol, json.dumps(veri, ensure_ascii=False, indent=2))


def m_metni(dosya):
    return (PQ / "model" / dosya).read_text(encoding="utf-8").replace("\r\n", "\n").rstrip("\n")


def butce_veri_pbi():
    """Butce_Veri.pq: Excel'de düzenlenen iki satır Power BI parametresine bağlanır."""
    m = (PQ / "Butce_Veri.pq").read_text(encoding="utf-8").replace("\r\n", "\n").rstrip("\n")
    for parametre, satir, _, _ in PARAMETRELER:
        m, n = re.subn(r'(?m)^(\s*)' + satir + r' = "[^"]*",', r"\g<1>" + satir + " = " + parametre + ",", m, count=1)
        if n != 1:
            raise SystemExit(f"Butce_Veri.pq içinde '{satir} = \"…\",' satırı bulunamadı")
    return m


def girintili(metin, sekme):
    on = "\t" * sekme
    return "\n".join((on + s) if s.strip() else "" for s in metin.split("\n"))


# ---------------------------------------------------------------------------------------------- Excel
M_TUR = {"metin": "text", "tamsayi": "Int64.Type", "ondalik": "number", "tarih": "date"}


def excel_tanimi():
    return {
        "aciklama": "tools/model_uret.py ile üretildi; elle düzenlemeyin. Kaynak: tools/model_tanim.py",
        "tablolar": [
            {"ad": ad, "sorgu": f"powerquery/model/{t['dosya']}", "aciklama": t["aciklama"],
             # Kurulumda ağır tablolar boş ama doğru türde gelir (powerpivot/Model_Sorgu.ps1); M türü buradan.
             "sutunlar": [{"ad": s[0], "tur": M_TUR[s[1]]} for s in t["sutunlar"]]}
            for ad, t in T.TABLOLAR.items()
        ],
        "iliskiler": [
            {"cok": {"tablo": a[0], "sutun": a[1]}, "tek": {"tablo": b[0], "sutun": b[1]}} for a, b in T.ILISKILER
        ],
        "olculer": [
            {"ad": ad, "tablo": tablo, "bicim": bicim, "aciklama": aciklama, "dax": dax}
            for ad, tablo, _, bicim, aciklama, dax in T.OLCULER
        ],
    }


# ---------------------------------------------------------------------------------------------- TMDL
def tmdl_tablo(ad, t):
    satirlar = []
    satirlar.append(f"/// {t['aciklama']}")
    satirlar.append(f"table {tmdl_ad(ad)}")
    if t.get("gizli"):
        satirlar.append("\tisHidden")
    satirlar.append("")
    for o_ad, o_tablo, klasor, bicim, aciklama, dax in T.OLCULER:
        if o_tablo != ad:
            continue
        satirlar.append(f"\t/// {aciklama}")
        if "\n" in dax:
            satirlar.append(f"\tmeasure {tmdl_ad(o_ad)} =")
            satirlar.append(girintili(dax, 3))
        else:
            satirlar.append(f"\tmeasure {tmdl_ad(o_ad)} = {dax}")
        if BICIM_TMDL[bicim]:
            satirlar.append(f"\t\tformatString: {BICIM_TMDL[bicim]}")
        satirlar.append(f"\t\tdisplayFolder: {klasor}")
        satirlar.append("")
    for s_ad, tur, ayar in t["sutunlar"]:
        satirlar.append(f"\tcolumn {tmdl_ad(s_ad)}")
        satirlar.append(f"\t\tdataType: {TUR_TMDL[tur]}")
        if ayar.get("gizli"):
            satirlar.append("\t\tisHidden")
        if tur == "tarih":
            satirlar.append("\t\tformatString: dd.MM.yyyy")
        elif tur == "ondalik":
            satirlar.append("\t\tformatString: #,0.00")
        elif tur == "tamsayi":
            satirlar.append("\t\tformatString: 0")
        ozet = "none" if (tur in ("metin", "tarih") or ayar.get("ozetleme_yok") or ayar.get("anahtar")
                          or s_ad in ("AyNo", "Kod", "Kapandı", "Kaynak Var", "Kapanış Ayı")
                          or s_ad.endswith("Sırası")) else "sum"
        satirlar.append(f"\t\tsummarizeBy: {ozet}")
        satirlar.append(f"\t\tsourceColumn: {s_ad}")
        if ayar.get("sirala"):
            satirlar.append(f"\t\tsortByColumn: {tmdl_ad(ayar['sirala'])}")
        satirlar.append("")
    satirlar.append(f"\tpartition {tmdl_ad(ad)} = m")
    satirlar.append("\t\tmode: import")
    satirlar.append("\t\tsource = ```")
    satirlar.append(girintili(m_metni(t["dosya"]), 4))
    satirlar.append("\t\t\t```")
    return "\n".join(satirlar)


def tmdl_uret():
    tanim = SEMANTIK / "definition"
    if tanim.exists():
        shutil.rmtree(tanim)
    yaz_json(SEMANTIK / "definition.pbism", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/semanticModel/definitionProperties/1.0.0/schema.json",
        "version": "4.2",
        "settings": {},
    })
    yaz(tanim / "database.tmdl", "database\n\tcompatibilityLevel: 1601")
    model = [
        "model Model",
        "\tculture: tr-TR",
        "\tdefaultPowerBIDataSourceVersion: powerBI_V3",
        "\tdiscourageImplicitMeasures",
        "\tsourceQueryCulture: tr-TR",
        "\tdataAccessOptions",
        "\t\tlegacyRedirects",
        "\t\treturnErrorValuesAsNull",
        "",
        "annotation __PBI_TimeIntelligenceEnabled = 0",
        "",
        "annotation PBI_ProTooling = [\"TMDL\"]",
        "",
    ] + [f"ref table {tmdl_ad(ad)}" for ad in T.TABLOLAR]
    yaz(tanim / "model.tmdl", "\n".join(model))

    ifadeler = []
    for parametre, _, deger, aciklama in PARAMETRELER:
        zorunlu = "true" if deger else "false"
        ifadeler.append(f"/// {aciklama}")
        ifadeler.append(
            f'expression {parametre} = "{deger}" meta [IsParameterQuery=true, Type="Text", '
            f"IsParameterQueryRequired={zorunlu}]")
        ifadeler.append("")
        ifadeler.append("\tannotation PBI_ResultType = Text")
        ifadeler.append("")
    ifadeler.append("/// Tek kaynak sorgu (powerquery/Butce_Veri.pq). Model tabloları bu sorgudan beslenir; kendisi yüklenmez.")
    ifadeler.append("expression Butce_Veri = ```")
    ifadeler.append(girintili(butce_veri_pbi(), 2))
    ifadeler.append("\t```")
    ifadeler.append("")
    ifadeler.append("\tannotation PBI_ResultType = Table")
    yaz(tanim / "expressions.tmdl", "\n".join(ifadeler))

    iliski = []
    for (ct, cs), (tt, ts) in T.ILISKILER:
        iliski.append(f"relationship {guid('iliski', ct, cs, tt, ts)}")
        iliski.append(f"\tfromColumn: {tmdl_ad(ct)}.{tmdl_ad(cs)}")
        iliski.append(f"\ttoColumn: {tmdl_ad(tt)}.{tmdl_ad(ts)}")
        iliski.append("")
    yaz(tanim / "relationships.tmdl", "\n".join(iliski))

    for ad, t in T.TABLOLAR.items():
        yaz(tanim / "tables" / f"{ascii_ad(ad)}.tmdl", tmdl_tablo(ad, t))


# ---------------------------------------------------------------------------------------------- PBIR
SEMA = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition"


def alan(tablo, ad):
    """Sütun mu ölçü mü, tanımdan anlaşılır."""
    if ad in T.olcu_adlari():
        return {"Measure": {"Expression": {"SourceRef": {"Entity": tablo}}, "Property": ad}}
    return {"Column": {"Expression": {"SourceRef": {"Entity": tablo}}, "Property": ad}}


def olcu_tablosu(ad):
    return next(o[1] for o in T.OLCULER if o[0] == ad)


def projeksiyon(tablo, ad, aktif=None):
    p = {"field": alan(tablo, ad), "queryRef": f"{tablo}.{ad}"}
    if aktif is not None:
        p["active"] = aktif
    return p


def lit(deger):
    return {"expr": {"Literal": {"Value": deger}}}


def gorsel(sayfa, ad, tur, x, y, g, y_, sorgu, nesneler=None, baslik=None, z=0):
    v = {"visualType": tur, "query": {"queryState": sorgu}, "drillFilterOtherVisuals": True}
    if nesneler:
        v["objects"] = nesneler
    if baslik:
        v["visualContainerObjects"] = {
            "title": [{"properties": {"show": lit("true"), "text": lit("'" + baslik.replace("'", "''") + "'")}}]
        }
    return {
        "$schema": f"{SEMA}/visualContainer/2.0.0/schema.json",
        "name": kimlik(sayfa, ad),
        "position": {"x": x, "y": y, "z": z, "height": y_, "width": g, "tabOrder": z},
        "visual": v,
    }


def kart(sayfa, olcu, x, y, g=200, y_=96, z=0):
    return gorsel(sayfa, "kart " + olcu, "card", x, y, g, y_,
                  {"Values": {"projections": [projeksiyon(olcu_tablosu(olcu), olcu)]}}, z=z)


def dilimleyici(sayfa, tablo, sutun, x, y, g=300, y_=60, z=0):
    return gorsel(sayfa, "dilim " + sutun, "slicer", x, y, g, y_,
                  {"Values": {"projections": [projeksiyon(tablo, sutun, True)]}},
                  nesneler={"data": [{"properties": {"mode": lit("'Dropdown'")}}]}, z=z)


def pivot(sayfa, ad, satirlar, olculer, x, y, g, y_, baslik, z=0):
    return gorsel(
        sayfa, ad, "pivotTable", x, y, g, y_,
        {"Rows": {"projections": [projeksiyon(t, s, True) for t, s in satirlar]},
         "Values": {"projections": [projeksiyon(olcu_tablosu(o), o) for o in olculer]}},
        baslik=baslik, z=z)


def kategorik_filtre(ad, tablo, sutun, deger):
    return {
        "name": kimlik("filtre", ad),
        "field": {"Column": {"Expression": {"SourceRef": {"Entity": tablo}}, "Property": sutun}},
        "type": "Categorical",
        "filter": {
            "Version": 2,
            "From": [{"Name": "t", "Entity": tablo, "Type": 0}],
            "Where": [{"Condition": {"In": {
                "Expressions": [{"Column": {"Expression": {"SourceRef": {"Source": "t"}}, "Property": sutun}}],
                "Values": [[{"Literal": {"Value": "'" + deger + "'"}}]],
            }}}],
        },
        "howCreated": "User",
    }


def sayfalar():
    s1, s2 = "Sapma", "Yıl sonu"
    ust = [
        dilimleyici(s1, "Takvim", "Ay Adı", 16, 12, z=1000),
        dilimleyici(s1, "Bölüm", "Müdürlük", 332, 12, z=1001),
        dilimleyici(s1, "Bölüm", "Bölüm", 648, 12, z=1002),
        dilimleyici(s1, "Kalem", "Gider Grubu", 964, 12, z=1003),
    ]
    kartlar = [kart(s1, o, 16 + i * 210, 84, z=2000 + i) for i, o in enumerate(
        ["Gerçekleşen", "Bütçe", "Sapma", "Sapma %", "Yıl Sonu Tahmini", "Önemli Sapma Sayısı"])]
    grafik = [
        gorsel(s1, "aylik", "clusteredColumnChart", 16, 192, 760, 250,
               {"Category": {"projections": [projeksiyon("Takvim", "Ay Kısa", True)]},
                "Y": {"projections": [projeksiyon("Gider", "Gerçekleşen"), projeksiyon("Gider", "Bütçe")]}},
               baslik="Aylık gerçekleşen ve bütçe", z=3000),
        gorsel(s1, "grup", "clusteredBarChart", 792, 192, 472, 250,
               {"Category": {"projections": [projeksiyon("Kalem", "Gider Grubu", True)]},
                "Y": {"projections": [projeksiyon("Gider", "Sapma")]}},
               baslik="Gider grubuna göre sapma (+ aleyhte)", z=3001),
        pivot(s1, "tablo", [("Bölüm", "Müdürlük"), ("Bölüm", "Bölüm")],
              ["Gerçekleşen", "Bütçe", "Sapma", "Sapma %", "Yön", "Önemli Sapma Sayısı", "Önceki Yıl Gerçekleşen",
               "Yıllık Değişim %"], 16, 456, 1248, 252, "Müdürlük ve bölüm", z=4000),
    ]
    sayfa2 = [
        dilimleyici(s2, "Bölüm", "Müdürlük", 16, 12, z=1000),
        dilimleyici(s2, "Kalem", "Gider Grubu", 332, 12, z=1001),
    ] + [kart(s2, o, 16 + i * 210, 84, z=2000 + i) for i, o in enumerate(
        ["Yıl Başından Gerçekleşen", "Yıllık Bütçe", "Yıl Sonu Tahmini", "Yıl Sonu Farkı", "Gidişe Göre Yıl Sonu",
         "Gider / Ciro"])] + [
        pivot(s2, "yil sonu", [("Bölüm", "Müdürlük"), ("Bölüm", "Bölüm")],
              ["Yıl Başından Gerçekleşen", "Yıllık Bütçe", "Yıl Sonu Tahmini", "Yıl Sonu Farkı",
               "Gidişe Göre Yıl Sonu", "Bütçe Değişimi"], 16, 192, 1248, 250, "Yıl sonu tahmini ve bütçe değişimi",
              z=3000),
        pivot(s2, "birim", [("Bölüm", "Müdürlük"), ("Bölüm", "Bölüm")],
              ["Gerçekleşen", "Gerçekleşen Adet", "Birim Maliyet", "Bütçe Adet", "Bütçe Birim Maliyet"],
              16, 456, 1248, 252, "Birim maliyet (seçili aylar: bu yıl, kapanmış aylar)", z=3001),
    ]
    filtreler = [kategorik_filtre("donem", "Takvim", "Dönem", "Bu yıl"),
                 kategorik_filtre("durum", "Takvim", "Ay Durumu", "Kapandı")]
    return [(s1, "Bütçe sapması", ust + kartlar + grafik, filtreler),
            (s2, "Yıl sonu ve birim maliyet", sayfa2, filtreler)]


def rapor_uret():
    tanim = RAPOR / "definition"
    if tanim.exists():
        shutil.rmtree(tanim)
    yaz_json(RAPOR / "definition.pbir", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/1.0.0/schema.json",
        "version": "4.0",
        "datasetReference": {"byPath": {"path": f"../{MODEL_AD}.SemanticModel"}},
    })
    yaz_json(tanim / "version.json", {"$schema": f"{SEMA}/versionMetadata/1.0.0/schema.json", "version": "2.0.0"})
    yaz_json(tanim / "report.json", {
        "$schema": f"{SEMA}/report/1.3.0/schema.json",
        "themeCollection": {"baseTheme": {"name": "CY24SU10", "reportVersionAtImport": "5.61", "type": "SharedResources"}},
        "layoutOptimization": "None",
        "resourcePackages": [{"name": "SharedResources", "type": "SharedResources", "items": [
            {"name": "CY24SU10", "path": "BaseThemes/CY24SU10.json", "type": "BaseTheme"}]}],
        "settings": {
            "useStylableVisualContainerHeader": True,
            "defaultFilterActionIsDataFilter": True,
            "defaultDrillFilterOtherVisuals": True,
            "allowChangeFilterTypes": True,
            "useEnhancedTooltips": True,
        },
    })
    tema = RAPOR / "StaticResources" / "SharedResources" / "BaseThemes" / "CY24SU10.json"
    tema.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(TEMA, tema)
    adlar = []
    for kod, baslik, gorseller, filtreler in sayfalar():
        ad = kimlik("sayfa", kod)
        adlar.append(ad)
        yaz_json(tanim / "pages" / ad / "page.json", {
            "$schema": f"{SEMA}/page/1.4.0/schema.json",
            "name": ad,
            "displayName": baslik,
            "displayOption": "FitToPage",
            "height": 720,
            "width": 1280,
            "filterConfig": {"filters": filtreler},
        })
        for g in gorseller:
            yaz_json(tanim / "pages" / ad / "visuals" / g["name"] / "visual.json", g)
    yaz_json(tanim / "pages" / "pages.json", {
        "$schema": f"{SEMA}/pagesMetadata/1.0.0/schema.json", "pageOrder": adlar, "activePageName": adlar[0]})


def pbip_uret():
    yaz_json(PBI / f"{MODEL_AD}.pbip", {
        "$schema": "https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json",
        "version": "1.0",
        "artifacts": [{"report": {"path": f"{MODEL_AD}.Report"}}],
        "settings": {"enableAutoRecovery": True},
    })
    yaz(PBI / ".gitignore", "**/.pbi/localSettings.json\n**/.pbi/cache.abf\n**/.pbi/unappliedChanges.json")


# ---------------------------------------------------------------------------------------------- Katalog
BICIM_ADI = {"tutar": "TL, ondalıksız", "birim": "TL, 2 ondalık", "adet": "adet", "yuzde": "yüzde",
             "sayi": "sayı", "metin": "metin"}


def katalog_uret():
    s = [
        "# Ölçü kataloğu (Power Pivot ve Power BI)",
        "",
        "Bu sayfa `tools/model_uret.py` ile `tools/model_tanim.py`'den üretilir; elle düzenlemeyin.",
        "Excel'deki Power Pivot modeli ve Power BI projesi **aynı** tabloları, ilişkileri ve DAX ölçülerini kullanır.",
        "Kurulum ve kullanım: [POWER_PIVOT.md](POWER_PIVOT.md).",
        "",
        "## Tablolar",
        "",
        "| Tablo | Power Query | Ne tutar |",
        "| --- | --- | --- |",
    ]
    for ad, t in T.TABLOLAR.items():
        s.append(f"| {ad} | [`{t['dosya']}`](../powerquery/model/{t['dosya']}) | {t['aciklama']} |")
    s += ["", "## İlişkiler (hepsi çoktan bire, tek yönlü filtre)", "", "| Çok taraf | Tek taraf |", "| --- | --- |"]
    for (ct, cs), (tt, ts) in T.ILISKILER:
        s.append(f"| {ct}[{cs}] | {tt}[{ts}] |")
    s += ["", "## Ölçüler", ""]
    klasor = None
    for ad, tablo, kl, bicim, aciklama, dax in sorted(T.OLCULER, key=lambda o: (o[2], T.olcu_adlari().index(o[0]))):
        if kl != klasor:
            klasor = kl
            s += [f"### {kl[2:]}", ""]
        s += [f"**{ad}** · {BICIM_ADI[bicim]} · tablo: {tablo}", "", aciklama, "", "```dax", f"{ad} :=", dax, "```", ""]
    yaz(ROOT / "docs" / "OLCULER.md", "\n".join(s))


def main():
    yaz_json(ROOT / "powerpivot" / "model.json", excel_tanimi())
    tmdl_uret()
    rapor_uret()
    pbip_uret()
    katalog_uret()
    print("Model dosyaları üretildi: powerpivot/model.json, powerbi/, docs/OLCULER.md")


if __name__ == "__main__":
    main()
