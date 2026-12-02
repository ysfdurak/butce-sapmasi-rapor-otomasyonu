"""Power Pivot / Power BI veri modeli: tanım tutarlılığı ve ölçülerin Python motoruyla eşitliği.

- Ölçülerin DAX metinleri yalnız modelde var olan tablo, sütun ve kendinden önce tanımlı ölçülere başvurur.
- Model tablolarının Python benzetimi (tools/model_beklenen.py) Python motorunun sonuçlarını verir:
  Ocak–Ekim toplamları, yıllık bütçe, yıl sonu tahmini, önemli sapma sayısı ve sırası.
Gerçek M motoru karşılaştırması CI'daki PQTest işindedir (tools/pqtest/model_karsilastir.py).
"""

import re
import sys
import unittest
from decimal import Decimal as D
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "tools"))

import model_beklenen  # noqa: E402
import model_tanim as T  # noqa: E402

import analiz  # noqa: E402
import butce  # noqa: E402

SETTINGS = ROOT / "python/ornek/Ayarlar.xlsx"


class ModelDefinitionTests(unittest.TestCase):
    def test_measures_reference_existing_objects_in_order(self):
        sutunlar = {(t, c) for t, d in T.TABLOLAR.items() for c, _, _ in d["sutunlar"]}
        tanimli = set()
        for ad, tablo, _, _, _, dax in T.OLCULER:
            self.assertIn(tablo, T.TABLOLAR, ad)
            govde = re.sub(r'"[^"]*"', '""', dax)
            atif = re.findall(r"(?:'([^']+)'|\b([A-Za-zÇĞİÖŞÜçğıöşü]+))\[([^\]]+)\]", govde)
            for t, c in [(a or b, c) for a, b, c in atif]:
                self.assertIn((t, c), sutunlar, f"{ad}: {t}[{c}] modelde yok")
            ciplak = re.sub(r"(?:'[^']+'|\b[A-Za-zÇĞİÖŞÜçğıöşü]+)\[[^\]]+\]", "", govde)
            for olcu in re.findall(r"\[([^\]]+)\]", ciplak):
                self.assertIn(olcu, tanimli, f"{ad}: [{olcu}] önce tanımlanmalı")
            tanimli.add(ad)

    def test_no_measure_shares_a_column_name(self):
        sutun_adlari = {c for d in T.TABLOLAR.values() for c, _, _ in d["sutunlar"]}
        self.assertEqual([o for o in T.olcu_adlari() if o in sutun_adlari], [])
        self.assertEqual(len(T.olcu_adlari()), len(set(T.olcu_adlari())))

    def test_relationships_point_to_unique_keys(self):
        tablolar = model_beklenen.uzun_tablolar(__import__("pq_veri").build(SETTINGS))
        for (ct, cs), (tt, ts) in T.ILISKILER:
            anahtarlar = [r[ts] for r in tablolar[tt]]
            self.assertEqual(len(anahtarlar), len(set(anahtarlar)), f"{tt}[{ts}] tekil değil")
            eksik = {r[cs] for r in tablolar[ct]} - set(anahtarlar)
            self.assertEqual(eksik, set(), f"{ct}[{cs}] → {tt}[{ts}] eşleşmeyen değer")


class ModelMeasureTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.model = model_beklenen.model_olustur(SETTINGS)
        cls.ytd = cls.model.aylar(2026, range(1, 11))
        cls.olcu = cls.model.olculer(cls.ytd)
        cls.config = butce.read_settings(SETTINGS)
        cls.snapshots = butce.read_snapshots(
            SETTINGS.parent / cls.config["maliyet_klasoru"], cls.config, (2026, 10), []
        )

    def test_totals_match_python_engine(self):
        layout = list(butce.hierarchy(self.config["bolumler"]))
        toplam = analiz.forecast_rows(self.config, self.snapshots, (2026, 10), layout)[-1]
        self.assertEqual(D(str(self.olcu["Gerçekleşen"])), toplam[2])
        self.assertEqual(D(str(self.olcu["Bütçe"])), toplam[3])
        self.assertEqual(D(str(self.olcu["Yıllık Bütçe"])), toplam[5])
        self.assertEqual(D(str(self.olcu["Yıl Sonu Tahmini"])), toplam[6])
        self.assertEqual(self.olcu["Yön"], "Aleyhte")

    def test_department_forecasts_match_python_engine(self):
        layout = list(butce.hierarchy(self.config["bolumler"]))
        for satir in analiz.forecast_rows(self.config, self.snapshots, (2026, 10), layout):
            if satir[1] != "Bölüm":
                continue
            olcu = self.model.olculer(self.ytd, {satir[0]})
            self.assertEqual(D(str(olcu["Yıl Sonu Tahmini"])), satir[6], satir[0])
            self.assertEqual(D(str(olcu["Yıllık Bütçe"])), satir[5], satir[0])

    def test_material_variances_match_python_engine(self):
        detail, _, _ = butce.make_report(
            self.config, (2026, 10), (2026, 10), list(range(1, 11)), self.snapshots, {}, {}, {}, []
        )
        motor = analiz.material_rows(detail, analiz.settings({}))
        model = self.model.onemli_sapmalar(self.ytd)
        self.assertEqual(self.olcu["Önemli Sapma Sayısı"], len(motor))
        self.assertEqual(sorted((b, k) for b, k, _ in model), sorted((r[1], r[2]) for r in motor))
        self.assertEqual(sum(s > 0 for _, _, s in model), sum(r[9] == "Aleyhte" for r in motor))

    def test_previous_year_uses_same_months(self):
        secim = self.model.aylar(2026, [1, 3, 5])
        olcu = self.model.olculer(secim)
        self.assertEqual(olcu["Önceki Yıl Gerçekleşen"], self.model.gerceklesen(self.model.aylar(2025, [1, 3, 5])))

    def test_missing_source_blanks_the_total(self):
        tablolar = model_beklenen.uzun_tablolar(__import__("pq_veri").build(SETTINGS))
        tablolar["Bölüm"][0]["Kaynak Var"] = 0
        model = model_beklenen.Model(tablolar)
        self.assertIsNone(model.gerceklesen(self.ytd))
        diger = {b["Bölüm"] for b in tablolar["Bölüm"][1:]}
        self.assertIsNotNone(model.gerceklesen(self.ytd, diger))


if __name__ == "__main__":
    unittest.main()
