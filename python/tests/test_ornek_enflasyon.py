"""Örnek veri gerçek hayata uyar: gider, ciro ve endeks TÜFE ile birlikte artar (22 Aralık 2026).

Önceki örnekte 2020-2026 arası fiyat artışı yılda %9,5'ti; Türkiye'de aynı ayların TÜFE artışı %15-85 arasındaydı.
"""
import sys
import unittest
from decimal import Decimal as D
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "tools"))
import beklenen_uret  # noqa: E402
from ornek_enflasyon import TUFE  # noqa: E402

from model import Dataset  # noqa: E402

AYLAR = range(1, 11)


class OrnekVeriTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.data = Dataset(ROOT / "python" / "ornek" / "Ayarlar.xlsx", (2026, 10))

    def test_yearly_cost_growth_follows_consumer_prices(self):
        d = self.data
        for yil in range(2021, 2027):
            fiyat = sum(TUFE[yil, m] / TUFE[yil - 1, m] for m in AYLAR) / 10
            gider = d.aggregate(d.departments, [yil], AYLAR) / d.aggregate(d.departments, [yil - 1], AYLAR)
            ciro = sum(d.revenue[yil, m] for m in AYLAR) / sum(d.revenue[yil - 1, m] for m in AYLAR)
            for ad, oran in (("gider", gider), ("ciro", ciro)):
                self.assertTrue(D("0.97") < oran / fiyat < D("1.15"), f"{yil} {ad}: {oran:.3f}, fiyat {fiyat:.3f}")

    def test_index_table_is_the_consumer_price_index(self):
        for (alias, ay), deger in self.data.indices.items():
            if ay[0] < 2026 or ay[1] > 10:
                continue
            onceki = self.data.indices[alias, (ay[0] - 1, ay[1])]
            self.assertAlmostEqual(D(str(deger)) / D(str(onceki)), TUFE[ay] / TUFE[ay[0] - 1, ay[1]], places=5)

    def test_expected_result_files_match_the_sample(self):
        self.assertEqual(beklenen_uret.farklar(self.data)[0], [])

    def test_python_and_macro_samples_are_the_same_files(self):
        for yol in (ROOT / "makro" / "ornek").rglob("*.xlsx"):
            es = ROOT / "python" / "ornek" / yol.relative_to(ROOT / "makro" / "ornek")
            self.assertTrue(es.is_file(), yol.name)
        import openpyxl

        for ad in ("Endeks_2026_10.xlsx", "Kontrol.xlsx", "maliyet/Ekim 2026 - Dosya 1.xlsx"):
            iki = [[[c.value for c in r] for s in openpyxl.load_workbook(ROOT / k / "ornek" / ad) for r in s] for k in ("makro", "python")]
            self.assertEqual(*iki)


if __name__ == "__main__":
    unittest.main()
