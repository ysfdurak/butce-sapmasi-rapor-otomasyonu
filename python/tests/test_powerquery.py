"""Power Query yolu: veri sözleşmesi (tools/pq_veri.py) ve formül şablonu (tools/pq_sablon.py).

Gerçek M motoruyla karşılaştırma ve LibreOffice ile formül hesabı ayrı CI işlerindedir (tools/pqtest).
"""

import sys
import unittest
import zipfile
from collections import Counter
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "tools"))

import pq_sablon  # noqa: E402
import pq_veri  # noqa: E402

SETTINGS = ROOT / "python/ornek/Ayarlar.xlsx"


class PowerQueryDataTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.rows = pq_veri.build(SETTINGS)

    def test_blocks_and_unique_keys(self):
        counts = Counter(r[1] for r in self.rows)
        self.assertEqual(counts["Bolum"], 12)
        self.assertEqual(counts["Girdi"], 13)
        self.assertEqual(counts["OncekiToplam"], 12)
        self.assertEqual(counts["Revizyon"], 26)
        self.assertEqual(counts["Uyari"], 96)  # ardışık dosya eksik: Ocak–Ağustos × 12 bölüm
        self.assertEqual(len({r[0] for r in self.rows}), len(self.rows))
        self.assertTrue(all(len(r) == len(pq_veri.COLUMNS) for r in self.rows))

    def test_strict_month_total(self):
        index = {r[0]: r for r in self.rows}
        g = pq_veri.COLUMNS.index("G1")
        items = [r for r in self.rows if r[1] == "Gider" and r[4] == "Giriş" and r[8] == 2026]
        total = index["Toplam|Giriş|2026"]
        self.assertAlmostEqual(total[g], sum(r[g] for r in items), places=2)
        self.assertIsNone(pq_veri.strict_sum([1, None]))  # bir kalem boşsa ay toplamı boş

    def test_identity_and_input_log(self):
        index = {r[0]: r for r in self.rows}
        self.assertEqual(index["Kimlik"][5], "Direktörlük")
        inputs = [r for r in self.rows if r[1] == "Girdi"]
        self.assertEqual([r[7] for r in inputs[:3]], ["Ayarlar", "Kontrol", "Endeks"])
        self.assertEqual({r[9] for r in inputs[3:]}, {"Okundu"})  # örnekte yalnız 2026 kapanışları
        self.assertTrue(all(r[6] > 0 for r in inputs))  # boyut

    def test_manager_file_contains_only_its_departments(self):
        rows = pq_veri.build(SETTINGS, mudurluk="Depolama")
        names = {"Yerleştirme", "Stok Yönetimi", "Sayım"}
        self.assertEqual({r[4] for r in rows if r[1] in ("Gider", "Toplam", "Adet", "Revizyon", "Kalem", "Bolum")}, names)
        self.assertEqual({r[0] for r in rows if r[0] == "Kimlik"}, {"Kimlik"})
        self.assertEqual([r[3] for r in rows if r[0] == "Kimlik"], ["Depolama"])
        self.assertEqual(sum(r[1] == "KGrup" for r in rows), 3)
        with self.assertRaises(ValueError):
            pq_veri.build(SETTINGS, mudurluk="Yok Böyle")

    def test_array_results_are_written_as_array_formulas(self):
        """SUMPRODUCT(MAX(dizi)) gerçek Excel'de dizi hesaplanmaz (üst üste aleyhte ay hep 0 çıkıyordu); LibreOffice hesaplar."""
        for name in ("Butce_Rapor_Sablonu.xlsx", "Butce_Rapor_Sablonu_EN.xlsx"):
            with zipfile.ZipFile(ROOT / "powerquery" / name) as z:
                xml = "".join(z.read(n).decode("utf-8") for n in z.namelist() if n.startswith("xl/worksheets/sheet"))
            self.assertNotRegex(xml, r"SUMPRODUCT\((?:MAX|MIN|IF)\(", name)
            self.assertEqual(xml.count('t="array"'), 2000, name)

    def test_template_builds_empty_and_filled(self):
        empty = pq_sablon.build()
        self.assertIsNone(empty["Veri"]["A1"].value)  # sorgu A1'e yüklenir
        # Veri sayfasında hiçbir hücre dolu olmamalı: sorgu tablosu (48 sütun) yüklenirken sağındaki bir değer
        # Excel'in sütun eklemesine ve şablondaki Veri!X:X başvurularının kaymasına yol açar (gerçek Excel'de görüldü,
        # 23 Kasım 2026: AL1'deki not yüzünden 11 sütun kaydı, rapor "Veri yok" dedi).
        dolu = [c.coordinate for row in empty["Veri"].iter_rows() for c in row if c.value is not None]
        self.assertEqual(dolu, [])
        self.assertGreaterEqual(len(pq_sablon.COLUMNS), 48)
        self.assertIn("Kontrol Paneli", empty.sheetnames)
        filled = pq_sablon.build(self.rows)
        self.assertEqual(filled["Veri"].max_row, len(self.rows) + 1)


if __name__ == "__main__":
    unittest.main()
