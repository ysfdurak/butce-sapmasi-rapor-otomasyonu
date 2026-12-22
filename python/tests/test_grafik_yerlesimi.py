"""Grafik başlığı ve göstergesi çizimin üstüne binmesin (22 Aralık 2026, gerçek Excel denemesi)."""

import re
import sys
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "python"))

from butce import grafik_yerlesimi  # noqa: E402
from openpyxl.chart import BarChart, LineChart  # noqa: E402


class GrafikYerlesimiTests(unittest.TestCase):
    def test_overlay_kapali_yazilir(self):
        for sinif in (BarChart, LineChart):
            chart = sinif()
            chart.title = "Başlık"
            grafik_yerlesimi(chart)
            self.assertIs(chart.title.overlay, False)
            self.assertIs(chart.legend.overlay, False)

    def test_basliksiz_ve_gostergesiz_grafik(self):
        chart = BarChart()
        chart.legend = None
        self.assertIs(grafik_yerlesimi(chart), chart)

    def test_her_grafik_yardimcidan_gecer(self):
        for yol in ("python/analiz.py", "python/surum.py", "tools/pq_sablon.py"):
            metin = (ROOT / yol).read_text(encoding="utf-8")
            self.assertEqual(re.findall(r"\.add_chart\((?!grafik_yerlesimi\()", metin), [], yol)

    def test_hazir_sablonda_kapali(self):
        with zipfile.ZipFile(ROOT / "powerquery" / "Butce_Rapor_Sablonu.xlsx") as z:
            for ad in z.namelist():
                if ad.startswith("xl/charts/chart"):
                    xml = z.read(ad).decode("utf-8")
                    self.assertIn('<overlay val="0"', xml.split("</title>")[0], ad)


if __name__ == "__main__":
    unittest.main()
