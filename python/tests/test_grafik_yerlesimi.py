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
            self.assertEqual(re.findall(r"\.add_chart\((?!grafik_yerlesimi\(|(?:ozet_gorunum\.)?labelled\()", metin), [], yol)

    def test_hazir_sablonda_kapali(self):
        with zipfile.ZipFile(ROOT / "powerquery" / "Butce_Rapor_Sablonu.xlsx") as z:
            for ad in z.namelist():
                if ad.startswith("xl/charts/chart"):
                    xml = z.read(ad).decode("utf-8")
                    self.assertIn('<overlay val="0"', xml.split("</title>")[0], ad)

    def test_eksen_yazilari_gorunur(self):
        """"delete" yazılmayan eksen gerçek Excel'de gizli kalır (23 Aralık 2026 Windows denemesi)."""
        chart = BarChart()
        chart += LineChart()
        grafik_yerlesimi(chart)
        for parca in chart._charts:
            self.assertIs(parca.x_axis.delete, False)
            self.assertIs(parca.y_axis.delete, False)
        for sablon in ("Butce_Rapor_Sablonu.xlsx", "Butce_Rapor_Sablonu_EN.xlsx"):
            with zipfile.ZipFile(ROOT / "powerquery" / sablon) as z:
                for ad in z.namelist():
                    if ad.startswith("xl/charts/chart"):
                        xml = z.read(ad).decode("utf-8")
                        for eksen in re.findall(r"<(?:c:)?(?:catAx|valAx|dateAx)>.*?</(?:c:)?(?:catAx|valAx|dateAx)>", xml, re.S):
                            if "valAx" in eksen and 'showVal val="1"' in xml:
                                continue  # tutar etikette yazıyor; değer ekseni bilerek kapalı
                            self.assertRegex(eksen, r'<(?:c:)?delete val="0"', f"{sablon} {ad}")

    def test_esik_metni_kesilmez(self):
        """Yanındaki hücre formüllüyse (boş görünse de) Excel taşan metni keser (24 Aralık 2026 Windows denemesi)."""
        from openpyxl import load_workbook

        for sablon, metin in (("Butce_Rapor_Sablonu.xlsx", "Önemlilik eşiğini aşan kalem yok"),
                              ("Butce_Rapor_Sablonu_EN.xlsx", "No line is above the materiality threshold")):
            ws = load_workbook(ROOT / "powerquery" / sablon).worksheets[1]
            yerler = [c for row in ws.iter_rows(max_col=8) for c in row if metin in str(c.value)]
            self.assertEqual(len(yerler), 1, sablon)
            c = yerler[0]
            self.assertIsNone(ws.cell(c.row, c.column + 1).value, f"{sablon} {c.coordinate}: sağındaki hücre dolu")

    def test_ingilizce_sablonda_turkce_kalmadi(self):
        """Sorgunun adıyla okuduğu yerler dışında (docs/POWER_QUERY.md) İngilizce şablonda Türkçe harfli metin kalmaz."""
        from openpyxl import load_workbook

        bilerek = ("Tümü", "Açıklamalar", "Açıklama Onayı")
        kalan = []
        for ws in load_workbook(ROOT / "powerquery" / "Butce_Rapor_Sablonu_EN.xlsx").worksheets:
            if ws.title.startswith("_") or ws.title in ("Veri", "Açıklamalar", "Açıklama Onayı"):
                continue
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and not c.value.startswith("="):
                        metin = c.value
                        for ad in bilerek:
                            metin = metin.replace(ad, "")
                        if re.search("[çğışöüÇĞİŞÖÜ]", metin):
                            kalan.append((ws.title, c.coordinate, c.value))
        self.assertEqual(kalan, [])


if __name__ == "__main__":
    unittest.main()
