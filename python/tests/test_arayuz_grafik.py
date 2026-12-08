"""Genel durum çizgi grafiği dar ekranda sıkışmamalı, yatay kaymalı.

7 Aralık 2026 Windows canlı kontrolü: 640 px'lik SVG, .trend-panel .chart esnek
kutusunda 358 px'e büzülüyordu; kaydırma çubuğu çıkmıyor, yazılar küçülüyordu.
"""
import pathlib
import re
import unittest

CSS = pathlib.Path(__file__).resolve().parents[1] / "web" / "style.css"


class GrafikGenislikTest(unittest.TestCase):
    def test_trend_svg_esnek_kutuda_kuculmez(self):
        css = CSS.read_text(encoding="utf-8")
        self.assertRegex(css, re.compile(r"\.trend-panel \.chart svg\s*\{[^}]*flex:\s*none", re.S))


class SifirIsaretTest(unittest.TestCase):
    def test_fmt_eksi_sifir_yazmaz(self):
        # 2027 senaryosunda "Önceki yıla göre iyileşme -0,00%" yazıyordu.
        src = (pathlib.Path(__file__).resolve().parents[1] / "web" / "app.js").read_text(encoding="utf-8")
        self.assertIn("Number(Number(v).toFixed(d)) === 0 ? 0 : Number(v)", src)


if __name__ == "__main__":
    unittest.main()
