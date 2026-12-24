"""Genel durum çizgi grafiği dar ekranda sıkışmamalı, yatay kaymalı.

7 Aralık 2026 Windows canlı kontrolü: 640 px'lik SVG, .trend-panel .chart esnek
kutusunda 358 px'e büzülüyordu; kaydırma çubuğu çıkmıyor, yazılar küçülüyordu.
"""
import json
import pathlib
import re
import shutil
import subprocess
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


class YuzdeVeDugmeTest(unittest.TestCase):
    """BUT-05 (24 Aralık 2026): Genel durum'da "(%20,54)" ile "-0,25%" yan yana yazıyordu; 1280 pikselde "Rapor oluştur"
    düğmesi sayfa kenarını 29 piksel aşıyordu."""

    WEB = pathlib.Path(__file__).resolve().parents[1] / "web"

    def test_ekranda_yuzde_tek_yerden_yazilir(self):
        for ad in ("app.js", "tanimlar.js", "dosyalar.js"):
            # dile bakan satır (pct ve dosya önizlemesi) işareti kendisi koyar
            src = "\n".join(s for s in (self.WEB / ad).read_text(encoding="utf-8").splitlines() if "BUTCE_LANG" not in s)
            # sayının arkasına elle eklenen işaret: fmt(x) + "%" ya da ${fmt(x)}%
            bulunan = re.findall(r"[)\w]\s*\+\s*[\"'`]%|\}%", src)
            self.assertEqual(bulunan, [], f"{ad}: pct() kullanılmalı")

    @unittest.skipUnless(shutil.which("node"), "node yok")
    def test_pct_dile_gore(self):
        src = (self.WEB / "app.js").read_text(encoding="utf-8")
        kod = src[src.index("const fmt = "):src.index("const esc = ")]
        for dil, yerel, beklenen in (("tr", "tr-TR", ["%20,54", "-%0,25", "%0,00", "—"]), ("en", "en-US", ["20.54%", "-0.25%", "0.00%", "—"])):
            js = f"const window = {{ BUTCE_LANG: '{dil}', BUTCE_LOCALE: '{yerel}' }};{kod}console.log(JSON.stringify([0.2054, -0.0025, -0.000001, null].map(pct)))"
            out = subprocess.run(["node", "-e", js], capture_output=True, encoding="utf-8", check=True).stdout
            self.assertEqual(json.loads(out), beklenen)

    def test_ust_dugmeler_sigmayinca_alta_iner(self):
        css = (self.WEB / "style.css").read_text(encoding="utf-8")
        for secici in ("header", r"\.toolbar"):
            self.assertRegex(css, re.compile(r"(?m)^" + secici + r" \{[^}]*flex-wrap:\s*wrap", re.S))


if __name__ == "__main__":
    unittest.main()
