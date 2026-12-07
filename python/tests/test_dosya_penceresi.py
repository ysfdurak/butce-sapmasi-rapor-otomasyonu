"""Dosya/klasör penceresinin başlığı seçilen alanı söylemeli.

7 Aralık 2026 Windows canlı kontrolü: maliyet klasörü için açılan pencere "Çıktı klasörünü
seçin" diyordu. Ön yüz alan etiketini gönderir, dialog.py "<alan> seçin" başlığıyla açar.
"""
import pathlib
import unittest

BASE = pathlib.Path(__file__).resolve().parents[1]


class DosyaPenceresiTest(unittest.TestCase):
    def test_baslik_alan_adindan_gelir(self):
        dialog = (BASE / "dialog.py").read_text(encoding="utf-8")
        self.assertNotIn('askdirectory(title="Çıktı klasörünü seçin")', dialog)
        self.assertIn('label + " seçin"', dialog)
        app = (BASE / "app.py").read_text(encoding="utf-8")
        self.assertIn('str(BASE / "dialog.py"), mode, title]', app)
        js = (BASE / "web" / "app.js").read_text(encoding="utf-8")
        self.assertIn('api("pick", { mode: b.dataset.pickMode, title })', js)


if __name__ == "__main__":
    unittest.main()
