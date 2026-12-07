"""Hatırlanan ayar dosyası bozuksa uygulama yine açılmalı.

7 Aralık 2026 Windows canlı kontrolü: önemlilik oranı 10 yapılmış ayar dosyası son
kullanılan dosya olarak hatırlandı; uygulama bir daha hiç açılmadı (konsolda ham hata).
"""
import json
import shutil
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from app import Application

BASE = Path(__file__).resolve().parents[1]


class BaslangicAyarTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        shutil.copytree(BASE / "ornek", self.root / "ornek")
        self.bad = self.root / "ornek" / "Ayarlar.xlsx"
        wb = load_workbook(self.bad)
        for row in wb["Dosya ve Konum Ayarları"].iter_rows(min_row=4):
            if row[1].value == "onemlilik_orani":
                row[2].value = 10
        wb.save(self.bad)
        self.state = self.root / "kullanici"
        app = Application(state_dir=self.state)  # örnek ayarla açılır, durum klasörü oluşur
        app.save_preference("startup", {"settings": str(self.bad.resolve())})

    def tearDown(self):
        self.tmp.cleanup()

    def test_bozuk_hatirlanan_ayar_ornekle_acilir(self):
        app = Application(state_dir=self.state)
        self.assertEqual(app.data.settings.resolve(), (BASE / "ornek/Ayarlar.xlsx").resolve())
        notice = app.meta()["startupNotice"]
        self.assertIn("Son kullanılan ayar dosyası açılamadı", notice)
        self.assertIn("Önemlilik oranı", notice)
        json.dumps(app.meta(), default=str)

    def test_acikca_verilen_bozuk_ayar_hata_verir(self):
        with self.assertRaises(ValueError):
            Application(self.bad, state_dir=self.state)


if __name__ == "__main__":
    unittest.main()
