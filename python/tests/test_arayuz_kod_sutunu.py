"""Kod sütunları (gider kodu, indeks) ekranda tutar gibi "1,00" yazılmamalı.

7 Aralık 2026 Windows canlı kontrolünde Doğrulama ve revizyonlar tablosunda
gider kodu "1,00" göründü. rawTable kod sütunlarını codeCols ile alır.
"""
import pathlib
import re
import unittest

APP = pathlib.Path(__file__).resolve().parents[1] / "web" / "app.js"


class KodSutunuTest(unittest.TestCase):
    def setUp(self):
        self.src = APP.read_text(encoding="utf-8")

    def test_raw_table_kod_sutunu_destekler(self):
        self.assertIn("function rawTable(headers, rows, codeCols = [])", self.src)
        self.assertIn("Number.isInteger(v) ? String(v)", self.src)

    def test_gider_kodu_olan_tablolar_kod_sutunu_verir(self):
        # "Gider kodu" başlığı geçen her rawTable çağrısı codeCols ile kapanmalı.
        for m in re.finditer(r"rawTable\(\s*\[([^\]]*)\],\s*([^)]*)\)", self.src):
            headers, rest = m.group(1), m.group(2)
            if "Gider kodu" in headers or "indeks" in headers:
                self.assertRegex(rest, r",\s*\[\d", "kod sütunu verilmemiş: " + headers[:60])


if __name__ == "__main__":
    unittest.main()
