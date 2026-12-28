"""Eksi yazımları (ortak kural K3 eki, 27 Aralık 2026): '(-250)' +250 okunuyordu.

Beklenenler elle; iade-raporu.json toplamları pandas ile, metne çevrilmeden önceki doğru tutarlardan. VBA eşi: MakroOrtak.SignedText.
"""
import json
import sys
import unittest
from decimal import Decimal as D
from pathlib import Path

BASE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(BASE))
import butce  # noqa: E402
from openpyxl import Workbook  # noqa: E402

YAZIM = json.loads((Path(__file__).parent / "eksi-yazimlari.json").read_text(encoding="utf-8"))
IADE = json.loads((Path(__file__).parent / "iade-raporu.json").read_text(encoding="utf-8"))


class MinusSpellings(unittest.TestCase):
    def test_minus_family(self):
        for text, expected in YAZIM["eksi"]:
            with self.subTest(text=text):
                self.assertEqual(butce.text_number(text), D(str(expected)))

    def test_codes_ranges_dates_are_not_amounts(self):
        for text in YAZIM["degil"]:
            with self.subTest(text=text):
                self.assertIsNone(butce.text_number(text))

    def test_english_spelling(self):
        for text in ("1,250.50-", "(-1,250.50)", "\u22121,250.50", "(1,250.50)"):
            self.assertEqual(butce.text_number(text, True), D("-1250.50"), text)

    def test_lone_dash_is_an_empty_cell_without_warning(self):
        sheet = Workbook().active
        for text in YAZIM["bos"]:
            sheet["A1"], issues = text, butce.SourceIssues()
            self.assertIsNone(issues.value(sheet, 1, 1), text)
            self.assertEqual(issues.warnings("S"), [], text)
        sheet["A1"], issues = "10-20", butce.SourceIssues()
        issues.value(sheet, 1, 1)
        self.assertEqual(len(issues.warnings("S")), 1)

    def test_refund_report_matches_pandas(self):
        amounts = [butce.text_number(row[2]) for row in IADE["satirlar"]]
        self.assertEqual(sum(amounts), D(str(IADE["toplam"])))
        self.assertEqual(sum(a for a in amounts if a < 0), D(str(IADE["iade"])))


if __name__ == "__main__":
    unittest.main()
