"""İngilizce Excel raporları: çeviri, geri okuma, önceki ay yorumları ve açıklama birleştirme."""

import shutil
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import butce  # noqa: E402
import jobs  # noqa: E402
import rapor_dili  # noqa: E402
from model import Dataset  # noqa: E402
from notes import Notes  # noqa: E402

SETTINGS = ROOT / "ornek" / "Ayarlar.xlsx"


class RaporDiliTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.folder = Path(tempfile.mkdtemp())
        tr = cls.folder / "tr"
        cls.tr = butce.run(
            SimpleNamespace(
                ayar=SETTINGS, donem="2026-10", kapanis="2026-10", aylar="1,2,3,4,5,6,7,8,9,10",
                cikti=tr / "Genel.xlsx",
            )
        )
        cls.en = []
        for path in cls.tr:
            target = cls.folder / "en" / path.name
            target.parent.mkdir(exist_ok=True)
            shutil.copy(path, target)
            cls.en.append(target)
        butce.translate_reports(cls.en, "en")

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.folder, ignore_errors=True)

    def test_sayfa_adlari_etiketler_ve_kimlik(self):
        book = load_workbook(self.en[0])
        for name in ("Executive Summary", "Expenses", "General Summary", "Cost Selection Panel", "Checks and Revisions"):
            self.assertIn(name, book.sheetnames)
        self.assertNotIn("Giderler", book.sheetnames)
        self.assertEqual(book.active.title, "Executive Summary")
        kimlik = book["_Rapor Kimliği"]
        self.assertEqual(kimlik["B1"].value, "Direktörlük", "rapor türü makine alanıdır, çevrilmez (VBA da okur)")
        self.assertEqual(kimlik[rapor_dili.LANG_CELL].value, "dil=en")
        self.assertEqual(book["Executive Summary"]["A1"].value, "Executive summary")
        # Eski sayfa adına başvuran formül kalmadı
        eski = [f"'{n}'!" for n in rapor_dili.SHEETS] + [f"{n}!" for n in rapor_dili.SHEETS if " " not in n]
        for ws in book.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        self.assertFalse(any(e in c.value for e in eski), f"{ws.title}!{c.coordinate}: {c.value[:80]}")
        # Grafik başvuruları da yeni adla
        for ws in book.worksheets:
            for chart in ws._charts:
                for s in chart.series:
                    self.assertNotIn("'Pano'!", s.val.numRef.f)
        # Müdürlük raporunda açıklama sütunu başlığı İngilizce
        manager = load_workbook(self.en[1])
        self.assertIn("Explanation", [c.value for c in manager["Expenses"][5]])

    def test_ingilizce_rapor_turkce_gibi_okunur(self):
        for tr_path, en_path in zip(self.tr, self.en):
            tr_book, en_book = load_workbook(tr_path), butce.load_report(en_path)
            kind = tr_book["_Rapor Kimliği"]["B1"].value
            self.assertEqual(butce.explanation_layout(en_book, kind), butce.explanation_layout(tr_book, kind))

    def test_turkce_rapor_degismez(self):
        book = load_workbook(self.tr[0])
        self.assertEqual(rapor_dili.language(book), "tr")
        self.assertIn("Giderler", book.sheetnames)
        self.assertIs(rapor_dili.to_turkish(book), book)

    def test_aciklama_birlestirme_ingilizce_raporlarla(self):
        notes = {}
        managers = []
        for path in self.en[1:]:
            book = load_workbook(path)
            plain = butce.load_report(path)
            _, members, columns, items = butce.explanation_layout(plain, "Müdürlük")
            name = next(iter(members))
            (code, group, label), row = next(iter(items.items()))
            book["Expenses"].cell(row, columns[name] + 4).value = f"Not: {name}"
            notes[name] = code
            target = self.folder / "en_not" / path.name
            target.parent.mkdir(exist_ok=True)
            book.save(target)
            managers.append(target)
        result = jobs.merge(self.en[0], managers, self.folder / "birlesik")
        merged = load_workbook(result["files"][0])
        self.assertEqual(rapor_dili.language(merged), "en")
        self.assertIn("Cost Line Explanations", merged.sheetnames)
        self.assertNotIn("Alt Gider Açıklamaları", merged.sheetnames)
        text = "\n".join(str(r[3]) for r in merged["Cost Line Explanations"].iter_rows(min_row=2, values_only=True))
        for name in notes:
            self.assertIn(f"Not: {name}", text)

    def test_onceki_ay_yorumlari_ingilizce_dosyadan(self):
        files = sorted((ROOT / "ornek/onceki_yorumlar").glob("Onceki*.xlsx"))
        en_files = []
        for path in files:
            book = load_workbook(path)
            rapor_dili.to_english(book)
            target = self.folder / "onceki_en" / path.name
            target.parent.mkdir(exist_ok=True)
            book.save(target)
            en_files.append(target)
        data = Dataset(SETTINGS, (2026, 10))
        months = list(range(1, 11))
        with tempfile.TemporaryDirectory() as d:
            tr_rows = Notes(Path(d) / "a.sqlite3").review.carry(data, months, files)
        with tempfile.TemporaryDirectory() as d:
            en_rows = Notes(Path(d) / "b.sqlite3").review.carry(data, months, en_files)
        self.assertEqual(en_rows, tr_rows)

    def test_etiket_cevirisi(self):
        self.assertEqual(rapor_dili.tr("Gerçekleşen (TL)\nOcak, Şubat 2026"), "Actual (TL)\nJanuary, February 2026")
        self.assertEqual(rapor_dili.tr("Bütçe değişimi: 2026-09 → 2026-10 kapanış dosyası (güncel − önceki)"),
                         "Budget change: 2026-09 → 2026-10 closing file (current − previous)")
        self.assertEqual(rapor_dili.tr("Birim maliyet (TL/işlem)"), "Unit cost (TL/transaction)")
        # Kaynak adları ve dosya adları çevrilmez
        self.assertEqual(rapor_dili.tr("Yerleştirme"), "Yerleştirme")
        self.assertEqual(rapor_dili.tr("Ekim 2026 - Dosya 1.xlsx"), "Ekim 2026 - Dosya 1.xlsx")


if __name__ == "__main__":
    unittest.main()
