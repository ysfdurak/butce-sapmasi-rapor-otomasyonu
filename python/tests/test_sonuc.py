"""Formül sonuçları dosyada (sonuc.py), rapor sayfa düzeni ve bütçesi olmayan yılın raporu.

16 Aralık 2026 çok gözlü inceleme: Pano ve Gider Seçim Paneli önizlemede boştu, ay listesi sütunları 62 karakter
genişletiyordu, yalnız bir sayfanın yazdırma düzeni vardı, 2025 raporunun özeti boştu.
"""

import sys
import tempfile
import unittest
from decimal import Decimal as D
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from openpyxl import Workbook, load_workbook

import butce
import jobs
import sonuc
from model import Dataset
from notes import Notes

MONTHS = list(range(1, 11))


class EngineTests(unittest.TestCase):
    def results(self, formulas, cells=None):
        book = Workbook()
        sheet = book.active
        sheet.title = "Sayfa"
        data = book.create_sheet("_Veri Ş")
        for row in (["Ad", "Ay", "Tutar"], ["Depo", 1, D("10.5")], ["DEPO", 2, None], ["Depo * 2", 1, 4], [None, 2, "metin"]):
            data.append(row)
        for address, value in {**(cells or {}), **formulas}.items():
            sheet[address] = value
        found, skipped = sonuc.results(book)
        return found.get("Sayfa", {}), skipped

    def test_functions_used_by_the_report(self):
        v = "'_Veri Ş'!"
        found, skipped = self.results(
            {
                "B1": f"=SUMIFS({v}$C$2:$C$5,{v}$A$2:$A$5,A1)",
                "B2": f'=COUNTIFS({v}$A$2:$A$5,IF(A2="Tümü","*",A2))',
                "B3": f'=COUNTIFS({v}$A$2:$A$5,"depo",{v}$C$2:$C$5,"=")',
                "B4": f"=SUMPRODUCT({v}$C$2:$C$5,{v}$B$2:$B$5,--({v}$B$2:$B$5=1))",
                "B5": '=IF(OR(B4=0,A9<>""),"",-B4/2+1)',
                "B6": '=IF(A9="","boş",A9)',
                "B7": '=IF(LEN(TRIM(A7))=0,"yok",LEFT(TRIM(A7),2))',
                "B8": f'=--AND(ISNUMBER(B1),COUNTIF({v}C2:C5,">4")=1,COUNT(A1,B1,A9)=1)',
                "B10": f"=SUMIFS({v}$C$2:$C$5,{v}$A$2:$A$5,A10)",
            },
            {"A1": "depo", "A2": "Tümü", "A7": "  Açık ", "A10": "Depo ~* 2"},
        )
        self.assertEqual(skipped, [])
        self.assertEqual(
            found,
            {"B1": 10.5, "B2": 3, "B3": 1, "B4": 14.5, "B5": -6.25, "B6": "boş", "B7": "Aç", "B8": 1, "B10": 4},
        )

    def test_unknown_formula_and_its_dependents_stay_without_a_result(self):
        found, skipped = self.results({"A1": "=VLOOKUP(1,B1:C2,2)", "A2": "=A1+1", "A3": "=1/0", "A4": "=A5", "A5": "=A4", "A6": "=2*3"})
        self.assertEqual(found, {"A6": 6})
        self.assertEqual([c for _, c, _ in skipped], ["A1", "A2", "A3", "A4", "A5"])


class ReportTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.data = Dataset(ROOT / "ornek/Ayarlar.xlsx", (2026, 10))
        cls.tmp = tempfile.TemporaryDirectory()
        folder = Path(cls.tmp.name)
        notes = {("Yerleştirme", 1): {"note": "Vardiya artışı"}}
        cls.paths = [Path(p) for p in jobs.report(cls.data, 2026, MONTHS, folder / "tr", notes)["files"]]
        cls.english = Path(jobs.report(cls.data, 2026, [8, 9, 10], folder / "en", lang="en")["files"][1])
        cls.last_year = load_workbook(jobs.report(cls.data, 2025, MONTHS, folder / "y25")["files"][0], data_only=True)
        cls.general = load_workbook(cls.paths[0], data_only=True)

    @classmethod
    def tearDownClass(cls):
        cls.general.close()
        cls.last_year.close()
        cls.tmp.cleanup()

    def test_results_are_stored_next_to_the_formulas(self):
        pano, panel, summary = self.general["Pano"], self.general["Gider Seçim Paneli"], self.general["Genel Özet"]
        for value, expected in ((pano["E4"].value, "3449383390.31"), (pano["E5"].value, "3440938980.13"), (pano["E9"].value, "2505942552.86")):
            self.assertAlmostEqual(value, float(expected), places=2)
        self.assertEqual(pano["E8"].value, "Aleyhte")
        last = panel.max_row
        self.assertEqual(panel.cell(last, 2).value, "Toplam")
        self.assertAlmostEqual(panel.cell(last, 3).value, float(summary["D18"].value), places=2)

    def test_no_formula_is_left_without_a_result(self):
        for path in (*self.paths, self.english):
            book = load_workbook(path)
            found, skipped = sonuc.results(book)
            cached = load_workbook(path, data_only=True)
            self.assertEqual(skipped, [], path.name)
            self.assertTrue(book.calculation.fullCalcOnLoad)  # Excel yine açılışta kendisi hesaplar
            for sheet, cells in found.items():
                for address, value in cells.items():
                    stored = cached[sheet][address].value
                    if (stored or "") != (value or "") and stored != value:
                        self.fail(f"{path.name} {sheet}!{address}: {stored!r} / {value!r}")
            book.close()
            cached.close()
        status = load_workbook(self.paths[2], data_only=True)["Önemli Sapmalar"]
        self.assertIn("Açıklandı", {r[10] for r in status.iter_rows(min_row=2, values_only=True)})

    def test_consecutive_months_are_a_range_and_amount_columns_are_narrow(self):
        self.assertEqual(butce.month_caption([1, 2, 3], 2026), "Ocak–Mart 2026")
        self.assertEqual(butce.month_caption([1, 3], 2026), "Ocak, Mart 2026")
        self.assertEqual(butce.month_caption([4], 2026), "Nisan 2026")
        sheet = self.general["Genel Özet"]
        self.assertEqual(sheet["C1"].value, "Önceki yıl gerçekleşen (TL)\nOcak–Ekim 2025")
        book = load_workbook(self.paths[0])
        for name, columns in (("Genel Özet", "CDEFGH"), ("Giderler", "DEFG"), ("Birim Maliyet", "CDEFGHIJ")):
            for column in columns:
                width = book[name].column_dimensions[column].width
                self.assertTrue(12 <= width <= 24, f"{name}!{column}: {width}")
                longest = max((len(f"{c.value:,.2f}") for c in book[name][column] if isinstance(c.value, (int, float)) and "%" not in c.number_format), default=0)
                self.assertGreater(width, longest, f"{name}!{column}")
        book.close()
        english = load_workbook(self.english)
        self.assertEqual(english["General Summary"]["C1"].value, "Previous year actual (TL)\nAugust–October 2025")
        english.close()

    def test_every_visible_sheet_has_a_print_setup(self):
        book = load_workbook(self.paths[0])
        for sheet in book.worksheets:
            if sheet.sheet_state == "visible":
                self.assertEqual(sheet.page_setup.orientation, "portrait" if sheet.title == "Yönetici Özeti" else "landscape", sheet.title)
                self.assertTrue(sheet.sheet_properties.pageSetUpPr.fitToPage, sheet.title)
        self.assertEqual(book["Genel Özet"].page_setup.fitToWidth, 1)
        self.assertEqual(book["Genel Özet"].print_title_rows, "$1:$1")
        self.assertGreater(book["Giderler"].page_setup.fitToWidth, 1)
        self.assertEqual(book["Giderler"].print_title_cols, "$A:$C")
        book.close()

    def test_year_without_budget_compares_with_the_previous_year(self):
        rows = {r[0]: r[3] for r in self.last_year["Yönetici Özeti"].iter_rows(min_row=26, max_col=4, values_only=True)}
        summary = self.last_year["Genel Özet"]
        self.assertAlmostEqual(rows["Önceki yıl gerçekleşen (TL)"], 1836332873.07, places=2)
        self.assertAlmostEqual(rows["Önceki yıl gerçekleşen (TL)"], summary["C18"].value, places=2)
        self.assertAlmostEqual(rows["Gerçekleşen − önceki yıl (TL)"], summary["D18"].value - summary["C18"].value, places=2)
        self.assertEqual(rows["Bütçe karşılaştırması"], "Bütçe yılı dışında")
        self.assertNotIn("Bütçe (TL)", rows)

    def test_merge_names_the_divisions_whose_file_is_missing(self):
        with self.assertRaises(ValueError) as error:
            jobs.merge(self.paths[0], [self.paths[2], self.paths[4]], Path(self.tmp.name) / "birlestir")
        self.assertIn("şu müdürlüklerin dosyası seçilmedi: Mal Kabul, Sevkiyat.", str(error.exception))
        self.assertEqual(list((Path(self.tmp.name) / "birlestir").glob("*.xlsx")), [])


class PreviousYearTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.data = Dataset(ROOT / "ornek/Ayarlar.xlsx", (2026, 10))

    def test_any_year_with_a_predecessor_is_compared(self):
        data, names = self.data, self.data.departments
        q = data.query({"filters": {"year": [2025]}})
        row = next(r for r in q["unit"]["rows"] if r["kind"] == "total")["values"][0]
        self.assertEqual(q["unit"]["year"], 2025)
        eligible = q["unit"]["eligible"]
        cost = data.aggregate(eligible, [2024], MONTHS)
        self.assertAlmostEqual(row["prior"], cost / data.aggregate(eligible, [2024], MONTHS, "count"))
        self.assertIsNotNone(q["unit"]["rate"])
        ratio = next(r for r in q["departments"]["opex"] if r["kind"] == "total")["values"][0]
        revenue = [sum(data.revenue[y, m] for m in MONTHS) for y in (2025, 2024)]
        scope = q["departments"]["opexEligible"]
        now, before = (data.aggregate(scope, [y], MONTHS) / r for y, r in zip((2025, 2024), revenue))
        self.assertAlmostEqual(ratio["annualImprovement"], (before - now) / before)
        self.assertLessEqual(set(scope), set(names))

    def test_first_year_lists_unit_costs_without_a_comparison(self):
        first = self.data.years[0]
        q = self.data.query({"filters": {"year": [first]}})
        self.assertIsNone(q["unit"]["year"])
        self.assertIsNone(q["unit"]["rate"])
        self.assertTrue(q["unit"]["rows"])

    def test_notes_of_other_month_sets_are_counted(self):
        with tempfile.TemporaryDirectory() as folder:
            notes = Notes(Path(folder) / "n.sqlite3")
            rows = [{"department": "Giriş", "code": 1, "note": "a"}, {"department": "Giriş", "code": 3, "note": " "}]
            notes.save(self.data, MONTHS, rows)
            self.assertEqual(notes.elsewhere(self.data, [10]), [{"months": MONTHS, "count": 1}])
            self.assertEqual(notes.elsewhere(self.data, MONTHS), [])


if __name__ == "__main__":
    unittest.main()
