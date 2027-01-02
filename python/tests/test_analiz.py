"""Önemli sapma, yıl sonu tahmini, hacim/birim maliyet, yönetici özeti ve kaynak sağlamlığı testleri."""

import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from decimal import Decimal as D
from pathlib import Path
from types import SimpleNamespace

from openpyxl import Workbook, load_workbook

import analiz
import butce
import rapor_dili

BASE = Path(__file__).resolve().parents[1]
SETTINGS = BASE / "ornek/Ayarlar.xlsx"
RULES = analiz.settings({})


def detail_row(name, code, actual, budget, manager="M"):
    return [name, manager, code, f"Kalem {code}", "G", actual, None, budget, None, None]


class TextNumberTests(unittest.TestCase):
    def test_turkish_and_dot_decimal_text(self):
        cases = {
            "1.234,56": D("1234.56"),
            "1234,5": D("1234.5"),
            "1.234": D("1234"),
            "12.5": D("12.5"),
            "0.500": D("0.5"),
            "-0.125": D("-0.125"),
            "0,500": D("0.5"),
            "10.500": D("10500"),
            "-2.000.000": D("-2000000"),
            "(1.500,25)": D("-1500.25"),
            " 7 500 TL ": D("7500"),
            "₺10": D("10"),
        }
        for text, expected in cases.items():
            self.assertEqual(butce.text_number(text), expected, text)

    def test_non_numbers_stay_empty(self):
        for text in ("", "abc", "1,2,3", "12-3", "--", "1.23.4", "0.500,25", "0.500.000", None, 5):
            self.assertIsNone(butce.text_number(text), text)


    def test_leading_zero_is_never_a_thousands_group(self):
        """Programdan bağımsız: 0 ile 1 arasındaki her üç haneli ondalık, iki yazımda da kendi değeridir; 1'den büyüğü binliktir."""
        for n in range(1000):
            self.assertEqual(butce.text_number(f"0.{n:03d}"), D(n) / 1000)
            self.assertEqual(butce.text_number(f"0.{n:03d}", True), D(n) / 1000)
            self.assertEqual(butce.text_number(f"7.{n:03d}"), 7000 + n)
            self.assertEqual(butce.text_number(f"7,{n:03d}", True), 7000 + n)
            self.assertIsNone(butce.text_number(f"0,{n:03d}", True))

    def test_source_sum_uses_the_decimal(self):
        book = Workbook()
        for row, text in enumerate(["0.500", "1.250", "0.250"], 1):
            book.active.cell(row, 1, text)
        issues = butce.SourceIssues()
        self.assertEqual(sum(issues.value(book.active, r, 1) for r in (1, 2, 3)), D("1250.75"))
        self.assertEqual(len(issues.converted), 3)  # çevrilen hücreler Kontrol sayfasında yazılır


class NegativeTotalTests(unittest.TestCase):
    """İade ağırlıklı kapsam (1 Ocak 2027): −779,9 mn TL "Gider 779,9 mn TL" yazılıyor, artış "azalış" görünüyordu."""

    FACTS = {"actual": D("-779927034.29"), "variance": D("42473000"), "rate": D("-0.0516"), "forecast": D("-1619900000"), "forecastGap": D("-1500000")}

    def test_sentence_keeps_the_sign_and_translates(self):
        lines = analiz._headline(self.FACTS, True, [("İade", D("42473000"))]).split("\n")
        self.assertEqual(lines[0], "Gider -779,9 mn TL, bütçenin 42,5 mn TL (%5,16) üstünde.")
        self.assertEqual(lines[2], "Kalan aylar bütçede kalırsa yıl -1.619,9 mn TL ile kapanır; yıllık bütçenin 1,5 mn TL altında.")
        self.assertEqual(rapor_dili.tr(lines[0]), "Cost was -779.9m TL, 42.5m TL (5.16%) over budget.")
        self.assertEqual(rapor_dili.tr("Geçen yıl aynı aylar -822,4 mn TL"), "Same months last year -822.4m TL")

    def test_amount_text(self):
        for value, plain, signed in ((-812500, "812.500 TL", "-812.500 TL"), (3449400000, "3.449,4 mn TL", "3.449,4 mn TL"), (D("-0.3"), "0 TL", "0 TL"), (0, "0 TL", "0 TL"), (-1000000, "1,0 mn TL", "-1,0 mn TL")):
            self.assertEqual((analiz._tl(value), analiz._tl(value, True)), (plain, signed))


class MaterialityTests(unittest.TestCase):
    def test_amount_and_rate_must_both_pass(self):
        rows = analiz.material_rows(
            [
                detail_row("A", 1, D(2_000_000), D(1_000_000)),  # +1M, %100 → önemli, aleyhte
                detail_row("A", 2, D(10_900_000), D(10_000_000)),  # +900K → tutar altında
                detail_row("A", 3, D(51_000_000), D(50_000_000)),  # +1M ama %2 → oran altında
                detail_row("B", 1, D(0), D(3_000_000)),  # −3M, −%100 → önemli, lehte
                detail_row("B", 2, D(1_500_000), D(0)),  # bütçe 0 → oran tanımsız, yalnız tutar
                detail_row("B", 3, None, D(5_000_000)),  # eksik veri → değerlendirilmez
            ],
            RULES,
        )
        self.assertEqual([(r[1], r[2]) for r in rows], [("B", 1), ("B", 2), ("A", 1)])
        self.assertEqual([r[9] for r in rows], ["Lehte", "Aleyhte", "Aleyhte"])
        self.assertIsNone(rows[1][8])

    def test_direction_and_threshold_text(self):
        self.assertEqual(analiz.direction(D(1)), "Aleyhte")
        self.assertEqual(analiz.direction(D(-1)), "Lehte")
        self.assertEqual(analiz.direction(D(0)), "Bütçede")
        self.assertIsNone(analiz.direction(None))
        self.assertEqual(analiz.threshold_text(RULES), "≥ 1.000.000 TL ve ≥ %10")
        custom = analiz.settings({"rapor": {"onemlilik_tutari": 250000, "onemlilik_orani": 0.075}})
        self.assertEqual(analiz.threshold_text(custom), "≥ 250.000 TL ve ≥ %7,5")


class SyntheticAnalysisTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.config = butce.read_settings(SETTINGS)
        cls.warnings = []
        cls.snapshots = butce.read_snapshots(
            SETTINGS.parent / cls.config["maliyet_klasoru"], cls.config, (2026, 10), cls.warnings
        )
        cls.layout = list(butce.hierarchy(cls.config["bolumler"]))
        from birim import read_budget_counts

        cls.counts = read_budget_counts(SETTINGS.parent, cls.config, cls.snapshots, (2026, 10))

    def test_forecast_identities(self):
        rows = analiz.forecast_rows(self.config, self.snapshots, (2026, 10), self.layout)
        total = rows[-1]
        self.assertEqual(total[1], "Direktörlük toplamı")
        self.assertEqual(total[2], D("3449383390.31"))  # Ocak–Ekim gerçekleşen
        self.assertEqual(total[3], D("3440938980.13"))  # Ocak–Ekim bütçe
        self.assertEqual(total[5], D("4108586425.59"))  # yıllık bütçe
        self.assertEqual(total[6], D("4117030835.77"))  # gerçekleşen + kalan bütçe
        self.assertEqual(total[7], total[4])  # kalan aylar bütçede kalınca yıl sonu farkı = bugünkü fark
        self.assertEqual(total[8], "Aleyhte")
        self.assertEqual(total[9], total[2] * 12 / 10)
        self.assertEqual(sum(r[2] for r in rows if r[1] == "Bölüm"), total[2])

    def test_volume_and_unit_cost_effects_sum_to_variance(self):
        rows = analiz.volume_price_rows(
            self.config, self.snapshots, (2026, 10), list(range(1, 11)), self.counts, self.layout
        )
        departments = [r for r in rows if r[1] == "Bölüm"]
        self.assertEqual(len(departments), 12)
        for row in rows:
            self.assertIsNotNone(row[9], row[0])
            self.assertLess(abs(row[9] + row[10] - row[4]), D("0.000001"), row[0])
        giris = departments[0]
        self.assertEqual((giris[0], giris[5], giris[6]), ("Giriş", D(5070772), D(5660000)))

    def test_material_rows_on_synthetic_data(self):
        detail, _, _ = butce.make_report(
            self.config, (2026, 10), (2026, 10), list(range(1, 11)), self.snapshots, {}, {}, {}, []
        )
        rows = analiz.material_rows(detail, RULES)
        self.assertEqual(len(rows), 150)
        self.assertEqual(sum(r[9] == "Aleyhte" for r in rows), 75)
        self.assertEqual((rows[0][1], rows[0][2], rows[0][7]), ("Toplama", 1, D("-20764946.98")))

    def test_year_boundary_revision_pairs(self):
        self.assertEqual(
            [(a, b, [k for k, _, _ in c]) for a, b, c in butce.revision_pairs(2027, 1)],
            [((2026, 12), (2027, 1), ["Gerçekleşen"])],
        )
        pairs = list(butce.revision_pairs(2026, 3))
        self.assertEqual([(a, b) for a, b, _ in pairs], [((2026, 1), (2026, 2)), ((2026, 2), (2026, 3))])
        self.assertTrue(butce.in_closing_scope((2026, 12), (2027, 1)))
        self.assertFalse(butce.in_closing_scope((2026, 12), (2027, 2)))
        self.assertFalse(butce.in_closing_scope((2026, 11), (2027, 1)))


class ReportOutputTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.folder = Path(tempfile.mkdtemp())
        cls.paths = butce.run(
            SimpleNamespace(
                ayar=SETTINGS,
                donem="2026-10",
                kapanis="2026-10",
                aylar="1,2,3,4,5,6,7,8,9,10",
                cikti=cls.folder / "Genel.xlsx",
            )
        )

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.folder, ignore_errors=True)

    def test_new_sheets_and_executive_first(self):
        book = load_workbook(self.paths[0])
        self.assertEqual(book.sheetnames[0], "Yönetici Özeti")
        self.assertEqual(book.active.title, "Yönetici Özeti")
        self.assertEqual(sum(bool(ws.sheet_view.tabSelected) for ws in book.worksheets), 1)
        for name in (
            "Önemli Sapmalar",
            "Yıl Sonu Tahmini",
            "Hacim ve Birim Maliyet",
            "Genel Özet",
            "Giderler",
        ):
            self.assertIn(name, book.sheetnames)
        summary = {
            r[0]: r[3] for r in book["Yönetici Özeti"].iter_rows(min_row=44, max_col=4, values_only=True)
        }
        self.assertAlmostEqual(summary["Gerçekleşen − bütçe (TL)"], 8444410.18, places=2)
        self.assertEqual(summary["Yön"], "Aleyhte")
        self.assertEqual(summary["Önemli sapma"], "150 kalem (75 aleyhte)")
        sheet = book["Yönetici Özeti"]
        self.assertEqual(sheet.page_setup.orientation, "portrait")
        self.assertEqual(sheet["A4"].value.split("\n")[0], "Gider 3.449,4 mn TL, bütçenin 8,4 mn TL (%0,25) üstünde.")
        self.assertEqual([sheet[f"{c}6"].value for c in "ACEG"], ["Gerçekleşen gider", "Bütçe", "Bütçeye göre fark", "Yıl sonu tahmini"])
        self.assertAlmostEqual(sheet["E7"].value, 8444410.18, places=2)
        self.assertEqual(len(sheet._charts), 3)
        # Grafik verisi ile göstergeler aynı toplamı verir (grafik milyon TL çizer)
        self.assertAlmostEqual(sum(sheet[f"L{r}"].value for r in range(12, 22)), 3449.38339031, places=6)
        self.assertAlmostEqual(sum(sheet.cell(r, c).value or 0 for r in range(12, 18) for c in (20, 21)), 8.44441018, places=6)

    def test_every_chart_shows_its_values(self):
        """Etiketsiz grafikten sayı okunmaz (23 Aralık 2026 geri bildirimi). Önceki yıl çizgisi bilerek etiketsiz."""
        with zipfile.ZipFile(self.paths[0]) as z:
            charts = [z.read(n).decode("utf-8") for n in z.namelist() if n.startswith("xl/charts/chart")]
        self.assertGreaterEqual(len(charts), 6)
        for xml in charts:
            for part in re.findall(r"<(?:c:)?barChart>.*?</(?:c:)?barChart>", xml, re.S):
                self.assertEqual(part.count("<ser>") + part.count("<c:ser>"), part.count('showVal val="1"'))
            if "barChart" not in xml:
                self.assertIn('showVal val="1"', xml)

    def test_columns_start_from_zero(self):
        """Excel yakın değerlerde ekseni sıfırdan başlatmaz; 358, 393'ün üçte biri gibi görünüyordu (24 Aralık 2026)."""
        with zipfile.ZipFile(self.paths[0]) as z:
            charts = [z.read(n).decode("utf-8") for n in z.namelist() if n.startswith("xl/charts/chart")]
        columns = [x for x in charts if re.search(r'barDir val="col"', x)]
        self.assertGreaterEqual(len(columns), 2)
        for xml in columns:
            self.assertRegex(xml, r'<(?:c:)?valAx>.*?<(?:c:)?scaling>.*?<(?:c:)?min val="0(?:\.0)?"')

    def test_pano_sheet_filters_with_formulas(self):
        book = load_workbook(self.paths[0])
        self.assertEqual(book.sheetnames[1], "Pano")
        data = list(book["_Pano Veri"].iter_rows(min_row=2, values_only=True))
        self.assertEqual(len(data), 3120)  # 12 bölüm × 26 kalem × 10 ay; MakroTest aynı sayıyı bekler
        self.assertAlmostEqual(sum(r[7] for r in data), 3449383390.31, places=2)
        pano = book["Pano"]
        donmus = int(pano.freeze_panes[1:]) - 1  # grafik bölmenin üstünde başlarsa çizgi ortasından geçer (24 Aralık 2026)
        self.assertTrue(pano._charts and all(c.anchor._from.row >= donmus for c in pano._charts))
        self.assertEqual([pano.cell(r, 2).value for r in (4, 5, 6)], ["Tümü"] * 3)
        # 16 Aralık 2026: düz SUMIFS eksik ayı 0 sayıp kısmi toplam gösteriyordu; artık boş hücre varsa sonuç boş.
        self.assertIn("SUMIFS('_Pano Veri'!$H$2:$H$3121", pano["E4"].value)
        self.assertTrue(pano["E4"].value.startswith("=IF(OR(COUNTIFS("))
        self.assertEqual(len(pano._charts), 2)
        self.assertTrue(book.calculation.fullCalcOnLoad)

    def test_manager_report_requires_explanation_for_material_items(self):
        book = load_workbook(next(p for p in self.paths if "Depolama" in p.name))
        sheet = book["Önemli Sapmalar"]
        formula = sheet.cell(2, 11).value
        self.assertTrue(formula.startswith("=IF(LEN(TRIM(Giderler!"), formula)
        address = formula.split("Giderler!")[1].split(")")[0]
        self.assertEqual(book["Giderler"][address].fill.fgColor.rgb[-6:], "F8CBAD")
        identity, members, columns, rows = butce.explanation_layout(book, "Müdürlük")
        self.assertEqual(len(members), 3)


class SettingsTests(unittest.TestCase):
    def copy_settings(self, edit):
        folder = Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, folder, True)
        path = folder / "Ayarlar.xlsx"
        shutil.copy(SETTINGS, path)
        book = load_workbook(path)
        edit(book["Dosya ve Konum Ayarları"])
        book.save(path)
        return path

    def test_report_settings_and_validation(self):
        def put(rows):
            def edit(sheet):
                for section, code, value in rows:
                    row = next(
                        (r for r in range(5, sheet.max_row + 1) if sheet.cell(r, 2).value == code), None
                    )
                    if row is None:
                        sheet.append([section, code, value])
                    else:
                        sheet.cell(row, 3).value = value

            return edit

        self.assertEqual(analiz.settings(butce.read_settings(SETTINGS))["onemlilik_tutari"], D(1000000))
        path = self.copy_settings(
            put([("Rapor", "onemlilik_tutari", 250000), ("Rapor", "onemlilik_orani", 0.05)])
        )
        rules = analiz.settings(butce.read_settings(path))
        self.assertEqual((rules["onemlilik_tutari"], rules["onemlilik_orani"]), (D(250000), D("0.05")))
        for bad in (
            ("Rapor", "onemlilik_orani", 10),
            ("Rapor", "onemlilik_tutari", -1),
            ("Rapor", "bilinmeyen", 1),
        ):
            with self.assertRaises(ValueError):
                butce.read_settings(self.copy_settings(put([bad])))

    def test_legacy_layout_keys_optional_with_positioned_layout(self):
        legacy = {
            "yil_satiri",
            "ay_satiri",
            "indeks_sutunu",
            "ilk_donem_sutunu",
            "ciro_satiri",
            "ilk_blok_satiri",
            "ilk_ay_sutunu",
            "ilk_veri_satiri",
            "gerceklesen_araligi",
            "butce_araligi",
            "ciro_araligi",
        }

        def drop(sheet):
            for r in range(sheet.max_row, 4, -1):
                if sheet.cell(r, 2).value in legacy:
                    sheet.delete_rows(r)

        config = butce.read_settings(self.copy_settings(drop))
        self.assertNotIn("yil_satiri", config["maliyet"])

        def drop_positioned(sheet):
            for r in range(sheet.max_row, 4, -1):
                if sheet.cell(r, 2).value in {"tarih_baslangici", "yil_satiri"}:
                    sheet.delete_rows(r)

        with self.assertRaisesRegex(ValueError, "yil_satiri"):
            butce.read_settings(self.copy_settings(drop_positioned))


class SourceRobustnessTests(unittest.TestCase):
    def copy_sources(self):
        folder = Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, folder, True)
        shutil.copytree(BASE / "ornek", folder / "ornek")
        return folder / "ornek"

    def test_text_numbers_are_converted_with_cell_addresses(self):
        root = self.copy_sources()
        path = root / "maliyet/Ekim 2026 - Dosya 1.xlsx"
        book = load_workbook(path)
        sheet = book.worksheets[2]
        original = sheet["BF65"].value
        sheet["BF65"] = f"{original:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        sheet["BG65"] = "yok"
        book.save(path)
        config = butce.read_settings(root / "Ayarlar.xlsx")
        warnings = []
        snaps = butce.read_snapshots(root / "maliyet", config, (2026, 10), warnings)
        messages = [w[3] for w in warnings if w[2] == path.name]
        self.assertTrue(any("sayıya çevrildi" in m and "BF65" in m for m in messages), messages)
        self.assertTrue(any("boş sayıldı" in m and "BG65" in m for m in messages), messages)
        name = next(n for (p, n) in snaps if p == (2026, 10) and snaps[(p, n)][3] == path.name)
        self.assertIsNotNone(snaps[(2026, 10), name])

    def test_ambiguous_comma_is_reported(self):
        for text, unsure in {"1,234": True, "(12,500)": True, "1,234 TL": True, "1.234,560": False, "0,125": False, "1234,567": False, "12,5": False}.items():
            for english in (False, True):
                issues = butce.SourceIssues(english)
                sheet = Workbook().active
                sheet["A1"] = text
                issues.value(sheet, 1, 1)
                found = any("bin kat küçük" in m for m in issues.warnings("S"))
                self.assertEqual(found, unsure and not english, (text, english))

    def test_command_line_does_not_erase_explanations(self):
        with tempfile.TemporaryDirectory() as folder:
            out = Path(folder) / "Genel"
            command = [sys.executable, str(BASE / "butce.py"), "--ayar", str(BASE / "ornek/Ayarlar.xlsx"), "--donem", "2026-10", "--cikti", str(out)]
            # Paketteki kütüphaneler (bootstrap) alt süreçte de bulunsun
            env = {**os.environ, "PYTHONPATH": os.pathsep.join(p for p in sys.path if p), "PYTHONIOENCODING": "utf-8"}
            first = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", env=env)
            self.assertEqual(first.returncode, 0, first.stderr)
            self.assertTrue(out.with_suffix(".xlsx").is_file())
            manager = next(Path(folder).glob("Mudurluk_01*.xlsx"))
            before = manager.read_bytes()
            second = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", env=env)
            self.assertNotEqual(second.returncode, 0)
            self.assertIn("--uzerine-yaz", second.stderr)
            self.assertEqual(manager.read_bytes(), before)
            self.assertEqual(subprocess.run([*command, "--uzerine-yaz"], capture_output=True, env=env).returncode, 0)

    def test_uncached_formula_is_reported(self):
        root = self.copy_sources()
        path = root / "maliyet/Ekim 2026 - Dosya 2.xlsx"
        book = load_workbook(path)
        book.worksheets[2]["BF66"] = "=1+1"  # openpyxl hesaplanmış sonucu kaydetmez
        book.save(path)
        config = butce.read_settings(root / "Ayarlar.xlsx")
        warnings = []
        butce.read_snapshots(root / "maliyet", config, (2026, 10), warnings)
        self.assertTrue(any("formül hücresinin sonucu" in w[3] and "BF66" in w[3] for w in warnings))

    def test_shifted_layout_is_found_and_warned(self):
        # V5.5: kaymış sayfa için konum sayfadan bulunur, sayfa okunur ve uyarılır.
        root = self.copy_sources()
        path = root / "maliyet/Ekim 2026 - Dosya 3.xlsx"
        book = load_workbook(path)
        sheet = book.worksheets[2]
        sheet.insert_rows(1, 2)
        book.save(path)
        config = butce.read_settings(root / "Ayarlar.xlsx")
        warnings = []
        snapshots = butce.read_snapshots(root / "maliyet", config, (2026, 10), warnings)
        hint = [w[3] for w in warnings if w[2] == path.name and "otomatik bulundu" in w[3]]
        self.assertTrue(hint, [w[3] for w in warnings if w[2] == path.name])
        self.assertIn("BF61", hint[0])
        self.assertIn("EZ60", hint[0])
        self.assertIn(((2026, 10), sheet.title), snapshots)

    def test_layout_without_budget_label_fails_clearly(self):
        # Bütçe etiketi de yoksa konum bulunamaz; sayfa okunmaz ve hata uyarısı yazılır.
        root = self.copy_sources()
        path = root / "maliyet/Ekim 2026 - Dosya 3.xlsx"
        book = load_workbook(path)
        sheet = book.worksheets[2]
        sheet.insert_rows(1, 2)
        sheet["EZ60"] = None
        book.save(path)
        config = butce.read_settings(root / "Ayarlar.xlsx")
        warnings = []
        snapshots = butce.read_snapshots(root / "maliyet", config, (2026, 10), warnings)
        self.assertNotIn(((2026, 10), sheet.title), snapshots)
        self.assertTrue([w for w in warnings if w[2] == path.name and "Bütçe başlığı bulunamadı" in w[3]],
                        [w[3] for w in warnings if w[2] == path.name])


class AuditTrailTests(unittest.TestCase):
    def test_notes_record_who_and_when(self):
        from model import Dataset
        from notes import Notes

        folder = Path(tempfile.mkdtemp())
        self.addCleanup(shutil.rmtree, folder, True)
        data = Dataset(SETTINGS, (2026, 10))
        notes = Notes(folder / "kayit.sqlite3")
        notes.save(data, [10], [{"department": "Giriş", "code": 1, "note": "Zam etkisi"}])
        record = notes.list(data, [10])["Giriş", 1]
        self.assertTrue(record["lastAction"].startswith("Kaydedildi"))
        self.assertTrue(record["actor"])
        self.assertTrue(record["actedAt"])


if __name__ == "__main__":
    unittest.main()
