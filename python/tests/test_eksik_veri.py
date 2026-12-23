"""Eksik ve hatalı kaynak verisinde ekran ve raporlar kısmi sonucu tam sonuç gibi göstermemeli.

16 Aralık 2026 çok gözlü inceleme: boş hücre ya da eksik dosyada "bütçe aşımı yok", eksik bölümlerle hesaplanmış
OPEX / ciro ve kısmi Pano toplamları görülüyordu. Beklenti: toplam boş kalır, eksik bölüm ve hücre adıyla yazılır.
"""

import copy
import shutil
import sys
import tempfile
import unittest
from decimal import Decimal
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from openpyxl import load_workbook

import butce
import configuration
import jobs
import kalem
import workspace
from app import Application
from model import Dataset
from notes import Notes

FILE1, FILE4 = "Ekim 2026 - Dosya 1.xlsx", "Ekim 2026 - Dosya 4.xlsx"
MISSING = ["Toplama", "Paketleme", "Yükleme"]
MONTHS = list(range(1, 11))


def sample(folder, cells=None, control=None, drop=()):
    """Örnek kaynakların kopyası; cells: Dosya 1 › Giriş hücreleri, control: Kontrol hücreleri."""
    folder = Path(folder)
    shutil.copytree(ROOT / "ornek/maliyet", folder / "maliyet")
    for name in ("Ayarlar.xlsx", "Kontrol.xlsx", "Endeks_2026_10.xlsx"):
        shutil.copy(ROOT / "ornek" / name, folder / name)
    for name in drop:
        (folder / "maliyet" / name).unlink()
    for path, sheet, changes in ((folder / "maliyet" / FILE1, "Giriş", cells), (folder / "Kontrol.xlsx", "Kontrol", control)):
        if changes:
            book = load_workbook(path)
            for address, value in changes.items():
                cell = book[sheet][address]
                cell.value = value(cell.value) if callable(value) else value
            book.save(path)
            book.close()
    return folder / "Ayarlar.xlsx"


class Base(unittest.TestCase):
    CELLS, CONTROL, DROP = None, None, ()

    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        cls.folder = Path(cls.tmp.name)
        cls.data = Dataset(sample(cls.folder, cls.CELLS, cls.CONTROL, cls.DROP), (2026, 10))

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def issues(self, state=None):
        return workspace.quality(self.data, state or {})["issues"]


class BlankCellTests(Base):
    CELLS = {"EI67": None}

    def test_ranking_keeps_complete_rows_and_names_the_gap(self):
        p = self.data.query({})["priority"]
        self.assertEqual(len(p["rows"]), 233)  # temiz örnekte 234; yalnız Giriş / Fazla Mesai sıralanamaz
        self.assertEqual((p["incomplete"], p["incompleteDepartments"]), (1, ["Giriş"]))
        self.assertIsNone(p["gross"])
        self.assertIsNone(p["top5"])

    def test_budget_and_partial_actual_stay_visible(self):
        cards = self.data.query({})["general"]["cards"]
        self.assertIsNone(cards["actual"])
        self.assertEqual(cards["budget"], Decimal("3440.93898013"))
        self.assertIsNone(cards["gap"])
        self.assertEqual((cards["partial"]["departments"], cards["partial"]["expected"]), (11, 12))
        self.assertEqual(cards["partial"]["missing"], ["Giriş"])

    def test_opex_ratio_is_blank_not_partial(self):
        d = self.data.query({})["departments"]
        rows = {r["name"]: r["values"][0] for r in d["opex"]}
        self.assertIsNone(rows["Direktörlük Genel Toplamı"]["actual"])
        self.assertIsNone(rows["Mal Kabul Toplamı"]["budget"])
        self.assertIsNotNone(rows["Depolama Toplamı"]["actual"])
        self.assertEqual(d["opexMissing"], ["Giriş"])
        self.assertIn("Giriş", d["opexReason"])

    def test_control_center_lists_the_blank_cell(self):
        found = [i for i in self.issues() if i["cell"] == "EI67"]
        self.assertEqual(len(found), 1)
        self.assertEqual((found[0]["sheet"], Path(found[0]["file"]).name, found[0]["period"]), ("Giriş", FILE1, "2026-10"))
        self.assertIn("Fazla Mesai", found[0]["message"])
        total = next(i for i in self.issues() if i["kind"] == "Dip toplam")
        self.assertEqual(Path(total["file"]).name, FILE1)  # sorun kontrol dosyasında değil, maliyet dosyasında
        self.assertNotIn("None", total["message"])
        self.assertTrue(any("EI67" in w[3] for w in self.data.query({})["audit"]["warnings"]))

    def test_month_after_close_is_named_and_not_zero(self):
        q = self.data.query({"filters": {"month": [*MONTHS, 11]}})
        self.assertTrue(any("Kapanıştan sonraki ay seçili: Kasım" in m for m in q["messages"]))
        self.assertIsNone(q["priority"]["netDepartments"])
        self.assertEqual(q["priority"]["rows"], [])
        self.assertGreater(q["priority"]["incomplete"], 0)


class WrongCellTests(Base):
    CELLS = {"EI60": -76, "EI64": 0, "FI65": lambda v: v * 10}
    CONTROL = {"CG29": lambda v: v + 500000}

    def cell(self, address):
        return next((i for i in self.issues() if i["cell"] == address), None)

    def test_negative_headcount_and_zero_transactions_have_addresses(self):
        self.assertIn("Adet negatif: -76", self.cell("EI60")["message"])
        self.assertIn("işlem adedi 0", self.cell("EI64")["message"])
        self.assertEqual(self.data.query({})["unit"]["excluded"], [["Giriş", "İşlem adedi eksik ya da 0"]])

    def test_budget_line_that_breaks_the_sheet_total_is_reported(self):
        self.assertIn("Bütçe · Fark TL: -48.983.019,57", self.cell("FI92")["message"])

    def test_control_difference_points_to_its_own_cell(self):
        row = self.cell("CG29")
        self.assertEqual((row["department"], row["period"]), ("Sayım", "2026-10"))
        self.assertIn("Fark TL: -500.000,00", row["message"])

    def test_findings_follow_the_department_filter(self):
        self.assertEqual(self.issues({"filters": {"department": ["Kalite"]}}), [])


class RevenueTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.data = Dataset(ROOT / "ornek/Ayarlar.xlsx", (2026, 10))

    def changed(self, value):
        d = copy.copy(self.data)
        d.findings, d.revenue = [], {**self.data.revenue, (2026, 10): value}
        d._check_revenue()
        return d

    def test_clean_sample_has_no_findings(self):
        self.assertEqual(self.data.findings, [])

    def test_empty_closing_revenue_names_the_cell(self):
        d = self.changed(None)
        self.assertEqual([(f["sheet"], f["cell"]) for f in d.findings], [("Kontrol", "CG19")])
        self.assertIn("2026-10 (Kontrol!CG19)", d.query({})["departments"]["opexReason"])

    def test_unit_error_in_revenue_is_flagged(self):
        self.assertIn("10 kattan", self.changed(Decimal("2.057")).findings[0]["message"])

    def test_first_year_gives_the_real_reason(self):
        reason = self.data.query({"filters": {"year": [2020]}})["departments"]["opexReason"]
        self.assertIn("2019", reason)
        self.assertNotIn("ciro", reason)

    def test_headcount_average_and_filled_budget_source(self):
        s = self.data.query({})["staff"]
        self.assertEqual(s[0]["averages"][0]["actual"], s[0]["totals"][0]["actual"] / 10)
        self.assertIsNone(s[0]["budgetFilled"])
        for row in s[2:]:
            self.assertEqual(row["budgetFilled"], {"source": "Personel 2", "departments": 12})


class MissingFileReportTests(Base):
    DROP = (FILE4,)

    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.out = tempfile.TemporaryDirectory()
        paths = [Path(p) for p in jobs.report(cls.data, 2026, MONTHS, cls.out.name)["files"]]
        cls.general = load_workbook(paths[0])
        cls.shipping = load_workbook(next(p for p in paths if "Mudurluk_03" in p.name))

    @classmethod
    def tearDownClass(cls):
        cls.general.close()
        cls.shipping.close()
        cls.out.cleanup()
        super().tearDownClass()

    def test_pano_and_panel_name_missing_departments(self):
        for sheet, cell in (("Pano", "A3"), ("Gider Seçim Paneli", "A9"), ("Yönetici Özeti", "A3")):
            self.assertIn("Kapanış kaynağı eksik · Toplama, Paketleme, Yükleme", self.general[sheet][cell].value)

    def test_missing_departments_are_blank_rows_that_block_totals(self):
        rows = [r for r in self.general["_Pano Veri"].iter_rows(min_row=2, values_only=True) if r[1] in MISSING]
        self.assertEqual(len(rows), 3 * 26 * 10)
        self.assertTrue(all(r[7] is None and r[8] is None for r in rows))
        # Boş hücre sayısı > 0 ise toplam yazılmaz
        self.assertIn("$H$3121,\"=\")>0),\"\",SUMIFS(", self.general["Pano"]["E4"].value)
        raw = self.general["_Panel Kaynak"]
        self.assertEqual(sum(1 for r in raw.iter_rows(min_row=2, max_col=3, values_only=True) if r[2] is None), 3 * 26 * 82)

    def test_division_without_source_says_no_data_instead_of_zero(self):
        sheet = self.shipping["Yönetici Özeti"]
        values = {r[0]: r[3] for r in sheet.iter_rows(min_row=26, max_col=4, values_only=True)}
        for label in ("Yön", "Önemli sapma", "Üst üste aleyhte giden kalem", "Bütçe değişimi (önceki aya göre)"):
            self.assertEqual(values[label], "Veri yok", label)
        self.assertIn("Kapanış kaynağı eksik", self.shipping["Önemli Sapmalar"]["A2"].value)

    def test_warning_count_rises_when_a_file_is_missing(self):
        self.assertGreater(self.warning_count(self.general), 0)
        self.assertGreater(self.warning_count(self.shipping), 0)

    def warning_count(self, book):
        return next(r[3] for r in book["Yönetici Özeti"].iter_rows(values_only=True) if r[0] == "Uyarı sayısı")


class CompleteReportTests(unittest.TestCase):
    """Temiz örnek rapor: bilgi notları uyarı sayılmaz, tutar sütunları ### göstermez, filtre hatası bildirilir."""

    @classmethod
    def setUpClass(cls):
        cls.data = Dataset(ROOT / "ornek/Ayarlar.xlsx", (2026, 10))
        cls.tmp = tempfile.TemporaryDirectory()
        cls.texts = {
            ("Yerleştirme", 1): {"note": "Vardiya artışı", "stale": False},
            ("Stok Yönetimi", 1): {"note": "Eski dönem", "status": "pending", "previousClosing": "2026-09", "previousMonths": "aylar:09"},
            ("Giriş", 1): {"note": "", "stale": True, "staleNote": "Bütçe değişmeden önce yazıldı"},
        }
        cls.paths = [Path(p) for p in jobs.report(cls.data, 2026, MONTHS, cls.tmp.name, cls.texts)["files"]]
        cls.general = load_workbook(cls.paths[0])
        cls.inbound = load_workbook(cls.paths[1])
        cls.storage = load_workbook(cls.paths[2])

    @classmethod
    def tearDownClass(cls):
        for book in (cls.general, cls.inbound, cls.storage):
            book.close()
        cls.tmp.cleanup()

    def test_revision_gap_is_a_note_not_a_warning(self):
        count = next(r[3] for r in self.general["Yönetici Özeti"].iter_rows(values_only=True) if r[0] == "Uyarı sayısı")
        self.assertEqual(count, 0)
        notes = [
            r for r in self.general["Kontrol ve Revizyon"].iter_rows(values_only=True)
            if str(r[3]).startswith(butce.REVISION_GAP)
        ]
        self.assertEqual(len(notes), 96)  # satırlar listede kalır (Power Query ile aynı), sayıya girmez

    def test_change_sheet_headers_say_which_file(self):
        sheet = self.general["Bütçe Değişimi"]
        self.assertEqual((sheet["P4"].value, sheet["Q4"].value), ("Önceki ay dosyasındaki yıllık bütçe", "Kapanış dosyasındaki yıllık bütçe"))
        self.assertEqual(sheet["Y4"].value, "Değişen ay sayısı")

    def test_money_columns_are_wide_enough(self):
        for name, columns in (("Bütçe - Bölüm", "CNQ"), ("Bütçe - Müdürlük", "CNQ"), ("Bütçe - Direktörlük", "BMP"),
                              ("Trend", "CN"), ("Bütçe Değişimi", ["C", "Q", "Z", "AC", "AN"])):
            for column in columns:
                self.assertGreaterEqual(self.general[name].column_dimensions[column].width, 16, f"{name}!{column}")

    def test_pano_filters_reject_free_text_and_report_mismatch(self):
        pano = self.general["Pano"]
        rules = {str(r.sqref): r for r in pano.data_validations.dataValidation}
        self.assertTrue(all(rules[c].showErrorMessage for c in ("B4", "B5", "B6")))
        self.assertIn("Filtre seçimleri eşleşmiyor", pano["A7"].value)
        self.assertIsNone(pano["A3"].value)

    def test_tagged_comment_is_not_counted_as_explained(self):
        formula = next(
            r[10] for r in self.storage["Önemli Sapmalar"].iter_rows(min_row=2, values_only=True) if str(r[10]).startswith("=IF")
        )
        self.assertIn('"[Kontrol bekliyor","Kontrol bekliyor"', formula)
        self.assertIn('"[Tutar değişti","Yeniden doğrulanmalı"', formula)

    def test_directorate_status_follows_the_comments_in_the_file(self):
        status = {(r[1], r[2]): r[10] for r in self.general["Önemli Sapmalar"].iter_rows(min_row=2, values_only=True)}
        self.assertEqual(status["Yerleştirme", 1], "Açıklandı")
        self.assertIn("Müdürlük dosyalarında açıklanır", status.values())
        if ("Stok Yönetimi", 1) in status:
            self.assertEqual(status["Stok Yönetimi", 1], "Kontrol bekliyor")

    def test_comment_with_changed_amount_stays_in_the_report_tagged(self):
        _, _, columns, items = butce.explanation_layout(self.inbound, "Müdürlük")
        row = next(r for (code, _, _), r in items.items() if code == 1)
        text = self.inbound["Giderler"].cell(row, columns["Giriş"] + 4).value
        self.assertTrue(text.startswith("[Tutar değişti"))
        self.assertIn("Bütçe değişmeden önce yazıldı", text)
        audit = [r for r in self.inbound["Açıklama Durumu"].iter_rows(min_row=2, values_only=True)]
        self.assertEqual([(r[0], r[3]) for r in audit], [("Giriş", "Yeniden doğrulanmalı")])

    def test_merge_keeps_group_and_total_comments(self):
        target = Path(self.tmp.name) / "birlestir"
        target.mkdir()
        managers = []
        for path in self.paths[1:]:
            managers.append(shutil.copy(path, target / path.name))
        # Etiketli metin birleştirmede etiketiyle kalır; burada yeni yazılan satırlar denenir
        book = load_workbook(managers[-1])
        sheet = book["Giderler"]
        sheet["H6"], sheet["H7"], sheet[f"H{sheet.max_row}"] = "Grup satırı", "Kalem satırı", "Toplam satırı"
        group = sheet["A6"].value
        book.save(managers[-1])
        book.close()
        result = jobs.merge(self.paths[0], managers, target)
        self.assertIn("2 grup/toplam satırı açıklaması", result["message"])
        merged = load_workbook(result["files"][0])
        rows = {(r[0], r[2]): r[3] for r in merged["Alt Gider Açıklamaları"].iter_rows(min_row=2, values_only=True)}
        status = {(r[1], r[2]): r[10] for r in merged["Önemli Sapmalar"].iter_rows(min_row=2, values_only=True)}
        merged.close()
        self.assertIn("Grup satırı", rows[group, "Grup toplamı"])
        self.assertIn("Toplam satırı", rows["TOPLAM", "Tüm giderler"])
        self.assertEqual(status["Yerleştirme", 1], "Açıklandı")
        self.assertIn("Açıklama yok", status.values())


class NoteTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.data = Dataset(ROOT / "ornek/Ayarlar.xlsx", (2026, 10))
        cls.path = ROOT / "ornek/aciklama/Aciklama_Ornek_Mudurluk_02.xlsx"

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.notes = Notes(Path(self.tmp.name) / "notlar.sqlite3")

    def tearDown(self):
        self.tmp.cleanup()

    def text(self):
        return self.notes.list(self.data, MONTHS)["Yerleştirme", 1]["note"]

    def test_import_keeps_typed_comment_unless_asked(self):
        self.notes.save(self.data, MONTHS, [{"department": "Yerleştirme", "code": 1, "note": "BENIM YORUMUM"}])
        report = {}
        self.assertEqual(self.notes.import_files(self.data, MONTHS, [self.path], report=report), 5)
        self.assertEqual(self.text(), "BENIM YORUMUM")
        self.assertEqual(report["kept"], [["Yerleştirme", "Ücret giderleri"]])
        self.assertEqual(self.notes.import_files(self.data, MONTHS, [self.path], overwrite=True, report=report), 6)
        self.assertNotEqual(self.text(), "BENIM YORUMUM")
        self.assertEqual(report["replaced"], [["Yerleştirme", "Ücret giderleri"]])

    def test_changed_amount_is_shown_in_bulk_review_and_line_detail(self):
        self.notes.save(self.data, MONTHS, [{"department": "Giriş", "code": 1, "note": "Bütçe 70 iken yazıldı"}])
        self.assertFalse(self.notes.review.rows(self.data, MONTHS)[0]["dataChanged"])
        d = copy.deepcopy(self.data)
        actual, budget = d.records["Giriş", 2026, 10]["items"][1]
        d.records["Giriş", 2026, 10]["items"][1] = (actual, budget + 2000000)
        row = self.notes.review.rows(d, MONTHS)[0]
        self.assertTrue(row["dataChanged"])
        self.assertEqual(row["budget"] - row["oldBudget"], 2000000)
        notes = self.notes.list(d, MONTHS)
        self.assertEqual(notes["Giriş", 1]["staleNote"], "Bütçe 70 iken yazıldı")
        line = kalem.detail(d, {}, 1, "Giriş", notes)["departments"][0]
        self.assertTrue(line["noteStale"])
        self.assertEqual(line["staleNote"], "Bütçe 70 iken yazıldı")


class RefreshTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.folder = Path(self.tmp.name)

    def tearDown(self):
        self.tmp.cleanup()

    def test_trace_opens_right_after_saving_locations(self):
        settings = sample(self.folder)
        preview = configuration.preview(settings)
        data, _ = configuration.update_locations(
            str(settings), preview["settings"], preview["fingerprint"], preview["locations"], [2026, 10], Dataset
        )
        self.assertEqual(workspace.inventory(data), data.fingerprint)
        self.assertTrue(workspace.trace(data, {}, "Giriş", 1)["rows"])
        with settings.open("ab") as handle:  # gerçek değişiklik yine yakalanır
            handle.write(b"x")
        with self.assertRaisesRegex(ValueError, "değişmiş"):
            workspace.trace(data, {}, "Giriş", 1)

    def test_unreadable_file_is_named_and_others_are_read(self):
        settings = sample(self.folder)
        bad = self.folder / "maliyet" / "Ekim 2026 - Dosya 6.xlsx"
        bad.write_text("Excel değil", encoding="utf-8")
        data = Dataset(settings, (2026, 10))
        self.assertEqual(len(data.sources), 12)
        self.assertTrue(any(w[2] == bad.name and bad.name in w[3] for w in data.warnings))
        (self.folder / "Kontrol.xlsx").write_text("a;b", encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "Dosya okunamadı: Kontrol.xlsx"):
            Dataset(settings, (2026, 10))

    def test_load_and_report_results_state_missing_departments(self):
        source = self.folder / "kaynak"
        source.mkdir()
        settings = sample(source, drop=(FILE4,))
        app = Application(settings, (2026, 10), self.folder / "durum")
        self.addCleanup(app.executor.shutdown, wait=True)
        result = app.load_result("Kaynaklar yenilendi.")
        self.assertEqual(result["details"], ["9/12 bölüm okundu.", "Kapanış kaynağı eksik bölüm: " + ", ".join(MISSING)])
        self.assertEqual(result["issues"], 33)
        app.start_job("report", {"year": 2026, "months": [10], "output": str(self.folder / "cikti")})
        app.executor.shutdown(wait=True)
        self.assertEqual(app.job["state"], "done", app.job.get("error"))
        self.assertEqual(app.job["result"]["message"], "5 rapor oluşturuldu.")
        self.assertEqual(app.job["result"]["issues"], 6)  # 3 eksik kaynak + Ekim'de 3 eksik dip toplam


if __name__ == "__main__":
    unittest.main()
