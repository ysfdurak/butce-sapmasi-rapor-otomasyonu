"""İngilizce kullanım uçtan uca: ayar dosyası, kaynaklar, rapor ve ekran. Aynı sayılar çıkmalı, Türkçe metin kalmamalı.

23 Aralık 2026'da İngilizce raporların başlıkları İngilizce, bölüm ve gider adları Türkçeydi; ayar dosyasının
İngilizcesi hiç yoktu. Denetimler yalnız başlık sözlüğüne ve sayılara bakıyordu.
"""
import json
import re
import shutil
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT), str(ROOT.parent / "tools")]
from bootstrap import dependencies  # noqa: E402

dependencies()
from openpyxl import load_workbook  # noqa: E402

import app  # noqa: E402
import ayar_dili  # noqa: E402
import butce  # noqa: E402
import configuration  # noqa: E402
import jobs  # noqa: E402
import ornek_en  # noqa: E402
import rapor_dili  # noqa: E402
from model import Dataset  # noqa: E402

TR = ROOT / "ornek" / "Ayarlar.xlsx"
EN = ROOT / "ornek_en" / "Settings.xlsx"
MONTHS = list(range(1, 11))
LETTERS = re.compile(r"[çğışöüÇĞİŞÖÜ]")
# Türkçe harfi olmayan sözcükler de yakalansın ("Toplama", "Depolama", "Fazla Mesai").
WORDS = {t for t, e in {**ornek_en.NAMES, **ornek_en.TEXTS, **rapor_dili.LABELS, **rapor_dili.MONTHS}.items()
         if t != e and len(t) > 1} - {e for e in [*ornek_en.NAMES.values(), *rapor_dili.LABELS.values()]}


def leftovers(book, skip=()):
    """Görünen sayfalarda Türkçe kalan metinler: sayfa adı, hücre, formül içindeki metin, grafik başlığı, açılır liste."""
    found = []

    def look(where, text):
        if isinstance(text, str) and (LETTERS.search(text) or text.strip() in WORDS):
            found.append((where, text[:90]))

    for ws in book.worksheets:
        if ws.sheet_state != "visible" or ws.title in skip:
            continue
        look(ws.title, ws.title)
        for row in ws.iter_rows():
            for c in row:
                formula = getattr(c.value, "text", c.value)  # dizi formülü nesnedir
                if isinstance(formula, str) and formula.startswith("="):
                    for part in re.findall(r'"((?:[^"]|"")*)"', formula):
                        look(f"{ws.title}!{c.coordinate}", part)
                else:
                    look(f"{ws.title}!{c.coordinate}", c.value)
                look(f"{ws.title}!{c.coordinate} biçim", c.number_format)
                if c.comment:
                    look(f"{ws.title}!{c.coordinate} not", c.comment.text)
        for dv in ws.data_validations.dataValidation:
            for text in (dv.prompt, dv.promptTitle, dv.error, dv.errorTitle):
                look(f"{ws.title} doğrulama", text)
            if dv.type == "list" and (dv.formula1 or "").startswith('"'):
                for text in dv.formula1.strip('"').split(","):
                    look(f"{ws.title} liste", text)
        for chart in ws._charts:
            for t in (chart.title, getattr(getattr(chart, "x_axis", None), "title", None), getattr(getattr(chart, "y_axis", None), "title", None)):
                for p in getattr(getattr(getattr(t, "tx", None), "rich", None), "p", None) or []:
                    for r in p.r or []:
                        look(f"{ws.title} grafik", r.t)
    return found


class EnglishEndToEnd(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.temp = TemporaryDirectory()
        cls.addClassCleanup(cls.temp.cleanup)
        folder = Path(cls.temp.name)
        cls.data = {"tr": Dataset(TR, (2026, 10)), "en": Dataset(EN, (2026, 10))}
        cls.files = {lang: [Path(p) for p in jobs.report(d, 2026, MONTHS, folder / lang, lang=lang)["files"]]
                     for lang, d in cls.data.items()}

    def test_sample_set_is_current(self):
        for part in (ROOT, ROOT.parent / "makro"):
            with self.subTest(part.name), TemporaryDirectory() as tmp:
                ornek_en.build(part / "ornek", Path(tmp))
                self.assertEqual(ornek_en.contents(Path(tmp)), ornek_en.contents(part / "ornek_en"))

    def test_sample_files_have_no_turkish(self):
        for part in (ROOT, ROOT.parent / "makro"):
            for path in (part / "ornek_en").rglob("*.xlsx"):
                with self.subTest(path.name):
                    self.assertIsNone(LETTERS.search(path.name))
                    self.assertEqual(leftovers(load_workbook(path)), [])

    def test_reports_have_no_turkish(self):
        self.assertEqual(len(self.files["en"]), 5)
        for path in self.files["en"]:
            with self.subTest(path.name):
                self.assertNotRegex(path.name, r"Mudurluk|Direktorluk|Aylar|Genel")
                self.assertEqual(leftovers(load_workbook(path)), [])

    def test_reports_have_the_same_numbers(self):
        for a, b in zip(self.files["tr"], self.files["en"]):
            with self.subTest(b.name):
                ta, tb = load_workbook(a), load_workbook(b)
                self.assertEqual(len(ta.sheetnames), len(tb.sheetnames))
                for wa, wb in zip(ta.worksheets, tb.worksheets):
                    if wa.title in ("Girdi Kaydı", rapor_dili.INTERNAL):  # dosya boyutu ve zamanı; makine sayfası
                        continue
                    numbers = [[c.value if isinstance(c.value, (int, float)) else None for c in row] for ws in (wa, wb) for row in ws.iter_rows()]
                    half = len(numbers) // 2
                    self.assertEqual(numbers[:half], numbers[half:], wa.title)

    def test_pending_note_tags_are_english_and_read_back(self):
        text = "[Kontrol bekliyor — önceki dönemden] 2026-09 | aylar:01,02\nOvertime rose."
        english = rapor_dili.tr(text)
        self.assertEqual(english, "[Awaiting review — from the previous period] 2026-09 | months:01,02\nOvertime rose.")
        self.assertEqual(rapor_dili._tags(english, back=True), text)

    def test_warnings_and_meta_match(self):
        a, b = self.data["tr"], self.data["en"]
        self.assertEqual(len(a.warnings), len(b.warnings))
        self.assertEqual(len(a.departments), len(b.departments))
        self.assertTrue(b.config["ingilizce"])
        self.assertFalse(a.config["ingilizce"])

    def test_locations_are_found_without_position_settings(self):
        with TemporaryDirectory() as tmp:
            folder = Path(tmp) / "en"
            shutil.copytree(EN.parent, folder)
            book = load_workbook(folder / EN.name)
            sheet = book["File and Location Settings"]
            keep = {"cost_folder", "control_file", "index_file", "sheet", "tolerance"}
            rows = [[c.value for c in r] for r in sheet.iter_rows(min_row=5, max_col=4) if r[1].value in keep]
            sheet.delete_rows(5, sheet.max_row)
            for r, row in enumerate(rows, 5):
                for c, v in enumerate(row, 1):
                    sheet.cell(r, c, v)
            book.save(folder / EN.name)
            data = Dataset(folder / EN.name, (2026, 10))
            self.assertEqual(data.aggregate(data.departments, [2026], MONTHS),
                             self.data["en"].aggregate(self.data["en"].departments, [2026], MONTHS))
            self.assertEqual(len(data.config["otomatik_konum"]), 3)

    def test_saving_locations_keeps_the_english_file(self):
        with TemporaryDirectory() as tmp:
            folder = Path(tmp) / "en"
            shutil.copytree(EN.parent, folder)
            path = folder / EN.name
            places = configuration.preview(path)["locations"]
            configuration.update_locations(path, path, configuration.digest(path), places, [2026, 10], Dataset)
            book = load_workbook(path)
            self.assertIn("File and Location Settings", book.sheetnames)
            self.assertEqual([c.value for c in book["File and Location Settings"][5]][:3], ["Files", "cost_folder", places["costFolder"]])
            Dataset(path, (2026, 10))

    def test_english_source_numbers_typed_as_text(self):
        self.assertEqual(butce.text_number("1,234", True), 1234)
        self.assertEqual(str(butce.text_number("(1,234.50)", True)), "-1234.50")
        self.assertIsNone(butce.text_number("1.234,56", True))
        self.assertEqual(str(butce.text_number("1.234,56")), "1234.56")

    def test_interface_language_opens_its_sample(self):
        with TemporaryDirectory() as tmp:
            application = app.Application(state_dir=Path(tmp))
            self.assertEqual(Path(application.data.settings), TR)
            application.match_sample("en")
            self.assertEqual(Path(application.data.settings).resolve(), EN.resolve())
            application.match_sample("tr")
            self.assertEqual(Path(application.data.settings).resolve(), TR.resolve())
            own = Path(tmp) / "own"
            shutil.copytree(EN.parent, own)
            application._open(own / EN.name, None, {})
            application.match_sample("tr")  # kullanıcının dosyası dil değişince değişmez
            self.assertTrue(Path(application.data.settings).samefile(own / EN.name))

    def test_aliases_are_unambiguous(self):
        for table in (ayar_dili.SHEETS, ayar_dili.AREAS, ayar_dili.CODES, ayar_dili.VALUES):
            self.assertEqual(len({ayar_dili.plain(v) for v in table.values()}), len(table))
        self.assertEqual(ayar_dili.label("DEPARTMENT COST INDEX"), "bölüm gider endeksi")
        self.assertEqual([butce.month(m) for m in ("January", "Mar", "may", "DEC")], [1, 3, 5, 12])


class TranslationsPointToEnglishSettings(unittest.TestCase):
    """İngilizce ileti, İngilizce ayar dosyasındaki adı söyler ("Report / comparison_budget"), Türkçesini değil."""

    def test_no_turkish_names_in_english_messages(self):
        web = (ROOT / "web" / "i18n-en.js").read_text(encoding="utf-8")
        texts = [json.loads(f'"{m}"') for m in re.findall(r'^\s*"(?:[^"\\]|\\.)*":\s*"((?:[^"\\]|\\.)*)"', web, re.M)]
        lines = (ROOT.parent / "makro" / "dil" / "arayuz_en.tsv").read_text(encoding="utf-8").splitlines()
        texts += [line.split("\t")[1] for line in lines if "\t" in line and not line.startswith("#")]
        self.assertGreater(len(texts), 1000)
        codes = [t for t, e in ayar_dili.CODES.items() if t != e]
        bad = [t for t in texts if LETTERS.search(t.replace("Türkçe", "")) or any(re.search(rf"\b{c}\b", t) for c in codes)]
        self.assertEqual(bad, [])


class SameVocabularyEverywhere(unittest.TestCase):
    """Ayar dosyasının İngilizce adları üç sürümde aynı olmalı: python/ayar_dili.py, makro (AyarSozlugu), Power Query."""

    def pairs(self, text, name):
        line = re.search(rf"^    {name} = \{{(.*)\}},$", text, re.M)[1]
        return dict(re.findall(r'\{"([^"]*)", "([^"]*)"\}', line))

    def test_power_query_lists(self):
        text = (ROOT.parent / "powerquery" / "Butce_Veri.pq").read_text(encoding="utf-8")
        for name, table in (("SayfaIng", ayar_dili.SHEETS), ("AlanIng", ayar_dili.AREAS), ("KodIng", ayar_dili.CODES),
                            ("BaslikIng", ayar_dili.HEADERS), ("DegerIng", ayar_dili.VALUES)):
            self.assertEqual(self.pairs(text, name), {en: tr for tr, en in table.items()}, name)
        self.assertEqual(self.pairs(text, "IsaretIng"), ayar_dili.LABELS)
        self.assertIn("AyIng = {" + ", ".join(f'"{m.lower()}"' for m in ayar_dili.MONTHS) + "}", text)

    def test_english_queries_are_current(self):
        import pq_sozluk

        for tr, en in pq_sozluk.FILES.items():
            text = (ROOT.parent / "powerquery" / en).read_text(encoding="utf-8")
            self.assertEqual(text, pq_sozluk.build(tr), f"python tools/pq_sozluk.py ({en})")
            comments = [x for x in text.splitlines() if "//" in x]
            self.assertFalse([x for x in comments if LETTERS.search(x.split("//", 1)[1])], en)

    def test_macro_dictionary(self):
        import vba_araclari

        module = (ROOT.parent / "makro" / "vba" / "MakroDilSozluk.bas").read_text(encoding="utf-8")
        settings, _ = vba_araclari.settings_entries()
        for k, v in settings.items():
            self.assertIn(f"d({vba_araclari.vba_literal(k)}) = {vba_araclari.vba_literal(v)}", module)

    def test_names_in_the_samples_are_not_dictionary_words(self):
        """Bölüm ve gider adları panelde ve raporda çevrilmemeli; dil düğmesi onları değiştirirse eşleştirme bozulur."""
        import vba_araclari

        entries, _ = vba_araclari.dictionary_entries()
        back = {}
        for tr, en in entries.items():
            back.setdefault(en, tr)
        import pq_veri

        columns = [pq_veri.COLUMNS.index(c) for c in ("Direktörlük", "Müdürlük", "Bölüm", "Ad", "Grup")]
        for path in (TR, EN):
            names = {r[c] for r in pq_veri.build(path) if r[1] in ("Bolum", "Kalem") for c in columns if r[c]}
            self.assertGreater(len(names), 30)
            self.assertEqual([t for t in names if vba_araclari.cevir(t, entries, panel=True) != t], [], path.name)
            self.assertEqual([t for t in names if vba_araclari.cevir(t, back, back=True, panel=True) != t], [], path.name)


if __name__ == "__main__":
    unittest.main()
