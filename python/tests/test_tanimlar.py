"""Tanımlar: düzeni farklı bir şirket, ayar dosyası Excel'de açılmadan tanıtılır; toplamlar kaynak dosyadan bağımsız hesapla aynı çıkar."""
import json, shutil, tempfile, threading, time, unittest, urllib.request
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook

import butce, configuration, jobs, tanimlar, tanitma
from app import Application, Server
from model import Dataset

BASE = Path(__file__).resolve().parents[1]
REGIONS = {"Gebze Depo": "Marmara", "Esenyurt Depo": "Marmara", "Ankara Depo": "Anadolu", "İzmir Depo": "Ege",
           "Nakliye": "Marmara", "Genel Merkez": "Merkez"}


def cell_total(path, sheets, first, rows):
    """Kaynaktan doğrudan toplam (programın okuyucusu kullanılmaz): first sütunundan başlayan 10 ay."""
    book = load_workbook(path, data_only=True)
    return sum(Decimal(str(book[s].cell(r, first + i).value)) for s in sheets for r in rows for i in range(10))


class TanimlarTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.folder = self.root / "dosyalar"
        shutil.copytree(BASE / "ornek" / "ikinci_sirket", self.folder)
        self.file = self.folder / "Butce Takip.xlsx"
        self.settings = self.root / "Ayarlar.xlsx"

    def company(self, **levels):
        value = tanitma.blank(tanitma.scan(self.folder), self.settings)
        value["levels"]["manager"]["ad"] = "Bölge"
        for key, (name, is_open) in levels.items():
            value["levels"][key] = {"ad": name, "acik": is_open}
        value["departments"] = [{"name": a, "manager": b, "director": "Merkez", "location": b} for a, b in REGIONS.items()]
        return value

    def old(self):
        shutil.copytree(BASE / "ornek", self.root / "eski")
        return Dataset(self.root / "eski" / "Ayarlar.xlsx", (2026, 10))

    def test_yeni_sirket_toplamlari_kaynakla_ayni(self):
        value = self.company()
        self.assertEqual({s["title"]: s["role"] for s in value["sheets"]},
                         {"Özet": "ignore", "Ciro": "control", **dict.fromkeys(REGIONS, "cost")})
        self.assertEqual((value["closing"], value["unnamed"], value["conflicts"]), ([2026, 10], ["Butce Takip.xlsx"], []))
        before = self.file.read_bytes()
        result = tanitma.check(value, Dataset)
        self.assertFalse(self.settings.exists())  # kontrol hiçbir şey yazmaz
        self.assertEqual(result["actual"], cell_total(self.file, REGIONS, 15, range(5, 19)))
        self.assertEqual(result["budget"], cell_total(self.file, REGIONS, 26, range(5, 19)))
        self.assertEqual(result["actual"], cell_total(self.file, REGIONS, 15, [19]))  # dosyanın kendi "Toplam" satırı
        self.assertEqual(result["revenue"], cell_total(self.file, ["Ciro"], 14, [4]))
        data, backup = tanitma.save(value, Dataset)
        self.assertIsNone(backup)
        self.assertEqual(self.file.read_bytes(), before)
        meta = data.meta()
        self.assertEqual(meta["levels"]["manager"]["ad"], "Bölge")
        self.assertEqual(sorted(meta["options"]["manager"]), ["Anadolu", "Ege", "Marmara", "Merkez"])
        self.assertFalse(meta["levels"]["director"]["acik"])
        self.assertEqual(meta["features"], {"count": False, "staff": False, "revenue": True, "unit": False, "controls": False})
        data.query({"managers": ["Ege"]})

    def test_raporda_sirketin_seviye_adi_gecer(self):
        data, _ = tanitma.save(self.company(), Dataset)
        for lang, absent in (("tr", ("üdürlü", "irektörlü")), ("en", ("ivision", "irectorate"))):
            files = [Path(f) for f in jobs.report(data, 2026, [9, 10], self.root / lang, lang=lang)["files"]]
            self.assertTrue(any(f.name.startswith("Bolge_") and "Marmara" in f.name for f in files), files)
            for path in files:
                book = load_workbook(path)
                for sheet in book:
                    if sheet.title == "_Rapor Kimliği":
                        continue
                    texts = [sheet.title, *(str(c.value) for r in sheet.iter_rows() for c in r if c.value is not None)]
                    self.assertEqual([t for t in texts if any(a in t for a in absent)], [], (path.name, sheet.title))

    def test_tum_seviyeler_kapali_ve_dort_seviye_acik(self):
        data, _ = tanitma.save(self.company(manager=("", False)), Dataset)
        self.assertEqual([k for k, v in data.meta()["levels"].items() if v["acik"]], [])
        jobs.report(data, 2026, [10], self.root / "kapali")
        self.settings = self.root / "Ayarlar2.xlsx"
        data, _ = tanitma.save(self.company(director=("Ülke", True), location=("Şehir", True)), Dataset)
        self.assertEqual(data.meta()["options"]["director"], ["Merkez"])
        self.assertEqual(data.meta()["levels"]["location"]["ad"], "Şehir")

    def test_ayni_ad_giderleri_birlestirir(self):
        value = self.company()
        value["items"][1]["name"] = value["items"][0]["name"]
        data, _ = tanitma.save(value, Dataset)
        self.assertEqual(data.aggregate(data.departments, [2026], list(range(1, 11))),
                         cell_total(self.file, REGIONS, 15, range(5, 19)))
        self.assertEqual(len(set(data.config["gider_eslestirme"][c][1] for c in (1, 2))), 1)

    def test_yeni_ay_icin_yalniz_dosya_konur(self):
        old = self.file.rename(self.folder / "Butce Eylül 2026.xlsx")
        value = self.company()
        self.assertEqual((value["unnamed"], value["closing"]), ([], [2026, 9]))
        tanitma.save(value, Dataset)
        new = self.folder / "Butce Ekim 2026.xlsx"
        shutil.copy(old, new)
        data = Dataset(self.settings, (2026, 10))
        self.assertEqual(Path(data.config["kontrol_dosyasi"]).name, new.name)
        self.assertEqual(data.aggregate(data.departments, [2026], list(range(1, 11))),
                         cell_total(new, REGIONS, 15, range(5, 19)))

    def test_var_olan_dosyanin_ustune_yazilmaz(self):
        self.settings.write_bytes(b"baska")
        with self.assertRaisesRegex(ValueError, "üzerine yazılmadı"):
            tanitma.save(self.company(), Dataset)
        self.assertEqual(self.settings.read_bytes(), b"baska")
        self.settings = self.folder / "Ayarlar.xlsx"
        with self.assertRaisesRegex(ValueError, "maliyet klasörünün dışına"):
            tanitma.save(self.company(), Dataset)

    def test_eksik_ve_celiskili_bilgi(self):
        value = self.company()
        value["departments"][0]["manager"] = ""
        with self.assertRaises(ValueError):
            tanitma.check(value, Dataset)
        with self.assertRaisesRegex(ValueError, "adı aynı olamaz"):
            tanitma.check(self.company(location=("Bölge", True)), Dataset)
        with self.assertRaisesRegex(ValueError, "klasörünü seçin"):
            tanitma.scan("")
        book = load_workbook(self.file)
        s = book["Ankara Depo"]
        s["B5"].value, s["B6"].value = s["B6"].value, s["B5"].value
        book.save(self.file)
        self.assertTrue(tanitma.scan(self.folder)["conflicts"])

    def test_eski_ayar_degismeden_kaydedilirse_sonuc_aynidir(self):
        data = self.old()
        before = json.dumps(data.query({}), default=str, sort_keys=True, ensure_ascii=False)
        saved, backup = tanitma.save(tanitma.state(data), Dataset)
        self.assertTrue(Path(backup).is_file())
        self.assertEqual(json.dumps(saved.query({}), default=str, sort_keys=True, ensure_ascii=False), before)
        self.assertEqual(configuration.preview(saved.settings)["fixed"], [])

    def test_ayar_bu_arada_degistiyse_yazilmaz(self):
        data = self.old()
        value = tanitma.state(data)
        book = load_workbook(data.settings)
        book["Ortak Sayfalar"]["A40"] = "Başka"
        book.save(data.settings)
        changed = data.settings.read_bytes()
        with self.assertRaisesRegex(ValueError, "siz düzenlerken değişti"):
            tanitma.save(value, Dataset)
        self.assertEqual(data.settings.read_bytes(), changed)

    def test_yalniz_mudurluk_adi_degisince_mudurluk_alti_bolunmez(self):
        config = {"tanimlar": tanimlar.defaults()}
        self.assertEqual(tanimlar.renames(config), {})
        config["tanimlar"]["seviyeler"]["mudurluk"]["ad"] = "Bölge"
        names = tanimlar.renames(config)
        self.assertEqual(tanimlar.rename_text("Müdürlük altı · Müdürlük toplamı · müdürlük", names),
                         "Müdürlük altı · Bölge toplamı · bölge")

    def test_web_akisi(self):
        (self.root / "durum").mkdir()
        app = Application(self.old().settings, (2026, 10), self.root / "durum")
        server = Server(("127.0.0.1", 0), app)
        threading.Thread(target=server.serve_forever, daemon=True).start()
        self.addCleanup(server.server_close)
        self.addCleanup(server.shutdown)

        def post(path, body):
            request = urllib.request.Request(
                server.origin + "/api/" + path, json.dumps(body).encode(),
                {"Content-Type": "application/json", "Cookie": "butce_session=" + app.token})
            return json.loads(urllib.request.urlopen(request, timeout=60).read())

        value = post("define-scan", {"sample": True})
        self.assertEqual(Path(value["settings"]).parent.name, "ikinci_sirket")
        value["levels"]["manager"]["ad"] = "Bölge"
        value["departments"] = [{"name": a, "manager": b} for a, b in REGIONS.items()]
        self.assertEqual(len(post("define-check", value)["departments"]), 6)
        post("job", {"kind": "define", "args": value})
        for _ in range(200):
            job = app.job
            if job["state"] != "running":
                break
            time.sleep(0.1)
        self.assertEqual(job["state"], "done", job.get("error"))
        self.assertEqual(app.data.meta()["levels"]["manager"]["ad"], "Bölge")


if __name__ == "__main__":
    unittest.main()
