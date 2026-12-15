"""Kaynak dosyası önizlemesi: işaretlenen hücreler hesabın okuduğu hücrelerdir; uygulamanın kaynağı olmayan dosya açılamaz."""
import json, shutil, tempfile, threading, unittest, urllib.error, urllib.request
from decimal import Decimal
from pathlib import Path
from unittest import mock

from openpyxl import load_workbook

import butce, configuration, onizleme, workspace
from app import Application, Server
from model import Dataset

BASE = Path(__file__).resolve().parents[1]


class OnizlemeTest(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name) / "kaynak"
        shutil.copytree(BASE / "ornek", self.root)
        self.state = Path(tmp.name) / "durum"
        self.data = Dataset(self.root / "Ayarlar.xlsx", (2026, 10))

    def file(self, name):
        return next(f for f in onizleme.catalog(self.data)["files"] if f["name"] == name)

    def marked(self, preview, meaning):
        return [Decimal(str(c[2])) for _, cells in preview["rows"] for c in cells if c[3] == meaning]

    def test_liste_uygulamanin_kullandigi_dosyalardir(self):
        files = onizleme.catalog(self.data)["files"]
        self.assertEqual({f["name"] for f in files}, {f["name"] for f in self.data.fingerprint})
        self.assertTrue(all(f["status"] == "same" for f in files))
        self.assertEqual([f["role"] for f in files[:4]], ["settings", "control", "index", "cost"])
        self.assertEqual(files[3]["period"], [2026, 10])  # en yeni kapanış üstte

    def test_maliyet_isaretleri_hesapla_ayni(self):
        for name in ("Giriş", "İade Kabul"):
            items = self.data.source_snapshots[(2026, 10), name][0]
            file = self.data.source_snapshots[(2026, 10), name][3]
            p = onizleme.preview(self.data, self.file(file)["id"], name)
            # Birleştirilen kalemler toplamı değiştirmez.
            live = [v for _, a, _ in items.values() for q, v in a.items() if v is not None and q <= (2026, 10)]
            plan = [v for _, _, b in items.values() for v in b.values() if v is not None]
            self.assertEqual(sum(self.marked(p, "actual")), sum(live))
            self.assertEqual(sum(self.marked(p, "budget")), sum(plan))

    def test_kontrol_ve_endeks_isaretleri_hesapla_ayni(self):
        p = onizleme.preview(self.data, self.file("Kontrol.xlsx")["id"])
        values = list(self.data.revenue.values()) + [
            v for lines in self.data.controls.values() for line in lines for v in line.values()
        ]
        self.assertEqual(sum(self.marked(p, "actual")), sum(v for v in values if v is not None))
        self.assertEqual(sum(self.marked(p, "budget")), sum(self.data.revenue_budget.values()))
        p = onizleme.preview(self.data, self.file("Endeks_2026_10.xlsx")["id"])
        self.assertEqual(sum(self.marked(p, "actual")), sum(v for v in self.data.indices.values() if v is not None))

    def test_tek_kitapta_maliyet_ciro_ve_endeks(self):
        cost = self.root / "maliyet" / "Ekim 2026 - Dosya 1.xlsx"
        book = load_workbook(cost)
        for name, title in (("Kontrol.xlsx", "Kontrol"), ("Endeks_2026_10.xlsx", "Endeks")):
            target = book.create_sheet(title)
            for row in load_workbook(self.root / name)[title].iter_rows():
                for c in row:
                    if c.value is not None:
                        target[c.coordinate] = c.value
        book.save(cost)
        settings = load_workbook(self.root / "Ayarlar.xlsx")
        for row in settings["Dosya ve Konum Ayarları"].iter_rows(min_row=5):
            if row[1].value in ("kontrol_dosyasi", "endeks_dosyasi"):
                row[2].value = "maliyet/" + cost.name
        settings.save(self.root / "Ayarlar.xlsx")
        self.data = Dataset(self.root / "Ayarlar.xlsx", (2026, 10))
        files = onizleme.catalog(self.data)["files"]
        self.assertEqual(len(files), len({f["id"] for f in files}))
        ident = self.file(cost.name)["id"]
        for title in ("Giriş", "Kontrol", "Endeks"):
            p = onizleme.preview(self.data, ident, title)
            self.assertEqual(p["usage"], "read", title)
            self.assertGreater(p["marked"], 500, title)

    def test_kaymis_sayfada_isaretler_de_kayar(self):
        path = self.root / "maliyet" / "Ekim 2026 - Dosya 1.xlsx"
        before = onizleme.preview(self.data, self.file(path.name)["id"], "Giriş")
        book = load_workbook(path)
        book["Giriş"].insert_rows(1, 2)
        book.save(path)
        after = onizleme.preview(self.data, self.file(path.name)["id"], "Giriş")
        self.assertIsNone(after["note"])
        self.assertEqual(self.marked(after, "actual"), self.marked(before, "actual"))
        self.assertEqual(self.file(path.name)["status"], "changed")

    def test_ortak_sayfa_okunmaz_gorunur(self):
        p = onizleme.preview(self.data, self.file("Ekim 2026 - Dosya 1.xlsx")["id"], "Kapak")
        self.assertEqual((p["usage"], p["marked"]), ("ignored", 0))

    def test_sonucu_kayitli_olmayan_formul_bildirilir(self):
        path = self.root / "maliyet" / "Ekim 2026 - Dosya 1.xlsx"
        book = load_workbook(path)
        book["Giriş"]["BF65"] = "=1+1"  # openpyxl formül sonucunu kaydetmez
        book.save(path)
        p = onizleme.preview(self.data, self.file(path.name)["id"], "Giriş")
        self.assertEqual(p["uncached"], 1)

    def test_buyuk_sayfa_sinirlanir(self):
        path = self.root / "maliyet" / "Ekim 2026 - Dosya 1.xlsx"
        book = load_workbook(path)
        for i in range(onizleme.SCAN_ROWS + 50):
            book["Parametreler"].append([i])
        book.save(path)
        p = onizleme.preview(self.data, self.file(path.name)["id"], "Parametreler")
        self.assertTrue(p["truncated"])
        self.assertLessEqual(len(p["rows"]), onizleme.SCAN_ROWS)

    def test_silinen_ve_yeni_dosya_listede(self):
        (self.root / "Kontrol.xlsx").unlink()
        old = self.root / "maliyet" / "Eylül 2026 - Dosya 1.xlsx"
        ident = onizleme.file_id(old)
        old.rename(old.with_name("Eylül 2026 - Dosya 9.xlsx"))
        status = {f["name"]: f["status"] for f in onizleme.catalog(self.data)["files"]}
        self.assertEqual(status["Kontrol.xlsx"], "missing")
        self.assertEqual(status["Eylül 2026 - Dosya 1.xlsx"], "missing")
        self.assertEqual(status["Eylül 2026 - Dosya 9.xlsx"], "new")
        with self.assertRaisesRegex(ValueError, "kaynakları arasında değil"):
            onizleme.preview(self.data, ident)

    def test_bozuk_dosya_anlasilir_iletiyle(self):
        ident = self.file("Kontrol.xlsx")["id"]
        (self.root / "Kontrol.xlsx").write_bytes(b"bozuk")
        with self.assertRaisesRegex(ValueError, "geçerli bir Excel dosyası değil"):
            onizleme.preview(self.data, ident)

    def test_excelde_acikken_kayit_anlasilir_ileti_verir(self):
        path = self.root / "Ayarlar.xlsx"
        before = path.read_bytes()
        info = configuration.preview(path)
        with mock.patch("configuration.os.replace", side_effect=PermissionError(13, "WinError 5")):
            with self.assertRaisesRegex(ValueError, "Excel'de açık görünüyor"):
                configuration.update_locations(
                    path, path, info["fingerprint"], info["locations"], [2026, 10], lambda p, c: Dataset(p, c)
                )
        self.assertEqual(path.read_bytes(), before)

    def test_kayittan_sonra_dosyalar_guncel_ve_hesap_izi_acilir(self):
        path = self.root / "Ayarlar.xlsx"
        load = lambda p, c: Dataset(p, c)
        info = configuration.preview(path)
        data, _ = configuration.update_locations(path, path, info["fingerprint"], info["locations"], [2026, 10], load)
        rows = configuration.layout_preview(path)
        data2, _ = configuration.update_layout(path, rows["fingerprint"], rows["parameters"], [2026, 10], load)
        for d in (data2,):
            self.assertEqual({f["status"] for f in onizleme.catalog(d)["files"]}, {"same"})
            self.assertTrue(workspace.trace(d, {}, "Giriş", 1)["rows"])
        self.assertEqual(data.fingerprint[0]["path"], str(path.resolve()))

    def test_uc_noktalar_yalniz_kaynak_dosyayi_acar(self):
        app = Application(self.root / "Ayarlar.xlsx", (2026, 10), self.state)
        server = Server(("127.0.0.1", 0), app)
        thread = threading.Thread(target=server.serve_forever, daemon=True)
        thread.start()

        def post(path, body):
            request = urllib.request.Request(
                server.origin + path, json.dumps(body).encode(),
                {"Content-Type": "application/json", "Cookie": "butce_session=" + app.token},
            )
            with urllib.request.urlopen(request) as r:
                return json.load(r)

        try:
            files = post("/api/files", {})["files"]
            with mock.patch("onizleme.open_in_excel") as opened:
                post("/api/file-open", {"id": files[0]["id"]})
                opened.assert_called_once_with((self.root / "Ayarlar.xlsx").resolve())
                for bad in (str(BASE / "app.py"), "../app.py", None):
                    with self.assertRaises(urllib.error.HTTPError) as error:
                        post("/api/file-open", {"id": bad})
                    error.exception.close()
                opened.assert_called_once()
            with mock.patch("onizleme.can_open", return_value=False):  # tarayıcı demosu
                link = post("/api/file-open", {"id": files[0]["id"]})["download"]
            self.assertTrue(link.startswith("/download/"))
        finally:
            server.shutdown()
            server.server_close()
            app.executor.shutdown()
            thread.join()


if __name__ == "__main__":
    unittest.main()
