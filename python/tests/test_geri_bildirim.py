"""Yerel arayüzde geri bildirim: kurum ayarı (Baslat.bat yanındaki geri-bildirim.json) sayfaya işlenir; veri gönderilmez."""
import json
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import app


class GeriBildirim(unittest.TestCase):
    def setUp(self):
        self.html = (app.BASE / "web" / "index.html").read_bytes()
        self.klasor = Path(tempfile.mkdtemp())

    def ayar(self, icerik):
        if icerik is not None:
            (self.klasor / "geri-bildirim.json").write_text(icerik, encoding="utf-8")
        with mock.patch.object(app, "BASE", self.klasor):
            return app.geri_bildirim_ayari(self.html).decode("utf-8")

    def test_sayfada_ortak_dugme_var(self):
        self.assertIn('<meta name="geri-bildirim" data-proje="Bütçe Sapması"', self.html.decode("utf-8"))
        self.assertIn('<script src="/geri-bildirim.js" defer></script>', self.html.decode("utf-8"))
        self.assertTrue((app.BASE / "web" / "geri-bildirim.js").is_file())

    def test_ayar_yoksa_degismez(self):
        self.assertEqual(self.ayar(None), self.html.decode("utf-8"))

    def test_kurum_adresi(self):
        self.assertIn('data-adres="finans@kurum.example"', self.ayar(json.dumps({"adres": " finans@kurum.example "})))

    def test_adres_kacislanir(self):
        self.assertNotIn('"><script', self.ayar(json.dumps({"adres": '"><script>x</script>'})))

    def test_kapali_ve_bozuk(self):
        self.assertIn("data-kapali", self.ayar('{"kapali": true}'))
        self.assertEqual(self.ayar("bozuk"), self.html.decode("utf-8"))


if __name__ == "__main__":
    unittest.main()
