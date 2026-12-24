"""Yeni sürüm haberi: izin verilmeden ağa çıkılmaz, haftada bir bakılır, kurum kapatabilir, sürüm numarası belgeyle aynıdır."""
import json
import re
import socket
import tempfile
import threading
import unittest
from datetime import datetime, timedelta
from http.client import HTTPConnection
from pathlib import Path
from unittest import mock

import app as A
import guncelleme as G

GUN = datetime(2026, 12, 24, 9, 0)


class Kayit:
    """Application'ın tercih kaydı (sqlite) yerine sözlük."""

    def __init__(self):
        self.d = {}

    def preference(self, k, v=None):
        return json.loads(self.d[k]) if k in self.d else v

    def save_preference(self, k, v):
        self.d[k] = json.dumps(v)


class Kural(unittest.TestCase):
    def setUp(self):
        self.k, self.istek, self.etiket, self.simdi = Kayit(), 0, "v5.12.0", GUN
        yama = mock.patch.object(G, "BASE", Path(tempfile.mkdtemp()))
        yama.start()
        self.addCleanup(yama.stop)

    def oku(self):
        self.istek += 1
        return self.etiket

    def yap(self, eylem, surumum="5.11.0"):
        return G.islem(self.k, eylem, oku=self.oku, simdi=self.simdi, surumum=surumum)

    def test_izinsiz_aga_cikmaz(self):
        for _ in range(3):
            self.assertEqual(self.yap("acilis")["durum"], "sor")
        self.yap("hayir")
        self.simdi += timedelta(days=400)
        self.assertEqual(self.yap("acilis")["durum"], "yok")
        self.assertEqual(self.istek, 0)

    def test_izinle_haftada_bir(self):
        r = self.yap("evet")
        self.assertEqual((r["durum"], r["yeni"], r["surum"], r["sayfa"]), ("yeni", "5.12.0", "5.11.0", G.SAYFA))
        self.simdi = GUN + timedelta(days=G.ARALIK_GUN, seconds=-1)
        self.assertEqual(self.yap("acilis")["durum"], "yok")
        self.assertEqual(self.istek, 1)
        self.simdi = GUN + timedelta(days=G.ARALIK_GUN)
        self.assertEqual(self.yap("acilis")["durum"], "yeni")
        self.assertEqual(self.istek, 2)

    def test_atlanan_surum_yalniz_elle_gorunur(self):
        self.yap("evet"), self.yap("atla")
        self.simdi += timedelta(days=8)
        self.assertEqual(self.yap("acilis")["durum"], "yok")
        self.assertEqual(self.yap("denetle")["durum"], "yeni")
        self.simdi += timedelta(days=8)
        self.etiket = "v5.13.0"
        self.assertEqual(self.yap("acilis")["yeni"], "5.13.0")

    def test_elle_denetim_izin_sayilmaz(self):
        self.assertEqual(self.yap("denetle")["durum"], "yeni")
        self.assertEqual(self.yap("acilis")["durum"], "sor")

    def test_internet_yoksa_sessiz_ve_tarih_yazilmaz(self):
        self.etiket = None
        self.assertEqual(self.yap("evet")["durum"], "yok")
        self.assertEqual(self.yap("denetle")["durum"], "hata")
        self.etiket = "v5.12.0"
        self.assertEqual(self.yap("acilis")["durum"], "yeni")  # bir hafta beklemez

    def test_surum_sayi_olarak_karsilastirilir(self):
        self.etiket = "v5.9.0"
        self.assertEqual(self.yap("denetle")["durum"], "guncel")
        self.assertEqual(self.yap("denetle", "5.8.10")["durum"], "yeni")
        self.etiket = "v5.11.0"
        self.assertEqual(self.yap("denetle")["durum"], "guncel")

    def test_beklenmeyen_etiket_ekrana_yazilmaz(self):
        for kotu in ("<b>9.9.9</b>", "v9.9", "9.9.9-beta", "", 9, {"a": 1}, "٩.٩.٩"):
            self.etiket = kotu
            self.assertEqual(self.yap("denetle")["durum"], "hata", kotu)

    def test_bozuk_kayit_ve_ileri_tarih(self):
        self.k.save_preference(G.ANAHTAR, ["bozuk"])
        self.assertEqual(self.yap("acilis")["durum"], "sor")
        for son in ("bozuk", (GUN + timedelta(days=900)).isoformat(), None):
            self.k.save_preference(G.ANAHTAR, {"izin": True, "son": son})
            self.assertEqual(self.yap("acilis")["durum"], "yeni", son)

    def test_kurum_kapatinca_soru_ve_ag_yok(self):
        (G.BASE / "guncelleme.json").write_text('\ufeff{"kapali": true}', encoding="utf-8")  # Not Defteri BOM ekler
        for eylem in ("acilis", "evet", "denetle"):
            self.assertEqual(self.yap(eylem)["durum"], "kapali")
        self.assertEqual((self.istek, self.k.d), (0, {}))
        (G.BASE / "guncelleme.json").write_text("bozuk", encoding="utf-8")
        self.assertEqual(self.yap("acilis")["durum"], "sor")

    def test_bilinmeyen_islem(self):
        with self.assertRaises(ValueError):
            self.yap("baska")


class Belge(unittest.TestCase):
    def test_surum_belgeyle_ayni(self):
        """DURUM.md artınca paket yayımlanır; buradaki sayı eski kalırsa yeni paketi açan da "yeni sürüm var" görür."""
        durum = G.BASE.parent / "DURUM.md"
        if not durum.is_file():
            self.skipTest("paket içinde DURUM.md yok")
        self.assertEqual(re.search(r"\*\*Sürüm\*\* \| *([0-9.]+)", durum.read_text(encoding="utf-8")).group(1), G.SURUM)


class Uc(unittest.TestCase):
    """Gerçek sunucu ucu: oturum anahtarı ister; ağ kapalıyken izinsiz açılış bağlantı denemez."""

    def test_http(self):
        with tempfile.TemporaryDirectory() as tmp:
            uygulama = A.Application(state_dir=Path(tmp))
            sunucu = A.Server(("127.0.0.1", 0), uygulama)
            threading.Thread(target=sunucu.serve_forever, daemon=True).start()

            def iste(eylem, cerez=True):
                c = HTTPConnection("127.0.0.1", sunucu.server_port, timeout=20)
                b = {"Content-Type": "application/json"}
                if cerez:
                    b["Cookie"] = "butce_session=" + uygulama.token
                c.request("POST", "/api/update", json.dumps({"eylem": eylem}), b)
                y = c.getresponse()
                return y.status, json.loads(y.read())

            try:
                with mock.patch.object(G, "agdan_oku", return_value="v99.0.0") as ag:
                    self.assertEqual(iste("acilis", cerez=False)[0], 403)
                    self.assertEqual(iste("acilis"), (200, {"surum": G.SURUM, "durum": "sor"}))
                    self.assertEqual(ag.call_count, 0)
                    self.assertEqual(iste("evet")[1]["yeni"], "99.0.0")
                    self.assertEqual(iste("acilis")[1]["durum"], "yok")
                    self.assertEqual(ag.call_count, 1)
                self.assertEqual(iste("baska")[0], 400)
            finally:
                sunucu.shutdown()
                sunucu.server_close()
                uygulama.executor.shutdown()

    def test_ag_hatasi_none(self):
        with mock.patch.object(socket, "create_connection", side_effect=OSError("ağ yok")), mock.patch.dict(
            "os.environ", {"HTTPS_PROXY": "", "https_proxy": ""}
        ):
            self.assertIsNone(G.agdan_oku())


if __name__ == "__main__":
    unittest.main()
