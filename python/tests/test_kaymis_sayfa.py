"""Maliyet sayfasının en üstüne satır eklenince uygulama durmamalı.

7 Aralık 2026 Windows canlı kontrolü (CANLI_KONTROL ortak madde 16): Giriş sayfasına
iki satır eklenince kaynak okuması konumu bulup uyarıyordu, ama personel/işlem adedi
okuması ayardaki sabit konumla ham "Bütçe başlığı bulunamadı: EZ58" hatası verip tüm
uygulamayı durduruyordu.
"""
import shutil
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from model import Dataset

BASE = Path(__file__).resolve().parents[1]


class KaymisSayfaTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.TemporaryDirectory()
        root = Path(cls.tmp.name) / "ornek"
        shutil.copytree(BASE / "ornek", root)
        path = root / "maliyet" / "Ekim 2026 - Dosya 1.xlsx"
        wb = load_workbook(path)
        wb["Giriş"].insert_rows(1, 2)
        wb.save(path)
        cls.ref = Dataset(BASE / "ornek/Ayarlar.xlsx", (2026, 10))
        cls.data = Dataset(root / "Ayarlar.xlsx", (2026, 10))

    @classmethod
    def tearDownClass(cls):
        cls.tmp.cleanup()

    def test_toplamlar_ve_personel_ayni(self):
        q, r = self.data.query({}), self.ref.query({})
        self.assertEqual(q["general"]["cards"]["actual"], r["general"]["cards"]["actual"])
        self.assertEqual(q["transactions"]["cards"]["actual"], r["transactions"]["cards"]["actual"])
        self.assertEqual(q["staff"], r["staff"])
        self.assertEqual(self.data.records["Giriş", 2026, 10], self.ref.records["Giriş", 2026, 10])

    def test_hesap_izleme_kaymis_hucreleri_gosterir(self):
        import workspace

        rows, missing = workspace.source_cells(self.data, ["Giriş"], [2026], [10], code=1, counts=True)
        ref, _ = workspace.source_cells(self.ref, ["Giriş"], [2026], [10], code=1, counts=True)
        self.assertFalse(missing)
        self.assertEqual([r[-1] for r in rows], [r[-1] for r in ref])
        cells = {r[4]: r[8] for r in rows}
        refs = {r[4]: r[8] for r in ref}
        self.assertEqual(int(cells["Gerçekleşen"][2:]), int(refs["Gerçekleşen"][2:]) + 2)

    def test_uyari_yeni_konumu_soyler(self):
        text = " ".join(str(w) for w in self.data.warnings)
        self.assertIn("BF61", text)
        self.assertIn("EZ60", text)


if __name__ == "__main__":
    unittest.main()
