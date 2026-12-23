"""Büyük rapor: formül sonuçları satır sayısıyla karesel yavaşlamaz ve bağımsız hesapla aynıdır (23 Aralık 2026).

80 bölüm × 120 kalemlik denemede her SUMIFS bütün satırları yeniden tarıyordu; Genel raporun sonuçları dakikalar sürüyordu.
"""
import random
import time
import unittest
from unittest import mock

from openpyxl import Workbook

import sonuc
from tests.test_tanimlar import TanimlarTest as _Tanimlar


class BuyukRaporTest(unittest.TestCase):
    def test_sumifs_20_bin_satir(self):
        rnd, book = random.Random(5), Workbook()
        data, total = book.active, book.create_sheet("Özet")
        data.title = "Veri"
        rows = [(f"Bölüm {rnd.randrange(80)}", f"Kalem {rnd.randrange(120)}", rnd.randrange(1, 13), rnd.randrange(1, 10**6)) for _ in range(20000)]
        for row in rows:
            data.append(row)
        want = {}
        for b in range(80):
            for k in range(25):
                r = total.max_row + 1
                total.cell(r, 1, f"bölüm {b}")  # Excel gibi: büyük/küçük harf ayrımı yok
                total.cell(r, 2, f"Kalem {k}")
                total.cell(r, 3, f'=SUMIFS(Veri!$D$1:$D$20000,Veri!$A$1:$A$20000,$A{r},Veri!$B$1:$B$20000,$B{r},Veri!$C$1:$C$20000,"<=10")')
                total.cell(r, 4, f'=COUNTIFS(Veri!$A$1:$A$20000,$A{r},Veri!$C$1:$C$20000,">6")')
                want[f"C{r}"] = (b, k)
                want[f"D{r}"] = b
        sums, counts = {}, {}
        for b, k, m, v in rows:
            if m <= 10:
                sums[b, k] = sums.get((b, k), 0) + v
            if m > 6:
                counts[b] = counts.get(b, 0) + 1
        t = time.perf_counter()
        found, skipped = sonuc.results(book)
        spent = time.perf_counter() - t
        self.assertEqual(skipped, [])
        for address, key in want.items():
            value = sums.get((f"Bölüm {key[0]}", f"Kalem {key[1]}"), 0) if isinstance(key, tuple) else counts.get(f"Bölüm {key}", 0)
            self.assertEqual(found["Özet"][address], value, address)
        self.assertLess(spent, 10, "yerelde ~1 sn; her formülde bütün satırlar taranırsa ~30 sn")

    def test_seviye_adi_degisince_sonuclar_bir_kez_hesaplanir(self):
        import jobs
        import tanitma
        from model import Dataset

        case = _Tanimlar("test_yeni_sirket_toplamlari_kaynakla_ayni")
        case.setUp()
        self.addCleanup(case.doCleanups)
        data, _ = tanitma.save(case.company(), Dataset)
        for lang in ("tr", "en"):
            with mock.patch.object(sonuc, "store", wraps=sonuc.store) as store:
                files = jobs.report(data, 2026, [10], case.root / lang, lang=lang)["files"]
            self.assertEqual(store.call_count, len(files), lang)


if __name__ == "__main__":
    unittest.main()
