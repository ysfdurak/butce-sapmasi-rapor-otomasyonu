"""Belgeler koda uyar: elle yazılıp eskiyen test sayısı ve düzelmiş hatanın "sürüyor" notu yakalanır.

Portföy denetimi BUT-04: README ve DOGRULAMA aylarca "121 otomatik test" yazdı (testler 200'ü geçmişti);
VERI_VE_HESAP, makro 5.10.6'da düzelen uyarı sayımını hâlâ eski hâliyle anlatıyordu.
"""

import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
BELGELER = ("README.md", "docs/DOGRULAMA.md", "python/KULLANIM.md", "python/README.md", "docs/PROJE.md")
SAYI = re.compile(r"\b\d{2,4}\W{0,4}(?:Python\W+|otomatik\W+)+test|test sayısı \d+", re.I)


def oku(yol):
    return (ROOT / yol).read_text(encoding="utf-8")


class BelgeTests(unittest.TestCase):
    def test_belgelerde_elle_yazilmis_test_sayisi_yok(self):
        bulunan = [f"{yol}: {m[0]}" for yol in BELGELER for m in SAYI.finditer(oku(yol))]
        self.assertEqual(bulunan, [], "Sayı her yeni testte eskir; komutu yazın, sayıyı CI söylesin")

    def test_makronun_uyari_sayimi_belgede_dogru(self):
        makro = oku("makro/vba/MakroOrtak.bas")
        self.assertIn("If UyariMi(w) Then UyariSayisi", makro, "Makro bilgi satırlarını yeniden sayıyorsa belge de değişmeli")
        satir = next(s for s in oku("docs/VERI_VE_HESAP.md").splitlines() if s.startswith("**Sürümler arası fark:**"))
        self.assertNotIn("bilgi satırlarını uyarı olarak sayar", satir)
        self.assertIn("üç sürümde de", satir)

    def test_ingilizcede_yillar_yer_degistirmiyor(self):
        """Şablon sayıları soldan sağa doldurur: çeviri sırayı değiştirirse 2026 ile 2025 yer değiştirir."""
        sozluk = oku("python/web/i18n-en.js")
        kaynak = "{n} için önceki yıl ({n}) gideri kaynakta yok; oran önceki yılla birlikte hesaplanır."
        ceviri = re.search(re.escape(f'"{kaynak}": "') + r'([^"]+)"', sozluk)[1]
        for yil in ("2026", "2025"):
            ceviri = ceviri.replace("{n}", yil, 1)
        self.assertIn("(2025)", ceviri)
        self.assertNotIn("(2026)", ceviri)


if __name__ == "__main__":
    unittest.main()
