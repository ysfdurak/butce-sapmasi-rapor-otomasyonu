"""vba_araclari sürüm denetimi ve Kurulum.vbs sürüm karşılaştırması.

    python -m unittest tools/test_vba_araclari.py

Kurulum.vbs testi yalnız Windows'ta (cscript) çalışır; CI'da windows-latest işi çalıştırır.
"""

import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import vba_araclari as va  # noqa: E402


def metinler():
    return {p.stem: p.read_text(encoding="utf-8") for p in va.modules()}


class SurumDenetimi(unittest.TestCase):
    def setUp(self):
        self.texts = metinler()
        self.kayit = {"surum": ".".join(map(str, va.package_version(self.texts))), "ozet": va.modules_digest(self.texts)}

    def test_depo_temiz(self):
        self.assertEqual(va.version_checks(), [])

    def test_grafik_ekseninde_sabit_ayrac_hata(self):
        metin = 'Attribute VB_Name = "MakroX"\nOption Explicit\nSub A()\n    c.Axes(2).TickLabels.NumberFormat = %s\nEnd Sub\n'
        self.assertIn("AxisFmt", va.lint(Path("MakroX.bas"), metin % '"#,##0"')[0])
        self.assertEqual(va.lint(Path("MakroX.bas"), metin % "AxisFmt()"), [])

    def test_her_makro_grafigi_eksen_bicimi_verir(self):
        for ad in ("MakroAnaliz", "MakroSurum"):
            metin = (va.SOURCE / f"{ad}.bas").read_text(encoding="utf-8")
            # Eksen yerine etiket yazılır; biçimi yerel ayraçla kuran ortak yordamdan geçmeyen grafik kalmaz
            cizilen = metin.count("ChartObjects.Add(")
            self.assertGreaterEqual(metin.count("    GrafikGorunumu c"), cizilen, ad)
            self.assertGreaterEqual(metin.count("EtiketFmt("), cizilen, ad)

    def test_sayfaya_yazilan_tarihin_bicimi_var(self):
        # RowValues, Now'ı sayı olarak yazar; sütuna biçim verilmezse ekranda 46385,49 görünür (29 Aralık 2026, gerçek Excel).
        bulunan = 0
        for ad, metin in self.texts.items():
            for m in re.finditer(r"^\s*RowValues [^\n]*?Array\((.*)\)\s*$", metin, re.M):
                alanlar, derin, tirnak = [""], 0, False
                for c in m.group(1):
                    tirnak ^= c == '"'
                    derin += (c == "(") - (c == ")") if not tirnak else 0
                    if c == "," and not derin and not tirnak:
                        alanlar.append("")
                    else:
                        alanlar[-1] += c
                for i, alan in enumerate(alanlar, 1):
                    if alan.strip() == "Now":
                        bulunan += 1
                        self.assertIn(f'.Columns({i}).NumberFormat = "dd.mm.yyyy hh:mm"', metin, f"{ad}: {m.group(0).strip()}")
        self.assertGreaterEqual(bulunan, 2)

    def test_modul_degisip_surum_artmazsa_hata(self):
        self.texts["MakroPanel"] += "\n' degisiklik\n"
        sorun = va.version_checks(self.texts, self.kayit)
        self.assertTrue(sorun and "hâlâ" in sorun[0], sorun)

    def test_surum_artip_kaydedilmezse_hata(self):
        self.texts["MakroPanel"] += "\n' degisiklik\n"
        self.texts["MakroOrtak"] = va.VERSION_CONST.sub('Public Const MAKRO_SURUM As String = "99.0.0"', self.texts["MakroOrtak"])
        self.assertTrue(va.version_checks(self.texts, self.kayit))

    def test_yalniz_surum_satiri_ozeti_degistirmez(self):
        once = va.modules_digest(self.texts)
        self.texts["MakroOrtak"] = va.VERSION_CONST.sub('Public Const MAKRO_SURUM As String = "99.0.0"', self.texts["MakroOrtak"])
        self.assertEqual(once, va.modules_digest(self.texts))

    def test_surum_satiri_silinirse_hata(self):
        self.texts["MakroOrtak"] = va.VERSION_CONST.sub("", self.texts["MakroOrtak"])
        self.assertIn("MAKRO_SURUM", va.version_checks(self.texts, self.kayit)[0])

    def test_surum_geri_alinirsa_hata(self):
        self.texts["MakroOrtak"] = va.VERSION_CONST.sub('Public Const MAKRO_SURUM As String = "0.0.1"', self.texts["MakroOrtak"])
        self.assertIn("küçük", va.version_checks(self.texts, self.kayit)[0])


def kurulum_islevleri():
    """Kurulum.vbs'teki PaketMetni, SurumOku ve SurumSira işlevleri (betikteki gerçek kod)."""
    text = va.INSTALLER.read_text(encoding="utf-8")
    parcalar = [re.search(rf"^Function {ad}\(.*?^End Function", text, re.S | re.M).group(0) for ad in ("PaketMetni", "SurumOku", "SurumSira")]
    return "\n\n".join(parcalar)


class DugmeYeri(unittest.TestCase):
    def test_sutuna_bagli_dugme_yakalanir(self):
        bak = lambda satir: va.button_place_checks({"M.bas": satir})
        self.assertEqual(1, len(bak('    AddWorkButton ws, "İnceledim, kaydet", "EslesmeOnayla", "F4"')))
        self.assertEqual(1, len(bak('    AddWorkButton ws, "Kaydet", "Kaydet", "A3", 4')))
        self.assertEqual(1, len(bak('    AddWorkButton ws, baslik, "Kaydet", "A3", 1')))
        self.assertEqual([], bak('    AddWorkButton ws, "Kaydet", "Kaydet", "A3", 3'))


@unittest.skipUnless(shutil.which("cscript"), "cscript yalnız Windows'ta")
class KurulumSurumKarsilastirmasi(unittest.TestCase):
    def test_eski_paket_yeni_dosyadan_kucuk(self):
        # Paket klasörü gibi: <kök>\vba\MakroOrtak.bas; betik dosyayı Kurulum.vbs'in kendi PaketMetni'siyle okur.
        betik = "Dim fso, root, stream\nSet fso = CreateObject(\"Scripting.FileSystemObject\")\n" + \
            "root = fso.GetParentFolderName(WScript.ScriptFullName)\n\n" + kurulum_islevleri() + '''

Dim sonuc
sonuc = ""
If SurumOku(PaketMetni("MakroOrtak")) <> "%s" Then sonuc = sonuc & "paket surumu okunamadi: [" & SurumOku(PaketMetni("MakroOrtak")) & "];"
If SurumOku("Public Cfg As Object") <> "" Then sonuc = sonuc & "surumsuz dosya bos donmeli;"
If Not (SurumSira("5.9.0") < SurumSira("5.9.1")) Then sonuc = sonuc & "5.9.0<5.9.1;"
If Not (SurumSira("5.10.0") > SurumSira("5.9.9")) Then sonuc = sonuc & "5.10.0>5.9.9 (metin degil sayi);"
If SurumSira("6.0.0") <> 6000000 Then sonuc = sonuc & "6.0.0;"
If sonuc = "" Then WScript.Echo "TAMAM" Else WScript.Echo sonuc
''' % ".".join(map(str, va.package_version()))
        with tempfile.TemporaryDirectory() as d:
            (Path(d) / "vba").mkdir()
            shutil.copy(va.SOURCE / "MakroOrtak.bas", Path(d) / "vba" / "MakroOrtak.bas")
            yol = Path(d) / "surum_test.vbs"
            yol.write_text(betik, encoding="cp1254")
            out = subprocess.run(["cscript", "//nologo", str(yol)], capture_output=True, text=True, timeout=60)
        self.assertEqual(out.stdout.strip(), "TAMAM", out.stdout + out.stderr)


if __name__ == "__main__":
    unittest.main()
