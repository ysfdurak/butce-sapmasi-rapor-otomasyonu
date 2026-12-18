"""Rapora yazılan formül sonuçları (python/sonuc.py) = LibreOffice'in yeniden hesapladığı sonuçlar.

    python tools/sonuc_dogrula.py

Örnek kaynaklardan raporlar üretilir; her dosyanın sonuçları silinmiş bir kopyası LibreOffice'te hesaplanır ve bütün
formül hücreleri tek tek karşılaştırılır. Filtre değişikliği, eksik kaynak, bütçesi olmayan yıl, yazılmış açıklama ve
İngilizce rapor da denenir.
"""

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "python"))
import bootstrap  # noqa: E402

bootstrap.dependencies()

from openpyxl import load_workbook  # noqa: E402

import butce  # noqa: E402
import jobs  # noqa: E402
from model import Dataset  # noqa: E402


def libreoffice(gecici, yol):
    """Sonuçsuz kopyayı hesaplatır (sonuç dururken LibreOffice yeniden hesaplamaz, dosyadakini okur)."""
    yalin, hedef = gecici / "yalin" / "r.xlsx", gecici / "lo"
    yalin.parent.mkdir(exist_ok=True)
    kitap = load_workbook(yol)
    kitap.save(yalin)
    kitap.close()
    subprocess.run(
        ["soffice", "--headless", "--calc", f"-env:UserInstallation=file://{gecici / 'profil'}",
         "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(hedef), str(yalin)],
        check=True, capture_output=True, timeout=600,
    )
    return oku(hedef / "r.xlsx")


def ayni(a, b):
    if a in (None, "") and b in (None, ""):
        return True
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) <= max(1e-6, abs(b) * 1e-9)
    return a == b


def oku(yol, formul=False):
    """{(sayfa, hücre): değer}; kitaplar tek tek açılıp kapatılır (CI belleği)."""
    kitap = load_workbook(yol, data_only=not formul)
    try:
        return {(ws.title, h.coordinate): h.value for ws in kitap.worksheets for s in ws.iter_rows() for h in s
                if (h.data_type == "f" if formul else h.value is not None)}
    finally:
        kitap.close()


def karsilastir(gecici, ad, yol):
    beklenen = libreoffice(gecici, yol)
    formul, sonuc = oku(yol, formul=True), oku(yol)
    fark = [(*k, f, sonuc.get(k), beklenen.get(k)) for k, f in formul.items() if not ayni(sonuc.get(k), beklenen.get(k))]
    print(f"{ad}: {len(formul)} formül, {len(fark)} fark", flush=True)
    for f in fark[:8]:
        print("  ", f)
    if len(formul) < 100:
        print("   beklenenden az formül")
    return len(fark) + (len(formul) < 100)


def degistir(yol, hedef, hucreler):
    """Kullanıcının rapor içinde yaptığı seçim: (sayfa, hücre) → değer."""
    kitap = load_workbook(yol)
    for (sayfa, adres), deger in hucreler.items():
        kitap[sayfa][adres] = deger
    butce.save_report(kitap, hedef)
    kitap.close()
    return hedef


def main():
    hata = 0
    with tempfile.TemporaryDirectory() as t:
        t = Path(t)
        shutil.copytree(ROOT / "python/ornek", t / "ornek", ignore=shutil.ignore_patterns("pq_aciklama"))
        veri = Dataset(t / "ornek/Ayarlar.xlsx", (2026, 10))
        aylar = list(range(1, 11))
        notlar = {("Yerleştirme", 1): {"note": "Fazla mesai"}, ("Giriş", 1): {"note": "", "stale": True, "staleNote": "Eski"}}

        def uret(ad, veri=veri, yil=2026, **ek):
            return [Path(y) for y in jobs.report(veri, yil, aylar, t / ad, **ek)["files"]]

        genel, *mudurluk = uret("tr")
        hata += karsilastir(t, "Genel rapor", genel)
        hata += karsilastir(t, "Genel rapor, filtreler değişmiş", degistir(genel, t / "filtre.xlsx", {
            ("Pano", "B4"): "Depolama", ("Pano", "B6"): "Personel Giderleri",
            ("Gider Seçim Paneli", "F3"): "Depolama", ("Gider Seçim Paneli", "B6"): None, ("Gider Seçim Paneli", "B3"): 2025}))
        hata += karsilastir(t, "Genel rapor, eşleşmeyen filtre", degistir(genel, t / "bos.xlsx", {
            ("Pano", "B4"): "Mal Kabul", ("Pano", "B5"): "Yerleştirme", ("Gider Seçim Paneli", "B3"): 2019}))
        for yol in uret("not", notes=notlar)[2:3]:
            hata += karsilastir(t, "Depolama, açıklamalı", yol)
        hata += karsilastir(t, "İngilizce genel rapor, açıklamalı", uret("en", notes=notlar, lang="en")[0])
        hata += karsilastir(t, "2025 genel raporu (bütçesiz yıl)", uret("y25", yil=2025)[0])
        (t / "ornek/maliyet/Ekim 2026 - Dosya 4.xlsx").unlink()
        eksik = uret("eksik", veri=Dataset(t / "ornek/Ayarlar.xlsx", (2026, 10)))
        hata += karsilastir(t, "Eksik kaynaklı genel rapor", eksik[0])
        hata += karsilastir(t, "Eksik kaynaklı Sevkiyat", eksik[3])
    print("Formül sonuçları LibreOffice ile aynı." if not hata else f"{hata} FARK")
    return 1 if hata else 0


if __name__ == "__main__":
    sys.exit(main())
