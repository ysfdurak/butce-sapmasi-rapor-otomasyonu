"""Yeni sürüm haberi: ekranın üstünde ince bir şerit (pencere açmaz, çalışmayı bölmez).

Program kendiliğinden internete çıkmaz. Önce sorar: "Haftada bir yeni sürüm var mı diye bakılsın mı?" Kullanıcı
"Evet, bak" demeden (ya da "Yeni sürüm var mı?" düğmesine basmadan) hiçbir bağlantı kurulmaz. İzin varsa ``ARALIK_GUN``
günde bir GitHub'dan yalnız son sürümün numarası OKUNUR; tutar, dosya ya da kullanım bilgisi gönderilmez. Program kendini
değiştirmez, indirme sayfasını önerir. ShiftFlow'daki kuralın aynısı (shiftflow/ui/guncelleme.py).

Kurum ayarı: Baslat.bat'ın yanına ``guncelleme.json`` → ``{"kapali": true}`` soruyu, denetimi ve düğmeyi kaldırır.
"""

import json
import re
from datetime import datetime, timedelta
from pathlib import Path

SURUM = "5.12.0"  # DURUM.md ile aynı (tests/test_guncelleme.py)
DEPO = "ysfdurak/butce-sapmasi-rapor-otomasyonu"
ARALIK_GUN = 7  # projeler oturup kör testler bitince 1 yapılacak (karar 24 Aralık 2026)
API = f"https://api.github.com/repos/{DEPO}/releases/latest"
SAYFA = f"https://github.com/{DEPO}/releases/latest"
BASE = Path(__file__).resolve().parent
ANAHTAR = "guncelleme"  # kullanici/kayitlar.sqlite3 › preferences


def kapali(klasor=None):
    try:
        ayar = json.loads((Path(klasor or BASE) / "guncelleme.json").read_text(encoding="utf-8-sig"))
    except (OSError, ValueError):
        return False
    return isinstance(ayar, dict) and ayar.get("kapali") is True


def surum(metin):
    """'v5.12.0' → (5, 12, 0). Tanınmayan metin None: sayfadan ne gelirse gelsin ekrana yalnız sayı yazılır."""
    m = re.fullmatch(r"v?([0-9]{1,5})\.([0-9]{1,5})\.([0-9]{1,5})", str(metin or "").strip())
    return tuple(int(x) for x in m.groups()) if m else None


def zamani_mi(son, simdi):
    """Son denetimden ARALIK_GUN gün geçti mi? Kayıt yok, bozuk ya da ileri tarihliyse (saat değişmiş) evet."""
    try:
        gecen = simdi - datetime.fromisoformat(str(son))
    except (TypeError, ValueError):
        return True
    return gecen >= timedelta(days=ARALIK_GUN) or gecen < timedelta(0)


def agdan_oku():
    """Son sürüm etiketi ya da None. Ağ modülü ancak burada, izin verilince yüklenir; Windows'taki vekil ayarı kullanılır."""
    from urllib.request import Request, urlopen

    try:
        istek = Request(API, headers={"User-Agent": "ButceSapmasi", "Accept": "application/vnd.github+json"})
        with urlopen(istek, timeout=10) as yanit:
            return json.loads(yanit.read(1024 * 1024)).get("tag_name")
    except Exception:  # internet yok, vekil engelledi, yanıt bozuk: program internetsiz de çalışır
        return None


def islem(app, eylem, oku=None, simdi=None, surumum=SURUM):
    """Arayüzün tek ucu (/api/update). Dönen ``durum``: kapali · sor · yok · yeni · guncel · hata."""
    temel = {"surum": surumum}
    if kapali():
        return {**temel, "durum": "kapali"}
    oku, simdi = oku or agdan_oku, simdi or datetime.now()
    kayit = app.preference(ANAHTAR, {})
    if not isinstance(kayit, dict):
        kayit = {}
    elle = eylem == "denetle"
    if eylem == "acilis":
        if kayit.get("izin") is None:
            return {**temel, "durum": "sor"}
        if kayit["izin"] is not True or not zamani_mi(kayit.get("son"), simdi):
            return {**temel, "durum": "yok"}
    elif eylem in ("evet", "hayir"):
        kayit["izin"] = eylem == "evet"
        app.save_preference(ANAHTAR, kayit)
        if eylem == "hayir":
            return {**temel, "durum": "yok"}
    elif eylem == "atla":
        if surum(kayit.get("gorulen")):
            app.save_preference(ANAHTAR, {**kayit, "atla": kayit["gorulen"]})
        return {**temel, "durum": "yok"}
    elif not elle:
        raise ValueError("Bilinmeyen işlem.")
    son, ben = surum(oku()), surum(surumum)
    if son is None:
        # Otomatik denetim sessiz geçer ve tarih yazılmaz: internet gelince sonraki açılışta yeniden bakılır.
        return {**temel, "durum": "hata" if elle else "yok"}
    yeni = ".".join(map(str, son))
    app.save_preference(ANAHTAR, {**kayit, "son": simdi.isoformat(timespec="seconds"), "gorulen": yeni})
    if son > ben:
        if elle or kayit.get("atla") != yeni:
            return {**temel, "durum": "yeni", "yeni": yeni, "sayfa": SAYFA}
        return {**temel, "durum": "yok"}
    return {**temel, "durum": "guncel" if elle else "yok"}
