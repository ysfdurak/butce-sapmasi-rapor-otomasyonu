"""Hoyrat testinin 30 Aralık 2026'da bulduğu üç yol: veri gelmeden basılan düğme ve yazı yazınca bozulan "Yeni şirket tanıt" penceresi.
Kullanım: python3 acilis_ve_tanitma_testi.py "http://127.0.0.1:8082/?token=..."  (hata varsa çıkış 1)"""
import sys

from playwright.sync_api import sync_playwright

HAZIRLANIYOR, OKUNAMADI = "Veriler hazırlanıyor; birkaç saniye sonra yeniden deneyin.", "Veriler okunamadı. Sayfayı yenileyin."
hata = []


def bak(ad, kosul, gorulen):
    print(("tamam " if kosul else "HATA  ") + ad + ("" if kosul else f": {gorulen!r}"))
    if not kosul:
        hata.append(ad)


with sync_playwright() as p:
    t = p.chromium.launch()
    for uc in ("meta", "query"):
        for kop in (False, True):
            s = t.new_page()
            s.route(f"**/api/{uc}*", (lambda r: r.abort()) if kop else (lambda r: None))   # None: yanıt hiç gelmez
            s.goto(sys.argv[1], wait_until="commit")
            s.wait_for_selector("#nav [data-page=transactions]")
            s.wait_for_timeout(1500)
            s.click("#nav [data-page=transactions]")
            s.click("#auditBtn")
            s.wait_for_timeout(300)
            yazi = s.inner_text("#toast")
            bak(f"{uc} {'okunamadı' if kop else 'gelmedi'}: düğme ne yapılacağını söyler", yazi == (OKUNAMADI if kop else HAZIRLANIYOR), yazi)
            s.unroute_all(behavior="ignoreErrors")
            s.context.close()
    s = t.new_page()
    s.goto(sys.argv[1])
    s.wait_for_timeout(3000)
    s.click("#definitionsMainBtn")
    s.click("#defNewBtn")
    s.fill("#defFolder", "/yok/boyle/klasor")
    s.click("#defScanBtn")
    s.wait_for_timeout(1500)
    bak("klasör elle yazılınca tarama çalışır, hata pencerede yazar", s.locator("#defMessage .notice").count() == 1, s.inner_text("#modalBody")[:200])
    s.click("#defSampleBtn")
    s.wait_for_selector("#defBody", timeout=15000)
    bak("ardından örnek şirket açılır", s.locator("#defBody").count() == 1, "")
    t.close()
sys.exit(1 if hata else 0)
