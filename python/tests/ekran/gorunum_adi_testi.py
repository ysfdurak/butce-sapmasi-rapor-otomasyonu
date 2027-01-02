"""Kayıtlı görünüm, adı ne olursa olsun iki dilde de açılır ve silinir (1 Ocak 2027): İngilizce ekranda "Personel" seçeneği "Headcount" oluyor,
görünüm bu adla arandığı için bulunamıyordu.
Kullanım: python3 gorunum_adi_testi.py "http://127.0.0.1:8084/?token=..."  (hata varsa çıkış 1)"""
import sys

from playwright.sync_api import sync_playwright

hata = []
HAZIR = "body:not(.loading):not(.tam-bekleniyor)"
ADLAR = ["Personel", "Ocak", 'Gider "A" & <B>', "Ekim 2026"]


def bak(ad, kosul, gorulen=""):
    print(("tamam " if kosul else "HATA  ") + ad + ("" if kosul else f": {gorulen!r}"))
    if not kosul:
        hata.append(ad)


def merkez(s):
    """Çalışma merkezini açar, kayıtlı görünümler bölümünü gösterir."""
    if not s.locator("#modal").is_visible():
        s.locator("#workspaceBtn").dispatch_event("click")
        s.wait_for_selector("#modal", state="visible")
        s.wait_for_selector("#modal #workspaceReportBtn")
    s.locator("#savedView").wait_for(state="attached")
    s.locator("details:has(> div #savedView)").last.evaluate("e => { e.open = true; }")


def adlar(s):
    return [x.inner_text() for x in s.locator("#savedView option").all()]


with sync_playwright() as p:
    t = p.chromium.launch()
    for dil in ("tr", "en"):
        b = t.new_context(locale="en-US" if dil == "en" else "tr-TR", bypass_csp=True)
        s = b.new_page()
        s.set_default_timeout(30000)
        s.on("dialog", lambda d: d.accept())
        s.on("pageerror", lambda e: hata.append(str(e)))
        s.goto(sys.argv[1] + f"&lang={dil}", wait_until="commit")
        s.wait_for_selector("#status:has-text('Güncel'), #status:has-text('Current')")
        s.wait_for_selector(HAZIR)
        merkez(s)
        for ad in ADLAR:
            s.fill("#viewName", ad)
            with s.expect_response(lambda r: "/api/workspace" in r.url):
                s.click("#saveViewBtn")
            s.locator("#savedView option").nth(ADLAR.index(ad)).wait_for(state="attached")
            merkez(s)
        bak(f"{dil}: adlar yazıldığı gibi görünür", sorted(adlar(s)) == sorted(ADLAR), adlar(s))
        for ad in ADLAR:
            i = ADLAR.index(ad)
            s.locator("#savedView").evaluate("(e, i) => { e.selectedIndex = i; }", i)
            s.click("#loadViewBtn")
            try:
                s.wait_for_selector("#modal", state="hidden", timeout=15000)
                bak(f"{dil}: {ad} açılır", True)
            except Exception:
                bak(f"{dil}: {ad} açılır", False, s.inner_text("#toast"))
            s.wait_for_selector(HAZIR)
            merkez(s)
        for ad in ADLAR:
            n = s.locator("#savedView option").count()
            s.locator("#savedView").evaluate("e => { e.selectedIndex = 0; }")
            with s.expect_response(lambda r: "/api/workspace" in r.url):
                s.click("#deleteViewBtn")
            s.wait_for_timeout(500)
            merkez(s)
            bak(f"{dil}: görünüm silinir ({n})", s.locator("#savedView option").count() == n - 1, adlar(s))
        b.close()
    t.close()
print("SONUÇ:", f"{len(hata)} hata" if hata else "hepsi geçti")
sys.exit(1 if hata else 0)
