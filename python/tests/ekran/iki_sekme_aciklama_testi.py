"""İki sekme aynı kaleme açıklama yazar (1 Ocak 2027): ikinci kayıt durur; pencere kapatılıp açılınca öteki sekmenin güncel metni ve yazılan metin
birlikte görünür, kayıt yapılabilir. Eskiden sayfa yenilenene kadar her kayıt reddediliyordu.
Kullanım: python3 iki_sekme_aciklama_testi.py "http://127.0.0.1:8084/?token=..."  (hata varsa çıkış 1)"""
import sys

from playwright.sync_api import sync_playwright

hata = []
HAZIR = "body:not(.loading):not(.tam-bekleniyor)"   # sayfanın güvenlik ilkesi betik metni çalıştırmaz: wait_for_function kullanılmaz


def bak(ad, kosul, gorulen=""):
    print(("tamam " if kosul else "HATA  ") + ad + ("" if kosul else f": {gorulen!r}"))
    if not kosul:
        hata.append(ad)


def ac(s):
    if s.locator("#modal").is_visible():
        s.keyboard.press("Escape")
        s.wait_for_selector("#modal", state="hidden")
    s.click("#nav [data-page=priority]")
    s.locator("button[data-note]").first.click()
    s.wait_for_selector("#noteText")
    return s.input_value("#noteText")


def kaydet(s, metin):
    s.fill("#noteText", metin)
    with s.expect_response(lambda r: "/api/note" in r.url) as yanit:
        s.click("#saveNoteBtn")
    if yanit.value.ok:
        s.wait_for_selector("#modal", state="hidden")
    else:  # arkada güncel açıklama alınır
        s.wait_for_selector(HAZIR)
        s.wait_for_selector("#toast:visible")
    return yanit.value.ok


with sync_playwright() as p:
    t = p.chromium.launch()
    for dil, etiket in (("tr-TR", "Kaydedilmeyen metniniz"), ("en-US", "Your unsaved text")):
        b = t.new_context(locale=dil)
        sekme = []
        for _ in range(2):
            s = b.new_page()
            s.set_default_timeout(60000)
            s.on("dialog", lambda d: d.accept())
            s.on("pageerror", lambda e: hata.append(str(e)))
            s.goto(sys.argv[1] + ("&lang=en" if dil == "en-US" else ""), wait_until="commit")
            s.wait_for_selector("#status:has-text('Güncel'), #status:has-text('Up to date'), #status:has-text('Current')")
            s.wait_for_selector(HAZIR)
            sekme.append(s)
        A, B = sekme
        ilk = ac(A)
        bak(f"{dil}: iki sekme aynı açıklamayla açılır", ac(B) == ilk)
        bak(f"{dil}: ilk kayıt geçer", kaydet(A, "A uzun\nikinci satır"))
        bak(f"{dil}: ikinci kayıt durur", not kaydet(B, "B kısa"))
        bak(f"{dil}: yazılan pencerede kalır", B.input_value("#noteText") == "B kısa", B.input_value("#noteText"))
        bak(f"{dil}: yeniden açınca güncel açıklama gelir", ac(B) == "A uzun\nikinci satır", B.input_value("#noteText"))
        bak(f"{dil}: yazılan metin de görünür", B.locator("#noteDraft").count() == 1 and B.input_value("#noteDraft") == "B kısa" and etiket in B.inner_text("#modal"), B.inner_text("#modal")[:200])
        bak(f"{dil}: artık kaydedilir", kaydet(B, "A uzun\nikinci satır\nB kısa"))
        bak(f"{dil}: kaydedilince taslak kalkar", ac(B) == "A uzun\nikinci satır\nB kısa" and B.locator("#noteDraft").count() == 0, B.input_value("#noteText"))
        bak(f"{dil}: tek sekmede art arda kayıt", kaydet(B, "son") and ac(B) == "son" and kaydet(B, ilk))
        b.close()
    t.close()
print("SONUÇ:", f"{len(hata)} hata" if hata else "hepsi geçti")
sys.exit(1 if hata else 0)
