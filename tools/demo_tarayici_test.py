"""Tarayıcı demosunun uçtan uca denemesi (Playwright Chromium + Pyodide).

Birim testlerinin göremediği akışlar: pencere içi ilerleme ve hata, sayfa yenileme ve dil değişiminde kayıtların
korunması, eksik kaynakta ekran metinleri, Escape ile kapanan açıklama penceresi.

    python tools/demo_tarayici_test.py                      # Pyodide demo/pyodide/ altından, dış ağ kapalı
    python tools/demo_tarayici_test.py --bolum telefon      # yalnız bir bölüm

Sayfanın kendi adresi dışındaki her istek engellenir: demo dış ağa bağımlı kalırsa deneme açılmaz.
"""

import argparse
import functools
import http.server
import re
import shutil
import sys
import tempfile
import threading
import time
import traceback
from pathlib import Path

from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parents[1]
WORKER_CSP = re.search(r"^/demo/worker\.js\n  Content-Security-Policy: (.+)$", (ROOT / "_headers").read_text(encoding="utf-8"), re.M)[1]
ORNEK = ROOT / "python" / "ornek"
sonuclar = []


def kontrol(ad, kosul, ayrinti=""):
    sonuclar.append(bool(kosul))
    print(("  tamam  " if kosul else "  HATA   ") + ad + ("" if kosul else f" → {ayrinti}"), flush=True)


def bekle(p, kosul, sure=120):
    """Sayfada JS koşulu doğru olana kadar bekler (wait_for_function, demonun CSP'sinde eval ister)."""
    son = time.monotonic() + sure
    while not p.evaluate(f"() => Boolean({kosul})"):
        if time.monotonic() > son:
            raise TimeoutError(kosul)
        p.wait_for_timeout(100)


def sunucu(kok, port):
    class Sessiz(http.server.SimpleHTTPRequestHandler):
        def log_message(self, *a):
            pass

        def end_headers(self):   # canlıdaki _headers kuralı
            if self.path.split("?")[0] == "/demo/worker.js":
                self.send_header("Content-Security-Policy", WORKER_CSP)
            super().end_headers()

    s = http.server.ThreadingHTTPServer(("127.0.0.1", port), functools.partial(Sessiz, directory=str(kok)))
    threading.Thread(target=s.serve_forever, daemon=True).start()
    return s


class Demo:
    def __init__(self, sayfa, adres):
        self.p, self.adres = sayfa, adres
        sayfa.set_default_timeout(120_000)

    def ac(self, dil="tr"):
        self.p.goto(self.adres + f"&lang={dil}")
        self.hazir()

    def hazir(self):
        self.p.wait_for_selector(".top3, .cards", state="attached")
        bekle(self.p, "!document.body.classList.contains('loading')")
        # Açılışta ilk ekran hafif sonuçla çizilir, tam sonuç arkadan iner (python/web/app.js refresh)
        bekle(self.p, "!document.body.classList.contains('tam-bekleniyor')")

    def metin(self, secici="#content"):
        return self.p.locator(secici).inner_text()

    def sayfa(self, kimlik):
        self.p.click(f'#nav [data-page="{kimlik}"]')

    def kaynak(self, alan, yol):
        """Kaynaklar penceresinde bir alanı dosya seçiciyle doldurur ve yeniler; sonuç metnini döndürür."""
        self.p.click("#sourceBtn")
        self.p.wait_for_selector("#costFolder")
        onceki = self.p.input_value(f"#{alan}")
        with self.p.expect_file_chooser() as secici:
            self.p.click(f'[data-pick="{alan}"]')
        secici.value.set_files(str(yol))
        bekle(self.p, f"document.querySelector('#{alan}').value !== {onceki!r}")
        self.p.click("#saveLocationsBtn")
        self.p.wait_for_selector("#modalBody .path-result, #modalBody [role=alert]")
        return self.metin("#modalBody")

    def odak(self):
        """Odaktaki öğe: kimliği ya da data-* değerleri, yoksa etiketi."""
        return self.p.evaluate("() => { const e = document.activeElement; return e.id || Object.values(e.dataset).join(':') || e.tagName; }")

    def kapat(self):
        self.p.click("#modalClose")


def ornek_klasor(hedef, sil=(), hucre=None):
    shutil.copytree(ORNEK / "maliyet", hedef)
    for ad in sil:
        (hedef / ad).unlink()
    if hucre:
        sys.path.insert(0, str(ROOT / "python"))
        from bootstrap import dependencies

        dependencies()
        from openpyxl import load_workbook

        yol = hedef / "Ekim 2026 - Dosya 1.xlsx"
        kitap = load_workbook(yol)
        for adres, deger in hucre.items():
            kitap["Giriş"][adres] = deger
        kitap.save(yol)
    return hedef


def temel(d, soru):
    """Örnek veri: arama, personel, filtre sayacı, açıklama yazma / yükleme, yenileme ve dil değişimi."""
    p = d.p
    d.ac()
    d.sayfa("priority")
    kontrol("örnekte 234 aşım kaydı", "234" in d.metin(".cards"))
    p.fill("#prioritySearch", "yerlestirme")
    kontrol("Türkçe harfsiz arama 26 kayıt bulur", p.locator("#content .note-button").count() == 26, p.locator("#content .note-button").count())
    p.fill("#prioritySearch", "zzz")
    kontrol("sonuç yokken 'aşım yok' denmez", "Aramaya uyan kayıt yok: zzz" in d.metin() and "Seçimde bütçe aşımı yok" not in d.metin())
    p.fill("#prioritySearch", "")
    kontrol("olmayan menüye yönlendirme yok", "Ayarlar › Rapor" not in d.metin() and "karsilastirma_butcesi" in d.metin())
    d.sayfa("staff")
    kontrol("kaynakta olmayan personel bütçesi etiketli", d.metin().count("Çizgide kullanılan gösterge bütçesi: Personel 2") == 2, d.metin()[:300])
    p.click('[data-mode="staff"][data-value="totals"]')
    kontrol("aylık adet toplamı adam-ay birimiyle", "adam-ay" in d.metin(".context") and "11.028" in d.metin())
    p.click('[data-mode="staff"][data-value="averages"]')
    kontrol("aylık ortalama görünümü", "1.103" in d.metin() and "11.028" not in d.metin())
    p.click("#filterToggle")
    p.click('[data-filter-all="manager"]')
    p.check('[data-filter="manager"][data-index="0"]')
    bekle(p, "document.querySelector('#selectionCaption').textContent.startsWith('3 bölüm')")
    kontrol("bölüm sayacı bütün filtrelerden sonra", "3/12 bölüm" in d.metin("#filterSummary"), d.metin("#filterSummary"))
    p.click("#resetBtn")
    bekle(p, "document.querySelector('#selectionCaption').textContent.startsWith('12 bölüm')")

    d.sayfa("general")
    p.locator(".top3 [data-note]").first.click()
    p.click("#saveNoteBtn")
    p.wait_for_selector("#modalBody [role=alert]")
    kontrol("boş açıklama kaydedildi denmez", "Önce açıklamayı yazın." in d.metin("#modalBody"))
    p.fill("#noteText", "BENIM YORUMUM")
    soru.update(cevap=False, sayi=0)
    p.press("#noteText", "Escape")
    kontrol("Escape yazılan açıklamayı sormadan silmez", soru["sayi"] == 1 and p.input_value("#noteText") == "BENIM YORUMUM", soru)
    p.click("#modalClose")
    kontrol("× yazılan açıklamayı sormadan silmez", soru["sayi"] == 2 and p.locator("#modal").evaluate("e => e.open"), soru)
    p.click("#saveNoteBtn")
    p.wait_for_selector("text=Açıklama kaydedildi.")
    kontrol("kayıt iletisi yalnız bu sekme olduğunu söyler", "yalnız bu sekmede" in d.metin("#toast"))
    kontrol("kayıttan sonra soru çıkmaz", soru["sayi"] == 2)
    d.sayfa("priority")
    with p.expect_file_chooser() as secici:
        p.click("#importNotesBtn")
    secici.value.set_files(str(ORNEK / "aciklama" / "Aciklama_Ornek_Mudurluk_02.xlsx"))
    p.wait_for_selector("#modalBody .path-result")
    kontrol("yükleme, yazılmış açıklamayı korur ve söyler", "5 bölüm–gider açıklaması yüklendi" in d.metin("#modalBody") and "1 mevcut açıklama korundu: Yerleştirme / Ücret giderleri" in d.metin("#modalBody"), d.metin("#modalBody"))
    d.kapat()
    kontrol("yazılan açıklama ekranda", "BENIM YORUMUM" in d.metin())

    p.click('#filters [data-filter-all="month"]') if p.locator('#filters [data-filter-all="month"]').inner_text() == "Temizle" else None
    for i in range(12):
        p.set_checked(f'[data-filter="month"][data-index="{i}"]', i == 9)
    bekle(p, "document.querySelector('#selectionCaption').textContent.endsWith('· Ekim')")
    p.click("#saveFiltersBtn")
    p.wait_for_selector("text=Ortak seçimler")
    p.click("#workspaceBtn")
    p.wait_for_selector("#viewName", state="attached")
    p.locator("summary", has_text="Kayıtlı görünümler").click()
    p.fill("#viewName", "Yalnız Ekim")
    p.click("#saveViewBtn")
    bekle(p, "[...document.querySelectorAll('#savedView option')].some(o => o.textContent === 'Yalnız Ekim')")
    d.kapat()
    p.reload()
    d.hazir()
    kontrol("yenileme kayıtlı seçimi korur", "· Ekim" in d.metin("#selectionCaption"), d.metin("#selectionCaption"))
    p.click("#workspaceBtn")
    p.wait_for_selector("#savedView", state="attached")
    kontrol("yenileme kayıtlı görünümü korur", "Yalnız Ekim" in p.locator("#savedView").text_content())
    d.kapat()
    p.click("#resetBtn")
    bekle(p, "document.querySelector('#selectionCaption').textContent.includes('Ocak')")
    d.sayfa("priority")
    kontrol("yenileme açıklamaları korur", "BENIM YORUMUM" in d.metin() and "6 kayıtlı açıklama" in d.metin())
    aylar_ve_yillar(d)
    d.sayfa("priority")
    p.click(".lang-switch")
    p.wait_for_url("**lang=en**")
    d.hazir()
    kontrol("dil değişince sayfa, dönem ve açıklama taşınır", d.metin("#pageTitle") == "Variance priorities" and "BENIM YORUMUM" in d.metin() and "January" in d.metin("#selectionCaption"), d.metin("#pageTitle") + d.metin("#selectionCaption"))


def klavye(d):
    """Klavye ve ekran okuyucu: odak yeniden çizimde kaybolmaz; grafik, pencere ve açma düğmeleri adlıdır."""
    p = d.p
    d.sayfa("general")
    p.focus('#nav [data-page="detail"]')
    p.keyboard.press("Enter")
    kontrol("sayfa değişince odak başlıkta", d.odak() == "pageTitle", d.odak())
    grup = p.locator("#content [data-group]").first
    ad = grup.get_attribute("data-group")
    kontrol("gider grubunu açan düğme adıyla okunur", grup.get_attribute("aria-label") == ad + " · alt giderler", grup.get_attribute("aria-label"))
    grup.focus()
    p.keyboard.press("Enter")
    kontrol("grup açılınca odak düğmede kalır", d.odak() == ad and p.locator("#content tr.detail").count() > 0, d.odak())
    p.keyboard.press("Enter")
    if p.locator("#filterToggle").get_attribute("aria-expanded") == "false":
        p.click("#filterToggle")
    p.focus('[data-filter="month"][data-index="9"]')
    p.keyboard.press("Space")
    bekle(p, "!document.querySelector('#selectionCaption').textContent.includes('Ekim')")
    kontrol("ay işaretlenince odak kutuda kalır", d.odak() == "month:9", d.odak())
    p.keyboard.press("Space")
    bekle(p, "document.querySelector('#selectionCaption').textContent.includes('Ekim')")
    p.click("#workspaceBtn")
    p.wait_for_selector("#traceBtn")
    kontrol("pencerenin erişilebilir adı başlığı", p.get_by_role("dialog", name="Çalışma merkezi").count() == 1)
    d.kapat()
    for kimlik, sayi in (("general", 3), ("staff", 4)):
        d.sayfa(kimlik)
        adlar = p.locator("#content [data-chart] svg").evaluate_all("e => e.map((x) => x.getAttribute('aria-label'))")
        kontrol(f"grafik adları ayrı ({kimlik})", len(adlar) == sayi == len(set(adlar)), adlar)
    tablo = p.locator("#content .sr-only table").first.text_content()
    kontrol("grafiğin değerleri ekran okuyucu tablosunda", "Personel 1 · grafik verileri" in tablo and "1.103" in tablo, tablo[:200])
    kontrol("çubuk üstündeki bütçe etiketi beyaz zeminli", "stroke" in p.locator(".on-bar").first.evaluate("e => getComputedStyle(e).paintOrder") and p.locator(".on-bar").first.evaluate("e => getComputedStyle(e).stroke") == "rgb(255, 255, 255)")


def aylar_ve_yillar(d):
    """Başka ay seçimine yazılmış açıklamalar, toplu düzenleme, önceki yıl karşılaştırması."""
    p = d.p
    d.sayfa("priority")
    p.click('[data-comments="review"]')
    p.wait_for_selector("#commentRows textarea")
    kontrol("toplu düzenleme bu dönemin açıklamalarını açar", p.locator("#commentRows textarea:enabled").count() == 6, p.locator("#commentRows textarea").count())
    alan = p.locator("#commentRows tr", has_text="Yerleştirme").locator("textarea").filter(has_text="BENIM YORUMUM")
    alan.fill("BENIM YORUMUM, toplu düzenlendi")
    p.click("#commentSaveBtn")
    p.wait_for_selector("text=1 açıklama işlendi.")
    d.kapat()
    kontrol("toplu düzenlenen metin ekranda", "BENIM YORUMUM, toplu düzenlendi" in d.metin())
    p.uncheck('[data-filter="month"][data-index="9"]')
    p.wait_for_selector("text=6 açıklama başka ay seçiminde kayıtlı: Ocak–Ekim.")
    kontrol("başka ay seçimindeki açıklamalar anılır", "0 kayıtlı açıklama" in d.metin())
    p.click("[data-note-months]")
    bekle(p, "document.querySelector('#content').innerText.includes('6 kayıtlı açıklama')")
    kontrol("tek tıkla o ay seçimine dönülür", "BENIM YORUMUM" in d.metin())
    p.click('[data-filter-all="year"]')  # yalnız bütçe yılı seçili → Tümü
    bekle(p, "document.querySelector('#selectionCaption').textContent.includes('2024, 2025, 2026')")
    kontrol("yılda Tümü gerçekten bütün yılları seçer", "bütçe karşılaştırması yok" in d.metin("#filterSummary"), d.metin("#filterSummary"))
    p.click('[data-filter-all="year"]')
    p.locator('#filters label', has_text="2024").locator("input").check()
    bekle(p, "document.querySelector('#selectionCaption').textContent.includes('· 2024 ·')")
    d.sayfa("general")
    ana = d.metin()
    kart = p.locator(".card", has_text="Önceki yıla göre iyileşme").inner_text()
    kontrol("2024 OPEX / ciro önceki yılla karşılaştırılır", "%" in kart, kart)
    d.sayfa("unit")
    kontrol("2024 birim maliyeti 2023 ile karşılaştırılır", "2023 Gerçekleşen BM" in d.metin() and "Endekslenmiş 2023 BM" in d.metin() and "2024 Bütçe BM" not in d.metin(), d.metin()[:300])
    p.click("#reportBtn")
    kontrol("bütçesi olmayan rapor yılı baştan söylenir", "2024 yılının bütçesi bu kaynakta yok" in d.metin("#reportYearNote"), d.metin("#modalBody")[:300])
    d.kapat()
    p.click("#resetBtn")
    bekle(p, "document.querySelector('#selectionCaption').textContent.includes('· 2026 ·')")


def genislik(d):
    """Grafikler kartın genişliğine sığar: kapanış ayı kesilmez."""
    p = d.p
    for w in (1440, 1280):
        p.set_viewport_size({"width": w, "height": 900})
        for kimlik in ("general", "staff"):
            d.sayfa(kimlik)
            p.wait_for_timeout(300)
            tasan = p.locator("[data-chart]").evaluate_all("e => e.filter((x) => x.scrollWidth > x.clientWidth + 1).length")
            son = p.locator("[data-chart] svg").last.evaluate("e => [...e.querySelectorAll('text')].some((t) => t.textContent === 'Eki')") if kimlik == "staff" else True
            kontrol(f"{w} px {kimlik}: on ay kaydırmadan görünür", tasan == 0 and son, tasan)


def telefon(d):
    """390 px: yana taşma yok, yazılar okunur, dil ve doğrulama düğmeleri erişilir."""
    p = d.p
    p.goto(d.adres + "&lang=tr")
    p.click(".demo-start")
    d.hazir()
    for kimlik in ("general", "staff", "transactions", "detail", "departments", "unit", "priority"):
        d.sayfa(kimlik)
        p.wait_for_timeout(200)
        en = p.evaluate("() => document.documentElement.scrollWidth")
        yazi = p.evaluate("() => Math.min(99, ...[...document.querySelectorAll('[data-chart] svg text')].map((e) => e.getBoundingClientRect().height))")
        kontrol(f"telefonda {kimlik} yana taşmaz, grafik yazısı küçülmez", en <= 390 and yazi >= 12, (en, yazi))
        if kimlik == "general":
            kutu = p.locator("[data-chart]").last.evaluate("e => [e.scrollLeft + e.clientWidth, e.scrollWidth]")
            kontrol("telefonda aylık grafik kapanış ayıyla açılır", kutu[0] >= kutu[1] - 1, kutu)
        if kimlik == "detail":
            # Üçüncü sayı (bütçe − gerçekleşen) kaydırmadan görünür
            sag = p.locator("#content tr.group td:nth-child(4)").first.evaluate("e => { const r = document.createRange(); r.selectNodeContents(e); return [r.getBoundingClientRect().right, e.closest('.scroll-table').getBoundingClientRect().right]; }")
            kontrol("telefonda Detay durum sapması görünür", sag[0] <= sag[1] + 1, sag)
        if kimlik == "priority":
            kutu = p.locator(".cards-on-phone td.bad").first.bounding_box()
            kontrol("telefonda sapma cümlesi ekranda", kutu["x"] >= 0 and kutu["x"] + kutu["width"] <= 390, kutu)
    kontrol("telefonda dil ve doğrulama düğmeleri görünür", p.locator(".lang-switch").is_visible() and p.locator("#auditBtn").is_visible())
    p.click("#workspaceBtn")
    p.wait_for_selector("#workspaceSourcesBtn")
    kutu = p.locator("#workspaceSourcesBtn").bounding_box()
    pencere = p.locator("#modal").bounding_box()
    kontrol("telefonda Çalışma merkezi düğmesi pencerenin içinde", kutu["x"] >= pencere["x"], (kutu, pencere))
    d.kapat()


def sekme(d):
    """Kayıtlar sekmeye özeldir: yeni sekme temiz açılır, kapanan sekmenin dosyaları sonraki açılışta silinir."""
    oturumlar = """() => new Promise((tamam) => { const i = indexedDB.open("butce-demo");
      i.onsuccess = () => { const k = i.result.transaction("dosya").objectStore("dosya").getAllKeys();
        k.onsuccess = () => { i.result.close(); tamam([...new Set(k.result.map(([id]) => id))]); }; }; })"""
    eski = d.p.evaluate(oturumlar)
    ikinci = d.p.context.new_page()
    yeni = Demo(ikinci, d.adres)
    yeni.ac()
    yeni.sayfa("priority")
    kontrol("yeni sekme temiz açılır, açık sekmenin kaydı durur", "0 kayıtlı açıklama" in yeni.metin() and yeni.p.evaluate(oturumlar) == eski, eski)
    d.p.close()
    # page.close() kapanan sekmenin Web Lock'u bırakılmadan döner (Chromium'da birkaç yüz ms sürer). Hemen yenilenirse
    # bridge.js eski kilidi hâlâ tutulur görür ve eski sekmeyi açık sayar. Gerçek kullanımda kapatma ile yeni açılış
    # arasında bu süre hep geçer; test de kilit bırakılana kadar bekler (sabit süre değil, kilit sorgusu).
    kilitli = "async () => (await navigator.locks.query()).held.some((l) => l.name === 'butce-demo-' + %r)"
    son = time.monotonic() + 30
    while any(ikinci.evaluate(kilitli % i) for i in eski):
        if time.monotonic() > son:
            raise TimeoutError("kapanan sekmenin kilidi bırakılmadı")
        ikinci.wait_for_timeout(100)
    ikinci.reload()
    yeni.hazir()
    kontrol("kapanan sekmenin dosyaları silinir", not set(eski) & set(ikinci.evaluate(oturumlar)), ikinci.evaluate(oturumlar))


def ingilizce(d):
    """İngilizce arayüzde sunucu iletileri."""
    p = d.p
    kontrol("demo bandı İngilizce", "Synthetic data" in d.metin(".demo-banner") and "Privacy" in d.metin(".demo-banner"), d.metin(".demo-banner"))
    p.click("#mergeNotesBtn")
    p.click("#mergeRunBtn")
    kontrol("boş birleştirme formu ne eksik söyler, alanlar kalır", "Choose the general report." in d.metin("#modalBody") and p.locator("#mergeGeneral").count() == 1, d.metin("#modalBody")[:200])
    d.kapat()
    p.click("#sourceBtn")
    p.fill("#closingMonth", "13")
    p.click("#saveLocationsBtn")
    p.wait_for_selector("#modalBody [role=alert]")
    kontrol("geçersiz kapanış iletisi İngilizce, form yerinde", "Invalid source close." in d.metin("#modalBody") and p.input_value("#closingMonth") == "13", d.metin("#modalBody")[:200])
    p.fill("#closingMonth", "11")
    p.click("#saveLocationsBtn")
    p.wait_for_selector("#modalBody [role=alert]")
    kontrol("verisi olmayan kapanış iletisi İngilizce", "There is no readable actual data" in d.metin("#modalBody"), d.metin("#modalBody")[:200])
    d.kapat()
    with p.expect_file_chooser() as secici:
        p.click("#importNotesBtn")
    secici.value.set_files(str(ORNEK / "Kontrol.xlsx"))
    p.wait_for_selector("#modalBody [role=alert]")
    kontrol("yanlış dosya iletisi İngilizce, dosya adıyla", "not a report made by the app (no report ID): Kontrol.xlsx" in d.metin("#modalBody"), d.metin("#modalBody")[:200])
    d.kapat()
    p.click("#carryPreviousBtn")
    p.wait_for_selector("#commentFilesBtn")
    with p.expect_file_chooser() as secici:
        p.click("#commentFilesBtn")
    secici.value.set_files(str(ORNEK / "onceki_yorumlar" / "Onceki_2026_09_Mudurluk_01.xlsx"))
    bekle(p, "/past comments brought in/.test(document.querySelector('#toast').textContent)")
    # Liste iletiden sonra yeniden açılır: bekleyen yorum geldiği için süzgeç "bekleyenler"e döner
    bekle(p, "document.querySelector('#commentFilter')?.value === 'pending' && document.querySelector('#commentRows textarea')")
    kontrol("geçmiş yorum iletisi İngilizce", True)
    d.kapat()
    p.click("#reportBtn")
    p.click("#createReportsBtn")
    p.wait_for_selector("#modalBody .progress", timeout=3000)
    kontrol("rapor üretilirken pencerede ilerleme var, düğme yok", p.locator("#createReportsBtn").count() == 0 and "Calculating in your browser" in d.metin("#modalBody"), d.metin("#modalBody"))
    p.wait_for_selector("#modalBody .path-result")
    kontrol("rapor sonucu İngilizce", "5 reports created." in d.metin("#modalBody") and "Saved in:" in d.metin("#modalBody"), d.metin("#modalBody")[:300])
    d.kapat()


def eksik(d, gecici):
    """Eksik dosya ve boş hücre: ekran eksik bölümü adıyla yazar, kısmi sonucu tam göstermez."""
    p = d.p
    d.ac()
    sonuc = d.kaynak("costFolder", ornek_klasor(gecici / "eksik", sil=["Ekim 2026 - Dosya 4.xlsx"]))
    kontrol("yenileme sonucu eksik bölümleri söyler", "9/12 bölüm okundu." in sonuc and "Toplama, Paketleme, Yükleme" in sonuc and "33 açık konu" in sonuc, sonuc)
    d.kapat()
    ana = d.metin()
    kontrol("OPEX / ciro kısmi oran göstermez", "14,46" not in ana and "Oran hesaplanamadı" in ana and "Gerçekleşen gideri eksik bölüm: Toplama" in ana, ana[:600])
    kontrol("başlık eksik kaynağı yazar", "Kapanış kaynağı eksik: Toplama" in d.metin("#filterSummary"), d.metin("#filterSummary"))
    p.click("#reportBtn")
    p.wait_for_selector("#reportIssues .notice")
    kontrol("rapor penceresi açık konuları baştan söyler", "33 açık konu" in d.metin("#reportIssues"))
    d.kapat()
    p.click("#workspaceBtn")
    p.click("#traceBtn")
    p.wait_for_selector("#traceRunBtn")
    kontrol("kaydet ve yenile sonrası hesap izi açılır", True)
    d.kapat()
    d.kaynak("costFolder", ornek_klasor(gecici / "bos", hucre={"EI67": None}))
    d.kapat()
    ana = d.metin()
    kontrol("boş hücrede 'aşım yok' denmez", "kaydı yok" not in ana and "Tüm aşımlar (233)" in ana and "Eksik veri nedeniyle sıralanamayan 1" in ana, ana[:500])
    kontrol("bütçe ve kısmi gerçekleşen etiketli", "3.440,94" in ana and "11/12 bölümün toplamı" in ana and "Eksik: Giriş" in ana, ana[:900])
    p.locator("#messages [data-audit]").first.click()
    kontrol("uyarı Doğrulama ve revizyonlar penceresini açar", d.metin("#modalTitle") == "Doğrulama ve revizyonlar")
    d.kapat()
    p.locator("#messages [data-issues]").first.click()
    p.wait_for_selector("text=Tutar hücresi boş")
    kontrol("boş hücre adresiyle listelenir", "EI67" in d.metin("#modalBody"))
    d.kapat()
    p.click("#filterToggle") if p.locator("#filterToggle").get_attribute("aria-expanded") == "false" else None
    p.click('[data-filter-all="month"]')
    p.click('[data-filter-all="month"]')
    kontrol("ayda Tümü kapanışa kadarki ayları seçer, başlık da öyle yazar", "Ocak–Ekim 2026" in d.metin("#filterSummary"), d.metin("#filterSummary"))
    bekle(p, "document.querySelector('#selectionCaption').textContent.endsWith('Ekim')")
    p.check('[data-filter="month"][data-index="10"]')
    p.wait_for_selector("text=Kapanıştan sonraki ay seçili")
    ana = d.metin()
    kontrol("kapanıştan sonraki ayda sıralama yapılmadığı yazar", "Eksik veri nedeniyle sıralanamadı." in ana and "kaydı yok" not in ana, ana[:400])
    bozuk = ornek_klasor(gecici / "bozuk")
    (bozuk / "Ekim 2026 - Dosya 6.xlsx").write_text("Excel değil", encoding="utf-8")
    sonuc = d.kaynak("costFolder", bozuk)
    kontrol("okunamayan dosya adıyla yazılır, diğerleri okunur", "12/12 bölüm okundu." in sonuc and "Dosya okunamadı: Ekim 2026 - Dosya 6.xlsx" in sonuc, sonuc)


def guvenlik(d):
    """Bağlantıyla verilen adresten kod yüklenmez (Aralık 2026: ?pyodide=… her adresi kabul ediyordu)."""
    istekler = []
    d.p.on("request", lambda r: istekler.append(r.url))
    d.adres += "&pyodide=https://kotu.example/"
    d.ac()
    dis = [u for u in istekler if "kotu.example" in u.split("?")[0]]
    kontrol("bağlantıdaki yabancı motor adresi yok sayılır, demo açılır", not dis, dis)
    kontrol("Python motoru kendi adresimizden gelir", any("/demo/pyodide/" in u and u.endswith(".wasm") for u in istekler))


def acilis_dili(d):
    """Yeni sekmede İngilizce açılış (1 Ocak 2027): betikler defer oldu, katalog ve dil demo/i18n-yukle.js'ten. Önceden motor
    masaüstünde dil ayarlanmadan başlıyor, İngilizce açılış Türkçe örnekle açılıyordu; dil değişimi aynı oturumun dilini korur."""
    p = d.p.context.new_page()
    isciler, hatalar = [], []
    p.on("worker", lambda w: isciler.append(w.url))
    p.on("console", lambda m: hatalar.append(m.text) if m.type == "error" else None)
    Demo(p, d.adres).ac("en")
    kontrol("İngilizce açılışta motor İngilizce başlar", any("lang=en" in u for u in isciler), isciler)
    kontrol("İngilizce açılışta arayüz İngilizce", p.inner_text("#pageTitle") == "Overview" and "Running in your browser" in p.inner_text(".sidebar-bottom"), p.inner_text("#pageTitle"))
    kontrol("açılışta konsol ve CSP hatası yok", not hatalar, hatalar[:3])
    p.close()


def kesinti(d):
    """Motor inerken bağlantı koparsa "yükleniyor" yazısı kalmaz (22 Aralık 2026: Pyodide hatayı yutup hiç dönmüyordu)."""
    d.p.route("**/*.wasm", lambda r: r.abort())
    d.p.goto(d.adres + "&lang=tr")
    try:
        d.p.wait_for_selector("#demoLoader.error", timeout=20_000)
    except Exception:
        pass
    yazi = d.p.inner_text("#demoLoader")
    kontrol("motor indirmesi kesilince ekran bunu söyler", "indirilemedi" in yazi, yazi[:200])


def main():
    a = argparse.ArgumentParser()
    a.add_argument("--port", type=int, default=0)
    a.add_argument("--gorsel", type=Path, help="yarıda kalan bölümün ekran görüntüsü bu klasöre yazılır")
    a.add_argument("--bolum", action="append", choices=["örnek", "ekran", "eksik", "guvenlik", "kesinti", "telefon"], help="yalnız bu bölüm")
    a = a.parse_args()
    with tempfile.TemporaryDirectory() as t, sync_playwright() as pw:
        t = Path(t)
        kok = t / "kok"
        kok.mkdir()
        for ad in ("demo", "python"):
            (kok / ad).symlink_to(ROOT / ad)
        s = sunucu(kok, a.port)
        taban = f"http://localhost:{s.server_port}/"
        adres = taban + "demo/?x=1"
        tarayici = pw.chromium.launch()
        try:
            soru = {"cevap": True, "sayi": 0}

            def iletisim(dialog):
                soru["sayi"] += 1
                dialog.accept() if soru["cevap"] else dialog.dismiss()

            hatalar = []
            bolumler = (
                ("örnek", {"width": 1280, "height": 900}, (lambda d: temel(d, soru), ingilizce, sekme)),
                ("ekran", {"width": 1280, "height": 900}, (lambda d: d.ac(), klavye, genislik)),
                ("eksik", {"width": 1280, "height": 900}, (lambda d: eksik(d, t),)),
                ("guvenlik", {"width": 1280, "height": 900}, (guvenlik, acilis_dili)),
                ("kesinti", {"width": 1280, "height": 900}, (kesinti,)),
                ("telefon", {"width": 390, "height": 844}, (telefon,)),
            )
            for bolum, boyut, adimlar in bolumler:
                if a.bolum and bolum not in a.bolum:
                    continue
                print(f"== {bolum}", flush=True)
                baglam = tarayici.new_context(viewport=boyut)
                baglam.route(lambda url: not url.startswith(taban), lambda yol: yol.abort())
                sayfa = baglam.new_page()
                sayfa.on("dialog", iletisim)
                sayfa.on("pageerror", lambda e: hatalar.append(str(e)))
                try:
                    for adim in adimlar:
                        adim(Demo(baglam.pages[-1], adres))
                except Exception:  # bir bölüm yarıda kalsa da ötekiler denensin; neden ve ekran görüntüsü kalsın
                    kontrol(f"{bolum} bölümü tamamlandı", False, traceback.format_exc())
                    if a.gorsel and baglam.pages:
                        a.gorsel.mkdir(parents=True, exist_ok=True)
                        baglam.pages[-1].screenshot(path=str(a.gorsel / f"{bolum}.png"), timeout=10_000)
                soru.update(cevap=True, sayi=0)
                baglam.close()
            kontrol("sayfada yakalanmamış hata yok", not hatalar, hatalar[:3])
        finally:
            tarayici.close()
            s.shutdown()
    print(f"{sum(sonuclar)}/{len(sonuclar)} kontrol geçti.")
    return 0 if all(sonuclar) else 1


if __name__ == "__main__":
    sys.exit(main())
