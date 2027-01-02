/*
 * Demonun açılış zincirini kısaltır (1 Ocak 2027). <head>'de öteki betiklerden önce, engelleyen tek küçük betik.
 *
 * Neden: sayfadaki <meta http-equiv="Content-Security-Policy"> Chrome'un önden tarayıcısını (preload scanner) kapatır;
 * engelleyen her <script src> bir öncekinin çalışması bitince istenir ve ilk boyamayı bekletir (yavaş 4G'de her biri
 * ~580 ms). Head'de üç engelleyen betik vardı: bridge.js, İngilizce katalog (i18n-en.js, Türkçe açılışta da iniyordu) ve
 * i18n.js. Yerel Lighthouse (gerçek kısıtlama): ayrıntı docs/TARAYICI_DEMOSU.md → "Açılış zinciri". CSP satırı bilerek durur.
 *
 * 1) İngilizce katalog yalnız İngilizce açılışta iner, `defer` ile. Etiket bu betiğin yerine yazıldığı için öteki defer
 *    betiklerden (bridge.js, i18n.js, app.js) önce ve sırayla çalışır; i18n.js kataloğu çalışınca okur (window.BUTCE_EN).
 *    Dil kuralı i18n.js ile aynı: adresteki ?lang=tr|en, yoksa saklanan seçim (localStorage "butce_dil"), yoksa Türkçe.
 *    Dil düğmesi sayfayı yeniden açtığı için sonradan yükleme gerekmez. Masaüstünde aynı işi python/web/ilk.js yapar.
 * 2) Defer betikler ilk boyamadan sonra çalışabilir: İngilizce açılışta demo/index.html'deki hazır Türkçe metinler bir an
 *    görünmesin diye burada küçük sözlükle çevrilir: ayrıştırma sürerken her karenin başında (requestAnimationFrame,
 *    boyamadan önce) ve ayrıştırma bitince. Chrome gövdeyi ayrıştırma bitmeden de boyayabilir; yalnız readystatechange'i
 *    beklemek Zimmet'te ve Arıza Defteri'nde ilk kareyi bazen Türkçe gösteriyordu. Sonrasını i18n.js devralır (sayfadaki
 *    metinleri bir kez tarar, sonra MutationObserver). Çeviri tekrar edilebilir: çevrilmiş metin sözlükte anahtar değildir.
 *    Sözlük, index.html'deki her hazır metni kapsamalı ve i18n.js'in çevirisiyle aynı olmalı (tools/demo-acilis-kontrol.mjs).
 */
(function () {
  "use strict";
  /* ACILIS_EN başı */
  var ACILIS_EN = {
    "Bütçe Sapması · Tarayıcı Demosu": "Budget Variance · Browser Demo",
    "Bütçe Sapması": "Budget Variance",
    "PYTHON · TARAYICI DEMOSU": "PYTHON · BROWSER DEMO",
    "ÇALIŞMA ALANI": "WORKSPACE",
    "Tarayıcınızda çalışıyor": "Running in your browser",
    "Dosyalar sunucuya gönderilmez.": "Files are never sent to a server.",
    "Doğrulama ve revizyonlar ↗": "Checks and revisions ↗",
    "OPERASYON & BÜTÇE": "OPERATIONS & BUDGET",
    "Genel durum": "Overview",
    "Kaynaklar hazırlanıyor…": "Preparing sources…",
    "Önceki ayın yorumlarını getir": "Bring last month's comments",
    "Çalışma merkezi": "Control center",
    "Kaynaklar": "Sources",
    "Tanımlar": "Definitions",
    "Seçimi kaydet": "Save selection",
    "Rapor oluştur ↗": "Create report ↗",
    "ORTAK SEÇİMLER": "SHARED FILTERS",
    "Tüm sayfalarla senkronize": "Synced across all pages",
    "Sıfırla": "Reset",
    "Bütçe Sapması · Demo": "Budget Variance · Demo",
    "Hazırlanıyor…": "Preparing…",
    "İlk açılışta Python motoru indirilir (yaklaşık 10 sn). Sonraki açılışlar daha hızlıdır.": "The Python engine is downloaded on first open (about 10 s). Later visits are faster.",
    "Hesaplanıyor…": "Calculating…",
    "Tarayıcı demosu": "Browser demo",
    "· Sentetik veri · Python kodu tarayıcınızda çalışır, dosyalar hiçbir yere gönderilmez.": "· Synthetic data · The Python code runs in your browser; files are sent nowhere.",
    "Tam sürümü indir →": "Download the full version →",
    "Gizlilik": "Privacy",
    "Dashboard sayfaları": "Dashboard pages",
    "Uygulamayı kapat": "Close the app",
    "Dashboard içeriği": "Dashboard content",
    "Pencereyi kapat": "Close the window"
  };
  /* ACILIS_EN sonu */
  var en = false;
  try {
    var q = new URLSearchParams(location.search).get("lang");
    en = q === "tr" || q === "en" ? q === "en" : localStorage.getItem("butce_dil") === "en";
  } catch (e) {}
  if (!en) return;
  document.documentElement.lang = "en"; // bridge.js motoru başlatırken dili buradan okur
  document.write('<script src="../python/web/i18n-en.js" defer><\/script>');
  var ATTRS = ["placeholder", "title", "aria-label", "alt"];
  var c = function (s) {
    var t = s.trim();
    return t && Object.prototype.hasOwnProperty.call(ACILIS_EN, t) ? s.replace(t, function () { return ACILIS_EN[t]; }) : s;
  };
  function cevir() {
    if (document.title && c(document.title) !== document.title) document.title = c(document.title);
    if (!document.body) return;
    var w = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
    while (w.nextNode()) {
      var n = w.currentNode;
      if (n.nodeType === 3) {
        var p = n.parentNode;
        if (p && p.nodeName !== "SCRIPT" && p.nodeName !== "STYLE" && c(n.nodeValue) !== n.nodeValue) n.nodeValue = c(n.nodeValue);
      } else {
        for (var i = 0; i < ATTRS.length; i++) {
          var v = n.getAttribute(ATTRS[i]);
          if (v && c(v) !== v) n.setAttribute(ATTRS[i], c(v));
        }
      }
    }
  }
  requestAnimationFrame(function kare() {
    cevir();
    if (document.readyState === "loading") requestAnimationFrame(kare);
  });
  document.addEventListener("readystatechange", function son() {
    document.removeEventListener("readystatechange", son);
    cevir();
  });
})();
