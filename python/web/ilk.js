/*
 * Açılış zincirini kısaltır (21 Aralık 2026). <head>'de stilden önce, engelleyen küçük betik.
 * 1) İngilizce sözlük (i18n-en.js, ~75 KB) yalnız İngilizce açılışta iner; Türkçede her açılışta iniyor, app.js ile aynı
 *    hatta yarışıyordu. Dil kuralı i18n.js ile aynı: adresteki ?lang=tr|en, yoksa saklanan seçim (butce_dil). Dil düğmesi
 *    sayfayı yeniden açtığı için sonradan yükleme gerekmez. document.write: sözlük i18n.js'ten önce, sırayla çalışmalı.
 * 2) /api/meta ve ilk ekranın hafif sorgusu app.js inip çalışmayı beklemeden burada istenir; app.js init() bu yanıtları
 *    kullanır (window.BUTCE_META, window.BUTCE_ACILIS). Zincir app.js → meta → query (110 KB) idi: telefonda yavaş ağda ilk
 *    panel ~3,1 sn sonra çiziliyordu (ortak ekran testi, kayma).
 */
(function () {
  "use strict";
  var en = false;
  try {
    var q = new URLSearchParams(location.search).get("lang");
    en = q === "tr" || q === "en" ? q === "en" : localStorage.getItem("butce_dil") === "en";
  } catch (e) {}
  if (window.fetch) {
    var bos = function () {}; // hata app.js'te (api) işlenir
    window.BUTCE_META = window.fetch("/api/meta?lang=" + (en ? "en" : "tr"));
    window.BUTCE_META.catch(bos);
    // İlk ekranın hafif sonucu da meta'yı beklemeden: seçimi sunucu kurar (app.opening_query). Dil değişiminden sonraki
    // açılış ekrandaki seçimi taşır (butce.devir), o zaman istenmez.
    var devir = null;
    try {
      devir = sessionStorage.getItem("butce.devir");
    } catch (e) {}
    if (!devir) {
      window.BUTCE_ACILIS = window.fetch("/api/query?lang=" + (en ? "en" : "tr"), {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: '{"ozet":true,"acilis":true}',
      });
      window.BUTCE_ACILIS.catch(bos);
    }
  }
  // 3) Yeni sürüm haberi (guncelleme.js) ilk çizimden sonra iner; baştan inince telefonda ilk panel ~40 ms gecikiyordu
  //    (24 Aralık 2026). Kullanıcı düğmeye daha önce basarsa beklemeden iner ve basış kaybolmaz. İzin verilmeden bağlantı
  //    kurulmaz; kurum Baslat.bat yanındaki guncelleme.json ile kapatır.
  var istendi = false;
  function haber(tikla) {
    if (istendi) return;
    istendi = true;
    var s = document.createElement("script");
    s.src = "/guncelleme.js";
    s.onload = function () {
      if (tikla) document.getElementById("updateBtn").click();
    };
    document.head.appendChild(s);
  }
  document.addEventListener("click", function (e) {
    if (e.target.id === "updateBtn") haber(true);
  });
  window.addEventListener("load", function () {
    setTimeout(haber, 5000, false);
  });
  if (en) document.write('<script src="/i18n-en.js"><\/script>');
})();
