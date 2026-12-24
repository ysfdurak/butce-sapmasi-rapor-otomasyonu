/* Yeni sürüm haberi (python/guncelleme.py). Tarayıcı dışarı istek göndermez; denetimi izin verilince yerel Python yapar.
   İlk çizimden sonra ilk.js yükler. Tarayıcı demosunda yüklenmez (demo hep günceldir). app.js'teki $, api kullanılır. */
(function () {
  "use strict";
  const GECIKME_MS = 3000;
  const serit = $("#updateBar"),
    dugme = $("#updateBtn");
  if (!serit || !dugme) return;

  function goster(metin, ...dugmeler) {
    serit.replaceChildren();
    const yazi = document.createElement("span");
    yazi.textContent = metin;
    serit.append(yazi);
    for (const [ad, is, adres] of dugmeler) {
      const b = document.createElement(adres ? "a" : "button");
      b.textContent = ad;
      if (adres) Object.assign(b, { href: adres, target: "_blank", rel: "noopener noreferrer", className: "button-link" });
      else b.type = "button";
      b.addEventListener("click", () => {
        const odak = serit.contains(document.activeElement);
        serit.hidden = true;
        if (odak && !adres) dugme.focus(); // klavye kullanan sayfanın başına düşmesin
        if (is) sor(is);
      });
      serit.append(b);
    }
    serit.hidden = false;
  }
  function sonuc(r) {
    if (r.durum === "kapali") dugme.hidden = true;
    else if (r.durum === "sor")
      goster(
        "Haftada bir yeni sürüm var mı diye bakılsın mı? Yalnız sürüm numarası okunur; tutarlarınız ve dosyalarınız gönderilmez.",
        ["Evet, bak", "evet"],
        ["Hayır", "hayir"],
      );
    else if (r.durum === "yeni")
      goster(
        `Yeni sürüm var: ${r.yeni} (sizdeki ${r.surum}). Açıklamalarınız ve seçimleriniz için eski paketteki «kullanici» klasörünü yeni pakete kopyalayın.`,
        ["İndirme sayfasını aç", null, r.sayfa],
        ["Daha sonra"],
        ["Bu sürümü atla", "atla"],
      );
    else if (r.durum === "guncel") goster(`En güncel sürümü kullanıyorsunuz (${r.surum}).`, ["Kapat"]);
    else if (r.durum === "hata")
      goster("Yeni sürüm denetlenemedi. İnternet bağlantınızı denetleyin; program internetsiz de çalışır.", ["Kapat"]);
  }
  async function sor(eylem) {
    try {
      sonuc(await api("update", { eylem }));
    } catch (e) {
      if (eylem === "denetle") toast(e.message); // açılıştaki sessiz denetim kullanıcıyı durdurmaz
    }
  }
  dugme.addEventListener("click", async () => {
    dugme.disabled = true;
    await sor("denetle");
    dugme.disabled = false;
  });
  setTimeout(() => sor("acilis"), GECIKME_MS);
})();
