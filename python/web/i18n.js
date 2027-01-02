/*
 * Arayüz dili: Türkçe (varsayılan) ya da İngilizce. Seçim: adresteki ?lang=tr|en, yoksa tarayıcıda saklanan seçim.
 *
 * Kaynak kod Türkçe kalır; İngilizcede ekrana yazılan metin sözlükle (i18n-en.js) çevrilir.
 * Bir MutationObserver, sayfaya eklenen ya da değişen her metin düğümünü ve placeholder/title/aria-label
 * niteliğini boyamadan önce çevirir; app.js ve Python'a dokunmadan çalışır.
 *
 * Eşleştirme sırası: birebir → şablon ({n} sayı, {m} ay ya da ay listesi) → " · " parçaları → cümleler → "a: b".
 * Dosya adı ve yolu (.xlsx, C:\\, /home/…) çevrilmez: kaynak dosyaların gerçek adıdır.
 * Excel raporları Python'da üretildiği için Türkçe kalır (ekranda belirtilir).
 */
(function () {
  "use strict";
  let lang = "tr";
  try {
    const q = new URLSearchParams(location.search).get("lang");
    if (q === "tr" || q === "en") {
      lang = q;
      localStorage.setItem("butce_dil", q);
    } else if (localStorage.getItem("butce_dil") === "en") lang = "en";
  } catch (e) {}
  window.BUTCE_LANG = lang;
  window.BUTCE_LOCALE = lang === "en" ? "en-US" : "tr-TR";
  document.documentElement.lang = lang;

  const D = lang === "en" ? window.BUTCE_EN || {} : {};
  const has = (k) => Object.prototype.hasOwnProperty.call(D, k);
  const M = "Ocak|Şubat|Mart|Nisan|Mayıs|Haziran|Temmuz|Ağustos|Eylül|Ekim|Kasım|Aralık|Oca|Şub|Mar|Nis|May|Haz|Tem|Ağu|Eyl|Eki|Kas|Ara";
  // Ay adı ya da virgülle ayrılmış ay listesi (bir yer tutucu), sayı ya da "1, 2, 3" sayı listesi (bir yer tutucu).
  // Sayının sondaki nokta/virgülü cümleye aittir.
  const NUM = "[-+−]?\\d(?:[\\d.,]*\\d)?";
  const TOKEN = new RegExp(`(?<!\\p{L})((?:${M})(?:, (?:${M}))*)(?!\\p{L})|${NUM}(?:, ${NUM})*`, "gu");
  // Dosya adı ve yol: "… .xlsx", "C:\\…", "/home/…" (12/12 gibi oranlar çevrilir)
  const SKIP = /\.xls[xm]?\b|\\|(^|\s)\/[\w.-]+\//i;

  function fill(template, tokens) {
    const left = { m: tokens.filter((t) => t[0] === "m"), n: tokens.filter((t) => t[0] === "n") };
    return template.replace(/\{([mn])\}/g, (_, k) => {
      const t = left[k].shift();
      return t ? t[1] : "";
    });
  }

  function template(t) {
    const tokens = [];
    const key = t.replace(TOKEN, (all, months) => {
      if (months) {
        tokens.push(["m", months.split(", ").map((m) => (has(m) ? D[m] : m)).join(", ")]);
        return "{m}";
      }
      tokens.push(["n", all]);
      return "{n}";
    });
    return tokens.length && has(key) ? fill(D[key], tokens) : null;
  }

  // Açık şablon: {s} kullanıcının adı ya da yolu (olduğu gibi kalır), {t} iletinin çevrilecek parçası, {n} sayı.
  // Adı içinde taşıyan ileti ("'Giriş' sayfası birden fazla dosyada var: …") düz sözlükle bulunamıyordu (24 Aralık 2026).
  const kacir = (x) => x.replace(/[.*+?^${}()|[\]\\/]/g, "\\$&");
  const ACIK = Object.keys(D).filter((k) => /\{[st]\}/.test(k)).map((k) => {
    const parca = k.split(/\{([nst])\}/), turler = parca.filter((_, i) => i % 2), sabit = parca.filter((_, i) => !(i % 2));
    const re = kacir(sabit[0]) + turler.map((x, i) => (x === "n" ? `(${NUM})` : "(.+?)") + kacir(sabit[i + 1])).join("");
    return { sabit: sabit.reduce((a, b) => (b.length > a.length ? b : a)), re: new RegExp(`^${re}$`, "u"), turler, en: D[k] };
  }).sort((a, b) => b.sabit.length - a.sabit.length);
  function acik(t, depth) {
    for (const a of ACIK) {
      const m = t.includes(a.sabit) && t.match(a.re);
      if (!m) continue;
      const kalan = { n: [], s: [], t: [] };
      a.turler.forEach((x, i) => kalan[x].push(x === "t" ? core(m[i + 1], depth + 1) : m[i + 1]));
      return a.en.replace(/\{([nst])\}/g, (_, x) => kalan[x].shift() ?? "");
    }
    return null;
  }

  function core(t, depth) {
    if (has(t)) return D[t];
    const ac = depth <= 4 ? acik(t, depth) : null;
    if (ac !== null) return ac;
    const bare = /[.:]$/.test(t) ? t.slice(0, -1) : t;
    if (bare !== t) {
      const whole = has(bare) ? D[bare] : template(bare);
      if (whole !== null) return whole + t.slice(-1);
    }
    if (t.startsWith("· ")) return "· " + core(t.slice(2).trim(), depth + 1);
    // "Kaydedilen klasör: /…", "Rapor kimliği yok: X.xlsx": baştaki etiket çevrilir, ad ya da yol olduğu gibi kalır
    if (SKIP.test(t) && depth <= 4 && t.includes(": ")) {
      const [head, rest] = [t.slice(0, t.indexOf(": ")), t.slice(t.indexOf(": ") + 2)];
      const label = SKIP.test(head) ? head : core(head, depth + 1);
      if (label !== head) {
        // "X.xlsx. Sonraki cümle" biçiminde dosya adından sonra gelen cümle de çevrilir
        const cut = rest.search(/(?<=\.xls[xm]?)\.\s/i);
        return label + ": " + (cut < 0 ? core(rest, depth + 1) : rest.slice(0, cut) + ". " + core(rest.slice(cut + 2).trim(), depth + 1));
      }
    }
    if (SKIP.test(t) || depth > 4) return t;
    const tpl = template(t);
    if (tpl !== null) return tpl;
    // "Storage Toplamı": müdürlük adı kullanıcının verisidir, yalnız ek çevrilir. Sözlükte yalnız örnek adların toplamı vardı;
    // İngilizce örnekle "Inbound Toplamı" kalıyordu (23 Aralık 2026).
    const toplam = t.match(/^(.+) Toplamı$/);
    if (toplam) return core(toplam[1], depth + 1) + " total";
    if (/ ·$/.test(t)) return core(t.slice(0, -2), depth + 1) + " ·";
    if (t.includes(" · ")) return t.split(" · ").map((p) => (p.trim() ? core(p.trim(), depth + 1) : p)).join(" · ");
    const sentences = t.split(/(?<=\.)\s+(?=\p{Lu}|\d)/u);
    if (sentences.length > 1) return sentences.map((p) => core(p, depth + 1)).join(" ");
    // "…, satır 4" ve "… (değer)": sondaki konum ya da değer korunur ("(Giriş: EI86)" içindeki iki nokta ayraç değildir)
    const tail = bare.match(/^([^:]+?) \(([^()]*)\)$/),
      tailHead = tail && core(tail[1], depth + 1);
    if (tail && tailHead !== tail[1]) return tailHead + ` (${tail[2]})` + t.slice(bare.length);
    const row = t.match(/^(.+), satır (\d+)$/);
    if (row) return core(row[1], depth + 1) + ", row " + row[2];
    const i = t.indexOf(": ");
    if (i > 0) return core(t.slice(0, i), depth + 1) + ": " + core(t.slice(i + 2), depth + 1);
    // Sondaki nokta ya da iki nokta en son atılır: önce atılırsa son cümle sözlükteki noktalı hâliyle eşleşmez
    if (/[.:]$/.test(t)) {
      const inner = core(t.slice(0, -1), depth + 1);
      if (inner !== t.slice(0, -1)) return inner + t.slice(-1);
    }
    // "Giriş, Tartım" gibi ad listesi: her parçanın karşılığı varsa
    if (t.includes(", ")) {
      const parts = t.split(", ");
      if (parts.every(has)) return parts.map((p) => D[p]).join(", ");
    }
    return t;
  }

  /** Metni seçili dile çevirir; Türkçede ya da karşılığı yoksa olduğu gibi döner. */
  function T(s) {
    if (lang !== "en" || typeof s !== "string") return s;
    const t = s.trim();
    if (!t || !/\p{L}/u.test(t)) return s;
    const r = core(t, 0);
    return r === t ? s : s.slice(0, s.indexOf(t)) + r + s.slice(s.indexOf(t) + t.length);
  }
  window.BUTCE_T = T;
  if (lang !== "en") return;

  const ATTRS = ["placeholder", "title", "aria-label", "alt"];
  const NO = new Set(["SCRIPT", "STYLE", "TEXTAREA", "CODE"]);
  // translate="no": kaynak dosyanın içeriği (hücre, sayfa ve dosya adı) dosyadaki hâliyle gösterilir.
  const own = (n) => (n.nodeType === 1 ? n : n.parentElement)?.closest('[translate="no"]');
  function textNode(n) {
    const p = n.parentNode;
    if (!p || NO.has(p.nodeName) || own(n)) return;
    const v = n.nodeValue;
    const r = T(v);
    if (r !== v) n.nodeValue = r;
  }
  function element(el) {
    if (el.nodeName === "SCRIPT" || el.nodeName === "STYLE") return;
    for (const a of ATTRS) {
      const v = el.getAttribute(a);
      if (v) {
        const r = T(v);
        if (r !== v) el.setAttribute(a, r);
      }
    }
  }
  function walk(root) {
    if (root.nodeType === 3) return textNode(root);
    if (root.nodeType !== 1) return;
    element(root);
    if (own(root)) return;
    // Önizlemedeki binlerce hücre tek tek denenmesin diye translate="no" alt ağacı baştan atlanır (öğenin kendi niteliği çevrilir).
    const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT, (n) => {
      if (n.nodeType === 1 && n.parentElement?.getAttribute("translate") === "no") return NodeFilter.FILTER_REJECT;
      return NodeFilter.FILTER_ACCEPT;
    });
    while (w.nextNode()) (w.currentNode.nodeType === 3 ? textNode : element)(w.currentNode);
  }
  new MutationObserver((records) => {
    for (const r of records) {
      if (r.type === "childList") r.addedNodes.forEach(walk);
      else if (r.type === "characterData") textNode(r.target);
      else if (r.type === "attributes") element(r.target);
    }
    if (document.title) {
      const t = T(document.title);
      if (t !== document.title) document.title = t;
    }
  }).observe(document.documentElement, { childList: true, subtree: true, characterData: true, attributes: true, attributeFilter: ATTRS });
  // Demo bu betiği `defer` ile yükler (demo/i18n-yukle.js, 1 Ocak 2027): o zaman gövde ayrıştırılmıştır ve gözlemci hazır
  // metinleri görmez, bir kez taranır. Masaüstünde engelleyen betiktir, gövde henüz yoktur.
  if (document.body) {
    walk(document.body);
    if (document.title && T(document.title) !== document.title) document.title = T(document.title);
  }

  // Tarayıcı iletileri (onay, uyarı) da çevrilsin
  const confirm0 = window.confirm.bind(window);
  const alert0 = window.alert.bind(window);
  window.confirm = (m) => confirm0(T(String(m)));
  window.alert = (m) => alert0(T(String(m)));
})();

/* Dil seçici: kenar çubuğunun altına "Türkçe / English" düğmesi */
document.addEventListener("DOMContentLoaded", () => {
  const box = document.querySelector(".sidebar-bottom");
  if (!box) return;
  const en = window.BUTCE_LANG === "en";
  const b = document.createElement("button");
  b.type = "button";
  b.className = "sidebar-link lang-switch";
  b.textContent = en ? "Türkçe" : "English";
  b.setAttribute("lang", en ? "tr" : "en");
  b.addEventListener("click", () => {
    const u = new URL(location.href);
    u.searchParams.set("lang", en ? "tr" : "en");
    window.dispatchEvent(new Event("butce:dil")); // app.js açık sayfayı ve seçimi saklar
    location.href = u.toString();
  });
  box.appendChild(b);
});
