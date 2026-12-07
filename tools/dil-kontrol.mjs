// İngilizce arayüz katmanının (python/web/i18n.js + i18n-en.js) denetimi. Çalıştırma: node tools/dil-kontrol.mjs
// Tarayıcı nesneleri en az hâliyle taklit edilir; çevirinin kurallarını örnek ekran metinleriyle sınar.
import { readFileSync } from "node:fs";
import vm from "node:vm";
import assert from "node:assert/strict";

const kok = new URL("../python/web/", import.meta.url);
function yukle(lang) {
  const window = { alert() {}, confirm() { return true; } };
  const ctx = {
    window,
    location: { search: lang ? "?lang=" + lang : "", href: "http://x/" },
    localStorage: { getItem: () => null, setItem() {} },
    document: { documentElement: {}, addEventListener() {}, title: "" },
    MutationObserver: class { observe() {} },
    URLSearchParams,
    NodeFilter: {},
  };
  vm.createContext(ctx);
  for (const f of ["i18n-en.js", "i18n.js"]) vm.runInContext(readFileSync(new URL(f, kok), "utf8"), ctx);
  return window;
}

const tr = yukle("");
assert.equal(tr.BUTCE_LANG, "tr");
assert.equal(tr.BUTCE_T("Genel durum"), "Genel durum", "Türkçede metin değişmez");

const en = yukle("en");
const T = en.BUTCE_T;
const ornek = [
  ["Genel durum", "Overview"],
  ["  Sıfırla ", "  Reset "],
  ["Ekim 2026 kapanışı · 12 bölüm · 4 müdürlük", "October 2026 close · 12 departments · 4 divisions"],
  ["Ocak–Ekim 2026 · 12/12 bölüm · güncel bütçeyle karşılaştırma", "January–October 2026 · 12/12 departments · compared with the current budget"],
  ["12 bölüm · 2026 · Ocak, Şubat, Mart", "12 departments · 2026 · January, February, March"],
  ["Yerleştirme · Ücret giderleri: gerçekleşen gider, güncel bütçeyi 17.61 milyon TL aştı (%20.54)", "Put-away · Wages: actual cost exceeded the current budget by TL 17.61 million (20.54%)"],
  ["2026 Gerçekleşen · Şub: 356.39", "2026 Actual · Feb: 356.39"],
  ["2026 Şub: 1,100", "2026 Feb: 1,100"],
  ["Giriş, Tartım", "Receiving, Weighing"],
  ["Personel Giderleri · gider kodu 1 · 2026 · Önemlilik eşiği ≥ 1.000.000 TL ve ≥ %10 ·", "Personnel costs · cost code 1 · 2026 · Materiality threshold ≥ TL 1.000.000 and ≥ 10% ·"],
  ["1 bölüm × 1 yıl × ay 1, 2, 3: kaynak hücrelerin toplamı", "1 departments × 1 years × months 1, 2, 3: sum of the source cells"],
  ["Aylar: Ocak, Şubat. Rapor kapsamı: ayar dosyasındaki tüm bölümler. Her müdürlük için ayrı dosya ve bir genel dosya oluşturulur.", "Months: January, February. Report scope: every department in the settings file. One file per division plus a general file are created. Names from the source files (departments, cost lines) stay as they are."],
  // Dosya adı ve yol çevrilmez
  ["Ekim 2026 - Dosya 1.xlsx", "Ekim 2026 - Dosya 1.xlsx"],
  ["/home/kullanici/ornek/Ekim 2026", "/home/kullanici/ornek/Ekim 2026"],
  // Karşılığı olmayan kullanıcı metni olduğu gibi kalır
  ["Rampa 3 arızası nedeniyle fazla mesai", "Rampa 3 arızası nedeniyle fazla mesai"],
];
for (const [girdi, beklenen] of ornek) assert.equal(T(girdi), beklenen, girdi);

// Sözlükteki her şablonun yer tutucu sayısı İngilizcesinde de aynı olmalı
const say = (s, k) => (s.match(new RegExp("\\{" + k + "\\}", "g")) || []).length;
for (const [k, v] of Object.entries(en.BUTCE_EN)) {
  assert.equal(say(v, "n"), say(k, "n"), "{n} sayısı: " + k);
  assert.equal(say(v, "m"), say(k, "m"), "{m} sayısı: " + k);
}
console.log(`Dil denetimi geçti: ${ornek.length} örnek, ${Object.keys(en.BUTCE_EN).length} sözlük girdisi.`);
