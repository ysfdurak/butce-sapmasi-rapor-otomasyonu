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
  // Etiket çevrilir, sonundaki dosya adı ya da yol olduğu gibi kalır (16 Aralık 2026)
  ["Kaydedilen klasör: /app/ciktilar/Raporlar_2026", "Saved in: /app/ciktilar/Raporlar_2026"],
  ["Rapor kimliği yok: Kontrol.xlsx", "This is not a report made by the app (no report ID): Kontrol.xlsx"],
  ["Geçersiz kaynak kapanışı.", "Invalid source close."],
  ["Seçilen kapanışta okunabilir gerçekleşen veri yok.", "There is no readable actual data for the chosen close."],
  ["6 geçmiş yorum getirildi; 0 mevcut kayıt korundu. Giriş / 3: Önceki dosyadaki yorum da kontrol bekliyordu.", "6 past comments brought in; 0 existing records kept. Giriş / 3: The comment in the previous file was also awaiting review."],
  ["· Sentetik veri · Python kodu tarayıcınızda çalışır, dosyalar hiçbir yere gönderilmez.", "· Synthetic data · The Python code runs in your browser; files are sent nowhere."],
  ["Gerçekleşen gideri eksik bölüm: Giriş, Tartım. Toplamlar boş bırakıldı; eksik hücreler Çalışma merkezi › Kontrol merkezi’nde.", "Departments with missing actual cost: Receiving, Weighing. Totals are left empty; the missing cells are listed in the Control center."],
  ["Karşılaştırma bazı: güncel bütçe (yıl içindeki son revizyon, Ekim 2026 kapanış dosyası). 6 kayıtlı açıklama.", "Baseline: current budget (latest revision in the year, October 2026 closing file). 6 saved explanations."],
  ["Metin olarak girilmiş 1 tutar sayıya çevrildi (Giriş: EI86). Kaynakta sayı biçimine çevirin.", "1 amount(s) typed as text were converted to numbers (Giriş: EI86). Change them to number format in the source."],
  ["Virgülden sonra üç hanesi olan 2 metin tutar ondalık okundu; virgül binlik ayırıcıysa tutar bin kat küçük kalır (Giriş: EI86, EI87). Kaynakta sayı biçimine çevirin.", "2 text amount(s) with three digits after the comma were read as decimals; if the comma separates thousands, the amount is a thousand times too small (Giriş: EI86, EI87). Change them to number format in the source."],
  ["Bütçe: 180 hücre toplamı 574,949 TL · hesap — TL · tutmuyor", "Budget: 180 cells total TL 574,949 · calculated — · does not match"],
  ["Aramaya uyan kayıt yok: yerlestirme", "No record matches the search: yerlestirme"],
  ["Birleşik rapor oluşturulmadı; şu müdürlüklerin dosyası seçilmedi: Mal Kabul, Sevkiyat. Bölümleri: Giriş, Tartım", "The merged report was not created; the files of these divisions were not chosen: Inbound, Shipping. Their departments: Receiving, Weighing"],
  ["6 açıklama başka ay seçiminde kayıtlı: Ocak–Ekim.", "6 explanations are saved under another month selection: January–October."],
  ["3 açıklama işlendi. Demo kayıtları yalnız bu sekmede tutulur; sekme kapanınca silinir.", "3 explanations processed. The demo keeps records only in this tab; they are deleted when the tab is closed."],
  // Dosya tanıtma ekranının iletileri (24 Aralık 2026'ya kadar taranmıyordu); bölüm ve sayfa adı olduğu gibi kalır
  ["Tanımlar, satır 4: 1–60 karakterlik bir ad yazın; [ ] : * ? / \\ ' = kullanmayın", "Definitions, row 4: enter a name of 1–60 characters; do not use [ ] : * ? / \\ ' ="],
  ["'Özet Sayfa' sayfası birden fazla dosyada var: Ekim 2026.xlsx, Kasım 2026.xlsx", "Sheet 'Özet Sayfa' is in more than one file: Ekim 2026.xlsx, Kasım 2026.xlsx"],
  ["Rampa: 3. gider 'Yemek', Giriş Alanı sayfasında 'Servis'", "Rampa: cost 3 is 'Yemek'; on sheet Giriş Alanı it is 'Servis'"],
  ["Organizasyon adımında tanımsız bölüm: Rampa, Çatı", "Department not defined in the Organisation step: Rampa, Çatı"],
  // Yeni sürüm şeridi (web/guncelleme.js)
  ["Yeni sürüm var mı?", "Check for updates"],
  ["Yeni sürüm var: 5.12.0 (sizdeki 5.11.0). Açıklamalarınız ve seçimleriniz için eski paketteki «kullanici» klasörünü yeni pakete kopyalayın.", "New version available: 5.12.0 (you have 5.11.0). To keep your explanations and selections, copy the «kullanici» folder from the old package into the new one."],
  ["En güncel sürümü kullanıyorsunuz (5.11.0).", "You have the latest version (5.11.0)."],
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
// Python'un ekrana giden hata ve sonuç iletileri: her birinin İngilizcesi olmalı (ham Türkçe ileti İngilizce ekrana
// düşüyordu). f-string yer tutucuları örnek değerle doldurulur; biri çevriliyorsa yeterlidir.
const PY = new URL("../python/", import.meta.url);
const MESAJ = /(?:ValueError|Cancelled|checkpoint|progress|(?:issues|notes|result)\.append|"(?:message|action|error)":)\s*\(?\s*((?:f?"(?:[^"\\]|\\.)*"\s*)+)/g;
const eksik = [];
let mesajSayisi = 0;
for (const f of ["app", "jobs", "notes", "note_review", "workspace", "configuration", "kalem", "model", "butce", "konum", "tanimlar", "tanitma", "personel", "analiz", "sonuc", "ozet_gorunum", "onizleme", "dialog"]) {
  const kaynak = readFileSync(new URL(f + ".py", PY), "utf8");
  for (const m of kaynak.matchAll(MESAJ)) {
    const ham = [...m[1].matchAll(/f?"((?:[^"\\]|\\.)*)"/g)].map((x) => x[1]).join("").replaceAll("\\\\", "\\");
    if (!/[çğıöşüÇĞİÖŞÜ]|[a-z] [a-z]/.test(ham)) continue;
    mesajSayisi++;
    const aday = ["Müdürlük", "X", "3"].map((d) => ham.replace(/\{[^{}]*\.name\}/g, "Ay.xlsx").replace(/\{[^{}]*\}/g, d).replace(/[:,]? ?$/, ""));
    if (!aday.some((a) => T(a) !== a && !/[çğışÇĞİŞ]/.test(T(a).replace(/Müdürlük|Dosya ve Konum Ayarları|Bölüm Adı|Bölüm Gider Endeksi|İlk bütçe|Güncel bütçe/g, ""))))
      eksik.push(`${f}.py: ${ham} → ${T(aday[1])}`);
  }
}
assert.deepEqual(eksik, [], "İngilizcesi olmayan ileti:\n" + eksik.join("\n"));
assert.ok(mesajSayisi > 120, "ileti taraması çalışmıyor: " + mesajSayisi);
console.log(`Dil denetimi geçti: ${ornek.length} örnek, ${mesajSayisi} Python iletisi, ${Object.keys(en.BUTCE_EN).length} sözlük girdisi.`);
