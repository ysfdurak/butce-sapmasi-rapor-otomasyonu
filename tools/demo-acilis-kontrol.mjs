// Tarayıcı demosunun açılış zinciri (1 Ocak 2027). Çalıştırma: node tools/demo-acilis-kontrol.mjs
// demo/index.html'deki <meta http-equiv="Content-Security-Policy"> Chrome'un önden tarayıcısını kapatır; <head>'deki her engelleyen
// <script src> bir öncekinin çalışması bitince istenir ve ilk boyamayı bekletir (yavaş 4G'de her biri ~580 ms). Türkçede
// kullanılmayan İngilizce katalog da her açılışta iniyordu. Ayrıntı: demo/i18n-yukle.js başı, docs/TARAYICI_DEMOSU.md.
import { readFileSync } from "node:fs";
import vm from "node:vm";
import assert from "node:assert/strict";

const oku = (yol) => readFileSync(new URL("../" + yol, import.meta.url), "utf8");
const html = oku("demo/index.html");
const bas = html.slice(0, html.indexOf("</head>"));
const betikler = [...bas.matchAll(/<script\b([^>]*)>/g)].map((m) => m[1]);
const src = (a) => /src="([^"]+)"/.exec(a)?.[1];

// 1) <head>'de engelleyen tek betik yükleyici; ötekiler defer ve sıra korunur
const engelleyen = betikler.filter((a) => !/\b(defer|async)\b/.test(a) && !/type="module"/.test(a)).map(src);
assert.deepEqual(engelleyen, ["i18n-yukle.js"], "ilk boyamayı bekleten yeni betik eklenmiş: defer yap ya da demo/i18n-yukle.js başındaki nedeni oku");
const sira = betikler.map(src);
const yer = (ad) => sira.findIndex((s) => s && s.endsWith(ad));
assert.ok(yer("i18n-yukle.js") < yer("bridge.js") && yer("i18n-yukle.js") < yer("/i18n.js"), "yükleyici katalog etiketini bridge.js ve i18n.js'ten önce yazmalı");
assert.ok(yer("bridge.js") < yer("app.js"), "bridge.js (window.BUTCE_DEMO, /api yönlendirmesi) app.js'ten önce çalışmalı");
assert.ok(yer("/i18n.js") < yer("app.js"), "i18n.js (BUTCE_T, BUTCE_LANG) app.js'ten önce çalışmalı");

// 2) İngilizce katalog sayfada doğrudan istenmez (Türkçede inmez); yükleyici onu defer ile yazar
assert.doesNotMatch(html, /i18n-en\.js/, "katalog sayfada doğrudan istenmemeli");
const yukle = oku("demo/i18n-yukle.js");
assert.match(yukle, /document\.write\('<script src="\.\.\/python\/web\/i18n-en\.js" defer><\\\/script>'\)/, "yükleyici kataloğu defer ile yazmalı");

// 3) Yükleyici sözlüğü index.html'deki her hazır metni kapsar ve i18n.js'in çevirisiyle aynıdır
const window = { alert() {}, confirm() { return true; } };
const ctx = {
  window,
  location: { search: "?lang=en", href: "http://x/" },
  localStorage: { getItem: () => null, setItem() {} },
  document: { documentElement: {}, addEventListener() {}, title: "" },
  MutationObserver: class { observe() {} },
  URLSearchParams,
  NodeFilter: {},
};
vm.createContext(ctx);
for (const f of ["i18n-en.js", "i18n.js"]) vm.runInContext(oku("python/web/" + f), ctx);
const T = window.BUTCE_T;
const i = yukle.indexOf("ACILIS_EN = ");
const sozluk = JSON.parse(yukle.slice(yukle.indexOf("{", i), yukle.indexOf("};", i) + 1));
const coz = (s) => s.replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/\s+/g, " ").trim();
const govde = html.slice(html.indexOf("<title>"));
const metinler = new Set();
for (const m of govde.matchAll(/>([^<]+)</g)) if (coz(m[1])) metinler.add(coz(m[1]));
for (const m of govde.matchAll(/\b(?:aria-label|title|placeholder|alt)="([^"]*)"/g)) if (coz(m[1])) metinler.add(coz(m[1]));
let cevrilen = 0;
for (const t of metinler) {
  const y = T(t);
  if (y === t) continue;
  cevrilen++;
  assert.ok(Object.hasOwn(sozluk, t), `demo/i18n-yukle.js ACILIS_EN'de yok (İngilizce açılışın ilk karesinde Türkçe kalır): ${t}`);
  assert.equal(sozluk[t], y, `ACILIS_EN i18n.js çevirisinden farklı: ${t}`);
}
assert.ok(cevrilen >= 20, `hazır metinler okunamadı (${cevrilen})`);
for (const k of Object.keys(sozluk)) assert.ok(metinler.has(k), `ACILIS_EN'de sayfada olmayan metin: ${k}`);

// 4) i18n.js defer altında da çalışır: gövde ayrıştırılmışsa hazır metinleri bir kez tarar (gözlemci onları görmez)
assert.match(oku("python/web/i18n.js"), /if \(document\.body\) \{\s*walk\(document\.body\)/, "i18n.js defer ile yüklenince gövdeyi taramalı");

console.log(`Demo açılış denetimi geçti: engelleyen tek betik yükleyici, ${cevrilen} hazır metin sözlükte.`);
