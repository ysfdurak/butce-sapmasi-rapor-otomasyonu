/* Modül worker'ı. Tarayıcı demosu: Python uygulamasını Pyodide ile bu sekmede çalıştırır.
   Dosyalar hiçbir sunucuya gönderilmez. */
// Motor kendi adresimizden gelir ve adres dışarıdan değiştirilemez: önceden ?pyodide=… ile verilen her adresten
// kod çalışıyordu (hazırlanmış bir bağlantı, demoya yüklenen dosyaları okuyabilirdi; Aralık 2026).
const PYODIDE_SURUM = "314.0.7";
const PYODIDE_URL = new URL("pyodide/" + PYODIDE_SURUM + "/", self.location.href).href;
const APP_BASE = new URL("../python/", self.location.href).href;

// Sekme oturumu (bridge.js): değişen dosyalar IndexedDB'de tutulur, sayfa yenilenince geri yüklenir.
// Yalnız kullanıcının ürettikleri: kayıtlar (/state), yüklenen dosyalar ve konumu değişen örnek ayar dosyası.
const sorgu = new URL(self.location.href).searchParams;
const OTURUM = sorgu.get("oturum");
const DIL = sorgu.get("lang") === "en" ? "en" : "tr";
// Yalnız seçili dilin örnek seti iner (python/app.py: SAMPLES).
const ORNEK = DIL === "en" ? { ayar: "/app/ornek_en/Settings.xlsx", oteki: "ornek/" } : { ayar: "/app/ornek/Ayarlar.xlsx", oteki: "ornek_en/" };
const KOKLER = ["/state", "/yuklenen", ORNEK.ayar];
const OKUMA = /^\/api\/(query|trace|line-detail|workspace|layout-preview|settings-preview|comment-review|cancel)(\?|$)/;
const imza = new Map();
let depo = null;

const soz = (istek) =>
  new Promise((resolve, reject) => {
    istek.onsuccess = () => resolve(istek.result);
    istek.onerror = () => reject(istek.error);
  });
const bitti = (islem) =>
  new Promise((resolve, reject) => {
    islem.oncomplete = resolve;
    islem.onerror = islem.onabort = () => reject(islem.error);
  });
const aralik = (id) => IDBKeyRange.bound([id], [id, []]);

async function depoAc() {
  const istek = indexedDB.open("butce-demo", 1);
  istek.onupgradeneeded = () => istek.result.createObjectStore("dosya");
  depo = await soz(istek);
  // Kapanmış sekmelerden kalanlar silinir: demo, dosyaları sekmeden uzun tutmaz.
  const acik = new Set((sorgu.get("acik") || "").split(","));
  const islem = depo.transaction("dosya", "readwrite");
  for (const [id] of await soz(islem.objectStore("dosya").getAllKeys())) if (!acik.has(id)) islem.objectStore("dosya").delete(aralik(id));
  await bitti(islem);
}

const imzasi = (st) => st.size + ":" + Number(st.mtime);
function dosyalar(FS, yol, liste = []) {
  if (!FS.analyzePath(yol).exists) return liste;
  const st = FS.stat(yol);
  if (!FS.isDir(st.mode)) liste.push([yol, imzasi(st)]);
  else for (const ad of FS.readdir(yol)) if (ad !== "." && ad !== "..") dosyalar(FS, yol + "/" + ad, liste);
  return liste;
}

async function geriYukle(FS) {
  const kume = depo.transaction("dosya").objectStore("dosya");
  const [anahtar, deger] = await Promise.all([soz(kume.getAllKeys(aralik(OTURUM))), soz(kume.getAll(aralik(OTURUM)))]);
  anahtar.forEach(([, yol], i) => {
    FS.mkdirTree(yol.slice(0, yol.lastIndexOf("/")));
    FS.writeFile(yol, deger[i]);
  });
  return anahtar.length;
}

const imzala = (FS) => KOKLER.forEach((k) => dosyalar(FS, k).forEach(([yol, i]) => imza.set(yol, i)));

async function sakla(FS) {
  const simdi = new Map(KOKLER.flatMap((k) => dosyalar(FS, k)));
  const islem = depo.transaction("dosya", "readwrite"),
    kume = islem.objectStore("dosya");
  for (const [yol, i] of simdi) if (imza.get(yol) !== i) kume.put(FS.readFile(yol), [OTURUM, yol]);
  for (const yol of imza.keys()) if (!simdi.has(yol)) kume.delete([OTURUM, yol]);
  await bitti(islem);
  imza.clear();
  simdi.forEach((i, yol) => imza.set(yol, i));
}

async function saklaDene(FS) {
  try {
    if (!depo) throw new Error("depo yok");
    await sakla(FS);
  } catch {
    postMessage({ type: "saklanamadi" });
  }
}

let handle = null;

const ready = (async () => {
  const progress = (text) => postMessage({ type: "progress", text });
  progress("Python motoru yükleniyor…");
  const { loadPyodide } = await import(PYODIDE_URL + "pyodide.mjs");
  // İndirme yarıda kesilirse Pyodide hatayı içinde yutar ve hiç dönmez: ekran "yükleniyor"da kalıyordu (hoyrat testi,
  // 22 Aralık 2026). Kesilen ilk indirme yüklemenin hatası sayılır.
  const indir = self.fetch;
  let koptu;
  const kopus = new Promise((_, reject) => { koptu = reject; });
  self.fetch = (...a) => indir.apply(self, a).catch((e) => { koptu(e); return new Promise(() => {}); });
  const pyodide = await Promise.race([loadPyodide({ indexURL: PYODIDE_URL }), kopus]);
  self.fetch = indir;

  progress("Uygulama ve örnek veriler hazırlanıyor…");
  const manifest = await (await fetch("manifest.json", { cache: "no-cache" })).json();
  await Promise.all(
    manifest.files.filter((rel) => !rel.startsWith(ORNEK.oteki)).map(async (rel) => {
      const r = await fetch(APP_BASE + rel.split("/").map(encodeURIComponent).join("/"));
      if (!r.ok) throw new Error(rel + " yüklenemedi (" + r.status + ")");
      const target = "/app/" + rel;
      pyodide.FS.mkdirTree(target.slice(0, target.lastIndexOf("/")));
      pyodide.FS.writeFile(target, new Uint8Array(await r.arrayBuffer()));
    }),
  );
  pyodide.FS.mkdirTree("/state");
  pyodide.FS.mkdirTree("/yuklenen");

  let geri = 0;
  try {
    if (OTURUM) {
      await depoAc();
      imzala(pyodide.FS); // örnek ayar dosyası değişmedikçe saklanmaz
      geri = await geriYukle(pyodide.FS);
    }
  } catch {
    depo = null;
    postMessage({ type: "saklanamadi" });
  }

  progress("Örnek kapanış okunuyor…");
  pyodide.runPython(`import os; os.environ["BUTCE_DIL"] = "${DIL}"`);
  const adapter = await (await fetch("adapter.py", { cache: "no-cache" })).text();
  try {
    await pyodide.runPythonAsync(adapter);
  } catch (e) {
    // Saklanan oturum uygulamayı açtırmıyorsa kullanıcı kilitli kalmasın: kayıt silinir, yenileme temiz açar.
    if (geri) {
      const islem = depo.transaction("dosya", "readwrite");
      islem.objectStore("dosya").delete(aralik(OTURUM));
      await bitti(islem);
    }
    throw e;
  }
  if (depo) imzala(pyodide.FS);
  handle = pyodide.globals.get("handle");
  return pyodide;
})();

ready.then(
  () => postMessage({ type: "ready" }),
  (e) => postMessage({ type: "fatal", text: String(e && e.message ? e.message : e) }),
);

self.onmessage = async ({ data }) => {
  const reply = (msg, transfer) => postMessage({ id: data.id, ...msg }, transfer || []);
  try {
    const pyodide = await ready;
    if (data.type === "upload") {
      const folder = "/yuklenen/" + Date.now();
      const paths = [];
      for (const f of data.files) {
        const target = folder + "/" + f.name;
        pyodide.FS.mkdirTree(target.slice(0, target.lastIndexOf("/")));
        pyodide.FS.writeFile(target, new Uint8Array(f.data));
        paths.push(target);
      }
      await saklaDene(pyodide.FS);
      reply({ ok: true, folder, paths });
      return;
    }
    const result = handle(data.method, data.path, data.body || new Uint8Array());
    const [status, kind, body, headers] = result.toJs({ dict_converter: Object.fromEntries });
    result.destroy();
    const bytes = new Uint8Array(body);
    if (data.method === "POST" && status < 400 && !OKUMA.test(data.path)) await saklaDene(pyodide.FS);
    reply({ ok: true, status, kind, headers, body: bytes }, [bytes.buffer]);
  } catch (e) {
    reply({ ok: false, error: String(e && e.message ? e.message : e) });
  }
};
