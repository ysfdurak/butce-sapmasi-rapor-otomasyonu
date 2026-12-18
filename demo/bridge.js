/* Masaüstü arayüzünün (python/web/app.js) /api isteklerini tarayıcıdaki Python'a yönlendirir. */
(function () {
  window.BUTCE_DEMO = true; // app.js: "yalnız bu sekmede" iletileri ve pencere içi ilerleme
  const params = new URL(location.href).searchParams;
  // Python motoru (Pyodide, ~7 MB) masaüstünde hemen başlar; telefonda ve veri tasarrufu açıkken
  // kullanıcı "Demoyu başlat" deyince. O zamana kadar arayüzün istekleri sırada bekler.
  const otomatik = matchMedia("(pointer: fine) and (min-width: 900px)").matches && !(navigator.connection && navigator.connection.saveData);
  let worker = null;
  const pending = new Map();
  let seq = 0;
  let lastPick = null;

  const loader = () => document.getElementById("demoLoader");
  const busy = (on, text) => {
    const el = document.getElementById("demoBusy");
    if (!el) return;
    // Açık pencere üst katmandadır ve bu örtünün önünde kalır; ilerlemeyi app.js pencerenin içinde gösterir.
    if (on && document.getElementById("modal")?.open) return;
    el.hidden = !on;
    if (text) el.querySelector("span").textContent = text;
  };

  // Ham hata metni (ör. "Failed to fetch dynamically imported module: https://cdn…") kullanıcıya ne yapacağını söylemez.
  // Kurum ağları cdn.jsdelivr.net'i sık engeller; o durumda tam sürümü önerir (Aralık 2026 ajan bulgusu).
  function hataMetni(ham) {
    const en = (document.documentElement.lang || "").startsWith("en");
    if (/fetch|import|network|load failed|cdn\./i.test(ham || "")) {
      return en
        ? "The demo could not start: the Python engine (Pyodide) could not be downloaded. Your network may block cdn.jsdelivr.net. On a company network, download the full version and run it on your computer."
        : "Demo başlatılamadı: Python motoru (Pyodide) indirilemedi. Ağınız cdn.jsdelivr.net adresini engelliyor olabilir. Kurum ağındaysanız tam sürümü indirip bilgisayarınızda çalıştırın.";
    }
    return (en ? "The demo could not start: " : "Demo başlatılamadı: ") + (ham || (en ? "your browser is not supported" : "tarayıcı desteklemiyor"));
  }

  // Sekme oturumu: açıklamalar, yüklenen dosyalar ve görünümler sayfa yenilenince ya da dil değişince kaybolmasın.
  // Kimlik sessionStorage'dadır (sekmeyle ölür); dosyalar worker.js'te IndexedDB'ye yazılır. Kilit, sekmenin hâlâ
  // açık olduğunu gösterir: kapanmış sekmelerin kayıtları bir sonraki açılışta silinir, çoğaltılan sekme yeni oturum alır.
  let saklanamadi = false,
    degisti = false;
  async function oturum() {
    const ON = "butce-demo-";
    const al = (id) =>
      new Promise((resolve) => {
        navigator.locks.request(ON + id, { ifAvailable: true }, (kilit) => {
          resolve(Boolean(kilit));
          return kilit ? new Promise(() => {}) : undefined; // sekme kapanana kadar tutulur
        });
      });
    try {
      let id = sessionStorage.getItem("butce.oturum");
      if (id && !(await al(id))) {
        await new Promise((r) => setTimeout(r, 400)); // yenilemede eski sayfanın kilidi bırakılıyor olabilir
        if (!(await al(id))) id = null;
      }
      if (!id) {
        id = Date.now().toString(36) + Math.random().toString(36).slice(2, 10);
        await al(id);
        sessionStorage.setItem("butce.oturum", id);
      }
      const acik = (await navigator.locks.query()).held.map((l) => l.name).filter((n) => n.startsWith(ON));
      return { id, acik: [...new Set([id, ...acik.map((n) => n.slice(ON.length))])] };
    } catch {
      saklanamadi = true;
      return null;
    }
  }
  // Kayıt tarayıcıda saklanamıyorsa (gizli pencere, dolu depo) sekmeden çıkmadan önce tarayıcı sorar.
  window.addEventListener("beforeunload", (e) => {
    if (saklanamadi && degisti) e.preventDefault();
  });

  async function baslat() {
    if (worker) return;
    const q = new URLSearchParams();
    if (params.get("pyodide")) q.set("pyodide", params.get("pyodide"));
    const o = await oturum();
    if (o) {
      q.set("oturum", o.id);
      q.set("acik", o.acik.join(","));
    }
    worker = new Worker("worker.js" + (q.size || String(q) ? "?" + q : ""), { type: "module" });
    worker.onerror = (e) => {
      const el = loader();
      if (el) {
        el.querySelector("p").textContent = hataMetni(e.message);
        el.classList.add("error");
      }
    };

    worker.onmessage = ({ data }) => {
      if (typeof data === "string" && data.startsWith("adim:")) {
        window.dispatchEvent(new CustomEvent("butce:adim", { detail: data.slice(5) }));
        return;
      }
      if (data.type === "saklanamadi") {
        saklanamadi = true;
        return;
      }
      if (data.type === "progress") {
        const el = loader();
        if (el) el.querySelector("p").textContent = data.text;
        return;
      }
      if (data.type === "ready") {
        const el = loader();
        if (el) el.hidden = true;
        return;
      }
      if (data.type === "fatal") {
        const el = loader();
        if (el) {
          el.querySelector("p").textContent = hataMetni(data.text);
          el.classList.add("error");
        }
        return;
      }
      const p = pending.get(data.id);
      if (!p) return;
      pending.delete(data.id);
      // Motor hiç yüklenemediyse her istek aynı ham hatayla döner; ekranda anlaşılır metin görünsün
      data.ok ? p.resolve(data) : p.reject(new Error(/fetch|import|network|load failed/i.test(data.error || "") ? hataMetni(data.error) : data.error));
    };

  }

  const izin = otomatik
    ? Promise.resolve()
    : new Promise((resolve) => {
        const kur = () => {
          const el = loader();
          if (!el) return resolve();
          el.classList.add("bekliyor");
          el.querySelector("p").textContent = "Demo, Python motorunu tarayıcına indirir (yaklaşık 7 MB). Wi-Fi'de açman önerilir.";
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "demo-start";
          btn.textContent = "Demoyu başlat";
          btn.addEventListener("click", () => {
            el.classList.remove("bekliyor");
            el.querySelector("p").textContent = "Hazırlanıyor…";
            btn.remove();
            resolve();
          });
          el.querySelector("p").after(btn);
        };
        if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", kur, { once: true });
        else kur();
      });
  const hazir = izin.then(baslat);

  const call = (msg, transfer) =>
    hazir.then(
      () =>
        new Promise((resolve, reject) => {
          const id = ++seq;
          pending.set(id, { resolve, reject });
          worker.postMessage({ id, ...msg }, transfer || []);
        }),
    );

  const json = (status, value) =>
    new Response(JSON.stringify(value), { status, headers: { "Content-Type": "application/json" } });

  // Dosya seçimi: masaüstündeki Windows penceresi yerine tarayıcı dosya seçicisi.
  function chooseFiles(mode) {
    return new Promise((resolve) => {
      const input = document.createElement("input");
      input.type = "file";
      input.accept = ".xlsx";
      if (mode === "files") input.multiple = true;
      if (mode === "folder") input.webkitdirectory = true;
      input.style.display = "none";
      document.body.appendChild(input);
      input.addEventListener("change", async () => {
        const files = await Promise.all(
          [...input.files].map(async (f) => ({
            name: f.webkitRelativePath || f.name,
            data: await f.arrayBuffer(),
          })),
        );
        input.remove();
        resolve(files);
      });
      input.addEventListener("cancel", () => {
        input.remove();
        resolve([]);
      });
      input.click();
    });
  }

  async function pick(mode) {
    // Çıktı klasörleri sanaldır; raporlar indirme bağlantısıyla verilir.
    if (mode === "folder" && lastPick && /output/i.test(lastPick)) return { value: "/app/ciktilar" };
    const files = await chooseFiles(mode);
    if (!files.length) return { value: mode === "files" ? [] : "" };
    const r = await call({ type: "upload", files }, files.map((f) => f.data));
    if (mode === "folder") {
      const top = files[0].name.includes("/") ? "/" + files[0].name.split("/")[0] : "";
      return { value: r.folder + top };
    }
    return { value: mode === "files" ? r.paths : r.paths[0] };
  }

  const nativeFetch = window.fetch.bind(window);
  window.fetch = async (input, init = {}) => {
    const url = new URL(typeof input === "string" ? input : input.url, location.href);
    const path = url.pathname.replace(/^.*?(\/api\/|\/download\/)/, "$1");
    if (!/^\/(api|download)\//.test(path)) return nativeFetch(input, init);
    const method = (init.method || "GET").toUpperCase();
    let args = {};
    try {
      args = init.body ? JSON.parse(init.body) : {};
    } catch {}

    if (path === "/api/pick") return json(200, await pick(args.mode));
    if (path === "/api/shutdown")
      return json(400, { error: "Tarayıcı demosunda kapatma yok; sekmeyi kapatmanız yeterli." });

    const long = path === "/api/job" && method === "POST";
    if (long) busy(true, "Tarayıcıda hesaplanıyor… Rapor üretimi 15–40 saniye sürebilir.");
    try {
      const body = init.body ? new TextEncoder().encode(init.body) : new Uint8Array();
      const r = await call({ type: "request", method, path: path + url.search, body }, [body.buffer]);
      if (method === "POST" && r.status < 400 && /\/(note|comment-apply|comment-carry|views|save-selection|job)$/.test(path)) degisti = true;
      if (long && r.status < 400 && window.olcumButce) (window.olcumKuyruk ||= []).push(["olay", "islem:rapor_uret"]);
      return new Response(r.body, {
        status: r.status === 204 ? 200 : r.status,
        headers: { "Content-Type": r.kind, ...(r.headers || {}) },
      });
    } finally {
      if (long) busy(false);
    }
  };

  document.addEventListener(
    "click",
    async (e) => {
      const pickBtn = e.target.closest("[data-pick]");
      if (pickBtn) lastPick = pickBtn.dataset.pick;
      const link = e.target.closest('a[href^="/download/"]');
      if (!link) return;
      e.preventDefault();
      const r = await fetch(link.getAttribute("href"));
      if (!r.ok) return;
      const blob = await r.blob();
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = link.textContent.replace(/\s*↓\s*$/, "").trim();
      document.body.appendChild(a);
      a.click();
      setTimeout(() => (URL.revokeObjectURL(a.href), a.remove()), 1000);
    },
    true,
  );
})();
