"use strict";
const $ = (s) => document.querySelector(s),
  $$ = (s) => [...document.querySelectorAll(s)];
const months = [
  "Ocak",
  "Şubat",
  "Mart",
  "Nisan",
  "Mayıs",
  "Haziran",
  "Temmuz",
  "Ağustos",
  "Eylül",
  "Ekim",
  "Kasım",
  "Aralık",
];
const pages = [
  ["general", "Genel durum"],
  ["staff", "Personel"],
  ["transactions", "İşlem adedi"],
  ["detail", "Detay durum"],
  ["departments", "Bölüm analizi"],
  ["unit", "Birim maliyet"],
  ["priority", "Sapma öncelikleri"],
];
const filterNames = {
  director: "Direktörlük",
  manager: "Müdürlük",
  submanager: "Müdürlük altı",
  location: "Lokasyon",
  department: "Bölüm",
  year: "Yıl",
  month: "Ay",
};
// Ekrandaki dil (python/web/i18n.js); yalnız aramada çevrilmiş adlarla eşleşmek için
const tx = (s) => (window.BUTCE_T ? window.BUTCE_T(String(s ?? "")) : String(s ?? ""));
// Türkçe harfsiz yazılan arama da eşleşsin: "yerlestirme" → Yerleştirme
const fold = (s) =>
  String(s ?? "")
    .toLocaleLowerCase("tr")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/ı/g, "i");
// Tarayıcı demosu (demo/bridge.js) kayıtları yalnız bu sekmede tutar; kayıt iletileri bunu söyler.
const tabOnly = () => (window.BUTCE_DEMO ? " Demo kayıtları yalnız bu sekmede tutulur; sekme kapanınca silinir." : "");
const palette = ["#4b7daf", "#8d6cb0", "#398c82", "#cb8640", "#b95872", "#6b8d45", "#586db5", "#468eaa"];
let meta,
  data,
  page = "general",
  state = { filters: {}, bmLocal: null, opexLocal: null },
  staffMode = "monthly",
  departmentMode = "expense";
let groupsOpen = new Set(),
  yearsClosed = new Set(),
  querySeq = 0,
  timer,
  queryTimer,
  trendBounds = null,
  prioritySearch = "";
let lineDetail = null;
// Açıklama penceresindeki kaydedilmemiş metin, × / Escape / geri ile sorulmadan silinmesin.
const noteChanged = () => {
  const t = $("#noteText");
  return Boolean($("#modal").open && t && t.value !== t.defaultValue);
};
const leaveNote = () => window.confirm("Yazdığınız açıklama kaydedilmedi. Kaydetmeden çıkılsın mı?");
// Başka sekme değiştirdiği için kaydedilemeyen metin: pencere yeniden açılınca güncel açıklamanın altında durur, kaydedilince silinir.
const noteDrafts = new Map();
const noteField = (r, code) => {
  const draft = noteDrafts.get(r.department + "|" + code);
  return `<label class="form-field"><span>Seçili aylar için açıklama</span><textarea id="noteText" maxlength="32767">${esc(r.note || r.staleNote)}</textarea></label>${draft ? `<label class="form-field"><span>Kaydedilmeyen metniniz</span><textarea id="noteDraft" readonly>${esc(draft)}</textarea></label>` : ""}`;
};
let lastImport = null;
let sourcePreview = null,
  workspaceData = null,
  layoutData = null;
let commentReview = null,
  commentSelected = new Set(),
  commentDirty = new Set(),
  commentFilter = "pending",
  commentSearch = "",
  commentOpen = false;
// Yuvarlanınca sıfır kalan küçük eksi değerler "-0,00" yazılmasın (7 Aralık 2026 canlı kontrol: 2027 senaryosu).
const fmt = (v, d = 2) =>
  v === null || v === undefined || !Number.isFinite(Number(v))
    ? "—"
    : (Number(Number(v).toFixed(d)) === 0 ? 0 : Number(v)).toLocaleString(window.BUTCE_LOCALE || "tr-TR", {
        minimumFractionDigits: d,
        maximumFractionDigits: d,
      });
// Yüzde işareti dile göre: Türkçede "-%0,25", İngilizcede "-0.25%" (BUT-05: aynı ekranda "(%20,54)" ile "-0,25%" yan yanaydı).
const pct = (v) => {
  if (v === null || v === undefined) return "—";
  const s = fmt(v * 100);
  if (s === "—") return s;
  return window.BUTCE_LANG === "en" ? s + "%" : s.replace(/^([-−]?)/, "$1%");
};
const esc = (s) =>
  String(s ?? "").replace(
    /[&<>"']/g,
    (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c],
  );
// Sapmayı iş diliyle yaz: "bütçeyi 17,61 milyon TL aştı (%20,54)". Kaynakta gap = bütçe − gerçekleşen
// olduğu için eksi işaret aşım demektir; kullanıcı bu işareti çözmek zorunda kalmasın.
// Karşılaştırma bazı her cümlede yazılır: Ayarlar › karsilastirma_butcesi ile güncel ya da ilk (yıl başı) bütçe.
const basisWord = () => (meta?.budgetBasis === "first" ? "ilk bütçeyi" : "güncel bütçeyi");
const basisText = () =>
  meta?.budgetBasis === "first"
    ? "Karşılaştırma bazı: ilk bütçe (yıl başında onaylanan, yılın ilk kapanış dosyası)"
    : `Karşılaştırma bazı: güncel bütçe (yıl içindeki son revizyon, ${months[meta.closing[1] - 1]} ${meta.closing[0]} kapanış dosyası)`;
const overShort = (r) =>
  `Gerçekleşen gider, ${basisWord()} ${fmt(r.overrun)} milyon TL aştı${r.rate === null || r.rate === undefined ? " (bütçe 0)" : ` (%${fmt(Math.abs(r.rate) * 100)})`}`;
const overText = (r) => `${r.department} · ${r.item}: ${overShort(r).charAt(0).toLocaleLowerCase("tr") + overShort(r).slice(1)}`;
function monthSpan(ms) {
  const m = [...ms].sort((a, b) => a - b);
  if (!m.length) return "Ay seçilmedi";
  const ardisik = m.every((v, i) => !i || v === m[i - 1] + 1);
  if (m.length === 1) return months[m[0] - 1];
  return ardisik ? `${months[m[0] - 1]}–${months[m[m.length - 1] - 1]}` : m.map((v) => months[v - 1].slice(0, 3)).join(", ");
}
const periodText = (years, ms) => `${monthSpan(ms)} ${years.length ? years.join(", ") : "· yıl seçilmedi"}`;
// Yeniden çizilen bölgede klavye odağı kaybolmasın: aynı denetim (id ya da data-* değerleri) yeniden bulunur.
const REDRAWN = "#nav, #filters, #messages, #content, #modalBody";
function focusMark() {
  const el = document.activeElement,
    box = el?.closest?.(REDRAWN);
  if (!box || el === box) return null;
  const marks = Object.keys(el.dataset).map((k) => "data-" + k.replace(/[A-Z]/g, (c) => "-" + c.toLowerCase())),
    key = el.id
      ? "#" + CSS.escape(el.id)
      : el.tagName + (marks.length ? marks.map((k) => `[${k}="${CSS.escape(el.getAttribute(k))}"]`).join("") : "");
  return { el, box: "#" + box.id, key, index: [...box.querySelectorAll(key)].indexOf(el) };
}
function restoreFocus(mark) {
  if (!mark || mark.el.isConnected) return;
  const same = $(mark.box)?.querySelectorAll(mark.key) || [];
  (same[mark.index] || same[0])?.focus({ preventScroll: true });
}
function keepFocus(draw) {
  const mark = focusMark();
  draw();
  restoreFocus(mark);
}
const signed = (v, positiveGood = true) =>
  v === null || v === undefined || v === 0 ? "" : v > 0 === positiveGood ? "good" : "bad";
// Sayı alanı seçiliyken sayfa tekerlekle kaydırılınca tarayıcı değeri değiştirir (kapanış yılı 2026 → 2025, grafik sınırı
// 5 → 4; ortak ekran testi, 19 Aralık 2026). Alan bırakılır, sayfa kayar, değer kalır.
document.addEventListener("wheel", (e) => { if (e.target === document.activeElement && e.target.type === "number") e.target.blur(); }, { passive: true });
function toast(text) {
  $("#toast").textContent = text;
  $("#toast").hidden = false;
  clearTimeout(timer);
  timer = setTimeout(() => ($("#toast").hidden = true), 6500);
}
// istek: önceden başlatılmış yanıt sözü (açılışta ilk.js /api/meta'yı app.js'i beklemeden ister); yanıt aynı yoldan işlenir.
async function api(path, args, istek) {
  const r = await (istek ||
    fetch(
      "/api/" + path + (path === "meta" || path === "query" ? "?lang=" + window.BUTCE_LANG : ""),
      args === undefined
        ? {}
        : { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(args) },
    ));
  let value;
  try {
    value = await r.json();
  } catch {
    throw Error("Uygulama yanıt vermedi. Baslat.bat ile yeniden açın.");
  }
  if (!r.ok) throw Error(value.error || "İşlem tamamlanamadı.");
  return value;
}
function defaults() {
  state = {
    filters: Object.fromEntries(
      Object.keys(filterNames).map((k) => [
        k,
        k === "year" ? [meta.budgetYear] : k === "month" ? meta.defaults.month.slice() : null,
      ]),
    ),
    bmLocal: null,
    opexLocal: null,
  };
}
function selected(key) {
  // Sunucu boş bırakılan yılı bütçe yılı, boş bırakılan ayı kapanışa kadarki aylar sayar (model.selection); ekran da.
  return state.filters[key] ?? (key === "year" ? [meta.budgetYear] : key === "month" ? meta.defaults.month : meta.options[key]);
}
// "Tümü" düğmesinin seçtiği değerler. Bütçe yılında kapanıştan sonraki aylar henüz gerçekleşmediği için katılmaz.
function everyValue(key) {
  return key === "month" && (!selected("year").length || selected("year").includes(meta.budgetYear)) ? meta.defaults.month : meta.options[key];
}
const allChosen = (key) => everyValue(key).every((v) => selected(key).includes(v));
function label(key, v) {
  return key === "month" ? `${String(v).padStart(2, "0")} ${months[v - 1]}` : v;
}
// Şirketin kullanmadığı seviyenin ve tek değerli seviyenin filtresi gösterilmez (Tanımlar).
function shownFilters() {
  return Object.keys(filterNames).filter(
    (k) =>
      ["department", "year", "month"].includes(k) ||
      (meta.levels[k].acik && meta.options[k].length > 1),
  );
}
// Müdürlük seviyesi kapalıysa satırlarda tek grubun adı ("Genel") yazılmaz.
const managerName = (r, after = "") => (meta.levels.manager.acik ? esc(r.manager) + after : "");
// Verisi olmayan ekran menüde görünmez (ör. işlem adedi tutmayan şirkette birim maliyet).
function shownPages() {
  const need = { staff: "staff", transactions: "count", unit: "unit" };
  return pages.filter(([id]) => !meta.custom || !need[id] || meta.features[need[id]]);
}
function buildFilters() {
  const scrolls = $$("#filters .listbox").map((el) => el.scrollTop);
  const html = shownFilters()
    .map(
      (key) =>
        `<div class="filter"><div class="filter-heading"><span>${filterNames[key]}</span><button data-filter-all="${key}">${allChosen(key) ? "Temizle" : "Tümü"}</button></div><div class="listbox" role="group" aria-label="${filterNames[key]}">${meta.options[key].map((v, i) => `<label><input type="checkbox" data-filter="${key}" data-index="${i}" ${selected(key).includes(v) ? "checked" : ""}>${esc(label(key, v))}</label>`).join("")}</div></div>`,
    )
    .join("");
  keepFocus(() => ($("#filters").innerHTML = html));
  $$("#filters .listbox").forEach((el, i) => (el.scrollTop = scrolls[i] || 0));
  filterBar();
}
// Filtreler kapalı başlar; etkin dönem ve daraltılmış filtreler tek satırda görünür, tek tıkla açılır.
let filtersOpen = false;
try {
  filtersOpen = localStorage.getItem("butce.filtreler") === "acik";
} catch (e) {}
// Bütün filtreler (müdürlük, lokasyon…) uygulandıktan sonra kalan bölümler; model.selection ile aynı kural.
function scopeDepartments() {
  const fields = { manager: "mudurluk", submanager: "mudurluk_alti", location: "lokasyon", department: "department" };
  return meta.mappings
    .filter((m) => Object.entries(fields).every(([key, field]) => selected(key).includes(m[field] || "Tanımsız")))
    .map((m) => m.department);
}
function filterBar() {
  const bar = $(".selection-bar"),
    head = bar && bar.querySelector(".section-label");
  if (!head) return;
  let t = $("#filterToggle"),
    sum = $("#filterSummary");
  if (!t) {
    t = document.createElement("button");
    t.id = "filterToggle";
    t.className = "filter-toggle";
    t.setAttribute("aria-controls", "filters");
    head.insertBefore(t, $("#resetBtn"));
    sum = document.createElement("div");
    sum.id = "filterSummary";
    sum.className = "filter-summary";
    head.after(sum);
  }
  const daralan = shownFilters()
    .filter((k) => !["year", "month"].includes(k) && selected(k).length !== meta.options[k].length)
    .map((k) => `${filterNames[k]}: ${selected(k).length}/${meta.options[k].length}`);
  const scope = scopeDepartments(),
    read = new Set(meta.sources.map((s) => s.department)),
    missing = scope.filter((n) => !read.has(n));
  sum.innerHTML = `<b>Etkin dönem:</b> ${esc(periodText(selected("year"), selected("month")))} · ${scope.length}/${meta.options.department.length} bölüm${missing.length ? ` · <b class="bad">Kapanış kaynağı eksik:</b> ${esc(missing.join(", "))}` : ""} · ${selected("year").length === 1 && selected("year")[0] === meta.budgetYear ? `${esc(meta.budgetBasis === "first" ? "ilk bütçeyle" : "güncel bütçeyle")} karşılaştırma` : "bütçe karşılaştırması yok"}${daralan.length ? ` · <b>Daraltılan:</b> ${esc(daralan.join(" · "))}` : ""}`;
  bar.classList.toggle("kapali", !filtersOpen);
  t.setAttribute("aria-expanded", String(filtersOpen));
  t.textContent = filtersOpen ? "Filtreleri gizle" : `Filtreleri aç (${shownFilters().length})`;
  t.onclick = () => {
    filtersOpen = !filtersOpen;
    try {
      localStorage.setItem("butce.filtreler", filtersOpen ? "acik" : "kapali");
    } catch (e) {}
    filterBar();
  };
}
function renderNav() {
  if (!shownPages().some((p) => p[0] === page)) page = "general";
  $("#nav").innerHTML = shownPages()
    .map(
      ([id, label], i) =>
        `<button data-page="${id}" class="${page === id ? "active" : ""}" aria-current="${page === id ? "page" : "false"}"><span class="nav-num">0${i + 1}</span>${label}</button>`,
    )
    .join("");
}
function schedule() {
  clearTimeout(queryTimer);
  queryTimer = setTimeout(refresh, 100);
}
// Açılışta ilk ekran (Genel durum) hafif sonuçla çizilir: öncelik listesinin ilk 3 satırı ve toplamı, doğrulama yok
// (sunucu: app.ilk_ekran_ozeti; ~110 KB yerine ~30 KB). Tam sonuç hemen arkadan iner (tamVeri); başka sayfa ya da doğrulama
// penceresi açılırsa onu bekler. Telefonda yavaş ağda ilk panel ~3,1 sn sonra çiziliyordu (ortak ekran testi, 21 Aralık 2026).
let tamVeri = null,
  acilisHatasi = false;
async function refresh(ozet = false, hazir = null) {
  const seq = ++querySeq;
  document.body.classList.add("loading");
  document.body.classList.remove("tam-bekleniyor");
  $("#status").textContent = "Seçim hesaplanıyor…";
  try {
    const result = hazir || (await api("query", ozet ? { ...state, ozet: true } : state));
    if (seq !== querySeq) return;
    acilisHatasi = false;
    data = result;
    trendBounds = null;
    if (data.ozet) {
      // Tam sonuç inene kadar durum "hesaplanıyor" kalır; body.tam-bekleniyor (görünüşü değiştirmez) testler içindir
      document.body.classList.add("tam-bekleniyor");
      tamVeri = api("query", state).then((tam) => {
        if (seq !== querySeq) return;
        data = tam;
        $("#status").textContent = "Güncel";
        if (page !== "general") render(); // Genel durum iki sonuçla aynı çizilir
      });
      tamVeri
        .catch(() => {
          if (seq === querySeq) $("#status").textContent = "Hesaplanamadı";
        })
        .finally(() => {
          if (seq === querySeq) document.body.classList.remove("tam-bekleniyor");
        });
    }
    render();
    if (!data.ozet) $("#status").textContent = "Güncel";
  } catch (e) {
    if (seq === querySeq) {
      if (!data) acilisHatasi = true;
      toast(e.message);
      $("#status").textContent = "Hesaplanamadı";
    }
  } finally {
    if (seq === querySeq) document.body.classList.remove("loading");
  }
}
const veriYok = () => (acilisHatasi ? "Veriler okunamadı. Sayfayı yenileyin." : "Veriler hazırlanıyor; birkaç saniye sonra yeniden deneyin.");
function render() {
  if (!data) {
    // İlk sorgu bitmeden sayfa değişti: menü ve başlık hemen değişir, içerik sorgu gelince çizilir
    renderNav();
    $("#pageTitle").textContent = pages.find((p) => p[0] === page)[1];
    $("#content").innerHTML = `<p class="control-note">${veriYok()}</p>`;
    return;
  }
  if (data?.ozet && page !== "general") {
    // Hafif sonuçta yalnız Genel durum var: tam sonuç gelince bu sayfa çizilir
    $("#content").innerHTML = `<p class="control-note">Seçim hesaplanıyor…</p>`;
    tamVeri?.catch((e) => toast(e.message));
    return;
  }
  keepFocus(draw);
}
function draw() {
  renderNav();
  $("#pageTitle").textContent = pages.find((p) => p[0] === page)[1];
  $("#subtitle").textContent =
    `${months[meta.closing[1] - 1]} ${meta.closing[0]} kapanışı · ${meta.options.department.length} bölüm${meta.levels.manager.acik ? ` · ${meta.options.manager.length} müdürlük` : ""}`;
  const sel = data.selection;
  $("#selectionCaption").textContent =
    `${sel.departments.length} bölüm · ${sel.years.join(", ") || "Yıl seçilmedi"} · ${sel.months.map((m) => months[m - 1]).join(", ") || "Ay seçilmedi"}`;
  $("#unitCaption").textContent =
    page === "staff" || page === "transactions"
      ? page === "staff" && staffMode === "totals"
        ? "Birim: adam-ay · aylık adetlerin toplamı"
        : "Birim: adet · binlik ayıraç"
      : page === "unit"
        ? "Birim: TL / işlem"
        : "Tüm tutarlar: Milyon TL";
  $("#messages").innerHTML =
    [...(meta.startupNotice ? [meta.startupNotice] : []), ...data.messages]
      .map(
        (m) =>
          `<div class="notice">${esc(m)}${m.includes("Kontrol merkezi") ? ` <button class="line-link" data-issues="1">Kontrol merkezini aç</button>` : ""}${m.includes("Doğrulama ve revizyonlar") ? ` <button class="line-link" data-audit="1">Doğrulama ve revizyonları aç</button>` : ""}</div>`,
      )
      .join("") + staleNotice();
  $("#sourceStamp").textContent =
    `Kaynak yenileme: ${meta.loadedAt.replace("T", " ")} · Bütçe yılı ${meta.budgetYear}`;
  drawContent();
  $("#tooltip").hidden = true;
}
// Grafikler kartın gerçek genişliğiyle çizilir: yazılar küçülmez, aylar sığıyorsa kaydırma gerekmez.
// Sığmayan grafik son aya (kapanışa) kaydırılmış açılır ve kaydırılabildiği yazılır.
let charts = [];
function drawContent() {
  charts = [];
  $("#content").innerHTML = {
    general: renderGeneral,
    staff: renderStaff,
    transactions: renderTransactions,
    detail: renderDetail,
    departments: renderDepartments,
    unit: renderUnit,
    priority: renderPriority,
  }[page]();
  drawCharts();
}
function drawCharts() {
  for (const box of $$("#content [data-chart]")) {
    const width = box.clientWidth;
    if (box.dataset.width === String(width)) continue;
    box.dataset.width = width;
    box.innerHTML = charts[Number(box.dataset.chart)](width);
    box.scrollLeft = box.scrollWidth;
  }
  for (const box of $$("#content [data-chart], #content .scroll-table")) {
    const wide = box.scrollWidth > box.clientWidth + 1,
      hint = box.previousElementSibling?.classList.contains("scroll-hint") ? box.previousElementSibling : null;
    if (box.dataset.chart !== undefined) wide ? box.setAttribute("tabindex", "0") : box.removeAttribute("tabindex");
    if (wide && !hint)
      box.insertAdjacentHTML("beforebegin", `<div class="scroll-hint" aria-hidden="true">${box.dataset.chart !== undefined ? "← Önceki aylar için kaydırın" : "Diğer sütunlar için kaydırın →"}</div>`);
    if (!wide && hint) hint.remove();
  }
}
let resizeTimer;
window.addEventListener("resize", () => {
  clearTimeout(resizeTimer);
  resizeTimer = setTimeout(() => data && drawCharts(), 150);
});
// Ekran okuyucu grafiği kartın adıyla duyar; değerleri grafiğin ardındaki gizli tablodan okur.
function chartBox(title, draw, headers, rows) {
  return `<div class="chart wide" data-chart="${charts.push(draw) - 1}" role="region" aria-label="${esc(title)} · yatay kaydırılabilir"></div><div class="sr-only"><table><caption>${esc(title)} · grafik verileri</caption><thead><tr>${headers.map((h) => `<th scope="col">${esc(h)}</th>`).join("")}</tr></thead><tbody>${rows.map(([name, ...values]) => `<tr><th scope="row">${esc(name)}</th>${values.map((v) => `<td>${v}</td>`).join("")}</tr>`).join("")}</tbody></table></div>`;
}
// Açıklama yazıldıktan sonra tutarı değişen kalemler; metin saklanır, rapora "yeniden doğrulayın" etiketiyle girer.
function staleNotice() {
  const rows = data.staleNotes || [];
  if (!rows.length) return "";
  return `<div class="notice"><span>${rows.length} açıklamanın tutarı değişti; yeniden doğrulayın:</span> ${rows
    .map(
      (r) =>
        `<button class="line-link" data-line="${r.code}" data-line-department="${esc(r.department)}">${esc(r.department)} · ${esc(r.item)}</button>`,
    )
    .join(", ")}</div>`;
}
function card(label, value, unit, color = "", dir = "") {
  return `<div class="card"><div class="card-label">${esc(label)}</div><div class="card-value ${color}">${value}${dir ? ` <span class="card-dir">${esc(dir)}</span>` : ""}</div><div class="card-unit">${unit}</div></div>`;
}
// Kullanıcı kararı (19 Aralık 2026): ekrandaki sapma "Bütçe − gerçekleşen" kalır (eski sayfa ve makroyla uyum), ama sayının
// yanında yön sözcüğü durur; rapordaki "Gerçekleşen − bütçe" ile işaret farkı "eksi mi artı mı" sorusu doğurmaz.
// Bütçe − gerçekleşen < 0: bütçe aşıldı (Aleyhte); > 0: bütçenin altında (Lehte). İşlem adedinde yön sözcüğü yok.
const gapDir = (gap) => {
  const v = gap === null || gap === undefined ? NaN : Number(Number(gap).toFixed(2));   // ekranda 0,00 görünen fark yönsüzdür
  return !Number.isFinite(v) || v === 0 ? "" : v < 0 ? "Aleyhte" : "Lehte";
};
function cards(c, counts = false, title = "İşlem adedi") {
  const d = counts ? 0 : 2,
    p = c.partial,
    actualUnit = p
      ? `${c.unit} · ${p.departments}/${p.expected} bölümün toplamı ${fmt(p.actual, d)} · Eksik: ${esc(p.missing.join(", "))}`
      : c.unit;
  return `<div class="cards">${card(counts ? "Bütçe · " + title : "Bütçe tutarı", fmt(c.budget, d), c.unit)}${card(counts ? "Gerçekleşen · " + title : "Gerçekleşen tutar", fmt(c.actual, d), actualUnit)}${card("Bütçe − gerçekleşen", fmt(c.gap, d), counts || !c.gap ? c.unit : `${c.unit} · ${c.gap < 0 ? (meta.budgetBasis === "first" ? "ilk bütçe aşıldı" : "güncel bütçe aşıldı") : (meta.budgetBasis === "first" ? "ilk bütçenin altında" : "güncel bütçenin altında")}`, signed(c.gap, !counts), counts ? "" : gapDir(c.gap))}${card("Bütçe sapma oranı", pct(c.rate), "Sapma / bütçe", signed(c.rate, !counts), counts ? "" : gapDir(c.rate === null || c.rate === undefined ? c.rate : c.rate * 100))}</div>`;
}
function panel(title, content, sub = "", extra = "") {
  return `<section class="panel"><div class="panel-head"><div><h3>${esc(title)}</h3>${sub ? `<div class="panel-subtitle">${esc(sub)}</div>` : ""}</div>${extra}</div>${content}</section>`;
}
function empty(msg = "Seçime uygun veri yok.") {
  return `<div class="empty">${esc(msg)}</div>`;
}
function legend(items) {
  return `<div class="legend">${items.map(([name, color]) => `<span><i style="background:${color}"></i>${esc(name)}</span>`).join("")}</div>`;
}
function bars(title, rows, { field = "actual", money = true, signedColor = false, labelWidth = 133 } = {}) {
  if (!rows.some((r) => r[field] !== null && r[field] !== undefined)) return empty();
  const digits = money ? 2 : 0;
  return chartBox(
    title,
    (width) => barsSvg(title, rows, { field, digits, signedColor, width, labelWidth }),
    ["Kayıt", "Değer"],
    rows.map((r) => [r.name, fmt(r[field], digits)]),
  );
}
function barsSvg(title, rows, { field, digits, signedColor, width, labelWidth }) {
  const stacked = width < labelWidth + 250, // dar ekranda ad çubuğun üstüne yazılır
    step = stacked ? 54 : 46,
    h = Math.max(stacked ? 0 : 150, rows.length * step + 20),
    left = stacked ? 4 : labelWidth,
    right = 92,
    range = width - left - right;
  const vals = rows.map((r) => r[field]).filter((v) => v !== null && v !== undefined),
    lo = Math.min(0, ...vals),
    hi = Math.max(0, ...vals);
  const span = hi - lo || 1;
  const x = (v) => left + ((v - lo) / span) * range;
  const zero = x(0);
  return `<svg width="${width}" viewBox="0 0 ${width} ${h}" role="img" aria-label="${esc(title)} · yatay çubuk grafik"><line x1="${zero}" x2="${zero}" y1="3" y2="${h - 12}" class="axis"/>${rows
    .map((r, i) => {
      const v = r[field],
        y = 20 + i * step + (stacked ? 8 : 0);
      return `${stacked ? `<text x="${left}" y="${y - 7}">${esc(r.name)}</text>` : `<text x="${left - 10}" y="${y + 12}" text-anchor="end">${esc(r.name)}</text>`}${v === null || v === undefined ? `<text x="${left + 6}" y="${y + 12}">—</text>` : `<rect x="${Math.min(x(v), zero)}" y="${y}" width="${Math.max(1, Math.abs(x(v) - zero))}" height="19" rx="3" fill="${signedColor ? (v < 0 ? "#c56b75" : "#5a9d85") : "#5c869e"}"/><text class="value-label" x="${Math.max(x(v), zero) + 7}" y="${y + 14}" text-anchor="start">${fmt(v, digits)}</text>`}`;
    })
    .join("")}</svg>`;
}
function lineChart(title, series, categories, options = {}) {
  if (!series.some((s) => s.values.some((v) => v !== null))) return empty();
  const digits = options.counts ? 0 : 2;
  return chartBox(
    title,
    (width) => lineSvg(title, series, categories, { ...options, width: Math.max(width, 78 + (categories.length - 1) * 36) }),
    ["Dönem", ...categories],
    series.map((s) => [s.name, ...s.values.map((v) => fmt(v, digits))]),
  );
}
function lineSvg(
  title,
  series,
  categories,
  { width = 720, height = 330, counts = false, bounds = null, labels = true } = {},
) {
  const values = series.flatMap((s) => s.values.filter((v) => v !== null));
  const min = Math.min(...values),
    max = Math.max(...values),
    pad = (max - min) * 0.17 || Math.max(Math.abs(max) * 0.1, 1);
  const lo = bounds ? bounds[0] : min < 0 ? min - pad : Math.max(0, min - pad),
    hi = bounds ? bounds[1] : max + pad;
  const left = 52,
    right = 26,
    top = 33,
    bottom = 46,
    iw = width - left - right,
    ih = height - top - bottom;
  const digits = counts ? 0 : 2,
    shown = !counts && categories.length > 1 && iw / (categories.length - 1) < 44 ? 1 : digits; // dar aralıkta etiketler çakışmasın; tam değer ipucunda
  const xx = (i) => left + (categories.length > 1 ? (i / (categories.length - 1)) * iw : iw / 2),
    yy = (v) => top + ((hi - v) / (hi - lo || 1)) * ih;
  let body = "";
  for (let i = 0; i <= 4; i++) {
    const v = lo + ((hi - lo) * i) / 4,
      y = yy(v);
    body += `<line x1="${left}" x2="${width - right}" y1="${y}" y2="${y}" class="grid"/><text x="${left - 9}" y="${y + 4}" text-anchor="end">${fmt(v, digits)}</text>`;
  }
  body += categories
    .map((c, i) => `<text x="${xx(i)}" y="${height - 17}" text-anchor="middle">${esc(c)}</text>`)
    .join("");
  for (let si = 0; si < series.length; si++) {
    const s = series[si];
    let segment = [];
    const flush = () => {
      if (segment.length)
        body += `<polyline points="${segment.join(" ")}" fill="none" stroke="${s.color}" stroke-width="2.5" stroke-linejoin="round"/>`;
      segment = [];
    };
    s.values.forEach((v, i) => {
      if (v === null) {
        flush();
        return;
      }
      segment.push(`${xx(i)},${yy(v)}`);
    });
    flush();
    s.values.forEach((v, i) => {
      if (v === null || v < lo || v > hi) return;
      body += `<circle cx="${xx(i)}" cy="${yy(v)}" r="3.8" fill="${s.color}"><title>${esc(s.name)} · ${esc(categories[i])}: ${fmt(v, digits)}</title></circle>`;
      if (labels)
        body += `<text x="${xx(i)}" y="${yy(v) + labelShift(series, si, i)}" text-anchor="middle" class="value-label">${fmt(v, shown)}</text>`;
    });
  }
  return `<svg width="${width}" viewBox="0 0 ${width} ${height}" role="img" aria-label="${esc(title)} · dönem çizgi grafiği">${body}</svg>`;
}
// Aynı aydaki iki serinin etiketleri birbirine ve öteki çizginin noktasına yazılmasın: yüksek olan üstte, alçak olan altta.
function labelShift(series, si, i) {
  const v = series[si].values[i],
    others = series.filter((s, j) => j !== si && s.values[i] !== null).map((s) => s.values[i]);
  if (!others.length) return -11;
  const above = others.filter((o) => o > v).length;
  return above > 0 && above >= others.length / 2 ? 17 : others.includes(v) && si % 2 ? 17 : -11;
}
// Sıralamaya girmeyen kayıtlar: hangi bölümün verisi eksik, açıkça yazılır ("aşım yok" ile karışmasın).
function rankingGap(p) {
  if (!p.incomplete) return "";
  return `Eksik veri nedeniyle sıralanamayan ${fmt(p.incomplete, 0)} bölüm–gider kaydı: ${p.incompleteDepartments.join(", ")}`;
}
function topThree() {
  const p = data.priority,
    sel = data.selection,
    ready = sel.years.length === 1 && sel.years[0] === meta.budgetYear,
    head = `<div class="panel-head"><div><h3>En büyük 3 bütçe aşımı</h3><div class="panel-subtitle">Etkin dönem: ${esc(periodText(sel.years, sel.months))} · ${sel.departments.length} bölüm · bölüm–alt gider bazında · ${esc(basisText())}</div></div>${ready && p.rows.length ? `<button data-page="priority">Tüm aşımlar (${fmt(p.toplam ?? p.rows.length, 0)}) →</button>` : ""}</div>`;
  if (!ready)
    return `<section class="panel top3">${head}<p class="control-note">Sıralama yalnız bütçe yılı (${meta.budgetYear}) tek başına seçiliyken hesaplanır.</p></section>`;
  const gap = p.incomplete ? `<p class="control-note">${esc(rankingGap(p))}</p>` : "";
  if (!p.rows.length && p.incomplete)
    return `<section class="panel top3">${head}<p class="control-note"><strong>Eksik veri nedeniyle sıralanamadı.</strong></p>${gap}</section>`;
  if (!p.rows.length)
    return `<section class="panel top3">${head}<p class="control-note">Seçili dönemde bütçeyi aşan bölüm–gider kaydı yok.</p></section>`;
  return `<section class="panel top3">${head}<ol class="top3-list">${p.rows
    .slice(0, 3)
    .map(
      (r, i) =>
        `<li><span class="rank">${i + 1}</span><div><strong class="bad">${esc(overText(r))}</strong><span class="metric-label">${managerName(r, " · ")}gerçekleşen ${fmt(r.actual)}, bütçe ${fmt(r.budget)} milyon TL</span><div class="top3-actions"><button class="line-link" data-line="${r.code}" data-line-department="${esc(r.department)}">Kaynak kalemleri aç</button><button class="note-button ${r.status === "pending" ? "pending-note" : ""}" data-note="${i}">${esc(r.note || (r.stale ? "Tutar değişti · yeniden açıklama gir" : "＋ Açıklama ekle"))}</button></div></div></li>`,
    )
    .join("")}</ol>${gap}</section>`;
}
function renderGeneral() {
  const years = data.selection.years,
    selected = data.selection.months,
    rows = data.general.trend;
  const series = years.map((y, i) => ({
    name: `${y} Gerçekleşen`,
    color: palette[i % palette.length],
    values: selected.map((m) => rows.find((r) => r.year === y && r.month === m)?.actual ?? null),
  }));
  if (years.length === 1 && years[0] === meta.budgetYear)
    series.push({
      name: `${meta.budgetYear} Bütçe`,
      color: "#c28a50",
      values: selected.map((m) => rows.find((r) => r.month === m)?.budget ?? null),
    });
  const chart = lineChart(
    "Aylık bütçe ve gerçekleşen",
    series,
    selected.map((m) => months[m - 1].slice(0, 3)),
    { height: 350, bounds: trendBounds },
  );
  // Müdürlük seviyesi olmayan şirkette aynı grafikler bölüm bazında çizilir.
  const grouped = meta.levels.manager.acik;
  const bases = grouped
    ? data.general.managers
    : data.departments.expense
        .filter((r) => r.kind === "department")
        .map((r) => ({
          name: r.name,
          actual: r.values.reduce((t, v) => (v.actual === null || t === null ? null : t + v.actual), 0),
          gap: years.length === 1 ? r.values[0].gap : null,
        }));
  return (
    topThree() +
    cards(data.general.cards) +
    (meta.custom && !meta.features.revenue ? "" : opexStrip()) +
    `<div class="general-grid">${panel(grouped ? "Müdürlük bazında gerçekleşen gider" : "Bölüm bazında gerçekleşen gider", bars(grouped ? "Müdürlük bazında gerçekleşen gider" : "Bölüm bazında gerçekleşen gider", bases), "Seçili yıl ve ayların toplamı")}${panel(grouped ? "Müdürlük bazında bütçe sapması" : "Bölüm bazında bütçe sapması", bars(grouped ? "Müdürlük bazında bütçe sapması" : "Bölüm bazında bütçe sapması", bases, { field: "gap", signedColor: true }), "Bütçe − gerçekleşen · Milyon TL")}<section class="panel trend-panel"><div class="panel-head"><div><h3>Aylık bütçe ve gerçekleşen</h3><div class="panel-subtitle">Her ayın kendi değeri · Milyon TL</div></div></div>${legend(series.map((s) => [s.name, s.color]))}${chart}<div class="zoom-controls"><span>Dikey aralık</span><input id="ymin" type="number" aria-label="Grafik alt sınırı" placeholder="Alt" value="${trendBounds?.[0] ?? ""}"><input id="ymax" type="number" aria-label="Grafik üst sınırı" placeholder="Üst" value="${trendBounds?.[1] ?? ""}"><button data-zoom="apply">Uygula</button><button data-zoom="in" aria-label="Yakınlaştır">+</button><button data-zoom="out" aria-label="Uzaklaştır">−</button><button data-zoom="up" aria-label="Aralığı yukarı kaydır">↑</button><button data-zoom="down" aria-label="Aralığı aşağı kaydır">↓</button><button data-zoom="reset">Sıfırla</button></div></section></div>`
  );
}
// OPEX / ciro özeti: Bölüm analizindeki oranın genel toplamı. Önceden yalnız Bölüm analizi sekmesinde
// ikinci düğmenin arkasındaydı; kullanıcı bulamadı. Kart, tam tabloya tek tıkla götürür.
function opexNote() {
  const d = data.departments,
    parts = [];
  if (d.opexMissing.length) parts.push("Gerçekleşen gideri eksik, toplamlar boş bırakıldı: " + d.opexMissing.join(", "));
  if (d.opexExcluded.length) parts.push("Kıyas dışı (önceki yıl gideri veya ciro eksik): " + d.opexExcluded.join(", "));
  return parts.map((p) => `<p class="control-note">${esc(p)}</p>`).join("");
}
function opexStrip() {
  const total = (data.departments?.opex || []).find((r) => r.kind === "total"),
    v = total?.values.find((x) => x.year === meta.budgetYear) || total?.values.at(-1);
  const head = `<div class="panel-head"><div><h3>OPEX / şirket cirosu</h3><div class="panel-subtitle">Seçili bölümlerin gideri ÷ şirket cirosu · ${esc(periodText(data.selection.years, data.selection.months))}${state.opexLocal ? " · tablo bölümleri listesine göre" : ""}</div></div><button data-page="departments" data-opex="1">Bölüm bazında OPEX / ciro →</button></div>`;
  if (!v || v.actual === null || v.actual === undefined)
    return `<section class="panel">${head}<p class="control-note"><strong>Oran hesaplanamadı.</strong> ${esc(data.departments.opexReason || "Seçimde karşılaştırılabilir bölüm yok.")}</p></section>`;
  return `<section class="panel">${head}<div class="cards">${card("Gerçekleşen OPEX / ciro", pct(v.actual), `${v.year}`)}${card("Bütçe OPEX / ciro", v.budget === null || v.budget === undefined ? "—" : pct(v.budget), `${v.year} bütçe`)}${card("Önceki yıla göre iyileşme", v.annualImprovement === null || v.annualImprovement === undefined ? "—" : pct(v.annualImprovement), "Oran düştükçe olumlu", signed(v.annualImprovement))}${card("Bütçeye göre iyileşme", v.budgetImprovement === null || v.budgetImprovement === undefined ? "—" : pct(v.budgetImprovement), "Bütçe oranının altı olumlu", signed(v.budgetImprovement))}</div>${opexNote()}</section>`;
}
function combo(title, rows, totals = false, filled = null) {
  const years = data.selection.years,
    ms = totals ? [null] : data.selection.months;
  const categories = totals ? ["Seçili aylar"] : ms.map((m) => months[m - 1].slice(0, 3));
  const values = rows.flatMap((r) => [r.actual, r.budget]).filter((v) => v !== null);
  if (!values.length) return empty();
  const b = ms.map(
    (m) => rows.find((r) => r.year === meta.budgetYear && (totals || r.month === m))?.budget ?? null,
  );
  const least = ms.length * Math.max(years.length, 1) * 34 + 64,
    actual = (y, i) => rows.find((r) => r.year === y && (totals || r.month === ms[i]))?.actual ?? null;
  return (
    legend([
      ...years.map((y, i) => [`${y} Gerçekleşen`, palette[i % palette.length]]),
      ...(b.some((v) => v !== null) ? [[`${meta.budgetYear} Bütçe${filled ? " · kaynakta yok" : ""}`, "#bd743b"]] : []),
    ]) +
    chartBox(
      title,
      (width) => comboSvg(title, { categories, values, ms, b, actual, years, filled, width: Math.max(width, least) }),
      ["Dönem", ...categories],
      [
        ...years.map((y) => [`${y} Gerçekleşen`, ...ms.map((_, i) => fmt(actual(y, i), 0))]),
        ...(b.some((v) => v !== null) ? [[`${meta.budgetYear} Bütçe`, ...b.map((v) => fmt(v, 0))]] : []),
      ],
    )
  );
}
function comboSvg(title, { categories, values, ms, b, actual, years, filled, width }) {
  const height = 290,
    left = 48,
    top = 32,
    bottom = 43;
  const hi = Math.max(...values) * 1.2 || 1,
    iw = width - left - 16,
    ih = height - top - bottom,
    slot = iw / Math.max(ms.length, 1),
    barW = Math.min(38, (slot * 0.65) / Math.max(years.length, 1));
  const x = (i) => left + slot * (i + 0.5),
    yy = (v) => top + ih - (v / hi) * ih;
  let out = "";
  for (let i = 0; i <= 4; i++) {
    const v = (hi * i) / 4;
    out += `<line class="grid" x1="${left}" x2="${width - 12}" y1="${yy(v)}" y2="${yy(v)}"/><text x="${left - 7}" y="${yy(v) + 4}" text-anchor="end">${fmt(v, 0)}</text>`;
  }
  categories.forEach(
    (cat, i) => (out += `<text x="${x(i)}" y="${height - 14}" text-anchor="middle">${esc(cat)}</text>`),
  );
  for (let yi = 0; yi < years.length; yi++)
    for (let mi = 0; mi < ms.length; mi++) {
      const v = actual(years[yi], mi);
      if (v === null) continue;
      const bx = x(mi) + (yi - (years.length - 1) / 2) * barW - barW * 0.42;
      out += `<rect x="${bx}" y="${yy(v)}" width="${barW * 0.84}" height="${top + ih - yy(v)}" rx="2" fill="${palette[yi % palette.length]}"><title>${years[yi]} ${esc(categories[mi])}: ${fmt(v, 0)}</title></rect><text class="value-label" text-anchor="middle" x="${bx + barW * 0.42}" y="${yy(v) - 7}">${fmt(v, 0)}</text>`;
    }
  if (b.some((v) => v !== null)) {
    out += `<polyline fill="none" stroke="#bd743b" stroke-width="2.5"${filled ? ' stroke-dasharray="6 5"' : ""} points="${b.map((v, i) => (v === null ? "" : `${x(i)},${yy(v)}`)).join(" ")}"/>`;
    b.forEach((v, i) => {
      if (v !== null)
        out += `<circle cx="${x(i)}" cy="${yy(v)}" r="4" fill="#bd743b"/><text x="${x(i)}" y="${yy(v) + 18}" text-anchor="middle" class="value-label on-bar">${fmt(v, 0)}</text>`;
    });
  }
  return `<svg width="${width}" viewBox="0 0 ${width} ${height}" role="img" aria-label="${esc(title)} · sütun ve bütçe çizgi grafiği">${out}</svg>`;
}
function segments(id, entries, current) {
  return `<div class="segments">${entries.map(([value, text]) => `<button data-mode="${id}" data-value="${value}" class="${current === value ? "active" : ""}">${text}</button>`).join("")}</div>`;
}
function renderStaff() {
  return `<div class="section-tools">${segments(
    "staff",
    [
      ["monthly", "Yıl / ay bazında"],
      ["averages", "Aylık ortalama"],
      ["totals", "Seçili aylar toplamı (adam-ay)"],
    ],
    staffMode,
  )}<span class="control-note">Başlıklar kaynak Excel’den okunur. Çok yıl seçildiğinde grafik yatay genişler.</span></div><div class="chart-grid">${data.staff.map((s) => panel(s.name, combo(s.name, s[staffMode], staffMode !== "monthly", s.budgetFilled), staffNote(s))).join("")}</div>`;
}
// Boş bütçe satırı başka göstergenin bütçesiyle tamamlanır (python/personel.py); çizgi kaynak bütçesi sanılmasın.
function staffNote(s) {
  const parts = [];
  if (s.titleVariants?.length > 1) parts.push(...s.titleVariants.map((v) => `${v.name}: ${v.departments.join(", ")}`));
  if (s.budgetFilled)
    parts.push(
      `Kaynakta bütçesi boş bölüm: ${s.budgetFilled.departments}`,
      `Çizgide kullanılan gösterge bütçesi: ${s.budgetFilled.source}`,
    );
  return parts.join(" · ");
}
function pair(c) {
  return `${fmt(c.value, 0)} (${pct(c.rate)})`;
}
function renderTransactions() {
  const columns = [...data.selection.months.map((m) => months[m - 1]), "Seçili aylar toplamı"];
  let rows = "";
  for (const block of data.transactions.rows) {
    const closed = yearsClosed.has(block.year);
    rows += `<tr class="year-row"><td><button class="collapse" data-year="${block.year}" aria-label="${block.year} · metrikler" aria-expanded="${!closed}">${closed ? "＋" : "−"}</button>${block.year}</td>${block.values.map((v) => `<td>${fmt(v.actual, 0)}</td>`).join("")}</tr>`;
    if (!closed) {
      const metrics = [
        ["Gerçekleşen", (v) => fmt(v.actual, 0), ""],
        ...(block.year === meta.budgetYear ? [["Bütçe", (v) => fmt(v.budget, 0), ""]] : []),
        ["Önceki yıla göre değişim", (v) => pair(v.annual), ""],
        ...(block.year === meta.budgetYear
          ? [["Bütçeye göre sapma", (v) => `${fmt(v.gap.value, 0)} (${pct(v.gapRate)})`, "gap"]]
          : []),
      ];
      for (const [name, formatter, kind] of metrics)
        rows += `<tr class="detail"><td>${name}</td>${block.values.map((v) => `<td class="${kind === "gap" ? signed(v.gap.value, false) : ""}">${formatter(v)}</td>`).join("")}</tr>`;
    }
  }
  return (
    cards(data.transactions.cards, true, data.transactions.name) +
    panel(
      "Yıl ve ay bazında · " + data.transactions.name,
      `<div class="scroll-table" tabindex="0"><table><thead><tr><th>Yıl / metrik</th>${columns.map((c) => `<th>${esc(c)}</th>`).join("")}</tr></thead><tbody>${rows || `<tr><td colspan="14">Seçime uygun kayıt yok.</td></tr>`}</tbody></table></div>`,
      "Yılların yanındaki + / − ile metrikleri açın. Sapma = bütçe − gerçekleşen; bütçeyi aşan adet yeşil.",
    )
  );
}
function hoverAttr(history, name) {
  return `tabindex="0" data-hover="${esc(JSON.stringify({ history, name }))}"`;
}
function detailRow(row, kind) {
  const name =
    kind === "detail"
      ? `<button class="line-link" data-line="${row.code}" title="Kalem ayrıntısını aç">${esc(row.name)}</button>`
      : esc(row.name);
  return `<tr class="${kind}"><td>${kind === "group" ? `<button class="collapse" data-group="${esc(row.name)}" aria-label="${esc(row.name)} · alt giderler" aria-expanded="${groupsOpen.has(row.name)}">${groupsOpen.has(row.name) ? "−" : "＋"}</button>` : ""}${name}</td><td ${hoverAttr(row.history || [], row.name)}>${fmt(row.actual)}</td><td>${fmt(row.budget)}</td><td class="${signed(row.gap)}">${fmt(row.gap)}</td><td class="${signed(row.rate)}">${pct(row.rate)}</td></tr>`;
}
function donut(groups) {
  const vals = groups.map((g) => g.actual);
  if (vals.some((v) => v === null || v < 0) || !vals.some((v) => v > 0))
    return empty("Seçim için gider dağılımı hesaplanamıyor.");
  const sum = vals.reduce((a, b) => a + b, 0);
  let angle = -Math.PI / 2,
    out = "";
  const cx = 165,
    cy = 145,
    r = 90;
  const points = [];
  groups.forEach((g, i) => {
    const share = g.actual / sum;
    if (!share) return;
    const end = angle + share * Math.PI * 2,
      mid = (angle + end) / 2;
    const x1 = cx + Math.cos(angle) * r,
      y1 = cy + Math.sin(angle) * r,
      x2 = cx + Math.cos(end) * r,
      y2 = cy + Math.sin(end) * r;
    if (share > 0.999999)
      out += `<circle cx="${cx}" cy="${cy}" r="${r}" fill="none" stroke="${palette[i % palette.length]}" stroke-width="34"/>`;
    else
      out += `<path d="M${x1},${y1} A${r},${r} 0 ${share > 0.5 ? 1 : 0} 1 ${x2},${y2}" fill="none" stroke="${palette[i % palette.length]}" stroke-width="34"><title>${esc(g.name)}: ${pct(share)}</title></path>`;
    points.push({ x: cx + Math.cos(mid) * 125, y: cy + Math.sin(mid) * 125, share });
    angle = end;
  });
  for (let i = 0; i < points.length; i++)
    for (let j = 0; j < i; j++)
      if (Math.abs(points[i].x - points[j].x) < 60 && Math.abs(points[i].y - points[j].y) < 18)
        points[i].y += 20;
  out += points
    .map((p) => `<text x="${p.x}" y="${p.y}" text-anchor="middle" class="value-label">${pct(p.share)}</text>`)
    .join("");
  out += `<text x="${cx}" y="${cy - 3}" text-anchor="middle">GERÇEKLEŞEN</text><text x="${cx}" y="${cy + 17}" text-anchor="middle">GİDER DAĞILIMI</text>`;
  return `<div class="chart"><svg viewBox="0 0 330 290" role="img" aria-label="Gerçekleşen giderlerin ana gider dağılımı">${out}</svg></div><div class="donut-legend">${groups.map((g, i) => `<div><i style="background:${palette[i % palette.length]}"></i>${esc(g.name)}<b>${pct(g.actual / sum)}</b></div>`).join("")}</div>`;
}
function renderDetail() {
  let rows = "";
  for (const g of data.detail.groups) {
    rows += detailRow(g, "group");
    if (groupsOpen.has(g.name)) rows += g.items.map((r) => detailRow(r, "detail")).join("");
  }
  rows += detailRow({ name: "TOPLAM", ...data.detail.total, history: [] }, "total");
  return `<div class="detail-grid">${panel("Ana ve alt giderler", `<div class="scroll-table" tabindex="0"><table><thead><tr><th>Gider kalemi</th><th>Gerçekleşen<br>Milyon TL</th><th>Bütçe<br>Milyon TL</th><th>Bütçe − gerçekleşen<br>Milyon TL</th><th>Sapma %</th></tr></thead><tbody>${rows}</tbody></table></div>`, "Alt gider adına tıklayarak bütçe, gerçekleşen, hacim / birim maliyet etkisi ve kaynak hücrelerini açın. Gerçekleşen hücresinin üzerine gelerek seçili yılların trendini görün.")}<section class="panel donut-panel"><div class="panel-head"><h3>Ana giderlerin payı</h3></div>${donut(data.detail.groups)}</section></div>`;
}
function localList(key) {
  const current = state[key] ?? meta.options.department;
  return `<div class="local-filter"><details><summary>Tablo bölümleri · ${current.length} seçili</summary><div class="listbox"><div class="filter-heading"><button data-local-all="${key}">Tümü</button><button data-local-none="${key}">Temizle</button></div>${meta.options.department.map((n, i) => `<label><input type="checkbox" data-local="${key}" data-index="${i}" ${current.includes(n) ? "checked" : ""}>${esc(n)}</label>`).join("")}</div></details></div>`;
}
function matrix(rows, fields) {
  if (!meta.levels.manager.acik) rows = rows.filter((r) => r.kind !== "manager");
  return `<div class="scroll-table" tabindex="0"><table><thead><tr><th>Bölüm / düzey</th>${fields.map((f) => `<th>${esc(f.label)}</th>`).join("")}</tr></thead><tbody>${
    rows
      .map(
        (r) =>
          `<tr class="${r.kind}"><td>${esc(r.name)}</td>${fields
            .map((f) => {
              const v = r.values.find((v) => v.year === f.year)?.[f.key];
              return `<td class="${f.color ? signed(v) : ""}">${f.percent ? pct(v) : fmt(v)}</td>`;
            })
            .join("")}</tr>`,
      )
      .join("") || `<tr><td colspan="20">Karşılaştırılabilir kayıt yok.</td></tr>`
  }</tbody></table></div>`;
}
function renderDepartments() {
  const ratio = departmentMode === "opex",
    years = data.selection.years,
    fields = [];
  for (const year of years) {
    fields.push({
      year,
      key: "actual",
      label: `${year} Gerçekleşen${ratio ? "" : " · Milyon TL"}`,
      percent: ratio,
    });
    // Bütçe yılı seçili değilken de önceki yılı kaynakta olan yıl kendi önceki yılıyla karşılaştırılır.
    if (ratio && !years.includes(meta.budgetYear) && data.departments.opex.some((r) => r.values.some((v) => v.year === year && v.annualImprovement !== null)))
      fields.push({ year, key: "annualImprovement", label: `${year - 1} yılına göre iyileşme %`, percent: true, color: true });
    if (year === meta.budgetYear) {
      fields.push({
        year,
        key: "budget",
        label: `${year} Bütçe${ratio ? "" : " · Milyon TL"}`,
        percent: ratio,
      });
      if (ratio)
        fields.push(
          {
            year,
            key: "annualImprovement",
            label: `${year - 1} yılına göre iyileşme %`,
            percent: true,
            color: true,
          },
          { year, key: "budgetImprovement", label: "Bütçeye göre iyileşme %", percent: true, color: true },
        );
      else
        fields.push(
          { year, key: "gap", label: "Bütçe − gerçekleşen · Milyon TL", color: true },
          { year, key: "rate", label: "Sapma %", percent: true, color: true },
        );
    }
  }
  const tools = `<div class="section-tools">${segments(
    "department",
    [
      ["expense", "Bölüm bazlı gider tutarı"],
      ...(meta.custom && !meta.features.revenue ? [] : [["opex", "OPEX / ciro oranı"]]),
    ],
    departmentMode,
  )}${ratio ? localList("opexLocal") : ""}</div>`;
  return (
    tools +
    panel(
      meta.levels.manager.acik
        ? ratio
          ? "Bölüm ve müdürlük bazında OPEX / şirket cirosu"
          : "Bölüm ve müdürlük bazında gider"
        : ratio
          ? "Bölüm bazında OPEX / şirket cirosu"
          : "Bölüm bazında gider",
      matrix(data.departments[departmentMode], fields),
      ratio
        ? "Önceki yıl verisi olmayan bölümler kıyastan çıkarılır. Şirket cirosu bir kez payda olarak kullanılır."
        : meta.levels.manager.acik
          ? "Tutarlar milyon TL. Müdürlük alt toplamları ilgili bölümlerden sonra gelir."
          : "Tutarlar milyon TL.",
    ) +
    (ratio ? opexNote() : "")
  );
}
function renderUnit() {
  const years = data.selection.years,
    year = data.unit.year, // önceki yılıyla karşılaştırılan yıl; bütçe yılı seçiliyse odur
    fields = [];
  for (const y of years)
    if (!year || ![year - 1, year].includes(y)) fields.push({ year: y, key: "actual", label: `${y} Gerçekleşen BM` });
  if (year) {
    fields.push(
      ...[
        ["prior", `${year - 1} Gerçekleşen BM`],
        ["actual", `${year} Gerçekleşen BM`],
        ...(year === meta.budgetYear ? [["budget", `${year} Bütçe BM`]] : []),
        ["inflation", `${year - 1}–${year} Enflasyon %`],
        ["adjusted", `Endekslenmiş ${year - 1} BM`],
        ["rate", "Reel iyileşme %"],
        ["weight", `${year} Direktörlük gider ağırlığı %`],
        ...(meta.levels.manager.acik ? [["managerWeight", "Müdürlük gider ağırlığı %"]] : []),
      ].map(([key, label]) => ({
        year,
        key,
        label,
        percent: ["inflation", "rate", "weight", "managerWeight"].includes(key),
        color: key === "rate",
      })),
    );
  }
  return (
    `<div class="section-tools"><span class="control-note">Endeks eşleşmeli ${data.unit.eligible.length} bölüm · Ağırlıklar karşılaştırılabilir kapsamda yeniden hesaplanır.</span>${localList("bmLocal")}</div>` +
    panel(
      "Endekslenmiş birim maliyet karşılaştırması",
      matrix(data.unit.rows, fields),
      "TL / işlem · Endeks, seçili aylardaki yıllık oranların aritmetik ortalamasıdır.",
    ) +
    (data.unit.excluded.length
      ? `<p class="control-note">${data.unit.eligible.length}/${data.unit.scope} bölüm kıyasta; toplamlar yalnız bu bölümleri kapsar · ${esc(data.unit.excluded.map(([n, why]) => `${n}: ${why}`).join(" · "))}</p>`
      : "") +
    `<div class="summary-wide"><div><h3>Genel reel iyileşme</h3><p>Seçili karşılaştırılabilir bölümler · Güncel gider ağırlıklarıyla</p></div><div class="number ${signed(data.unit.rate)}">${pct(data.unit.rate)}</div></div>`
  );
}
// Açıklamalar tam ay kümesine bağlıdır: ay seçimi değişince ekrandan kalkanlar burada adıyla anılır.
function otherNotes() {
  return (data.otherNotes || [])
    .map(
      (o) =>
        `<div class="notice">${o.count} açıklama başka ay seçiminde kayıtlı: ${esc(monthSpan(o.months))}. <button class="line-link" data-note-months="${o.months.join(",")}">Bu ay seçimine geç</button></div>`,
    )
    .join("");
}
function renderPriority() {
  const p = data.priority,
    filtered = p.rows.filter((r) =>
      // Arama ekrandaki (çevrilmiş) adlarla da eşleşir
      fold(`${r.department} ${r.item} ${r.group} ${tx(r.department)} ${tx(r.item)} ${tx(r.group)}`).includes(
        fold(prioritySearch.trim()),
      ),
    );
  const ready = data.selection.years.length === 1 && data.selection.years[0] === meta.budgetYear;
  const table = `<div class="scroll-table" tabindex="0"><table class="cards-on-phone"><thead><tr><th>Bölüm / alt gider</th><th>Gerçekleşen<br>Milyon TL</th><th>Bütçe<br>Milyon TL</th><th>Durum</th><th>Açıklama</th></tr></thead><tbody>${filtered.map((r, i) => `<tr><td><span class="rank">${p.rows.indexOf(r) + 1}</span><strong>${esc(r.department)}</strong><br><button class="line-link metric-label" data-line="${r.code}" data-line-department="${esc(r.department)}" title="Kalem ayrıntısını aç">${esc(r.item)}</button></td><td data-label="${esc(tx("Gerçekleşen"))}">${fmt(r.actual)}</td><td data-label="${esc(tx("Bütçe"))}">${fmt(r.budget)}</td><td class="bad"><strong>${esc(overShort(r))}</strong></td><td><button class="note-button ${r.status === "pending" ? "pending-note" : ""}" data-note="${p.rows.indexOf(r)}">${esc(r.note || (r.stale ? "Tutar değişti · yeniden açıklama gir" : "＋ Açıklama ekle"))}</button></td></tr>`).join("") || `<tr><td colspan="6">${!ready ? "Bütçe yılını tek başına seçin." : p.rows.length ? `Aramaya uyan kayıt yok: ${esc(prioritySearch)}` : p.incomplete ? "Eksik veri nedeniyle sıralanamadı." : "Seçimde bütçe aşımı yok."}</td></tr>`}</tbody></table></div>`;
  return (
    `<div class="cards">${card("Brüt bütçe aşımı", fmt(p.gross), "Milyon TL", p.gross > 0 ? "bad" : "")}${card("Net bütçeyi aşan bölüm", fmt(p.netDepartments, 0), p.incomplete && p.netDepartments !== null ? `bölüm · Eksik verisi olan hariç: ${esc(p.incompleteDepartments.join(", "))}` : "bölüm")}${card("En büyük 5 aşımın payı", pct(p.top5), "Brüt bütçe aşımı içindeki pay")}${card("Bölüm–gider aşım kaydı", ready && (p.rows.length || !p.incomplete) ? fmt(p.rows.length, 0) : "—", p.incomplete ? `kayıt · ${fmt(p.incomplete, 0)} kayıt sıralanamadı` : "kayıt")}</div>${p.incomplete ? `<div class="notice">${esc(rankingGap(p))}</div>` : ""}${otherNotes()}<div class="section-tools"><input class="mini-search" id="prioritySearch" value="${esc(prioritySearch)}" placeholder="Bölüm veya gider ara" aria-label="Sapma tablosunda ara"><div><button data-comments="review">Açıklamaları toplu düzenle</button> <button id="importNotesBtn">Açıklama yükle</button> <button id="mergeNotesBtn">Rapor açıklamalarını birleştir</button></div></div>` +
    panel(
      "En büyük 10 bütçe aşımı",
      bars(
        "En büyük 10 bütçe aşımı",
        p.rows.slice(0, 10).map((r) => ({ name: `${r.department} · ${r.item}`, actual: r.overrun })),
        { labelWidth: 300 },
      ),
      "Bölüm–alt gider bazında brüt aşım · Milyon TL",
    ) +
    `<div style="height:18px"></div>` +
    panel(
      "Bütçe aşımı ve açıklamalar",
      table,
      `${basisText()}. Değiştirmek için ayar Excel’indeki “Dosya ve Konum Ayarları” sayfasına Rapor / karsilastirma_butcesi satırı ekleyip “İlk bütçe” ya da “Güncel bütçe” yazın. Açıklamalar tam seçili ay kümesine bağlıdır. ${data.noteCount} kayıtlı açıklama.`,
    )
  );
}
function showModal(title, body) {
  const modal = $("#modal");
  $("#modalTitle").textContent = title;
  if (!modal.open) modalOpener = focusMark();
  const inside = modal.open && $("#modalBody").contains(document.activeElement);
  $("#modalBody").innerHTML = body;
  modal.classList.remove("wide");
  if (!modal.open) modal.showModal();
  // Pencere içindeki düğme yeni içeriği açtıysa odak sayfanın arkasına düşmesin.
  else if (inside && document.activeElement === document.body) $("#modalClose").focus();
}
// Pencereyi açan düğme bu sırada yeniden çizildiyse tarayıcı odağı geri veremez.
let modalOpener = null;
$("#modal").addEventListener("close", () => {
  if (document.activeElement === document.body || !document.activeElement) restoreFocus(modalOpener);
});
function field(label, id, value = "", type = "text", full = false, mode = "") {
  return `<label class="form-field ${full ? "full" : ""}"><span>${label}</span><div class="input-row"><input id="${id}" type="${type}" value="${esc(value)}">${mode ? `<button type="button" data-pick="${id}" data-pick-mode="${mode}">Gözat</button>` : ""}</div></label>`;
}
function sources() {
  sourcePreview = meta.configuration;
  showModal(
    "Kaynaklar ve eşleştirmeler",
    `<div class="form-grid">${field("Ayar Excel dosyası", "settingPath", meta.settings, "text", true, "file")}<div class="form-field full source-actions"><button id="previewSettingsBtn">Seçilen ayarları oku</button><button id="showFilesBtn" class="primary">Dosyaları gör · Excel'de aç</button><button id="definitionsBtn">Tanımlar</button></div>${field("Maliyet dosyaları klasörü", "costFolder", sourcePreview.locations.costFolder, "text", true, "folder")}${field("Ciro ve tutar kontrol dosyası", "controlFile", sourcePreview.locations.controlFile, "text", true, "file")}${field("Endeks dosyası", "indexFile", sourcePreview.locations.indexFile, "text", true, "file")}${field("Kaynak kapanış yılı", "closingYear", meta.closing[0], "number")}${field("Kaynak kapanış ayı", "closingMonth", meta.closing[1], "number")}</div><p class="control-note">${window.BUTCE_DEMO ? "Demo, konumları ve yüklediğiniz dosyaları yalnız bu sekmede hatırlar." : "Konumları bir kez kaydedin; sonraki açılışlarda hatırlanır."} Değişiklikte yeniden seçebilirsiniz. Konum kaydı öncesinde ayar Excel’inin yedeği alınır; eşleştirme sayfaları korunur.</p><div id="mappingPreview">${mappingPreview(sourcePreview)}</div><details><summary>Dosya adında yıl / ay kontrolü</summary>${rawTable(["Dosya", "Dönem", "Seçim sonucu"], meta.files || [])}</details><details><summary>Okunan bölüm kaynakları · ${meta.sources.length}</summary>${rawTable(
      ["Bölüm", "Dosya"],
      meta.sources.map((s) => [s.department, s.file]),
    )}</details><div class="modal-actions"><button id="saveLocationsBtn" class="primary">Konumları kaydet ve yenile</button><button id="loadSourcesBtn">Yalnız kaynakları yenile</button></div>`,
  );
  for (const k of sourcePreview.fixed || []) {
    // Yeri Tanımlar'da belirlenen kaynak buradan değiştirilmez.
    const input = $("#" + k);
    input.disabled = true;
    input.nextElementSibling.remove();
    input.value = input.value || "—";
    input.closest("label").insertAdjacentHTML("beforeend", '<small class="control-note">Yeri Tanımlar ekranında belirlenir.</small>');
  }
}
function mappingPreview(config) {
  const levels = [
    ["mudurluk", "Müdürlük", "manager"],
    ["direktorluk", "Direktörlük", "director"],
    ["mudurluk_alti", "Müdürlük altı", "submanager"],
    ["lokasyon", "Lokasyon", "location"],
  ].filter(([, , k]) => !config.levels || config.levels[k].acik);
  return `${config.error ? `<div class="notice">${esc(config.error)}</div>` : ""}<details open><summary>Tüm bölüm eşleştirmeleri · ${config.mappings.length} kayıt</summary>${rawTable(
    ["Bölüm", ...levels.map(([, label]) => label), "Kontrol bölümü", "Endeks adı"],
    config.mappings.map((m) => [
      m.department,
      ...levels.map(([code]) => m[code]),
      m.kontrol_bolumu,
      m.endeks,
    ]),
  )}</details><details><summary>Ana gider grupları</summary>${rawTable(["İlk indeks", "Son indeks", "Ana gider adı"], config.expenseGroups || [], [0, 1])}</details><details><summary>Gider birleştirme eşleştirmeleri</summary>${rawTable(["Kaynak indeks", "Rapor indeksi", "Rapor gider adı"], config.expenseMappings || [], [0, 1])}</details><details><summary>Okunmayacak ortak sayfalar</summary>${rawTable(
    ["Sayfa"],
    (config.excludedSheets || []).map((n) => [n]),
  )}</details><p class="control-note">Bölüm, müdürlük, lokasyon, kontrol/endeks adları ve gider grupları ayar Excel’indeki tüm kayıtlardan okunur. Yeni bölümün kaynak sayfası ve eşleştirmesi eklendikten sonra yenilemek yeterlidir.</p>`;
}
async function readSettingsPreview() {
  sourcePreview = await api("settings-preview", { settings: $("#settingPath").value });
  if (!$("#mappingPreview")) return;   // yanıt gelene kadar pencere kapandı ya da başka pencere açıldı
  $("#settingPath").value = sourcePreview.settings;
  for (const key of ["costFolder", "controlFile", "indexFile"])
    $("#" + key).value = sourcePreview.locations[key];
  $("#mappingPreview").innerHTML = mappingPreview(sourcePreview);
}
function reportDialog() {
  showModal(
    "Excel raporlarını oluştur",
    `<div class="form-grid">${field("Çıktı klasörü", "outputPath", meta.output, "text", true, "folder")}<label class="form-field"><span>Rapor yılı</span><select id="reportYear">${meta.options.year.map((y) => `<option ${y === (data.selection.years.length === 1 ? data.selection.years[0] : meta.budgetYear) ? "selected" : ""}>${y}</option>`).join("")}</select></label><label class="form-field"><span>Rapor dili</span><select id="reportLang"><option value="tr">Türkçe</option><option value="en"${window.BUTCE_LANG === "en" ? " selected" : ""}>English</option></select></label></div><p class="control-note">Aylar: ${esc(data.selection.months.map((m) => months[m - 1]).join(", ") || "Ay seçilmedi")}. Rapor kapsamı: ayar dosyasındaki tüm bölümler. ${meta.levels.manager.acik ? "Her müdürlük için ayrı dosya ve bir genel dosya oluşturulur." : "Bölümlerin açıklama dosyası ve bir genel dosya oluşturulur."}</p><p class="control-note">Kaynaklar yeniden okunur. Çıktılar seçilen klasör altında tarih/saat içeren yeni bir klasöre kaydedilir.</p><div id="reportYearNote" role="status"></div><div id="reportIssues" role="status"></div><div class="modal-actions"><button id="createReportsBtn" class="primary">Raporları oluştur</button></div>`,
  );
  reportIssues();
}
const issueNotice = (n) =>
  `<div class="notice"><strong>${n} açık konu var.</strong> Eksik kaynaklar raporda boş toplam ve uyarı olarak görünür. <button class="line-link" data-issues="1">Kontrol merkezini aç</button></div>`;
// Rapor, ekrandaki bölüm filtresinden bağımsız bütün bölümleri kapsar; açık konular da öyle sayılır.
async function reportIssues() {
  const box = $("#reportIssues"),
    year = Number($("#reportYear").value);
  $("#reportYearNote").innerHTML =
    year === meta.budgetYear
      ? ""
      : `<div class="notice">${year} yılının bütçesi bu kaynakta yok. Rapor, gerçekleşeni önceki yılla karşılaştırır; bütçe, sapma, önemli sapma ve yıl sonu tahmini yer almaz.</div>`;
  if (!data.selection.months.length) return;
  try {
    const { quality } = await api("workspace", { state: { filters: { year: [year], month: data.selection.months } } });
    if (box.isConnected) box.innerHTML = quality.issues.length ? issueNotice(quality.issues.length) : "";
  } catch {}
}
// İşlem sürerken pencerede ilerleme görünür; hata olursa form, girilen değerlerle geri gelir.
async function runJob(kind, args) {
  const body = $("#modalBody"),
    form = document.createDocumentFragment();
  form.append(...body.childNodes);
  body.innerHTML = `<div class="progress" id="jobProgress" role="status">İşlem hazırlanıyor…</div>${window.BUTCE_DEMO ? '<p class="control-note">Tarayıcıda hesaplanıyor… Rapor üretimi 15–40 saniye sürebilir.</p>' : '<button id="cancelJobBtn">Güvenli durdur</button>'}`;
  const progress = $("#jobProgress");
  try {
    return await pollJob(kind, args);
  } catch (err) {
    if (progress.isConnected) {
      body.innerHTML = `<div class="notice" role="alert">${esc(err.message)}</div>`;
      if (form.childNodes.length) body.append(form);
      else body.insertAdjacentHTML("beforeend", '<p class="control-note">Dosyaları düzeltip yeniden deneyebilirsiniz.</p>');
    }
    throw err;
  }
}
function jobResult(result) {
  const list = (rows) => rows.map(([n, item]) => `${n} / ${item}`).join(", ");
  return `<div class="path-result"><strong>${esc(result.message || "İşlem tamamlandı.")}</strong>${(result.details || []).map((d) => `<p>${esc(d)}</p>`).join("")}${
    result.kept?.length
      ? `<p>${result.kept.length} mevcut açıklama korundu: ${esc(list(result.kept))}</p><button id="overwriteNotesBtn">Dosyadaki metinle değiştir (${result.kept.length})</button>`
      : ""
  }${result.replaced?.length ? `<p>${result.replaced.length} mevcut açıklama değiştirildi: ${esc(list(result.replaced))}</p>` : ""}${
    result.groups
      ? `<p>${result.groups} grup/toplam satırı açıklaması yüklenmedi; açıklamalar alt gider satırında saklanır.</p>`
      : ""
  }${result.folder ? `<p>Kaydedilen klasör: ${esc(result.folder)}</p>` : ""}${result.backup ? `<p>Ayar yedeği: ${esc(result.backup)}</p>` : ""}${(result.downloads || []).map((d) => `<a href="${esc(d.url)}" download>${esc(d.name)} ↓</a>`).join("")}</div>${result.issues ? issueNotice(result.issues) : ""}`;
}
async function pollJob(kind, args) {
  await api("job", { kind, args });
  while (true) {
    await new Promise((r) => setTimeout(r, 400));
    const job = await api("job");
    if (job.state === "running") {
      $("#status").textContent = job.stage;
      if ($("#jobProgress"))
        $("#jobProgress").textContent = job.stage + (job.cancelRequested ? " · Durdurma bekleniyor" : "");
      continue;
    }
    if (job.state === "error" || job.state === "cancelled") throw Error(job.error);
    if (job.state !== "done") throw Error("İşlem durumu alınamadı.");
    const result = job.result;
    if (result.meta) {
      meta = result.meta;
      if (["load", "configure", "layout", "define"].includes(kind)) {
        defaults();
        buildFilters();
      }
      await refresh();
    }
    $("#modalBody").innerHTML = jobResult(result);
    if (kind === "import") await refresh();
    return result;
  }
}
async function showAudit() {
  if (!data) return toast(veriYok());
  if (data.ozet) {
    try {
      await tamVeri;
    } catch (e) {
      return toast(e.message);
    }
    if (data.ozet) return;
  }
  const a = data.audit;
  showModal(
    "Doğrulama ve revizyonlar",
    `<p class="control-note">${a.revisions.length} geriye dönük alt gider/bütçe değişikliği · ${a.warnings.length} kaynak uyarısı. Kontroller yalnız dip toplamdadır.</p><details open><summary>Dip toplam kontrolleri</summary>${rawTable(["Kontrol bölümü", "Müdürlük", "Direktörlük", "Dönem", "Kaynak TL", "Kontrol TL", "Fark TL", "Sonuç", "Kaynak", "Bölümler"], a.checks)}</details><details><summary>Geriye dönük alt gider değişiklikleri</summary>${rawTable(["Yeni kapanış", "Etkilenen ay", "Müdürlük", "Bölüm", "Gider kodu", "Alt gider", "Tür", "Önce TL", "Sonra TL", "Değişiklik TL", "Eski kaynak", "Yeni kaynak"], a.revisions, [4])}</details><details><summary>Kaynak uyarıları</summary>${rawTable(["Dönem", "Bölüm", "Dosya", "Uyarı"], a.warnings)}</details>`,
  );
}
// codeCols: kod sütunları (ör. gider kodu) tutar gibi "1,00" değil "1" yazılır.
function rawTable(headers, rows, codeCols = []) {
  const cell = (v, i) =>
    typeof v === "number" ? (codeCols.includes(i) && Number.isInteger(v) ? String(v) : fmt(v)) : esc(v ?? "—");
  return `<div class="scroll-table" tabindex="0"><table><thead><tr>${headers.map((h) => `<th>${esc(h)}</th>`).join("")}</tr></thead><tbody>${rows.map((row) => `<tr>${row.map((v, i) => `<td${typeof v === "number" ? "" : ' class="text"'}>${cell(v, i)}</td>`).join("")}</tr>`).join("")}</tbody></table></div>`;
}
function hover(cell, event) {
  const info = JSON.parse(cell.dataset.hover);
  if (!info.history.length) return;
  const series = [{ name: info.name, color: palette[0], values: info.history.map((h) => h.actual) }],
    chart = series[0].values.some((v) => v !== null)
      ? `<div class="chart">${lineSvg(info.name, series, info.history.map((h) => String(h.year)), { width: 360, height: 180 })}</div>`
      : empty();
  const tip = $("#tooltip");
  tip.innerHTML = `<h3>${esc(info.name)}</h3><p>Aynı seçili aylar · Milyon TL</p>${chart}`;
  tip.hidden = false;
  const box = cell.getBoundingClientRect();
  const x = event?.clientX ?? box.left + box.width / 2,
    y = event?.clientY ?? box.bottom;
  tip.style.left = Math.max(8, Math.min(window.innerWidth - 342, x + 15)) + "px";
  tip.style.top = Math.max(8, Math.min(window.innerHeight - 230, y + 13)) + "px";
}
document.addEventListener("change", (e) => {
  const el = e.target;
  if (el.id === "reportYear") reportIssues();
  if (el.dataset.commentSelect !== undefined) {
    const i = Number(el.dataset.commentSelect);
    el.checked ? commentSelected.add(i) : commentSelected.delete(i);
    $("#commentSelectedCount").textContent = commentSelected.size + " satır seçili";
  }
  if (el.id === "commentFilter") {
    commentFilter = el.value;
    commentSelected.clear();
    renderComments();
  }
  if (el.dataset.filter) {
    const key = el.dataset.filter,
      value = meta.options[key][Number(el.dataset.index)],
      values = new Set(selected(key));
    el.checked ? values.add(value) : values.delete(value);
    state.filters[key] =
      !["year", "month"].includes(key) && values.size === meta.options[key].length ? null : [...values];
    buildFilters();
    schedule();
  }
  if (el.dataset.local) {
    const key = el.dataset.local,
      value = meta.options.department[Number(el.dataset.index)],
      values = new Set(state[key] ?? meta.options.department);
    el.checked ? values.add(value) : values.delete(value);
    state[key] = values.size === meta.options.department.length ? null : [...values];
    schedule();
  }
});
document.addEventListener("click", async (e) => {
  const b = e.target.closest("button");
  if (!b) return;
  // Açılış verisi gelmeden basılan düğme ekrana "Cannot read properties of undefined" yazıyordu (hoyrat testi, 26 Aralık 2026)
  if (!meta) return toast(veriYok());
  if (
    commentOpen &&
    commentDirty.size &&
    (b.id === "modalClose" ||
      b.dataset.page ||
      ["sourceBtn", "workspaceBtn", "reportBtn", "carryPreviousBtn"].includes(b.id))
  ) {
    if (!window.confirm("Kaydedilmemiş taslaklar var. Kaydetmeden çıkılsın mı?")) return;
    commentDirty.clear();
    commentOpen = false;
  }
  if (noteChanged() && (b.id === "modalClose" || (b.dataset.line && $("#modal").contains(b))) && !leaveNote()) return;
  try {
    if (b.dataset.issues) {
      await showWorkspace();
      return;
    }
    if (b.dataset.audit) {
      showAudit();
      return;
    }
    if (b.dataset.noteMonths) {
      state.filters.month = b.dataset.noteMonths.split(",").map(Number);
      buildFilters();
      await refresh();
      $("#pageTitle").focus();
      return;
    }
    if (b.dataset.comments) {
      if (b.dataset.comments === "review") await showComments();
      return;
    }

    if (b.dataset.layoutCell) {
      const i = Number($("#layoutTarget").value),
        param = layoutData.parameters[i],
        coord = b.dataset.layoutCell,
        match = coord.match(/^([A-Z]+)([0-9]+)$/);
      let value = coord;
      if (param[1].includes("satiri")) value = Number(match[2]);
      else if (param[1].includes("sutunu"))
        value = [...match[1]].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
      else if (param[1] === "sayfa") value = layoutData.sheet;
      else if (param[1] === "gider_kalem_sayisi" || param[1] === "tolerans")
        throw Error("Bu alanı parametre tablosunda elle girin.");
      const input = $$("[data-layout-index]").find((el) => Number(el.dataset.layoutIndex) === i);
      if (input) input.value = value;
      toast(param[1] + " için " + value + " seçildi; kaydetmeden önce kontrol edin.");
      return;
    }
    if (b.dataset.replay) {
      const output = $("#historyOutput").value;
      await runJob("replay", { id: b.dataset.replay, output });
      return;
    }
    if (b.dataset.page) {
      page = b.dataset.page;
      if (b.dataset.opex) departmentMode = "opex";
      render();
      $("#pageTitle").focus();
      return;
    }
    if (b.dataset.filterAll) {
      const k = b.dataset.filterAll;
      state.filters[k] = allChosen(k) ? [] : ["year", "month"].includes(k) ? everyValue(k).slice() : null;
      buildFilters();
      schedule();
      return;
    }
    if (b.dataset.mode) {
      if (b.dataset.mode === "staff") staffMode = b.dataset.value;
      else departmentMode = b.dataset.value;
      render();
      return;
    }
    if (b.dataset.group) {
      const g = b.dataset.group;
      groupsOpen.has(g) ? groupsOpen.delete(g) : groupsOpen.add(g);
      render();
      return;
    }
    if (b.dataset.year) {
      const y = Number(b.dataset.year);
      yearsClosed.has(y) ? yearsClosed.delete(y) : yearsClosed.add(y);
      render();
      return;
    }
    if (b.dataset.localAll || b.dataset.localNone) {
      state[b.dataset.localAll || b.dataset.localNone] = b.dataset.localAll ? null : [];
      await refresh();
      return;
    }
    if (b.dataset.pick) {
      b.disabled = true;
      const title = b.closest("label")?.querySelector("span")?.textContent || "";
      const result = await api("pick", { mode: b.dataset.pickMode, title });
      b.disabled = false;
      if (result.value) {
        $("#" + b.dataset.pick).value = result.value;
        if (b.dataset.pick === "settingPath") await readSettingsPreview();
      }
      return;
    }
    if (b.dataset.line) {
      await showLineDetail(Number(b.dataset.line), b.dataset.lineDepartment || null);
      return;
    }
    if (b.dataset.lineNote !== undefined) {
      const r = lineDetail.departments[Number(b.dataset.lineNote)];
      showModal(
        `${r.department} · ${lineDetail.name}`,
        `${noteField(r, lineDetail.code)}<p class="control-note">${esc(data.selection.months.map((m) => months[m - 1]).join(", "))} ${meta.budgetYear} · Sapma ${fmtTL(r.variance)} TL (${esc(r.direction || "—")}) · Hacim etkisi ${fmtTL(r.volume)} TL · Birim maliyet etkisi ${fmtTL(r.price)} TL. Tutarlar değişirse açıklama yeniden doğrulama ister.</p><div class="modal-actions"><button data-line="${lineDetail.code}" data-line-department="${esc(lineDetail.scope.single ? r.department : "")}">← Kalem ayrıntısına dön</button><button id="saveNoteBtn" data-department="${esc(r.department)}" data-code="${lineDetail.code}" class="primary">Açıklamayı kaydet</button></div>`,
      );
      return;
    }
    if (b.dataset.note) {
      const r = data.priority.rows[Number(b.dataset.note)];
      showModal(
        `${r.department} · ${r.item}`,
        `${noteField(r, r.code)}<p class="control-note">${esc(data.selection.months.map((m) => months[m - 1]).join(", "))} ${meta.budgetYear} · Tutarlar değişirse açıklama yeniden doğrulama ister.</p><div class="modal-actions"><button id="saveNoteBtn" data-department="${esc(r.department)}" data-code="${r.code}" class="primary">Açıklamayı kaydet</button></div>`,
      );
      return;
    }
    if (b.dataset.zoom) {
      const command = b.dataset.zoom,
        vals = data.general.trend.flatMap((r) => [r.actual, r.budget]).filter((v) => v !== null);
      if (!vals.length) return;
      const lo = Math.min(...vals),
        hi = Math.max(...vals),
        pad = (hi - lo) * 0.17 || 1;
      let range = trendBounds ?? [Math.max(0, lo - pad), hi + pad];
      let [a, z] = range;
      const mid = (a + z) / 2,
        span = z - a;
      if (command === "apply") {
        a = Number($("#ymin").value);
        z = Number($("#ymax").value);
        if (!(z > a)) throw Error("Üst sınır alt sınırdan büyük olmalı.");
        trendBounds = [a, z];
      } else if (command === "reset") trendBounds = null;
      else if (command === "in" || command === "out") {
        const factor = command === "in" ? 0.65 : 1.5;
        trendBounds = [mid - (span * factor) / 2, mid + (span * factor) / 2];
      } else
        trendBounds = [
          a + span * 0.2 * (command === "up" ? 1 : -1),
          z + span * 0.2 * (command === "up" ? 1 : -1),
        ];
      render();
      return;
    }
    switch (b.id) {
      case "resetBtn":
        defaults();
        buildFilters();
        await refresh();
        break;
      case "carryPreviousBtn": {
        const r = await api("comment-carry", { state });
        toast(
          `${r.created} geçmiş yorum getirildi; ${r.skipped} mevcut kayıt korundu. ${r.issues.join(" ")}`,
        );
        await showComments();
        break;
      }
      case "commentFilesBtn": {
        if (commentDirty.size) throw Error("Önce taslakları kaydedin veya onaylayın.");
        const picked = await api("pick", { mode: "files" });
        if (picked.value.length) {
          const r = await api("comment-carry", { state, paths: picked.value });
          toast(
            `${r.created} geçmiş yorum getirildi; ${r.skipped} mevcut kayıt korundu. ${r.issues.join(" ")}`,
          );
          await showComments();
        }
        break;
      }
      case "commentSelectBtn":
        for (const i of commentVisible()) if (!commentReview.rows[i].protected) commentSelected.add(i);
        renderComments();
        break;
      case "commentClearBtn":
        commentSelected.clear();
        renderComments();
        break;
      case "commentApproveBtn":
        await saveCommentBatch("approve");
        break;
      case "commentRejectBtn":
        await saveCommentBatch("reject");
        break;
      case "commentSaveBtn":
        await saveCommentBatch("draft", true);
        break;
      case "commentSameBtn": {
        const text = $("#commentCommonText").value;
        if (!text.trim()) throw Error("Seçili satırlara uygulanacak metni yazın.");
        for (const i of commentVisible())
          if (commentSelected.has(i) && !commentReview.rows[i].protected) {
            commentReview.rows[i].draft = text;
            commentDirty.add(i);
          }
        renderComments();
        break;
      }
      case "workspaceBtn":
        await showWorkspace();
        break;
      case "cancelJobBtn":
        await api("cancel", {});
        toast("Mevcut dosya adımı sonunda duracak.");
        break;
      case "saveViewBtn":
        await api("views", { name: $("#viewName").value, state });
        await showWorkspace();
        break;
      case "loadViewBtn": {
        const v = workspaceData.views[$("#savedView").value];
        if (!v) throw Error("Bir görünüm seçin.");
        state = JSON.parse(JSON.stringify(v.state));
        for (const key of Object.keys(filterNames)) {
          const values = state.filters[key];
          if (Array.isArray(values)) {
            if (
              !["year", "month"].includes(key) &&
              JSON.stringify([...values].sort()) === JSON.stringify([...(v.options[key] || [])].sort())
            )
              state.filters[key] = null;
            else state.filters[key] = values.filter((x) => meta.options[key].includes(x));
          }
        }
        for (const key of ["bmLocal", "opexLocal"])
          if (Array.isArray(state[key]))
            state[key] = state[key].filter((n) => meta.options.department.includes(n));
        buildFilters();
        await refresh();
        $("#modal").close();
        break;
      }
      case "deleteViewBtn":
        await api("views", { name: $("#savedView").value, delete: true });
        await showWorkspace();
        break;
      case "acceptMappingsBtn": {
        const renames = $$("[data-rename-new]")
          .filter((el) => el.value)
          .map((el) => ({ old: el.value, new: el.dataset.renameNew }));
        const result = await api("mapping-accept", {
          fingerprint: workspaceData.review.fingerprint,
          renames,
        });
        toast(result.message);
        await showWorkspace();
        break;
      }
      case "traceBtn":
        await showTrace();
        break;
      case "traceRunBtn":
        await showTrace($("#traceDepartment").value, Number($("#traceCode").value) || null);
        break;
      case "layoutBtn":
        await showLayout();
        break;
      case "saveLayoutBtn": {
        const parameters = $$("[data-layout-index]").map((el) => {
          const old = layoutData.parameters[Number(el.dataset.layoutIndex)];
          return [old[0], old[1], typeof old[2] === "number" ? Number(el.value) : el.value];
        });
        await runJob("layout", { parameters, fingerprint: layoutData.fingerprint });
        break;
      }
      case "workspaceSourcesBtn":
      case "sourceBtn":
        meta = await api("meta");
        sources();
        break;
      case "workspaceReportBtn":
      case "reportBtn":
        reportDialog();
        break;
      case "modalClose":
        $("#modal").close();
        break;
      case "auditBtn":
        showAudit();
        break;
      case "saveFiltersBtn":
        await api("save-selection", state);
        toast("Ortak seçimler ve yerel tablo kapsamları kaydedildi." + tabOnly());
        break;
      case "loadSourcesBtn":
        await runJob("load", {
          settings: $("#settingPath").value,
          closing: [Number($("#closingYear").value), Number($("#closingMonth").value)],
        });
        break;
      case "previewSettingsBtn":
        await readSettingsPreview();
        break;
      case "saveLocationsBtn":
        await runJob("configure", {
          settings: $("#settingPath").value,
          expectedSettings: sourcePreview.settings,
          fingerprint: sourcePreview.fingerprint,
          locations: Object.fromEntries(
            ["costFolder", "controlFile", "indexFile"]
              .filter((key) => !$("#" + key).disabled)
              .map((key) => [key, $("#" + key).value]),
          ),
          closing: [Number($("#closingYear").value), Number($("#closingMonth").value)],
        });
        break;
      case "createReportsBtn":
        await runJob("report", {
          year: Number($("#reportYear").value),
          months: data.selection.months,
          output: $("#outputPath").value,
          lang: $("#reportLang").value,
        });
        break;
      case "saveNoteBtn": {
        const cleared = !$("#noteText").value.trim();
        if (cleared && !$("#noteText").defaultValue.trim()) throw Error("Önce açıklamayı yazın.");
        const draftKey = b.dataset.department + "|" + Number(b.dataset.code);
        try {
          await api("note", {
            state,
            department: b.dataset.department,
            code: Number(b.dataset.code),
            note: $("#noteText").value,
            expected: $("#noteText").defaultValue,
          });
        } catch (err) {
          // Pencere açık kalır; arkada güncel açıklama alınır ki yeniden açılınca görünsün ve kaydedilebilsin
          noteDrafts.set(draftKey, $("#noteText").value);
          await refresh();
          throw err;
        }
        noteDrafts.delete(draftKey);
        $("#modal").close();
        await refresh();
        toast((cleared ? "Açıklama silindi." : "Açıklama kaydedildi.") + tabOnly());
        break;
      }
      case "importNotesBtn": {
        const result = await api("pick", { mode: "files" });
        if (!result.value.length) break;
        showModal("Açıklama yükle", "");
        lastImport = { paths: result.value, state: JSON.parse(JSON.stringify(state)) };
        await runJob("import", lastImport);
        break;
      }
      case "overwriteNotesBtn":
        await runJob("import", { ...lastImport, overwrite: true });
        break;
      case "mergeNotesBtn":
        showModal(
          "Müdürlük açıklamalarını genel raporda birleştir",
          `<div class="form-grid">${field("Genel rapor", "mergeGeneral", "", "text", true, "file")}<label class="form-field full"><span>Müdürlük raporları (her satıra bir tam dosya yolu)</span><textarea id="mergeManagers"></textarea><button data-pick-managers="true">Müdürlük dosyalarını seç</button></label>${field("Çıktı klasörü", "mergeOutput", meta.output, "text", true, "folder")}</div><div class="modal-actions"><button id="mergeRunBtn" class="primary">Açıklamaları birleştir</button></div>`,
        );
        break;
      case "mergeRunBtn":
        if (!$("#mergeGeneral").value.trim()) throw Error("Genel raporu seçin.");
        if (!$("#mergeManagers").value.trim()) throw Error("En az bir müdürlük raporu seçin.");
        if (!$("#mergeOutput").value.trim()) throw Error("Çıktı klasörünü seçin.");
        await runJob("merge", {
          general: $("#mergeGeneral").value,
          managers: $("#mergeManagers")
            .value.split("\n")
            .map((s) => s.trim())
            .filter(Boolean),
          output: $("#mergeOutput").value,
        });
        break;
      case "closeBtn":
        await api("shutdown", {});
        showModal("Uygulama kapatıldı", "<p>Yerel işlem durduruldu. Bu sekmeyi kapatabilirsiniz.</p>");
        break;
    }
    if (b.dataset.pickManagers) {
      const result = await api("pick", { mode: "files" });
      $("#mergeManagers").value = result.value.join("\n");
    }
  } catch (err) {
    toast(!data && err instanceof TypeError ? veriYok() : err.message);
    // Açık pencere sayfanın üst katmanındadır, alttaki ileti kutusu görünmeyebilir: hata pencerede de yazılır.
    if ($("#modal").open && b.closest("#modalBody")) {
      $("#modalBody .notice[role=alert]")?.remove();
      $("#modalBody").insertAdjacentHTML("afterbegin", `<div class="notice" role="alert">${esc(err.message)}</div>`);
    }
  } finally {
    b.disabled = false;
  }
});
document.addEventListener("input", (e) => {
  if (e.target.dataset.commentDraft !== undefined) {
    const i = Number(e.target.dataset.commentDraft);
    commentReview.rows[i].draft = e.target.value;
    commentDirty.add(i);
    const box = $(`[data-comment-select="${i}"]`);
    if (!commentReview.rows[i].protected) {
      commentSelected.add(i);
      if (box) box.checked = true;
    }
    $("#commentSelectedCount").textContent =
      commentSelected.size + " satır seçili · Kaydedilmemiş düzenleme var";
  }
  if (e.target.closest("#modalBody")) $("#modalBody .notice[role=alert]")?.remove();
  if (e.target.id === "commentSearch") {
    commentSearch = e.target.value;
    commentSelected.clear();
    renderCommentRows();
  }
  if (e.target.id === "prioritySearch") {
    const start = e.target.selectionStart;
    prioritySearch = e.target.value;
    drawContent();
    $("#prioritySearch").focus();
    $("#prioritySearch").setSelectionRange(start, start);
  }
});
document.addEventListener("mouseover", (e) => {
  const cell = e.target.closest("[data-hover]");
  if (cell) hover(cell, e);
});
document.addEventListener("mouseout", (e) => {
  if (e.target.closest("[data-hover]")) $("#tooltip").hidden = true;
});
document.addEventListener("focusin", (e) => {
  if (e.target.dataset.hover) hover(e.target);
});
document.addEventListener("focusout", (e) => {
  if (e.target.dataset.hover) $("#tooltip").hidden = true;
});

async function showWorkspace() {
  workspaceData = await api("workspace", { state });
  const q = workspaceData.quality,
    r = workspaceData.review;
  showModal(
    "Çalışma merkezi",
    `${workspaceData.currentJob?.state === "running" ? `<div class="progress">${esc(workspaceData.currentJob.stage)}</div><button id="cancelJobBtn">Güvenli durdur</button>` : ""}<div class="cards">${card("Beklenen bölüm", fmt(q.expectedDepartments, 0), "Ayar Excel’i")}${card("Okunan bölüm", fmt(q.receivedDepartments, 0), "Seçili kapanış")}${card("İncelenecek konu", fmt(q.issues.length, 0), "Kaynak ve dip toplam", q.issues.length ? "bad" : "good")}${card("Revizyon", fmt(q.revisions.length, 0), "Seçili bölüm kapsamı")}</div><p class="control-note">Kapanış: ${meta.closing.join("-")} · Raporlar tüm eşleşmiş bölümler için üretilir. Dashboard kapsamı: ${q.scope.departments.length} bölüm; ${q.scope.years.join(", ")}; aylar ${q.scope.months.join(", ")}.</p><div class="modal-actions"><button id="workspaceSourcesBtn">1 · Kaynakları seç / yenile</button><button id="traceBtn">Hesap nasıl oluştu?</button><button id="layoutBtn">Tablo düzeni</button><button id="workspaceReportBtn" class="primary">2 · Rapor oluştur</button></div><details open><summary>Kontrol merkezi</summary>${rawTable(
      ["Tür", "Bölüm", "Dönem", "Dosya", "Sayfa", "Konum", "Sorun", "Yapılacak işlem"],
      q.issues.map((i) => [i.kind, i.department, i.period, i.file, i.sheet, i.cell, i.message, i.action]),
    )}${q.issues.length ? "" : "<p>Seçili kapsamda kaynak uyarısı veya dip toplam farkı bulunmadı.</p>"}</details><details><summary>Hesaba alınmayan bölümler</summary>${rawTable(["Bölüm", "Hesap", "Gerekçe"], q.exclusions)}</details><details><summary>Eşleştirme değişiklikleri</summary><p>Son onay: ${esc(r.baseline.acceptedAt || "İlk inceleme")}. Öneriler otomatik uygulanmaz. İsim değişikliği varsa eski bölümü seçin; açıklamalar yalnız açık onayla taşınır.</p>${rawTable(["Durum", "Bölüm", "Açıklama"], [...r.added.map((n) => ["Eklendi", n, "Kaynak sayfası ve eşleştirmesi kontrol edilmeli"]), ...r.removed.map((n) => ["Kaldırıldı", n, "Eski kayıtlar geçmişte korunur"]), ...r.changed.map((n) => ["Eşleştirme değişti", n.department, JSON.stringify(n.before) + " → " + JSON.stringify(n.after)])])}${r.added.map((n) => `<label class="form-field"><span>${esc(n)} için eski ad (varsa)</span><select data-rename-new="${esc(n)}"><option value="">Yeni bölüm / taşıma yok</option>${r.removed.map((old) => `<option value="${esc(old)}">${esc(old)}</option>`).join("")}</select></label>`).join("")}${r.suggestions.length ? `<p>Olası isim değişiklikleri: ${r.suggestions.map((x) => esc(x.old) + " → " + esc(x.new)).join("; ")}. Kesin eşleştirme değildir.</p>` : ""}<button id="acceptMappingsBtn">İnceledim; eşleştirme durumunu kaydet</button></details><details><summary>Kayıtlı görünümler</summary><div class="form-grid">${field("Yeni görünüm adı", "viewName")}<label class="form-field"><span>Kayıtlı görünüm</span><select id="savedView">${Object.keys(
      workspaceData.views,
    )
      .map((n) => `<option value="${esc(n)}" translate="no">${esc(n)}</option>`) // ad kullanıcının yazdığıdır: çevrilirse görünüm bulunamaz
      .join(
        "",
      )}</select></label></div><div class="modal-actions"><button id="saveViewBtn">Mevcut seçimi adlandır ve kaydet</button><button id="loadViewBtn">Seçili görünümü aç</button><button id="deleteViewBtn">Görünümü sil</button></div></details><details><summary>Çalıştırma geçmişi ve girdi kopyaları</summary>${field("Yeniden üretim çıktı konumu", "historyOutput", meta.output, "text", true, "folder")}<p>Her raporda kullanılan girdiler ayrı kopyalanır. Yeniden üretim o kopyaları kullanır; güncel dosyalara dönmez. Kopyalar disk alanı kullanır. Aynı ayar yolunun bir önceki çalışmasıyla değişen kaynaklar karşılaştırılır.</p><div class="scroll-table" tabindex="0"><table><thead><tr><th>Çalışma</th><th>Durum</th><th>Dönem</th><th>Değişen / kaldırılan kaynak</th><th>Sonuç</th><th>İşlem</th></tr></thead><tbody>${workspaceData.history.map((h) => `<tr><td>${esc(h.started)}</td><td>${esc({ done: "Tamamlandı", error: "Hata", cancelled: "Durduruldu", running: "Sürüyor" }[h.state] || h.state)}</td><td>${esc(h.args.year)} · ${esc(h.args.months.join(", "))}</td><td>${esc(h.changedFiles.map((x) => x.split(/[\\/]/).pop()).join(", "))}${h.removedFiles.length ? " / Kaldırılan: " + esc(h.removedFiles.join(", ")) : ""}</td><td>${esc(h.result?.folder || h.result?.error || "")}</td><td><button data-replay="${esc(h.id)}">Bu girdilerle yeniden üret</button></td></tr>`).join("")}</tbody></table></div></details>`,
  );
}
const fmtTL = (v) => fmt(v, 0);
function lineEffectText(r) {
  if (r.volume === null || r.volume === undefined) return esc(r.reason || "Hesaplanamadı");
  return "";
}
function lineSources(d) {
  // Kaynak hücreleri bölüm × dönem satırlarına çevrilir: gerçekleşen, bütçe ve işlem adedi aynı satırda.
  const key = (r) => r[0] + "\u0000" + r[5];
  const rows = new Map();
  for (const r of d.sources) {
    if (!rows.has(key(r)))
      rows.set(key(r), { department: r[0], period: r[5], file: r[6].split(/[\\/]/).pop(), path: r[6], sheet: r[7], cells: {} });
    const slot = rows.get(key(r)).cells;
    const kind = r[4];
    // Eşleştirmeyle birleşen kaynak satırlar aynı dönemde birden fazla hücre verir.
    (slot[kind] ||= []).push([r[8], r[9]]);
  }
  const cell = (list, count = false) =>
    list
      ? list
          .map(([ref, v]) => `<span class="cell-ref">${esc(ref || "—")}</span> ${count ? fmt(v, 0) : fmtTL(v)}`)
          .join("<br>")
      : "—";
  const body = [...rows.values()]
    .map(
      (r) =>
        `<tr><td>${esc(r.department)}</td><td>${esc(r.period)}</td><td title="${esc(r.path)}">${esc(r.file)} › ${esc(r.sheet)}</td><td>${cell(r.cells["Gerçekleşen"])}</td><td>${d.budgetReady ? cell(r.cells["Bütçe"]) : "—"}</td><td>${d.budgetReady ? cell(r.cells["İşlem adedi (gerçekleşen)"], true) : "—"}</td><td>${d.budgetReady ? cell(r.cells["İşlem adedi (bütçe)"], true) : "—"}</td></tr>`,
    )
    .join("");
  return `<div class="scroll-table line-sources" tabindex="0" role="region" aria-label="Kaynak hücreleri"><table><thead><tr><th>Bölüm</th><th>Dönem</th><th>Dosya › sayfa</th><th>Gerçekleşen<br>hücre · TL</th><th>Bütçe<br>hücre · TL</th><th>İşlem adedi<br>gerçekleşen</th><th>İşlem adedi<br>bütçe</th></tr></thead><tbody>${body || `<tr><td colspan="7">Kaynak hücre bulunamadı.</td></tr>`}</tbody></table></div>`;
}
function lineNotes(d) {
  if (!d.budgetReady)
    return `<p class="control-note">Açıklamalar bütçe yılı tek başına seçildiğinde, seçili ay kümesine bağlı olarak girilir.</p>`;
  return `<div class="line-notes">${d.departments
    .map((r, i) => {
      const status = r.noteStale
        ? "Tutar değişti · yeniden açıklama gerekli"
        : r.noteStatus === "pending"
          ? "Önceki dönemden · kontrol bekliyor"
          : r.noteStatus === "approved"
            ? "Önceki dönemden · onaylandı"
            : r.note
              ? "Bu dönem açıklaması"
              : r.material
                ? "Önemli sapma · açıklama bekleniyor"
                : "Açıklama yok";
      return `<div class="line-note ${r.noteStatus === "pending" ? "pending-note" : ""}"><div><strong>${esc(r.department)}</strong> <span class="tag">${esc(status)}</span>${r.note || r.staleNote ? `<p>${esc(r.note || r.staleNote)}</p>` : ""}</div><button data-line-note="${i}">${r.note || r.staleNote ? "Açıklamayı düzenle" : "＋ Açıklama ekle"}</button></div>`;
    })
    .join("")}</div>`;
}
async function showLineDetail(code, department) {
  const d = await api("line-detail", { state, code, department });
  lineDetail = d;
  const scope = d.scope.single ? d.scope.departments[0] : `${d.scope.departments.length} bölüm`;
  const period = `${d.scope.years.join(", ")} · ${d.scope.months.map((m) => months[m - 1]).join(", ")}`;
  const variance = d.variance,
    dir = d.direction ? ` · ${d.direction}` : "";
  const cardsHtml = `<div class="cards line-cards">${card("Bütçe", fmtTL(d.budget), "TL")}${card("Gerçekleşen", fmtTL(d.actual), "TL")}${card("Sapma (gerçekleşen − bütçe)", fmtTL(variance), "TL · " + pct(d.rate) + dir, signed(variance, false))}${card("Hacim etkisi", fmtTL(d.volume), "TL · işlem adedi farkından", signed(d.volume, false))}${card("Birim maliyet etkisi", fmtTL(d.price), "TL · adet başına maliyetten", signed(d.price, false))}</div>`;
  const bridge =
    d.volume !== null && d.price !== null
      ? `<p class="line-bridge">Bütçe <strong>${fmtTL(d.budget)}</strong> + hacim etkisi <strong>${fmtTL(d.volume)}</strong> + birim maliyet etkisi <strong>${fmtTL(d.price)}</strong> = gerçekleşen <strong>${fmtTL(d.actual)}</strong> TL${d.residual && Number(d.residual) !== 0 ? ` · yuvarlama farkı ${fmt(d.residual)} TL` : ""}</p>`
      : `<div class="notice">${d.budgetReady ? "Hacim ve birim maliyet etkisi bu kapsamda hesaplanamadı. Nedeni bölüm tablosunda yazıyor." : "Bütçe, sapma ve etkiler yalnız bütçe yılı tek başına seçildiğinde hesaplanır."}</div>`;
  const deptTable = `<div class="scroll-table" tabindex="0" role="region" aria-label="Bölüm kırılımı"><table><thead><tr><th>Bölüm</th><th>Bütçe<br>TL</th><th>Gerçekleşen<br>TL</th><th>Sapma<br>TL</th><th>İşlem adedi<br>gerç. / bütçe</th><th>Birim maliyet<br>gerç. / bütçe TL</th><th>Hacim etkisi<br>TL</th><th>Birim maliyet etkisi<br>TL</th></tr></thead><tbody>${d.departments
    .map(
      (r) =>
        `<tr><td><strong>${esc(r.department)}</strong><br><span class="metric-label">${managerName(r)}${r.material ? " · önemli sapma" : ""}</span></td><td>${fmtTL(r.budget)}</td><td>${fmtTL(r.actual)}</td><td class="${signed(r.variance, false)}">${fmtTL(r.variance)}<br><span class="metric-label">${esc(r.direction || "")}</span></td><td>${fmt(r.count, 0)} / ${fmt(r.plannedCount, 0)}</td><td>${fmt(r.unitActual)} / ${fmt(r.unitBudget)}</td>${r.volume === null ? `<td colspan="2" class="metric-label">${lineEffectText(r)}</td>` : `<td class="${signed(r.volume, false)}">${fmtTL(r.volume)}</td><td class="${signed(r.price, false)}">${fmtTL(r.price)}</td>`}</tr>`,
    )
    .join("")}</tbody></table></div>`;
  // Hesap izi: her adım tutarı, kaynağı (dosya ve kapanış dönemi) ve hesap yolu; % satırı oran olarak yazılır.
  const traceTable = `<div class="scroll-table" tabindex="0" role="region" aria-label="Hesap izi"><table><thead><tr><th>Adım</th><th>Tutar</th><th>Kaynak dosya · dönem</th><th>Nasıl</th></tr></thead><tbody>${d.trace
    .map((t) => `<tr><td><strong>${esc(t.step)}</strong></td><td>${t.step === "Fark %" ? pct(t.value) : fmtTL(t.value) + " TL"}</td><td>${esc(t.source)}</td><td>${esc(t.how)}</td></tr>`)
    .join("")}</tbody></table></div>`;
  const rec = d.reconciliation
    .map(
      (r) =>
        `<li class="${r.ok ? "good" : "bad"}">${esc(r.kind)}: ${fmt(r.cells, 0)} hücre toplamı ${fmtTL(r.cellTotal)} TL · hesap ${fmtTL(r.calculated)} TL · ${r.ok ? "tutuyor" : "tutmuyor"}</li>`,
    )
    .join("");
  showModal(
    `${d.name} · ${scope}`,
    `<p class="control-note">${esc(d.group)} · gider kodu ${d.code} · ${esc(period)} · Önemlilik eşiği ${esc(d.threshold)}${d.material ? " · <strong>önemli sapma</strong>" : ""}</p>${cardsHtml}${bridge}<h3 class="line-heading">Hesap izi · karşılaştırma: ${esc(d.basis)}</h3>${traceTable}<h3 class="line-heading">Bölüm kırılımı</h3>${deptTable}<h3 class="line-heading">Açıklama</h3>${lineNotes(d)}<details class="line-details"><summary>Rakamı oluşturan kaynak satırlar · ${fmt(d.sources.length, 0)} hücre</summary><ul class="line-rec">${rec}</ul>${d.missingDepartments.length ? `<div class="notice">Eksik kaynak: ${esc(d.missingDepartments.join(", "))}</div>` : ""}${lineSources(d)}</details><details class="line-details"><summary>Hesap kuralı</summary><p class="control-note">${esc(d.formula)}</p><p class="control-note">${esc(d.formulaNote)}</p><p class="control-note">Detay durum tablosundaki “Bütçe − gerçekleşen” sütunu bu sapmanın ters işaretlisidir.</p></details>`,
  );
}
async function showTrace(department = "", code = null) {
  const r = await api("trace", { state, department: department || null, code });
  showModal(
    "Hesap nasıl oluştu?",
    `<div class="form-grid"><label class="form-field"><span>Bölüm</span><select id="traceDepartment"><option value="">Seçili bölümlerin tümü</option>${data.selection.departments.map((n) => `<option value="${esc(n)}" ${n === department ? "selected" : ""}>${esc(n)}</option>`).join("")}</select></label><label class="form-field"><span>Gider</span><select id="traceCode"><option value="">Tüm giderler</option>${data.detail.groups
      .flatMap((g) => g.items || [])
      .map((g) => `<option value="${g.code}" ${g.code === code ? "selected" : ""}>${esc(g.name)}</option>`)
      .join(
        "",
      )}</select></label></div><button id="traceRunBtn">Hesabı incele</button><p>${esc(r.formula)}</p><p>Gerçekleşen: ${fmt(r.actualTL)} TL · Bütçe: ${fmt(r.budgetTL)} TL · Sapma: ${fmt(r.gapTL)} TL · ${pct(r.rate)}</p>${r.missingDepartments.length ? `<div class="notice">Eksik kaynak: ${esc(r.missingDepartments.join(", "))}</div>` : ""}<details open><summary>Kaynak hücreleri · ${r.rows.length}</summary>${rawTable(["Bölüm", "Müdürlük", "Gider kodu", "Gider", "Tür", "Dönem", "Dosya", "Sayfa", "Hücre", "Değer TL"], r.rows, [2])}</details><details><summary>Birim maliyet hesabı</summary>${rawTable(
      [
        "Bölüm",
        "Yıl",
        "Gider TL",
        "İşlem adedi",
        "BM",
        "Önceki BM",
        "Endeks faktörü",
        "Endekslenmiş BM",
        "İyileşme",
        "Müdürlük ağırlığı",
        "Direktörlük ağırlığı",
        "Karşılaştırılabilir",
      ],
      r.unit.map((i) => [
        i.department,
        i.year,
        i.cost,
        i.count,
        i.actual,
        i.prior,
        i.factor,
        i.adjusted,
        pct(i.rate),
        pct(i.managerWeight),
        pct(i.directorWeight),
        i.eligible ? "Evet" : "Hayır",
      ]),
    )}${r.unit.map((i) => `<details><summary>${esc(i.department)} · ${i.year} endeks oranları</summary>${rawTable(["Ay", "Bu yıl endeks", "Önceki yıl endeks", "Oran"], i.indices)}</details>`).join("")}</details>`,
  );
}
async function showLayout() {
  layoutData = await api("layout-preview", {});
  showModal(
    "Tablo düzeni ve örnek alan",
    `<p>Kaynak: ${esc(layoutData.file)} · Sayfa: ${esc(layoutData.sheet)}</p><label class="form-field"><span>Hücreye tıklayarak doldurulacak parametre</span><select id="layoutTarget">${layoutData.parameters.map((r, i) => `<option value="${i}">${esc(r[0] + " / " + r[1])}</option>`).join("")}</select></label><div class="scroll-table" tabindex="0"><table><tbody>${layoutData.sample.map((row) => `<tr>${row.map((c) => `<td><button data-layout-cell="${esc(c[0])}">${esc(c[0] + ": " + c[1])}</button></td>`).join("")}</tr>`).join("")}</tbody></table></div><p>Başlangıç hücreleri ve satırlar mevcut ayar Excel’ine yazılır. Bütçe ve endeks bloklarını bulma kuralları korunur. Kaydetmeden önce kaynakların tamamı okunarak doğrulanır; önceki ayarın yedeği alınır.</p><div class="scroll-table" tabindex="0"><table><thead><tr><th>Alan</th><th>Parametre</th><th>Değer</th></tr></thead><tbody>${layoutData.parameters.map((r, i) => `<tr><td>${esc(r[0])}</td><td>${esc(r[1])}</td><td><input data-layout-index="${i}" value="${esc(r[2])}" type="${typeof r[2] === "number" ? "number" : "text"}" step="any"></td></tr>`).join("")}</tbody></table></div><button id="saveLayoutBtn" class="primary">Düzeni doğrula ve kaydet</button>`,
  );
}
function commentVisible() {
  return commentReview.rows
    .map((r, i) => i)
    .filter((i) => {
      const r = commentReview.rows[i],
        text = (
          r.manager +
          " " +
          r.department +
          " " +
          r.item +
          " " +
          r.oldNote +
          " " +
          r.draft +
          " " +
          tx(r.department) +
          " " +
          tx(r.item)
        );
      return (
        (!commentSearch || fold(text).includes(fold(commentSearch.trim()))) &&
        (commentFilter === "all" ||
          (commentFilter === "changed" && r.dataChanged) ||
          (commentFilter === "same" && !r.dataChanged) ||
          r.status === commentFilter)
      );
    });
}
function commentState(r) {
  return r.status === "current" && r.dataChanged
    ? "Tutar değişti · yeniden açıklama gerekli"
    : r.protected
    ? "Bu dönem açıklaması"
    : {
        pending: "Kontrol bekliyor",
        approved: "Onaylandı",
        rejected: "Bu dönem geçersiz",
        current: "Bu dönem açıklaması",
      }[r.status] || r.status;
}
async function showComments() {
  commentReview = await api("comment-review", { state });
  commentSelected.clear();
  commentDirty.clear();
  commentOpen = true;
  // Bekleyen yorum yoksa pencere boş bir listeyle değil, bu dönemin açıklamalarıyla açılır.
  commentFilter = commentReview.rows.some((r) => r.status === "pending") || !commentReview.rows.length ? "pending" : "all";
  commentSearch = "";
  showModal("Açıklama inceleme", "");
  renderComments();
}
// Açıklama yazılırken ve bugün: "70,48 → 72,48 M TL"; değişmediyse tek tutar.
function amountChange(old, now) {
  const m = (v) => fmt(v === null || v === undefined ? null : v / 1000000);
  return (old === null || old === undefined || Number(old) === Number(now) ? m(now) : `${m(old)} → ${m(now)}`) + " M TL";
}
function renderCommentRows() {
  const visible = commentVisible();
  $("#commentRows").innerHTML =
    visible
      .map((i) => {
        const r = commentReview.rows[i];
        return `<tr><td><input type="checkbox" aria-label="${esc(r.department + " " + r.item)} seç" data-comment-select="${i}" ${commentSelected.has(i) ? "checked" : ""} ${r.protected ? "disabled" : ""}></td><td><strong>${esc(r.department)}</strong><br>${managerName(r, "<br>")}${esc(r.item)} (${r.code})<br><span class="metric-label">${esc(commentState(r))}</span></td><td><div class="old-comment">${esc(r.oldNote || "—")}</div><small>${esc(r.previousClosing)} · ${esc(r.previousMonths)}</small></td><td><textarea data-comment-draft="${i}" maxlength="32000" class="${r.status === "pending" ? "pending-note" : ""}" aria-label="${esc(r.department + " " + r.item)} bu dönem açıklaması">${esc(r.draft)}</textarea></td><td>${r.sameMonths ? "Aynı ay kümesi" : "<strong>Ay seçimi farklı</strong>"}<br>${r.dataChanged ? "Tutar / kapsam değişmiş" : "Tutarlar aynı"}<br><small>Gerçekleşen: ${amountChange(r.oldActual, r.actual)}<br>Bütçe: ${amountChange(r.oldBudget, r.budget)}</small></td></tr>`;
      })
      .join("") ||
    '<tr><td colspan="5">Bu görünümde kayıt yok. Geçmiş dosyalarını seçebilir veya durum filtresini değiştirebilirsiniz.</td></tr>';
  $("#commentSelectedCount").textContent =
    commentSelected.size + " satır seçili · " + visible.length + " görünür";
}
function renderComments() {
  const counts = Object.fromEntries(
    ["pending", "approved", "rejected", "current"].map((s) => [
      s,
      commentReview.rows.filter((r) => r.status === s).length,
    ]),
  );
  $("#modalBody").innerHTML =
    `<p>${commentReview.closing.join("-")} kapanışı · Seçili aylar: ${commentReview.months.join(", ")} · <strong>${counts.pending} bekleyen, ${counts.approved} onaylı, ${counts.rejected} geçersiz, ${counts.current} mevcut açıklama</strong></p><p class="control-note">Önceki yorumlar öneridir. Tutarların aynı olması açıklamayı otomatik doğrulamaz. Bu dönemin mevcut açıklamaları taslaklarla değiştirilmez; metnini burada düzenleyip “Düzenlenenleri kaydet” ile kaydedebilirsiniz. Onay ve geçersiz sayma yalnız görünür ve seçili taslaklara uygulanır.</p><div class="comment-tools"><button id="commentFilesBtn">Önceki ayın açıklamalı dosyalarını seç</button><button id="commentSelectBtn">Görünürleri seç</button><button id="commentClearBtn">Seçimi temizle</button><button id="commentApproveBtn" class="primary">Seçileni onayla</button><button id="commentRejectBtn">Seçileni bu dönem geçersiz say</button><button id="commentSaveBtn">Düzenlenenleri kaydet</button></div><div class="comment-tools"><label>Durum <select id="commentFilter">${[
      ["pending", "Kontrol bekleyenler"],
      ["approved", "Onaylananlar"],
      ["rejected", "Bu dönem geçersiz"],
      ["changed", "Verisi / kapsamı değişenler"],
      ["same", "Verisi aynı kalanlar"],
      ["all", "Tümü"],
    ]
      .map(([v, t]) => `<option value="${v}" ${v === commentFilter ? "selected" : ""}>${t}</option>`)
      .join(
        "",
      )}</select></label><input id="commentSearch" value="${esc(commentSearch)}" placeholder="Bölüm, gider veya metin ara"><span id="commentSelectedCount"></span></div><details><summary>Seçili satırlara ortak açıklama uygula</summary><textarea id="commentCommonText" maxlength="32000" placeholder="Aynı açıklamanın geçerli olduğu satırları seçin. Metin taslağa uygulanır; onay ayrı yapılır."></textarea><button id="commentSameBtn">Metni seçili taslaklara uygula</button></details><div class="scroll-table comment-table" tabindex="0"><table><thead><tr><th>Seç</th><th>Bölüm / alt gider</th><th>Önceki yorum · kaynak dönem</th><th>Bu dönem taslağı · doğrudan düzenle</th><th>Veri kontrolü</th></tr></thead><tbody id="commentRows"></tbody></table></div><p class="control-note">Kırmızı taslaklar rapora “Kontrol bekliyor — önceki dönemden” etiketiyle gider. Onaylananlar normal renge döner; geçersiz sayılanlar rapora alınmaz.</p>`;
  renderCommentRows();
}
async function saveCommentBatch(action, dirtyOnly = false) {
  // Bu dönemin kendi açıklaması, Sapma öncelikleri'ndeki pencereyle aynı yoldan kaydedilir.
  const own = dirtyOnly ? [...commentDirty].filter((i) => commentReview.rows[i].protected) : [];
  if (own.length) {
    // İki pencere açıksa eski pencere, ötekinde kaydedilen metni ezmesin.
    const now = new Map((await api("comment-review", { state })).rows.map((r) => [r.department + r.code, r.token]));
    if (own.some((i) => now.get(commentReview.rows[i].department + commentReview.rows[i].code) !== commentReview.rows[i].token))
      throw Error("Açıklama veya tutarlar değişti; listeyi yenileyin. Hiçbir kayıt değiştirilmedi.");
  }
  for (const i of own) {
    const r = commentReview.rows[i];
    await api("note", { state, department: r.department, code: r.code, note: r.draft });
    commentDirty.delete(i);
  }
  const indices = dirtyOnly
    ? [...commentDirty].filter(
        (i) => commentReview.rows[i].status === "pending" && !commentReview.rows[i].protected,
      )
    : commentVisible().filter((i) => commentSelected.has(i) && !commentReview.rows[i].protected);
  if (!indices.length && !own.length) throw Error("İşlem yapılacak bir satır seçin veya taslak düzenleyin.");
  // A changed draft elsewhere must not be lost when a selected subset is committed.
  const remaining = [...commentDirty].filter((i) => !indices.includes(i));
  const entries = indices.map((i) => {
    const r = commentReview.rows[i];
    return { department: r.department, code: r.code, token: r.token, draft: r.draft, action };
  });
  if (entries.length) await api("comment-apply", { state, entries });
  const old = commentReview;
  commentReview = await api("comment-review", { state });
  commentDirty.clear();
  for (const i of remaining) {
    const r = old.rows[i],
      j = commentReview.rows.findIndex((x) => x.department === r.department && x.code === r.code);
    if (j >= 0) {
      commentReview.rows[j].draft = r.draft;
      commentDirty.add(j);
    }
  }
  commentSelected.clear();
  renderComments();
  await refresh();
  toast(entries.length + own.length + " açıklama işlendi." + tabOnly());
}
document.addEventListener("keydown", (e) => {
  if (e.key === "Escape" && noteChanged() && !leaveNote()) {
    e.preventDefault();
    return;
  }
  if (e.key === "Escape" && commentOpen && commentDirty.size) {
    if (!window.confirm("Kaydedilmemiş taslaklar var. Kaydetmeden çıkılsın mı?")) e.preventDefault();
    else {
      commentDirty.clear();
      commentOpen = false;
    }
  }
});
// Dil düğmesi sayfayı yeniden açar: açık sayfa ve seçim yeni dile taşınır (python/web/i18n.js "butce:dil" olayı).
window.addEventListener("butce:dil", () => {
  try {
    sessionStorage.setItem("butce.devir", JSON.stringify({ page, staffMode, departmentMode, state }));
  } catch (e) {}
});
window.addEventListener("butce:adim", (e) => {
  if ($("#jobProgress")) $("#jobProgress").textContent = e.detail;
});
function carriedView() {
  try {
    const value = JSON.parse(sessionStorage.getItem("butce.devir") || "null");
    sessionStorage.removeItem("butce.devir");
    return value;
  } catch (e) {
    return null;
  }
}
async function init() {
  try {
    // Açılıştaki meta ve ilk sorgu app.js inerken başladı (ilk.js); yalnız bir kez kullanılır
    const erken = window.BUTCE_META,
      acilis = window.BUTCE_ACILIS;
    window.BUTCE_META = window.BUTCE_ACILIS = null;
    meta = await api("meta", undefined, erken);
    defaults();
    const carried = carriedView();
    if (carried && pages.some((p) => p[0] === carried.page)) {
      page = carried.page;
      staffMode = carried.staffMode;
      departmentMode = carried.departmentMode;
    }
    // Sunucu açılış seçimini aşağıdaki kuralla seçti (kayıtlı seçim hesaplanabiliyorsa o, değilse varsayılan): app.opening_query
    let hazir = null;
    if (acilis && !carried)
      try {
        hazir = await api("query", undefined, acilis);
        if (hazir.acilisSecimi) state = hazir.acilisSecimi;
      } catch {
        hazir = null;
      }
    if (!hazir && (carried?.state || meta.savedFilters)) {
      const saved = carried?.state || meta.savedFilters;
      try {
        await api("query", saved);
        state = saved;
      } catch {
        defaults();
      }
    }
    buildFilters();
    await refresh(true, hazir);
  } catch (e) {
    acilisHatasi = true;
    $("#content").innerHTML = empty(e.message);
    toast(e.message);
  }
}
init();
