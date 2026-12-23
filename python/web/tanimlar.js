/* Tanımlar: şirketin dosyaları, organizasyon seviyeleri ve giderleri programın içinde tanıtılır; Ayarlar.xlsx'i program yazar.
   app.js'teki $, $$, api, esc, fmt, meta, months, tx, showModal, runJob, field kullanılır. */
const DEF_STEPS = ["Dosyalar", "Organizasyon", "Giderler", "Kontrol ve kayıt"];
const DEF_ROLES = { cost: "Bölüm gideri", control: "Ciro ve dip toplam", index: "Endeks", ignore: "Okunmasın" };
const DEF_LEVELS = ["director", "manager", "submanager", "location"];
let def = null,
  defStep = 0,
  defCheck = null,
  defDirty = false,
  defSeq = 0;

const defInput = (path, value, label, list = "", extra = "") =>
  `<input data-def="${path}" value="${esc(value ?? "")}" aria-label="${esc(label)}" maxlength="100" ${list ? `list="${list}"` : ""} ${extra}>`;
const defLevelName = (k) => def.levels[k].ad || filterNames[k];
const defOpenLevels = () => DEF_LEVELS.filter((k) => def.levels[k].acik);
const defCost = () => def.sheets.filter((s) => s.role === "cost").map((s) => s.title);

async function openDefinitions() {
  if (!def || !defDirty) {
    def = await api("define-state", {});
    defStep = def.sheets.some((s) => s.new) ? 0 : 1;
    defDirty = false;
    defCheck = null;
  }
  renderDefinitions();
}
function newCompany() {
  def = null;
  defDirty = false;
  showModal(
    "Yeni şirket tanıt",
    `<p class="control-note">Bütçe dosyalarının olduğu klasörü seçin. Program sayfaları tarar, ne olduklarını önerir; siz onaylarsınız. Dosyalarınız değiştirilmez.</p><div class="form-grid">${field("Maliyet dosyaları klasörü", "defFolder", "", "text", true, "folder")}${field("Ciro dosyası (aynı klasörde değilse)", "defControl", "", "text", true, "file")}${field("Endeks dosyası (aynı klasörde değilse)", "defIndex", "", "text", true, "file")}</div><div id="defMessage" role="alert"></div><div class="modal-actions"><button type="button" id="defSampleBtn">Örnek şirketle dene</button><button type="button" id="defScanBtn" class="primary">Dosyaları tara</button></div>`,
  );
}
async function scanCompany(sample) {
  const args = sample
    ? { sample: true }
    : { folder: $("#defFolder").value, extra: [$("#defControl").value, $("#defIndex").value].filter(Boolean) };
  $("#defMessage").innerHTML = `<p class="control-note">Dosyalar taranıyor…</p>`;
  args.lang = window.BUTCE_LANG;
  def = { ...(await api("define-scan", args)), extra: args.extra || [], lang: args.lang };
  if (!$("#defMessage")) return;
  syncDepartments();
  defStep = 0;
  defDirty = true;
  defCheck = null;
  renderDefinitions();
}
/* "Bölüm gideri" seçilen her sayfanın organizasyon satırı olur; kaldırılanın bilgisi ekran kapanana kadar saklanır. */
function syncDepartments() {
  for (const title of defCost())
    if (!def.departments.some((d) => d.name === title))
      def.departments.push({ name: title, director: "", manager: "", submanager: "", location: "", control: title, index: "" });
}
function defRows() {
  const cost = defCost();
  return def.departments.map((d, i) => [d, i]).filter(([d]) => cost.includes(d.name));
}
function renderDefinitions(message = "") {
  const steps = DEF_STEPS.map(
    (s, i) =>
      `<button type="button" data-def-step="${i}" ${i === defStep ? 'aria-current="step"' : ""}><span translate="no">${i + 1}</span> ${s}</button>`,
  ).join("");
  const body = [defFiles, defOrganization, defExpenses, defReview][defStep]();
  showModal(
    "Tanımlar",
    `<div class="def-top"><div class="def-steps" role="group" aria-label="Adımlar">${steps}</div>${def.mode === "edit" ? `<button type="button" id="defNewBtn">Yeni şirket tanıt</button>` : `<button type="button" id="defCancelBtn">Yeni tanıtımdan vazgeç</button>`}</div>${message ? `<div class="notice" role="alert">${esc(message)}</div>` : ""}<div id="defBody">${body}</div><div class="modal-actions">${defStep ? `<button type="button" data-def-step="${defStep - 1}">← Geri</button>` : ""}${defStep < 3 ? `<button type="button" data-def-step="${defStep + 1}" class="primary">Devam: ${DEF_STEPS[defStep + 1]}</button>` : `<button type="button" id="defSaveBtn" class="primary" ${defCheck ? "" : "disabled"}>Kaydet ve kullan</button>`}</div>`,
  );
  $("#modal").classList.add("wide");
  $("#modal").scrollTop = 0;
}
function defFiles() {
  const options = (role) =>
    Object.entries(DEF_ROLES)
      .map(([k, v]) => `<option value="${k}" ${k === role ? "selected" : ""}>${v}</option>`)
      .join("");
  const rows = def.sheets
    .map((s, i) => {
      const names = s.files.map((f) => f.name);
      return `<tr><td translate="no">${esc(s.title)}${s.new ? ' <span class="tag">yeni</span>' : ""}</td><td translate="no" title="${esc(names.join("\n"))}">${esc(names.at(-1))}${names.length > 1 ? ` +${names.length - 1}` : ""}</td><td><select data-def="sheets.${i}.role" aria-label="${esc(s.title)}">${options(s.role)}</select></td><td>${esc(s.reason)}</td></tr>`;
    })
    .join("");
  return `<p class="control-note">Her sayfanın ne olduğunu kontrol edin. Maliyet, ciro ve endeks aynı dosyada ya da ayrı dosyalarda olabilir; ciro ve endeks yoksa seçmeyin.</p>${def.conflicts.length ? `<div class="notice"><p>Gider sırası bölümler arasında farklı. Program giderleri sırasıyla eşleştirir; sıra aynı olmazsa tutarlar karışır. Dosyada düzeltip yeniden tarayın:</p><ul>${def.conflicts.map((c) => `<li>${esc(c)}</li>`).join("")}</ul></div>` : ""}<div class="scroll-table" tabindex="0"><table class="def-table def-files"><thead><tr><th>Sayfa</th><th>Dosya</th><th>Ne olarak okunsun?</th><th>Programın gördüğü</th></tr></thead><tbody>${rows}</tbody></table></div><div class="form-grid def-closing">${field("Kaynak kapanış yılı", "defYear", def.closing?.[0] ?? "", "number")}${field("Kaynak kapanış ayı", "defMonth", def.closing?.[1] ?? "", "number")}</div>${def.unnamed.length ? `<p class="control-note">Adında yıl ve ay olmayan dosya var. Bu dosya seçtiğiniz kapanış ayının dosyası sayılır; önceki aylarla bütçe değişimi karşılaştırması için dosya adına ay yazın (örnek: Ekim 2026).</p>` : ""}`;
}
function defOrganization() {
  const open = defOpenLevels();
  const controls = def.sheets.some((s) => s.role === "control") && (def.mode === "edit" ? def.controlNames.length : false);
  const index = def.sheets.some((s) => s.role === "index");
  const lists = open
    .map((k) => `<datalist id="dl-${k}">${[...new Set(def.departments.map((d) => d[k]).filter(Boolean))].map((v) => `<option value="${esc(v)}">`).join("")}</datalist>`)
    .join("");
  const columns = [
    ...open.map((k) => [k, defLevelName(k), `dl-${k}`]),
    ...(controls ? [["control", "Kontrol dosyasındaki adı", ""]] : []),
    ...(index ? [["index", "Endeks dosyasındaki adı", ""]] : []),
  ];
  return `<h3>Seviyeler</h3><p class="control-note">Şirketinizde olmayan seviyeyi kapatın, adı farklıysa değiştirin. Filtreler, tablolar ve raporlar buna göre değişir.</p><div class="def-levels" translate="no">${DEF_LEVELS.map(
    (k) =>
      `<div class="def-level ${def.levels[k].acik ? "" : "off"}"><label><input type="checkbox" data-def-level="${k}" ${def.levels[k].acik ? "checked" : ""}> ${esc(tx(filterNames[k]))}</label><input data-def="levels.${k}.ad" value="${esc(def.levels[k].ad === filterNames[k] ? tx(filterNames[k]) : def.levels[k].ad)}" maxlength="20" aria-label="${esc(tx(filterNames[k]))}" ${def.levels[k].acik ? "" : "disabled"}></div>`,
  ).join("")}</div><h3>Bölümler</h3>${columns.length ? `<p class="control-note">Her bölümün nereye bağlı olduğunu yazın. Excel'den birden çok hücre kopyalayıp bir kutuya yapıştırırsanız sağa ve aşağı doğru dolar.</p><div class="scroll-table" tabindex="0"><table class="def-table" id="defGrid"><thead><tr><th>Bölüm</th>${columns.map(([, label]) => `<th translate="no">${esc(tx(label))}</th>`).join("")}</tr></thead><tbody>${defRows()
    .map(
      ([d, i]) =>
        `<tr><td translate="no">${esc(d.name)}</td>${columns.map(([k, label, list]) => `<td translate="no">${defInput(`departments.${i}.${k}`, d[k], d.name + " · " + label, list)}</td>`).join("")}</tr>`,
    )
    .join("")}</tbody></table></div>${lists}` : `<p>Açık seviye yok; bölümler tek liste olarak gösterilir.</p>`}`;
}
function defExpenses() {
  const groups = [...new Set(def.items.map((x) => x.group).filter(Boolean))];
  return `<p class="control-note">Giderler dosyadaki sırayla okunur. Aynı ada verdiğiniz giderler raporda birleşir. ${def.mode === "new" ? "Gruplar ada bakılarak önerildi; kontrol edin." : ""}</p>${def.items.length ? `<div class="scroll-table" tabindex="0"><table class="def-table" id="defGrid"><thead><tr><th>Dosyadaki gider</th><th>Raporda görünen ad</th><th>Gider grubu</th></tr></thead><tbody>${def.items
    .map(
      (x, i) =>
        `<tr><td translate="no">${x.code}. ${esc(x.source)}</td><td translate="no">${defInput(`items.${i}.name`, x.name, x.source + " · ad")}</td><td translate="no">${defInput(`items.${i}.group`, x.group, x.source + " · grup", "dl-group")}</td></tr>`,
    )
    .join("")}</tbody></table></div><datalist id="dl-group">${groups.map((g) => `<option value="${esc(g)}">`).join("")}</datalist>` : `<p class="empty">Gider satırı bulunamadı. Dosyalar adımında en az bir sayfayı "Bölüm gideri" olarak seçin.</p>`}`;
}
function defReview() {
  const c = defCheck;
  if (!c) return `<div id="defCheck"><p class="empty">Dosyalar bu tanımlarla okunuyor…</p></div>`;
  const tl = (v) => (v === null ? "—" : fmt(v, 0));
  const hidden = [
    !c.features.count && "İşlem adedi",
    !c.features.staff && "Personel",
    !c.features.unit && "Birim maliyet",
    !c.features.revenue && "OPEX / ciro",
  ].filter(Boolean);
  return `<div id="defCheck"><p class="control-note">Toplamları kendi dosyanızla karşılaştırın: Ocak–${months[c.closing[1] - 1]} ${c.closing[0]}. Doğruysa kaydedin.</p><div class="cards">${card("Gerçekleşen", tl(c.actual), "TL")}${card("Bütçe", tl(c.budget), "TL")}${card("Ciro", tl(c.revenue), "TL")}${card("Okunan bölüm", `${c.departments.filter((d) => d[4]).length} / ${c.departments.length}`, c.checks[1] ? `Dip toplam: ${c.checks[0]} / ${c.checks[1]} doğru` : "Dip toplam kontrolü yok")}</div><div class="scroll-table" tabindex="0"><table class="def-table"><thead><tr><th>Bölüm</th>${c.levels.manager.acik ? `<th translate="no">${esc(c.levels.manager.ad)}</th>` : ""}<th class="num">Gerçekleşen · TL</th><th class="num">Bütçe · TL</th></tr></thead><tbody>${c.departments
    .map(
      (d) =>
        `<tr><td translate="no">${esc(d[0])}</td>${c.levels.manager.acik ? `<td translate="no">${esc(d[1])}</td>` : ""}<td class="num">${d[4] ? tl(d[2]) : "Okunamadı"}</td><td class="num">${tl(d[3])}</td></tr>`,
    )
    .join("")}</tbody></table></div>${hidden.length ? `<p class="def-hidden"><b>Verisi olmadığı için gizlenecek ekranlar:</b> ${hidden.map((h) => `<span>${h}</span>`).join(", ")}</p>` : ""}${c.warningCount ? `<details><summary>Okuma notları · ${c.warningCount}</summary><ul>${c.warnings.map((w) => `<li>${esc(w)}</li>`).join("")}</ul></details>` : ""}${def.mode === "new" ? field("Ayar dosyası buraya kaydedilir", "defTarget", def.settings, "text", true) : `<p class="control-note">Kayıttan önce ayar dosyasının yedeği alınır.</p>`}</div>`;
}
/* Yalnız açık adımın ekranda duran genel alanları okunur; tablo hücreleri yazıldıkça def'e işlenir. */
function readStep() {
  if ($("#defYear")) def.closing = [Number($("#defYear").value) || 0, Number($("#defMonth").value) || 0];
  if ($("#defTarget")) def.settings = $("#defTarget").value.trim();
}
function stepProblem(step) {
  if (step > 0 && !defCost().length) return [0, 'En az bir sayfayı "Bölüm gideri" olarak seçin.'];
  if (step > 0 && !(def.closing?.[0] > 1900 && def.closing[1] >= 1 && def.closing[1] <= 12)) return [0, "Kapanış yılı ve ayını yazın."];
  if (step > 1) {
    const unnamed = defOpenLevels().find((k) => !def.levels[k].ad.trim());
    if (unnamed) return [1, "Açık seviyelerin adını yazın."];
    const empty = defRows().filter(([d]) => defOpenLevels().some((k) => !String(d[k] || "").trim()));
    if (empty.length) return [1, `Boş kalan bölüm bilgisi var: ${empty.map(([d]) => d.name).join(", ")}`];
  }
  return null;
}
async function goStep(step) {
  readStep();
  syncDepartments();
  const problem = step > defStep ? stepProblem(step) : null;
  if (problem) {
    defStep = problem[0];
    return renderDefinitions(problem[1]);
  }
  defStep = step;
  defCheck = null;
  renderDefinitions();
  if (step !== 3) return;
  const seq = ++defSeq;
  try {
    const result = await api("define-check", def);
    if (seq !== defSeq || defStep !== 3 || !$("#defCheck")) return;
    defCheck = result;
    renderDefinitions();
  } catch (e) {
    if (seq !== defSeq || defStep !== 3 || !$("#defCheck")) return;
    $("#defCheck").innerHTML = `<div class="notice" role="alert">${esc(e.message)}</div><p class="control-note">İlgili adıma dönüp düzeltin; hiçbir şey kaydedilmedi.</p>`;
  }
}
async function saveDefinitions() {
  readStep();
  const draft = def;
  try {
    const result = await runJob("define", draft);
    def = null;
    defDirty = false;
    renderNav();
    $("#modalBody").insertAdjacentHTML("beforeend", `<p>Ayar dosyası: <span translate="no">${esc(result.settings)}</span></p><p class="control-note">Her ay yeni dosyayı klasöre koyup Kaynaklar'dan kapanış ayını değiştirmeniz yeterli.</p><button id="showFilesBtn">Dosyaları gör · Excel'de aç</button>`);
    $("#modal").classList.remove("wide");
  } catch (e) {
    def = draft;
    renderDefinitions(e.message);
  }
}
function setDef(path, value) {
  const keys = path.split(".");
  let target = def;
  for (const k of keys.slice(0, -1)) target = target[k];
  target[keys.at(-1)] = value;
  defDirty = true;
  defCheck = null;
}
document.addEventListener("input", (e) => {
  if (def && e.target.dataset?.def) setDef(e.target.dataset.def, e.target.value);
  if (def && ["defYear", "defMonth", "defTarget"].includes(e.target.id)) defDirty = true;
});
document.addEventListener("change", (e) => {
  const k = e.target.dataset?.defLevel;
  if (!def || !k) return;
  setDef(`levels.${k}.acik`, e.target.checked);
  if (e.target.checked && !def.levels[k].ad.trim()) def.levels[k].ad = filterNames[k];
  const top = $("#modal").scrollTop;
  renderDefinitions();
  $("#modal").scrollTop = top;
  $(`[data-def-level="${k}"]`).focus();
});
/* Excel'den yapıştırma: sekme ve satır sonuyla ayrılan hücreler kutulara dağıtılır. */
document.addEventListener("paste", (e) => {
  const cell = e.target.closest?.("#defGrid input[data-def]");
  const text = e.clipboardData?.getData("text/plain");
  if (!cell || !text || !/[\t\n]/.test(text.replace(/\r?\n$/, ""))) return;
  e.preventDefault();
  const rows = [...$("#defGrid").tBodies[0].rows],
    inputs = rows.map((r) => [...r.querySelectorAll("input[data-def]")]),
    r0 = rows.indexOf(cell.closest("tr")),
    c0 = inputs[r0].indexOf(cell);
  text.replace(/\r?\n$/, "").split(/\r?\n/).forEach((line, r) =>
    line.split("\t").forEach((v, c) => {
      const input = inputs[r0 + r]?.[c0 + c];
      if (!input) return;
      input.value = v.trim().slice(0, 100);
      setDef(input.dataset.def, input.value);
    }),
  );
});
document.addEventListener("click", async (e) => {
  const b = e.target.closest("button");
  if (!b) return;
  try {
    if (b.id === "definitionsBtn" || b.id === "definitionsMainBtn") await openDefinitions();
    else if (b.id === "defNewBtn") newCompany();
    else if (b.id === "defCancelBtn") {
      defDirty = false;
      def = null;
      await openDefinitions();
    } else if (b.id === "defScanBtn" || b.id === "defSampleBtn") await scanCompany(b.id === "defSampleBtn");
    else if (b.dataset.defStep !== undefined) await goStep(Number(b.dataset.defStep));
    else if (b.id === "defSaveBtn") await saveDefinitions();
  } catch (err) {
    const box = $("#defMessage");
    if (box && $("#modal").open) box.innerHTML = `<div class="notice">${esc(err.message)}</div>`;
    else toast(err.message);
  }
});

/* Seviye adları: ekrandaki "Müdürlük" gibi sözcükler şirketin kendi adıyla yazılır. Tek yerde yapılır; böylece Python'dan
   gelen iletiler ve sonradan eklenen ekranlar da kapsanır. Veri adları (bölüm, müdürlük adı) ve translate="no" alanlar değişmez. */
const levelWritten = new WeakMap();
let levelRules = [],
  levelRule,
  levelWords,
  levelRuleKey = "",
  ownNames = new Set();
function updateLevelRules() {
  const key = meta ? JSON.stringify([meta.levels, meta.settings, meta.loadedAt]) : "";
  if (key === levelRuleKey) return;
  levelRuleKey = key;
  ownNames = new Set(DEF_LEVELS.flatMap((k) => meta.options[k]).concat(meta.options.department));
  const lower = (s) => s.toLocaleLowerCase(window.BUTCE_LOCALE || "tr-TR");
  // Adı değişmeyen seviye de kurala girer: "Müdürlük" değişince "Müdürlük altı" sözcüğü bölünmesin.
  const open = DEF_LEVELS.filter((k) => meta.levels[k].acik);
  const words = new Map();
  if (open.some((k) => meta.levels[k].ad !== meta.levels[k].varsayilan))
    for (const k of open) {
      const word = tx(meta.levels[k].varsayilan),
        own = meta.levels[k].ad === meta.levels[k].varsayilan ? word : meta.levels[k].ad;
      for (const plural of window.BUTCE_LANG === "en" ? ["s", ""] : [""]) {
        // İngilizce arayüzde şirketin kendi sözcüğü yazıldığı gibi kalır.
        words.set(lower(word) + plural, window.BUTCE_LANG === "en" && own !== word ? own : lower(own));
        words.set(word + plural, own);
      }
    }
  levelRules = [...words.keys()];
  const pattern = levelRules.sort((a, b) => b.length - a.length).map((a) => a.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")).join("|");
  levelRule = new RegExp(`(?<![\\p{L}-])(?:${pattern})(?!\\p{L})`, "gu");
  levelWords = words;
}
function renameLevels(text) {
  return ownNames.has(text.trim()) ? text : text.replace(levelRule, (m) => levelWords.get(m));
}
function renameNode(n) {
  if (!levelRules.length || n.parentElement?.closest('[translate="no"],script,style,textarea')) return;
  if (levelWritten.get(n) === n.nodeValue) return;
  const next = renameLevels(n.nodeValue);
  if (next !== n.nodeValue) {
    levelWritten.set(n, next);
    n.nodeValue = next;
  }
}
new MutationObserver((records) => {
  updateLevelRules();
  if (!levelRules.length) return;
  for (const r of records) {
    if (r.type === "characterData") renameNode(r.target);
    for (const n of r.addedNodes) {
      if (n.nodeType === 3) renameNode(n);
      else if (n.nodeType === 1) {
        const w = document.createTreeWalker(n, NodeFilter.SHOW_TEXT);
        while (w.nextNode()) renameNode(w.currentNode);
      }
    }
  }
}).observe(document.body, { childList: true, subtree: true, characterData: true });
