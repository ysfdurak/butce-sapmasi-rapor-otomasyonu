/* Kaynak dosyaları: Excel görünümünde salt okunur önizleme, programın okuduğu hücrelerin işareti ve "Excel'de aç".
   app.js'teki $, $$, api, esc, meta, showModal, runJob kullanılır. Hücre metinleri dosyadaki hâliyle kalır (translate="no"). */
const FILE_MEANING = {
  date: "Dönem başlığı",
  name: "Gider / bölüm adı",
  actual: "Gerçekleşen",
  budget: "Bütçe",
  count: "İşlem adedi ve personel",
};
const FILE_GROUP = { settings: "Ayarlar", control: "Ciro ve dip toplam", index: "Endeks" };
const FILE_STATUS = {
  changed: "Değişti · yenilenmedi",
  new: "Yeni dosya · yenilenmedi",
  missing: "Dosya bulunamadı",
  locked: "Şu anda okunamıyor",
};
let fileList = null,
  filePreview = null,
  fileCell = null,
  fileSeq = 0;

function fileValue(kind, v, full = false) {
  const locale = window.BUTCE_LANG === "en" ? "en-GB" : "tr-TR";
  const number = (x, digits) =>
    x.toLocaleString(window.BUTCE_LOCALE || "tr-TR", {
      minimumFractionDigits: full || Number.isInteger(x) ? 0 : digits,
      maximumFractionDigits: full ? 12 : digits,
      useGrouping: Math.abs(x) >= 10000,
    });
  if (kind === "n") return number(v, 2);
  if (kind === "p") return window.BUTCE_LANG === "en" ? number(v * 100, 2) + "%" : number(v * 100, 2).replace(/^([-−]?)/, "$1%");
  if (kind === "b") return v ? (window.BUTCE_LANG === "en" ? "TRUE" : "DOĞRU") : window.BUTCE_LANG === "en" ? "FALSE" : "YANLIŞ";
  if (kind === "d" || kind === "m") {
    const [y, m, d] = v.split("-").map(Number);
    return new Date(y, m - 1, d).toLocaleDateString(
      locale,
      kind === "d" || full
        ? { day: "2-digit", month: "2-digit", year: "numeric" }
        : { month: "short", year: "numeric" },
    );
  }
  if (kind === "f") return "ƒ ?";
  return String(v);
}
function fileButton(f) {
  return `<button type="button" class="file-item" data-file-id="${esc(f.id)}" ${f.status === "missing" ? "disabled" : ""}><span class="file-name" translate="no">${esc(f.name)}</span>${f.departments.length ? `<small translate="no">${esc(f.departments.join(", "))}</small>` : ""}${FILE_STATUS[f.status] ? `<small class="file-state">${FILE_STATUS[f.status]}</small>` : ""}</button>`;
}
function fileListHtml() {
  const groups = new Map();
  for (const f of fileList.files) {
    const period = f.period
      ? `${months[f.period[1] - 1]} ${f.period[0]}`
      : f.role === "cost"
        ? "Okunan ama artık bulunmayan"
        : "";
    const closing = f.period && f.period.join() === fileList.closing.join();
    const title = FILE_GROUP[f.role] || "Maliyet · " + period + (closing ? " · kapanış" : "");
    if (!groups.has(title)) groups.set(title, []);
    groups.get(title).push(f);
  }
  return [...groups]
    .map(([title, files]) => `<h3>${esc(title)}</h3>${files.map(fileButton).join("")}`)
    .join("");
}
function fileNoticeHtml() {
  const stale = fileList.files.filter((f) => f.status !== "same");
  return stale.length
    ? `<div class="notice"><p>Ekrandaki sonuçlar eski dosyalara göre. Değişen dosya sayısı: ${stale.length}.</p><button type="button" id="fileReloadBtn" class="primary">Kaynakları yenile</button></div>`
    : "";
}
function paintFileList() {
  $("#fileNotice").innerHTML = fileNoticeHtml();
  $("#fileList").innerHTML = fileListHtml();
  markFile();
}
function markFile() {
  $$("[data-file-id]").forEach((b) => {
    if (filePreview && b.dataset.fileId === filePreview.id) b.setAttribute("aria-current", "true");
    else b.removeAttribute("aria-current");
  });
}
async function showFiles() {
  fileList = await api("files", {});
  filePreview = null;
  showModal(
    "Kaynak dosyaları",
    `<div class="files-head"><button type="button" id="fileBackBtn">← Kaynaklar</button><p class="control-note">Dosyalar burada yalnız görüntülenir. Düzeltmeyi Excel'de yapıp kaydedin, sonra kaynakları yenileyin.</p></div><div id="fileNotice" aria-live="polite"></div><div class="files"><div id="fileList" role="navigation" aria-label="Kaynak dosyaları"></div><section id="filePane" aria-label="Dosya önizlemesi"></section></div>`,
  );
  $("#modal").classList.add("wide");
  paintFileList();
  await openFile(fileList.files[0].id);
}
async function openFile(id, sheet) {
  const seq = ++fileSeq;
  const pane = $("#filePane");
  pane.setAttribute("aria-busy", "true");
  if (!filePreview) pane.innerHTML = `<p class="empty">Dosya okunuyor…</p>`;
  try {
    const result = await api("file-preview", sheet === undefined ? { id } : { id, sheet });
    if (seq !== fileSeq || !$("#filePane")) return;
    filePreview = result;
    renderFile();
  } catch (e) {
    if (seq !== fileSeq || !$("#filePane")) return;
    filePreview = { id };
    $("#filePane").innerHTML = `<div class="notice">${esc(e.message)}</div>`;
  } finally {
    if (seq === fileSeq && $("#filePane")) {
      $("#filePane").removeAttribute("aria-busy");
      markFile();
    }
  }
}
function fileCaption(p) {
  if (p.usage === "ignored") return "Bu sayfa Ayarlar › Ortak Sayfalar'da olduğu için okunmaz.";
  if (p.usage === "unused")
    return p.role === "cost"
      ? "Bu sayfa Bölüm Eşleştirme'de olmadığı için okunmaz."
      : "Bu sayfa program tarafından okunmaz.";
  if (p.role === "settings") return "Ayar sayfası: eşleştirmeler ve konumlar buradan okunur.";
  if (p.note) return p.note;
  return "Renkli hücreleri program okur; renksiz hücreler hesaba girmez.";
}
function renderFile() {
  const p = filePreview;
  const meanings = new Set();
  let nameColumn = null;
  const body = p.rows
    .map(([r, cells]) => {
      const byColumn = new Map(cells.map((c) => [c[0], c]));
      return `<tr><th scope="row">${r}</th>${p.columns
        .map(([c]) => {
          const cell = byColumn.get(c);
          if (!cell) return `<td></td>`;
          const [, kind, value, meaning] = cell;
          if (meaning) meanings.add(meaning);
          if (meaning === "name") nameColumn = c;
          const text = fileValue(kind, value);
          return `<td class="k-${kind}${meaning ? " r-" + meaning : ""}" data-cell="${r},${c}">${esc(text.length > 60 ? text.slice(0, 59) + "…" : text)}</td>`;
        })
        .join("")}</tr>`;
    })
    .join("");
  const legend = Object.keys(FILE_MEANING)
    .filter((m) => meanings.has(m))
    .map((m) => `<span class="legend-item"><i class="r-${m}"></i>${p.role === "index" && m === "actual" ? "Endeks değeri" : FILE_MEANING[m]}</span>`)
    .join("");
  const closing = p.rows.some(([, cells]) => cells.some((c) => c[3] === "date"));
  $("#filePane").innerHTML =
    `<div class="file-bar"><strong translate="no">${esc(p.name)}</strong><span class="file-actions">${closing ? `<button type="button" id="fileClosingBtn">Kapanış ayına git</button>` : ""}<button type="button" id="fileOpenBtn" class="primary">${fileList.canOpen ? "Excel'de aç" : "Dosyayı indir"}</button></span></div><div class="sheet-tabs" role="group" aria-label="Çalışma sayfaları">${p.sheets.map((s) => `<button type="button" data-file-sheet="${esc(s.name)}" ${s.name === p.sheet ? 'aria-current="true"' : ""}><span translate="no">${esc(s.name)}</span>${s.usage === "read" ? "" : " <small>okunmaz</small>"}</button>`).join("")}</div><p class="control-note">${esc(fileCaption(p))}</p>${legend ? `<div class="file-legend">${legend}</div>` : ""}${p.uncached ? `<div class="notice">Sonucu kaydedilmemiş formül hücresi: ${p.uncached}. Dosyayı Excel'de açıp kaydedin; program bu hücreleri boş okur.</div>` : ""}<div class="cell-bar" id="cellBar" role="status">Hücreye tıklayın: adresi, tam değeri ve nerede kullanıldığı burada görünür.</div>${
      p.rows.length
        ? `<div class="sheet-view" id="sheetView" tabindex="0" role="region" aria-label="Sayfa içeriği; ok tuşlarıyla hücreler arasında gezinin" translate="no"><table><thead><tr><th></th>${p.columns.map(([c, letter]) => `<th scope="col" data-col="${c}">${letter}</th>`).join("")}</tr></thead><tbody>${body}</tbody></table></div>`
        : `<p class="empty">Bu sayfa boş.</p>`
    }<p class="control-note">Boş satır ve sütunlar gizlenir; satır numaraları ve sütun harfleri Excel'dekiyle aynıdır.${p.truncated ? " Sayfa büyük olduğu için yalnız baş kısmı gösteriliyor; tamamı için Excel'de açın." : ""}</p><p id="fileMessage" class="control-note" role="status"></p>`;
  fileCell = null;
  if (nameColumn !== null) {
    // Gider/bölüm adı sütunu yatay kaydırmada solda sabit kalır.
    const i = p.columns.findIndex(([c]) => c === nameColumn) + 1;
    $$("#sheetView tr").forEach((tr) => tr.children[i].classList.add("pin"));
  }
  if (closing) scrollToClosing();
}
function scrollToClosing() {
  const p = filePreview,
    file = fileList.files.find((f) => f.id === p.id),
    [year, month] = file?.period || fileList.closing;
  const wanted = `${year}-${String(month).padStart(2, "0")}`;
  for (const [r, cells] of p.rows)
    for (const [c, kind, value, meaning] of cells)
      if (meaning === "date" && (kind === "d" || kind === "m" || kind === "s") && String(value).startsWith(wanted)) {
        const view = $("#sheetView"),
          cell = view.querySelector(`[data-cell="${r},${c}"]`);
        view.scrollLeft = cell.offsetLeft + cell.offsetWidth - view.clientWidth + 12;
        selectCell(r, c, false);
        return;
      }
}
function selectCell(r, c, scroll = true) {
  const p = filePreview,
    view = $("#sheetView"),
    row = p.rows.find((x) => x[0] === r),
    entry = row && row[1].find((x) => x[0] === c),
    letter = p.columns.find((x) => x[0] === c)?.[1];
  if (!row || !letter) return;
  fileCell = [r, c];
  view.querySelector(".selected")?.classList.remove("selected");
  const td = view.querySelector("tbody").rows[p.rows.indexOf(row)].cells[p.columns.findIndex((x) => x[0] === c) + 1];
  td.classList.add("selected");
  if (scroll) {
    // Sabit başlık ve ad sütununun altında kalmasın
    const pin = view.querySelector("thead .pin"),
      left = (view.querySelector("thead th").offsetWidth || 0) + (pin && pin !== td ? pin.offsetWidth : 0),
      top = view.querySelector("thead").offsetHeight;
    if (!td.classList.contains("pin")) {
      if (td.offsetLeft < view.scrollLeft + left) view.scrollLeft = td.offsetLeft - left;
      else if (td.offsetLeft + td.offsetWidth > view.scrollLeft + view.clientWidth)
        view.scrollLeft = td.offsetLeft + td.offsetWidth - view.clientWidth;
    }
    if (td.offsetTop < view.scrollTop + top) view.scrollTop = td.offsetTop - top;
    else if (td.offsetTop + td.offsetHeight > view.scrollTop + view.clientHeight)
      view.scrollTop = td.offsetTop + td.offsetHeight - view.clientHeight;
  }
  const meaning = entry?.[3];
  const use = meaning
    ? p.role === "index" && meaning === "actual"
      ? "Endeks değeri"
      : FILE_MEANING[meaning]
    : p.usage !== "read"
      ? "Okunmaz"
      : p.role === "settings"
        ? "Ayar"
        : p.note
          ? ""
          : "Hesaba girmez";
  $("#cellBar").innerHTML =
    `<b translate="no">${letter}${r}</b><span class="cell-value" translate="no">${entry ? esc(entry[1] === "f" ? "—" : fileValue(entry[1], entry[2], true)) : "—"}</span>${use ? `<span class="tag">${use}</span>` : ""}${entry?.[1] === "f" ? "<span>Formülün sonucu dosyada kayıtlı değil</span>" : ""}`;
}
async function openInExcel() {
  const result = await api("file-open", { id: filePreview.id });
  if (result.download) {
    const a = document.createElement("a");
    a.href = result.download;
    a.textContent = result.name;
    a.download = result.name;
    a.hidden = true;
    a.setAttribute("translate", "no");
    document.body.appendChild(a);
    a.click();
    setTimeout(() => a.remove(), 5000);
    $("#fileMessage").textContent = "Dosya indirildi.";
  } else
    $("#fileMessage").textContent =
      "Excel açılıyor. Düzeltip kaydettikten sonra bu sekmeye dönün; değişiklik burada görünür.";
}
/* Excel'den dönünce dosyalar yeniden denetlenir; değiştiyse uyarı çıkar ve önizleme tazelenir. */
let fileChecking = false;
async function recheckFiles() {
  if (fileChecking || document.hidden || !$("#modal").open || !$("#fileList") || !fileList) return;
  fileChecking = true;
  try {
    const before = JSON.stringify(fileList.files.map((f) => [f.id, f.status, f.version]));
    const next = await api("files", {});
    if (!$("#fileList") || JSON.stringify(next.files.map((f) => [f.id, f.status, f.version])) === before) return;
    fileList = next;
    paintFileList();
    if (filePreview?.id) await openFile(filePreview.id, filePreview.sheet);
  } catch {
    /* Uygulama kapatılmış olabilir; kullanıcı bir düğmeye basınca iletiyi görür. */
  } finally {
    fileChecking = false;
  }
}
window.addEventListener("focus", recheckFiles);
document.addEventListener("visibilitychange", recheckFiles);
document.addEventListener("click", async (e) => {
  const td = e.target.closest("#sheetView td");
  if (td) {
    const p = filePreview;
    return selectCell(p.rows[td.parentNode.sectionRowIndex][0], p.columns[td.cellIndex - 1][0]);
  }
  const b = e.target.closest("button");
  if (!b) return;
  try {
    if (b.id === "showFilesBtn") await showFiles();
    else if (b.id === "fileBackBtn") {
      meta = await api("meta");
      sources();
    } else if (b.dataset.fileId) {
      await openFile(b.dataset.fileId);
      b.focus({ preventScroll: true });
    } else if (b.dataset.fileSheet !== undefined) {
      await openFile(filePreview.id, b.dataset.fileSheet);
      $('#filePane .sheet-tabs [aria-current="true"]')?.focus({ preventScroll: true });
    } else if (b.id === "fileClosingBtn") scrollToClosing();
    else if (b.id === "fileOpenBtn") await openInExcel();
    else if (b.id === "fileReloadBtn") {
      $("#modal").classList.remove("wide");
      await runJob("load", { settings: meta.settings, closing: meta.closing });
    }
  } catch (err) {
    const box = $("#fileMessage") || $("#modalBody");
    if (box.id === "fileMessage") box.textContent = err.message;
    else box.innerHTML = `<div class="notice">${esc(err.message)}</div>`;
  }
});
document.addEventListener("keydown", (e) => {
  if (e.target.id !== "sheetView" || !filePreview?.rows) return;
  const step = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[e.key];
  if (!step || e.ctrlKey || e.metaKey || e.altKey) return;
  e.preventDefault();
  const p = filePreview;
  const at = (list, v) => Math.max(0, list.findIndex((x) => x[0] === v));
  const r = fileCell ? at(p.rows, fileCell[0]) + step[0] : 0,
    c = fileCell ? at(p.columns, fileCell[1]) + step[1] : 0;
  if (p.rows[r] && p.columns[c]) selectCell(p.rows[r][0], p.columns[c][0]);
});
