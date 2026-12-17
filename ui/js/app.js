"use strict";

const POLL_MS = 700;
const STATUS_LABELS = {
  FOUND: "Новый", VARIANTS: "Вариант", SAVED: "Не обработан", SAVED_CSV: "Сохранён",
  PROCESSING: "Обработка", PROCESSED: "Обработан", ERROR: "Ошибка",
  HIDDEN: "Скрытый",
};
const STATUS_HINTS = {
  FOUND: "Найден при поиске, в базе появился впервые",
  VARIANTS: "Тот же шифр, изм. и дата, но другое содержимое",
  SAVED: "Записан в базу, данные документа ещё не сохранены",
  SAVED_CSV: "Данные документа сохранены в базу",
  HIDDEN: "Скрыт из списка",
};

const state = {
  rows: [],
  selected: new Set(),
  sort: { key: "doc_code", dir: 1 },
  filter: "",
  searching: false,
  tasksRunning: false,
  stoppedByUser: false,
  hiddenMode: false,
  timer: null,
  pollBusy: false,
  root: "",
  kits: [],
  subfolders: [],
  knownTypes: ["ВОР", "СВОР", "СО", "КЖ"],
  docTypes: null,
  hideUnknown: false,
  typeAliases: {},
  searchByType: false,
  interval: 60,
  bgTimer: null,
  expanded: new Set(),
  reports: [],
  selectedReports: new Set(),
  // Область действия «Выделить все»: что, какие типы, актуальность, какое действие.
  // Хранится только в памяти окна — settings.json и так конфликтует в git.
  selectScope: { what: "both", types: new Set(), action: "toggle", actualOnly: false },
  reportsAfterSave: null,
  forceUpdate: false,
  dropStaleReports: false,
  useViewer: false,
};

// Папки поиска = выбранные комплекты внутри корневой папки.
function searchDirs() {
  if (!state.root) return [];
  const sep = state.root.includes("\\") ? "\\" : "/";
  const base = state.root.replace(/[\\/]+$/, "");
  return state.kits.map((name) => base + sep + name);
}

const $ = (id) => document.getElementById(id);
const el = {
  body: $("grid-body"), empty: $("empty"), status: $("status-text"), progress: $("progress"),
  search: $("btn-search"), stop: $("btn-stop"), add: $("btn-add"), save: $("btn-save"),
  reports: $("btn-reports"), merge: $("btn-merge"),
  hide: $("btn-hide"), showHidden: $("btn-show-hidden"), exit: $("btn-exit"),
  settings: $("btn-settings"), filter: $("input-filter"),
  selectAll: $("btn-select-all"), chkAll: $("chk-all"), count: $("selected-count"),
  background: $("chk-background"),
};

function api() {
  return window.pywebview.api;
}

// Состояние основного окна (сортировка, раскрытые группы) хранится в конфиге.
// Фильтр не сохраняем: непустой фильтр раскрывает дерево целиком, и после
// перезапуска окно выглядело так, будто узлы перестали сворачиваться.
let uiTimer = null;
function saveUi() {
  clearTimeout(uiTimer);
  uiTimer = setTimeout(() => {
    try {
      api().save_settings({
        ui: {
          sort: state.sort,
          expanded: [...state.expanded],
        },
      });
    } catch (e) { /* состояние окна не критично */ }
  }, 400);
}

function applyUi(ui) {
  if (!ui) return;
  if (ui.sort) state.sort = ui.sort;
  // Фильтр из конфига не применяем — см. комментарий к `saveUi`.
  if (Array.isArray(ui.expanded)) state.expanded = new Set(ui.expanded);
}

// ---------- Данные ----------

function dirName(path) {
  return String(path ?? "").replace(/[\\/][^\\/]*$/, "");
}

function effectiveStatus(row, hit) {
  if (row.status === "HIDDEN") return "HIDDEN";
  if (row.status === "SAVED") {
    if (row.has_data) return "SAVED_CSV";
    if (hit && (hit.ui_status === "FOUND" || hit.ui_status === "VARIANTS")) return hit.ui_status;
  }
  return row.status;
}

function mergeRows(data) {
  const found = new Map();
  for (const item of data.found || []) {
    if (item.file_id != null) found.set(item.file_id, item);
  }
  const rows = (data.files || []).map((row) => ({
    ...row,
    db_status: row.status,
    status: effectiveStatus(row, found.get(row.id)),
    dir: dirName(row.path),
  }));
  const groups = new Map();
  for (const row of rows) {
    if (!row.doc_code) continue;
    const key = [row.doc_code, row.revision, row.revision_date].join("|");
    if (!groups.has(key)) groups.set(key, new Map());
    groups.get(key).set(row.hash, row.filename);
  }
  for (const row of rows) {
    const key = [row.doc_code, row.revision, row.revision_date].join("|");
    const group = groups.get(key);
    row.is_variant = !!row.doc_code && !!group && group.size > 1;
    // Файлы той же версии (шифр, изм., дата) — для пометки в строке: связь ВОР и СО
    // по такой версии неоднозначна, какой документ нужен, решает пользователь.
    row.variant_files = row.is_variant
      ? [...group].filter(([hash]) => hash !== row.hash).map(([, name]) => name)
      : [];
  }
  return rows;
}

async function refresh() {
  const data = await api().get_files();
  state.rows = mergeRows(data);
  state.reports = data.reports || [];
  const reportIds = new Set(state.reports.map((r) => r.id));
  for (const id of [...state.selectedReports]) {
    if (!reportIds.has(id)) state.selectedReports.delete(id);
  }
  const ids = new Set(state.rows.map((r) => r.id));
  for (const id of [...state.selected]) if (!ids.has(id)) state.selected.delete(id);
  if (state.hiddenMode && !state.rows.some((r) => r.db_status === "HIDDEN")) leaveHiddenMode();
  render();
}

// ---------- Отрисовка ----------

function formatSize(bytes) {
  if (bytes == null) return "";
  if (bytes < 1024) return bytes + " Б";
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " КБ";
  return (bytes / 1024 / 1024).toFixed(1) + " МБ";
}

function formatTime(seconds) {
  return seconds == null ? "" : new Date(seconds * 1000).toLocaleString("ru-RU");
}

const LOOKALIKES = {
  A: "А", B: "В", C: "С", E: "Е", H: "Н", K: "К", M: "М", O: "О", P: "Р", T: "Т", X: "Х", Y: "У",
  a: "а", b: "в", c: "с", e: "е", h: "н", k: "к", m: "м", o: "о", p: "р", t: "т", x: "х", y: "у",
};
function normText(s) {
  return String(s ?? "").replace(/[A-Za-z]/g, (ch) => LOOKALIKES[ch] || ch).toLowerCase();
}

function visibleRows() {
  const needle = normText(state.filter.trim());
  let rows = state.rows.filter((r) => (r.db_status === "HIDDEN") === state.hiddenMode);
  if (state.hideUnknown) rows = rows.filter((r) => state.knownTypes.includes(r.doc_type));
  if (needle) {
    rows = rows.filter((r) =>
      [r.doc_code, r.revision, r.revision_date, r.filename, r.path, STATUS_LABELS[r.status]]
        .some((v) => normText(v).includes(needle)));
  }
  const key = state.sort.key === "path" ? "dir" : state.sort.key;
  const dir = state.sort.dir;
  rows.sort((a, b) => {
    const x = a[key] ?? "", y = b[key] ?? "";
    const cmp = typeof x === "number" && typeof y === "number"
      ? x - y
      : String(x).localeCompare(String(y), "ru", { numeric: true });
    return cmp * dir || a.id - b.id;
  });
  return rows;
}

function cell(text, className) {
  const td = document.createElement("td");
  const value = text == null ? "" : String(text);
  td.textContent = value;
  td.title = value;
  if (className) td.className = className;
  return td;
}

function badge(row) {
  const span = document.createElement("span");
  const label = STATUS_LABELS[row.status] || row.status;
  span.className = "badge " + row.status;
  span.textContent = label;
  span.title = STATUS_HINTS[row.status] || label;
  if (row.status === "ERROR") {
    span.title = "Ошибка: нажмите, чтобы увидеть текст";
    span.addEventListener("click", (e) => {
      e.stopPropagation();
      showError(row.error_message || "Текст ошибки не сохранён");
    });
  }
  return span;
}

// Дерево «по комплекту»: Шифр -> Номер изменения -> Дата (узла типа документа нет).
function shortDate(iso) {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(iso || "");
  return m ? `${m[3]}.${m[2]}.${m[1].slice(2)}` : (iso || "без даты");
}

function buildKitTree(rows) {
  const codes = new Map();
  for (const row of rows) {
    const code = row.kit_code || "Без шифра";
    const rev = row.kit_revision ?? 0;
    const date = row.kit_date || "";
    if (!codes.has(code)) codes.set(code, new Map());
    const revs = codes.get(code);
    if (!revs.has(rev)) revs.set(rev, new Map());
    const dates = revs.get(rev);
    if (!dates.has(date)) dates.set(date, { kitId: row.kit_id ?? null, files: [] });
    const kit = dates.get(date);
    if (kit.kitId == null) kit.kitId = row.kit_id ?? null;
    kit.files.push(row);
  }
  const byName = (x, y) => String(x[0]).localeCompare(String(y[0]), "ru", { numeric: true });
  return [...codes].sort(byName).map(([code, revs]) => ({
    name: code, key: "kit:c:" + code,
    revisions: [...revs].sort(byName).map(([rev, dates]) => ({
      name: `Изм.${rev}`, key: `kit:r:${code}|${rev}`,
      dates: [...dates].sort(byName).map(([date, kit]) => ({
        name: `Комплект ${date ? "от " + shortDate(date) : "без даты"}`,
        key: `kit:d:${code}|${rev}|${date}`,
        files: kit.files, kitId: kit.kitId,
      })),
    })),
  }));
}

function reportsForKit(kitId) {
  return state.reports.filter((r) => (r.kit_id ?? null) === (kitId ?? null));
}

function renderKitTree(rows) {
  for (const code of buildKitTree(rows)) {
    const codeFiles = code.revisions.flatMap((r) => r.dates.flatMap((d) => d.files));
    const head = groupRow(code.name, code.key, 1, codeFiles);
    el.body.appendChild(head.tr);
    if (!head.open) continue;
    for (const rev of code.revisions) {
      const revHead = groupRow(rev.name, rev.key, 2, rev.dates.flatMap((d) => d.files));
      el.body.appendChild(revHead.tr);
      if (!revHead.open) continue;
      for (const kit of rev.dates) {
        const kitHead = groupRow(kit.name, kit.key, 3, kit.files);
        el.body.appendChild(kitHead.tr);
        if (!kitHead.open) continue;
        const docsKey = "kit:docs:" + kit.key;
        const docsOpen = state.expanded.has(docsKey);
        el.body.appendChild(subGroupRow("Документы", docsKey, docsOpen, kit.files.length));
        if (docsOpen) {
          for (const row of kit.files) {
            el.body.appendChild(fileRow(row));
          }
        }
        const reports = reportsForKit(kit.kitId);
        const reportsKey = "kit:reports:" + kit.key;
        const reportsOpen = state.expanded.has(reportsKey);
        el.body.appendChild(subGroupRow("Отчеты", reportsKey, reportsOpen, reports.length));
        if (reportsOpen) {
          if (reports.length) {
            for (const report of reports) el.body.appendChild(reportRow(report));
          } else {
            el.body.appendChild(hintRow("Отчетов нет — сформируйте их кнопкой «Сформировать запросы»"));
          }
        }
      }
    }
  }
}

function subGroupRow(label, key, open, count) {
  const tr = document.createElement("tr");
  tr.className = "group level-4";
  const empty = document.createElement("td");
  empty.className = "col-check";
  tr.appendChild(empty);
  const td = document.createElement("td");
  td.colSpan = 8;
  td.textContent = `${open ? "▼" : "▶"} ${label}  (${count})`;
  td.title = td.textContent;
  tr.appendChild(td);
  tr.addEventListener("click", () => {
    if (state.expanded.has(key)) state.expanded.delete(key); else state.expanded.add(key);
    saveUi();
    render();
  });
  return tr;
}

function hintRow(text) {
  const tr = document.createElement("tr");
  tr.className = "hint-row";
  const empty = document.createElement("td");
  empty.className = "col-check";
  tr.appendChild(empty);
  const td = document.createElement("td");
  td.colSpan = 8;
  td.textContent = text;
  tr.appendChild(td);
  return tr;
}

function fileNameCell(row) {
  const td = document.createElement("td");
  td.className = "filename";
  const wrap = document.createElement("div");
  wrap.className = "filename-cell";
  const link = document.createElement("a");
  link.className = "file-link";
  link.href = "#";
  link.textContent = row.filename;
  link.title = row.filename + " — открыть оригинал в Word";
  link.addEventListener("click", (event) => {
    event.preventDefault();
    event.stopPropagation();
    openDocument(row);
  });
  wrap.appendChild(link);
  if (row.has_data) {
    const badge = document.createElement("button");
    badge.type = "button";
    badge.className = "data-badge";
    badge.textContent = "▦";
    badge.title = dataTitle(row);
    badge.addEventListener("click", (event) => {
      event.preventDefault();
      event.stopPropagation();
      openCsv(row);
    });
    wrap.appendChild(badge);
  }
  td.appendChild(wrap);
  return td;
}

function dataTitle(row) {
  const parts = [];
  const kind = [row.doc_type, row.doc_code].filter(Boolean).join(" ");
  if (kind) parts.push(kind);
  parts.push(`изм. ${row.revision ?? "—"}`);
  if (row.revision_date) parts.push(`от ${shortDate(row.revision_date)}`);
  if (row.data_rows) parts.push(`строк ${row.data_rows}`);
  return "Обработанные данные: " + parts.join(", ")
    + ". Открыть книгу (Метаданные, Данные, Ошибки)";
}

function reportTitle(report) {
  const type = report.report_type || "Отчет";
  const merged = report.kit_id == null && (report.source_document_ids || []).length > 1;
  return `Отчет ${type}` + (merged ? " (объединенный)" : "");
}

function reportRow(report) {
  const tr = document.createElement("tr");
  tr.className = "report-row";
  const checkCell = document.createElement("td");
  checkCell.className = "col-check";
  const box = document.createElement("input");
  box.type = "checkbox";
  box.checked = state.selectedReports.has(report.id);
  box.title = "Выбрать отчёт для объединения";
  box.addEventListener("click", (event) => event.stopPropagation());
  box.addEventListener("change", () => {
    if (box.checked) state.selectedReports.add(report.id);
    else state.selectedReports.delete(report.id);
    updateControls();
  });
  checkCell.appendChild(box);
  tr.appendChild(checkCell);

  const td = document.createElement("td");
  td.colSpan = 7;
  const sources = (report.source_document_ids || []).length;
  const link = document.createElement("a");
  link.className = "file-link";
  link.href = "#";
  link.textContent = reportTitle(report);
  link.title = (report.file_path || "файл не записан") + ` — источников ${sources}`;
  link.addEventListener("click", (event) => {
    event.preventDefault();
    event.stopPropagation();
    onOpenReport(report);
  });
  td.appendChild(link);
  const info = document.createElement("span");
  info.className = "report-info";
  info.textContent = ` — ${shortDate(report.created_at) || "без даты"} — источников ${sources}`
    + (report.file_path ? "" : " (файл не записан)");
  td.appendChild(info);
  tr.appendChild(td);

  const actions = document.createElement("td");
  actions.className = "actions-cell";
  const cross = document.createElement("button");
  cross.className = "icon-btn";
  cross.textContent = "✕";
  cross.title = "Удалить отчёт";
  cross.addEventListener("click", (event) => {
    event.stopPropagation();
    onDeleteReport(report);
  });
  actions.appendChild(cross);
  tr.appendChild(actions);
  tr.addEventListener("contextmenu", (event) => {
    event.preventDefault();
    showContextMenu(event.clientX, event.clientY, [
      { label: "Открыть", action: () => onOpenReport(report) },
      { label: "Удалить отчёт", action: () => onDeleteReport(report) },
    ]);
  });
  return tr;
}

function groupRow(label, key, level, files) {
  const open = state.expanded.has(key);
  const chosen = files.filter((r) => state.selected.has(r.id)).length;

  const tr = document.createElement("tr");
  tr.className = "group level-" + level;

  const check = document.createElement("td");
  check.className = "col-check";
  const box = document.createElement("input");
  box.type = "checkbox";
  box.checked = files.length > 0 && chosen === files.length;
  box.indeterminate = chosen > 0 && chosen < files.length;
  box.addEventListener("click", (e) => e.stopPropagation());
  box.addEventListener("change", () => {
    for (const r of files) {
      if (box.checked) state.selected.add(r.id); else state.selected.delete(r.id);
    }
    render();
  });
  check.appendChild(box);
  tr.appendChild(check);

  const td = document.createElement("td");
  td.colSpan = 8;
  td.textContent = `${open ? "▼" : "▶"} ${label}  (${files.length})`;
  td.title = td.textContent;
  tr.appendChild(td);
  tr.addEventListener("click", () => {
    if (state.expanded.has(key)) state.expanded.delete(key); else state.expanded.add(key);
    saveUi();
    render();
  });
  return { tr, open };
}

// Ширина столбцов Статус, Размер, Дата файла — по самому длинному значению (и заголовку).
const FIT_COLUMNS = [["c-status", 22], ["c-size", 0], ["c-mtime", 0]];
let measureCtx = null;

function fitColumns() {
  if (!measureCtx) measureCtx = document.createElement("canvas").getContext("2d");
  const probe = document.querySelector("#grid-body td") || document.querySelector("#grid thead th");
  measureCtx.font = getComputedStyle(probe).font;
  const rows = [...el.body.querySelectorAll("tr:not(.group)")];
  const head = [...document.querySelectorAll("#grid thead th")];
  for (const [cls, extra] of FIT_COLUMNS) {
    const col = document.querySelector("col." + cls);
    const index = [...col.parentNode.children].indexOf(col);
    let widest = measureCtx.measureText(head[index].textContent).width + 18;  // + стрелка сортировки
    for (const tr of rows) {
      const td = tr.children[index];
      if (td) widest = Math.max(widest, measureCtx.measureText(td.textContent).width + extra);
    }
    col.style.width = Math.ceil(widest + 14) + "px";  // + отступы ячейки
  }
}

// Ключи всех видимых узлов дерева: шифр → Изм.N → комплект → подгруппы.
function treeKeys() {
  const keys = [];
  for (const c of buildKitTree(visibleRows())) {
    keys.push(c.key);
    for (const r of c.revisions) {
      keys.push(r.key);
      for (const d of r.dates) {
        // до последнего узла: подгруппы «Документы» и «Отчеты» комплекта
        keys.push(d.key, "kit:docs:" + d.key, "kit:reports:" + d.key);
      }
    }
  }
  return keys;
}

// Раскрыть дерево до последнего узла: кнопка «Развернуть» и ввод в «Фильтр…».
function expandTree() {
  for (const key of treeKeys()) state.expanded.add(key);
}

// Свернуть/развернуть всё дерево: если что-то раскрыто, сворачиваем, иначе раскрываем все узлы.
function toggleTree() {
  const keys = treeKeys();
  if (keys.some((k) => state.expanded.has(k))) {
    for (const k of keys) state.expanded.delete(k);
  } else {
    for (const k of keys) state.expanded.add(k);
  }
  saveUi();
  render();
}

function render() {
  const rows = visibleRows();
  const tb = document.getElementById("btn-toggle-tree");
  if (tb) {
    const any = [...state.expanded].some((k) => k.startsWith("kit:"));
    tb.title = any ? "Свернуть дерево" : "Развернуть дерево";
  }
  el.body.replaceChildren();
  renderKitTree(rows);
  fitColumns();
  el.empty.hidden = rows.length > 0;
  el.empty.textContent = state.hiddenMode
    ? "Скрытых файлов нет."
    : "Файлов пока нет. Нажмите «Поиск» или «Добавить файл».";
  for (const th of document.querySelectorAll("th[data-sort]")) {
    th.classList.toggle("sorted-asc", th.dataset.sort === state.sort.key && state.sort.dir === 1);
    th.classList.toggle("sorted-desc", th.dataset.sort === state.sort.key && state.sort.dir === -1);
  }
  updateControls();
}

function fileRow(row) {
  const tr = document.createElement("tr");
  if (row.db_status === "HIDDEN") tr.classList.add("hidden-file");
  if (row.is_variant) tr.classList.add("variant");
  if (state.selected.has(row.id)) tr.classList.add("selected");

  const check = document.createElement("td");
  check.className = "col-check";
  const box = document.createElement("input");
  box.type = "checkbox";
  box.checked = state.selected.has(row.id);
  box.addEventListener("change", () => toggle(row.id, box.checked));
  check.appendChild(box);
  tr.appendChild(check);

  const codeCell = cell(row.doc_code, "doc_code");
  if (row.kit_problem || row.kit_forced || row.kit_date_note) {
    // Проблема с файлом: штамп не сходится с папкой комплекта, документ принят в комплект
    // вручную или своя дата документа не совпадает с датой комплекта (мода дат папки).
    tr.classList.add("kit-problem");
    codeCell.textContent = (row.doc_code || "") + " ⓘ";
    const reason = row.kit_problem || (row.kit_forced ? "принят в комплект вручную" : "");
    codeCell.title = ["Проблема с файлом: " + reason, row.kit_date_note]
      .filter(Boolean).join(". ");
  }
  tr.appendChild(codeCell);
  const revCell = cell(row.revision, "revision");
  if (row.is_variant) {
    // Та же версия лежит в нескольких файлах: пользователь сам решает, какой нужен.
    revCell.textContent = (row.revision ?? "") + " ⓘ";
    revCell.title = "Та же версия (шифр, изм., дата) есть ещё в файле: "
      + row.variant_files.join(", ")
      + ". Связь ВОР и СО по этой версии неоднозначна — оставьте нужный документ, лишний скройте";
  }
  tr.appendChild(revCell);
  const dateCell = cell(row.revision_date, "revision_date");
  if (row.revision_date && row.revision_date_source === "filename") {
    // дата взята из имени файла (новее даты штампа): пользователь должен это видеть
    dateCell.textContent = row.revision_date + " ⓘ";
    dateCell.title = "Дата взята из имени файла (она новее даты в штампе)";
  } else if (row.revision_date && row.revision_date_source === "modified") {
    dateCell.textContent = row.revision_date + " ⓘ";
    dateCell.title = "Даты нет ни в штампе, ни в имени: взята дата изменения файла";
  }
  tr.appendChild(dateCell);
  tr.appendChild(fileNameCell(row));
  tr.appendChild(cell(row.dir, "path"));
  const status = document.createElement("td");
  status.appendChild(badge(row));
  tr.appendChild(status);
  tr.appendChild(cell(formatSize(row.size), "size"));
  tr.appendChild(cell(formatTime(row.file_mtime), "file_mtime"));
  // Щелчок по имени открывает оригинал, иконка рядом — обработанные данные.
  // Двойной щелчок по остальной строке: обработанные данные, если они есть.
  tr.addEventListener("dblclick", (event) => {
    if (event.target.closest("td.col-check, .file-link, .data-badge")) return;
    if (row.has_data) openCsv(row); else openDocument(row);
  });
  tr.addEventListener("contextmenu", (event) => {
    event.preventDefault();
    showContextMenu(event.clientX, event.clientY, [
      { label: "Открыть документ", action: () => openDocument(row) },
      { label: "Открыть сохранённые данные", action: () => openCsv(row) },
      { label: "Удалить сохранённые данные", action: () => onDeleteDocumentData(row) },
    ]);
  });
  return tr;
}

// В режиме скрытых «Сохранить» возвращает в список файлы со снятой галочкой.
function unchecked() {
  return state.rows.filter((r) => r.db_status === "HIDDEN" && !state.selected.has(r.id));
}

function updateControls() {
  const rows = visibleRows();
  const scope = scopeRows();
  const scopeReportsNow = scopeReports();
  const allSelected = rows.length > 0 && rows.every((r) => state.selected.has(r.id));
  const allItems = scope.length + scopeReportsNow.length > 0
    && scope.every((r) => state.selected.has(r.id))
    && scopeReportsNow.every((report) => state.selectedReports.has(report.id));
  el.chkAll.checked = allSelected;
  // Надпись кнопки отражает действие области: «переключать» — по фактическому выделению.
  const scopeAction = state.selectScope.action;
  el.selectAll.title = scopeAction === "add" ? "Выделить все"
    : scopeAction === "remove" ? "Снять выделение"
      : allItems ? "Снять выделение" : "Выделить все";
  el.count.textContent = String(state.selected.size);
  el.hide.disabled = state.hiddenMode || state.selected.size === 0;
  el.save.disabled = state.hiddenMode
    ? unchecked().length === 0
    : state.selected.size === 0 || state.tasksRunning;
  el.save.title = state.hiddenMode
    ? "Вернуть в список файлы со снятой галочкой"
    : "Сохранить выделенные файлы";
  el.reports.disabled = state.hiddenMode || state.selected.size === 0 || state.tasksRunning;
  el.merge.disabled = state.selectedReports.size === 0 || state.tasksRunning;
  el.merge.title = state.selectedReports.size
    ? `Объединить отчёты: выделено ${state.selectedReports.size}`
    : "Объединить отчеты: выделите строки отчётов в дереве";
  el.showHidden.classList.toggle("active", state.hiddenMode);
  el.showHidden.title = state.hiddenMode ? "Вернуться к списку файлов" : "Показать скрытые файлы";
  el.search.disabled = state.searching;
  el.stop.disabled = !state.searching;
}

function setStatus(text, progress) {
  el.status.textContent = text;
  el.status.title = text;
  el.progress.hidden = progress == null;
  if (progress != null) el.progress.value = progress;
}

function showError(text, title = "Ошибка") {
  $("error-title").textContent = title;
  $("error-text").textContent = text;
  $("error-popup").hidden = false;
}

function confirmDialog(text) {
  return new Promise((resolve) => {
    $("confirm-text").textContent = text;
    $("confirm-popup").hidden = false;
    const done = (answer) => {
      $("confirm-popup").hidden = true;
      $("confirm-yes").onclick = null;
      $("confirm-no").onclick = null;
      resolve(answer);
    };
    $("confirm-yes").onclick = () => done(true);
    $("confirm-no").onclick = () => done(false);
  });
}

// Выбор варианта «Сформировать запросы»: "by_type", "vor_so" или null (отмена).
function toggle(id, on) {
  if (on) state.selected.add(id); else state.selected.delete(id);
  render();
}

// Отчёты видимых комплектов: «Выделить все» отмечает и их. В скрытом режиме
// (возврат файлов в список) отчёты не трогаются.
function visibleReports() {
  if (state.hiddenMode) return [];
  const kitIds = new Set(visibleRows().map((row) => row.kit_id ?? null));
  return state.reports.filter((report) => kitIds.has(report.kit_id ?? null));
}

// Чек-бокс в шапке таблицы: только документы.
function toggleAllDocuments() {
  const rows = visibleRows();
  const allSelected = rows.length > 0 && rows.every((r) => state.selected.has(r.id));
  for (const row of rows) {
    if (allSelected) state.selected.delete(row.id); else state.selected.add(row.id);
  }
  render();
}

// Актуальные комплекты: у каждого шифра — максимальный номер изменения.
// Считается по всем строкам базы: фильтр и скрытый режим актуальность не сужают.
function actualKits() {
  const maxRevision = new Map();
  const byId = new Map();
  for (const row of state.rows) {
    const code = row.kit_code || "";
    const revision = Number(row.kit_revision ?? 0);
    if (row.kit_id != null) byId.set(row.kit_id, { code, revision });
    if (!code) continue;
    const best = maxRevision.get(code);
    if (best == null || revision > best) maxRevision.set(code, revision);
  }
  return { maxRevision, byId };
}

function isActualRow(row, actual) {
  const code = row.kit_code || "";
  // Файл вне структуры комплектов: номер изменения сравнить не с чем.
  if (!code) return true;
  return Number(row.kit_revision ?? 0) === actual.maxRevision.get(code);
}

function isActualReport(report, actual) {
  // Объединённый отчёт не принадлежит одному комплекту (kit_id == null).
  if (report.kit_id == null) return false;
  const kit = actual.byId.get(report.kit_id);
  if (!kit || !kit.code) return false;
  return kit.revision === actual.maxRevision.get(kit.code);
}

// Кнопка «Выделить все»: документы и/или отчёты в области меню (state.selectScope).
// Область — видимые строки: фильтр и скрытый режим учитываются; типы не отмечены — все.
function scopeRows(scope = state.selectScope) {
  if (scope.what === "reports") return [];
  let rows = visibleRows();
  if (scope.actualOnly) {
    const actual = actualKits();
    rows = rows.filter((row) => isActualRow(row, actual));
  }
  return scope.types.size ? rows.filter((row) => scope.types.has(row.doc_type)) : rows;
}

function scopeReports(scope = state.selectScope) {
  if (scope.what === "documents") return [];
  let reports = visibleReports();
  if (scope.actualOnly) {
    const actual = actualKits();
    reports = reports.filter((report) => isActualReport(report, actual));
  }
  return scope.types.size
    ? reports.filter((report) => scope.types.has(report.report_type))
    : reports;
}

function toggleAll() {
  const rows = scopeRows();
  const reports = scopeReports();
  const allSelected = rows.length + reports.length > 0
    && rows.every((r) => state.selected.has(r.id))
    && reports.every((report) => state.selectedReports.has(report.id));
  // «Переключать» — прежнее поведение: всё отмечено в области, значит снимаем.
  const action = state.selectScope.action === "toggle"
    ? (allSelected ? "remove" : "add")
    : state.selectScope.action;
  for (const row of rows) {
    if (action === "remove") state.selected.delete(row.id); else state.selected.add(row.id);
  }
  for (const report of reports) {
    if (action === "remove") state.selectedReports.delete(report.id);
    else state.selectedReports.add(report.id);
  }
  render();
}

// Типы для меню области: типы документов и отчётов, которые есть в списке.
function scopeTypes() {
  const types = [];
  for (const row of state.rows) {
    if (row.doc_type && !types.includes(row.doc_type)) types.push(row.doc_type);
  }
  for (const report of state.reports) {
    const type = report.report_type;
    if (type && !types.includes(type)) types.push(type);
  }
  return types.sort((a, b) => String(a).localeCompare(String(b), "ru"));
}

// Меню области действия: открыть с текущим выбором.
function openSelectScope() {
  const scope = state.selectScope;
  for (const input of document.querySelectorAll("input[name=scope-what]")) {
    input.checked = input.value === scope.what;
  }
  for (const input of document.querySelectorAll("input[name=scope-action]")) {
    input.checked = input.value === scope.action;
  }
  $("chk-scope-actual").checked = scope.actualOnly;
  const list = $("select-scope-types");
  list.replaceChildren();
  for (const type of scopeTypes()) {
    const li = document.createElement("li");
    const label = document.createElement("label");
    label.className = "scope-row";
    const box = document.createElement("input");
    box.type = "checkbox";
    box.value = type;
    box.checked = scope.types.has(type);
    label.append(box, document.createTextNode(String(type)));
    li.appendChild(label);
    list.appendChild(li);
  }
  $("select-scope-popup").hidden = false;
}

// Меню области действия: применить выбор (само выделение ставит кнопка «Выделить все»).
function applySelectScope() {
  const what = document.querySelector("input[name=scope-what]:checked");
  const action = document.querySelector("input[name=scope-action]:checked");
  state.selectScope.what = what ? what.value : "both";
  state.selectScope.action = action ? action.value : "toggle";
  state.selectScope.actualOnly = $("chk-scope-actual").checked;
  const types = new Set();
  for (const box of document.querySelectorAll("#select-scope-types input[type=checkbox]")) {
    if (box.checked) types.add(box.value);
  }
  state.selectScope.types = types;
  $("select-scope-popup").hidden = true;
  updateControls();
}

// ---------- Опрос статуса ----------

function startPolling() {
  if (state.timer) return;
  state.timer = setInterval(poll, POLL_MS);
}

function stopPolling() {
  clearInterval(state.timer);
  state.timer = null;
}

async function poll() {
  // Ответ по сети может идти дольше интервала опроса: не запускаем новый
  // опрос, пока предыдущий не вернулся, иначе вызовы копятся в потоках
  // pywebview и память уходит в MemoryError.
  if (state.pollBusy) return;
  state.pollBusy = true;
  try {
    await pollOnce();
  } catch (e) {
    // Ошибка опроса не должна молча заморить окно: снимаем «занят» и выходим,
    // следующий тик опроса повторит попытку.
  } finally {
    state.pollBusy = false;
  }
}

async function pollOnce() {
  const status = await api().get_status();
  const search = status.search, tasks = status.tasks;
  state.searching = search.running;
  state.tasksRunning = tasks.running;

  if (search.running) {
    setStatus(search.stopping ? "Останавливается..." : `Идет поиск... обработано файлов: ${search.processed_files}`, null);
    el.progress.hidden = false;
    el.progress.removeAttribute("value");
  } else if (tasks.running) {
    setStatus(`Обработка... в очереди: ${tasks.pending}, готово: ${tasks.processed}`, null);
    el.progress.hidden = false;
    el.progress.removeAttribute("value");
  }
  await refresh();

  if (!search.running && !tasks.running && state.reportsAfterSave) {
    const ids = state.reportsAfterSave;
    state.reportsAfterSave = null;
    onBuildReportsFor(ids);
  }

  if (!search.running && !tasks.running) {
    stopPolling();
    const errors = [...(search.errors || []), ...(tasks.errors || [])];
    if (state.stoppedByUser || search.stopped) setStatus("Остановлено пользователем", null);
    else if (errors.length) setStatus(`Готово, ошибок: ${errors.length}`, null);
    else setStatus("Готово", null);
    state.stoppedByUser = false;
    updateControls();
    if (errors.length) showError(errors.join("\n"));
  }
}

// ---------- Действия ----------

async function onSearch() {
  if (!searchDirs().length) {
    openSettings();
    return;
  }
  runSearch();
}

async function runSearch() {
  state.searching = true;
  state.stoppedByUser = false;
  setStatus("Идет поиск...", null);
  updateControls();
  // При выключенном фоновом режиме start_search возвращается после конца поиска,
  // поэтому опрос запускаем отдельно и с небольшой задержкой (поиск должен успеть стартовать).
  setTimeout(startPolling, 300);
  const result = await api().start_search(searchDirs(), "*", el.background.checked);
  if (result.status === "error") {
    state.searching = false;
    setStatus("Готово", null);
    showError(result.message);
    updateControls();
  }
}

async function onStop() {
  state.stoppedByUser = true;
  await api().stop_search();
  setStatus("Останавливается...", null);
}

async function onAdd() {
  const paths = await api().add_files_dialog();
  if (!paths.length) return;
  setStatus("Обработка...", null);
  const result = await api().process_manual_add(paths);
  await refresh();
  if (result.errors && result.errors.length) showError(result.errors.join("\n"));
  setStatus(`Добавлено файлов: ${result.added}`, null);
}

async function onHide() {
  const ids = [...state.selected];
  if (!ids.length) return;
  if (!(await confirmDialog("Скрыть выделенные файлы?"))) return;
  const result = await api().hide_files(ids);
  state.selected.clear();
  await refresh();
  setStatus(`Скрыто файлов: ${result.changed}`, null);
}

function leaveHiddenMode() {
  state.hiddenMode = false;
  state.selected.clear();
}

async function onToggleHidden() {
  if (state.hiddenMode) {
    leaveHiddenMode();
  } else {
    state.hiddenMode = true;
    // Скрытые файлы показываются с установленными галочками.
    state.selected = new Set(state.rows.filter((r) => r.db_status === "HIDDEN").map((r) => r.id));
  }
  render();
}

async function onSave() {
  if (state.hiddenMode) {
    const ids = unchecked().map((r) => r.id);
    if (!ids.length) return;
    const result = await api().restore_files(ids);
    await refresh();
    setStatus(`Возвращено в список: ${result.changed}`, null);
    return;
  }
  const ids = [...state.selected];
  if (!ids.length) return;
  // Форсирование (этап 5): данные и связанные отчёты удаляются — спрашиваем подтверждение.
  const force = state.forceUpdate;
  if (force && !(await confirmDialog(
    "Форсировать обновление данных?\nСохранённые данные выбранных документов и связанные с ними отчёты будут удалены, документы прочитаны заново."))) {
    setStatus("Сохранение отменено", null);
    return;
  }
  // Проверка комплекта: документ не из своего комплекта — «Отмена» или «Принять всё равно».
  const kit = await api().check_kits(ids);
  const conflicts = (kit && kit.conflicts) || [];
  if (conflicts.length) {
    const shown = conflicts.slice(0, 10)
      .map((c) => `• ${c.path}\n   ${c.message}`).join("\n");
    const more = conflicts.length > 10 ? `\n… и ещё ${conflicts.length - 10}` : "";
    const accept = window.confirm(
      `Документы не принадлежат комплекту (${conflicts.length}):\n${shown}${more}\n\n` +
      "ОК — принять всё равно (файлы будут помечены ⓘ), Отмена — не сохранять.");
    if (!accept) {
      setStatus("Сохранение отменено: документы не из комплекта", null);
      return;
    }
  }
  const queued = await api().process_selected(ids, conflicts.map((c) => c.id), force);
  if (queued && queued.queued === 0) {
    setStatus("Выбранные файлы уже сохранены и не изменились", null);
    return;
  }
  state.tasksRunning = true;
  setStatus("Обработка...", null);
  updateControls();
  startPolling();
}

// Диалог решений по заголовкам без роли. Возвращает решения или null при отмене.
function headersDialog(data) {
  return new Promise((resolve) => {
    const list = $("headers-list");
    list.replaceChildren();
    const rows = [];
    for (const item of data.unresolved) {
      const box = document.createElement("div");
      box.className = "header-item";
      const title = document.createElement("div");
      title.className = "header-title";
      title.textContent = `«${item.header}» — в ${item.count} CSV`;
      box.appendChild(title);
      for (const f of item.files) {
        const where = document.createElement("div");
        where.className = "muted";
        where.textContent = `${f.path || f.filename}, колонка ${f.column}`;
        if (f.path) {
          where.style.cursor = "pointer";
          where.title = "Щелчок — открыть файл в Word";
          where.addEventListener("click", async () => {
            const res = await api().open_document(f.path);
            if (res && res.status !== "ok") alert(res.message || "Не удалось открыть файл");
          });
        }
        box.appendChild(where);
      }
      if (item.suspicious) {
        const warn = document.createElement("div");
        warn.className = "header-warn";
        warn.textContent = "Похоже на строку данных, а не шапку: проверьте файл, роль не создавайте.";
        box.appendChild(warn);
      }
      const action = document.createElement("select");
      for (const [value, label] of [["skip", "Пропустить"], ["assign", "Назначить существующей"],
                                    ["new", "Новая роль"], ["ignore", "Игнорировать всегда"]]) {
        action.add(new Option(label, value));
      }
      const role = document.createElement("select");
      const cands = item.candidates.map((c) => c.canonical);
      const labels = new Map(item.candidates.map((c) => [c.canonical, ` (${c.score})`]));
      for (const name of [...cands, ...data.roles.filter((r) => !cands.includes(r))]) {
        role.add(new Option(name + (labels.get(name) || ""), name));
      }
      const newName = document.createElement("input");
      newName.type = "text";
      newName.value = item.header;
      newName.title = "Имя новой роли";
      const sync = () => {
        role.hidden = action.value !== "assign";
        newName.hidden = action.value !== "new";
      };
      action.addEventListener("change", sync);
      sync();
      const line = document.createElement("div");
      line.className = "dict-row";
      line.append(action, role, newName);
      box.appendChild(line);
      list.appendChild(box);
      rows.push({ item, action, role, newName });
    }
    const popup = $("headers-popup");
    const done = (answer) => {
      popup.hidden = true;
      $("headers-apply").onclick = null;
      $("headers-cancel").onclick = null;
      resolve(answer);
    };
    $("headers-apply").onclick = () => done(rows.map((r) => ({
      header: r.item.header,
      action: r.action.value,
      role: r.action.value === "new" ? r.newName.value : r.role.value,
    })));
    $("headers-cancel").onclick = () => done(null);
    popup.hidden = false;
  });
}

// «Сформировать отчеты»: сохранить выделенные документы и собрать отчёты по
// комплектам. Книги не открываются — в дереве у отчёта ссылка (ТЗ п. 1.4).
async function onBuildReports() {
  if (state.tasksRunning) return;
  const ids = [...state.selected];
  if (!ids.length) return;
  if (state.forceUpdate && !(await confirmDialog(
    "Форсировать обновление данных?\nГотовые отчёты по выделенным документам будут пересобраны из данных БД, книги перезаписаны."))) {
    setStatus("Формирование отчётов отменено", null);
    return;
  }
  setStatus("Формирование отчётов: сохранение документов...", null);
  // Тяжёлое перечитывание — только у «Сохранить»; здесь сначала сохраняется несохранённое.
  const result = await api().process_selected(ids);
  if (result.status !== "started") {
    showError(result.message || "Не удалось поставить документы в очередь");
    return;
  }
  state.reportsAfterSave = ids;
  startPolling();
}

async function onBuildReportsFor(ids) {
  if (!ids.length) return;
  setStatus("Проверка заголовков...", null);
  const check = await api().check_headers(ids);
  if (check.status === "ok" && check.unresolved.length) {
    const decisions = await headersDialog(check);
    if (decisions === null) {
      setStatus("Формирование отчётов отменено", null);
      return;
    }
    const applied = await api().apply_header_decisions(decisions);
    if (applied.status !== "ok") showError("Не все решения применены:\n" + applied.errors.join("\n"));
  }
  setStatus(state.forceUpdate
    ? "Пересборка отчётов (книги по комплектам)..."
    : "Формирование отчётов (книги по комплектам)...", null);
  const result = await api().build_reports(ids, state.forceUpdate, state.dropStaleReports);
  if (result.status !== "ok") {
    setStatus("Отчёты не сформированы", null);
    showError(result.message || "Не удалось сформировать отчёты");
    return;
  }
  if (result.reused) {
    setStatus(`Отчёты уже сформированы, пропущено комплектов: ${result.skipped_existing || 0}`, null);
    await refresh();
    return;
  }
  const books = result.books || [];
  const rows = books.reduce((sum, b) => sum + (b.rows || 0), 0);
  setStatus(`Отчёты сформированы: книг ${books.length}, строк ${rows}` +
    (result.skipped_existing ? `, пропущено комплектов ${result.skipped_existing}` : ""), null);

  const notes = ambiguousNotes(books.flatMap((b) => b.ambiguous_versions || []));
  if (notes.length) showError(notes.join("\n\n"));
  await refresh();
}

// Одна версия (шифр, изм., дата) в нескольких файлах одного типа. Файлы не
// выбрасываются: текст объясняет, что это значит для книг этого типа. Каждый
// комплект — один раз (его проверяют книги КЖ и КЖ-ПОМ).
const AMBIGUOUS_TEXT = {
  "КЖ": "В комплекте несколько кабельных журналов с одним шифром, номером и датой изменения. " +
    "Файлы не отбрасываются: все журналы идут в книги КЖ, КЖ+СО и КЖ-ПОМ, их строки " +
    "складываются, а на листе «Сводная» книги КЖ у каждого журнала свой уровень. " +
    "Для журналов разных частей (магистральный, абонентский) так и должно быть. " +
    "Если какой-то файл — лишняя копия, уберите его, иначе его длины посчитаются дважды.",
};
const AMBIGUOUS_DEFAULT =
  "Одна версия документа (шифр, номер и дата изменения) найдена в нескольких файлах. " +
  "Файлы не отбрасываются: все идут в книги своего типа и в ВОР+СО. Но связь ВОР и СО " +
  "неоднозначна: ссылка ВОР на пункт СО находит этот пункт в каждом файле СО этой версии, " +
  "а при нескольких файлах ВОР объём пункта СО делится между строками всех этих файлов. " +
  "Проверьте книгу ВОР+СО или оставьте один файл: выберите в таблице нужный или уберите лишний.";

function ambiguousNotes(items) {
  const byType = new Map();
  const seen = new Set();
  for (const a of items) {
    const ids = a.files.map((f) => f.id).sort((x, y) => x - y).join(",");
    const key = [a.doc_type || "", a.doc_code, a.revision, a.revision_date, ids].join("|");
    if (seen.has(key)) continue;
    seen.add(key);
    const type = a.doc_type || "";
    if (!byType.has(type)) byType.set(type, []);
    byType.get(type).push(a);
  }
  return [...byType].map(([type, list]) =>
    (AMBIGUOUS_TEXT[type] || (type ? `${type}: ` : "") + AMBIGUOUS_DEFAULT) + "\n" +
    list.map((a) => `${a.doc_code}, изм. ${a.revision || "—"}, ${a.revision_date || "без даты"}:\n  ` +
      a.files.map((f) => f.filename).join("\n  ")).join("\n"));
}

// «Объединить отчеты»: выделенные отчёты разных комплектов и типов; алгоритм сам
// группирует их по типам и делает книгу на каждый тип (ТЗ §7).
async function onMergeReports() {
  const ids = [...state.selectedReports];
  if (!ids.length) {
    setStatus("Выделите строки отчётов в дереве", null);
    return;
  }
  setStatus("Объединение отчётов...", null);
  const result = await api().merge_reports(ids);
  if (result.status !== "ok") {
    setStatus("Отчёты не объединены", null);
    showError(result.message || "Не удалось объединить отчёты");
    return;
  }
  const books = result.books || [];
  setStatus("Объединено: книг " + books.length + " — " + books.map((b) => b.path).join(", "), null);
}

// Встроенный просмотр (настройка): doc/docx/xlsx идут в своё окно, остальное — как раньше.
const VIEWER_EXTENSIONS = /\.(doc|docx|xlsx)$/i;
function viewerPath(path) {
  return state.useViewer && VIEWER_EXTENSIONS.test(String(path || ""));
}

async function openDocument(row) {
  if (!row.path) {
    setStatus("У файла нет пути", null);
    return;
  }
  const useViewer = viewerPath(row.path);
  const result = useViewer
    ? await api().open_viewer(row.path)
    : await api().open_document(row.path);
  if (result.status === "ok") return;
  // Старый .doc без Word посмотреть нечем — открываем как раньше.
  if (result.fallback) {
    const opened = await api().open_document(row.path);
    if (opened.status !== "ok") showError(opened.message || "Не удалось открыть документ");
    return;
  }
  showError(result.message || "Не удалось открыть документ");
}

async function openCsv(row) {
  if (!row.has_data) {
    setStatus("У файла нет сохранённых данных", null);
    return;
  }
  // Встроенный просмотр: книга собирается без Excel, окно показывает её само.
  const useViewer = state.useViewer;
  const result = await api().open_document_data(row.id, useViewer);
  if (result.status !== "ok") {
    showError(result.message || "Не удалось открыть сохранённые данные");
    return;
  }
  if (!useViewer) return;
  const shown = await api().open_viewer(result.path);
  if (shown.status !== "ok") showError(shown.message || "Не удалось открыть книгу в просмотре");
}

async function onExit() {
  await api().exit_app();
}

async function onClearDb() {
  const ok = await confirmDialog(
    "Очистить базу данных?\nВсе записи о файлах, сохранённые данные документов и отчёты будут удалены. Действие необратимо.");
  if (!ok) return;
  const result = await api().clear_database();
  if (result.status !== "ok") {
    showError(result.message || "Не удалось очистить базу данных");
    return;
  }
  $("settings-popup").hidden = true;
  state.selected.clear();
  state.hiddenMode = false;
  await refresh();
  setStatus(`База очищена: записей ${result.records}`, null);
}

// ---------- Комплекты поиска и типы документов (настройки) ----------

async function loadSettings() {
  let settings = null;
  try { settings = await api().get_settings(); } catch (e) { settings = null; }
  settings = settings || {};
  state.root = typeof settings.root === "string" ? settings.root : "";
  state.kits = Array.isArray(settings.kits) ? settings.kits.filter(Boolean) : [];
  if (Array.isArray(settings.known_types)) state.knownTypes = settings.known_types;
  state.hideUnknown = settings.hide_unknown === true;
  $("chk-hide-unknown").checked = state.hideUnknown;
  state.typeAliases = settings.type_aliases && typeof settings.type_aliases === "object" ? settings.type_aliases : {};
  state.searchByType = settings.search_by_type === true;
  $("chk-search-by-type").checked = state.searchByType;
  state.folderFilters = Array.isArray(settings.folder_filters) ? settings.folder_filters : [];
  if (typeof settings.background_mode === "boolean") el.background.checked = settings.background_mode;
  state.interval = Number(settings.interval_minutes) || 60;
  $("input-interval").value = state.interval;
  state.forceUpdate = settings.force_update === true;
  $("chk-force").checked = state.forceUpdate;
  state.dropStaleReports = settings.drop_stale_reports === true;
  $("chk-drop-stale").checked = state.dropStaleReports;
  state.useViewer = settings.use_viewer === true;
  $("chk-use-viewer").checked = state.useViewer;
  $("chk-use-ai").checked = settings.use_ai === true;
  showAiKeyState(settings);
  applyUi(settings.ui);
  if (state.root) await loadSubfolders();
}

function showAiKeyState(s) {
  $("ai-key-state").textContent = s.ai_key_from_env ? "Ключ взят из переменной окружения ASK_API_KEY."
    : s.ai_key_set ? `Ключ сохранён (в ${s.state_path || "state.json"}).` : "Ключ не задан: AI работать не будет.";
}

async function saveAiSettings(withKey) {
  const patch = { use_ai: $("chk-use-ai").checked };
  const key = $("input-ai-key").value.trim();
  if (withKey && key) patch.ai_api_key = key;
  try {
    const saved = await api().save_settings(patch);
    if (withKey && key) $("input-ai-key").value = "";
    showAiKeyState(saved);
  } catch (e) {
    showError(`Не удалось сохранить настройки AI: ${e}`);
  }
}

async function persistSettings() {
  const minutes = Math.max(1, Math.min(1440, parseInt($("input-interval").value, 10) || state.interval || 60));
  state.interval = minutes;
  try {
    await api().save_settings({
      root: state.root,
      kits: state.kits,
      directories: searchDirs(),
      known_types: state.knownTypes,
      hide_unknown: state.hideUnknown,
      type_aliases: state.typeAliases,
      search_by_type: state.searchByType,
      folder_filters: state.folderFilters || [],
      background_mode: el.background.checked,
      interval_minutes: minutes,
      force_update: $("chk-force").checked,
      drop_stale_reports: $("chk-drop-stale").checked,
      use_viewer: $("chk-use-viewer").checked,
    });
  } catch (e) {
    showError(`Не удалось сохранить настройки: ${e}`);
  }
}

async function onForceUpdateChange() {
  state.forceUpdate = $("chk-force").checked;
  updateControls();
  await persistSettings();
}

// Автоочистка устаревших отчётов: действует при следующей сборке отчётов.
async function onDropStaleChange() {
  state.dropStaleReports = $("chk-drop-stale").checked;
  await persistSettings();
}

// Встроенный просмотр: действует сразу, без закрытия настроек.
async function onUseViewerChange() {
  state.useViewer = $("chk-use-viewer").checked;
  await persistSettings();
}

async function loadSubfolders() {
  const result = await api().list_subfolders(state.root);
  state.subfolders = result.status === "ok" ? result.folders : [];
  if (result.status !== "ok") showError(result.message || "Не удалось прочитать корневую папку");
  // Выбранные комплекты, которых больше нет в корне, отбрасываем.
  state.kits = state.kits.filter((k) => state.subfolders.includes(k));
}

// Фоновый поиск: при включённом режиме и хотя бы одной папке ищем сразу и затем каждые N минут.
function scheduleBackground() {
  if (state.bgTimer) clearInterval(state.bgTimer);
  state.bgTimer = null;
  if (!el.background.checked || !searchDirs().length) return;
  state.bgTimer = setInterval(backgroundTick, state.interval * 60000);
}

function backgroundTick() {
  if (!el.background.checked || !searchDirs().length) return;
  if (state.searching || state.tasksRunning) return;
  runSearch();
}

async function onSettingsChanged(runNow) {
  await persistSettings();
  $("input-interval").value = state.interval;
  scheduleBackground();
  if (runNow) backgroundTick();
}

function saveKits() {
  renderKits();
  onSettingsChanged(true);
}

function renderKits() {
  const dirs = searchDirs().length;
  el.settings.title = dirs
    ? `Настройки (комплектов для поиска: ${dirs})`
    : "Настройки (комплекты для поиска не выбраны)";
  $("root-path").textContent = state.root || "Корневая папка не задана";
  $("root-path").title = state.root;
  const list = $("kits-list");
  list.replaceChildren();
  for (const name of state.subfolders) {
    const li = document.createElement("li");
    const label = document.createElement("label");
    const box = document.createElement("input");
    box.type = "checkbox";
    box.checked = state.kits.includes(name);
    box.addEventListener("change", () => {
      state.kits = box.checked
        ? [...state.kits, name]
        : state.kits.filter((k) => k !== name);
      saveKits();
    });
    label.append(box, " " + name);
    label.title = name;
    li.appendChild(label);
    list.appendChild(li);
  }
  const all = $("kits-all");
  all.disabled = !state.subfolders.length;
  all.checked = state.subfolders.length > 0 && state.subfolders.every((n) => state.kits.includes(n));
  all.onchange = () => {
    state.kits = all.checked ? [...state.subfolders] : [];
    saveKits();
  };
  $("kits-empty").hidden = state.subfolders.length > 0;
  $("kits-empty").textContent = state.root ? "В корневой папке нет вложенных папок." : "Выберите корневую папку.";
}

function openSettings() {
  renderKits();
  $("settings-popup").hidden = false;
}

// Подокна меню настроек: комплекты поиска и обновление/AI/просмотр.
function openKits() {
  renderKits();
  $("kits-popup").hidden = false;
}

function openOptions() {
  $("options-popup").hidden = false;
}

async function onChooseRoot() {
  const folder = await api().choose_folder();
  if (!folder || folder === state.root) return;
  state.root = folder;
  state.kits = [];
  await loadSubfolders();
  saveKits();
}

// ---------- Известные типы документов ----------

const types = { selected: null, alias: null, scanning: false };

function renderTypes() {
  const known = $("types-known");
  known.replaceChildren();
  if (!state.knownTypes.includes(types.selected)) types.selected = null;
  for (const name of state.knownTypes) {
    const count = (state.typeAliases[name] || []).length;
    known.appendChild(dictItem(count ? `${name} (${count})` : name, name === types.selected, () => {
      types.selected = name;
      types.alias = null;
      $("types-name").value = name;
      $("types-alias-name").value = "";
      renderTypes();
    }));
  }
  $("types-selected").textContent = types.selected ? `Алиасы: ${types.selected}` : "Алиасы";
  const aliasList = $("types-alias");
  aliasList.replaceChildren();
  const aliases = types.selected ? state.typeAliases[types.selected] || [] : [];
  if (!aliases.includes(types.alias)) types.alias = null;
  for (const alias of aliases) {
    aliasList.appendChild(dictItem(alias, alias === types.alias, () => {
      types.alias = alias;
      $("types-alias-name").value = alias;
      renderTypes();
    }));
  }
  const found = $("types-found");
  found.replaceChildren();
  if (types.scanning) {
    const note = document.createElement("li");
    note.className = "muted";
    note.textContent = "Сканирование типов…";
    found.appendChild(note);
  }
  // Типы считает бэкенд по всем документам в папках поиска (и по отсеянным
  // фильтром по типу). Строки из базы добавляются, если скан их не увидел.
  const counts = new Map(Object.entries(state.docTypes || {}));
  for (const row of state.rows) {
    if (!row.doc_type || counts.has(row.doc_type)) continue;
    counts.set(row.doc_type, state.rows.filter((r) => r.doc_type === row.doc_type).length);
  }
  const inDb = [...counts.keys()]
    .filter((t) => !state.knownTypes.includes(t)).sort((a, b) => a.localeCompare(b, "ru"));
  for (const name of inDb) {
    found.appendChild(dictItem(`${name} (${counts.get(name)})`, false, () => typesChange([...state.knownTypes, name])));
  }
}

function typesChange(list) {
  state.knownTypes = [...new Set(list)];
  persistSettings();
  renderTypes();
  render();
}

function onTypeAdd() {
  const name = dictValue("types-name").toUpperCase();
  if (!name) return;
  types.selected = name;
  typesChange([...state.knownTypes, name]);
}

function onTypeRename() {
  const name = dictValue("types-name").toUpperCase();
  if (!types.selected || !name) return showError("Выберите тип в списке и введите новое имя в поле.");
  const old = types.selected;
  types.selected = name;
  if (old !== name && state.typeAliases[old]) {
    state.typeAliases[name] = [...new Set([...(state.typeAliases[name] || []), ...state.typeAliases[old]])];
    delete state.typeAliases[old];
  }
  typesChange(state.knownTypes.map((t) => (t === old ? name : t)));
}

function aliasChange(list) {
  if (!types.selected) return;
  if (list.length) state.typeAliases[types.selected] = list;
  else delete state.typeAliases[types.selected];
  persistSettings();
  renderTypes();
}

function onTypeAliasAdd() {
  const text = dictValue("types-alias-name");
  if (!types.selected) return showError("Сначала выберите известный тип в списке.");
  if (!text) return;
  const list = state.typeAliases[types.selected] || [];
  if (list.some((a) => a.toLowerCase() === text.toLowerCase())) return;
  types.alias = text;
  aliasChange([...list, text]);
}

function onTypeAliasRename() {
  const text = dictValue("types-alias-name");
  if (!types.alias || !text) return showError("Выберите алиас в списке и введите новое написание в поле.");
  const old = types.alias;
  types.alias = text;
  aliasChange([...new Set((state.typeAliases[types.selected] || []).map((a) => (a === old ? text : a)))]);
}

function onTypeAliasDelete() {
  if (!types.alias) return;
  const old = types.alias;
  types.alias = null;
  $("types-alias-name").value = "";
  aliasChange((state.typeAliases[types.selected] || []).filter((a) => a !== old));
}

function onSearchByType() {
  state.searchByType = $("chk-search-by-type").checked;
  persistSettings();
}

function onTypeDelete() {
  if (!types.selected) return;
  const old = types.selected;
  types.selected = null;
  types.alias = null;
  $("types-name").value = "";
  delete state.typeAliases[old];
  typesChange(state.knownTypes.filter((t) => t !== old));
}

function onHideUnknown() {
  state.hideUnknown = $("chk-hide-unknown").checked;
  if (state.hideUnknown) {
    const visible = new Set(visibleRows().map((r) => r.id));
    for (const id of [...state.selected]) if (!visible.has(id)) state.selected.delete(id);
  }
  persistSettings();
  render();
}

async function openTypes() {
  $("types-name").value = "";
  types.selected = null;
  // Список типов считается по документам на диске: открываем окно сразу,
  // пока идёт подсчёт, показываем прошлый список и пометку «Сканирование типов…».
  types.scanning = true;
  renderTypes();
  $("types-popup").hidden = false;
  try {
    const result = await api().scan_doc_types();
    if (result && result.types) state.docTypes = result.types;
  } catch (e) {
    showError(`Не удалось получить типы документов: ${e}`);
  } finally {
    types.scanning = false;
    renderTypes();
  }
}

// ---------- Фильтр папок поиска ----------

const folders = { selected: null };

function renderFolders() {
  const list = $("folders-list");
  list.replaceChildren();
  const items = state.folderFilters || [];
  if (!items.includes(folders.selected)) folders.selected = null;
  for (const text of items) {
    list.appendChild(dictItem(text, text === folders.selected, () => {
      folders.selected = text;
      $("folders-name").value = text;
      renderFolders();
    }));
  }
}

function foldersChange(list) {
  state.folderFilters = [...new Set(list)];
  persistSettings();
  renderFolders();
}

function onFolderAdd() {
  const text = dictValue("folders-name");
  if (!text) return;
  const items = state.folderFilters || [];
  if (items.some((t) => t.toLowerCase() === text.toLowerCase())) return;
  folders.selected = text;
  foldersChange([...items, text]);
}

function onFolderRename() {
  const text = dictValue("folders-name");
  if (!folders.selected || !text) return showError("Выберите подстроку в списке и введите новое написание в поле.");
  const old = folders.selected;
  folders.selected = text;
  foldersChange((state.folderFilters || []).map((t) => (t === old ? text : t)));
}

function onFolderDelete() {
  if (!folders.selected) return;
  const old = folders.selected;
  folders.selected = null;
  $("folders-name").value = "";
  foldersChange((state.folderFilters || []).filter((t) => t !== old));
}

function openFolders() {
  $("folders-name").value = "";
  folders.selected = null;
  renderFolders();
  $("folders-popup").hidden = false;
}

// ---------- Справочник заголовков ----------

const dict = { data: null, selected: null, alias: null, ignored: null, type: null };

// Наборы ролей по типам приходят с бэкенда (`header_roles.role_type_sets`).
// `dict.type === null` — «Все»; иначе тип документа, «Пользовательские» или «Без типа».
const DICT_USER = "user";
const DICT_NONE = "none";

function dictSets() {
  return (dict.data && dict.data.type_sets) || [];
}

function dictRoleTypes(name) {
  return dictSets().filter((group) => group.roles.includes(name)).map((group) => group.doc_type);
}

function dictTypeMatch(item) {
  const type = dict.type;
  if (!type) return true;
  if (type === DICT_USER) return Boolean(item.user_created);
  if (type === DICT_NONE) return !item.user_created && !dictRoleTypes(item.name).length;
  return dictRoleTypes(item.name).includes(type);
}

function dictItem(text, selected, onClick) {
  const li = document.createElement("li");
  li.textContent = text;
  if (selected) li.className = "selected";
  li.addEventListener("click", onClick);
  return li;
}

function renderDictionary() {
  const data = dict.data;
  const sets = dictSets();
  const types = $("dict-types");
  types.replaceChildren();
  const userCount = data.canonical.filter((c) => c.user_created).length;
  const noneCount = data.canonical.filter(
    (c) => !c.user_created && !dictRoleTypes(c.name).length).length;
  const buckets = [
    { key: null, label: `Все (${data.canonical.length})` },
    ...sets.map((group) => ({
      key: group.doc_type,
      label: `${group.doc_type} (${data.canonical.filter((c) => group.roles.includes(c.name)).length})`,
    })),
    { key: DICT_USER, label: `Пользовательские (${userCount})` },
    { key: DICT_NONE, label: `Без типа (${noneCount})` },
  ];
  for (const bucket of buckets) {
    types.appendChild(dictItem(bucket.label, bucket.key === dict.type, () => {
      dict.type = bucket.key;
      renderDictionary();
    }));
  }
  const visible = data.canonical.filter(dictTypeMatch);
  $("dict-canon-head").textContent = "Канонические имена"
    + (dict.type ? ` (${visible.length} из ${data.canonical.length})` : "");
  if (!visible.some((c) => c.name === dict.selected)) {
    dict.selected = visible.length ? visible[0].name : null;
    dict.alias = null;
    $("dict-canon-name").value = dict.selected || "";
    $("dict-alias-name").value = "";
  }
  const canon = $("dict-canon");
  canon.replaceChildren();
  for (const c of visible) {
    const text = `${c.name} (${c.synonyms.length})` + (c.user_created ? " *" : "");
    canon.appendChild(dictItem(text, c.name === dict.selected, () => {
      dict.selected = c.name;
      dict.alias = null;
      $("dict-canon-name").value = c.name;
      $("dict-alias-name").value = "";
      renderDictionary();
    }));
  }
  const current = data.canonical.find((c) => c.name === dict.selected);
  $("dict-selected").textContent = current ? `Синонимы: ${current.name}` : "Синонимы";
  const alias = $("dict-alias");
  alias.replaceChildren();
  const keys = current ? current.synonyms : [];
  if (!keys.includes(dict.alias)) dict.alias = null;
  for (const key of keys) {
    const label = (current.labels && current.labels[key]) || key;
    alias.appendChild(dictItem(label, key === dict.alias, () => {
      dict.alias = key;
      $("dict-alias-name").value = label;
      renderDictionary();
    }));
  }
  const ignored = $("dict-ignored");
  ignored.replaceChildren();
  if (!data.ignored.some((i) => i.key === dict.ignored)) dict.ignored = null;
  for (const item of data.ignored) {
    ignored.appendChild(dictItem(item.raw, item.key === dict.ignored, () => {
      dict.ignored = item.key;
      $("dict-ignored-name").value = item.raw;
      renderDictionary();
    }));
  }
}

async function dictEdit(op, args) {
  const result = await api().edit_dictionary(op, args);
  if (result.status !== "ok") {
    showError(result.message || "Не удалось изменить справочник");
    return false;
  }
  dict.data = result;
  renderDictionary();
  return true;
}

async function openDictionary() {
  const result = await api().get_dictionary();
  if (result.status !== "ok") {
    showError(result.message || "Не удалось прочитать справочник");
    return;
  }
  dict.data = result;
  renderDictionary();
  $("dict-popup").hidden = false;
}

function dictValue(id) {
  return $(id).value.trim();
}

// Имена
async function onCanonAdd() {
  const name = dictValue("dict-canon-name");
  if (name && await dictEdit("add_canonical", { name })) {
    dict.selected = name;
    // Новая роль заведена пользователем: показываем её в своей группе, иначе
    // при фильтре по типу она сразу пропала бы из списка.
    dict.type = DICT_USER;
    renderDictionary();
  }
}

async function onCanonRename() {
  const name = dictValue("dict-canon-name");
  if (!dict.selected || !name) return showError("Выберите имя в списке и введите новое в поле.");
  if (await dictEdit("rename_canonical", { old: dict.selected, new: name })) {
    dict.selected = name;
    renderDictionary();
  }
}

async function onCanonDelete() {
  if (!dict.selected) return;
  if (!(await confirmDialog(`Удалить имя «${dict.selected}» и все его синонимы?`))) return;
  if (await dictEdit("delete_canonical", { name: dict.selected })) $("dict-canon-name").value = "";
}

// Синонимы
async function onAliasAdd() {
  const text = dictValue("dict-alias-name");
  if (!dict.selected || !text) return;
  await dictEdit("add_alias", { canonical: dict.selected, text });
}

async function onAliasRename() {
  const text = dictValue("dict-alias-name");
  if (!dict.alias || !text) return showError("Выберите синоним в списке и введите новое написание в поле.");
  await dictEdit("rename_alias", { key: dict.alias, canonical: dict.selected, text });
}

async function onAliasDelete() {
  if (!dict.alias) return;
  if (await dictEdit("remove_alias", { key: dict.alias })) {
    dict.alias = null;
    $("dict-alias-name").value = "";
  }
}

// Игнорируемые заголовки
async function onIgnoredAdd() {
  const text = dictValue("dict-ignored-name");
  if (text) await dictEdit("ignore", { text });
}

async function onIgnoredRename() {
  const text = dictValue("dict-ignored-name");
  if (!dict.ignored || !text) return showError("Выберите заголовок в списке и введите новое написание в поле.");
  await dictEdit("rename_ignored", { key: dict.ignored, text });
}

async function onIgnoredDelete() {
  if (!dict.ignored) return;
  if (await dictEdit("unignore", { key: dict.ignored })) {
    dict.ignored = null;
    $("dict-ignored-name").value = "";
  }
}

// ---------- Роли столбцов по типам документов ----------

// Неопределённые столбцы берутся из сохранённых данных документов (бэкенд),
// назначение делает справочник: отдельного хранилища у окна нет.
const roles = { data: null, type: null, item: null };

function rolesGroup() {
  const data = roles.data || [];
  return data.find((group) => group.doc_type === roles.type) || data[0] || null;
}

function rolesItem() {
  const group = rolesGroup();
  return group ? group.unresolved.find((item) => item.header === roles.item) || null : null;
}

function renderRoles() {
  const data = roles.data || [];
  const types = $("roles-types");
  types.replaceChildren();
  for (const group of data) {
    const label = `${group.doc_type} (${group.unresolved.length})`;
    types.appendChild(dictItem(label, group.doc_type === roles.type, () => {
      roles.type = group.doc_type;
      roles.item = null;
      renderRoles();
    }));
  }
  const group = rolesGroup();
  roles.type = group ? group.doc_type : null;
  $("roles-selected").textContent = group
    ? `Столбцы без роли: ${group.doc_type}` + (group.unresolved.length ? "" : " — нет")
    : "Столбцы без роли";
  const list = $("roles-list");
  list.replaceChildren();
  if (group && !group.unresolved.some((item) => item.header === roles.item)) roles.item = null;
  for (const item of group ? group.unresolved : []) {
    list.appendChild(dictItem(`${item.header} — файлов: ${item.count}`, item.header === roles.item, () => {
      roles.item = item.header;
      renderRoles();
    }));
  }
  renderRoleTarget(group);
  renderRolesDropped(group);
  renderRolesBook(group);
}

// Отброшенные при разборе столбцы — только для справки: вернуть их в данные окно
// не может, это правило парсера (видно в отчёте по документу и на листе «Ошибки»).
function renderRolesDropped(group) {
  const list = $("roles-dropped");
  const show = $("roles-show-dropped").checked;
  list.hidden = !show;
  list.replaceChildren();
  if (!show || !group) return;
  const items = group.dropped || [];
  for (const item of items) {
    list.appendChild(dictItem(`${item.header} — ${item.reason} (файлов: ${item.count})`, false, () => {}));
  }
  if (!items.length) list.appendChild(dictItem("Отброшенных столбцов нет", false, () => {}));
}

// Состав книги: роли «в книгу» / «только в БД». Меняется только у книг Python-сборки.
function renderRolesBook(group) {
  const list = $("roles-book");
  list.replaceChildren();
  const note = $("roles-book-note");
  if (!group) {
    note.textContent = "";
    return;
  }
  if (!group.book_supported) {
    note.textContent = "Состав книги этого типа задаёт модель отчёта — правило недоступно.";
    return;
  }
  const book = group.book || [];
  const ordered = [...book, ...group.roles.filter((role) => !book.includes(role))];
  for (const role of ordered) {
    const li = document.createElement("li");
    const name = document.createElement("span");
    name.textContent = role;
    const select = document.createElement("select");
    for (const [value, label] of [["book", "в книгу"], ["db", "только в БД"]]) {
      select.add(new Option(label, value));
    }
    select.value = book.includes(role) ? "book" : "db";
    select.addEventListener("change", () => onColumnRule(role, select.value));
    li.append(name, select);
    list.appendChild(li);
  }
  note.textContent = `Колонок в книге: ${book.length}. Смена состава удаляет готовые отчёты этого типа — они пересоберутся при следующем «Сформировать отчеты».`;
}

async function onColumnRule(role, action) {
  const group = rolesGroup();
  if (!group) return;
  const result = await api().edit_column_rule(group.doc_type, role, action);
  if (result.status !== "ok") {
    showError(result.message || "Не удалось изменить состав книги");
    renderRolesBook(group);
    return;
  }
  roles.data = result.types || [];
  renderRoles();
  if (result.removed_reports) {
    setStatus(`Состав книги изменён, готовых отчётов удалено: ${result.removed_reports}`, null);
  }
}

// Список ролей: подсказки справочника сверху, остальные роли типа — ниже.
function renderRoleTarget(group) {
  const select = $("roles-target");
  select.replaceChildren();
  if (!group) return;
  const candidates = (rolesItem() && rolesItem().candidates) || [];
  const labels = new Map(candidates.map((c) => [c.canonical, ` (${c.score})`]));
  for (const name of candidates.map((c) => c.canonical)) {
    select.add(new Option(name + labels.get(name), name));
  }
  for (const name of group.roles.filter((role) => !labels.has(role))) {
    select.add(new Option(name, name));
  }
}

async function reloadRoles() {
  const result = await api().get_header_roles();
  if (result.status !== "ok") {
    showError(result.message || "Не удалось прочитать роли столбцов");
    return false;
  }
  roles.data = result.types || [];
  renderRoles();
  return true;
}

async function openRoles() {
  roles.type = null;
  roles.item = null;
  $("roles-new-name").value = "";
  if (!(await reloadRoles())) return;
  $("roles-popup").hidden = false;
}

async function roleEdit(op, args) {
  const result = await api().edit_dictionary(op, args);
  if (result.status !== "ok") {
    showError(result.message || "Не удалось изменить справочник");
    return false;
  }
  return true;
}

async function onRoleAssign() {
  const item = rolesItem();
  if (!item) return showError("Выберите столбец в списке.");
  const role = $("roles-target").value;
  if (!role) return showError("Выберите роль.");
  if (await roleEdit("add_alias", { canonical: role, text: item.header })) await reloadRoles();
}

async function onRoleIgnore() {
  const item = rolesItem();
  if (!item) return showError("Выберите столбец в списке.");
  if (await roleEdit("ignore", { text: item.header })) await reloadRoles();
}

async function onRoleNew() {
  const item = rolesItem();
  if (!item) return showError("Выберите столбец в списке.");
  const name = $("roles-new-name").value.trim() || item.header;
  if (!(await roleEdit("add_canonical", { name }))) return;
  if (await roleEdit("add_alias", { canonical: name, text: item.header })) {
    $("roles-new-name").value = "";
    await reloadRoles();
  }
}

// ---------- Справочник помещений ----------

const ref = { data: null, building: null, floor: null, room: null };

function refUse(item) {
  const parts = [];
  if (item.children) parts.push(item.children);
  if (item.external && item.external.length) parts.push(item.external.join("; "));
  return parts.length ? ` (${parts.join("; ")})` : "";
}

function refItem(text, sub, selected, onClick) {
  const li = dictItem("", selected, onClick);
  const main = document.createElement("span");
  main.textContent = text;
  li.appendChild(main);
  if (sub) {
    const s = document.createElement("span");
    s.className = "ref-sub";
    s.textContent = sub;
    li.appendChild(s);
  }
  return li;
}

function refAreaText(area) {
  return area == null ? "" : `${String(area).replace(".", ",")} м²`;
}

function renderReference() {
  const d = ref.data;
  if (!d.buildings.some((b) => b.id === ref.building)) ref.building = d.buildings.length ? d.buildings[0].id : null;
  const floors = d.floors.filter((f) => f.building_id === ref.building);
  if (!floors.some((f) => f.id === ref.floor)) ref.floor = floors.length ? floors[0].id : null;
  const rooms = d.rooms.filter((r) => r.floor_id === ref.floor);
  if (!rooms.some((r) => r.id === ref.room)) ref.room = null;

  const bl = $("ref-buildings");
  bl.replaceChildren();
  const fq = (id) => ($(id).value || "").trim().toLowerCase();
  const match = (id, text) => !fq(id) || text.toLowerCase().includes(fq(id));
  for (const b of d.buildings) {
    const t = b.full ? `${b.code} - ${b.full}` : b.code;
    if (b.id !== ref.building && !match("ref-filter-buildings", t)) continue;
    bl.appendChild(refItem(t, "", b.id === ref.building, () => {
      ref.building = b.id; ref.floor = null; ref.room = null;
      refFillBuilding(); renderReference();
    }));
  }
  const fl = $("ref-floors");
  fl.replaceChildren();
  for (const f of floors) {
    const t = `${f.code} - ${f.name}`;
    if (f.id !== ref.floor && !match("ref-filter-floors", t)) continue;
    fl.appendChild(refItem(t, "",
      f.id === ref.floor, () => {
        ref.floor = f.id; ref.room = null;
        refFillFloor(); renderReference();
      }));
  }
  const rl = $("ref-rooms");
  rl.replaceChildren();
  for (const r of rooms) {
    const t = `${r.code} - ${r.name}`;
    if (r.id !== ref.room && !match("ref-filter-rooms", t)) continue;
    rl.appendChild(refItem(t, "", r.id === ref.room, () => {
      ref.room = r.id;
      refFillRoom(); renderReference();
    }));
  }
  const b = d.buildings.find((x) => x.id === ref.building);
  const f = d.floors.find((x) => x.id === ref.floor);
  $("ref-floors-head").textContent = b ? `Этажи: ${b.code}` : "Этажи";
  $("ref-rooms-head").textContent = f && b ? `Помещения: ${b.code} / ${f.code}` : "Помещения";
}

function refFillBuilding() {
  const b = ref.data.buildings.find((x) => x.id === ref.building);
  $("ref-b-code").value = b ? b.code : "";
  $("ref-b-full").value = b ? b.full : "";
  const f = ref.data.floors.find((x) => x.building_id === ref.building);
  ref.floor = f ? f.id : null;
  refFillFloor();
}

function refFillFloor() {
  const f = ref.data.floors.find((x) => x.id === ref.floor);
  $("ref-f-code").value = f ? f.code : "";
  $("ref-f-name").value = f ? f.name : "";
  $("ref-f-ground").value = f ? f.ground : "";
  ref.room = null;
  refFillRoom();
}

function refFillRoom() {
  const r = ref.data.rooms.find((x) => x.id === ref.room);
  $("ref-r-code").value = r ? r.code : "";
  $("ref-r-name").value = r ? r.name : "";
  $("ref-r-ground").value = r ? r.ground : "";
  $("ref-r-area").value = r && r.area != null ? refAreaText(r.area) : "";
}

async function refEdit(op, args) {
  const result = await api().edit_reference(op, args);
  if (result.status !== "ok") {
    showError(result.message || "Не удалось изменить справочник");
    return false;
  }
  ref.data = result;
  return true;
}

async function openReference() {
  const result = await api().get_reference();
  if (result.status !== "ok") return showError(result.message || "Не удалось прочитать справочник");
  ref.data = result;
  ref.building = null; ref.floor = null; ref.room = null;
  renderReference();
  refFillBuilding();
  renderReference();
  $("ref-popup").hidden = false;
}

function refNewId(before, after) {
  const old = new Set(before.map((x) => x.id));
  const added = after.find((x) => !old.has(x.id));
  return added ? added.id : null;
}

async function onRefAdd(kind) {
  const d = ref.data;
  if (kind === "building") {
    const before = d.buildings;
    if (await refEdit("add_building", { code: dictValue("ref-b-code"), full: dictValue("ref-b-full") })) {
      ref.building = refNewId(before, ref.data.buildings);
      refFillBuilding(); renderReference();
    }
  } else if (kind === "floor") {
    if (!ref.building) return showError("Сначала выберите здание.");
    const before = d.floors;
    if (await refEdit("add_floor", { building_id: ref.building, code: dictValue("ref-f-code"), name: dictValue("ref-f-name"), ground: $("ref-f-ground").value })) {
      ref.floor = refNewId(before, ref.data.floors);
      refFillFloor(); renderReference();
    }
  } else {
    if (!ref.floor) return showError("Сначала выберите этаж.");
    const before = d.rooms;
    if (await refEdit("add_room", { floor_id: ref.floor, code: dictValue("ref-r-code"), name: dictValue("ref-r-name"), ground: $("ref-r-ground").value })) {
      ref.room = refNewId(before, ref.data.rooms);
      refFillRoom(); renderReference();
    }
  }
}

async function onRefSave(kind) {
  const id = ref[kind];
  if (!id) return showError("Выберите элемент в списке и измените поля.");
  const p = { building: ["b", "building"], floor: ["f", "floor"], room: ["r", "room"] }[kind][0];
  const args = { id, code: dictValue(`ref-${p}-code`) };
  if (kind === "building") args.full = dictValue("ref-b-full");
  else { args.name = dictValue(`ref-${p}-name`); args.ground = $(`ref-${p}-ground`).value; }
  if (await refEdit(`update_${kind}`, args)) renderReference();
}

async function onRefDelete(kind) {
  const id = ref[kind];
  if (!id) return;
  const list = { building: ref.data.buildings, floor: ref.data.floors, room: ref.data.rooms }[kind];
  const item = list.find((x) => x.id === id);
  if (!(await confirmDialog(`Удалить «${item.code}»?`))) return;
  if (await refEdit(`delete_${kind}`, { id })) {
    ref[kind] = null;
    renderReference();
    if (kind === "building") refFillBuilding(); else if (kind === "floor") refFillFloor(); else refFillRoom();
    renderReference();
  }
}

async function onRefExport() {
  const res = await api().export_reference();
  if (res.status === "cancelled") return;
  if (res.status !== "ok") return showError(res.message || "Не удалось выгрузить справочник");
  showError(`Выгружено: зданий ${res.buildings}, этажей ${res.floors}, помещений ${res.rooms}.\n${res.path}`, "Справочник выгружен");
}

async function onRefImport() {
  const res = await api().import_reference();
  if (res.status === "cancelled") return;
  if (res.status !== "ok") return showError(res.message || "Не удалось загрузить справочник");
  if (res.reference && res.reference.status === "ok") {
    ref.data = res.reference;
    refFillBuilding(); renderReference();
  }
  const a = res.added, u = res.updated;
  showError(`Добавлено: зданий ${a.buildings}, этажей ${a.floors}, помещений ${a.rooms}.\n` +
    `Изменено: зданий ${u.buildings}, этажей ${u.floors}, помещений ${u.rooms}.\nУдаление в файле не применяется.`,
    "Справочник загружен");
}

// ---------- Контекстное меню и отчёты ----------

let contextMenu = null;

function showContextMenu(x, y, items) {
  hideContextMenu();
  const menu = document.createElement("div");
  menu.className = "context-menu";
  for (const item of items) {
    const button = document.createElement("button");
    button.textContent = item.label;
    button.addEventListener("click", () => {
      hideContextMenu();
      item.action();
    });
    menu.appendChild(button);
  }
  document.body.appendChild(menu);
  menu.style.left = Math.min(x, window.innerWidth - menu.offsetWidth - 8) + "px";
  menu.style.top = Math.min(y, window.innerHeight - menu.offsetHeight - 8) + "px";
  contextMenu = menu;
}

function hideContextMenu() {
  if (!contextMenu) return;
  contextMenu.remove();
  contextMenu = null;
}

document.addEventListener("click", hideContextMenu);
window.addEventListener("keydown", (event) => {
  if (event.key === "Escape") hideContextMenu();
});

function deleteReportDialog() {
  return new Promise((resolve) => {
    const popup = $("report-delete-popup");
    const done = (answer) => {
      popup.hidden = true;
      $("report-delete-cancel").onclick = null;
      $("report-delete-only").onclick = null;
      $("report-delete-with-data").onclick = null;
      resolve(answer);
    };
    $("report-delete-cancel").onclick = () => done(null);
    $("report-delete-only").onclick = () => done(false);
    $("report-delete-with-data").onclick = () => done(true);
    popup.hidden = false;
  });
}

async function onOpenReport(report) {
  const path = report.file_path || "";
  const result = viewerPath(path)
    ? await api().open_viewer(path)
    : await api().open_report(report.id);
  if (result.status !== "ok") showError(result.message || "Не удалось открыть отчёт");
}

async function onDeleteReport(report) {
  const withData = await deleteReportDialog();
  if (withData === null) return;
  const result = await api().delete_report(report.id, withData);
  if (result.status !== "ok") {
    showError(result.message || "Не удалось удалить отчёт");
    return;
  }
  setStatus(withData ? "Отчёт и данные обработки удалены" : "Отчёт удалён", null);
  await refresh();
}

async function onDeleteDocumentData(row) {
  const ok = await confirmDialog(
    `Удалить сохранённые данные документа «${row.filename}»?\nДокумент вернётся в статус «Новый».`);
  if (!ok) return;
  const result = await api().delete_document_data(row.id);
  if (result.status !== "ok") {
    showError(result.message || "Не удалось удалить сохранённые данные");
    return;
  }
  setStatus(`Данные документа удалены: таблиц ${result.tables}, строк ${result.rows}`, null);
  await refresh();
}

// ---------- Запуск ----------

function bind() {
  el.search.addEventListener("click", onSearch);
  el.stop.addEventListener("click", onStop);
  el.add.addEventListener("click", onAdd);
  el.save.addEventListener("click", onSave);
  $("btn-reports").addEventListener("click", onBuildReports);
  $("btn-merge").addEventListener("click", onMergeReports);
  el.hide.addEventListener("click", onHide);
  el.showHidden.addEventListener("click", onToggleHidden);
  el.exit.addEventListener("click", onExit);
  el.settings.addEventListener("click", openSettings);
  $("btn-root").addEventListener("click", onChooseRoot);
  $("btn-types").addEventListener("click", openTypes);
  $("btn-folders").addEventListener("click", openFolders);
  $("folders-add").addEventListener("click", onFolderAdd);
  $("folders-rename").addEventListener("click", onFolderRename);
  $("folders-delete").addEventListener("click", onFolderDelete);
  $("folders-close").addEventListener("click", () => { $("folders-popup").hidden = true; });
  $("types-add").addEventListener("click", onTypeAdd);
  $("types-rename").addEventListener("click", onTypeRename);
  $("types-delete").addEventListener("click", onTypeDelete);
  $("types-alias-add").addEventListener("click", onTypeAliasAdd);
  $("types-alias-rename").addEventListener("click", onTypeAliasRename);
  $("types-alias-delete").addEventListener("click", onTypeAliasDelete);
  $("chk-search-by-type").addEventListener("change", onSearchByType);
  $("types-close").addEventListener("click", () => { $("types-popup").hidden = true; });
  $("chk-hide-unknown").addEventListener("change", onHideUnknown);
  $("chk-force").addEventListener("change", onForceUpdateChange);
  $("chk-drop-stale").addEventListener("change", onDropStaleChange);
  $("chk-use-viewer").addEventListener("change", onUseViewerChange);
  $("btn-clear-db").addEventListener("click", onClearDb);
  $("btn-dictionary").addEventListener("click", openDictionary);
  $("dict-canon-add").addEventListener("click", onCanonAdd);
  $("dict-canon-rename").addEventListener("click", onCanonRename);
  $("dict-canon-delete").addEventListener("click", onCanonDelete);
  $("dict-alias-add").addEventListener("click", onAliasAdd);
  $("dict-alias-rename").addEventListener("click", onAliasRename);
  $("dict-alias-delete").addEventListener("click", onAliasDelete);
  $("dict-ignored-add").addEventListener("click", onIgnoredAdd);
  $("dict-ignored-rename").addEventListener("click", onIgnoredRename);
  $("dict-ignored-delete").addEventListener("click", onIgnoredDelete);
  $("dict-close").addEventListener("click", () => { $("dict-popup").hidden = true; });
  $("btn-kits").addEventListener("click", openKits);
  $("kits-close").addEventListener("click", () => { $("kits-popup").hidden = true; });
  $("btn-options").addEventListener("click", openOptions);
  $("options-close").addEventListener("click", () => { $("options-popup").hidden = true; });
  $("btn-roles").addEventListener("click", openRoles);
  $("roles-assign").addEventListener("click", onRoleAssign);
  $("roles-ignore").addEventListener("click", onRoleIgnore);
  $("roles-new").addEventListener("click", onRoleNew);
  $("roles-close").addEventListener("click", () => { $("roles-popup").hidden = true; });
  $("roles-show-dropped").addEventListener("change", () => renderRoles());
  $("btn-reference").addEventListener("click", openReference);
  for (const id of ["ref-filter-buildings", "ref-filter-floors", "ref-filter-rooms"]) {
    $(id).addEventListener("input", () => { if (ref.data) renderReference(); });
  }
  for (const [prefix, kind] of [["b", "building"], ["f", "floor"], ["r", "room"]]) {
    $(`ref-${prefix}-add`).addEventListener("click", () => onRefAdd(kind));
    $(`ref-${prefix}-save`).addEventListener("click", () => onRefSave(kind));
    $(`ref-${prefix}-delete`).addEventListener("click", () => onRefDelete(kind));
  }
  $("ref-close").addEventListener("click", () => { $("ref-popup").hidden = true; });
  $("ref-export").addEventListener("click", onRefExport);
  $("ref-import").addEventListener("click", onRefImport);
  $("settings-close").addEventListener("click", () => { $("settings-popup").hidden = true; });
  el.selectAll.addEventListener("click", toggleAll);
  $("btn-select-scope").addEventListener("click", openSelectScope);
  $("select-scope-apply").addEventListener("click", applySelectScope);
  $("select-scope-cancel").addEventListener("click", () => { $("select-scope-popup").hidden = true; });
$("btn-toggle-tree").addEventListener("click", toggleTree);
  el.chkAll.addEventListener("change", toggleAllDocuments);
  el.filter.addEventListener("input", () => {
    state.filter = el.filter.value;
    // Совпадения видны сразу: при вводе раскрываем дерево, свернуть узел можно кликом.
    if (state.filter.trim()) expandTree();
    saveUi();
    render();
  });
  $("error-close").addEventListener("click", () => { $("error-popup").hidden = true; });
  for (const th of document.querySelectorAll("th[data-sort]")) {
    th.addEventListener("click", () => {
      const key = th.dataset.sort;
      state.sort = { key, dir: state.sort.key === key ? -state.sort.dir : 1 };
      saveUi();
      render();
    });
  }
  el.background.addEventListener("change", () => onSettingsChanged(el.background.checked));
  $("input-interval").addEventListener("change", () => onSettingsChanged(false));
  $("chk-use-ai").addEventListener("change", () => saveAiSettings(false));
  $("input-ai-key").addEventListener("change", () => saveAiSettings(true));
}

async function init() {
  bind();
  render();
  try {
    console.log("ping:", await api().ping());
    await loadSettings();
    renderKits();
    await refresh();
    await poll();
    scheduleBackground();
    backgroundTick();
  } catch (error) {
    showError(String(error));
  }
}

window.addEventListener("pywebviewready", init);
