const SPREADSHEET_ID = "1STfRTWj0oMiyo4nJu-PMfO7pxKg8r-l5m8c4bzXUGY4";
// Pega aca la URL /exec de la implementacion web de Apps Script.
const APPS_SCRIPT_URL = "https://script.google.com/macros/s/AKfycbyJesbBhDhsamI0VZlGh9wd2UfeRgjIvZzTudlHUPC4s8BLedJ5u8cF35m_aLRNiJOa/exec";
const REQUIRED_SCRIPT_VERSION = 7;
// Lista de respaldo por si Apps Script no responde al pedido de indice de hojas (action=sheets).
// No hace falta mantenerla al dia: loadSheetIndex() la completa automaticamente con hojas nuevas.
const STATIC_FALLBACK_SHEETS = [
  { name: "Mayo 25", gid: 0 },
  { name: "Junio 25", gid: 1218124106 },
  { name: "Julio 25", gid: 950874680 },
  { name: "Agosto 25", gid: 942969683 },
  { name: "Septiembre 25", gid: 457143535 },
  { name: "Octubre 25", gid: 1727215337 },
  { name: "Noviembre 25", gid: 951634445 },
  { name: "Diciembre 25", gid: 1437005094 },
  { name: "Enero 26", gid: 2112152011 },
  { name: "Febrero 26", gid: 1340901375 },
  { name: "Marzo 26", gid: 830261944 },
  { name: "Abril 26", gid: 9115085 },
  { name: "Mayo 26", gid: 40588006 },
  { name: "Junio 26", gid: 1337079856 },
  { name: "Julio 26", gid: 1175686380 },
  { name: "Agosto 26", gid: 1123368645 },
  { name: "Septiembre 26", gid: 420586929 },
].map(toSheetSource);

function toSheetSource(sheet) {
  return {
    ...sheet,
    url: `https://docs.google.com/spreadsheets/d/${SPREADSHEET_ID}/export?format=csv&gid=${sheet.gid}`,
  };
}

const state = {
  rows: [],
  meta: {},
  source: "csv",
  backendVersion: 0,
  activeView: "entry",
  editingRow: null,
  sheetIndex: null,
  filters: {
    month: "all",
    category: "all",
    method: "all",
    search: "",
  },
};

const els = {};
let activeLoadId = 0;

document.addEventListener("DOMContentLoaded", () => {
  cacheElements();
  bindEvents();
  loadData();
});

function cacheElements() {
  [
    "refreshButton",
    "statusDot",
    "statusText",
    "sheetMeta",
    "monthFilter",
    "categoryFilter",
    "methodFilter",
    "searchFilter",
    "totalRevenue",
    "jobCount",
    "avgTicket",
    "cashTotal",
    "transferTotal",
    "categoryTotal",
    "monthlyTotal",
    "categoryChart",
    "monthlyChart",
    "visibleRows",
    "rowsTable",
    "entryForm",
    "entryStatus",
    "entryDate",
    "entryDuration",
    "entryCategory",
    "entryDescription",
    "entryAmount",
    "entryMethod",
    "entryNotes",
    "categoryOptions",
    "saveEntryButton",
    "cancelEditButton",
    "pendingCount",
    "pendingSummary",
    "pendingList",
    "reminderSummary",
    "reminderList",
    "reminderDate",
    "movementList",
    "methodSplit",
    "splitNote",
  ].forEach((id) => {
    els[id] = document.getElementById(id);
  });
  els.menuButtons = [...document.querySelectorAll("[data-view-target]")];
  els.viewSections = [...document.querySelectorAll("[data-view-section]")];
  els.reminderDayButtons = [...document.querySelectorAll("[data-reminder-offset]")];
  ["templatePanel", "templateState", "templateText", "templatePreview", "templateReset"].forEach((id) => {
    els[id] = document.getElementById(id);
  });
  els.templateTags = [...document.querySelectorAll("[data-tag]")];
  ["clientCount", "clientSearch", "clientList"].forEach((id) => {
    els[id] = document.getElementById(id);
  });
  els.analyticsTools = document.querySelector(".analytics-tools");
  els.appMenu = document.querySelector(".app-menu");
  els.header = document.querySelector(".app-header");
}

function bindEvents() {
  els.entryDate.value = todayInputValue();
  updateEntryUi();

  els.refreshButton.addEventListener("click", loadData);
  els.entryForm.addEventListener("submit", handleEntrySubmit);
  els.cancelEditButton.addEventListener("click", resetEntryForm);
  els.rowsTable.addEventListener("click", handleRowAction);
  els.movementList.addEventListener("click", handleRowAction);
  initChips();
  initHeaderScroll();
  els.pendingList.addEventListener("click", handlePendingAction);
  els.reminderList.addEventListener("click", handleReminderClick);
  els.reminderList.addEventListener("submit", handleReminderSubmit);
  els.reminderDate.addEventListener("change", () => loadReminders(els.reminderDate.value));
  initReminderTemplate();
  els.clientSearch.addEventListener("input", renderClients);
  els.reminderDayButtons.forEach((button) => {
    button.addEventListener("click", () => loadReminders(offsetDateValue(Number(button.dataset.reminderOffset))));
  });
  els.menuButtons.forEach((button) => {
    button.addEventListener("click", () => setActiveView(button.dataset.viewTarget));
  });
  els.monthFilter.addEventListener("change", (event) => {
    state.filters.month = event.target.value;
    render();
  });
  els.categoryFilter.addEventListener("change", (event) => {
    state.filters.category = event.target.value;
    render();
  });
  els.methodFilter.addEventListener("change", (event) => {
    state.filters.method = event.target.value;
    render();
  });
  els.searchFilter.addEventListener("input", (event) => {
    state.filters.search = event.target.value.trim().toLowerCase();
    render();
  });
  setActiveView(state.activeView);
}

function setActiveView(view) {
  state.activeView = view;

  const tabIndex = els.menuButtons.findIndex((button) => button.dataset.viewTarget === view);
  els.appMenu.style.setProperty("--tab", String(Math.max(tabIndex, 0)));

  els.menuButtons.forEach((button) => {
    const active = button.dataset.viewTarget === view;
    button.classList.toggle("active", active);
    if (active) {
      button.setAttribute("aria-current", "page");
    } else {
      button.removeAttribute("aria-current");
    }
  });

  const changed = els.viewSections.some((section) => section.classList.contains("active") && section.dataset.viewSection !== view);
  els.viewSections.forEach((section) => {
    section.classList.toggle("active", section.dataset.viewSection === view);
  });

  if (changed) {
    window.scrollTo({ top: 0 });
  }

  if (els.analyticsTools) {
    els.analyticsTools.classList.toggle("active", view === "dashboard" || view === "movements");
  }

  if (view === "reminders" && !reminders.date) {
    loadReminders(offsetDateValue(1));
  }

  if (view === "clients") {
    loadClients();
  }

  if (window.lucide) {
    window.lucide.createIcons();
  }
}

function updateEntryUi() {
  const connected = Boolean(getApiUrl());
  const updatedBackend = state.backendVersion >= REQUIRED_SCRIPT_VERSION;
  const canSave = connected && updatedBackend;
  els.entryStatus.textContent = canSave ? "Listo para guardar" : connected ? "Actualiza Apps Script" : "Guardado pendiente";
  els.saveEntryButton.disabled = !canSave;
  els.saveEntryButton.title = canSave ? "Guardar en Google Sheets" : connected ? "Redeploya Apps Script con la version corregida" : "Falta pegar la URL /exec de Apps Script en app.js";
}

function getApiUrl() {
  return clean(APPS_SCRIPT_URL);
}

function handleEntrySubmit(event) {
  event.preventDefault();
  const apiUrl = getApiUrl();

  if (!apiUrl) {
    els.entryStatus.textContent = "Falta pegar la URL /exec en app.js";
    return;
  }

  if (state.backendVersion < REQUIRED_SCRIPT_VERSION) {
    els.entryStatus.textContent = "Actualiza Apps Script para guardar";
    updateEntryUi();
    return;
  }

  if (els.saveEntryButton.disabled) {
    return;
  }

  els.saveEntryButton.disabled = true;

  const formData = new FormData(els.entryForm);
  formData.set("action", state.editingRow ? "update" : "append");
  formData.set("amount", String(parseMoney(formData.get("amount"))));

  if (state.editingRow) {
    formData.set("sheetName", state.editingRow.sourceSheet);
    formData.set("rowNumber", String(state.editingRow.rowNumber));
    formData.set("rowId", state.editingRow.rowId || "");
    formData.set("time", state.editingRow.time || "");
    formData.set("client", state.editingRow.client || "");
  }

  submitToHiddenFrame(apiUrl, formData);
  els.entryStatus.textContent = state.editingRow ? "Actualizando registro..." : "Enviando a Google Sheets...";

  window.setTimeout(() => {
    const wasEditing = Boolean(state.editingRow);
    resetEntryForm();
    els.entryStatus.textContent = wasEditing ? "Registro actualizado" : "Registro enviado";
    loadData();
  }, 1600);
}

function resetEntryForm() {
  state.editingRow = null;
  els.entryForm.reset();
  els.entryDate.value = todayInputValue();
  els.entryDuration.value = "60";
  els.entryMethod.value = "Transferencia";
  syncChips();
  els.saveEntryButton.innerHTML = `<i data-lucide="save"></i> Guardar en la hoja`;
  els.cancelEditButton.classList.remove("visible");
  updateEntryUi();

  if (window.lucide) {
    window.lucide.createIcons();
  }
}

function handleRowAction(event) {
  const button = event.target.closest("[data-row-action]");

  if (!button) {
    return;
  }

  const row = state.rows.find((item) => item.id === button.dataset.rowId);

  if (!row) {
    return;
  }

  if (button.dataset.rowAction === "edit") {
    startEditRow(row);
  }

  if (button.dataset.rowAction === "delete") {
    deleteRow(row);
  }
}

function startEditRow(row) {
  state.editingRow = row;
  els.entryDate.value = dateToInputValue(row.dateValue) || todayInputValue();
  els.entryDuration.value = row.duration || "60";
  els.entryCategory.value = row.category === "Sin categoria" ? "" : row.category;
  els.entryDescription.value = row.description === "Sin descripcion" ? "" : row.description;
  els.entryAmount.value = row.amount || "";
  els.entryMethod.value = row.method === "Sin metodo" ? "Transferencia" : row.method;
  els.entryNotes.value = row.notes || "";
  syncChips();
  els.entryStatus.textContent = `Editando ${row.sourceSheet}`;
  els.saveEntryButton.innerHTML = `<i data-lucide="save"></i> Actualizar registro`;
  els.cancelEditButton.classList.add("visible");
  setActiveView("entry");

  if (window.lucide) {
    window.lucide.createIcons();
  }
}

function deleteRow(row) {
  const apiUrl = getApiUrl();

  if (!apiUrl) {
    els.entryStatus.textContent = "Falta pegar la URL /exec en app.js";
    return;
  }

  if (state.backendVersion < REQUIRED_SCRIPT_VERSION) {
    setStatus("error", "Actualiza Apps Script para borrar registros.");
    return;
  }

  const confirmed = window.confirm(`Borrar ${row.description} de ${row.sourceSheet}?`);

  if (!confirmed) {
    return;
  }

  const formData = new FormData();
  formData.set("action", "delete");
  formData.set("sheetName", row.sourceSheet);
  formData.set("rowNumber", String(row.rowNumber));
  formData.set("rowId", row.rowId || "");
  submitToHiddenFrame(apiUrl, formData);
  setStatus("loading", "Borrando registro...");

  window.setTimeout(() => {
    loadData();
  }, 1200);
}

let frameCounter = 0;

// Cada envio usa su propio iframe: si se mandan varios seguidos (Pendientes),
// ninguno corta al anterior.
function submitToHiddenFrame(url, formData) {
  const frameName = `writeFrame-${Date.now()}-${++frameCounter}`;
  const frame = document.createElement("iframe");
  frame.name = frameName;
  frame.className = "hidden-frame";
  frame.title = "Carga de datos";
  document.body.appendChild(frame);
  window.setTimeout(() => frame.remove(), 30000);

  const form = document.createElement("form");
  form.method = "POST";
  form.action = url;
  form.target = frameName;
  form.style.display = "none";

  formData.forEach((value, key) => {
    const input = document.createElement("input");
    input.type = "hidden";
    input.name = key;
    input.value = value;
    form.appendChild(input);
  });

  document.body.appendChild(form);
  form.submit();
  form.remove();
}

async function loadData() {
  const loadId = ++activeLoadId;
  setStatus("loading", "Cargando mes actual...");
  verifyBackendVersion(loadId);

  try {
    const sheets = await resolveSheetIndex();
    const currentSheet = getCurrentSheet(sheets);
    const parsed = await loadPublishedSheet(currentSheet);

    state.rows = parsed.rows.sort(compareByRecency);
    state.meta = parsed.meta;
    state.source = "public-sheets-fast";

    buildFilterOptions();
    render();
    setStatus("ready", `Mes actual cargado: ${formatDateTime(new Date())}`);
    renderSheetMeta();
    updateEntryUi();
    loadRemainingSheets(loadId, currentSheet.name, sheets);
  } catch (error) {
    console.error(error);
    setStatus("error", "No se pudo cargar la planilla.");
    els.sheetMeta.textContent = "Revisa la publicacion CSV o la URL de Apps Script.";
  } finally {
    if (window.lucide) {
      window.lucide.createIcons();
    }
  }
}

async function resolveSheetIndex() {
  const apiUrl = getApiUrl();

  if (!apiUrl) {
    return STATIC_FALLBACK_SHEETS;
  }

  try {
    const data = await jsonp(apiUrl, { action: "sheets", cacheBust: Date.now() });

    if (!data.ok || !Array.isArray(data.sheets) || !data.sheets.length) {
      throw new Error(data.error || "Respuesta de hojas invalida.");
    }

    const sheets = data.sheets.map(toSheetSource);
    state.sheetIndex = sheets;
    return sheets;
  } catch (error) {
    console.warn("No se pudo obtener el indice de hojas en vivo, usando lista de respaldo.", error);
    return state.sheetIndex || STATIC_FALLBACK_SHEETS;
  }
}

async function verifyBackendVersion(loadId) {
  const apiUrl = getApiUrl();

  if (!apiUrl) {
    state.backendVersion = 0;
    updateEntryUi();
    return;
  }

  try {
    const data = await jsonp(apiUrl, { action: "version", cacheBust: Date.now() });

    if (loadId !== activeLoadId) {
      return;
    }

    const nextVersion = data.ok && data.version ? Number(data.version || 0) : 0;
    const changed = state.backendVersion !== nextVersion;
    state.backendVersion = nextVersion;
    updateEntryUi();
    if (changed && state.rows.length) {
      render();
    }
  } catch (error) {
    console.warn(error);

    if (loadId === activeLoadId) {
      const changed = state.backendVersion !== 0;
      state.backendVersion = 0;
      updateEntryUi();
      if (changed && state.rows.length) {
        render();
      }
    }
  }
}

async function loadRemainingSheets(loadId, loadedSheetName, sheets) {
  try {
    const remainingSheets = sheets.filter((sheet) => sheet.name !== loadedSheetName);
    const parsed = await loadFromPublishedSheets(remainingSheets);

    if (loadId !== activeLoadId) {
      return;
    }

    const merged = mergeParsedSheets([parseSheetBundle(state.rows, state.meta), parsed]);
    state.rows = merged.rows.sort(compareByRecency);
    state.meta = merged.meta;

    buildFilterOptions();
    render();
    setStatus("ready", `Datos completos: ${formatDateTime(new Date())}`);
    renderSheetMeta();
    updateEntryUi();
  } catch (error) {
    console.warn(error);
    if (loadId === activeLoadId) {
      setStatus("ready", `Mes actual cargado: ${formatDateTime(new Date())}`);
      els.sheetMeta.textContent = "No se pudieron completar las hojas historicas.";
    }
  }
}

function parseSheetBundle(rows, meta) {
  return {
    rows: [...rows],
    meta: {
      sheetTotal: meta.sheetTotal || 0,
      dolarBlue: meta.dolarBlue || 0,
    },
  };
}

async function loadFromPublishedSheets(sheets = STATIC_FALLBACK_SHEETS) {
  const parsedSheets = await Promise.all(
    sheets.map((sheet) => loadPublishedSheet(sheet)),
  );

  return mergeParsedSheets(parsedSheets);
}

async function loadPublishedSheet(sheet) {
  const response = await fetch(`${sheet.url}&cacheBust=${Date.now()}`);

  if (!response.ok) {
    throw new Error(`Google Sheets respondio con estado ${response.status}`);
  }

  return parsePublishedSheet(await response.text(), sheet.name);
}

function getCurrentSheet(sheets) {
  const name = sheetNameForDate(new Date());
  return sheets.find((sheet) => sheet.name === name) || sheets[sheets.length - 1];
}

function sheetNameForDate(date) {
  const months = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"];
  const month = months[date.getMonth()];
  const year = date.getFullYear();

  return `${month} ${String(year).slice(-2)}`;
}

function parsePublishedSheet(csv, sourceSheet) {
  return parseSheetMatrix(parseCsv(csv), sourceSheet);
}

function parseSheetMatrix(matrix, sourceSheet = "") {
  const headerIndex = matrix.findIndex((row) => {
    const normalized = row.map(normalize);
    return normalized.some((cell) => cell.includes("categoria")) && normalized.some((cell) => cell.includes("descripcion")) && normalized.some((cell) => cell.includes("metodo"));
  });

  if (headerIndex === -1) {
    console.warn(`No se encontro la fila de encabezados en ${sourceSheet || "una hoja"}.`);
    return { rows: [], meta: {} };
  }

  const meta = parseMetaRows(matrix.slice(0, headerIndex + 1));
  const columnMap = getColumnMap(matrix[headerIndex]);
  let lastKnownDate = null;
  const rows = matrix
    .slice(headerIndex + 1)
    .map((row, index) => {
      const parsedDate = parseSheetDate(row[columnMap.date ?? 0], sourceSheet);

      if (parsedDate) {
        lastKnownDate = parsedDate;
      }

      return normalizeDataRow(
        row,
        index,
        sourceSheet,
        columnMap,
        headerIndex + 2 + index,
        lastKnownDate,
      );
    })
    .filter(Boolean);

  return { rows, meta };
}

function mergeParsedSheets(parsedSheets) {
  return parsedSheets.reduce(
    (merged, parsed) => {
      merged.rows.push(...parsed.rows);
      merged.meta.sheetTotal += parsed.meta.sheetTotal || 0;
      merged.meta.dolarBlue = merged.meta.dolarBlue || parsed.meta.dolarBlue || 0;
      return merged;
    },
    { rows: [], meta: { sheetTotal: 0, dolarBlue: 0 } },
  );
}

function parseMetaRows(rows) {
  const meta = {};

  rows.flat().forEach((cell, index, allCells) => {
    const label = normalize(cell);

    if (label.includes("dolar blue")) {
      meta.dolarBlue = meta.dolarBlue || parseMoney(cell) || parseMoney(allCells[index + 1]);
    }

    if (label.startsWith("total")) {
      meta.sheetTotal = parseMoney(allCells[index + 1]);
    }
  });

  return meta;
}

function getColumnMap(headerRow) {
  const normalized = headerRow.map(normalize);
  const category = findColumn(normalized, "categoria", 1);
  const description = findColumn(normalized, "descripcion", category + 1);

  return {
    date: findColumn(normalized, "fecha", 0),
    category,
    description,
    amount: findColumn(normalized, "monto", description + 1),
    method: findColumn(normalized, "metodo", description + 2),
    notes: findColumn(normalized, "observaciones", description + 4),
    client: findColumn(normalized, "cliente", 9),
    time: findColumn(normalized, "hora", 10),
    duration: findColumn(normalized, "duracion", 11),
    calendarEventId: findColumn(normalized, "calendar", 12),
    rowId: findColumn(normalized, "id fila", 13),
  };
}

function findColumn(row, term, fallback) {
  const index = row.findIndex((cell) => cell.includes(term));
  return index >= 0 ? index : fallback;
}

function normalizeDataRow(row, index, sourceSheet = "", columnMap = {}, rowNumber = 0, inheritedDate = null) {
  const rawDate = clean(row[columnMap.date ?? 0]);
  const category = titleCase(clean(row[columnMap.category ?? 1]));
  const description = clean(row[columnMap.description ?? 2]);
  const amount = parseMoney(row[columnMap.amount ?? 3]);
  const method = canonicalizeMethod(row[columnMap.method ?? 4]);
  const notes = clean(row[columnMap.notes ?? 6]);
  const client = clean(row[columnMap.client ?? 9]);
  const time = clean(row[columnMap.time ?? 10]);
  const duration = clean(row[columnMap.duration ?? 11]);
  const calendarEventId = clean(row[columnMap.calendarEventId ?? 12]);
  const rowId = clean(row[columnMap.rowId ?? 13]);

  if (!rawDate && !category && !description && !amount && !method && !notes) {
    return null;
  }

  const parsedDate = parseSheetDate(rawDate, sourceSheet);
  const effectiveDate = parsedDate || inheritedDate || sheetFallbackDate(sourceSheet);
  const displayDate = effectiveDate ? formatTableDate(effectiveDate) : rawDate;

  return {
    id: `${sourceSheet}-${rowNumber}-${rawDate}-${category}-${description}-${amount}-${index}`,
    sourceSheet: sourceSheet || "Hoja",
    rowNumber,
    rawDate,
    displayDate,
    dateValue: parsedDate || effectiveDate || new Date(0),
    monthKey: effectiveDate ? `${effectiveDate.getFullYear()}-${String(effectiveDate.getMonth() + 1).padStart(2, "0")}` : "sin-fecha",
    monthLabel: effectiveDate ? effectiveDate.toLocaleDateString("es-AR", { month: "long", year: "numeric" }) : "Sin fecha",
    dateKey: effectiveDate ? dateToInputValue(effectiveDate) : rawDate,
    dayLabel: effectiveDate ? effectiveDate.toLocaleDateString("es-AR", { day: "2-digit", month: "2-digit" }) : rawDate,
    category: category || "Sin categoria",
    description: description || "Sin descripcion",
    amount,
    method: method || "Sin metodo",
    notes,
    client,
    time,
    duration,
    calendarEventId,
    rowId,
    searchable: [sourceSheet, rawDate, category, description, method, notes, client, time].join(" ").toLowerCase(),
  };
}

function buildFilterOptions() {
  const current = { ...state.filters };
  const months = uniqueBy(
    state.rows.map((row) => ({ value: row.monthKey, label: row.monthLabel, sort: row.monthKey })),
    "value",
  ).sort((a, b) => {
    if (a.value === "sin-fecha") return 1;
    if (b.value === "sin-fecha") return -1;
    return b.sort.localeCompare(a.sort);
  });
  const categories = uniqueSorted(state.rows.map((row) => row.category));
  const methods = uniqueSorted(state.rows.map((row) => row.method));
  const currentMonth = currentMonthKey();
  const selectedMonth = current.month === "all" && months.some((month) => month.value === currentMonth) ? currentMonth : current.month;

  const monthOptions = months.map((month) => ({ ...month, label: month.label.replace(/ de /, " ").replace(/^./, (letter) => letter.toUpperCase()) }));
  fillSelect(els.monthFilter, [{ value: "all", label: "Todos los meses" }, ...monthOptions], selectedMonth);
  fillSelect(els.categoryFilter, [{ value: "all", label: "Todas" }, ...categories.map(toOption)], current.category);
  fillSelect(els.methodFilter, [{ value: "all", label: "Todos" }, ...methods.map(toOption)], current.method);
  els.categoryOptions.innerHTML = categories.map((category) => `<option value="${escapeHtml(category)}"></option>`).join("");

  state.filters.month = els.monthFilter.value;
  state.filters.category = els.categoryFilter.value;
  state.filters.method = els.methodFilter.value;
}

function render() {
  const filtered = getFilteredRows();
  renderKpis(filtered);
  renderCategoryChart(filtered);
  renderMonthlyChart(filtered);
  renderTable(filtered);
  renderPending();
}

// Pendientes: filas importadas del calendario sin metodo, sin precio o con "no pago".
const NOT_PAID_PATTERN = /(^|\s)no\s+pag[oó](?=$|[\s.,])/i;
const PENDING_METHODS = [
  { value: "Efectivo", label: "Efectivo" },
  { value: "Transferencia", label: "Transferencia" },
  { value: "Tarjeta de debito", label: "Debito" },
];
let pendingReloadTimer = 0;

function isPendingRow(row) {
  return Boolean(row.calendarEventId) && (row.method === "Sin metodo" || !row.amount || NOT_PAID_PATTERN.test(row.notes));
}

function pendingReasons(row) {
  const reasons = [];
  if (!row.amount) reasons.push("Sin precio");
  if (row.method === "Sin metodo") reasons.push("Sin metodo");
  if (NOT_PAID_PATTERN.test(row.notes)) reasons.push("No pago");
  return reasons;
}

function renderPending() {
  const rows = state.rows.filter(isPendingRow).sort(compareByRecency);
  const total = sum(rows, "amount");

  els.pendingCount.hidden = !rows.length;
  els.pendingCount.textContent = rows.length > 99 ? "99+" : String(rows.length);
  els.pendingSummary.textContent = rows.length ? `${rows.length} turnos · ${formatMoney(total)}` : "";

  if (!rows.length) {
    els.pendingList.innerHTML = `<div class="empty-state">No hay turnos pendientes.</div>`;
    return;
  }

  els.pendingList.innerHTML = rows
    .map((row) => {
      const title = [row.client, row.description === "Sin descripcion" ? "" : row.description].filter(Boolean).join(" · ") || "Turno";
      const when = [row.displayDate, row.time].filter(Boolean).join(" · ");
      const amountField = row.amount
        ? `<strong class="pending-amount">${formatMoney(row.amount)}</strong>`
        : `<label class="pending-amount-field">Precio<input type="number" min="0" step="1" inputmode="numeric" placeholder="$" data-pending-amount="${escapeHtml(row.id)}"></label>`;
      const buttons = PENDING_METHODS.map(
        (method) => `<button class="secondary-button pending-method" type="button" data-pending-method="${method.value}" data-row-id="${escapeHtml(row.id)}">${method.label}</button>`,
      ).join("");

      return `
        <article class="pending-card">
          <div class="pending-done" aria-hidden="true"><i data-lucide="check"></i><span class="pending-done-label"></span></div>
          <div class="pending-top">
            <div class="pending-info">
              <strong>${escapeHtml(title)}</strong>
              <span>${escapeHtml(when)}</span>
            </div>
            ${amountField}
          </div>
          <div class="pending-tags">
            ${pendingReasons(row).map((reason) => `<span class="pill pending-pill">${reason}</span>`).join("")}
            ${row.notes ? `<span class="pending-notes">${escapeHtml(row.notes)}</span>` : ""}
          </div>
          <div class="pending-actions">${buttons}</div>
        </article>
      `;
    })
    .join("");

  if (window.lucide) {
    window.lucide.createIcons();
  }
}

function handlePendingAction(event) {
  const button = event.target.closest("[data-pending-method]");

  if (!button) {
    return;
  }

  const row = state.rows.find((item) => item.id === button.dataset.rowId);

  if (!row) {
    return;
  }

  const input = els.pendingList.querySelector(`[data-pending-amount="${CSS.escape(row.id)}"]`);
  const typedAmount = input ? parseMoney(input.value) : 0;
  const card = button.closest(".pending-card");

  if (!getApiUrl() || state.backendVersion < REQUIRED_SCRIPT_VERSION || !card || prefersReducedMotion()) {
    savePendingRow(row, button.dataset.pendingMethod, typedAmount || row.amount);
    return;
  }

  card.querySelector(".pending-done-label").textContent = `${button.textContent.trim()} · listo`;
  card.style.setProperty("--card-h", `${card.offsetHeight}px`);
  card.classList.add("is-resolving");
  window.setTimeout(() => savePendingRow(row, button.dataset.pendingMethod, typedAmount || row.amount), 560);
}

function savePendingRow(row, method, amount) {
  const apiUrl = getApiUrl();

  if (!apiUrl || state.backendVersion < REQUIRED_SCRIPT_VERSION) {
    setStatus("error", "No se puede guardar: revisa la conexion con Apps Script.");
    return;
  }

  const notes = clean(row.notes.replace(NOT_PAID_PATTERN, " ").replace(/\s+/g, " ").replace(/^[\s()]+|[\s()]+$/g, ""));
  const formData = new FormData();
  formData.set("action", "update");
  formData.set("sheetName", row.sourceSheet);
  formData.set("rowNumber", String(row.rowNumber));
  formData.set("rowId", row.rowId || "");
  formData.set("date", dateToInputValue(row.dateValue));
  formData.set("duration", row.duration || "60");
  formData.set("category", row.category === "Sin categoria" ? "" : row.category);
  formData.set("description", row.description === "Sin descripcion" ? "" : row.description);
  formData.set("amount", String(amount || 0));
  formData.set("method", method);
  formData.set("notes", notes);
  formData.set("time", row.time || "");
  formData.set("client", row.client || "");
  submitToHiddenFrame(apiUrl, formData);

  // Se actualiza en pantalla al toque; la recarga confirma contra la planilla.
  row.method = method;
  row.amount = amount || 0;
  row.notes = notes;
  render();
  setStatus("loading", `Guardado: ${row.client || row.description} · ${method}`);

  window.clearTimeout(pendingReloadTimer);
  pendingReloadTimer = window.setTimeout(loadData, 5000);
}

// Recordatorios: turnos de un dia leidos del calendario, con boton para mandar el WhatsApp.
// {nombre}, {cuando} ("mañana", "hoy" o "el jueves 11/12") y {hora} se completan solos.
const TEMPLATE_KEY = "emme-reminder-template";
const REMINDER_TEMPLATE = "Hola {nombre}! Te recuerdo tu turno {cuando} a las {hora}. Si no podés venir, avisame así le doy el lugar a otra persona. ¡Te espero! Emme";
const reminders = { date: "", items: [], status: "idle", error: "" };
let remindersLoadId = 0;

function offsetDateValue(days) {
  const date = new Date();
  date.setDate(date.getDate() + days);
  return dateToInputValue(date);
}

async function loadReminders(dateValue) {
  const apiUrl = getApiUrl();
  const loadId = ++remindersLoadId;
  reminders.date = dateValue;
  reminders.status = "loading";
  reminders.items = [];
  renderReminders();

  try {
    const data = await jsonp(apiUrl, { action: "reminders", date: dateValue, cacheBust: Date.now() });

    if (loadId !== remindersLoadId) {
      return;
    }

    if (!data.ok) {
      throw new Error("Falta actualizar el Apps Script a la version 11 para usar recordatorios.");
    }

    reminders.items = data.items.map((item) => ({ ...item, editing: false, error: "" }));
    reminders.status = "ready";
  } catch (error) {
    if (loadId !== remindersLoadId) {
      return;
    }

    reminders.status = "error";
    reminders.error = error.message;
  }

  renderReminders();
}

function renderReminders() {
  const offset = [0, 1].find((days) => offsetDateValue(days) === reminders.date);
  els.reminderDayButtons.forEach((button) => button.classList.toggle("active", Number(button.dataset.reminderOffset) === offset));
  els.reminderDate.value = reminders.date;
  updateTemplateUi();

  const sent = reminders.items.filter((item) => item.sentAt).length;
  els.reminderSummary.textContent = reminders.status === "ready" && reminders.items.length ? `${sent} de ${reminders.items.length} enviados` : "";

  if (reminders.status === "loading") {
    els.reminderList.innerHTML = `<div class="empty-state">Buscando turnos en el calendario...</div>`;
    return;
  }

  if (reminders.status === "error") {
    els.reminderList.innerHTML = `<div class="empty-state">${escapeHtml(reminders.error)}</div>`;
    return;
  }

  if (!reminders.items.length) {
    els.reminderList.innerHTML = `<div class="empty-state">No hay turnos ese dia.</div>`;
    return;
  }

  els.reminderList.innerHTML = reminders.items.map(renderReminderCard).join("");

  if (window.lucide) {
    window.lucide.createIcons();
  }
}

function renderReminderCard(item) {
  const id = escapeHtml(item.eventId);
  const header = `
    <div class="pending-top">
      <div class="pending-info">
        <strong>${escapeHtml(item.client)}</strong>
        <span>${escapeHtml([item.time, item.services].filter(Boolean).join(" · "))}</span>
      </div>
      ${item.sentAt ? `<span class="pill">Enviado</span>` : ""}
    </div>`;

  if (item.phone && !item.editing) {
    return `
      <article class="pending-card">
        ${header}
        <div class="reminder-phone">
          <span>${escapeHtml(formatPhone(item.phone))}</span>
          <button class="link-button" type="button" data-reminder-edit="${id}">Cambiar</button>
        </div>
        <a class="${item.sentAt ? "secondary-button" : "primary-button"} reminder-send" href="${escapeHtml(whatsappUrl(item))}" target="_blank" rel="noopener" data-reminder-send="${id}">
          <i data-lucide="send"></i>
          ${item.sentAt ? "Reenviar por WhatsApp" : "Enviar por WhatsApp"}
        </a>
      </article>`;
  }

  if (item.candidates.length && !item.editing) {
    const options = item.candidates
      .map((candidate, index) => `<button class="secondary-button" type="button" data-reminder-pick="${id}" data-candidate="${index}">${escapeHtml(candidate.name)}</button>`)
      .join("");

    return `
      <article class="pending-card">
        ${header}
        <p class="reminder-question">¿Cual ${escapeHtml(item.client)} es?</p>
        <div class="reminder-options">
          ${options}
          <button class="secondary-button" type="button" data-reminder-edit="${id}">Otra</button>
        </div>
      </article>`;
  }

  return `
    <article class="pending-card">
      ${header}
      <form class="reminder-form" data-reminder-form="${id}">
        <label>Nombre<input name="name" value="${escapeHtml(item.client)}" autocomplete="off" required></label>
        <label>Celular<input name="phone" type="tel" inputmode="tel" placeholder="223 512 3456" value="${item.phone ? escapeHtml(item.phone.slice(3)) : ""}" required></label>
        ${item.error ? `<p class="reminder-error">${escapeHtml(item.error)}</p>` : ""}
        <button class="primary-button" type="submit"><i data-lucide="save"></i> Guardar celular</button>
      </form>
    </article>`;
}

function findReminder(eventId) {
  return reminders.items.find((item) => item.eventId === eventId);
}

function handleReminderClick(event) {
  const send = event.target.closest("[data-reminder-send]");
  const pick = event.target.closest("[data-reminder-pick]");
  const edit = event.target.closest("[data-reminder-edit]");

  if (send) {
    const item = findReminder(send.dataset.reminderSend);
    // No se frena el link: WhatsApp se abre y en paralelo se registra el envio.
    postReminderWrite({ action: "markReminderSent", eventId: item.eventId, date: reminders.date, client: item.client, phone: item.phone });
    item.sentAt = new Date().toISOString();
    window.setTimeout(renderReminders, 300);
    return;
  }

  if (pick) {
    const item = findReminder(pick.dataset.reminderPick);
    const candidate = item.candidates[Number(pick.dataset.candidate)];
    postReminderWrite({ action: "saveClientPhone", name: candidate.name, phone: candidate.phone, eventId: item.eventId, date: reminders.date, client: item.client });
    item.phone = candidate.phone;
    item.candidates = [];
    renderReminders();
    return;
  }

  if (edit) {
    findReminder(edit.dataset.reminderEdit).editing = true;
    renderReminders();
    els.reminderList.querySelector(`[data-reminder-form="${CSS.escape(edit.dataset.reminderEdit)}"] [name="phone"]`)?.focus();
  }
}

function handleReminderSubmit(event) {
  const form = event.target.closest("[data-reminder-form]");

  if (!form) {
    return;
  }

  event.preventDefault();
  const item = findReminder(form.dataset.reminderForm);
  const name = clean(form.elements.name.value);
  const phone = normalizeArPhone(form.elements.phone.value);

  if (!phone) {
    item.error = "Revisa el numero: tiene que tener la caracteristica, ej. 223 512 3456.";
    renderReminders();
    return;
  }

  postReminderWrite({ action: "saveClientPhone", name, phone, eventId: item.eventId, date: reminders.date, client: item.client });
  item.phone = phone;
  item.candidates = [];
  item.editing = false;
  item.error = "";
  renderReminders();
}

function postReminderWrite(fields) {
  const formData = new FormData();
  Object.entries(fields).forEach(([key, value]) => formData.set(key, value || ""));
  submitToHiddenFrame(getApiUrl(), formData);
}

function whatsappUrl(item) {
  return `https://wa.me/${item.phone}?text=${encodeURIComponent(reminderMessage(item, reminders.date))}`;
}

// Clientas guardadas desde Avisos (hoja oculta "Clientes"). La planilla es publica,
// asi que se lee como CSV sin pasar por el Apps Script.
const clients = { items: [], status: "idle" };
let clientsLoadId = 0;

async function loadClients() {
  const loadId = ++clientsLoadId;
  if (!clients.items.length) {
    clients.status = "loading";
    renderClients();
  }

  try {
    const url = `https://docs.google.com/spreadsheets/d/${SPREADSHEET_ID}/gviz/tq?tqx=out:csv&sheet=Clientes&cacheBust=${Date.now()}`;
    const response = await fetch(url, { cache: "no-store" });
    if (!response.ok) {
      throw new Error("No se pudo leer la lista de clientas.");
    }
    const rows = parseCsv(await response.text()).slice(1);
    if (loadId !== clientsLoadId) {
      return;
    }

    const byName = new Map();
    rows
      .map(([name, phone]) => ({ name: clean(name), phone: clean(phone).replace(/\D/g, "") }))
      .filter((client) => client.name && client.phone)
      .forEach((client) => byName.set(normalize(client.name), client));

    clients.items = [...byName.values()].sort((a, b) => a.name.localeCompare(b.name, "es", { sensitivity: "base" }));
    clients.status = "ready";
  } catch (error) {
    if (loadId !== clientsLoadId) {
      return;
    }
    clients.status = clients.items.length ? "ready" : "error";
  }

  renderClients();
}

function renderClients() {
  const query = normalize(els.clientSearch.value);
  const digits = els.clientSearch.value.replace(/\D/g, "");
  const visible = clients.items.filter(
    (client) => !query || normalize(client.name).includes(query) || (digits && client.phone.includes(digits)),
  );

  els.clientCount.textContent = clients.status === "ready" ? `${clients.items.length} guardadas` : "";

  if (clients.status === "loading") {
    els.clientList.innerHTML = `<div class="empty-state">Cargando clientas...</div>`;
    return;
  }

  if (clients.status === "error") {
    els.clientList.innerHTML = `<div class="empty-state">No se pudo leer la lista. Probá de nuevo en un rato.</div>`;
    return;
  }

  if (!clients.items.length) {
    els.clientList.innerHTML = `<div class="empty-state">Todavía no hay clientas guardadas.</div>`;
    return;
  }

  if (!visible.length) {
    els.clientList.innerHTML = `<div class="empty-state">Ninguna clienta coincide con la búsqueda.</div>`;
    return;
  }

  els.clientList.innerHTML = visible
    .map(
      (client) => `
        <div class="client-row">
          <span class="mv-avatar" aria-hidden="true">${escapeHtml(client.name.charAt(0).toUpperCase())}</span>
          <div class="client-main">
            <strong>${escapeHtml(client.name)}</strong>
            <span>${escapeHtml(formatPhone(client.phone))}</span>
          </div>
          <a class="icon-button client-wa" href="https://wa.me/${encodeURIComponent(client.phone)}" target="_blank" rel="noopener" aria-label="Escribirle a ${escapeHtml(client.name)} por WhatsApp">
            <i data-lucide="message-circle"></i>
          </a>
        </div>`,
    )
    .join("");

  if (window.lucide) {
    window.lucide.createIcons();
  }
}

function reminderTemplate() {
  try {
    return localStorage.getItem(TEMPLATE_KEY) || REMINDER_TEMPLATE;
  } catch {
    return REMINDER_TEMPLATE;
  }
}

function reminderMessage(item, dateValue) {
  const [hours, minutes] = item.time.split(":");
  const hora = minutes === "00" ? `${Number(hours)}hs` : `${Number(hours)}:${minutes}hs`;
  return reminderTemplate()
    .replace(/{nombre}/gi, item.client.split(" ")[0])
    .replace(/{cuando}/gi, reminderDayLabel(dateValue))
    .replace(/{hora}/gi, hora)
    .replace(/{servicio}/gi, item.services || "tu turno");
}

function initReminderTemplate() {
  els.templateText.value = reminderTemplate();
  updateTemplateUi();

  els.templateText.addEventListener("input", () => {
    const value = els.templateText.value;
    try {
      if (value.trim() && value !== REMINDER_TEMPLATE) {
        localStorage.setItem(TEMPLATE_KEY, value);
      } else {
        localStorage.removeItem(TEMPLATE_KEY);
      }
    } catch {
      // Sin almacenamiento (modo privado): el mensaje vale solo mientras la app esta abierta.
    }
    updateTemplateUi();
  });

  els.templateTags.forEach((button) => {
    button.addEventListener("click", () => {
      const field = els.templateText;
      const start = field.selectionStart ?? field.value.length;
      const end = field.selectionEnd ?? field.value.length;
      field.setRangeText(button.dataset.tag, start, end, "end");
      field.focus();
      field.dispatchEvent(new Event("input"));
    });
  });

  els.templateReset.addEventListener("click", () => {
    els.templateText.value = REMINDER_TEMPLATE;
    els.templateText.dispatchEvent(new Event("input"));
  });
}

function updateTemplateUi() {
  const custom = reminderTemplate() !== REMINDER_TEMPLATE;
  els.templateState.textContent = custom ? "Personalizado" : "Original";
  els.templateState.classList.toggle("is-custom", custom);
  els.templateReset.hidden = !custom;
  const sample = reminders.items[0] || { client: "Cata", time: "17:00", services: "semi" };
  els.templatePreview.textContent = reminderMessage(sample, reminders.date || offsetDateValue(1));
}

function reminderDayLabel(dateValue) {
  if (dateValue === offsetDateValue(0)) return "hoy";
  if (dateValue === offsetDateValue(1)) return "mañana";
  const [year, month, day] = dateValue.split("-").map(Number);
  const date = new Date(year, month - 1, day);
  return `el ${date.toLocaleDateString("es-AR", { weekday: "long" })} ${day}/${month}`;
}

// Mismo criterio que el Apps Script: 549 + caracteristica + numero.
function normalizeArPhone(value) {
  let digits = String(value || "").replace(/\D/g, "");

  if (digits.startsWith("54") && digits.length >= 12) {
    digits = digits.slice(2);
    if (digits.startsWith("9")) digits = digits.slice(1);
  }

  if (digits.startsWith("0")) {
    digits = digits.slice(1);
  }

  if (digits.length === 12) {
    for (let areaLength = 2; areaLength <= 4; areaLength += 1) {
      if (digits.substr(areaLength, 2) === "15") {
        digits = digits.slice(0, areaLength) + digits.slice(areaLength + 2);
        break;
      }
    }
  }

  return digits.length === 10 ? `549${digits}` : "";
}

function formatPhone(phone) {
  return phone.startsWith("549") ? `+54 9 ${phone.slice(3)}` : phone;
}

function getFilteredRows() {
  return state.rows.filter((row) => {
    const matchesMonth = state.filters.month === "all" || row.monthKey === state.filters.month;
    const matchesCategory = state.filters.category === "all" || row.category === state.filters.category;
    const matchesMethod = state.filters.method === "all" || row.method === state.filters.method;
    const matchesSearch = !state.filters.search || row.searchable.includes(state.filters.search);

    return matchesMonth && matchesCategory && matchesMethod && matchesSearch;
  });
}

function renderKpis(rows) {
  const paidRows = rows.filter((row) => row.amount > 0);
  const total = sum(paidRows, "amount");
  const cash = sum(paidRows.filter((row) => normalize(row.method).includes("efectivo")), "amount");
  const transfer = sum(paidRows.filter((row) => normalize(row.method).includes("transferencia")), "amount");

  els.totalRevenue.textContent = formatMoney(total);
  els.jobCount.textContent = paidRows.length.toLocaleString("es-AR");
  els.avgTicket.textContent = formatMoney(paidRows.length ? total / paidRows.length : 0);
  els.cashTotal.textContent = formatMoney(cash);
  els.transferTotal.textContent = formatMoney(transfer);

  const other = Math.max(total - cash - transfer, 0);
  els.methodSplit.innerHTML = total
    ? [
        ["transfer", transfer, "Transferencia"],
        ["cash", cash, "Efectivo"],
        ["other", other, "Otros"],
      ]
        .filter(([, value]) => value > 0)
        .map(([kind, value, label]) => `<span class="split-${kind}" style="flex-grow:${value}" title="${label}: ${formatMoney(value)}"></span>`)
        .join("")
    : "";
  els.splitNote.textContent = total && other ? `${formatMoney(other)} sin metodo de pago o con otro metodo` : "";
}

function renderCategoryChart(rows) {
  const totals = groupTotals(rows.filter((row) => row.amount > 0), "category").slice(0, 8);
  const max = Math.max(...totals.map((item) => item.total), 1);

  els.categoryTotal.textContent = `${totals.length} categorias`;
  els.categoryChart.innerHTML = totals.length
    ? totals
        .map((item) => {
          const width = Math.max((item.total / max) * 100, 4);
          return `
            <div class="bar-row">
              <strong>${escapeHtml(item.label)}</strong>
              <div class="bar-track" aria-hidden="true"><div class="bar-fill" style="width:${width}%"></div></div>
              <span class="bar-value">${formatMoney(item.total)}</span>
            </div>
          `;
        })
        .join("")
    : `<div class="empty-state">No hay movimientos para estos filtros.</div>`;
}

function renderMonthlyChart(rows) {
  const totals = groupMonthlyTotals(rows.filter((row) => row.amount > 0));
  const max = Math.max(...totals.map((item) => item.total), 1);

  els.monthlyTotal.textContent = `${totals.length} meses`;
  els.monthlyChart.innerHTML = totals.length
    ? totals
        .map((item) => {
          const height = Math.max((item.total / max) * 100, 6);
          return `<div class="month-col" title="${escapeHtml(item.label)} - ${formatMoney(item.total)}"><div class="month-bar" style="height:${height}%"></div><span>${escapeHtml(shortMonth(item.label))}</span></div>`;
        })
        .join("")
    : `<div class="empty-state">Sin datos mensuales.</div>`;
  // Arranca mostrando los meses mas recientes.
  requestAnimationFrame(() => {
    els.monthlyChart.scrollLeft = els.monthlyChart.scrollWidth;
  });
}

function renderTable(rows) {
  els.visibleRows.textContent = `${rows.length.toLocaleString("es-AR")} registros`;
  renderMovementList(rows);

  if (!rows.length) {
    els.rowsTable.innerHTML = `<tr><td colspan="10" class="empty-state">No hay registros para mostrar.</td></tr>`;
    return;
  }

  els.rowsTable.innerHTML = rows
    .map(
      (row) => `
        <tr>
          <td data-label="Fecha">${escapeHtml(row.displayDate || "Sin fecha")}</td>
          <td data-label="Hora"${row.time ? "" : ' class="empty-cell"'}>${escapeHtml(row.time || "-")}</td>
          <td data-label="Cliente"${row.client ? "" : ' class="empty-cell"'}>${escapeHtml(row.client || "-")}</td>
          <td data-label="Hoja">${escapeHtml(row.sourceSheet)}</td>
          <td data-label="Categoria"><span class="pill">${escapeHtml(row.category)}</span></td>
          <td data-label="Descripcion">${escapeHtml(row.description)}</td>
          <td data-label="Metodo">${escapeHtml(row.method)}</td>
          <td class="amount-cell" data-label="Monto">${row.amount ? formatMoney(row.amount) : "-"}</td>
          <td data-label="Observaciones"${row.notes ? "" : ' class="empty-cell"'}>${escapeHtml(row.notes || "-")}</td>
          <td class="actions-cell">
            <span class="row-actions">
              <button class="table-action" type="button" data-row-action="edit" data-row-id="${escapeHtml(row.id)}" aria-label="Editar registro" title="Editar">
                <i data-lucide="pencil"></i>
              </button>
              <button class="table-action danger" type="button" data-row-action="delete" data-row-id="${escapeHtml(row.id)}" aria-label="Borrar registro" title="Borrar">
                <i data-lucide="trash-2"></i>
              </button>
            </span>
          </td>
        </tr>
      `,
    )
    .join("");

  if (window.lucide) {
    window.lucide.createIcons();
  }
}

function renderSheetMeta() {
  const bits = [];

  if (state.meta.sheetTotal) {
    bits.push(`Total en hoja: ${formatMoney(state.meta.sheetTotal)}`);
  }

  if (state.meta.dolarBlue) {
    bits.push(`Dolar blue: ${formatMoney(state.meta.dolarBlue, 0)}`);
  }

  bits.push(state.source === "apps-script" ? "Todas las hojas" : "Hojas publicas");

  els.sheetMeta.textContent = bits.join(" - ");
}

function renderMovementList(rows) {
  if (!rows.length) {
    els.movementList.innerHTML = `<div class="empty-state">No hay registros para mostrar.</div>`;
    return;
  }

  const groups = [];
  rows.forEach((row) => {
    const key = row.displayDate || "Sin fecha";
    const last = groups[groups.length - 1];
    if (last && last.key === key) {
      last.rows.push(row);
    } else {
      groups.push({ key, date: row.dateValue, rows: [row] });
    }
  });

  els.movementList.innerHTML = groups
    .map((group) => {
      const total = sum(group.rows, "amount");
      return `
        <section class="day-group">
          <header class="day-head">
            <h3>${escapeHtml(dayLabel(group.date, group.key))}</h3>
            <span>${formatMoney(total)}</span>
          </header>
          <div class="day-rows">${group.rows.map(renderMovementRow).join("")}</div>
        </section>
      `;
    })
    .join("");

  if (window.lucide) {
    window.lucide.createIcons();
  }
}

function renderMovementRow(row) {
  const title = row.client || row.description;
  const subtitle = [row.client ? row.description : "", row.category].filter((part) => part && part !== "Sin descripcion").join(" · ");
  const meta = [row.time, row.method].filter(Boolean).join(" · ");
  const missingMethod = row.method === "Sin metodo";
  const initial = (title || "?").trim().charAt(0).toUpperCase();
  const id = escapeHtml(row.id);

  return `
    <details class="mv">
      <summary>
        <span class="mv-avatar" aria-hidden="true">${escapeHtml(initial)}</span>
        <span class="mv-main">
          <strong>${escapeHtml(title)}</strong>
          <span>${escapeHtml(subtitle)}</span>
        </span>
        <span class="mv-side">
          <strong>${row.amount ? formatMoney(row.amount) : "-"}</strong>
          <span class="${missingMethod ? "mv-warn" : ""}">${escapeHtml(meta)}</span>
        </span>
      </summary>
      <div class="mv-more">
        <dl>
          <div><dt>Hoja</dt><dd>${escapeHtml(row.sourceSheet)}</dd></div>
          ${row.notes ? `<div><dt>Notas</dt><dd>${escapeHtml(row.notes)}</dd></div>` : ""}
        </dl>
        <div class="mv-actions">
          <button class="secondary-button" type="button" data-row-action="edit" data-row-id="${id}"><i data-lucide="pencil"></i> Editar</button>
          <button class="secondary-button danger-button" type="button" data-row-action="delete" data-row-id="${id}"><i data-lucide="trash-2"></i> Borrar</button>
        </div>
      </div>
    </details>
  `;
}

function dayLabel(date, fallback) {
  if (!(date instanceof Date) || Number.isNaN(date.getTime()) || date.getFullYear() < 2000) {
    return fallback;
  }

  const value = dateToInputValue(date);
  if (value === offsetDateValue(0)) return "Hoy";
  if (value === offsetDateValue(-1)) return "Ayer";
  const label = date.toLocaleDateString("es-AR", { weekday: "long", day: "numeric", month: "long" });
  return label.charAt(0).toUpperCase() + label.slice(1);
}

function shortMonth(label) {
  const match = String(label).match(/^(\p{L}{3})\p{L}*\s+de\s+\d{2}(\d{2})$/u);
  return match ? `${match[1]} ${match[2]}` : label;
}

// Selectores de un toque: cada <select data-chips> se muestra como botones y sigue siendo el valor del formulario.
function initChips() {
  document.querySelectorAll("select[data-chips]").forEach((select) => {
    const group = document.createElement("div");
    group.className = "chips";
    group.setAttribute("role", "radiogroup");
    group.setAttribute("aria-labelledby", select.getAttribute("aria-labelledby"));
    group.innerHTML = [...select.options]
      .map((option) => `<button class="chip" type="button" role="radio" data-value="${escapeHtml(option.value)}">${escapeHtml(option.textContent)}</button>`)
      .join("");
    group.addEventListener("click", (event) => {
      const chip = event.target.closest(".chip");
      if (!chip) return;
      select.value = chip.dataset.value;
      select.dispatchEvent(new Event("change", { bubbles: true }));
      syncChips();
    });
    group.addEventListener("keydown", (event) => {
      const step = { ArrowRight: 1, ArrowDown: 1, ArrowLeft: -1, ArrowUp: -1 }[event.key];
      if (!step) return;
      event.preventDefault();
      const options = [...select.options];
      const next = (select.selectedIndex + step + options.length) % options.length;
      select.value = options[next].value;
      syncChips();
      group.querySelectorAll(".chip")[next].focus();
    });
    select.insertAdjacentElement("afterend", group);
  });
  syncChips();
}

function syncChips() {
  document.querySelectorAll("select[data-chips]").forEach((select) => {
    select.nextElementSibling.querySelectorAll(".chip").forEach((chip) => {
      const checked = chip.dataset.value === select.value;
      chip.classList.toggle("active", checked);
      chip.setAttribute("aria-checked", String(checked));
      chip.tabIndex = checked ? 0 : -1;
    });
  });
}

// El encabezado se vuelve translucido con una linea fina cuando el contenido pasa por debajo.
function initHeaderScroll() {
  const update = () => els.header.classList.toggle("scrolled", window.scrollY > 4);
  window.addEventListener("scroll", update, { passive: true });
  update();
}

function prefersReducedMotion() {
  return window.matchMedia("(prefers-reduced-motion: reduce)").matches;
}

function jsonp(url, params = {}) {
  return new Promise((resolve, reject) => {
    const callbackName = `emmeCallback${Date.now()}${Math.round(Math.random() * 100000)}`;
    const script = document.createElement("script");
    const target = new URL(url);

    Object.entries({ ...params, callback: callbackName }).forEach(([key, value]) => {
      target.searchParams.set(key, value);
    });

    const timeout = window.setTimeout(() => {
      cleanup();
      reject(new Error("Apps Script tardo demasiado en responder."));
    }, 15000);

    function cleanup() {
      window.clearTimeout(timeout);
      delete window[callbackName];
      script.remove();
    }

    window[callbackName] = (data) => {
      cleanup();
      resolve(data);
    };

    script.onerror = () => {
      cleanup();
      reject(new Error("No se pudo conectar con Apps Script."));
    };

    script.src = target.toString();
    document.body.appendChild(script);
  });
}

function parseCsv(text) {
  const rows = [];
  let row = [];
  let cell = "";
  let quoted = false;

  for (let i = 0; i < text.length; i += 1) {
    const char = text[i];
    const next = text[i + 1];

    if (char === '"' && quoted && next === '"') {
      cell += '"';
      i += 1;
    } else if (char === '"') {
      quoted = !quoted;
    } else if (char === "," && !quoted) {
      row.push(cell);
      cell = "";
    } else if ((char === "\n" || char === "\r") && !quoted) {
      if (char === "\r" && next === "\n") {
        i += 1;
      }
      row.push(cell);
      rows.push(row);
      row = [];
      cell = "";
    } else {
      cell += char;
    }
  }

  if (cell || row.length) {
    row.push(cell);
    rows.push(row);
  }

  return rows;
}

function parseSheetDate(value, sourceSheet = "") {
  const cleanValue = clean(value).replace(/\s+/g, "");
  const match = cleanValue.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);

  if (!match) {
    return null;
  }

  const first = Number(match[1]);
  const second = Number(match[2]);
  const rawYear = Number(match[3]);
  const year = rawYear < 100 ? 2000 + rawYear : rawYear;
  const sheetMonth = monthNumberFromSheetName(sourceSheet);
  let day = first;
  let month = second - 1;

  if (sheetMonth && first === sheetMonth && second !== sheetMonth) {
    day = second;
    month = first - 1;
  } else if (sheetMonth && second === sheetMonth) {
    day = first;
    month = second - 1;
  }

  const date = new Date(year, month, day);

  return Number.isNaN(date.getTime()) ? null : date;
}

function monthNumberFromSheetName(sourceSheet) {
  const months = {
    enero: 1,
    febrero: 2,
    marzo: 3,
    abril: 4,
    mayo: 5,
    junio: 6,
    julio: 7,
    agosto: 8,
    septiembre: 9,
    octubre: 10,
    noviembre: 11,
    diciembre: 12,
  };
  const key = normalize(sourceSheet).split(" ")[0];

  return months[key] || 0;
}

function sheetFallbackDate(sourceSheet) {
  const month = monthNumberFromSheetName(sourceSheet);

  if (!month) {
    return null;
  }

  const yearMatch = normalize(sourceSheet).match(/\b(\d{2,4})\b/);
  const rawYear = yearMatch ? Number(yearMatch[1]) : 25;
  const year = rawYear < 100 ? 2000 + rawYear : rawYear;

  return new Date(year, month - 1, 1);
}

function compareByRecency(a, b) {
  const byDate = b.dateValue - a.dateValue;
  if (byDate !== 0) {
    return byDate;
  }
  // Mismo dia: el ultimo servicio cargado (fila mas alta en la hoja) va primero.
  return (b.rowNumber || 0) - (a.rowNumber || 0);
}

function formatTableDate(date) {
  if (!(date instanceof Date) || Number.isNaN(date.getTime())) {
    return "";
  }

  return date.toLocaleDateString("es-AR", {
    day: "2-digit",
    month: "2-digit",
    year: "2-digit",
  });
}

function parseMoney(value) {
  if (value === undefined || value === null) {
    return 0;
  }

  const normalized = String(value).replace(/[^\d,.-]/g, "").replace(/,/g, "");
  const parsed = Number(normalized);

  return Number.isFinite(parsed) ? parsed : 0;
}

function groupTotals(rows, field) {
  const map = new Map();

  rows.forEach((row) => {
    const key = row[field] || "Sin dato";
    map.set(key, (map.get(key) || 0) + row.amount);
  });

  return [...map.entries()]
    .map(([label, total]) => ({ label, total }))
    .sort((a, b) => b.total - a.total);
}

function groupMonthlyTotals(rows) {
  const map = new Map();

  rows.forEach((row) => {
    const key = row.monthKey || "sin-fecha";
    if (!map.has(key)) {
      map.set(key, { label: row.monthLabel || "Sin fecha", total: 0, sort: key });
    }
    map.get(key).total += row.amount;
  });

  return [...map.values()].sort((a, b) => a.sort.localeCompare(b.sort));
}

function fillSelect(select, options, selectedValue) {
  select.innerHTML = options.map((option) => `<option value="${escapeHtml(option.value)}">${escapeHtml(option.label)}</option>`).join("");
  select.value = options.some((option) => option.value === selectedValue) ? selectedValue : "all";
}

function setStatus(type, message) {
  els.statusDot.className = `status-dot ${type === "ready" ? "ready" : type === "error" ? "error" : ""}`;
  els.statusText.textContent = message;
  els.refreshButton.classList.toggle("is-loading", type === "loading");
}

function sum(rows, field) {
  return rows.reduce((total, row) => total + (Number(row[field]) || 0), 0);
}

function uniqueSorted(values) {
  return [...new Set(values.filter(Boolean))].sort((a, b) => a.localeCompare(b, "es"));
}

function uniqueBy(items, key) {
  const seen = new Set();
  return items.filter((item) => {
    if (seen.has(item[key])) {
      return false;
    }
    seen.add(item[key]);
    return true;
  });
}

function toOption(value) {
  return { value, label: value };
}

function clean(value) {
  return String(value ?? "").trim();
}

function normalize(value) {
  return clean(value)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toLowerCase();
}

function titleCase(value) {
  return clean(value)
    .toLowerCase()
    .replace(/\s+/g, " ")
    .replace(/(^|\s)([a-zA-Z\u00C0-\u017F])/g, (_, space, letter) => `${space}${letter.toUpperCase()}`);
}

function canonicalizeMethod(value) {
  const normalized = normalize(value);

  if (!normalized) {
    return "";
  }

  if (normalized.startsWith("efec")) {
    return "Efectivo";
  }

  if (normalized.startsWith("transf")) {
    return "Transferencia";
  }

  if (normalized.includes("tarjeta") || normalized.includes("debito")) {
    return "Tarjeta de debito";
  }

  return titleCase(clean(value));
}

function formatMoney(value, digits = 0) {
  const amount = Number(value) || 0;
  const formatted = new Intl.NumberFormat("en-US", {
    minimumFractionDigits: digits,
    maximumFractionDigits: digits,
  }).format(amount);

  return `$${formatted}`;
}

function formatDateTime(date) {
  return date.toLocaleString("es-AR", {
    dateStyle: "short",
    timeStyle: "short",
  });
}

function todayInputValue() {
  const now = new Date();
  const year = now.getFullYear();
  const month = String(now.getMonth() + 1).padStart(2, "0");
  const day = String(now.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function dateToInputValue(date) {
  if (!(date instanceof Date) || Number.isNaN(date.getTime()) || date.getFullYear() < 2000) {
    return "";
  }

  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const day = String(date.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function currentMonthKey() {
  const now = new Date();
  return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}`;
}

function escapeHtml(value) {
  return clean(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

if ("serviceWorker" in navigator) {
  window.addEventListener("load", () => {
    navigator.serviceWorker.register("sw.js").catch(() => {});
  });
}
