"use strict";
/* The frontend hardcodes NOTHING about the data source.
   Every header, KPI card and chart below is generated from
   GET /api/schema + /api/stats responses — whether the source
   is a SQLite DB, an Excel/CSV file or a Google Sheet. */

const $ = (s) => document.querySelector(s);
let currentTable = null;
let schemaCache = [];
let searchTimer = null;
let currentSource = null;
/* Browser-only CSV import state: parsed locally in this tab, never sent
   to the server. Shape: {name, headers, rows, kinds, fileName, truncated} */
let clientCsv = null;
const CLIENT_CSV_MAX_BYTES = 10 * 1024 * 1024;
const CLIENT_CSV_MAX_ROWS = 50000;

const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) =>
  ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

const fmtMoney = (v) =>
  v == null ? "—" : "RM " + Number(v).toLocaleString("en-MY", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const fmtNum = (v) =>
  v == null ? "—" : Number(v).toLocaleString("en-MY", { maximumFractionDigits: 2 });
const isMoneyCol = (name) => /amount|balance|price|cost|salary|budget|spent|total|revenue|income/i.test(name);
const fmtFor = (col, v) => (col.kind === "numeric" ? (isMoneyCol(col.name) ? fmtMoney(v) : fmtNum(v)) : String(v ?? "—"));

async function getJSON(url) {
  const r = await fetch(url);
  if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || r.statusText);
  return r.json();
}
async function postJSON(url, body = {}) {
  const r = await fetch(url, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) });
  if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || r.statusText);
  return r.json();
}
const SOURCE_ICONS = { sqlite: "🗄️", file: "📗", google: "📊", "browser-csv": "🔒" };

function renderSource(src) {
  if (!src) return;
  currentSource = src;
  $("#sourceBadge").textContent = `${SOURCE_ICONS[src.type] || "📁"} ${src.label}`;
  const synced = src.last_synced ? ` · last synced ${new Date(src.last_synced).toLocaleString("en-MY")}` : "";
  $("#sourceDetail").textContent =
    (src.type === "google" ? `Google Sheet: ${src.detail}`
      : src.type === "browser-csv" ? src.detail : `File: ${src.detail}`) + synced;
  if (src.type === "google" && !$("#googleUrl").value) $("#googleUrl").value = src.detail || "";
}
function showSourceError(msg) {
  const el = $("#sourceError");
  el.textContent = "⚠️ " + msg;
  el.hidden = false;
}
function clearSourceError() { $("#sourceError").hidden = true; }

/* === BROWSER CSV IMPORT (pure, node-testable) START === */
/* Parses a CSV entirely in the browser. Cells are data only: they are
   never executed, escaped (esc()) when rendered, and neutralized on
   export so a cell starting with = + - @ can't become a spreadsheet
   formula ("CSV/formula injection") when the export is opened later. */
const _CSV_ISO_RE = /^\d{4}[-/]\d{1,2}([-/]\d{1,2})?([ T]\d{1,2}:\d{2}.*)?$/;
const _CSV_US_RE = /^\d{1,2}[-/]\d{1,2}[-/]\d{2,4}$/;
const _CSV_MONEY_WORDS = ["amount", "balance", "price", "cost", "salary", "budget", "spent", "total", "revenue", "income", "value", "fee", "charge"];
const _CSV_MAX_ROWS_PURE = 50000;

function csvTryFloat(v) {
  if (typeof v === "number") return v;
  if (v == null || typeof v === "boolean") return NaN;
  const s = String(v).trim().replace(/,/g, "").replace(/^(RM|MYR|\$|£|€)\s*/i, "").replace(/%$/, "");
  return s === "" ? NaN : Number(s);
}
function csvIsDateVal(v) {
  return typeof v === "string" && (_CSV_ISO_RE.test(v.trim()) || _CSV_US_RE.test(v.trim()));
}
function classifyCsvColumn(values) {
  const sample = values.filter((v) => v !== null && v !== "" && v !== undefined).slice(0, 200);
  if (!sample.length) return "text";
  if (sample.every(csvIsDateVal)) return "date";
  if (sample.every((v) => !Number.isNaN(csvTryFloat(v)))) return "numeric";
  return "text";
}
function safeCsvHeaders(raw) {
  const seen = new Map(), out = [];
  raw.forEach((h, i) => {
    let name = String(h ?? "").replace(/\s+/g, " ").trim() || `column_${i + 1}`;
    if (seen.has(name)) { const n = seen.get(name) + 1; seen.set(name, n); name = `${name}_${n}`; }
    else seen.set(name, 1);
    out.push(name);
  });
  return out;
}
/* CSV text -> {headers, rows, truncated}. Handles BOM, quoted commas,
   "" escaped quotes, and newlines inside quoted fields. */
function parseCsvText(text) {
  let t = String(text ?? "");
  if (t.charCodeAt(0) === 0xFEFF) t = t.slice(1);
  const rows = [];
  let row = [], field = "", inQuotes = false;
  for (let i = 0; i < t.length; i++) {
    const ch = t[i];
    if (inQuotes) {
      if (ch === '"') {
        if (t[i + 1] === '"') { field += '"'; i++; } else inQuotes = false;
      } else field += ch;
    } else if (ch === '"' && field === "") {
      inQuotes = true;
    } else if (ch === ",") {
      row.push(field); field = "";
    } else if (ch === "\r" || ch === "\n") {
      if (ch === "\r" && t[i + 1] === "\n") i++;
      row.push(field); field = ""; rows.push(row); row = [];
    } else field += ch;
  }
  if (inQuotes) throw new Error("CSV has an unclosed quote (\") — the file may be truncated or malformed.");
  if (field !== "" || row.length) { row.push(field); rows.push(row); }
  const nonEmpty = rows.filter((r) => r.some((c) => String(c).trim() !== ""));
  if (!nonEmpty.length) return null;
  const width = Math.max(...nonEmpty.map((r) => r.length));
  const headers = safeCsvHeaders(Array.from({ length: width }, (_, i) => nonEmpty[0][i] ?? ""));
  const truncated = nonEmpty.length - 1 > _CSV_MAX_ROWS_PURE;
  const dataRows = nonEmpty.slice(1, 1 + _CSV_MAX_ROWS_PURE).map((r) =>
    Array.from({ length: width }, (_, i) => {
      const v = String(r[i] ?? "").trim();
      if (v === "") return null;
      const n = csvTryFloat(v);
      return Number.isNaN(n) ? v : n;
    }));
  return { headers, rows: dataRows, truncated };
}
function computeCsvStats(name, headers, rows, kinds) {
  const columns = headers.map((colName, i) => {
    const values = rows.map((r) => r[i]);
    const present = values.filter((v) => v !== null && v !== undefined && v !== "");
    const distinct = new Set(present.map((v) => String(v))).size;
    const col = { name: colName, kind: kinds[i], type: colName && kinds[i] === "numeric" ? "REAL" : "TEXT",
      count: present.length, null_count: rows.length - present.length, distinct_count: distinct, pk: false, notnull: false };
    if (col.kind === "numeric" && present.length) {
      const nums = present.map(csvTryFloat);
      col.sum = nums.reduce((a, b) => a + b, 0);
      col.avg = col.sum / nums.length;
      col.min = Math.min(...nums); col.max = Math.max(...nums);
    } else {
      const freq = new Map();
      present.forEach((v) => freq.set(String(v), (freq.get(String(v)) || 0) + 1));
      col.top_values = [...freq.entries()].map(([value, count]) => ({ value, count })).sort((a, b) => b.count - a.count).slice(0, 8);
    }
    return col;
  });
  const score = (c) => {
    const n = c.name.toLowerCase();
    return ((n === "id" || n.endsWith("_id")) ? -50 : 0)
      + (_CSV_MONEY_WORDS.some((w) => n.includes(w)) ? 40 : 0)
      + (c.distinct_count > 10 ? 5 : 0);
  };
  const numericCols = columns.filter((c) => c.kind === "numeric" && c.count > 0);
  const numericCol = numericCols.length ? numericCols.reduce((b, c) => (score(c) > score(b) ? c : b)).name : null;
  const dateCol = columns.find((c) => c.kind === "date")?.name || null;
  let series = [];
  if (dateCol && numericCol) {
    const di = headers.indexOf(dateCol), ni = headers.indexOf(numericCol);
    const by = new Map();
    for (const r of rows) {
      if (r[di] == null) continue;
      const key = String(r[di]);
      const num = csvTryFloat(r[ni]);
      by.set(key, (by.get(key) || 0) + (Number.isNaN(num) ? 0 : num));
    }
    series = [...by.entries()].sort(([a], [b]) => a.localeCompare(b)).map(([label, value]) => ({ label, value }));
  }
  return { table: name, row_count: rows.length, columns, numeric_column: numericCol, date_column: dateCol, series };
}
/* Formula-injection guard for exported CSVs opened in Excel/Sheets */
function neutralizeCsvFormula(v) {
  const s = String(v ?? "");
  return /^[=+\-@\t\r]/.test(s) || /^\s*[=+\-@]/.test(s) ? "'" + s : s;
}
function buildCsvExport(headers, rows) {
  const cell = (v) => {
    const s = neutralizeCsvFormula(v == null ? "" : String(v));
    return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  };
  return [headers, ...rows].map((r) => r.map(cell).join(",")).join("\r\n") + "\r\n";
}
/* Validate a browser-import cache restored from localStorage (autoload on
   reopen). Returns a normalized clientCsv object or null; the stored shape
   is never trusted blindly (headers/rows checked, row cap re-applied,
   column-kind values whitelisted or recomputed). */
function normalizeClientCsvCache(obj) {
  if (!obj || typeof obj !== "object") return null;
  const headers = obj.headers, rowsIn = obj.rows;
  if (!Array.isArray(headers) || !headers.length ||
      !headers.every((h) => typeof h === "string" && h !== "")) return null;
  if (!Array.isArray(rowsIn) || !rowsIn.length ||
      !rowsIn.every((r) => Array.isArray(r))) return null;
  const rows = rowsIn.slice(0, _CSV_MAX_ROWS_PURE);
  const kinds = Array.isArray(obj.kinds) && obj.kinds.length === headers.length &&
      obj.kinds.every((k) => k === "numeric" || k === "date" || k === "text")
    ? obj.kinds.slice()
    : headers.map((_, i) => classifyCsvColumn(rows.map((r) => r[i])));
  return {
    name: String(obj.name || "csv_import"),
    fileName: String(obj.fileName || obj.name || "imported.csv"),
    headers: headers.slice(),
    rows,
    kinds,
    truncated: !!obj.truncated || rowsIn.length > _CSV_MAX_ROWS_PURE,
  };
}
/* === BROWSER CSV IMPORT (pure, node-testable) END === */

/* ---------------- load everything from the DB schema ---------------- */
/* Render the browser-imported CSV entirely from memory (no server data) */
function renderClientCsv() {
  clearSourceError();
  const src = { type: "browser-csv", label: "Browser CSV (local only)",
    detail: `${clientCsv.fileName} — parsed in your browser, not uploaded` };
  renderSource(src);
  $("#dbInfo").textContent =
    `Browser CSV: ${clientCsv.fileName} · 1 table · ${clientCsv.headers.length} headers (local only, not uploaded)`;
  $("#tableTabs").innerHTML =
    `<button class="tab active" data-table="${esc(clientCsv.name)}">${esc(clientCsv.name)}<small>${clientCsv.rows.length} rows · ${clientCsv.headers.length} headers</small></button>`;
  const stats = computeCsvStats(clientCsv.name, clientCsv.headers, clientCsv.rows, clientCsv.kinds);
  const q = $("#search").value.trim().toLowerCase();
  const matched = q ? clientCsv.rows.filter((r) => r.some((v) => String(v ?? "").toLowerCase().includes(q))) : clientCsv.rows;
  const data = { headers: clientCsv.headers, rows: matched.slice(0, 500), total: matched.length };
  renderKpis(stats);
  renderSchema(stats);
  renderCharts(stats);
  renderDataTable(stats, data);
  $("#lastUpdated").textContent = "Updated " + new Date().toLocaleTimeString("en-MY");
  const statusEl = $("#browserCsvStatus");
  if (statusEl) statusEl.textContent =
    `✓ ${clientCsv.fileName}: ${clientCsv.rows.length} rows parsed in your browser only — nothing uploaded` +
    (clientCsv.truncated ? ` (first ${CLIENT_CSV_MAX_ROWS} rows)` : "");
  $("#exportCsvBtn").disabled = false;
}

/* Remember the browser-imported CSV in THIS browser only (localStorage,
   never uploaded), so reopening the dashboard autoloads it without
   picking the file again. Switching back to a server source (upload /
   Google Sheet / sample / "Back to server data") clears the cache.
   Oversized imports stay session-only, like the docs site cache. */
const CLIENT_CSV_CACHE_KEY = "adiba_browser_csv_cache";
function saveClientCsvCache() {
  if (!clientCsv) return false;
  try {
    const text = JSON.stringify({
      name: clientCsv.name, fileName: clientCsv.fileName,
      headers: clientCsv.headers, rows: clientCsv.rows,
      truncated: clientCsv.truncated, kinds: clientCsv.kinds,
    });
    if (text.length > 4000000) return false;
    localStorage.setItem(CLIENT_CSV_CACHE_KEY, text);
    return true;
  } catch (e) { return false; /* storage unavailable/full — session only */ }
}
function clearClientCsvCache() {
  try { localStorage.removeItem(CLIENT_CSV_CACHE_KEY); } catch (e) { /* ignore */ }
}
function restoreClientCsvCache() {
  try {
    const raw = localStorage.getItem(CLIENT_CSV_CACHE_KEY);
    if (!raw) return false;
    const cached = normalizeClientCsvCache(JSON.parse(raw));
    if (!cached) { clearClientCsvCache(); return false; }
    clientCsv = cached;
    currentTable = cached.name;
    return true;
  } catch (e) { return false; }
}

function exitClientCsv() {
  clientCsv = null;
  clearClientCsvCache();
  $("#browserCsvStatus").textContent = "";
  $("#exportCsvBtn").disabled = true;
}

/* Autoload browser-import changes made in another tab of this dashboard. */
window.addEventListener("storage", (e) => {
  if (e.key !== CLIENT_CSV_CACHE_KEY) return;
  if (!restoreClientCsvCache()) { clientCsv = null; currentTable = null; }
  loadAll().catch(() => {});
});

async function loadAll() {
  if (clientCsv) return renderClientCsv();
  const schema = await getJSON("/api/schema");
  schemaCache = schema.tables;
  clearSourceError();
  renderSource(schema.source);
  const totalCols = schema.tables.reduce((n, t) => n + t.columns.length, 0);
  const srcLabel = schema.source ? `${schema.source.label}: ${schema.source.detail}` : schema.database;
  $("#dbInfo").textContent = `${srcLabel} · ${schema.tables.length} tables/sheets · ${totalCols} headers auto-detected`;

  if (!schema.tables.length) {
    $("#tableTabs").innerHTML = '<p class="empty">No tables/sheets found in this source yet — connect a Google Sheet or upload an Excel file above.</p>';
    return;
  }
  if (!schema.tables.some((t) => t.name === currentTable)) currentTable = schema.tables[0].name;

  // Table/sheet selector — built from discovered tables
  $("#tableTabs").innerHTML = schema.tables
    .map((t) => `<button class="tab ${t.name === currentTable ? "active" : ""}" data-table="${esc(t.name)}">${esc(t.name)}<small>${t.row_count} rows · ${t.columns.length} headers</small></button>`)
    .join("");
  document.querySelectorAll(".tab").forEach((b) => b.addEventListener("click", () => { currentTable = b.dataset.table; loadAll(); }));

  const [stats, data] = await Promise.all([
    getJSON(`/api/stats?name=${encodeURIComponent(currentTable)}`),
    getJSON(`/api/table?name=${encodeURIComponent(currentTable)}&limit=100&q=${encodeURIComponent($("#search").value)}`),
  ]);
  renderKpis(stats);
  renderSchema(stats);
  renderCharts(stats);
  renderDataTable(stats, data);
  $("#lastUpdated").textContent = "Updated " + new Date().toLocaleTimeString("en-MY");
}

/* ---------------- KPI cards: one pair per numeric header ---------------- */
function renderKpis(stats) {
  // KPI for every numeric header, except surrogate PK/id columns
  let numeric = stats.columns.filter((c) => c.kind === "numeric" && c.count > 0 && !c.pk && !/(^id$|_id$)/i.test(c.name));
  if (!numeric.length) numeric = stats.columns.filter((c) => c.kind === "numeric" && c.count > 0);
  const cards = numeric.flatMap((c) => [
    `<div class="kpi"><div class="label">Σ Total · ${esc(c.name)}</div><div class="value">${esc(fmtFor(c, c.sum))}</div><div class="sub">min ${esc(fmtFor(c, c.min))} · max ${esc(fmtFor(c, c.max))}</div></div>`,
    `<div class="kpi"><div class="label">Ø Average · ${esc(c.name)}</div><div class="value">${esc(fmtFor(c, c.avg))}</div><div class="sub">${c.count} values · ${c.distinct_count} distinct</div></div>`,
  ]);
  $("#kpiRow").innerHTML = cards.join("") ||
    `<div class="kpi"><div class="label">Rows</div><div class="value">${stats.row_count}</div><div class="sub">${esc(currentTable)}</div></div>`;
}

/* ---------------- Schema panel: the headers themselves ---------------- */
function renderSchema(stats) {
  $("#schemaTable tbody").innerHTML = stats.columns.map((c, i) => `<tr>
    <td>${i + 1}</td><td><strong>${esc(c.name)}</strong></td><td>${esc(c.type || "—")}</td>
    <td><span class="pill ${c.kind === "text" ? "gray" : ""}">${esc(c.kind)}</span></td>
    <td>${c.pk ? "🔑" : ""}</td><td>${c.notnull ? "yes" : ""}</td>
    <td>${c.distinct_count}</td><td>${c.null_count}</td></tr>`).join("");
}

/* ---------------- Data table: <thead> from DB headers ---------------- */
function renderDataTable(stats, data) {
  const colByName = Object.fromEntries(stats.columns.map((c) => [c.name, c]));
  // Header row is generated purely from data.headers (sent by the server from the source)
  $("#dataTable thead").innerHTML = "<tr>" + data.headers
    .map((h) => `<th class="${colByName[h]?.kind === "numeric" ? "num" : ""}">${esc(h)}</th>`).join("") + "</tr>";
  $("#dataTable tbody").innerHTML = data.rows.length ? data.rows.map((row) => "<tr>" +
    row.map((v, i) => {
      const c = colByName[data.headers[i]];
      return `<td class="${c?.kind === "numeric" ? "num" : ""}">${esc(c ? fmtFor(c, v) : (v ?? ""))}</td>`;
    }).join("") + "</tr>").join("")
    : `<tr><td colspan="${data.headers.length}" class="empty">No rows${$("#search").value ? " match your search" : ""}</td></tr>`;
  $("#dataTitle").textContent = `Data · ${currentTable}`;
  $("#rowInfo").textContent = `Showing ${data.rows.length} of ${data.total} rows · ${data.headers.length} headers`;
}

/* ---------------- Charts: type detected from the schema ---------------- */
function renderCharts(stats) {
  // Bar chart 1: first text column with few distinct values (e.g. category)
  const cat = stats.columns.find((c) => c.kind === "text" && c.top_values?.length);
  const barTitle = $("#barChartTitle"), barCanvas = $("#barChart");
  if (cat) {
    barTitle.textContent = `${currentTable} by ${cat.name}`;
    drawBars(barCanvas, cat.top_values.map((t) => t.value), cat.top_values.map((t) => t.count));
  } else { barTitle.textContent = "Breakdown by category"; drawEmpty(barCanvas); }

  // Chart 2: prefer the time series (date + best numeric), else min/avg/max bars
  const num = stats.columns.find((c) => c.name === stats.numeric_column)
    || stats.columns.find((c) => c.kind === "numeric" && !c.pk);
  const altTitle = $("#lineChartTitle");
  if (stats.series?.length && stats.numeric_column) {
    altTitle.textContent = `${stats.numeric_column} over time (by ${stats.date_column})`;
    drawLine(barCanvas2(), stats.series.map((s) => s.label), stats.series.map((s) => s.value));
  } else if (num) {
    altTitle.textContent = `${num.name}: min / avg / max`;
    drawBars(barCanvas2(), topValues(stats, num), null, true);
  } else { altTitle.textContent = "Trend over time"; drawEmpty(barCanvas2()); }

  $("#chartHint").textContent = `Auto-detected: category=${cat?.name || "—"} · numeric=${num?.name || "—"} · date=${stats.date_column || "—"}`;
}
const barCanvas2 = () => $("#lineChart");
function topValues(stats, col) {
  // reuse distinct/min/max info: show top by count needs a query the API doesn't
  // do for numerics, so fall back to min→avg→max style bars
  return [ ["min", col.min], ["avg", col.avg], ["max", col.max] ].filter(([, v]) => v != null);
}

function setupCanvas(cv) {
  const dpr = window.devicePixelRatio || 1, w = cv.clientWidth || 600, h = cv.height;
  cv.width = w * dpr; cv.height = h * dpr;
  const ctx = cv.getContext("2d"); ctx.scale(dpr, dpr);
  return [ctx, w, h];
}
function drawEmpty(cv) {
  const [ctx, w, h] = setupCanvas(cv);
  ctx.fillStyle = "#6b7a8d"; ctx.font = "14px system-ui"; ctx.textAlign = "center";
  ctx.fillText("Not enough data for a chart with the current headers", w / 2, h / 2);
}
function drawBars(cv, labels, values, asPairs) {
  const pts = asPairs ? labels : null; // when asPairs, labels = [[k,v],...]
  const labs = pts ? pts.map((p) => p[0]) : labels;
  const vals = pts ? pts.map((p) => Number(p[1]) || 0) : values;
  if (!vals.length) return drawEmpty(cv);
  const [ctx, w, h] = setupCanvas(cv);
  const pad = { l: 48, r: 12, t: 14, b: 34 }, max = Math.max(...vals, 1) * 1.1;
  const bw = (w - pad.l - pad.r) / vals.length;
  ctx.strokeStyle = "#e2e8f0"; ctx.beginPath(); ctx.moveTo(pad.l, pad.t); ctx.lineTo(pad.l, h - pad.b); ctx.lineTo(w - pad.r, h - pad.b); ctx.stroke();
  vals.forEach((v, i) => {
    const bh = ((h - pad.t - pad.b) * v) / max, x = pad.l + i * bw + bw * 0.18, y = h - pad.b - bh;
    ctx.fillStyle = "#0e9f6e"; ctx.fillRect(x, y, bw * 0.64, bh);
    ctx.fillStyle = "#17202a"; ctx.font = "11px system-ui"; ctx.textAlign = "center";
    ctx.fillText(fmtNum(v), x + bw * 0.32, y - 4);
    ctx.fillStyle = "#6b7a8d"; ctx.fillText(String(labs[i]).slice(0, 14), x + bw * 0.32, h - pad.b + 16);
  });
}
function drawLine(cv, labels, values) {
  if (!values.length) return drawEmpty(cv);
  const [ctx, w, h] = setupCanvas(cv);
  const pad = { l: 52, r: 12, t: 14, b: 34 };
  const max = Math.max(...values, 1) * 1.1, span = Math.max(values.length - 1, 1);
  const X = (i) => pad.l + (i * (w - pad.l - pad.r)) / span;
  const Y = (v) => h - pad.b - ((h - pad.t - pad.b) * v) / max;
  ctx.strokeStyle = "#e2e8f0"; ctx.beginPath(); ctx.moveTo(pad.l, pad.t); ctx.lineTo(pad.l, h - pad.b); ctx.lineTo(w - pad.r, h - pad.b); ctx.stroke();
  ctx.strokeStyle = "#0e9f6e"; ctx.lineWidth = 2.5; ctx.beginPath();
  values.forEach((v, i) => (i ? ctx.lineTo(X(i), Y(v)) : ctx.moveTo(X(i), Y(v))));
  ctx.stroke(); ctx.lineWidth = 1;
  ctx.fillStyle = "#0b7d57";
  values.forEach((v, i) => { ctx.beginPath(); ctx.arc(X(i), Y(v), 3.5, 0, 7); ctx.fill(); });
  ctx.font = "11px system-ui"; ctx.fillStyle = "#6b7a8d"; ctx.textAlign = "center";
  labels.forEach((l, i) => { if (i % Math.ceil(labels.length / 6) === 0 || i === labels.length - 1) ctx.fillText(String(l).slice(5), X(i), h - pad.b + 16); });
  const last = values.length - 1;
  ctx.textAlign = "right"; ctx.fillStyle = "#17202a"; ctx.font = "bold 12px system-ui";
  ctx.fillText(fmtNum(values[last]), X(last), Y(values[last]) - 8);
}

/* ---------------- events / polling ---------------- */
$("#refreshBtn").addEventListener("click", async (e) => {
  const btn = e.currentTarget, old = btn.textContent;
  btn.disabled = true; btn.textContent = "↻ Re-syncing…";
  try {
    if (clientCsv) { renderClientCsv(); }
    else { await postJSON("/api/refresh"); await loadAll(); }
    clearSourceError();
  }
  catch (err) { showSourceError(err.message); }
  finally { btn.disabled = false; btn.textContent = old; }
});
$("#search").addEventListener("input", () => { clearTimeout(searchTimer); searchTimer = setTimeout(() => loadAll().catch(showError), 250); });
window.addEventListener("resize", () => loadAll().catch(() => {}));
// Auto-refresh re-reads schema (Excel file changes are picked up on the
// server; for Google Sheets use Re-sync so we don't fetch on every tick)
setInterval(() => { if ($("#autoRefresh").checked) loadAll().catch(() => {}); }, 10000);

$("#googleConnectBtn").addEventListener("click", async (e) => {
  const url = $("#googleUrl").value.trim();
  if (!url) return showSourceError("Paste your Google Sheet link first.");
  const btn = e.currentTarget, old = btn.textContent;
  btn.disabled = true; btn.textContent = "Connecting…";
  try {
    await postJSON("/api/source/google", { url });
    exitClientCsv();
    currentTable = null;
    await loadAll();
  } catch (err) { showSourceError(err.message); }
  finally { btn.disabled = false; btn.textContent = old; }
});
$("#googleUrl").addEventListener("keydown", (e) => { if (e.key === "Enter") $("#googleConnectBtn").click(); });

$("#fileInput").addEventListener("change", async (e) => {
  const file = e.target.files[0];
  if (!file) return;
  $("#uploadStatus").textContent = `Uploading ${file.name}…`;
  try {
    const buf = new Uint8Array(await file.arrayBuffer());
    let binary = "";
    for (let i = 0; i < buf.length; i += 0x8000) binary += String.fromCharCode(...buf.subarray(i, i + 0x8000));
    await postJSON("/api/upload", { filename: file.name, content_base64: btoa(binary) });
    exitClientCsv();
    currentTable = null;
    await loadAll();
    $("#uploadStatus").textContent = `✓ ${file.name} loaded — headers auto-detected`;
  } catch (err) {
    $("#uploadStatus").textContent = "";
    showSourceError(err.message);
  }
  e.target.value = "";
});

/* --- Browser-only CSV import: file.text() -> parseCsvText() in this tab.
       Nothing is sent to the server (no fetch/post of the file contents). --- */
$("#browserCsvInput").addEventListener("change", async (e) => {
  const file = e.target.files[0];
  if (!file) return;
  $("#browserCsvStatus").textContent = `Parsing ${file.name} in your browser…`;
  try {
    if (file.size > CLIENT_CSV_MAX_BYTES)
      throw new Error(`That CSV is ${(file.size / 1024 / 1024).toFixed(1)} MB — browser import is limited to 10 MB so the tab stays responsive. Use the server upload above for larger files.`);
    const parsed = parseCsvText(await file.text());
    if (!parsed || !parsed.headers.length)
      throw new Error("No headers found — the first row of the CSV should contain column names.");
    const name = file.name.replace(/\.[^.]+$/, "").trim() || "csv_import";
    clientCsv = {
      name, headers: parsed.headers, rows: parsed.rows, truncated: parsed.truncated,
      fileName: file.name,
      kinds: parsed.headers.map((_, i) => classifyCsvColumn(parsed.rows.map((r) => r[i]))),
    };
    currentTable = name;
    const cacheSaved = saveClientCsvCache();
    renderClientCsv();
    if (!cacheSaved) {
      const st = $("#browserCsvStatus");
      if (st) st.textContent += " · kept for this session only (too large for browser storage)";
    }
  } catch (err) {
    $("#browserCsvStatus").textContent = "";
    showSourceError(err.message);
  }
  e.target.value = "";
});

$("#exitBrowserCsvBtn").addEventListener("click", () => {
  exitClientCsv();
  loadAll().catch(showError);
});

$("#exportCsvBtn").addEventListener("click", () => {
  if (!clientCsv) return showSourceError("Import a CSV in the browser first, then export it.");
  const text = buildCsvExport(clientCsv.headers, clientCsv.rows);
  const url = URL.createObjectURL(new Blob([text], { type: "text/csv;charset=utf-8" }));
  const a = document.createElement("a");
  a.href = url;
  a.download = `${clientCsv.name}.csv`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
});

$("#resetSampleBtn").addEventListener("click", async () => {
  try { await postJSON("/api/source/sample"); exitClientCsv(); currentTable = null; $("#googleUrl").value = ""; await loadAll(); }
  catch (err) { showSourceError(err.message); }
});

function showError(err) {
  $("#dbInfo").textContent = "Error: " + err.message;
  $("#sourceBadge").textContent = "⚠️ Not connected";
  $("#sourceDetail").textContent = err.message;
  $("#tableTabs").innerHTML = `<p class="empty">⚠️ ${esc(err.message)}<br>Is the server running? (<code>python3 app.py</code>)</p>`;
}
/* Autoload on open: restore the browser-imported CSV remembered in this
   browser (if any); otherwise loadAll() fetches the server source
   (SQLite / uploaded Excel / Google Sheet) automatically. */
restoreClientCsvCache();
loadAll().catch(showError);
