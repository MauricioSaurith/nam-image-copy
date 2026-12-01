'use strict';
/* NAM · Image & Copy — hoja tipo Excel + dashboard. Sin dependencias. */

const $ = (s, el = document) => el.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fmt = n => n.toLocaleString('es-CO');
const pct = (a, b) => b ? Math.round(a * 100 / b) + '%' : '—';

const STATUS = {
  'Available': ['available', '--st-available'], 'On Time': ['ontime', '--st-ontime'],
  'Risk Due Date': ['risk', '--st-risk'], 'Overdue': ['overdue', '--st-overdue'],
  'To Flag Studio': ['flag', '--st-flag'], 'Order': ['order', '--st-order'],
  'Not Bought': ['nb', '--st-nb'], 'No Image Due Date': ['nodue', '--st-nodue'],
  'Yes': ['yes', '--st-available'], 'No': ['no', '--st-overdue'],
  'True': ['true', '--st-overdue'], 'False': ['false', '--st-available'],
};
const STATUS_ORDER = ['Available', 'On Time', 'Risk Due Date', 'Overdue', 'To Flag Studio', 'No Image Due Date', 'Order', 'Not Bought'];
const PILL_COLS = new Set(['Inventory', 'PIM Image', 'PIM Copy', 'NOVA Image', 'Image Status', 'Copy Status',
  'Order in Cataligent', 'Change RID', 'Image Due Date Status', 'Copy Due Date Status']);
const FINAL = ['ID', 'Holiday Category', 'Campaign', 'B2C Product Name', 'Sport', 'Activity', 'Label', 'Month', 'Year',
  'Preview From', 'Online From', 'Online To', 'Inventory', 'PIM Image', 'NOVA Image', 'Image Launch Date', 'Image Due Date',
  'Image Status', 'PIM Copy', 'US Copy Due Date', 'Copy Status', 'Order in Cataligent', 'RID', 'Production Location',
  'Product Receipt Status', 'Change RID'];
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const WIDTH = { 'ID': 96, 'B2C Product Name': 220, 'Campaign': 170, 'Month': 96, 'Year': 70, 'Production Location': 160,
  'Inventory': 110, 'PIM Image': 96, 'PIM Copy': 96, 'NOVA Image': 104, 'Change RID': 110, 'Inventory Total': 110 };
const FLAG_SET = ['To Flag Studio', 'Overdue', 'Risk Due Date'];
const PRESETS = [
  { id: 'img', label: 'Imagen por flaggear', f: { 'Image Status': FLAG_SET } },
  { id: 'copy', label: 'Copy por flaggear', f: { 'Copy Status': FLAG_SET } },
  { id: 'order', label: 'Falta orden Cataligent', f: { 'Order in Cataligent': ['Order'] } },
  { id: 'rid', label: 'Change RID', f: { 'Change RID': ['True'] } },
  { id: 'flagged', label: '⚑ Marcados', flagged: true },
];

const S = {
  cols: [], rows: [], meta: null, flags: {}, ci: {},
  visible: [], filters: {}, search: '', sort: null, onlyFlagged: false,
  view: [], widths: {}, dim: null,
};

/* ------------------------------------------------- almacenamiento local (IndexedDB) */
const DB = {
  _db: null,
  open() {
    if (this._db) return Promise.resolve(this._db);
    return new Promise((ok, ko) => {
      const rq = indexedDB.open('nam-image-copy', 1);
      rq.onupgradeneeded = () => rq.result.createObjectStore('kv');
      rq.onsuccess = () => { this._db = rq.result; ok(this._db); };
      rq.onerror = () => ko(rq.error);
    });
  },
  async get(k) {
    const db = await this.open();
    return new Promise((ok, ko) => { const rq = db.transaction('kv').objectStore('kv').get(k); rq.onsuccess = () => ok(rq.result); rq.onerror = () => ko(rq.error); });
  },
  async set(k, v) {
    const db = await this.open();
    return new Promise((ok, ko) => { const tx = db.transaction('kv', 'readwrite'); tx.objectStore('kv').put(v, k); tx.oncomplete = ok; tx.onerror = () => ko(tx.error); });
  },
  async clear() {
    const db = await this.open();
    return new Promise((ok, ko) => { const tx = db.transaction('kv', 'readwrite'); tx.objectStore('kv').clear(); tx.oncomplete = ok; tx.onerror = () => ko(tx.error); });
  },
};
const todayISO = () => { const d = new Date(); return new Date(d.getTime() - d.getTimezoneOffset() * 6e4).toISOString().slice(0, 10); };
const tick = () => new Promise(r => setTimeout(r, 30));
function busy(msg) { $('#busyMsg').textContent = msg; $('#busy').classList.remove('hidden'); return tick(); }
function done() { $('#busy').classList.add('hidden'); }

/** Lee los archivos, aplica las reglas y guarda todo en este navegador. */
async function processFiles(files, refDate, isDemo = false) {
  await busy('Leyendo los archivos…');
  try {
    const sources = await ENGINE.readSources(files);
    await busy('Cruzando SSR, Cataligent e Inventory…');
    const res = ENGINE.consolidate(sources, refDate);
    res.meta.demo = isDemo;
    await DB.set('files', files);
    await DB.set('state', { meta: res.meta, columns: res.columns, rows: res.rows });
    return res.meta;
  } finally { done(); }
}

/* ---------------------------------------------------------------- carga */
async function load() {
  const d = await DB.get('state');
  if (!d) { S.rows = []; showEmpty(true); return; }
  S.cols = d.columns; S.rows = d.rows; S.meta = d.meta; S.flags = (await DB.get('flags')) || {};
  S.ci = Object.fromEntries(S.cols.map((c, i) => [c, i]));
  restorePrefs();
  showEmpty(false);
  renderInfo();
  buildDims();
  applyFilters();
  switchTab(S.tab, false);
}

function showEmpty(on) {
  $('#empty').classList.toggle('hidden', !on);
  document.querySelectorAll('.tabpane').forEach(p => p.classList.toggle('hidden', on || p.id !== 'tab-' + currentTab()));
  $('#btnDownload').disabled = on;
  $('#btnReprocess').disabled = on;
  $('#refDate').disabled = on;
  if (on) { $('#dataInfo').textContent = 'Sin datos cargados'; $('#demoBanner').classList.add('hidden'); }
}

function renderInfo() {
  const m = S.meta;
  const when = new Date(m.processed_at).toLocaleString('es-CO', { dateStyle: 'medium', timeStyle: 'short' });
  $('#dataInfo').textContent = `${fmt(S.rows.length)} artículos · procesado ${when}${m.demo ? ' · DEMO' : ''}`;
  $('#refDate').value = m.reference_date;
  $('#demoBanner').classList.toggle('hidden', !m.demo);
}

function savePrefs() {
  localStorage.setItem('nam.prefs', JSON.stringify({ visible: S.visible, filters: S.filters, search: S.search, sort: S.sort,
    onlyFlagged: S.onlyFlagged, widths: S.widths, dim: S.dim, tab: currentTab() }));
}
function restorePrefs() {
  let p = {};
  try { p = JSON.parse(localStorage.getItem('nam.prefs') || '{}'); } catch (e) { /* nada */ }
  S.visible = (p.visible || FINAL).filter(c => c in S.ci);
  if (!S.visible.length) S.visible = FINAL.filter(c => c in S.ci);
  S.filters = Object.fromEntries(Object.entries(p.filters || {}).filter(([c]) => c in S.ci));
  S.search = p.search || ''; $('#search').value = S.search;
  S.sort = p.sort && p.sort.col in S.ci ? p.sort : null;
  S.onlyFlagged = !!p.onlyFlagged; S.widths = p.widths || {};
  S.dim = p.dim; S.tab = p.tab || 'sheet';
}

/* ---------------------------------------------------------------- filtros */
function rowPasses(r, skipCol) {
  if (S.onlyFlagged && !(r[0] in S.flags)) return false;
  for (const [c, vals] of Object.entries(S.filters)) {
    if (c === skipCol) continue;
    if (!vals.includes(String(r[S.ci[c]] ?? ''))) return false;
  }
  if (S.search) {
    const q = S.search;
    let hit = false;
    for (const v of r) { if (v != null && String(v).toLowerCase().includes(q)) { hit = true; break; } }
    if (!hit) return false;
  }
  return true;
}

function cmpVals(a, b, col) {
  if (col === 'Month') { a = MONTHS.indexOf(a); b = MONTHS.indexOf(b); if (a < 0) a = 99; if (b < 0) b = 99; return a - b; }
  const na = typeof a === 'number', nb = typeof b === 'number';
  if (na && nb) return a - b;
  if (na) return -1; if (nb) return 1;
  return String(a ?? '').localeCompare(String(b ?? ''), 'es', { numeric: true });
}

function applyFilters() {
  const view = [];
  for (let i = 0; i < S.rows.length; i++) if (rowPasses(S.rows[i])) view.push(i);
  if (S.sort) {
    const j = S.ci[S.sort.col], d = S.sort.dir;
    view.sort((x, y) => d * cmpVals(S.rows[x][j], S.rows[y][j], S.sort.col) || x - y);
  }
  S.view = view;
  savePrefs();
  renderPresets(); renderChips(); renderHead(); renderBody(true);
  $('#rowCount').textContent = `${fmt(view.length)} de ${fmt(S.rows.length)} filas`;
  if (currentTab() === 'dash') renderDash();
}

function setFilter(col, vals) {
  if (!vals || !vals.length) delete S.filters[col]; else S.filters[col] = vals.map(String);
}

function renderPresets() {
  $('#presets').innerHTML = PRESETS.map(p => {
    const on = p.flagged ? S.onlyFlagged : Object.entries(p.f).every(([c, v]) => sameSet(S.filters[c], v));
    return `<button class="preset ${on ? 'on' : ''}" data-p="${p.id}">${esc(p.label)}</button>`;
  }).join('');
}
const sameSet = (a, b) => a && a.length === b.length && b.every(x => a.includes(x));

function renderChips() {
  const chips = Object.entries(S.filters).map(([c, v]) =>
    `<span class="chip"><span><b>${esc(c)}:</b> ${esc(v.map(x => x || '(Vacías)').join(', '))}</span><button data-rm="${esc(c)}" aria-label="Quitar filtro">×</button></span>`);
  if (S.onlyFlagged) chips.push(`<span class="chip"><span><b>Solo marcados ⚑</b></span><button data-rm="__flag">×</button></span>`);
  if (S.search) chips.push(`<span class="chip"><span><b>Búsqueda:</b> ${esc(S.search)}</span><button data-rm="__search">×</button></span>`);
  if (chips.length) chips.push(`<span class="chip clear" data-rm="__all">Limpiar todo</span>`);
  $('#chips').innerHTML = chips.join('');
}

/* ---------------------------------------------------------------- grid */
const colW = c => S.widths[c] || WIDTH[c] || (PILL_COLS.has(c) ? 130 : 120);

function renderHead() {
  $('#colgroup').innerHTML = `<col style="width:34px"><col style="width:${colW(S.visible[0])}px">` +
    S.visible.slice(1).map(c => `<col style="width:${colW(c)}px">`).join('');
  const th = S.visible.map((c, k) => {
    const filtered = c in S.filters, sorted = S.sort && S.sort.col === c;
    const arrow = sorted ? (S.sort.dir > 0 ? ' ↑' : ' ↓') : '';
    return `<th class="${k === 0 ? 'sticky2' : ''} ${filtered ? 'filtered' : ''}" data-col="${esc(c)}" title="${esc(c)}">
      <div class="hd"><span class="name" data-sort="${esc(c)}">${esc(c)}${arrow}</span>
      <button class="fbtn" data-filter="${esc(c)}" aria-label="Filtrar ${esc(c)}">▾</button></div><span class="grip" data-grip="${esc(c)}"></span></th>`;
  }).join('');
  $('#thead').innerHTML = `<tr><th class="sticky1" title="Flag: marca artículos para reportar a la agencia">⚑</th>${th}</tr>`;
}

function cellHtml(c, v) {
  if (v === null || v === undefined || v === '') return '';
  const s = String(v);
  if (PILL_COLS.has(c) && STATUS[s]) return `<span class="pill s-${STATUS[s][0]}"><span class="dot" style="--c:var(${STATUS[s][1]})"></span>${esc(s)}</span>`;
  if (s === 'Not Bought' || s === 'Order' || s === 'No Date' || s === 'No Data' || s === 'Not Found') return `<span class="dim">${esc(s)}</span>`;
  if (typeof v === 'number') return fmt(v);
  return esc(s);
}

let lastRange = '';
function renderBody(force) {
  const g = $('#grid'), rh = 30;
  const total = S.view.length;
  const first = Math.max(0, Math.floor(g.scrollTop / rh) - 10);
  const count = Math.ceil(g.clientHeight / rh) + 20;
  const last = Math.min(total, first + count);
  const key = `${first}:${last}:${total}`;
  if (!force && key === lastRange) return;
  lastRange = key;
  const cols = S.visible.map(c => [c, S.ci[c]]);
  const span = cols.length + 1;
  let h = `<tr style="height:${first * rh}px"><td colspan="${span}" style="padding:0;border:0;height:${first * rh}px"></td></tr>`;
  for (let k = first; k < last; k++) {
    const i = S.view[k], r = S.rows[i];
    const fl = r[0] in S.flags;
    h += `<tr data-i="${i}" class="${fl ? 'flagged' : ''}"><td class="flag sticky1" data-flag="${i}" title="${fl ? 'Quitar marca' : 'Marcar para reportar'}">${fl ? '⚑' : '⚐'}</td>`;
    cols.forEach(([c, j], n) => { h += `<td class="${n === 0 ? 'sticky2' : ''}" title="${esc(r[j])}">${cellHtml(c, r[j])}</td>`; });
    h += '</tr>';
  }
  const rest = (total - last) * rh;
  h += `<tr style="height:${rest}px"><td colspan="${span}" style="padding:0;border:0;height:${rest}px"></td></tr>`;
  if (!total) h = `<tr><td colspan="${span}" style="padding:30px;text-align:center" class="dim">Ningún artículo cumple los filtros.</td></tr>`;
  $('#tbody').innerHTML = h;
}

/* ------------------------------------------------- popover de filtro (Excel) */
function openFilter(col, anchor) {
  closePops();
  const j = S.ci[col];
  const counts = new Map();
  for (const r of S.rows) {
    if (!rowPasses(r, col)) continue;
    const v = String(r[j] ?? '');
    counts.set(v, (counts.get(v) || 0) + 1);
  }
  // valores ya seleccionados que hoy no aparecen siguen visibles
  (S.filters[col] || []).forEach(v => { if (!counts.has(v)) counts.set(v, 0); });
  const vals = [...counts.keys()].sort((a, b) => cmpVals(isNaN(a) || a === '' ? a : +a, isNaN(b) || b === '' ? b : +b, col));
  const sel = new Set(S.filters[col] || vals);
  const pop = $('#filterPop');
  pop.innerHTML = `
    <div class="sort"><button class="btn small" data-s="1">Orden A → Z</button><button class="btn small" data-s="-1">Orden Z → A</button></div>
    <input type="search" placeholder="Buscar valor…" aria-label="Buscar valor">
    <div class="vals"></div>
    <div class="foot"><button class="btn small ghost" data-act="clear">Borrar filtro</button><button class="btn small primary" data-act="ok">Aceptar</button></div>`;
  const box = $('.vals', pop), input = $('input', pop);
  const draw = () => {
    const q = input.value.toLowerCase();
    const shown = vals.filter(v => !q || v.toLowerCase().includes(q));
    const all = shown.length && shown.every(v => sel.has(v));
    box.innerHTML = `<label><input type="checkbox" data-all ${all ? 'checked' : ''}><span class="v"><b>(Seleccionar todo${q ? ' lo encontrado' : ''})</b></span></label>` +
      shown.slice(0, 1500).map(v => `<label><input type="checkbox" data-v="${esc(v)}" ${sel.has(v) ? 'checked' : ''}><span class="v">${esc(v || '(Vacías)')}</span><span class="n">${fmt(counts.get(v))}</span></label>`).join('') +
      (shown.length > 1500 ? `<div class="dim" style="padding:4px 8px">… usa la búsqueda para ver más</div>` : '');
    box._shown = shown;
  };
  draw();
  input.oninput = draw;
  box.onchange = e => {
    const t = e.target;
    if (t.hasAttribute('data-all')) box._shown.forEach(v => t.checked ? sel.add(v) : sel.delete(v));
    else t.checked ? sel.add(t.dataset.v) : sel.delete(t.dataset.v);
    draw();
  };
  pop.onclick = e => {
    const s = e.target.dataset.s, act = e.target.dataset.act;
    if (s) { S.sort = { col, dir: +s }; closePops(); applyFilters(); }
    if (act === 'clear') { delete S.filters[col]; closePops(); applyFilters(); }
    if (act === 'ok') {
      const chosen = vals.filter(v => sel.has(v));
      if (input.value && !chosen.length) return toast('Selecciona al menos un valor', true);
      setFilter(col, chosen.length === vals.length ? null : chosen);
      closePops(); applyFilters();
    }
  };
  input.onkeydown = e => { if (e.key === 'Enter') $('[data-act=ok]', pop).click(); };
  place(pop, anchor);
  input.focus();
}

function place(pop, anchor) {
  pop.classList.remove('hidden');
  const r = anchor.getBoundingClientRect();
  const w = pop.offsetWidth;
  pop.style.left = Math.max(8, Math.min(window.innerWidth - w - 8, r.right - w)) + 'px';
  pop.style.top = Math.min(window.innerHeight - pop.offsetHeight - 8, r.bottom + 4) + 'px';
}
function closePops() { ['#filterPop', '#colMenu', '#moreMenu'].forEach(s => $(s).classList.add('hidden')); }

function openColMenu(anchor) {
  closePops();
  const groups = [
    ['Columnas del consolidado', FINAL.filter(c => c in S.ci)],
    ['Columnas calculadas adicionales', ['US Copy Availability', 'Image Due Date Status', 'Copy Due Date Status', 'Inventory Total'].filter(c => c in S.ci)],
    ['Contexto del SSR', S.cols.filter(c => !FINAL.includes(c) && !['US Copy Availability', 'Image Due Date Status', 'Copy Due Date Status', 'Inventory Total'].includes(c))],
  ];
  const m = $('#colMenu');
  m.innerHTML = `<div style="display:flex;gap:6px;padding:4px"><button class="btn small" data-c="all">Todas</button><button class="btn small" data-c="def">Predeterminadas</button></div>` +
    groups.map(([t, cs]) => `<h4>${t}</h4>` + cs.map(c => `<label><input type="checkbox" data-col="${esc(c)}" ${S.visible.includes(c) ? 'checked' : ''} ${c === 'ID' ? 'disabled' : ''}> ${esc(c)}</label>`).join('')).join('');
  m.onchange = e => {
    const c = e.target.dataset.col; if (!c) return;
    if (e.target.checked) S.visible = S.cols.filter(x => x === c || S.visible.includes(x)).sort((a, b) => order(a) - order(b));
    else S.visible = S.visible.filter(x => x !== c);
    applyFilters();
  };
  m.onclick = e => {
    const a = e.target.dataset.c; if (!a) return;
    S.visible = a === 'all' ? S.cols.slice().sort((x, y) => order(x) - order(y)) : FINAL.filter(c => c in S.ci);
    closePops(); applyFilters();
  };
  place(m, anchor);
}
const order = c => { const i = FINAL.indexOf(c); return i >= 0 ? i : 100 + S.cols.indexOf(c); };

/* ---------------------------------------------------------------- flags */
async function setFlags(ids, on) {
  const day = todayISO();
  ids.forEach(id => { if (on) S.flags[id] = day; else delete S.flags[id]; });
  await DB.set('flags', S.flags);
  if (S.onlyFlagged) applyFilters(); else renderBody(true);
}

function saveBlob(blob, name) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
}
const XWIDTHS = { 'ID': 11, 'B2C Product Name': 30, 'Campaign': 22, 'Production Location': 22, 'Image Status': 16, 'Copy Status': 16, 'Month': 11, 'Year': 7 };

async function downloadFull() {
  const files = await DB.get('files');
  if (!files) return toast('No hay archivos guardados', true);
  await busy('Generando el consolidado completo…');
  try {
    const sources = await ENGINE.readSources(files);
    const res = ENGINE.consolidate(sources, S.meta.reference_date, true);
    const blob = await XLSX.write(res.export.headers, res.export.rows, 'Consolidado', XWIDTHS);
    saveBlob(blob, `NAM_Consolidado_${S.meta.reference_date}.xlsx`);
  } catch (e) { toast('No se pudo generar: ' + e.message, true); } finally { done(); }
}

/* ---------------------------------------------------------------- export */
async function exportView() {
  if (!S.view.length) return toast('No hay filas para exportar', true);
  const idx = S.visible.map(c => S.ci[c]);
  const rows = S.view.map(i => {
    const r = S.rows[i];
    return [r[0] in S.flags ? 'Yes' : '', ...S.visible.map((c, k) => {
      const v = r[idx[k]];
      return ENGINE.DATE_COLS.has(c) && v ? (ENGINE.parseDate(v) || v) : v;
    })];
  });
  const blob = await XLSX.write(['Flag', ...S.visible], rows, 'Filtrado', XWIDTHS);
  saveBlob(blob, `NAM_Filtrado_${todayISO()}.xlsx`);
  toast(`Exportadas ${fmt(S.view.length)} filas`);
}

/* ---------------------------------------------------------------- tabs */
function currentTab() { return $('.tab.active').dataset.tab; }
function switchTab(t, save = true) {
  document.querySelectorAll('.tab').forEach(b => { b.classList.toggle('active', b.dataset.tab === t); b.setAttribute('aria-selected', b.dataset.tab === t); });
  if (!S.rows.length) return;
  $('#tab-sheet').classList.toggle('hidden', t !== 'sheet');
  $('#tab-dash').classList.toggle('hidden', t !== 'dash');
  if (t === 'dash') renderDash(); else renderBody(true);
  if (save) savePrefs();
}

/* ---------------------------------------------------------------- dashboard */
const DIMS = ['Key Category', 'Sports Category', 'RMH Category', 'Product Division', 'Business Unit', 'Gender', 'Sport', 'Label',
  'Activity', 'Campaign', 'Holiday Category', 'Production Location', 'Month', 'Product Manager'];
function buildDims() {
  const opts = DIMS.filter(d => d in S.ci && S.rows.some(r => r[S.ci[d]] !== '' && r[S.ci[d]] != null));
  if (!opts.includes(S.dim)) S.dim = opts[0];
  $('#dimSelect').innerHTML = opts.map(d => `<option ${d === S.dim ? 'selected' : ''}>${esc(d)}</option>`).join('');
}

function dashRows() {
  return $('#useFilters').checked ? S.view.map(i => S.rows[i]) : S.rows;
}

function goSheet(filters, opts = {}) {
  if (!$('#useFilters').checked || opts.reset) { S.filters = {}; S.onlyFlagged = false; S.search = ''; $('#search').value = ''; }
  Object.entries(filters).forEach(([c, v]) => setFilter(c, v));
  switchTab('sheet');
  applyFilters();
  $('#grid').scrollTop = 0;
}

function countBy(rows, col) {
  const j = S.ci[col], m = new Map();
  for (const r of rows) { const v = String(r[j] ?? ''); m.set(v, (m.get(v) || 0) + 1); }
  return m;
}

function renderDash() {
  if (!S.rows.length) return;
  const rows = dashRows();
  const c = S.ci;
  $('#dashScope').textContent = $('#useFilters').checked && rows.length !== S.rows.length
    ? `Mostrando ${fmt(rows.length)} de ${fmt(S.rows.length)} filas (filtradas en la hoja)` : `Mostrando las ${fmt(rows.length)} filas`;
  const ids = new Set(rows.map(r => r[0]).filter(Boolean));
  const n = f => rows.filter(f).length;
  const bought = n(r => r[c['Inventory']] === 'Yes');
  const nb = rows.length - bought;
  const order = n(r => r[c['Order in Cataligent']] === 'Order');
  const inCat = n(r => r[c['Order in Cataligent']] === 'Yes');
  const imgFlag = n(r => FLAG_SET.includes(r[c['Image Status']]));
  const copyFlag = n(r => FLAG_SET.includes(r[c['Copy Status']]));
  const rid = n(r => r[c['Change RID']] === 'True');
  const ready = n(r => r[c['Image Status']] === 'Available' && r[c['Copy Status']] === 'Available');
  const kpis = [
    ['Artículos (filas PIM)', fmt(rows.length), `${fmt(ids.size)} IDs únicos`, {}, null],
    ['Comprados', fmt(bought), `${pct(bought, rows.length)} del total`, { 'Inventory': ['Yes'] }, '--st-available'],
    ['Not Bought', fmt(nb), `${pct(nb, rows.length)} del total`, { 'Inventory': ['Not Bought'] }, '--st-nb'],
    ['Falta orden en Cataligent', fmt(order), `${pct(order, bought)} de los comprados`, { 'Order in Cataligent': ['Order'] }, '--st-order'],
    ['Imagen por flaggear', fmt(imgFlag), 'To Flag Studio · Overdue · Risk', { 'Image Status': FLAG_SET }, '--st-flag'],
    ['Copy por flaggear', fmt(copyFlag), 'To Flag Studio · Overdue · Risk', { 'Copy Status': FLAG_SET }, '--st-flag'],
    ['Change RID = True', fmt(rid), `${pct(rid, inCat)} de los que tienen orden`, { 'Change RID': ['True'] }, '--st-overdue'],
    ['Imagen y copy listos', fmt(ready), `${pct(ready, inCat)} de los que tienen orden`, { 'Image Status': ['Available'], 'Copy Status': ['Available'] }, '--st-available'],
  ];
  $('#kpis').innerHTML = kpis.map(([l, v, s, f, col], k) =>
    `<button class="kpi" data-k="${k}"><div class="lab">${col ? `<span class="dot" style="--c:var(${col})"></span>` : ''}${esc(l)}</div><div class="val">${v}</div><div class="sub">${esc(s)}</div></button>`).join('');
  $('#kpis').onclick = e => { const b = e.target.closest('.kpi'); if (b) goSheet(kpis[+b.dataset.k][3]); };

  const dim = S.dim;
  $('#hImg').textContent = `Estado de imagen por ${dim}`;
  $('#hCopy').textContent = `Estado de copy por ${dim}`;
  stackedBars('#chartImg', '#legImg', rows, dim, 'Image Status');
  stackedBars('#chartCopy', '#legCopy', rows, dim, 'Copy Status');
  monthChart(rows);
  locationTable(rows);
  upcoming(rows);
  barList('#dImgDue', rows, 'Image Due Date Status', true);
  barList('#dCopyDue', rows, 'Copy Due Date Status', true);
  barList('#dReceipt', rows, 'Product Receipt Status');
  barList('#dUsCopy', rows, 'US Copy Availability');
  barList('#dRid', rows, 'Change RID', true);
  sources();
}

function legend(sel, keys) {
  $(sel).innerHTML = keys.map(k => `<span><span class="dot" style="--c:var(${(STATUS[k] || [0, '--st-nb'])[1]})"></span>${esc(k)}</span>`).join('');
}

function stackedBars(sel, legSel, rows, dim, stCol) {
  const jd = S.ci[dim], js = S.ci[stCol];
  const groups = new Map();
  for (const r of rows) {
    const g = String(r[jd] ?? '') || '(Vacío)';
    if (!groups.has(g)) groups.set(g, new Map());
    const m = groups.get(g), s = r[js];
    m.set(s, (m.get(s) || 0) + 1);
  }
  let list = [...groups.entries()].map(([g, m]) => [g, m, [...m.values()].reduce((a, b) => a + b, 0)]);
  if (dim === 'Month') list.sort((a, b) => cmpVals(a[0], b[0], 'Month')); else list.sort((a, b) => b[2] - a[2]);
  const TOP = 15;
  if (list.length > TOP) {
    const other = new Map(); let t = 0;
    list.slice(TOP - 1).forEach(([, m, n]) => { t += n; m.forEach((v, k) => other.set(k, (other.get(k) || 0) + v)); });
    list = list.slice(0, TOP - 1).concat([[`Otros (${list.length - TOP + 1})`, other, t, true]]);
  }
  const present = STATUS_ORDER.filter(s => list.some(([, m]) => m.has(s)));
  legend(legSel, present);
  const max = Math.max(1, ...list.map(x => x[2]));
  $(sel).innerHTML = list.length ? list.map(([g, m, tot, isOther]) => {
    const segs = present.filter(s => m.get(s)).map(s =>
      `<div class="seg" style="width:${m.get(s) * 100 / max}%;background:var(${STATUS[s][1]})" data-g="${esc(g)}" data-s="${esc(s)}" data-n="${m.get(s)}" data-t="${tot}" ${isOther ? 'data-other="1"' : ''}></div>`).join('');
    return `<div class="row"><div class="lab" title="${esc(g)}">${esc(g)}</div><div class="track">${segs}</div><div class="tot">${fmt(tot)}</div></div>`;
  }).join('') : '<p class="muted">Sin datos.</p>';
  const el = $(sel);
  el.onmousemove = e => {
    const s = e.target.closest('.seg'); if (!s) return hideTip();
    tip(e, `<b>${esc(s.dataset.g)}</b><br>${esc(stCol)}: <b>${esc(s.dataset.s)}</b><br>${fmt(+s.dataset.n)} artículos (${pct(+s.dataset.n, +s.dataset.t)} del grupo)`);
  };
  el.onmouseleave = hideTip;
  el.onclick = e => {
    const s = e.target.closest('.seg'); if (!s) return;
    hideTip();
    const f = { [stCol]: [s.dataset.s] };
    if (!s.dataset.other) f[dim] = [s.dataset.g === '(Vacío)' ? '' : s.dataset.g];
    goSheet(f);
  };
}

function readiness(r) {
  const c = S.ci;
  if (r[c['Inventory']] !== 'Yes') return 'Not Bought';
  if (r[c['Order in Cataligent']] === 'Order') return 'Order';
  const i = r[c['Image Status']], p = r[c['Copy Status']];
  if (i === 'Available' && p === 'Available') return 'Available';
  if (i === 'Overdue' || p === 'Overdue') return 'Overdue';
  if (FLAG_SET.includes(i) || FLAG_SET.includes(p)) return 'To Flag Studio';
  return 'On Time';
}
const READY_LABEL = { 'Available': 'Imagen y copy listos', 'On Time': 'En tiempo', 'To Flag Studio': 'Por flaggear (Risk / To Flag)', 'Overdue': 'Con algo vencido', 'Order': 'Falta orden', 'Not Bought': 'Not Bought' };

function monthChart(rows) {
  const c = S.ci, m = new Map();
  for (const r of rows) {
    const y = r[c['Year']], mo = r[c['Month']];
    const key = y === 'No Date' ? 'No Date' : `${y}-${String(MONTHS.indexOf(mo) + 1).padStart(2, '0')}`;
    if (!m.has(key)) m.set(key, new Map());
    const st = readiness(r), g = m.get(key);
    g.set(st, (g.get(st) || 0) + 1);
  }
  const keys = [...m.keys()].sort((a, b) => a === 'No Date' ? 1 : b === 'No Date' ? -1 : a.localeCompare(b));
  const order = ['Available', 'On Time', 'To Flag Studio', 'Overdue', 'Order', 'Not Bought'];
  $('#legMonth').innerHTML = order.map(k => `<span><span class="dot" style="--c:var(${STATUS[k][1]})"></span>${READY_LABEL[k]}</span>`).join('');
  const max = Math.max(1, ...keys.map(k => [...m.get(k).values()].reduce((a, b) => a + b, 0)));
  const short = k => { if (k === 'No Date') return 'Sin fecha'; const [y, mm] = k.split('-'); return MONTHS[+mm - 1].slice(0, 3) + ' ' + y.slice(2); };
  $('#chartMonth').innerHTML = keys.length ? keys.map(k => {
    const g = m.get(k), tot = [...g.values()].reduce((a, b) => a + b, 0);
    const segs = order.filter(s => g.get(s)).map(s => `<div style="height:${g.get(s) * 190 / max}px;background:var(${STATUS[s][1]})" data-s="${s}" data-n="${g.get(s)}"></div>`).join('');
    return `<div class="col" data-k="${k}" data-t="${tot}"><div class="tot">${fmt(tot)}</div><div class="stack">${segs}</div><div class="lab">${short(k)}</div></div>`;
  }).join('') : '<p class="muted">Sin datos.</p>';
  const el = $('#chartMonth');
  el.onmousemove = e => {
    const col = e.target.closest('.col'); if (!col) return hideTip();
    const g = m.get(col.dataset.k), tot = +col.dataset.t;
    tip(e, `<b>${short(col.dataset.k)}</b> · ${fmt(tot)} artículos<br>` + order.filter(s => g.get(s)).map(s => `${READY_LABEL[s]}: <b>${fmt(g.get(s))}</b> (${pct(g.get(s), tot)})`).join('<br>'));
  };
  el.onmouseleave = hideTip;
  el.onclick = e => {
    const col = e.target.closest('.col'); if (!col) return; hideTip();
    const k = col.dataset.k;
    goSheet(k === 'No Date' ? { 'Month': ['No Date'] } : { 'Year': [k.slice(0, 4)], 'Month': [MONTHS[+k.slice(5) - 1]] });
  };
}

function locationTable(rows) {
  const c = S.ci, m = new Map();
  for (const r of rows) {
    if (r[c['Order in Cataligent']] !== 'Yes') continue;
    const loc = r[c['Production Location']] || 'No Data';
    if (!m.has(loc)) m.set(loc, { n: 0, ia: 0, ca: 0, od: 0, risk: 0, flag: 0, rid: 0 });
    const o = m.get(loc), i = r[c['Image Status']], p = r[c['Copy Status']];
    o.n++; if (i === 'Available') o.ia++; if (p === 'Available') o.ca++;
    if (i === 'Overdue' || p === 'Overdue') o.od++;
    if (i === 'Risk Due Date' || p === 'Risk Due Date') o.risk++;
    if (i === 'To Flag Studio' || p === 'To Flag Studio') o.flag++;
    if (r[c['Change RID']] === 'True') o.rid++;
  }
  const list = [...m.entries()].sort((a, b) => b[1].n - a[1].n);
  const meter = (a, b) => `<span class="meter"><i style="width:${b ? a * 100 / b : 0}%"></i></span>${pct(a, b)}`;
  $('#locTable').innerHTML = list.length ? `<table class="mini"><thead><tr><th>Production Location</th><th class="r">Artículos</th><th>Imagen disponible</th><th>Copy disponible</th><th class="r">Overdue</th><th class="r">Risk</th><th class="r">To Flag Studio</th><th class="r">Change RID</th></tr></thead><tbody>` +
    list.map(([l, o]) => `<tr data-l="${esc(l)}"><td>${esc(l)}</td><td class="r">${fmt(o.n)}</td><td>${meter(o.ia, o.n)}</td><td>${meter(o.ca, o.n)}</td><td class="r">${fmt(o.od)}</td><td class="r">${fmt(o.risk)}</td><td class="r">${fmt(o.flag)}</td><td class="r">${fmt(o.rid)}</td></tr>`).join('') +
    '</tbody></table>' : '<p class="muted">No hay artículos comprados con orden en Cataligent en esta selección.</p>';
  $('#locTable').onclick = e => { const tr = e.target.closest('tr[data-l]'); if (tr) goSheet({ 'Production Location': [tr.dataset.l] }); };
}

function upcoming(rows) {
  const c = S.ci, days = +$('#horizon').value;
  const ref = new Date(S.meta.reference_date + 'T00:00:00');
  const lim = new Date(ref.getTime() + days * 864e5).toISOString().slice(0, 10);
  const today = S.meta.reference_date;
  const pending = s => s && s !== 'Available' && s !== 'Not Bought';
  const list = rows.filter(r => {
    const d = r[c['Online From']];
    return /^\d{4}-\d{2}-\d{2}$/.test(d) && d >= today && d <= lim && (pending(r[c['Image Status']]) || pending(r[c['Copy Status']]));
  }).sort((a, b) => a[c['Online From']].localeCompare(b[c['Online From']]));
  const pill = v => cellHtml('Image Status', v);
  $('#upcoming').innerHTML = list.length ? `<table class="mini"><thead><tr><th>ID</th><th>B2C Product Name</th><th>Online From</th><th>Image Status</th><th>Copy Status</th><th>Production Location</th><th>Change RID</th></tr></thead><tbody>` +
    list.slice(0, 300).map(r => `<tr data-id="${esc(r[0])}"><td><b>${esc(r[0])}</b></td><td>${esc(r[c['B2C Product Name']])}</td><td>${esc(r[c['Online From']])}</td><td>${pill(r[c['Image Status']])}</td><td>${pill(r[c['Copy Status']])}</td><td>${esc(r[c['Production Location']])}</td><td>${cellHtml('Change RID', r[c['Change RID']])}</td></tr>`).join('') +
    `</tbody></table>${list.length > 300 ? `<p class="muted">Mostrando 300 de ${fmt(list.length)}.</p>` : ''}` : `<p class="muted">Nada pendiente con lanzamiento en los próximos ${days} días.</p>`;
  $('#upcoming').onclick = e => { const tr = e.target.closest('tr[data-id]'); if (tr) goSheet({ 'ID': [tr.dataset.id] }); };
}

function barList(sel, rows, col, statusColors) {
  if (!(col in S.ci)) { $(sel).innerHTML = '<p class="muted">Columna no disponible.</p>'; return; }
  const m = countBy(rows, col);
  let list = [...m.entries()].sort((a, b) => b[1] - a[1]);
  if (statusColors) list.sort((a, b) => (STATUS_ORDER.indexOf(a[0]) + 1 || 50) - (STATUS_ORDER.indexOf(b[0]) + 1 || 50) || b[1] - a[1]);
  list = list.slice(0, 10);
  const max = Math.max(1, ...list.map(x => x[1]));
  $(sel).innerHTML = list.map(([k, v]) => {
    const color = statusColors && STATUS[k] ? `var(${STATUS[k][1]})` : 'var(--accent-2)';
    const dot = statusColors && STATUS[k] ? `<span class="dot" style="--c:${color}"></span>` : '';
    return `<div class="row" data-v="${esc(k)}" title="${esc(k)}: ${fmt(v)} (${pct(v, rows.length)})"><div class="lab">${dot}<span>${esc(k || '(Vacías)')}</span></div><div><div class="bar" style="width:${v * 100 / max}%;background:${color}"></div></div><div class="n">${fmt(v)}</div></div>`;
  }).join('') || '<p class="muted">Sin datos.</p>';
  $(sel).onclick = e => { const r = e.target.closest('.row'); if (r) goSheet({ [col]: [r.dataset.v] }); };
}

function sources() {
  const m = S.meta, f = m.files;
  const warn = [];
  if (m.ssr.invalid_online_from) warn.push(`${fmt(m.ssr.invalid_online_from)} filas del SSR no tienen una fecha válida en Online From (Month/Year = "No Date").`);
  if (m.ssr.missing_fields.length) warn.push(`Columnas no encontradas en el SSR: ${m.ssr.missing_fields.join(', ')}.`);
  if (m.cataligent.duplicates_ignored) warn.push(`${fmt(m.cataligent.duplicates_ignored)} órdenes repetidas en Cataligent: se usó la primera de cada Article ID.`);
  if (!m.cataligent.has_copy_due) warn.push('Cataligent no trae "US Copy Due Date": Copy Status usa Image Due Date.');
  $('#dSources').innerHTML = `<dl>
    <dt>SSR</dt><dd>${esc(f.ssr.name)} · ${fmt(m.ssr.rows)} filas · ${m.ssr.columns} columnas</dd>
    <dt>Cataligent</dt><dd>${esc(f.cat.name)} · ${fmt(m.cataligent.rows)} filas · ${fmt(m.cataligent.articles)} artículos</dd>
    <dt>Inventory</dt><dd>${esc(f.inv.name)} · ${fmt(m.inventory.articles)} artículos · ${fmt(m.inventory.skipped)} filas de totales omitidas</dd>
    <dt>Referencia</dt><dd>${esc(m.reference_date)}</dd></dl>` + warn.map(w => `<div class="warn">⚠ ${esc(w)}</div>`).join('');
}

/* ---------------------------------------------------------------- tooltip / toast */
function tip(e, html) {
  const t = $('#tip'); t.innerHTML = html; t.classList.remove('hidden');
  const x = Math.min(window.innerWidth - t.offsetWidth - 10, e.clientX + 14);
  const y = e.clientY + 14 + t.offsetHeight > window.innerHeight ? e.clientY - t.offsetHeight - 10 : e.clientY + 14;
  t.style.left = x + 'px'; t.style.top = y + 'px';
}
function hideTip() { $('#tip').classList.add('hidden'); }
let toastT;
function toast(msg, err) {
  const t = $('#toast'); t.textContent = msg; t.className = 'toast' + (err ? ' err' : '');
  clearTimeout(toastT); toastT = setTimeout(() => t.classList.add('hidden'), 3500);
}

/* ---------------------------------------------------------------- subida */
let picked = [];
function guessKind(name) {
  const n = name.toLowerCase();
  if (n.includes('inventory') || n.includes('invent')) return 'Inventory';
  if (n.includes('catal')) return 'Cataligent';
  if (n.includes('ssr') || n.includes('pim')) return 'SSR';
  return 'Se identificará por columnas';
}
function openUpload() { picked = []; drawPicked(); $('#upMsg').textContent = ''; $('#uploadModal').classList.remove('hidden'); }
function closeUpload() { $('#uploadModal').classList.add('hidden'); }
function drawPicked() {
  $('#fileList').innerHTML = picked.map(f => `<li><span>${esc(f.name)} <span class="muted">(${(f.size / 1048576).toFixed(1)} MB)</span></span><span class="k">${guessKind(f.name)}</span></li>`).join('');
  $('#btnProcess').disabled = picked.length !== 3;
  const m = $('#upMsg'); m.className = 'msg';
  m.textContent = picked.length && picked.length !== 3 ? `Seleccionaste ${picked.length} archivo(s); se necesitan exactamente 3.` : '';
}
function addFiles(list) {
  for (const f of list) {
    if (!/\.xlsx$/i.test(f.name)) { toast(`"${f.name}" no es .xlsx`, true); continue; }
    picked = picked.filter(p => p.name !== f.name).concat(f);
  }
  if (picked.length > 3) picked = picked.slice(-3);
  drawPicked();
}
async function processUpload() {
  const msg = $('#upMsg'), btn = $('#btnProcess');
  btn.disabled = true; msg.className = 'msg';
  try {
    const files = [];
    for (const f of picked) files.push({ name: f.name, buf: await f.arrayBuffer() });
    const meta = await processFiles(files, todayISO());
    closeUpload();
    await load();
    toast(`Listo: ${fmt(meta.ssr.rows)} artículos procesados`);
  } catch (e) {
    msg.className = 'msg err'; msg.textContent = e.message; btn.disabled = false;
  }
}

const DEMO_REF = '2026-03-16';
async function loadDemo() {
  if (S.rows.length && !S.meta.demo && !confirm('Esto reemplaza los datos guardados en este navegador por la demo. ¿Continuar?')) return;
  try {
    await busy('Descargando los archivos de demostración…');
    const files = [];
    for (const n of ['SSR.xlsx', 'Cataligent.xlsx', 'Inventory.xlsx']) {
      const r = await fetch('demo/' + n);
      if (!r.ok) throw new Error('No se encontró demo/' + n);
      files.push({ name: n, buf: await r.arrayBuffer() });
    }
    await processFiles(files, DEMO_REF, true);
    S.filters = {}; S.search = ''; S.onlyFlagged = false; $('#search').value = '';
    await load();
    toast('Demo cargada');
  } catch (e) { done(); toast(e.message, true); }
}

async function reprocess() {
  const files = await DB.get('files');
  if (!files) return toast('No hay archivos guardados', true);
  const ref = $('#refDate').value || todayISO();
  try {
    await processFiles(files, ref, S.meta && S.meta.demo);
    await load();
    toast(`Recalculado con fecha de referencia ${ref}`);
  } catch (e) { toast(e.message, true); }
}

function openMore(anchor) {
  closePops();
  place($('#moreMenu'), anchor);
}
async function moreAction(m) {
  closePops();
  if (m === 'demo') return loadDemo();
  if (m === 'flagsOut') return saveBlob(new Blob([JSON.stringify(S.flags, null, 1)], { type: 'application/json' }), `NAM_marcas_${todayISO()}.json`);
  if (m === 'wipe') {
    if (!confirm('Se borrarán los archivos, la hoja, el dashboard y las marcas guardados en este navegador. No se puede deshacer. ¿Continuar?')) return;
    await DB.clear(); localStorage.removeItem('nam.prefs');
    S.rows = []; S.cols = []; S.flags = {}; S.filters = {};
    showEmpty(true); toast('Datos borrados de este navegador');
  }
}

/* ---------------------------------------------------------------- eventos */
function wire() {
  document.querySelectorAll('.tab').forEach(b => b.onclick = () => switchTab(b.dataset.tab));
  $('#btnUpload').onclick = openUpload;
  $('#btnProcess').onclick = processUpload;
  $('#fileInput').onchange = e => { addFiles(e.target.files); e.target.value = ''; };
  const drop = $('#drop');
  drop.ondragover = e => { e.preventDefault(); drop.classList.add('over'); };
  drop.ondragleave = () => drop.classList.remove('over');
  drop.ondrop = e => { e.preventDefault(); drop.classList.remove('over'); addFiles(e.dataTransfer.files); };
  $('#btnReprocess').onclick = reprocess;
  $('#btnDownload').onclick = downloadFull;
  $('#btnDemo').onclick = loadDemo;
  $('#btnMore').onclick = e => { e.stopPropagation(); openMore(e.currentTarget); };
  $('#moreMenu').onclick = e => { const b = e.target.closest('[data-m]'); if (b) moreAction(b.dataset.m); };
  $('#flagsIn').onchange = async e => {
    const f = e.target.files[0]; e.target.value = ''; closePops();
    if (!f) return;
    try {
      const data = JSON.parse(await f.text());
      Object.assign(S.flags, data); await DB.set('flags', S.flags);
      renderBody(true); toast(`${fmt(Object.keys(data).length)} marcas importadas`);
    } catch (err) { toast('Archivo de marcas no válido', true); }
  };

  let st;
  $('#search').oninput = e => { clearTimeout(st); st = setTimeout(() => { S.search = e.target.value.trim().toLowerCase(); applyFilters(); }, 200); };
  $('#grid').addEventListener('scroll', () => requestAnimationFrame(() => renderBody(false)));
  window.addEventListener('resize', () => renderBody(true));

  $('#thead').addEventListener('click', e => {
    const f = e.target.closest('[data-filter]');
    if (f) { e.stopPropagation(); return openFilter(f.dataset.filter, f); }
    const s = e.target.closest('[data-sort]');
    if (s) {
      const col = s.dataset.sort;
      S.sort = S.sort && S.sort.col === col ? (S.sort.dir > 0 ? { col, dir: -1 } : null) : { col, dir: 1 };
      applyFilters();
    }
  });
  // redimensionar columnas
  $('#thead').addEventListener('mousedown', e => {
    const g = e.target.dataset.grip; if (!g) return;
    e.preventDefault();
    const x0 = e.clientX, w0 = colW(g);
    const move = ev => { S.widths[g] = Math.max(50, w0 + ev.clientX - x0); renderHead(); };
    const up = () => { document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up); savePrefs(); };
    document.addEventListener('mousemove', move); document.addEventListener('mouseup', up);
  });
  $('#tbody').addEventListener('click', e => {
    const f = e.target.closest('[data-flag]'); if (!f) return;
    const r = S.rows[+f.dataset.flag];
    setFlags([r[0]], !(r[0] in S.flags));
  });
  $('#presets').onclick = e => {
    const b = e.target.closest('[data-p]'); if (!b) return;
    const p = PRESETS.find(x => x.id === b.dataset.p);
    if (p.flagged) S.onlyFlagged = !S.onlyFlagged;
    else {
      const on = Object.entries(p.f).every(([c, v]) => sameSet(S.filters[c], v));
      Object.entries(p.f).forEach(([c, v]) => setFilter(c, on ? null : v));
    }
    applyFilters();
  };
  $('#chips').onclick = e => {
    const rm = e.target.closest('[data-rm]'); if (!rm) return;
    const k = rm.dataset.rm;
    if (k === '__all') { S.filters = {}; S.onlyFlagged = false; S.search = ''; $('#search').value = ''; }
    else if (k === '__flag') S.onlyFlagged = false;
    else if (k === '__search') { S.search = ''; $('#search').value = ''; }
    else delete S.filters[k];
    applyFilters();
  };
  $('#btnCols').onclick = e => { e.stopPropagation(); openColMenu(e.currentTarget); };
  $('#btnExport').onclick = exportView;
  $('#btnFlagAll').onclick = () => {
    const ids = [...new Set(S.view.map(i => S.rows[i][0]))];
    if (ids.length > 500 && !confirm(`¿Marcar ${fmt(ids.length)} artículos?`)) return;
    setFlags(ids, true).then(() => toast(`${fmt(ids.length)} artículos marcados`));
  };
  $('#btnUnflagAll').onclick = () => {
    const ids = [...new Set(S.view.map(i => S.rows[i][0]))].filter(id => id in S.flags);
    if (!ids.length) return toast('No hay marcados en la vista');
    setFlags(ids, false).then(() => toast(`${fmt(ids.length)} marcas quitadas`));
  };
  document.addEventListener('mousedown', e => { if (!e.target.closest('.popover') && !e.target.closest('[data-filter]') && !e.target.closest('#btnCols') && !e.target.closest('#btnMore')) closePops(); });
  document.addEventListener('keydown', e => { if (e.key === 'Escape') { closePops(); closeUpload(); } });
  $('#useFilters').onchange = renderDash;
  $('#dimSelect').onchange = e => { S.dim = e.target.value; savePrefs(); renderDash(); };
  $('#horizon').onchange = () => upcoming(dashRows());
}

wire();
load().catch(e => toast('No se pudo cargar: ' + e.message, true));
