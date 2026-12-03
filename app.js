'use strict';
/* NAM Image & Copy Report — UI. No dependencies. Data stays in this browser (IndexedDB). */

const $ = (s, el = document) => el.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const fmt = n => typeof n === 'number' ? n.toLocaleString('en-US') : n;
const pct = (a, b) => b ? Math.round(a * 100 / b) + '%' : '—';
const { COLUMNS, GROUPS, MONTHS } = ENGINE;

/* ------------------------------------------------ status colors (shared with the Excel) */
const GROUP_STYLE = {
  ok: { fill: 'D9EAD3', color: '1E4620', css: 'ok' }, av: { fill: 'D9EAD3', color: '1E4620', css: 'av' },
  nb: { fill: 'E7E6E6', color: '595959', css: 'nb' }, od: { fill: 'F4CCCC', color: '8A1C1C', css: 'od' },
  fl: { fill: 'FCE5CD', color: '7A3E00', css: 'fl' }, rk: { fill: 'FCE5CD', color: '7A3E00', css: 'rk' },
  rd: { fill: 'FCE5CD', color: '7A3E00', css: 'rd' }, or: { fill: 'FFF2CC', color: '6B5300', css: 'or' },
};
const STATUS_COLS = new Set(['Inventory', 'PIM Image', 'NOVA Image', 'PIM Copy', 'Image Status', 'Copy Status',
  'Order in Cataligent', 'Change RID', 'Image Due Date Status', 'Copy Due Date Status']);
/** Color group of a value in a given column, or null. */
function groupOf(col, v) {
  if (v === 'Not Bought') return 'nb';
  if (v === 'Order') return 'or';
  if (!STATUS_COLS.has(col) || typeof v !== 'string') return null;
  if (v === 'Overdue') return 'od';
  if (v === 'Flag to Studio' || v === 'To Flag Studio' || v === 'No Image Due Date') return 'fl';
  if (v === 'Risk Due Date') return 'rk';
  if (col === 'Change RID') return v === 'True' ? 'rd' : v === 'False' ? 'ok' : null;
  if (v === 'Available') return 'av';
  if (v === 'On Time' || v === 'Yes') return 'ok';
  return null;
}
const barColor = g => g ? `var(--${GROUP_STYLE[g].css}-bar)` : 'var(--ne-bar)';

const FILTER_COLS = ['Month', 'Year', 'Campaign', 'Sport', 'Label', 'Inventory', 'Order in Cataligent', 'Image Status', 'Copy Status',
  'Change RID', 'Production Location'];
const val = (r, c) => r[S.ci[c]];
const either = (r, a, b = a) => val(r, 'Image Status') === a || val(r, 'Copy Status') === b;
const PRESETS = [
  { id: 'or', label: 'Order', test: r => val(r, 'Order in Cataligent') === 'Order' },
  { id: 'od', label: 'Overdue', test: r => either(r, 'Overdue') },
  { id: 'fl', label: 'Flag to Studio', test: r => either(r, 'Flag to Studio', 'To Flag Studio') },
  { id: 'rk', label: 'Risk Due Date', test: r => either(r, 'Risk Due Date') },
  { id: 'rd', label: 'Change RID = True', test: r => val(r, 'Change RID') === 'True' },
  { id: 'nb', label: 'Hide Not Bought', test: r => val(r, 'Inventory') !== 'Not Bought' },
];
const WIDTH = { 'ID': 96, 'B2C Product Name': 220, 'Campaign': 170, 'Holiday Category': 130, 'Month': 96, 'Year': 64,
  'Inventory Total': 110, 'Production Location': 150, 'Image Due Date Status': 160, 'Copy Due Date Status': 160 };
const colW = c => S.widths[c] || WIDTH[c] || (STATUS_COLS.has(c) ? 140 : 118);

const S = {
  prepared: null, cols: [], rows: [], ci: {}, dateCols: new Set(), today: '',
  visible: [], filters: {}, search: '', sort: null, preset: null, view: [], widths: {}, sel: new Set(), dim: 'Sport',
};

/* ------------------------------------------------ storage */
const DB = {
  _db: null,
  open() {
    if (this._db) return Promise.resolve(this._db);
    return new Promise((ok, ko) => {
      const rq = indexedDB.open('nam-image-copy-report', 1);
      rq.onupgradeneeded = () => rq.result.createObjectStore('kv');
      rq.onsuccess = () => { this._db = rq.result; ok(this._db); };
      rq.onerror = () => ko(rq.error);
    });
  },
  async get(k) { const db = await this.open(); return new Promise((ok, ko) => { const rq = db.transaction('kv').objectStore('kv').get(k); rq.onsuccess = () => ok(rq.result); rq.onerror = () => ko(rq.error); }); },
  async set(k, v) { const db = await this.open(); return new Promise((ok, ko) => { const tx = db.transaction('kv', 'readwrite'); tx.objectStore('kv').put(v, k); tx.oncomplete = ok; tx.onerror = () => ko(tx.error); }); },
  async clear() { const db = await this.open(); return new Promise((ok, ko) => { const tx = db.transaction('kv', 'readwrite'); tx.objectStore('kv').clear(); tx.oncomplete = ok; tx.onerror = () => ko(tx.error); }); },
};

/** TODAY = system date, local time zone. */
const todayISO = () => { const d = new Date(); return new Date(d.getTime() - d.getTimezoneOffset() * 6e4).toISOString().slice(0, 10); };
const longDate = isoStr => new Date(isoStr + 'T12:00:00').toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
const tick = () => new Promise(r => setTimeout(r, 30));
async function busy(msg) { $('#busyMsg').textContent = msg; $('#busy').classList.remove('hidden'); await tick(); }
function done() { $('#busy').classList.add('hidden'); }

/* ------------------------------------------------ load + evaluate */
async function load() {
  S.prepared = await DB.get('prepared');
  restorePrefs();
  if (S.prepared && (S.prepared.meta || {}).version !== ENGINE.VERSION) {
    // Stored with the previous rules: the source files must be processed again.
    S.prepared = null; await DB.clear();
    toast('The rules changed: upload the three files again.', true);
  }
  evaluateNow();
}

/** Re-runs every rule with today's date. Called on open, after an upload and at midnight. */
function evaluateNow() {
  S.today = todayISO();
  $('#reportDate').textContent = longDate(S.today);
  if (!S.prepared) { S.rows = []; showEmpty(true); return; }
  const res = ENGINE.evaluate(S.prepared, S.today);
  S.cols = res.columns; S.rows = res.rows; S.dateCols = res.dateCols;
  S.ci = Object.fromEntries(S.cols.map((c, i) => [c, i]));
  S.visible = S.visible.filter(c => c in S.ci);
  if (!S.visible.length) S.visible = COLUMNS.slice();
  Object.keys(S.filters).forEach(c => { if (!(c in S.ci)) delete S.filters[c]; });
  const ids = new Set(S.rows.map(r => r[0]));
  S.sel = new Set([...S.sel].filter(id => ids.has(id)));
  showEmpty(false);
  renderInfo();
  applyFilters();
  switchTab(S.tab || 'sheet', false);
}

function showEmpty(on) {
  $('#empty').classList.toggle('hidden', !on);
  document.querySelectorAll('.tabpane').forEach(p => p.classList.add('hidden'));
  if (!on) $('#tab-' + currentTab()).classList.remove('hidden');
  else if (currentTab() === 'rules') { $('#empty').classList.add('hidden'); $('#tab-rules').classList.remove('hidden'); }
  $('#btnDownload').disabled = on;
  if (on) { $('#dataLoaded').textContent = 'No data'; $('#warnings').classList.add('hidden'); }
}

function renderInfo() {
  const m = S.prepared.meta;
  const loaded = new Date(m.loaded_at);
  const loadedISO = new Date(loaded.getTime() - loaded.getTimezoneOffset() * 6e4).toISOString().slice(0, 10);
  const age = Math.round((Date.parse(S.today) - Date.parse(loadedISO)) / 864e5);
  const el = $('#dataLoaded');
  el.textContent = loaded.toLocaleString('en-US', { month: 'short', day: 'numeric', year: 'numeric', hour: 'numeric', minute: '2-digit' }) +
    (age > 0 ? ` (${age} day${age > 1 ? 's' : ''} ago)` : '');
  el.classList.toggle('stale', age > 1);
  const w = warningsList(m);
  $('#warnings').innerHTML = w.map(x => `<div>${esc(x)}</div>`).join('');
  $('#warnings').classList.toggle('hidden', !w.length);
}

function warningsList(m) {
  const w = [];
  if (m.ssr.duplicate_ids) w.push(`SSR: ${fmt(m.ssr.duplicate_ids)} article ID(s) appeared more than once; one row was kept for each (e.g. ${m.ssr.duplicate_examples.slice(0, 5).join(', ')}).`);
  if (m.cataligent.ids_with_multiple_orders) w.push(`Cataligent: ${fmt(m.cataligent.ids_with_multiple_orders)} article(s) had more than one order; the order with the most recent RID was used.`);
  if (m.ssr.invalid_online_from) w.push(`SSR: ${fmt(m.ssr.invalid_online_from)} article(s) have no valid Online From date (Month / Year = "No Date").`);
  if (!m.cataligent.has_copy_due) w.push('Cataligent has no US Copy Due Date column: Copy Due Date Status and Copy Status use Image Due Date.');
  if (!m.inventory.articles) w.push('Inventory: none of the SSR article IDs was found in the Inventory file, so every article is Not Bought.');
  if (!m.cataligent.articles) w.push('Cataligent: none of the SSR article IDs was found in the Cataligent file, so every bought article is Order.');
  if (!m.holiday_from) w.push('No "Holiday Category" column was found in the SSR or Cataligent file: the column is empty.');
  return w;
}

/* ------------------------------------------------ preferences */
function savePrefs() {
  localStorage.setItem('namReport.prefs', JSON.stringify({ visible: S.visible, filters: S.filters, search: S.search, sort: S.sort,
    preset: S.preset, widths: S.widths, tab: currentTab(), dim: S.dim }));
}
function restorePrefs() {
  let p = {};
  try { p = JSON.parse(localStorage.getItem('namReport.prefs') || '{}'); } catch (e) { /* ignore */ }
  S.visible = p.visible || COLUMNS.slice();
  S.filters = p.filters || {};
  S.search = p.search || ''; $('#search').value = S.search;
  S.sort = p.sort || null; S.widths = p.widths || {};
  S.preset = PRESETS.some(x => x.id === p.preset) ? p.preset : null;
  S.tab = p.tab || 'sheet'; S.dim = p.dim || 'Sport';
}

/* ------------------------------------------------ filtering */
function rowPasses(r, skipCol) {
  if (S.preset && skipCol !== '__preset') {
    const p = PRESETS.find(x => x.id === S.preset);
    if (p && !p.test(r)) return false;
  }
  for (const [c, vals] of Object.entries(S.filters)) {
    if (c === skipCol) continue;
    if (!vals.includes(String(r[S.ci[c]] ?? ''))) return false;
  }
  if (S.search) {
    let hit = false;
    for (const v of r) { if (v != null && String(v).toLowerCase().includes(S.search)) { hit = true; break; } }
    if (!hit) return false;
  }
  return true;
}

function cmpVals(a, b, col) {
  if (col === 'Month') { a = MONTHS.indexOf(a); b = MONTHS.indexOf(b); if (a < 0) a = 99; if (b < 0) b = 99; return a - b; }
  const na = typeof a === 'number', nb = typeof b === 'number';
  if (na && nb) return a - b;
  if (na) return -1; if (nb) return 1;
  return String(a ?? '').localeCompare(String(b ?? ''), 'en', { numeric: true });
}

function applyFilters() {
  const view = [];
  for (let i = 0; i < S.rows.length; i++) if (rowPasses(S.rows[i])) view.push(i);
  if (S.sort && S.sort.col in S.ci) {
    const j = S.ci[S.sort.col], d = S.sort.dir;
    view.sort((x, y) => d * cmpVals(S.rows[x][j], S.rows[y][j], S.sort.col) || x - y);
  }
  S.view = view;
  savePrefs();
  renderPresets(); renderFilterBar(); renderChips(); renderHead(); renderBody(true); renderSel();
  $('#rowCount').textContent = `${fmt(view.length)} of ${fmt(S.rows.length)} articles`;
  $('#dlView').textContent = fmt(view.length); $('#dlAll').textContent = fmt(S.rows.length);
  if (currentTab() === 'dash') renderDash();
}
function setFilter(col, vals) { if (!vals || !vals.length) delete S.filters[col]; else S.filters[col] = vals.map(String); }

function renderPresets() {
  $('#presets').innerHTML = PRESETS.map(p => `<button class="preset ${S.preset === p.id ? 'on' : ''}" data-p="${p.id}">${esc(p.label)}</button>`).join('');
}
function renderFilterBar() {
  $('#filterbar').innerHTML = FILTER_COLS.filter(c => c in S.ci).map(c => {
    const f = S.filters[c];
    const label = !f ? 'All' : f.length === 1 ? (f[0] || '(Blank)') : `${f.length} selected`;
    return `<button class="fchip ${f ? 'on' : ''}" data-filter="${esc(c)}">${esc(c)}: <b>${esc(label)}</b> ▾</button>`;
  }).join('');
}
function renderChips() {
  const chips = Object.entries(S.filters).filter(([c]) => !FILTER_COLS.includes(c)).map(([c, v]) =>
    `<span class="chip"><span><b>${esc(c)}:</b> ${esc(v.length > 2 ? v.length + ' values' : v.map(x => x || '(Blank)').join(', '))}</span><button data-rm="${esc(c)}" aria-label="Remove filter">×</button></span>`);
  if (S.search) chips.push(`<span class="chip"><span><b>Search:</b> ${esc(S.search)}</span><button data-rm="__search" aria-label="Clear search">×</button></span>`);
  if (Object.keys(S.filters).length || S.search || S.preset) chips.push('<span class="chip clear" data-rm="__all">Clear all filters</span>');
  $('#chips').innerHTML = chips.join('');
}

/* ------------------------------------------------ grid */
function renderHead() {
  $('#colgroup').innerHTML = '<col style="width:34px">' + S.visible.map(c => `<col style="width:${colW(c)}px">`).join('');
  // group band (like the Excel)
  const gOf = c => { for (const [g, cs] of GROUPS) if (cs.includes(c)) return g; return 'CATALIGENT DATA'; };
  const bands = []; S.visible.forEach(c => { const g = gOf(c); if (bands.length && bands[bands.length - 1][0] === g) bands[bands.length - 1][1]++; else bands.push([g, 1]); });
  const groupRow = '<tr class="groups"><th class="sel g-empty"></th>' + bands.map(([g, n], k) => `<th colspan="${n}" class="${k === 0 ? '' : ''}">${esc(g)}</th>`).join('') + '</tr>';
  const allSel = S.view.length > 0 && S.view.every(i => S.sel.has(S.rows[i][0]));
  const th = S.visible.map((c, k) => {
    const filtered = c in S.filters, sorted = S.sort && S.sort.col === c;
    const arrow = sorted ? (S.sort.dir > 0 ? ' ↑' : ' ↓') : '';
    return `<th class="${k === 0 && c === 'ID' ? 'stk' : ''} ${filtered ? 'filtered' : ''}" title="${esc(c)}">
      <div class="hd"><span class="name" data-sort="${esc(c)}">${esc(c)}${arrow}</span>
      <button class="fbtn" data-filter="${esc(c)}" aria-label="Filter ${esc(c)}">▾</button></div><span class="grip" data-grip="${esc(c)}"></span></th>`;
  }).join('');
  $('#thead').innerHTML = groupRow + `<tr class="heads"><th class="sel"><input type="checkbox" data-selall ${allSel ? 'checked' : ''} aria-label="Select all filtered"></th>${th}</tr>`;
}

function cellHtml(c, v) {
  if (v === null || v === undefined || v === '') return '';
  const g = groupOf(c, v);
  if (g) return `<span class="pill g-${GROUP_STYLE[g].css}">${esc(v)}</span>`;
  if (typeof v === 'number') return fmt(v);
  if (['No Date', 'Not Found'].includes(v)) return `<span class="dim">${esc(v)}</span>`;
  return esc(v);
}

let lastRange = '';
function renderBody(force) {
  const g = $('#grid'), rh = 30, total = S.view.length;
  const first = Math.max(0, Math.floor(g.scrollTop / rh) - 10);
  const last = Math.min(total, first + Math.ceil(g.clientHeight / rh) + 20);
  const key = `${first}:${last}:${total}`;
  if (!force && key === lastRange) return;
  lastRange = key;
  const cols = S.visible.map(c => [c, S.ci[c]]);
  const span = cols.length + 1;
  let h = `<tr style="height:${first * rh}px"><td colspan="${span}" style="padding:0;border:0;height:${first * rh}px"></td></tr>`;
  for (let k = first; k < last; k++) {
    const i = S.view[k], r = S.rows[i], on = S.sel.has(r[0]);
    h += `<tr data-i="${i}" class="${on ? 'selected' : ''}"><td class="sel"><input type="checkbox" data-sel="${i}" ${on ? 'checked' : ''} aria-label="Select ${esc(r[0])}"></td>`;
    cols.forEach(([c, j], n) => {
      h += `<td class="${n === 0 && c === 'ID' ? 'stk' : ''}${typeof r[j] === 'number' ? ' num' : ''}" title="${esc(r[j])}">${cellHtml(c, r[j])}</td>`;
    });
    h += '</tr>';
  }
  const rest = (total - last) * rh;
  h += `<tr style="height:${rest}px"><td colspan="${span}" style="padding:0;border:0;height:${rest}px"></td></tr>`;
  if (!total) h = `<tr><td colspan="${span}" style="padding:30px;text-align:center" class="dim">No articles match the filters.</td></tr>`;
  $('#tbody').innerHTML = h;
}

/* ------------------------------------------------ selection + Copy IDs */
function renderSel() {
  const n = S.sel.size;
  $('#selCount').textContent = `${fmt(n)} selected`;
  $('#btnCopy').disabled = !n; $('#btnClearSel').disabled = !n;
  const inView = S.view.filter(i => S.sel.has(S.rows[i][0])).length;
  const all = $('#selAll');
  all.checked = S.view.length > 0 && inView === S.view.length;
  all.indeterminate = inView > 0 && inView < S.view.length;
  const h = $('[data-selall]'); if (h) { h.checked = all.checked; h.indeterminate = all.indeterminate; }
}
function selectFiltered(on) {
  S.view.forEach(i => { const id = S.rows[i][0]; if (on) S.sel.add(id); else S.sel.delete(id); });
  renderBody(true); renderSel();
}
/** IDs in the order shown in the report; selected IDs hidden by the filters go last. */
function selectedIds() {
  const out = [], seen = new Set();
  S.view.forEach(i => { const id = S.rows[i][0]; if (S.sel.has(id)) { out.push(id); seen.add(id); } });
  S.rows.forEach(r => { if (S.sel.has(r[0]) && !seen.has(r[0])) out.push(r[0]); });
  return out.map(x => String(x).trim()).filter(Boolean);
}
async function copyIds() {
  const ids = selectedIds();
  const txt = ids.join('\n');
  try { await navigator.clipboard.writeText(txt); }
  catch (e) {
    const ta = document.createElement('textarea'); ta.value = txt; ta.style.position = 'fixed'; ta.style.opacity = '0';
    document.body.appendChild(ta); ta.select(); document.execCommand('copy'); ta.remove();
  }
  const hidden = ids.length - S.view.filter(i => S.sel.has(S.rows[i][0])).length;
  toast(`${fmt(ids.length)} ID${ids.length === 1 ? '' : 's'} copied${hidden ? ` (${fmt(hidden)} not in the current filter)` : ''}`);
}

/* ------------------------------------------------ Excel-like filter popover */
function openFilter(col, anchor) {
  closePops();
  const j = S.ci[col], counts = new Map();
  for (const r of S.rows) { if (!rowPasses(r, col)) continue; const v = String(r[j] ?? ''); counts.set(v, (counts.get(v) || 0) + 1); }
  (S.filters[col] || []).forEach(v => { if (!counts.has(v)) counts.set(v, 0); });
  const num = v => v !== '' && !isNaN(v) ? +v : v;
  const vals = [...counts.keys()].sort((a, b) => cmpVals(num(a), num(b), col));
  const sel = new Set(S.filters[col] || vals);
  const pop = $('#filterPop');
  pop.innerHTML = `
    <div class="sort"><button class="btn small" data-s="1">Sort A → Z</button><button class="btn small" data-s="-1">Sort Z → A</button></div>
    <input type="search" placeholder="Search values…" aria-label="Search values">
    <div class="vals"></div>
    <div class="foot"><button class="btn small ghost" data-act="clear">Clear filter</button><button class="btn small primary" data-act="ok">Apply</button></div>`;
  const box = $('.vals', pop), input = $('input', pop);
  const draw = () => {
    const q = input.value.toLowerCase();
    const shown = vals.filter(v => !q || v.toLowerCase().includes(q));
    const all = shown.length && shown.every(v => sel.has(v));
    box.innerHTML = `<label><input type="checkbox" data-all ${all ? 'checked' : ''}><span class="v"><b>(Select all${q ? ' matches' : ''})</b></span></label>` +
      shown.slice(0, 1500).map(v => `<label><input type="checkbox" data-v="${esc(v)}" ${sel.has(v) ? 'checked' : ''}><span class="v">${esc(v || '(Blank)')}</span><span class="n">${fmt(counts.get(v))}</span></label>`).join('') +
      (shown.length > 1500 ? '<div class="dim" style="padding:4px 8px">… search to see more</div>' : '');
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
      if (!chosen.length) return toast('Select at least one value', true);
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
  const r = anchor.getBoundingClientRect(), w = pop.offsetWidth;
  pop.style.left = Math.max(8, Math.min(window.innerWidth - w - 8, r.left)) + 'px';
  pop.style.top = Math.max(8, Math.min(window.innerHeight - pop.offsetHeight - 8, r.bottom + 4)) + 'px';
}
function closePops() { ['#filterPop', '#colMenu', '#moreMenu', '#dlMenu'].forEach(s => $(s).classList.add('hidden')); }

function openColMenu(anchor) {
  closePops();
  const extra = S.cols.slice(COLUMNS.length);
  const groups = [...GROUPS.map(([g, cs]) => [g, cs]), ['CATALIGENT DATA', extra]];
  const m = $('#colMenu');
  m.innerHTML = `<div style="display:flex;gap:6px;padding:4px"><button class="btn small" data-c="def">Default</button><button class="btn small" data-c="all">All columns</button></div>` +
    groups.filter(([, cs]) => cs.length).map(([t, cs]) => `<h4>${esc(t)}</h4>` + cs.map(c =>
      `<label><input type="checkbox" data-col="${esc(c)}" ${S.visible.includes(c) ? 'checked' : ''} ${c === 'ID' ? 'disabled' : ''}> ${esc(c)}</label>`).join('')).join('');
  m.onchange = e => {
    const c = e.target.dataset.col; if (!c) return;
    S.visible = e.target.checked ? S.cols.filter(x => x === c || S.visible.includes(x)) : S.visible.filter(x => x !== c);
    applyFilters();
  };
  m.onclick = e => {
    const a = e.target.dataset.c; if (!a) return;
    S.visible = a === 'all' ? S.cols.slice() : COLUMNS.slice();
    closePops(); applyFilters();
  };
  place(m, anchor);
}

/* ------------------------------------------------ Excel export */
const HEAD_COLORS = {
  'ARTICLE DETAILS': ['E2B3E0', 'F4D9F2', '000000'], 'LAUNCH DETAILS': ['F4B183', 'FCE4D6', '000000'],
  'MARKET / STOCK': ['4A86E8', 'D9EAD3', 'FFFFFF'], 'IMAGE': ['C27BD6', 'E9D2F0', 'FFFFFF'],
  'COPY': ['FFF176', 'FFF9C4', '000000'], 'CATALIGENT': ['595959', 'D9D9D9', 'FFFFFF'], 'DUE DATE STATUS': ['000000', 'D9D9D9', 'FFFFFF'],
  'CATALIGENT DATA': ['A6A6A6', 'EDEDED', '000000'],
};
const XW = { 'ID': 11, 'Holiday Category': 16, 'Campaign': 24, 'B2C Product Name': 32, 'Sport': 14, 'Activity': 14, 'Label': 14, 'Month': 11, 'Year': 7,
  'Inventory': 11, 'Inventory Total': 11, 'PIM Image': 10, 'NOVA Image': 10, 'PIM Copy': 10, 'Image Status': 15, 'Copy Status': 15,
  'Order in Cataligent': 11, 'Production Location': 18, 'Product Receipt Status': 16, 'Change RID': 11, 'Image Due Date Status': 18,
  'Copy Due Date Status': 18 };

function cellOut(col, v, dateCol) {
  if (dateCol && typeof v === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(v)) return { v: new Date(v + 'T00:00:00Z'), s: { date: true } };
  if (col === 'Year' && /^\d{4}$/.test(v)) return +v;
  const g = groupOf(col, v);
  if (g) { const st = GROUP_STYLE[g]; return { v, s: { fill: st.fill, color: st.color, bold: !!st.bold } }; }
  return v;
}

async function downloadExcel(scope) {
  closePops();
  const idx = scope === 'view' ? S.view : S.rows.map((_, i) => i);
  if (!idx.length) return toast('There are no rows to download', true);
  await busy('Building the Excel file…');
  try {
    const cols = S.cols, n = cols.length, L = XLSX.letter;
    const gOf = c => { for (const [g, cs] of GROUPS) if (cs.includes(c)) return g; return 'CATALIGENT DATA'; };
    // row 1: colored group band (merged), row 2: headers
    const band = [], merges = [];
    let start = 0;
    cols.forEach((c, i) => {
      const g = gOf(c), [b, , f] = HEAD_COLORS[g];
      band.push({ v: i === start ? g : '', s: { fill: b, color: f, bold: true, center: true, size: 12 } });
      if (i === n - 1 || gOf(cols[i + 1]) !== g) { if (i > start) merges.push(`${L(start)}1:${L(i)}1`); start = i + 1; }
    });
    const head = cols.map(c => { const [, h] = HEAD_COLORS[gOf(c)]; return { v: c, s: { fill: h, bold: true, border: true } }; });
    const rows = [band, head];
    for (const i of idx) { const r = S.rows[i]; rows.push(cols.map((c, j) => cellOut(c, r[j], S.dateCols.has(c)))); }
    const report = { name: 'Report', rows, widths: cols.map(c => XW[c] || (ENGINE.DATE_COLS.has(c) ? 11 : Math.min(28, Math.max(10, c.length + 2)))),
      freeze: { row: 2, col: 2 }, autoFilter: `A2:${L(n - 1)}${idx.length + 2}`, merges };
    const blob = await XLSX.writeBook([report, infoSheet(idx, scope), rulesSheet()]);
    saveBlob(blob, `NAM_Image_Copy_Report_${S.today}${scope === 'view' ? '_filtered' : ''}.xlsx`);
    toast(`Excel downloaded: ${fmt(idx.length)} articles`);
  } catch (e) { toast('Could not build the Excel file: ' + e.message, true); } finally { done(); }
}

const EVAL_ORDER = 'Inventory → PIM Image → PIM Copy → NOVA Image → Order in Cataligent → RID and the other Cataligent columns → Image Due Date Status → Copy Due Date Status → Change RID; then Image Status and Copy Status';
const STATUS_ORDER = ['Overdue', 'Flag to Studio', 'To Flag Studio', 'No Image Due Date', 'Risk Due Date', 'True', 'On Time', 'Available', 'Yes', 'False', 'No', 'Order', 'Not Bought'];
const statusRank = v => { const k = STATUS_ORDER.indexOf(v); return k < 0 ? 50 : k; };
const SUMMARY_COLS = ['Inventory', 'Order in Cataligent', 'Image Status', 'Copy Status', 'Image Due Date Status', 'Copy Due Date Status', 'Change RID'];
function infoSheet(idx, scope) {
  const m = S.prepared.meta, b = { s: { bold: true } }, H = v => ({ v, s: { bold: true, fill: '000000', color: 'FFFFFF' } });
  const rows = [
    [{ v: 'NAM Image & Copy Report', s: { bold: true, size: 14 } }],
    [],
    [{ v: 'Report date (TODAY)', ...b }, { v: new Date(S.today + 'T00:00:00Z'), s: { date: true } }],
    [{ v: 'Data loaded', ...b }, new Date(m.loaded_at).toLocaleString('en-US')],
    [{ v: 'SSR file', ...b }, m.files.ssr], [{ v: 'Cataligent file', ...b }, m.files.cat], [{ v: 'Inventory file', ...b }, m.files.inv],
    [{ v: 'Rows in this file', ...b }, scope === 'view' ? `${idx.length} of ${S.rows.length} (filtered)` : `${idx.length} (all)`],
    [{ v: 'Total articles (unique SSR IDs)', ...b }, S.rows.length],
  ];
  for (const col of SUMMARY_COLS) {
    const j = S.ci[col], counts = new Map();
    idx.forEach(i => { const v = S.rows[i][j]; counts.set(v, (counts.get(v) || 0) + 1); });
    const list = [...counts.entries()].sort((x, y) => statusRank(x[0]) - statusRank(y[0]) || y[1] - x[1]);
    rows.push([], [H(col), H('Articles')]);
    list.forEach(([v, c]) => { const g = groupOf(col, v), st = g && GROUP_STYLE[g]; rows.push([st ? { v, s: { fill: st.fill, color: st.color, bold: !!st.bold } } : v, c]); });
  }
  const w = warningsList(m);
  if (w.length) { rows.push([], [H('Warnings')]); w.forEach(x => rows.push([x])); }
  return { name: 'Info', rows, widths: [38, 48, 28] };
}

function rulesSheet() {
  const rows = [[{ v: `Rules applied (evaluation order: ${EVAL_ORDER})`, s: { bold: true, wrap: true } }],
    [{ v: 'Business priority: Not Bought → Order → date checks → RID check. TODAY = system date when the report is opened.', s: { wrap: true } }]];
  for (const [title, head, body] of ENGINE.RULES) {
    rows.push([], [{ v: title, s: { bold: true, size: 12 } }]);
    rows.push(head.map(h => ({ v: h, s: { bold: true, fill: '000000', color: 'FFFFFF' } })));
    body.forEach(r => rows.push(r.map(v => ({ v, s: { wrap: true, border: true } }))));
  }
  return { name: 'Rules', rows, widths: [40, 70, 48, 26] };
}

function saveBlob(blob, name) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 4000);
}

/* ------------------------------------------------ tabs */
function currentTab() { return $('.tab.active').dataset.tab; }
function switchTab(t, save = true) {
  document.querySelectorAll('.tab').forEach(b => { b.classList.toggle('active', b.dataset.tab === t); b.setAttribute('aria-selected', b.dataset.tab === t); });
  document.querySelectorAll('.tabpane').forEach(p => p.classList.toggle('hidden', p.id !== 'tab-' + t));
  $('#empty').classList.toggle('hidden', !!S.rows.length || t === 'rules');
  if (!S.rows.length && t !== 'rules') $('#tab-' + t).classList.add('hidden');
  if (t === 'dash' && S.rows.length) renderDash();
  if (t === 'sheet' && S.rows.length) renderBody(true);
  if (save) savePrefs();
}

/* ------------------------------------------------ dashboard */
const DIMS = ['Sport', 'Label', 'Campaign', 'Activity', 'Holiday Category', 'Production Location', 'Month'];
function dashRows() { return $('#useFilters').checked ? S.view.map(i => S.rows[i]) : S.rows; }
function goSheet(filters, preset = undefined) {
  if (!$('#useFilters').checked) { S.filters = {}; S.search = ''; $('#search').value = ''; S.preset = null; }
  if (preset !== undefined) S.preset = preset;
  Object.entries(filters).forEach(([c, v]) => setFilter(c, v));
  switchTab('sheet');
  applyFilters();
  $('#grid').scrollTop = 0;
}

function renderDash() {
  if (!S.rows.length) return;
  const rows = dashRows();
  $('#dashScope').textContent = $('#useFilters').checked && rows.length !== S.rows.length
    ? `Showing ${fmt(rows.length)} of ${fmt(S.rows.length)} articles (report filters applied)` : `Showing all ${fmt(rows.length)} articles`;
  const n = f => rows.filter(f).length;
  const pre = id => PRESETS.find(p => p.id === id).test;
  const kpis = [
    ['Articles', rows.length, `Report date ${longDate(S.today)}`, null, null],
    ['Bought', n(r => val(r, 'Inventory') === 'Yes'), 'Inventory > 0', { filters: { 'Inventory': ['Yes'] } }, 'ok'],
    ['Not Bought', n(r => val(r, 'Inventory') === 'Not Bought'), 'Not in Inventory or 0', { filters: { 'Inventory': ['Not Bought'] } }, 'nb'],
    ['Order', n(pre('or')), 'Not in Cataligent', { preset: 'or' }, 'or'],
    ['Overdue', n(pre('od')), 'Image and/or copy', { preset: 'od' }, 'od'],
    ['Flag to Studio', n(pre('fl')), 'No due date', { preset: 'fl' }, 'fl'],
    ['Risk Due Date', n(pre('rk')), 'Due date < 7 days before Online From', { preset: 'rk' }, 'rk'],
    ['Change RID = True', n(pre('rd')), 'RID ≠ Online From', { preset: 'rd' }, 'rd'],
  ];
  $('#kpis').innerHTML = kpis.map(([l, v, s, , g], k) =>
    `<button class="kpi" data-k="${k}"><div class="lab">${g ? `<span class="dot" style="--c:${barColor(g)}"></span>` : ''}${esc(l)}</div><div class="val">${fmt(v)}</div><div class="sub">${esc(s)}</div></button>`).join('');
  $('#kpis').onclick = e => {
    const b = e.target.closest('.kpi'); if (!b) return;
    const a = kpis[+b.dataset.k][3] || {};
    goSheet(a.filters || {}, a.preset || null);
  };

  barList('#dImg', rows, 'Image Status'); barList('#dCopy', rows, 'Copy Status');
  locationTable(rows); monthChart(rows); statusByDim(rows); upcoming(rows);
  barList('#dRid', rows, 'Change RID'); barList('#dReceipt', rows, 'Product Receipt Status');
  sources();
}

const LOC_CATS = [
  ['Image Overdue', 'Image Status', 'Overdue', 'od'], ['Copy Overdue', 'Copy Status', 'Overdue', 'od'],
  ['Image Flag to Studio', 'Image Status', 'Flag to Studio', 'fl'], ['Copy To Flag Studio', 'Copy Status', 'To Flag Studio', 'fl'],
  ['Image Risk Due Date', 'Image Status', 'Risk Due Date', 'rk'], ['Copy Risk Due Date', 'Copy Status', 'Risk Due Date', 'rk'],
  ['Change RID = True', 'Change RID', 'True', 'rd'],
];
function locationTable(rows) {
  const m = new Map();
  for (const r of rows) {
    if (val(r, 'Order in Cataligent') !== 'Yes') continue;
    const loc = val(r, 'Production Location');
    if (!m.has(loc)) m.set(loc, { n: 0, k: LOC_CATS.map(() => 0) });
    const o = m.get(loc); o.n++;
    LOC_CATS.forEach(([, col, v], i) => { if (val(r, col) === v) o.k[i]++; });
  }
  const list = [...m.entries()].sort((a, b) => b[1].n - a[1].n);
  $('#locTable').innerHTML = list.length ? `<table class="mini"><thead><tr><th>Production Location</th><th class="r">Articles with order</th>${LOC_CATS.map(([l, , , g]) => `<th class="r"><span class="dot" style="--c:${barColor(g)}"></span>${l}</th>`).join('')}</tr></thead><tbody>` +
    list.map(([l, o]) => `<tr><td class="click" data-l="${esc(l)}"><b>${esc(l || '(Blank)')}</b></td><td class="r">${fmt(o.n)}</td>${o.k.map((v, i) => `<td class="r ${v ? 'click' : ''}" data-l="${esc(l)}" data-c="${i}">${v ? fmt(v) : '<span class="dim">0</span>'}</td>`).join('')}</tr>`).join('') +
    '</tbody></table>' : '<p class="muted">No bought articles with a Cataligent order in this selection.</p>';
  $('#locTable').onclick = e => {
    const td = e.target.closest('td[data-l]'); if (!td) return;
    const f = { 'Production Location': [td.dataset.l], 'Order in Cataligent': ['Yes'] };
    if (td.dataset.c !== undefined) { const [, col, v] = LOC_CATS[+td.dataset.c]; f[col] = [v]; }
    goSheet(f, null);
  };
}

const MONTH_STATUS = ['Overdue', 'Flag to Studio', 'To Flag Studio', 'Risk Due Date', 'On Time', 'Available', 'Order', 'Not Bought'];
function monthChart(rows) {
  const by = $('#monthBy').value, js = S.ci[by], jo = S.ci['Online From'], m = new Map();
  for (const r of rows) {
    const d = r[jo], key = /^\d{4}-\d{2}/.test(d) ? d.slice(0, 7) : 'No Date';
    if (!m.has(key)) m.set(key, new Map());
    const g = m.get(key); g.set(r[js], (g.get(r[js]) || 0) + 1);
  }
  const keys = [...m.keys()].sort((a, b) => a === 'No Date' ? 1 : b === 'No Date' ? -1 : a.localeCompare(b));
  const present = MONTH_STATUS.filter(s => keys.some(k => m.get(k).has(s)));
  $('#legMonth').innerHTML = present.map(s => `<span><span class="dot" style="--c:${barColor(groupOf(by, s))}"></span>${esc(s)}</span>`).join('');
  const max = Math.max(1, ...keys.map(k => [...m.get(k).values()].reduce((a, b) => a + b, 0)));
  const short = k => k === 'No Date' ? 'No date' : MONTHS[+k.slice(5) - 1].slice(0, 3) + ' ' + k.slice(2, 4);
  $('#chartMonth').innerHTML = keys.map(k => {
    const g = m.get(k), tot = [...g.values()].reduce((a, b) => a + b, 0);
    const segs = present.filter(s => g.get(s)).map(s => `<div style="height:${g.get(s) * 200 / max}px;background:${barColor(groupOf(by, s))}"></div>`).join('');
    return `<div class="col" data-k="${k}" data-t="${tot}"><div class="tot">${fmt(tot)}</div><div class="stack">${segs}</div><div class="lab">${short(k)}</div></div>`;
  }).join('') || '<p class="muted">No data.</p>';
  const el = $('#chartMonth');
  el.onmousemove = e => {
    const col = e.target.closest('.col'); if (!col) return hideTip();
    const g = m.get(col.dataset.k), tot = +col.dataset.t;
    tip(e, `<b>${short(col.dataset.k)}</b> · ${fmt(tot)} articles<br>` + present.filter(s => g.get(s)).map(s => `${esc(by)} ${esc(s)}: <b>${fmt(g.get(s))}</b> (${pct(g.get(s), tot)})`).join('<br>'));
  };
  el.onmouseleave = hideTip;
  el.onclick = e => {
    const col = e.target.closest('.col'); if (!col) return; hideTip();
    const k = col.dataset.k;
    if (k === 'No Date') return goSheet({ 'Month': ['No Date'] });
    goSheet({ 'Month': [MONTHS[+k.slice(5) - 1]], 'Year': [k.slice(0, 4)] });
  };
}

function statusByDim(rows) {
  const opts = DIMS.filter(d => d in S.ci);
  if (!opts.includes(S.dim)) S.dim = opts[0];
  $('#dimSelect').innerHTML = opts.map(d => `<option ${d === S.dim ? 'selected' : ''}>${esc(d)}</option>`).join('');
  $('#hDim').textContent = `Image and copy status by ${S.dim}`;
  stackedBars('#chartImg', '#legImg', rows, S.dim, 'Image Status');
  stackedBars('#chartCopy', '#legCopy', rows, S.dim, 'Copy Status');
}
function stackedBars(sel, legSel, rows, dim, stCol) {
  const jd = S.ci[dim], js = S.ci[stCol], groups = new Map();
  for (const r of rows) {
    const g = String(r[jd] ?? '') || '(Blank)';
    if (!groups.has(g)) groups.set(g, new Map());
    const m = groups.get(g); m.set(r[js], (m.get(r[js]) || 0) + 1);
  }
  let list = [...groups.entries()].map(([g, m]) => [g, m, [...m.values()].reduce((a, b) => a + b, 0)]);
  if (dim === 'Month') list.sort((a, b) => cmpVals(a[0], b[0], 'Month')); else list.sort((a, b) => b[2] - a[2]);
  list = list.slice(0, 15);
  const present = MONTH_STATUS.filter(s => list.some(([, m]) => m.has(s)));
  $(legSel).innerHTML = present.map(s => `<span><span class="dot" style="--c:${barColor(groupOf(stCol, s))}"></span>${esc(s)}</span>`).join('');
  const max = Math.max(1, ...list.map(x => x[2]));
  $(sel).innerHTML = list.map(([g, m, tot]) => {
    const segs = present.filter(s => m.get(s)).map(s =>
      `<div class="seg" style="width:${m.get(s) * 100 / max}%;background:${barColor(groupOf(stCol, s))}" data-g="${esc(g)}" data-s="${esc(s)}" data-n="${m.get(s)}" data-t="${tot}"></div>`).join('');
    return `<div class="row"><div class="lab" title="${esc(g)}">${esc(g)}</div><div class="track">${segs}</div><div class="tot">${fmt(tot)}</div></div>`;
  }).join('') || '<p class="muted">No data.</p>';
  const el = $(sel);
  el.onmousemove = e => { const s = e.target.closest('.seg'); if (!s) return hideTip(); tip(e, `<b>${esc(s.dataset.g)}</b><br>${esc(stCol)}: <b>${esc(s.dataset.s)}</b><br>${fmt(+s.dataset.n)} articles (${pct(+s.dataset.n, +s.dataset.t)})`); };
  el.onmouseleave = hideTip;
  el.onclick = e => { const s = e.target.closest('.seg'); if (!s) return; hideTip(); goSheet({ [stCol]: [s.dataset.s], [dim]: [s.dataset.g === '(Blank)' ? '' : s.dataset.g] }); };
}

function upcoming(rows) {
  const days = +$('#horizon').value;
  const dl = r => { const d = val(r, 'Online From'); return /^\d{4}-\d{2}-\d{2}$/.test(d) ? Math.round((Date.parse(d) - Date.parse(S.today)) / 864e5) : null; };
  const list = rows.map(r => [r, dl(r)]).filter(([r, d]) => d !== null && d >= 0 && d <= days && val(r, 'Inventory') === 'Yes' &&
    (val(r, 'Image Status') !== 'Available' || val(r, 'Copy Status') !== 'Available')).sort((a, b) => a[1] - b[1]);
  $('#upcoming').innerHTML = list.length ? `<table class="mini"><thead><tr><th>ID</th><th>B2C Product Name</th><th>Online From</th><th class="r">Days</th><th>Order in Cataligent</th><th>Image Status</th><th>Copy Status</th><th>Production Location</th></tr></thead><tbody>` +
    list.slice(0, 300).map(([r, d]) => `<tr><td class="click" data-id="${esc(r[0])}"><b>${esc(r[0])}</b></td><td>${esc(val(r, 'B2C Product Name'))}</td><td>${esc(val(r, 'Online From'))}</td><td class="r">${d}</td><td>${cellHtml('Order in Cataligent', val(r, 'Order in Cataligent'))}</td><td>${cellHtml('Image Status', val(r, 'Image Status'))}</td><td>${cellHtml('Copy Status', val(r, 'Copy Status'))}</td><td>${esc(val(r, 'Production Location'))}</td></tr>`).join('') +
    `</tbody></table>${list.length > 300 ? `<p class="muted">Showing 300 of ${fmt(list.length)}.</p>` : ''}` : `<p class="muted">Nothing missing with Online From in the next ${days} days.</p>`;
  $('#upcoming').onclick = e => { const td = e.target.closest('[data-id]'); if (td) goSheet({ 'ID': [td.dataset.id] }); };
}

function barList(sel, rows, col) {
  const j = S.ci[col], m = new Map();
  rows.forEach(r => { const v = String(r[j] ?? ''); m.set(v, (m.get(v) || 0) + 1); });
  const list = [...m.entries()].sort((a, b) => (STATUS_COLS.has(col) ? statusRank(a[0]) - statusRank(b[0]) : 0) || b[1] - a[1]).slice(0, 12);
  const max = Math.max(1, ...list.map(x => x[1]));
  $(sel).innerHTML = list.map(([k, v]) => `<div class="row" data-v="${esc(k)}" title="${esc(k)}: ${fmt(v)} (${pct(v, rows.length)})"><div class="lab"><span class="dot" style="--c:${barColor(groupOf(col, k))}"></span><span>${esc(k || '(Blank)')}</span></div><div><div class="bar" style="width:${v * 100 / max}%;background:${barColor(groupOf(col, k))}"></div></div><div class="n">${fmt(v)}</div></div>`).join('') || '<p class="muted">No data.</p>';
  $(sel).onclick = e => { const r = e.target.closest('.row'); if (r) goSheet({ [col]: [r.dataset.v] }); };
}

function sources() {
  const m = S.prepared.meta, f = m.files;
  $('#dSources').innerHTML = `<dl>
    <dt>SSR</dt><dd>${esc(f.ssr)} · ${fmt(m.ssr.articles)} unique articles</dd>
    <dt>Cataligent</dt><dd>${esc(f.cat)} · ${fmt(m.cataligent.rows_in_file ?? m.cataligent.rows)} rows in file · ${fmt(m.cataligent.articles)} SSR articles with an order</dd>
    <dt>Inventory</dt><dd>${esc(f.inv)} · ${fmt(m.inventory.rows_in_file ?? m.inventory.lines)} rows in file · ${fmt(m.inventory.articles)} SSR articles found</dd>
    <dt>NOVA Image</dt><dd>from SSR column "${esc(m.ssr.nova_column)}"</dd></dl>` +
    warningsList(m).map(w => `<div class="warn">! ${esc(w)}</div>`).join('');
}

/* ------------------------------------------------ rules tab */
function renderRules() {
  $('#rules').innerHTML = `<p class="intro"><b>Evaluation order:</b> ${esc(EVAL_ORDER)}.<br>
    <b>Business priority:</b> Not Bought → Order → date checks → RID check. <b>TODAY</b> is the system date when the app is opened; date states are recalculated every time.<br>
    <b>Key:</b> Article ID (Inventory: the ID before " | "). Every SSR article is kept once; nothing is removed.</p>` +
    ENGINE.RULES.map(([t, head, body]) => `<h3>${esc(t)}</h3><table><thead><tr>${head.map(h => `<th>${esc(h)}</th>`).join('')}</tr></thead><tbody>` +
      body.map(r => `<tr>${r.map(v => `<td>${esc(v)}</td>`).join('')}</tr>`).join('') + '</tbody></table>').join('');
}

/* ------------------------------------------------ tooltip / toast */
function tip(e, html) {
  const t = $('#tip'); t.innerHTML = html; t.classList.remove('hidden');
  t.style.left = Math.min(window.innerWidth - t.offsetWidth - 10, e.clientX + 14) + 'px';
  t.style.top = (e.clientY + 14 + t.offsetHeight > window.innerHeight ? e.clientY - t.offsetHeight - 10 : e.clientY + 14) + 'px';
}
function hideTip() { $('#tip').classList.add('hidden'); }
let toastT;
function toast(msg, err) {
  const t = $('#toast'); t.textContent = msg; t.className = 'toast' + (err ? ' err' : '');
  clearTimeout(toastT); toastT = setTimeout(() => t.classList.add('hidden'), 3500);
}

/* ------------------------------------------------ upload */
let picked = [];
function openUpload() { picked = []; drawPicked(); $('#upMsg').textContent = ''; $('#uploadModal').classList.remove('hidden'); }
function closeUpload() { $('#uploadModal').classList.add('hidden'); }
function drawPicked() {
  $('#fileList').innerHTML = picked.map(f => `<li><span>${esc(f.name)}</span><span class="muted">${(f.size / 1048576).toFixed(1)} MB</span></li>`).join('');
  $('#btnProcess').disabled = picked.length !== 3;
  const m = $('#upMsg'); m.className = 'msg';
  m.textContent = picked.length && picked.length !== 3 ? `${picked.length} file(s) selected; exactly 3 are needed.` : '';
}
function addFiles(list) {
  for (const f of list) {
    if (!/\.xlsx$/i.test(f.name)) { toast(`"${f.name}" is not an .xlsx file`, true); continue; }
    picked = picked.filter(p => p.name !== f.name).concat(f);
  }
  if (picked.length > 3) picked = picked.slice(-3);
  drawPicked();
}
async function processUpload() {
  const msg = $('#upMsg'), btn = $('#btnProcess');
  btn.disabled = true; msg.className = 'msg';
  try {
    await busy('Reading the files…');
    const files = [];
    for (const f of picked) files.push({ name: f.name, buf: await f.arrayBuffer() });
    const sources = await ENGINE.readSources(files, busy);
    await busy('Crossing SSR, Cataligent and Inventory…');
    const prepared = ENGINE.prepare(sources);  // throws before anything is stored
    await DB.set('prepared', prepared);
    S.prepared = prepared;
    closeUpload();
    evaluateNow();
    toast(`Done: ${fmt(prepared.meta.ssr.articles)} articles processed`);
  } catch (e) {
    msg.className = 'msg err'; msg.textContent = e.message; btn.disabled = false;
  } finally { done(); }
}

/* ------------------------------------------------ events */
function wire() {
  document.querySelectorAll('.tab').forEach(b => b.onclick = () => switchTab(b.dataset.tab));
  $('#btnUpload').onclick = openUpload; $('#btnUploadEmpty').onclick = openUpload;
  $('#btnCancelUp').onclick = closeUpload;
  $('#btnProcess').onclick = processUpload;
  $('#fileInput').onchange = e => { addFiles(e.target.files); e.target.value = ''; };
  const drop = $('#drop');
  drop.ondragover = e => { e.preventDefault(); drop.classList.add('over'); };
  drop.ondragleave = () => drop.classList.remove('over');
  drop.ondrop = e => { e.preventDefault(); drop.classList.remove('over'); addFiles(e.dataTransfer.files); };

  $('#btnDownload').onclick = e => { e.stopPropagation(); const open = !$('#dlMenu').classList.contains('hidden'); closePops(); if (!open) place($('#dlMenu'), e.currentTarget); };
  $('#dlMenu').onclick = e => { const b = e.target.closest('[data-dl]'); if (b) downloadExcel(b.dataset.dl); };
  $('#btnMore').onclick = e => { e.stopPropagation(); closePops(); place($('#moreMenu'), e.currentTarget); };
  $('#moreMenu').onclick = async e => {
    const b = e.target.closest('[data-m]'); if (!b) return; closePops();
    if (!confirm('This deletes the stored report data and preferences from this browser. It cannot be undone. Continue?')) return;
    await DB.clear(); localStorage.removeItem('namReport.prefs');
    S.prepared = null; S.sel.clear(); S.filters = {}; restorePrefs(); evaluateNow(); toast('Data deleted from this browser');
  };

  let st;
  $('#search').oninput = e => { clearTimeout(st); st = setTimeout(() => { S.search = e.target.value.trim().toLowerCase(); applyFilters(); }, 200); };
  $('#grid').addEventListener('scroll', () => requestAnimationFrame(() => renderBody(false)));
  window.addEventListener('resize', () => renderBody(true));

  $('#filterbar').onclick = e => { const f = e.target.closest('[data-filter]'); if (f) { e.stopPropagation(); openFilter(f.dataset.filter, f); } };
  $('#thead').addEventListener('click', e => {
    if (e.target.matches('[data-selall]')) return selectFiltered(e.target.checked);
    const f = e.target.closest('[data-filter]');
    if (f) { e.stopPropagation(); return openFilter(f.dataset.filter, f); }
    const s = e.target.closest('[data-sort]');
    if (s) { const col = s.dataset.sort; S.sort = S.sort && S.sort.col === col ? (S.sort.dir > 0 ? { col, dir: -1 } : null) : { col, dir: 1 }; applyFilters(); }
  });
  $('#thead').addEventListener('mousedown', e => {
    const g = e.target.dataset.grip; if (!g) return;
    e.preventDefault();
    const x0 = e.clientX, w0 = colW(g);
    const move = ev => { S.widths[g] = Math.max(50, w0 + ev.clientX - x0); renderHead(); };
    const up = () => { document.removeEventListener('mousemove', move); document.removeEventListener('mouseup', up); savePrefs(); };
    document.addEventListener('mousemove', move); document.addEventListener('mouseup', up);
  });
  $('#tbody').addEventListener('change', e => {
    const i = e.target.dataset.sel; if (i === undefined) return;
    const id = S.rows[+i][0];
    if (e.target.checked) S.sel.add(id); else S.sel.delete(id);
    e.target.closest('tr').classList.toggle('selected', e.target.checked);
    renderSel();
  });
  $('#selAll').onchange = e => selectFiltered(e.target.checked);
  $('#btnCopy').onclick = copyIds;
  $('#btnClearSel').onclick = () => { S.sel.clear(); renderBody(true); renderSel(); };
  $('#presets').onclick = e => { const b = e.target.closest('[data-p]'); if (!b) return; S.preset = S.preset === b.dataset.p ? null : b.dataset.p; applyFilters(); };
  $('#chips').onclick = e => {
    const rm = e.target.closest('[data-rm]'); if (!rm) return;
    const k = rm.dataset.rm;
    if (k === '__all') { S.filters = {}; S.search = ''; $('#search').value = ''; S.preset = null; }
    else if (k === '__search') { S.search = ''; $('#search').value = ''; }
    else delete S.filters[k];
    applyFilters();
  };
  $('#btnCols').onclick = e => { e.stopPropagation(); openColMenu(e.currentTarget); };
  document.addEventListener('mousedown', e => { if (!e.target.closest('.popover') && !e.target.closest('[data-filter]') && !e.target.closest('#btnCols') && !e.target.closest('#btnMore') && !e.target.closest('#btnDownload')) closePops(); });
  document.addEventListener('keydown', e => { if (e.key === 'Escape') { closePops(); closeUpload(); } });
  $('#useFilters').onchange = renderDash;
  $('#dimSelect').onchange = e => { S.dim = e.target.value; savePrefs(); renderDash(); };
  $('#horizon').onchange = () => upcoming(dashRows());
  $('#monthBy').onchange = () => monthChart(dashRows());
  // A new day while the app is open → recalculate every date rule.
  const recheck = () => { if (todayISO() !== S.today) evaluateNow(); };
  document.addEventListener('visibilitychange', () => { if (!document.hidden) recheck(); });
  setInterval(recheck, 60000);
}

wire();
renderRules();
load().catch(e => toast('Could not load stored data: ' + e.message, true));
