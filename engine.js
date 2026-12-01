'use strict';
/* Reglas de consolidación PIM (SSR) + Cataligent + Inventory.
   Orden: Inventory → PIM Image → PIM Copy → NOVA Image → Order in Cataligent →
   columnas de Cataligent → Image Due Date Status → Copy Due Date Status → Change RID →
   Image Status / Copy Status. */

const ENGINE = (() => {
  const NB = 'Not Bought', ORDER = 'Order';
  const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  const FINAL = ['ID', 'Holiday Category', 'Campaign', 'B2C Product Name', 'Sport', 'Activity', 'Label', 'Month', 'Year',
    'Preview From', 'Online From', 'Online To', 'Inventory', 'PIM Image', 'NOVA Image', 'Image Launch Date', 'Image Due Date',
    'Image Status', 'PIM Copy', 'US Copy Due Date', 'Copy Status', 'Order in Cataligent', 'RID', 'Production Location',
    'Product Receipt Status', 'Change RID'];
  const EXTRA = ['US Copy Availability', 'Image Due Date Status', 'Copy Due Date Status', 'Inventory Total'];
  const CONTEXT = {
    'Key Category': ['SPM - Key Category', 'Key Category'], 'Sports Category': ['SPM - Sports Category', 'Sports Category'],
    'RMH Category': ['SPM - RMH Category'], 'Product Division': ['SPM - Product Division', 'PIM - adidas Division'],
    'Gender': ['SPM - Gender'], 'Business Unit': ['SPM - Business Unit'], 'Product Manager': ['Product Manager'],
    'Report Season': ['Report Season'],
  };
  const DATE_COLS = new Set(['Preview From', 'Online From', 'Online To', 'Image Launch Date', 'Image Due Date', 'US Copy Due Date', 'RID']);
  const SSR_FIELDS = {
    'ID': ['<ID>', 'ID', 'Article ID', 'Article'], 'Holiday Category': ['Holiday Category'],
    'Campaign': ['PIM - Campaign (FreeText)', 'Campaign'], 'B2C Product Name': ['B2C Product Name'],
    'Sport': ['PIM - Sport', 'Sport'], 'Activity': ['PIM - Activity', 'Activity'], 'Label': ['PIM - Label', 'Label'],
    'Preview From': ['PIM - Preview From (Coming Soon)', 'Preview From'], 'Online From': ['PIM - Online From', 'Online From'],
    'Online To': ['PIM - Online To', 'Online To'],
    'Primary Product Image': ['Primary Product Image', 'DAD -PrimaryProductImage (Link to Cloud)', 'DAD - Primary Product Image'],
    'B2C Copy Short': ['B2C Copy Short'], 'NOVA Image Completed Image': ['NOVA Image Completed Image', 'Nova - Image Completed'],
  };
  const CAT_FIELDS = {
    'Article ID': ['Article ID'], 'RID': ['RID'], 'Image Due Date': ['Image Due Date'], 'Image Launch Date': ['Image Launch Date'],
    'Production Location': ['Production Location'], 'Product Receipt Status': ['Product Receipt Status'],
    'US Copy Availability': ['US Copy Availability', 'US Copy Status'], 'Copy Due Date': ['US Copy Due Date', 'Copy Due Date'],
  };

  const norm = h => String(h ?? '').toLowerCase().replace(/[<>]/g, '').replace(/\s+/g, ' ').trim();
  const iso = d => d.toISOString().slice(0, 10);
  const text = v => {
    if (v === null || v === undefined) return '';
    if (v instanceof Date) return iso(v);
    if (typeof v === 'number') return Number.isInteger(v) ? String(v) : String(v);
    return String(v).trim();
  };
  const cleanId = v => { let s = text(v); if (s.includes('|')) s = s.split('|')[0]; return s.trim().toUpperCase(); };
  const ymd = (y, m, d) => { const t = new Date(Date.UTC(y, m - 1, d)); return t.getUTCMonth() === m - 1 && t.getUTCDate() === d ? t : null; };
  const serial = n => (n > 20000 && n < 80000) ? new Date(XLSX.EPOCH + Math.round(n) * 864e5) : null;

  /** Fecha (Date UTC a medianoche) o null. Acepta '2026-12-01 00:00:00', fechas/números de Excel, MM/DD/YYYY, DD.MM.YYYY */
  function parseDate(v) {
    if (v === null || v === undefined || v === '') return null;
    if (v instanceof Date) return new Date(Date.UTC(v.getUTCFullYear(), v.getUTCMonth(), v.getUTCDate()));
    if (typeof v === 'number') return serial(v);
    const s = String(v).trim();
    let m;
    if (/^\d{5}(\.\d+)?$/.test(s)) return serial(+s);
    if ((m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T].*)?$/))) return ymd(+m[1], +m[2], +m[3]);
    if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?: .*)?$/))) return +m[1] <= 12 ? ymd(+m[3], +m[1], +m[2]) : ymd(+m[3], +m[2], +m[1]);
    if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2})(?: .*)?$/))) return ymd(2000 + +m[3], +m[1], +m[2]);
    if ((m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})(?: .*)?$/))) return ymd(+m[3], +m[2], +m[1]);
    return null;
  }
  const showDate = v => { const d = parseDate(v); return d ? iso(d) : text(v); };
  const number = v => {
    if (typeof v === 'number') return v;
    const s = text(v).replace(/,/g, '');
    return /^-?\d+(\.\d+)?$/.test(s) ? +s : null;
  };
  const days = (a, b) => Math.round((a - b) / 864e5);

  function findHeader(rows, wanted) {
    const keys = new Set(wanted.map(norm));
    for (let i = 0; i < Math.min(15, rows.length); i++) if (rows[i].some(c => typeof c === 'string' && keys.has(norm(c)))) return i;
    return 0;
  }
  function mapColumns(headers, fields) {
    const n = headers.map(norm), out = {};
    for (const [f, cands] of Object.entries(fields)) {
      for (const c of cands) { const i = n.indexOf(norm(c)); if (i >= 0) { out[f] = i; break; } }
    }
    return out;
  }
  function detectKind(rows, filename = '') {
    const head = new Set();
    rows.slice(0, 15).forEach(r => r.forEach(c => { if (typeof c === 'string') head.add(norm(c)); }));
    const fn = filename.toLowerCase();
    if (head.has('article details') || fn.includes('inventory')) return 'inv';
    if (head.has('article id') && (head.has('image due date') || head.has('rid') || head.has('production location'))) return 'cat';
    if (head.has('id') || head.has('pim - online from') || head.has('online from') || fn.includes('ssr') || fn.includes('pim')) return 'ssr';
    if (fn.includes('cataligent')) return 'cat';
    return null;
  }

  function loadInventory(rows) {
    const h = findHeader(rows, ['Article Details']);
    const n = rows[h].map(norm);
    const idCol = n.includes('article details') ? n.indexOf('article details') : 1;
    const totals = new Map(); let skipped = 0;
    for (const r of rows.slice(h + 1)) {
      const raw = text(r[idCol]);
      if (!raw || ['totales', 'total', 'totals', 'grand total'].includes(norm(raw)) || !raw.includes('|')) { skipped++; continue; }
      const id = cleanId(raw);
      let s = 0;
      r.forEach((c, j) => { if (j !== idCol) { const x = number(c); if (x !== null) s += x; } });
      totals.set(id, (totals.get(id) || 0) + s);
    }
    return [totals, { rows: rows.length - h - 1, skipped, articles: totals.size, header_row: h + 1 }];
  }

  function loadCataligent(rows) {
    const h = findHeader(rows, ['Article ID']);
    const cols = mapColumns(rows[h].map(text), CAT_FIELDS);
    if (!('Article ID' in cols)) throw new Error('Cataligent: no se encontró la columna "Article ID".');
    const byId = new Map(); let dups = 0;
    for (const r of rows.slice(h + 1)) {
      const id = cleanId(r[cols['Article ID']]);
      if (!id) continue;
      if (byId.has(id)) { dups++; continue; }
      const o = {}; for (const f of Object.keys(CAT_FIELDS)) o[f] = f in cols ? r[cols[f]] ?? null : null;
      byId.set(id, o);
    }
    return [byId, { rows: rows.length - h - 1, articles: byId.size, duplicates_ignored: dups, has_copy_due: 'Copy Due Date' in cols,
      header_row: h + 1, missing: Object.keys(CAT_FIELDS).filter(f => !(f in cols)) }];
  }

  function dueStatus(due, online, today) {
    if (!due) return 'No Image Due Date';
    if (today > due) return 'Overdue';
    if (online && days(online, due) < 7) return 'Risk Due Date';
    return 'On Time';
  }

  function evaluate(p, invTotal, c, hasCopyDue, today) {
    const o = {};
    if (invTotal === undefined || invTotal <= 0) {
      o['Inventory'] = NB;
      ['PIM Image', 'PIM Copy', 'NOVA Image', 'Order in Cataligent', 'RID', 'Image Due Date', 'Image Launch Date', 'Production Location',
        'Product Receipt Status', 'US Copy Availability', 'US Copy Due Date', 'Image Due Date Status', 'Copy Due Date Status',
        'Change RID', 'Image Status', 'Copy Status'].forEach(f => { o[f] = NB; });
      return o;
    }
    o['Inventory'] = 'Yes';
    o['PIM Image'] = text(p['Primary Product Image']) ? 'Yes' : 'No';
    o['PIM Copy'] = text(p['B2C Copy Short']) ? 'Yes' : 'No';
    o['NOVA Image'] = text(p['NOVA Image Completed Image']).toLowerCase() === 'yes' ? 'Yes' : 'No';
    if (!c) {
      o['Order in Cataligent'] = ORDER;
      ['RID', 'Image Due Date', 'Image Launch Date', 'Production Location', 'Product Receipt Status', 'US Copy Availability',
        'US Copy Due Date', 'Image Due Date Status', 'Copy Due Date Status', 'Change RID', 'Image Status', 'Copy Status'].forEach(f => { o[f] = ORDER; });
      return o;
    }
    o['Order in Cataligent'] = 'Yes';
    o['RID'] = showDate(c['RID']) || 'No Data';
    o['Image Due Date'] = showDate(c['Image Due Date']) || 'No Image Due Date';
    o['Image Launch Date'] = showDate(c['Image Launch Date']) || 'No Data';
    o['Production Location'] = text(c['Production Location']) || 'No Data';
    o['Product Receipt Status'] = text(c['Product Receipt Status']) || 'No Data';
    o['US Copy Availability'] = text(c['US Copy Availability']) || 'No Data';
    const copyRaw = hasCopyDue ? c['Copy Due Date'] : c['Image Due Date'];
    o['US Copy Due Date'] = showDate(copyRaw) || 'No Copy Due Date';
    const online = parseDate(p['Online From']);
    o['Image Due Date Status'] = dueStatus(parseDate(c['Image Due Date']), online, today);
    o['Copy Due Date Status'] = dueStatus(parseDate(copyRaw), online, today);
    const rid = parseDate(c['RID']);
    if (rid && online) o['Change RID'] = rid.getTime() === online.getTime() ? 'False' : 'True';
    else o['Change RID'] = text(c['RID']) && text(c['RID']) === text(p['Online From']) ? 'False' : 'True';
    if (o['PIM Image'] === 'Yes' || o['NOVA Image'] === 'Yes') o['Image Status'] = 'Available';
    else { const s = o['Image Due Date Status']; o['Image Status'] = s === 'No Image Due Date' ? 'To Flag Studio' : s; }
    if (o['PIM Copy'] === 'Yes') o['Copy Status'] = 'Available';
    else { const s = o['Copy Due Date Status']; o['Copy Status'] = s === 'No Image Due Date' ? 'To Flag Studio' : s; }
    return o;
  }

  /** sources: {ssr:{name,sheet,rows}, cat:..., inv:...}; refDate 'YYYY-MM-DD' */
  function consolidate(sources, refDate, withExport = false) {
    const today = parseDate(refDate);
    const [inv, invInfo] = loadInventory(sources.inv.rows);
    const [cat, catInfo] = loadCataligent(sources.cat.rows);
    const rows = sources.ssr.rows;
    const h = findHeader(rows, ['<ID>', 'ID']);
    const headers = rows[h].map(text);
    const cols = mapColumns(headers, SSR_FIELDS);
    for (const f of ['ID', 'Online From']) if (!(f in cols)) throw new Error(`SSR: no se encontró la columna "${f}".`);
    const ctx = mapColumns(headers, CONTEXT);
    const used = new Set(Object.values(cols));
    const gridCols = [...FINAL, ...EXTRA, ...Object.keys(ctx)];
    const grid = [], exp = [];
    let bad = 0;
    for (const r of rows.slice(h + 1)) {
      if (!r.some(x => text(x))) continue;
      const p = {}; for (const [f, i] of Object.entries(cols)) p[f] = r[i] ?? null;
      const id = cleanId(p['ID']);
      const invTotal = inv.get(id);
      const o = evaluate(p, invTotal, cat.get(id), catInfo.has_copy_due, today);
      const online = parseDate(p['Online From']);
      if (!online) bad++;
      const rec = {
        'ID': text(p['ID']), 'Holiday Category': text(p['Holiday Category']), 'Campaign': text(p['Campaign']),
        'B2C Product Name': text(p['B2C Product Name']), 'Sport': text(p['Sport']), 'Activity': text(p['Activity']), 'Label': text(p['Label']),
        'Month': online ? MONTHS[online.getUTCMonth()] : 'No Date', 'Year': online ? String(online.getUTCFullYear()) : 'No Date',
        'Preview From': showDate(p['Preview From']), 'Online From': showDate(p['Online From']), 'Online To': showDate(p['Online To']),
        'Inventory Total': invTotal === undefined ? 'Not Found' : invTotal, ...o,
      };
      for (const [k, i] of Object.entries(ctx)) rec[k] = text(r[i]);
      grid.push(gridCols.map(c => rec[c] ?? ''));
      if (withExport) {
        const out = [...FINAL, ...EXTRA].map(c => {
          const v = rec[c] ?? '';
          if (DATE_COLS.has(c) && v) return parseDate(v) || v;
          if (c === 'Year' && /^\d+$/.test(v)) return +v;
          return v;
        });
        headers.forEach((_, i) => { if (!used.has(i)) out.push(r[i] ?? null); });
        exp.push(out);
      }
    }
    const meta = {
      processed_at: new Date().toISOString(), reference_date: refDate,
      files: Object.fromEntries(Object.entries(sources).map(([k, v]) => [k, { name: v.name, sheet: v.sheet }])),
      ssr: { rows: grid.length, header_row: h + 1, columns: headers.length, invalid_online_from: bad,
        missing_fields: Object.keys(SSR_FIELDS).filter(f => !(f in cols)) },
      cataligent: catInfo, inventory: invInfo,
    };
    const result = { meta, columns: gridCols, rows: grid };
    if (withExport) result.export = { headers: [...FINAL, ...EXTRA, ...headers.filter((_, i) => !used.has(i))], rows: exp };
    return result;
  }

  /** files: [{name, buf}] → sources */
  async function readSources(files) {
    const sources = {};
    for (const f of files) {
      const { sheet, rows } = await XLSX.read(f.buf);
      const kind = detectKind(rows, f.name);
      if (!kind) throw new Error(`No se pudo identificar "${f.name}" (¿SSR, Cataligent o Inventory?).`);
      if (sources[kind]) throw new Error(`Hay dos archivos del mismo tipo: "${sources[kind].name}" y "${f.name}".`);
      sources[kind] = { name: f.name, sheet, rows };
    }
    const label = { ssr: 'SSR (PIM)', cat: 'Cataligent', inv: 'Inventory' };
    const missing = ['ssr', 'cat', 'inv'].filter(k => !sources[k]);
    if (missing.length) throw new Error('Falta: ' + missing.map(m => label[m]).join(', ') + '.');
    return sources;
  }

  return { consolidate, readSources, parseDate, DATE_COLS, FINAL, EXTRA, MONTHS, iso };
})();
