'use strict';
/* NAM Image & Copy Report — consolidation of PIM (SSR), Cataligent and Inventory.
   Phase 1 (prepare): read the three files, normalise and cross them by Article ID. Date-independent; stored.
   Phase 2 (evaluate): apply every rule with TODAY (system date). Runs on every open, so date states are never stale.
   Mandatory evaluation order: Inventory → PIM Image → PIM Copy → NOVA Image → Order in Cataligent →
   RID and the other Cataligent columns → Image Due Date Status → Copy Due Date Status → Change RID.
   Then Image Status and Copy Status. Business priority: Not Bought → Order → date checks → RID check. */

const ENGINE = (() => {
  const VERSION = 2;
  const NB = 'Not Bought', ORDER = 'Order';
  const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

  /** Final column order (fixed), then the status columns and the Inventory sum, then every other Cataligent column. */
  const COLUMNS = ['ID', 'Holiday Category', 'Campaign', 'B2C Product Name', 'Sport', 'Activity', 'Label', 'Month', 'Year',
    'Preview From', 'Online From', 'Online To', 'Inventory', 'PIM Image', 'NOVA Image', 'Image Launch Date', 'Image Due Date',
    'Image Status', 'PIM Copy', 'US Copy Due Date', 'Copy Status', 'Order in Cataligent', 'RID', 'Production Location',
    'Product Receipt Status', 'Change RID', 'Image Due Date Status', 'Copy Due Date Status', 'Inventory Total'];
  const GROUPS = [
    ['ARTICLE DETAILS', ['ID', 'Holiday Category', 'Campaign', 'B2C Product Name', 'Sport', 'Activity', 'Label']],
    ['LAUNCH DETAILS', ['Month', 'Year', 'Preview From', 'Online From', 'Online To']],
    ['MARKET / STOCK', ['Inventory']],
    ['IMAGE', ['PIM Image', 'NOVA Image', 'Image Launch Date', 'Image Due Date', 'Image Status']],
    ['COPY', ['PIM Copy', 'US Copy Due Date', 'Copy Status']],
    ['CATALIGENT', ['Order in Cataligent', 'RID', 'Production Location', 'Product Receipt Status', 'Change RID']],
    ['DUE DATE STATUS', ['Image Due Date Status', 'Copy Due Date Status', 'Inventory Total']],
  ];
  const DATE_COLS = new Set(['Preview From', 'Online From', 'Online To', 'Image Launch Date', 'Image Due Date', 'US Copy Due Date', 'RID']);
  const NUM_COLS = new Set(['Inventory Total']);
  /** Every column whose value comes from Cataligent: Not Bought / Order replace them as a whole. */
  const CAT_COLS = ['Image Launch Date', 'Image Due Date', 'US Copy Due Date', 'RID', 'Production Location', 'Product Receipt Status'];

  /* ------------------------------------------------------------ column lookup */
  const norm = h => String(h ?? '').toLowerCase().replace(/[<>]/g, '').replace(/\s+/g, ' ').trim();
  const squash = h => norm(h).replace(/[^a-z0-9]/g, '');
  const SSR_FIELDS = [
    ['ID', ['ID', 'Article ID', 'Article']],
    ['Campaign', ['PIM - Campaign (Free text)', 'Campaign']],
    ['B2C Product Name', ['B2C Product Name']],
    ['Sport', ['PIM - Sport', 'Sport']],
    ['Activity', ['PIM - Activity', 'Activity']],
    ['Label', ['PIM - Label', 'Label']],
    ['Preview From', ['PIM - Preview From (Coming Soon)', 'Preview From']],
    ['Online From', ['PIM - Online From', 'Online From']],
    ['Online To', ['PIM - Online To', 'Online To']],
    ['PIM Image', ['DAD - Primary Product Image', 'Primary Product Image'], h => squash(h).includes('primaryproductimage')],
    ['PIM Copy', ['B2C Copy Short']],
  ];
  // NOVA Image: the SSR column about NOVA assets. Asset count first, then image completed.
  const NOVA_TESTS = [s => s.startsWith('nova') && s.includes('assetcount'), s => s.startsWith('nova') && s.includes('imagecompleted')];
  const isHoliday = h => squash(h).includes('holidaycategory');
  const CAT_FIELDS = [
    ['Article ID', ['Article ID']],
    ['RID', ['RID']],
    ['Image Due Date', ['Image Due Date']],
    ['Image Launch Date', ['Image Launch Date']],
    ['Production Location', ['Production Location']],
    ['Product Receipt Status', ['Product Receipt Status']],
  ];
  const CAT_COPY_DUE = ['US Copy Due Date', 'Copy Due Date'];

  function mapFields(headers, fields, file) {
    const n = headers.map(norm), sq = headers.map(squash), out = {}, missing = [];
    for (const [f, aliases, test] of fields) {
      let i = -1;
      for (const a of aliases) { i = sq.indexOf(squash(a)); if (i >= 0) break; }
      if (i < 0) for (const a of aliases) { i = n.findIndex(h => h.endsWith(' - ' + norm(a))); if (i >= 0) break; }
      if (i < 0 && test) i = headers.findIndex(test);
      if (i < 0) missing.push(f === aliases[aliases.length - 1] ? `"${f}"` : `"${f}" (${aliases.map(a => `"${a}"`).join(' or ')})`); else out[f] = i;
    }
    if (missing.length) throw new Error(`${file} file: required column${missing.length > 1 ? 's' : ''} not found: ${missing.join(', ')}. Nothing was processed.`);
    return out;
  }

  /* ------------------------------------------------------------ value helpers */
  const iso = d => d.toISOString().slice(0, 10);
  const text = v => {
    if (v === null || v === undefined) return '';
    if (v instanceof Date) return iso(v);
    return String(v).trim();
  };
  const cleanId = v => { let s = text(v); if (s.includes('|')) s = s.split('|')[0]; return s.replace(/\s+/g, '').toUpperCase(); };
  const ymd = (y, m, d) => { const t = new Date(Date.UTC(y, m - 1, d)); return t.getUTCMonth() === m - 1 && t.getUTCDate() === d ? t : null; };
  const serial = n => (n > 20000 && n < 80000) ? new Date(XLSX.EPOCH + Math.floor(n) * 864e5) : null;

  /** Day-only Date (UTC midnight) or null. Excel serials/dates, YYYY-MM-DD [hh:mm:ss], MM/DD/YYYY, DD.MM.YYYY. */
  function parseDate(v) {
    if (v === null || v === undefined || v === '') return null;
    if (v instanceof Date) return isNaN(v) ? null : new Date(Date.UTC(v.getUTCFullYear(), v.getUTCMonth(), v.getUTCDate()));
    if (typeof v === 'number') return serial(v);
    const s = String(v).trim();
    let m;
    if (/^\d{5}(\.\d+)?$/.test(s)) return serial(+s);
    if ((m = s.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T].*)?$/))) return ymd(+m[1], +m[2], +m[3]);
    if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?: .*)?$/))) return +m[1] <= 12 ? ymd(+m[3], +m[1], +m[2]) : ymd(+m[3], +m[2], +m[1]);
    if ((m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})(?: .*)?$/))) return ymd(+m[3], +m[2], +m[1]);
    return null;
  }
  const isoOrNull = v => { const d = parseDate(v); return d ? iso(d) : null; };
  const number = v => {
    if (typeof v === 'number') return v;
    const s = text(v).replace(/,/g, '');
    return /^-?\d+(\.\d+)?$/.test(s) ? +s : null;
  };
  const dayDiff = (a, b) => Math.round((Date.parse(a) - Date.parse(b)) / 864e5); // ISO strings
  const has = v => text(v) !== '';

  function findHeader(rows, wanted) {
    const keys = new Set(wanted.map(norm));
    for (let i = 0; i < Math.min(15, rows.length); i++) if ((rows[i] || []).some(c => typeof c === 'string' && keys.has(norm(c)))) return i;
    return -1;
  }

  function detectKind(rows) {
    const head = new Set();
    rows.slice(0, 15).forEach(r => (r || []).forEach(c => { if (typeof c === 'string') head.add(norm(c)); }));
    if (head.has('article details')) return 'inv';
    if (head.has('article id') && (head.has('image due date') || head.has('rid') || head.has('production location'))) return 'cat';
    if ([...head].some(h => h === 'id' || h.endsWith('online from'))) return 'ssr';
    return null;
  }

  /* ------------------------------------------------------------ loaders */
  function loadInventory(rows) {
    const h = findHeader(rows, ['Article Details']);
    if (h < 0) throw new Error('Inventory file: required column "Article Details" (ID | Name) not found. Nothing was processed.');
    const idCol = rows[h].map(norm).indexOf('article details');
    const totals = new Map(); let skipped = 0, lines = 0, repeated = 0;
    for (const r of rows.slice(h + 1)) {
      const raw = text(r[idCol]);
      if (!raw || !raw.includes('|') || /^(grand )?totals?$|^totales$/i.test(raw)) { skipped++; continue; }
      const id = cleanId(raw);
      if (!id) { skipped++; continue; }
      lines++;
      let s = 0;
      r.forEach((c, j) => { if (j !== idCol) { const x = number(c); if (x !== null) s += x; } });
      if (totals.has(id)) repeated++;
      totals.set(id, (totals.get(id) || 0) + s);
    }
    return [totals, { lines, skipped, articles: totals.size, repeated_ids: repeated }];
  }

  /** A Cataligent value as shown in the report: dates as ISO, the rest as in the file ('' when empty). */
  const shown = v => {
    if (v instanceof Date) return iso(v);
    if (v === null || v === undefined) return '';
    return typeof v === 'string' ? v.trim() : v;
  };
  const showDate = v => { const d = isoOrNull(v); return d || shown(v); };

  function loadCataligent(rows) {
    const h = findHeader(rows, ['Article ID']);
    if (h < 0) throw new Error('Cataligent file: required column "Article ID" not found. Nothing was processed.');
    const headers = rows[h].map(text);
    const cols = mapFields(headers, CAT_FIELDS, 'Cataligent');
    const n = headers.map(norm);
    let copyDue = -1;
    for (const a of CAT_COPY_DUE) { copyDue = n.indexOf(norm(a)); if (copyDue >= 0) break; }
    const holiday = headers.findIndex(isHoliday);
    const used = new Set([...Object.values(cols), copyDue, holiday]);
    // Every other Cataligent column, in its original order (blank headers skipped, names made unique).
    const extra = [], seen = new Set(COLUMNS);
    headers.forEach((hd, i) => {
      const name = hd.replace(/\s+/g, ' ').trim();
      if (used.has(i) || !name) return;
      let nm = seen.has(name) ? 'CAT - ' + name : name, k = 2;
      while (seen.has(nm)) nm = `CAT - ${name} (${k++})`;
      seen.add(nm); extra.push([nm, i]);
    });
    const byId = new Map(); const multiIds = new Set(); let multi = 0;
    for (const r of rows.slice(h + 1)) {
      const id = cleanId(r[cols['Article ID']]);
      if (!id) continue;
      const rec = {
        rid: isoOrNull(r[cols['RID']]),
        imgDue: isoOrNull(r[cols['Image Due Date']]),
        copyDue: copyDue >= 0 ? isoOrNull(r[copyDue]) : null,
        show: {
          'RID': showDate(r[cols['RID']]),
          'Image Due Date': showDate(r[cols['Image Due Date']]),
          'Image Launch Date': showDate(r[cols['Image Launch Date']]),
          'US Copy Due Date': copyDue >= 0 ? showDate(r[copyDue]) : showDate(r[cols['Image Due Date']]),
          'Production Location': shown(r[cols['Production Location']]),
          'Product Receipt Status': shown(r[cols['Product Receipt Status']]),
          'Holiday Category': holiday >= 0 ? shown(r[holiday]) : '',
        },
        extra: extra.map(([, i]) => shown(r[i])),
      };
      const prev = byId.get(id);
      if (prev) {
        multi++; multiIds.add(id);
        if ((rec.rid || '') > (prev.rid || '')) byId.set(id, rec); // keep the order with the most recent RID
      } else byId.set(id, rec);
    }
    const dateExtra = extra.map(([, i]) => rows.slice(h + 1, h + 400).some(r => r[i] instanceof Date));
    return [byId, {
      rows: rows.length - h - 1, articles: byId.size, ids_with_multiple_orders: multiIds.size, extra_orders: multi,
      has_copy_due: copyDue >= 0, has_holiday: holiday >= 0, extra: extra.map(e => e[0]), extra_dates: dateExtra,
    }];
  }

  /* ------------------------------------------------------------ phase 1: prepare */
  /** sources: {ssr, cat, inv} each {name, rows, total}. */
  function prepare(sources) {
    const [inv, invInfo] = loadInventory(sources.inv.rows);
    const [cat, catInfo] = loadCataligent(sources.cat.rows);
    invInfo.rows_in_file = sources.inv.total ?? sources.inv.rows.length;
    catInfo.rows_in_file = sources.cat.total ?? sources.cat.rows.length;
    const rows = sources.ssr.rows;
    let h = findHeader(rows, ['<ID>', 'ID']);
    if (h < 0) h = 0;
    const headers = rows[h].map(text);
    const cols = mapFields(headers, SSR_FIELDS, 'SSR');
    let nova = -1;
    for (const t of NOVA_TESTS) { nova = headers.findIndex(x => t(squash(x))); if (nova >= 0) break; }
    if (nova < 0) throw new Error('SSR file: required column "NOVA Image" ("NOVA - Asset Count" or "Nova - Image Completed") not found. Nothing was processed.');
    const holiday = headers.findIndex(isHoliday);
    const holidayFrom = holiday >= 0 ? 'ssr' : catInfo.has_holiday ? 'cat' : null;

    const recs = [], seen = new Set(), dupIds = new Set();
    let badOnline = 0;
    for (const r of rows.slice(h + 1)) {
      if (!r || !r.some(x => has(x))) continue;
      const id = cleanId(r[cols['ID']]);
      if (!id) continue;
      if (seen.has(id)) { dupIds.add(id); continue; }  // no duplicates: the first row of each ID is kept
      seen.add(id);
      const online = isoOrNull(r[cols['Online From']]);
      if (!online) badOnline++;
      const nv = r[nova];
      recs.push({
        id, holiday: holiday >= 0 ? text(r[holiday]) : '',
        campaign: text(r[cols['Campaign']]), name: text(r[cols['B2C Product Name']]), sport: text(r[cols['Sport']]),
        activity: text(r[cols['Activity']]), label: text(r[cols['Label']]),
        preview: isoOrNull(r[cols['Preview From']]), online, onlineTo: isoOrNull(r[cols['Online To']]),
        previewRaw: text(r[cols['Preview From']]), onlineRaw: text(r[cols['Online From']]), onlineToRaw: text(r[cols['Online To']]),
        pimImage: has(r[cols['PIM Image']]), pimCopy: has(r[cols['PIM Copy']]),
        // NOVA Image = Yes when the NOVA column says Yes or counts at least one asset.
        nova: typeof nv === 'number' ? nv > 0 : (/^yes$/i.test(text(nv)) || (number(nv) ?? 0) > 0),
        invTotal: inv.has(id) ? inv.get(id) : null, cat: cat.get(id) || null,
      });
    }
    const meta = {
      version: VERSION, loaded_at: new Date().toISOString(),
      files: { ssr: sources.ssr.name, cat: sources.cat.name, inv: sources.inv.name },
      ssr: { articles: recs.length, duplicate_ids: dupIds.size, duplicate_examples: [...dupIds].slice(0, 15), invalid_online_from: badOnline,
        nova_column: headers[nova], pim_image_column: headers[cols['PIM Image']] },
      holiday_from: holidayFrom, cataligent: catInfo, inventory: invInfo,
    };
    return { meta, recs };
  }

  /* ------------------------------------------------------------ phase 2: evaluate with TODAY */
  /** Shared date logic of Image/Copy Due Date Status and of the date part of Image/Copy Status. */
  function dueCheck(due, online, today) {
    if (!due) return null;                                         // no valid date
    if (today > due) return 'Overdue';                             // TODAY > due date
    if (online && dayDiff(online, due) < 7) return 'Risk Due Date'; // (Online From − due date) < 7 days
    return 'On Time';
  }

  /** Evaluates one prepared record. today: 'YYYY-MM-DD'. Returns [object keyed by column, extra Cataligent values]. */
  function evalRec(p, today, ci, holidayFrom) {
    const o = {};
    o['ID'] = p.id; o['Campaign'] = p.campaign; o['B2C Product Name'] = p.name; o['Sport'] = p.sport;
    o['Activity'] = p.activity; o['Label'] = p.label;
    o['Holiday Category'] = holidayFrom === 'ssr' ? p.holiday : '';
    o['Month'] = p.online ? MONTHS[+p.online.slice(5, 7) - 1] : 'No Date';
    o['Year'] = p.online ? p.online.slice(0, 4) : 'No Date';
    o['Preview From'] = p.preview || p.previewRaw; o['Online From'] = p.online || p.onlineRaw; o['Online To'] = p.onlineTo || p.onlineToRaw;
    o['Inventory Total'] = p.invTotal === null ? 'Not Found' : p.invTotal;
    const fromCat = holidayFrom === 'cat';
    const NEW = ['PIM Image', 'PIM Copy', 'NOVA Image', 'Order in Cataligent', ...CAT_COLS,
      'Image Due Date Status', 'Copy Due Date Status', 'Change RID', 'Image Status', 'Copy Status'];

    // 1. Inventory — absolute priority
    if (p.invTotal === null || p.invTotal <= 0) {
      o['Inventory'] = NB;
      NEW.forEach(k => { o[k] = NB; });
      if (fromCat) o['Holiday Category'] = NB;
      return [o, ci.extra.map(() => NB)];
    }
    o['Inventory'] = 'Yes';
    o['PIM Image'] = p.pimImage ? 'Yes' : 'No';      // 2
    o['PIM Copy'] = p.pimCopy ? 'Yes' : 'No';        // 3
    o['NOVA Image'] = p.nova ? 'Yes' : 'No';         // 4
    const c = p.cat;
    if (!c) {                                         // 5. not in Cataligent → Order everywhere
      NEW.slice(3).forEach(k => { o[k] = ORDER; });
      if (fromCat) o['Holiday Category'] = ORDER;
      return [o, ci.extra.map(() => ORDER)];
    }
    o['Order in Cataligent'] = 'Yes';
    CAT_COLS.forEach(k => { o[k] = c.show[k]; });     // 6. RID and the other Cataligent columns, as in the file
    if (fromCat) o['Holiday Category'] = c.show['Holiday Category'];
    const copyDue = ci.has_copy_due ? c.copyDue : c.imgDue;
    const img = dueCheck(c.imgDue, p.online, today), cp = dueCheck(copyDue, p.online, today);
    o['Image Due Date Status'] = img || 'No Image Due Date';  // 7
    o['Copy Due Date Status'] = cp || 'No Image Due Date';    // 8 (same values as Image Due Date Status)
    o['Change RID'] = c.rid && p.online && c.rid === p.online ? 'False' : 'True'; // 9
    o['Image Status'] = p.pimImage || p.nova ? 'Available' : img || 'Flag to Studio';
    o['Copy Status'] = p.pimCopy ? 'Available' : cp || 'To Flag Studio';
    return [o, c.extra];
  }

  /** prepared: {meta, recs}. Returns {columns, rows, dateCols} with rows as arrays (dates as ISO strings). */
  function evaluate(prepared, today) {
    const ci = prepared.meta.cataligent;
    const columns = [...COLUMNS, ...ci.extra];
    const rows = prepared.recs.map(p => {
      const [o, extra] = evalRec(p, today, ci, prepared.meta.holiday_from);
      return [...COLUMNS.map(k => o[k]), ...extra];
    });
    const dateCols = new Set([...DATE_COLS, ...ci.extra.filter((_, i) => ci.extra_dates[i])]);
    return { columns, rows, dateCols };
  }

  /* ------------------------------------------------------------ file identification */
  /** files: [{name, buf}]. Identifies each file by its headers, reads the SSR, then reads Cataligent and Inventory
      keeping only the rows of SSR articles (plus the header rows), so very large exports fit in memory.
      progress(msg) is called before each long step. */
  async function readSources(files, progress = () => {}) {
    const label = { ssr: 'SSR (PIM)', cat: 'Cataligent', inv: 'Inventory' };
    const readOrFail = async (f, opts) => {
      try { return await XLSX.read(f.buf, opts); } catch (e) { throw new Error(`"${f.name}" could not be read as an Excel file (${e.message}).`); }
    };
    const heads = {};
    for (const f of files) {
      const peek = await readOrFail(f, { maxRows: 15 });
      const kind = detectKind(peek.rows);
      if (!kind) throw new Error(`"${f.name}" could not be identified as SSR, Cataligent or Inventory (no known header found).`);
      if (heads[kind]) throw new Error(`Two files look like the same type: "${heads[kind].f.name}" and "${f.name}".`);
      heads[kind] = { f, peek };
    }
    const missing = ['ssr', 'cat', 'inv'].filter(k => !heads[k]);
    if (missing.length) throw new Error('Missing file: ' + missing.map(m => label[m]).join(', ') + '.');

    await progress(`Reading ${heads.ssr.f.name}…`);
    const ssr = await readOrFail(heads.ssr.f);
    let hs = findHeader(ssr.rows, ['<ID>', 'ID']);
    if (hs < 0) hs = 0;
    const idCol = mapFields(ssr.rows[hs].map(text), [SSR_FIELDS[0]], 'SSR')['ID'];
    const ids = new Set();
    for (const r of ssr.rows.slice(hs + 1)) { const id = cleanId(r[idCol]); if (id) ids.add(id); }

    // Keep header rows and the rows whose key is an SSR article. Peek rows are padded, so their index = sheet row.
    const keep = (peek, header) => {
      const hr = findHeader(peek.rows, [header]);
      if (hr < 0) return undefined; // the loader reports the missing column
      const col = peek.rows[hr].map(norm).indexOf(norm(header));
      return (row, idx) => idx <= hr || ids.has(cleanId(row[col]));
    };
    const out = { ssr: { name: heads.ssr.f.name, rows: ssr.rows, total: ssr.total } };
    for (const [k, header] of [['cat', 'Article ID'], ['inv', 'Article Details']]) {
      const h = heads[k];
      await progress(`Reading ${h.f.name}…`);
      const res = await readOrFail(h.f, { filter: keep(h.peek, header) });
      out[k] = { name: h.f.name, rows: res.rows, total: res.total };
    }
    return out;
  }

  /* ------------------------------------------------------------ rules (shown in the app and the Excel) */
  const RULES = [
    ['Absolute priority: Not Bought', ['Condition', 'Result'], [
      ['Inventory = Not Bought', 'Every new column shows Not Bought, with no other validation: PIM Image, PIM Copy, NOVA Image, Order in Cataligent, RID, Image Due Date, Image Launch Date, US Copy Due Date, Production Location, Product Receipt Status, every other Cataligent column (US Copy Status included), Image Due Date Status, Copy Due Date Status, Change RID, Image Status and Copy Status.'],
    ]],
    ['1. Inventory (sum of every numeric value of the article in the Inventory file → Inventory Total)', ['Condition', 'Value'], [
      ['Not found in Inventory', 'Not Bought'], ['Inventory Total = 0', 'Not Bought'], ['Inventory Total > 0', 'Yes'],
    ]],
    ['2. PIM Image (SSR: DAD Primary Product Image)', ['Condition', 'Value'], [['Has a value', 'Yes'], ['Empty', 'No']]],
    ['3. PIM Copy (SSR: B2C Copy Short)', ['Condition', 'Value'], [['Has a value', 'Yes'], ['Empty', 'No']]],
    ['4. NOVA Image (SSR: NOVA - Asset Count)', ['Condition', 'Value'], [['Yes, or at least one asset', 'Yes'], ['Empty or any other value', 'No']]],
    ['5. Order in Cataligent (by Article ID)', ['Condition', 'Value'], [
      ['Article exists in Cataligent', 'Yes'], ['Article not in Cataligent', 'Order'],
    ]],
    ['6. Cataligent columns (all of them)', ['Condition', 'Value'], [
      ['Article exists in Cataligent', 'The value in the Cataligent file (if the article has several orders, the one with the latest RID)'],
      ['Article not in Cataligent', 'Order (never empty, #N/A, N/A, Null or Error)'],
    ]],
    ['7. Image Due Date Status (Cataligent Image Due Date vs. SSR Online From)', ['#', 'Condition', 'Value'], [
      ['1', 'Inventory = Not Bought', 'Not Bought'], ['2', 'Not in Cataligent', 'Order'],
      ['3', 'Image Due Date empty, null or not a valid date', 'No Image Due Date'], ['4', 'TODAY > Image Due Date', 'Overdue'],
      ['5', '(Online From − Image Due Date) < 7 days', 'Risk Due Date'], ['6', 'Otherwise', 'On Time'],
    ]],
    ['8. Copy Due Date Status', ['#', 'Condition', 'Value'], [
      ['—', 'Same logic as Image Due Date Status, with Cataligent US Copy Due Date (Image Due Date if Cataligent has no copy due date column) and Online From', 'Not Bought / Order / No Image Due Date / Overdue / Risk Due Date / On Time'],
    ]],
    ['9. Change RID (Cataligent RID vs. SSR Online From)', ['Condition (in order)', 'Value'], [
      ['Inventory = Not Bought', 'Not Bought'], ['Not in Cataligent', 'Order'], ['RID = Online From', 'False (RID aligned with PIM)'], ['RID ≠ Online From', 'True (RID needs an update)'],
    ]],
    ['Image Status', ['#', 'Condition', 'Value'], [
      ['1', 'Inventory = Not Bought', 'Not Bought'], ['2', 'Order in Cataligent = Order', 'Order'], ['3', 'PIM Image = Yes', 'Available'],
      ['4', 'PIM Image = No and NOVA Image = Yes', 'Available'], ['5', 'Image Due Date empty', 'Flag to Studio'],
      ['6', 'TODAY > Image Due Date', 'Overdue'], ['7', '(Online From − Image Due Date) < 7 days', 'Risk Due Date'], ['8', 'Otherwise', 'On Time'],
    ]],
    ['Copy Status', ['#', 'Condition', 'Value'], [
      ['1', 'Inventory = Not Bought', 'Not Bought'], ['2', 'Order in Cataligent = Order', 'Order'], ['3', 'PIM Copy = Yes', 'Available'],
      ['4', 'Copy Due Date empty', 'To Flag Studio'], ['5', 'TODAY > Copy Due Date', 'Overdue'],
      ['6', '(Online From − Copy Due Date) < 7 days', 'Risk Due Date'], ['7', 'Otherwise', 'On Time'],
    ]],
    ['Month / Year', ['Condition', 'Value'], [
      ['Online From has a valid date', 'Month and year of Online From (Online From stays in the report)'], ['Online From empty or invalid', 'No Date'],
    ]],
  ];

  return { VERSION, prepare, evaluate, readSources, parseDate, iso, COLUMNS, GROUPS, DATE_COLS, NUM_COLS, MONTHS, RULES };
})();
