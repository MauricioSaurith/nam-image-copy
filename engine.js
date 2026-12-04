'use strict';
/* NAM Image & Copy Report — rules engine.
   Phase 1 (prepare): read the three files, normalise and cross them by Article ID. Date-independent; stored.
   Phase 2 (evaluate): apply every rule with TODAY. Runs on every open, so date states are never stale.
   Evaluation order: Inventory → PIM Image → PIM Copy → NOVA Image → Order in Cataligent → Cataligent columns →
   Image Due Date Status → Copy Due Date Status → Change RID → Image Status → Copy Status → Action Needed. */

const ENGINE = (() => {
  const NB = 'Not Bought', ORDER = 'Order', NO_DATA = 'No Data';
  const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

  const COLUMNS = ['ID', 'Action Needed', 'Campaign', 'B2C Product Name', 'Sport', 'Activity', 'Label', 'Month', 'Year',
    'Preview From', 'Online From', 'Online To', 'Launch Date', 'Launch Source', 'Days to Launch', 'Launch Date Changed',
    'Inventory', 'Inventory Total', 'Inventory Detail', 'PIM Image', 'NOVA Image', 'Image Launch Date', 'Image Due Date', 'Image Status',
    'PIM Copy', 'US Copy Due Date', 'Copy Status', 'Order in Cataligent', 'RID', 'Production Location',
    'Product Receipt Status', 'Change RID', 'Image Due Date Status', 'Copy Due Date Status', 'US Copy Availability',
    'Launch Date Change Detail'];
  const GROUPS = [
    ['ARTICLE DETAILS', ['ID', 'Action Needed', 'Campaign', 'B2C Product Name', 'Sport', 'Activity', 'Label']],
    ['LAUNCH DETAILS', ['Month', 'Year', 'Preview From', 'Online From', 'Online To', 'Launch Date', 'Launch Source', 'Days to Launch', 'Launch Date Changed']],
    ['MARKET / STOCK', ['Inventory', 'Inventory Total', 'Inventory Detail']],
    ['IMAGE', ['PIM Image', 'NOVA Image', 'Image Launch Date', 'Image Due Date', 'Image Status']],
    ['COPY', ['PIM Copy', 'US Copy Due Date', 'Copy Status']],
    ['CATALIGENT', ['Order in Cataligent', 'RID', 'Production Location', 'Product Receipt Status', 'Change RID',
      'Image Due Date Status', 'Copy Due Date Status', 'US Copy Availability', 'Launch Date Change Detail']],
  ];
  const DATE_COLS = new Set(['Preview From', 'Online From', 'Online To', 'Launch Date', 'Image Launch Date', 'Image Due Date', 'US Copy Due Date', 'RID']);
  const NUM_COLS = new Set(['Days to Launch', 'Inventory Total']);

  const ACTIONS = {
    NB: 'No Action Needed - Not Bought',
    AVAILABLE: 'No Action Needed - Asset Available',
    ORDER_BOTH: 'Action Needed - Order Image & Copy',
    ORDER_IMG: 'Action Needed - Order Image',
    ORDER_COPY: 'Action Needed - Order Copy',
    OD_BOTH: 'Image and Copy Overdue',
    OD_IMG: 'Image Overdue',
    OD_COPY: 'Copy Overdue',
    FLAG: 'Flag to Studio - ',
    RISK: 'At Risk - Due Date Too Close to Launch',
    RID: 'Update RID',
    TRACK: 'No Action Needed - On Track',
  };
  /** Display order (priority) of Action Needed values, for legends and the dashboard. */
  const ACTION_ORDER = [
    'Image and Copy Overdue', 'Image Overdue', 'Copy Overdue',
    'Launch Imminent - Image & Copy Missing', 'Launch Imminent - Image Missing', 'Launch Imminent - Copy Missing',
    'Launch Imminent - Image & Copy Missing (Launched)', 'Launch Imminent - Image Missing (Launched)', 'Launch Imminent - Copy Missing (Launched)',
    'Action Needed - Order Image & Copy', 'Action Needed - Order Image', 'Action Needed - Order Copy',
    'Flag to Studio - Image & Copy', 'Flag to Studio - Image', 'Flag to Studio - Copy',
    'At Risk - Due Date Too Close to Launch', 'Update RID',
    'No Action Needed - On Track', 'No Action Needed - Asset Available', 'No Action Needed - Not Bought',
  ];
  /** Who receives each action. */
  const reportTo = a => {
    if (a.startsWith('No Action')) return '—';
    if (a.startsWith('Action Needed - Order')) return 'Cataligent order owner';
    if (a === 'Update RID') return 'RID owner';
    return 'Production Location owner';
  };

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
  // NOVA: any column that refers to NOVA image completion or asset count. At least one is required.
  const isNova = h => { const s = squash(h); return s.startsWith('nova') && (s.includes('assetcount') || s.includes('imagecompleted')); };
  const CAT_FIELDS = [
    ['Article ID', ['Article ID']],
    ['RID', ['RID']],
    ['Image Due Date', ['Image Due Date']],
    ['Image Launch Date', ['Image Launch Date']],
    ['Production Location', ['Production Location']],
    ['Product Receipt Status', ['Product Receipt Status']],
    ['US Copy Availability', ['US Copy Availability', 'US Copy Status']],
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
  /** Inventory Total = the sum of the numeric cells of the article's row (what Excel SUM gives for that row, ID excluded).
      If the article is on several rows with the same sum, that sum is used once (rows are not added together).
      If its rows have different sums, the highest one is used and the detail says so. */
  function loadInventory(rows) {
    const h = findHeader(rows, ['Article Details']);
    if (h < 0) throw new Error('Inventory file: required column "Article Details" (ID | Name) not found. Nothing was processed.');
    const headers = rows[h].map(text);
    const idCol = headers.map(norm).indexOf('article details');
    const round = x => Math.round(x * 1e6) / 1e6;
    const byId = new Map(); let skipped = 0, lines = 0;
    for (const r of rows.slice(h + 1)) {
      const raw = text(r[idCol]);
      if (!raw || !raw.includes('|') || /^(grand )?totals?$|^totales$/i.test(raw)) { skipped++; continue; }
      const id = cleanId(raw);
      if (!id) { skipped++; continue; }
      lines++;
      const parts = [];
      r.forEach((c, j) => { if (j !== idCol && typeof c === 'number' && isFinite(c)) parts.push([headers[j] || XLSX.letter(j), c]); });
      const sum = round(parts.reduce((a, [, v]) => a + v, 0));
      if (!byId.has(id)) byId.set(id, []);
      byId.get(id).push({ sum, parts });
    }
    const totals = new Map(); let multi = 0, differing = 0;
    const show = x => x.parts.length ? x.parts.map(([c, v]) => `${c} ${v}`).join(' + ') + ` = ${x.sum}` : 'No numeric values = 0';
    for (const [id, list] of byId) {
      const sums = [...new Set(list.map(x => x.sum))];
      if (list.length > 1) multi++;
      if (sums.length === 1) {
        totals.set(id, { total: sums[0], detail: show(list[0]) + (list.length > 1 ? ` (same sum on ${list.length} rows, counted once)` : '') });
      } else {
        differing++;
        const best = list.reduce((a, b) => (b.sum > a.sum ? b : a));
        totals.set(id, { total: best.sum, detail: `${list.length} rows with different sums (${list.map(x => x.sum).join(', ')}), highest used: ` + show(best) });
      }
    }
    return [totals, { lines, skipped, articles: totals.size, ids_on_several_rows: multi, ids_with_different_rows: differing }];
  }

  function loadCataligent(rows) {
    const h = findHeader(rows, ['Article ID']);
    if (h < 0) throw new Error('Cataligent file: required column "Article ID" not found. Nothing was processed.');
    const headers = rows[h].map(text);
    const cols = mapFields(headers, CAT_FIELDS, 'Cataligent');
    const n = headers.map(norm);
    let copyDue = -1;
    for (const a of CAT_COPY_DUE) { copyDue = n.indexOf(norm(a)); if (copyDue >= 0) break; }
    const used = new Set([...Object.values(cols), copyDue]);
    // Remaining Cataligent columns, in their original order (blank headers skipped, names made unique).
    const extra = [], seen = new Set(COLUMNS);
    headers.forEach((hd, i) => {
      const name = hd.replace(/\s+/g, ' ').trim();
      if (used.has(i) || !name) return;
      let nm = seen.has(name) ? 'CAT - ' + name : name, k = 2;
      while (seen.has(nm)) nm = `CAT - ${name} (${k++})`;
      seen.add(nm); extra.push([nm, i]);
    });
    const byId = new Map(); let multi = 0; const multiIds = new Set();
    for (const r of rows.slice(h + 1)) {
      const id = cleanId(r[cols['Article ID']]);
      if (!id) continue;
      const rec = {
        rid: isoOrNull(r[cols['RID']]), ridRaw: has(r[cols['RID']]),
        imgDue: isoOrNull(r[cols['Image Due Date']]),
        imgLaunch: isoOrNull(r[cols['Image Launch Date']]),
        copyDue: copyDue >= 0 ? isoOrNull(r[copyDue]) : null,
        loc: text(r[cols['Production Location']]), receipt: text(r[cols['Product Receipt Status']]),
        usCopy: text(r[cols['US Copy Availability']]),
        extra: extra.map(([, i]) => { const v = r[i]; return v instanceof Date ? iso(v) : (v === null || v === undefined ? '' : v); }),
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
      has_copy_due: copyDue >= 0, extra: extra.map(e => e[0]), extra_dates: dateExtra,
    }];
  }

  /* ------------------------------------------------------------ phase 1: prepare */
  /** sources: {ssr, cat, inv} each {name, rows}. prevSnap: {id: [preview, online]} from the previous load, or null. */
  function prepare(sources, prevSnap) {
    const [inv, invInfo] = loadInventory(sources.inv.rows);
    const [cat, catInfo] = loadCataligent(sources.cat.rows);
    invInfo.rows_in_file = sources.inv.total ?? sources.inv.rows.length;
    catInfo.rows_in_file = sources.cat.total ?? sources.cat.rows.length;
    const rows = sources.ssr.rows;
    let h = findHeader(rows, ['<ID>', 'ID']);
    if (h < 0) h = 0;
    const headers = rows[h].map(text);
    const cols = mapFields(headers, SSR_FIELDS, 'SSR');
    const nova = headers.map((x, i) => [x, i]).filter(([x]) => isNova(x)).map(([, i]) => i);
    if (!nova.length) throw new Error('SSR file: required column "NOVA" (NOVA - Asset Count or Nova - Image Completed) not found. Nothing was processed.');

    const recs = [], seen = new Set(), dupIds = new Set(), snap = {};
    let badOnline = 0;
    for (const r of rows.slice(h + 1)) {
      if (!r || !r.some(x => has(x))) continue;
      const id = cleanId(r[cols['ID']]);
      if (!id) continue;
      if (seen.has(id)) { dupIds.add(id); continue; }
      seen.add(id);
      const preview = isoOrNull(r[cols['Preview From']]), online = isoOrNull(r[cols['Online From']]);
      if (!online) badOnline++;
      snap[id] = [preview || '', online || ''];
      let changed = 'First Load', detail = 'First Load';
      if (prevSnap) {
        const p = prevSnap[id];
        if (!p) { changed = 'New Article'; detail = 'Not in previous load'; }
        else {
          const parts = [];
          if (p[0] !== (preview || '')) parts.push(`Preview From: ${p[0] || '(blank)'} → ${preview || '(blank)'}`);
          if (p[1] !== (online || '')) parts.push(`Online From: ${p[1] || '(blank)'} → ${online || '(blank)'}`);
          changed = parts.length ? 'Yes' : 'No';
          detail = parts.length ? parts.join('; ') : 'No Change';
        }
      }
      const invRec = inv.get(id), invTotal = invRec ? invRec.total : null, invDetail = invRec ? invRec.detail : 'Not found in Inventory';
      recs.push({
        id: text(r[cols['ID']]).trim(), key: id,
        campaign: text(r[cols['Campaign']]), name: text(r[cols['B2C Product Name']]), sport: text(r[cols['Sport']]),
        activity: text(r[cols['Activity']]), label: text(r[cols['Label']]),
        preview, online, onlineTo: isoOrNull(r[cols['Online To']]),
        pimImage: has(r[cols['PIM Image']]), pimCopy: has(r[cols['PIM Copy']]),
        nova: nova.some(i => { const v = r[i]; if (typeof v === 'number') return v > 0; const s = text(v); return /^yes$/i.test(s) || (number(s) ?? 0) > 0; }),
        invTotal, invDetail, cat: cat.get(id) || null, changed, detail,
      });
    }
    const meta = {
      version: 'v1.1', loaded_at: new Date().toISOString(),
      files: { ssr: sources.ssr.name, cat: sources.cat.name, inv: sources.inv.name },
      ssr: { articles: recs.length, duplicate_ids: dupIds.size, duplicate_examples: [...dupIds].slice(0, 15), invalid_online_from: badOnline },
      cataligent: catInfo, inventory: invInfo, compared_with_previous: !!prevSnap,
      launch_changes: recs.filter(r => r.changed === 'Yes').length,
    };
    return { meta, recs, snap };
  }

  /* ------------------------------------------------------------ phase 2: evaluate with TODAY */
  function dueStatus(due, launch, today, noLabel) {
    if (!due) return noLabel;
    if (today > due) return 'Overdue';
    if (launch && dayDiff(launch, due) < 7) return 'Risk Due Date';
    return 'On Time';
  }

  /** Evaluates one prepared record. today: 'YYYY-MM-DD'. Returns an object keyed by column name. */
  function evalRec(p, today, threshold, catExtra, hasCopyDue) {
    const o = {};
    o['ID'] = p.id; o['Campaign'] = p.campaign; o['B2C Product Name'] = p.name; o['Sport'] = p.sport;
    o['Activity'] = p.activity; o['Label'] = p.label;
    o['Month'] = p.online ? MONTHS[+p.online.slice(5, 7) - 1] : 'No Date';
    o['Year'] = p.online ? p.online.slice(0, 4) : 'No Date';
    o['Preview From'] = p.preview || ''; o['Online From'] = p.online || ''; o['Online To'] = p.onlineTo || '';
    // 5.7.1 Launch Date
    const launch = p.preview || p.online;
    o['Launch Date'] = launch || 'No Launch Date';
    o['Launch Source'] = p.preview ? 'Preview' : p.online ? 'Online' : 'No Date';
    const dtl = launch ? dayDiff(launch, today) : null;
    o['Days to Launch'] = dtl === null ? 'No Launch Date' : dtl;
    o['Launch Date Changed'] = p.changed; o['Launch Date Change Detail'] = p.detail;
    o['Inventory Total'] = p.invTotal === null ? 'Not Found' : p.invTotal;
    o['Inventory Detail'] = p.invDetail;

    // 4 / 5.1 Inventory — absolute priority
    if (p.invTotal === null || p.invTotal <= 0) {
      o['Inventory'] = NB;
      for (const c of ['PIM Image', 'PIM Copy', 'NOVA Image', 'Order in Cataligent', 'RID', 'Image Due Date', 'Image Launch Date',
        'Production Location', 'Product Receipt Status', 'US Copy Availability', 'US Copy Due Date', 'Image Due Date Status',
        'Copy Due Date Status', 'Change RID', 'Image Status', 'Copy Status']) o[c] = NB;
      o['Action Needed'] = ACTIONS.NB;
      return [o, catExtra.map(() => NB)];
    }
    o['Inventory'] = 'Yes';
    o['PIM Image'] = p.pimImage ? 'Yes' : 'No';                // 5.2
    o['PIM Copy'] = p.pimCopy ? 'Yes' : 'No';                  // 5.3
    o['NOVA Image'] = p.nova ? 'Yes' : 'No';                   // 5.4
    const hasImage = p.pimImage || p.nova, hasCopy = p.pimCopy;
    const c = p.cat;
    let extra;
    if (!c) {                                                  // 5.5 not in Cataligent
      o['Order in Cataligent'] = ORDER;
      for (const k of ['RID', 'Image Due Date', 'Image Launch Date', 'Production Location', 'Product Receipt Status',
        'US Copy Availability', 'US Copy Due Date', 'Image Due Date Status', 'Copy Due Date Status', 'Change RID',
        'Image Status', 'Copy Status']) o[k] = ORDER;
      extra = catExtra.map(() => ORDER);
    } else {
      o['Order in Cataligent'] = 'Yes';
      o['RID'] = c.rid || 'No RID';
      o['Image Due Date'] = c.imgDue || 'No Image Due Date';
      o['Image Launch Date'] = c.imgLaunch || NO_DATA;
      o['Production Location'] = c.loc || NO_DATA;
      o['Product Receipt Status'] = c.receipt || NO_DATA;
      o['US Copy Availability'] = c.usCopy || NO_DATA;
      const copyDue = hasCopyDue ? c.copyDue : c.imgDue;
      o['US Copy Due Date'] = copyDue || 'No Copy Due Date';
      o['Image Due Date Status'] = dueStatus(c.imgDue, launch, today, 'No Image Due Date');   // 5.8
      o['Copy Due Date Status'] = dueStatus(copyDue, launch, today, 'No Copy Due Date');       // 5.9
      o['Change RID'] = c.rid && p.online && c.rid === p.online ? 'False' : 'True';            // 5.6
      // 5.10 Image Status
      if (hasImage) o['Image Status'] = 'Available';
      else if (!c.imgDue) o['Image Status'] = 'Flag to Studio';
      else o['Image Status'] = o['Image Due Date Status'];
      // 5.11 Copy Status
      if (hasCopy) o['Copy Status'] = 'Available';
      else if (!copyDue) o['Copy Status'] = 'Flag to Studio';
      else o['Copy Status'] = o['Copy Due Date Status'];
      extra = c.extra.map(v => (v === '' || v === null || v === undefined) ? '' : v);
    }

    // 6 Action Needed — first match wins
    const img = o['Image Status'], cp = o['Copy Status'];
    let a;
    if (hasImage && hasCopy) a = ACTIONS.AVAILABLE;
    else if (!c) a = !hasImage && !hasCopy ? ACTIONS.ORDER_BOTH : !hasImage ? ACTIONS.ORDER_IMG : ACTIONS.ORDER_COPY;
    else if (img === 'Overdue' && cp === 'Overdue') a = ACTIONS.OD_BOTH;
    else if (img === 'Overdue') a = ACTIONS.OD_IMG;
    else if (cp === 'Overdue') a = ACTIONS.OD_COPY;
    else if (dtl !== null && dtl <= threshold && (img !== 'Available' || cp !== 'Available')) {
      const what = img !== 'Available' && cp !== 'Available' ? 'Image & Copy' : img !== 'Available' ? 'Image' : 'Copy';
      a = `Launch Imminent - ${what} Missing${dtl < 0 ? ' (Launched)' : ''}`;
    } else if (img === 'Flag to Studio' || cp === 'Flag to Studio') {
      a = ACTIONS.FLAG + (img === 'Flag to Studio' && cp === 'Flag to Studio' ? 'Image & Copy' : img === 'Flag to Studio' ? 'Image' : 'Copy');
    } else if (img === 'Risk Due Date' || cp === 'Risk Due Date') a = ACTIONS.RISK;
    else if (o['Change RID'] === 'True') a = ACTIONS.RID;
    else a = ACTIONS.TRACK;
    o['Action Needed'] = a;
    return [o, extra];
  }

  /** prepared: {meta, recs}. Returns {columns, rows, dateCols} with rows as arrays (dates as ISO strings). */
  function evaluate(prepared, today, threshold = 10) {
    const ci = prepared.meta.cataligent;
    const columns = [...COLUMNS, ...ci.extra];
    const rows = prepared.recs.map(p => {
      const [o, extra] = evalRec(p, today, threshold, ci.extra, ci.has_copy_due);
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
    ['4. Absolute priority: Not Bought', ['Condition', 'Result'], [
      ['Inventory = Not Bought', 'Every new column shows Not Bought (PIM Image, PIM Copy, NOVA Image, Order in Cataligent, RID, Image Due Date, Image Launch Date, Production Location, Product Receipt Status, US Copy Availability, US Copy Due Date, Image/Copy Due Date Status, Change RID, Image Status, Copy Status and every imported Cataligent column). No other rule runs. Launch Date columns still show their PIM dates.'],
    ]],
    ['5.1 Inventory', ['Condition', 'Value'], [
      ['Inventory Total', 'Sum of the numeric cells of the article row in the Inventory file (as Excel SUM; text is ignored). If the article is on several rows with the same sum, it is counted once; if the sums differ, the highest is used. Inventory Detail shows the columns and values used.'],
      ['Not found in Inventory', 'Not Bought'], ['Inventory Total = 0 (or less)', 'Not Bought'], ['Inventory Total > 0', 'Yes'],
    ]],
    ['5.2 PIM Image (DAD Primary Product Image)', ['Condition', 'Value'], [['Has a value', 'Yes'], ['Empty', 'No']]],
    ['5.3 PIM Copy (B2C Copy Short)', ['Condition', 'Value'], [['Has a value', 'Yes'], ['Empty', 'No']]],
    ['5.4 NOVA Image (NOVA asset count / image completed)', ['Condition', 'Value'], [['Yes, or a number > 0', 'Yes'], ['Empty or any other value', 'No']]],
    ['5.5 Order in Cataligent', ['Condition', 'Value'], [
      ['Article exists in Cataligent', 'Yes'], ['Article not in Cataligent', 'Order (and every Cataligent column shows Order)'],
    ]],
    ['5.6 Change RID', ['Condition (in order)', 'Value'], [
      ['Inventory = Not Bought', 'Not Bought'], ['Not in Cataligent', 'Order'], ['RID = Online From', 'False'], ['RID ≠ Online From (or RID empty)', 'True'],
    ]],
    ['5.7 Launch Date', ['Condition', 'Value'], [
      ['TODAY', 'System date on the day the app is opened. Every date rule is recalculated on each open.'],
      ['Preview From has a valid date', 'Launch Date = Preview From, Launch Source = Preview'],
      ['Preview From empty or invalid', 'Launch Date = Online From, Launch Source = Online'],
      ['Days to Launch', 'Launch Date − TODAY (negative = already launched)'],
      ['Launch Date Changed', 'Yes if Preview From or Online From changed vs. the previous load (detail in Launch Date Change Detail); No if not; First Load if there is no previous load; New Article if the ID was not in the previous load'],
    ]],
    ['5.8 Image Due Date Status', ['#', 'Condition', 'Value'], [
      ['1', 'Inventory = Not Bought', 'Not Bought'], ['2', 'Not in Cataligent', 'Order'],
      ['3', 'Image Due Date empty or invalid', 'No Image Due Date'], ['4', 'TODAY > Image Due Date', 'Overdue'],
      ['5', '(Launch Date − Image Due Date) < 7 days', 'Risk Due Date'], ['6', 'Otherwise', 'On Time'],
    ]],
    ['5.9 Copy Due Date Status', ['#', 'Condition', 'Value'], [
      ['—', 'Same as 5.8 using US Copy Due Date (Image Due Date if Cataligent has no copy due date column)', 'Not Bought / Order / No Copy Due Date / Overdue / Risk Due Date / On Time'],
    ]],
    ['5.10 Image Status', ['#', 'Condition', 'Value'], [
      ['1', 'Inventory = Not Bought', 'Not Bought'], ['2', 'Order in Cataligent = Order', 'Order'], ['3', 'PIM Image = Yes', 'Available'],
      ['4', 'PIM Image = No and NOVA Image = Yes', 'Available'], ['5', 'Image Due Date empty', 'Flag to Studio'],
      ['6', 'TODAY > Image Due Date', 'Overdue'], ['7', '(Launch Date − Image Due Date) < 7 days', 'Risk Due Date'], ['8', 'Otherwise', 'On Time'],
    ]],
    ['5.11 Copy Status', ['#', 'Condition', 'Value'], [
      ['1', 'Inventory = Not Bought', 'Not Bought'], ['2', 'Order in Cataligent = Order', 'Order'], ['3', 'PIM Copy = Yes', 'Available'],
      ['4', 'Copy Due Date empty', 'Flag to Studio'], ['5', 'TODAY > Copy Due Date', 'Overdue'],
      ['6', '(Launch Date − Copy Due Date) < 7 days', 'Risk Due Date'], ['7', 'Otherwise', 'On Time'],
    ]],
    ['6. Action Needed (first match wins)', ['#', 'Condition', 'Action Needed', 'Report to'], [
      ['1', 'Inventory = Not Bought', 'No Action Needed - Not Bought', '—'],
      ['2', 'Has image (PIM or NOVA) and has copy (PIM)', 'No Action Needed - Asset Available', '—'],
      ['3', 'Not in Cataligent, image and copy missing', 'Action Needed - Order Image & Copy', 'Cataligent order owner'],
      ['4', 'Not in Cataligent, only image missing', 'Action Needed - Order Image', 'Cataligent order owner'],
      ['5', 'Not in Cataligent, only copy missing', 'Action Needed - Order Copy', 'Cataligent order owner'],
      ['6', 'Image Status = Overdue and Copy Status = Overdue', 'Image and Copy Overdue', 'Production Location owner'],
      ['7', 'Image Status = Overdue', 'Image Overdue', 'Production Location owner'],
      ['8', 'Copy Status = Overdue', 'Copy Overdue', 'Production Location owner'],
      ['9', 'Days to Launch ≤ threshold (default 10) and Image or Copy Status ≠ Available. Escalates even if already reported. "(Launched)" when Days to Launch < 0', 'Launch Imminent - Image / Copy / Image & Copy Missing', 'Production Location owner'],
      ['10', 'Image or Copy Status = Flag to Studio', 'Flag to Studio - Image / Copy / Image & Copy', 'Production Location owner'],
      ['11', 'Image or Copy Status = Risk Due Date', 'At Risk - Due Date Too Close to Launch', 'Production Location owner'],
      ['12', 'Change RID = True', 'Update RID', 'RID owner'],
      ['13', 'Otherwise', 'No Action Needed - On Track', '—'],
    ]],
  ];

  return { prepare, evaluate, readSources, parseDate, iso, COLUMNS, GROUPS, DATE_COLS, NUM_COLS, MONTHS, ACTION_ORDER, RULES, reportTo };
})();
