'use strict';
/* Read and write .xlsx in the browser, no libraries (DecompressionStream / CompressionStream 'deflate-raw'). */

const XLSX = (() => {
  const EPOCH = Date.UTC(1899, 11, 30);
  const DATE_FMT_IDS = new Set([14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47]);
  const dec = new TextDecoder();
  const enc = new TextEncoder();

  const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
  const unxml = s => s.indexOf('&') < 0 ? s : s.replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (m, e) =>
    e[0] === '#' ? String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : +e.slice(1)) : (ENT[e] ?? m));
  const xml = s => String(s).replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]))
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '');

  async function inflate(bytes) {
    const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  async function unzip(buf) {
    const u8 = new Uint8Array(buf), dv = new DataView(buf);
    let eocd = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('not a valid .xlsx file');
    const n = dv.getUint16(eocd + 10, true);
    let p = dv.getUint32(eocd + 16, true);
    const entries = {};
    for (let k = 0; k < n; k++) {
      const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
      const nlen = dv.getUint16(p + 28, true), xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true);
      const off = dv.getUint32(p + 42, true);
      const name = dec.decode(u8.subarray(p + 46, p + 46 + nlen));
      entries[name.replace(/^\/+/, '').toLowerCase()] = { method, csize, off };
      p += 46 + nlen + xlen + clen;
    }
    return {
      names: Object.keys(entries),
      /** XML text of a part, with namespace prefixes removed from element names (<x:row> → <row>). */
      /** Decompressed, decoded part as a ReadableStream of strings (for parts too large for one string). */
      stream(name) {
        const e = entries[String(name).replace(/^\/+/, '').toLowerCase()]; if (!e) return null;
        const start = e.off + 30 + dv.getUint16(e.off + 26, true) + dv.getUint16(e.off + 28, true);
        let s = new Blob([u8.subarray(start, start + e.csize)]).stream();
        if (e.method === 8) s = s.pipeThrough(new DecompressionStream('deflate-raw'));
        return s.pipeThrough(new TextDecoderStream());
      },
      async text(name) {
        const e = entries[String(name).replace(/^\/+/, '').toLowerCase()]; if (!e) return null;
        const start = e.off + 30 + dv.getUint16(e.off + 26, true) + dv.getUint16(e.off + 28, true);
        const raw = u8.subarray(start, start + e.csize);
        return dec.decode(e.method === 8 ? await inflate(raw) : raw).replace(/<(\/?)[A-Za-z_][\w.-]*:/g, '<$1');
      },
    };
  }

  const colIndex = ref => { let n = 0; for (const ch of ref) { const c = ch.charCodeAt(0); if (c < 65) break; n = n * 26 + (c & 31); } return n - 1; };
  const attr = (s, name) => { const m = s.match(new RegExp('\\b' + name + '="([^"]*)"')); return m ? m[1] : null; };
  const texts = s => { let out = ''; const re = /<t(?:\s[^>]*)?>([^<]*)<\/t>/g; let m; while ((m = re.exec(s))) out += m[1]; return unxml(out); };

  /** Relationships of a part: Map id → {type, path}, targets resolved against the part's folder. */
  async function relsOf(z, part) {
    const dir = part.includes('/') ? part.slice(0, part.lastIndexOf('/') + 1) : '';
    const xmlRels = await z.text(dir + '_rels/' + part.slice(dir.length) + '.rels');
    const out = new Map();
    if (!xmlRels) return out;
    for (const m of xmlRels.matchAll(/<Relationship\b([^>]*?)\/?>/g)) {
      let t = attr(m[1], 'Target') || '';
      if (t.startsWith('/')) t = t.slice(1);
      else { const parts = (dir + t).split('/'), res = []; for (const p of parts) { if (p === '..') res.pop(); else if (p !== '.') res.push(p); } t = res.join('/'); }
      out.set(attr(m[1], 'Id'), { type: attr(m[1], 'Type') || '', path: t });
    }
    return out;
  }
  const byType = (rels, suffix) => { for (const r of rels.values()) if (r.type.endsWith('/' + suffix)) return r.path; return null; };

  /** Calls fn(elementXml) for every complete <tag …>…</tag> element of a part, decompressing and decoding it as a
      stream, so parts larger than the browser's maximum string size can be read. Namespace prefixes are removed.
      fn may return false to stop early. Returns false if the part does not exist. */
  async function eachElement(z, name, tag, fn) {
    const st = z.stream(name);
    if (!st) return false;
    const reader = st.getReader();
    let buf = '', prefix = null, open = '', close = '';
    for (;;) {
      const { value, done } = await reader.read();
      if (done) break;
      buf += value;
      if (prefix === null) {
        const m = buf.match(/<([\w.-]+:)?(worksheet|sst|chartsheet)[\s>]/);
        if (!m && buf.length < 1e6) continue;
        prefix = m && m[1] ? m[1] : '';
        open = '<' + prefix + tag; close = '</' + prefix + tag + '>';
      }
      let pos = 0;
      for (;;) {
        const s = buf.indexOf(open, pos);
        if (s < 0) { pos = Math.max(pos, buf.length - open.length); break; }
        const nc = buf.charCodeAt(s + open.length);
        if (Number.isNaN(nc)) { pos = s; break; }
        if (nc !== 32 && nc !== 62 && nc !== 47 && nc !== 9 && nc !== 10 && nc !== 13) { pos = s + 1; continue; }
        const gt = buf.indexOf('>', s);
        if (gt < 0) { pos = s; break; }
        let end;
        if (buf.charCodeAt(gt - 1) === 47) end = gt + 1;
        else { const c = buf.indexOf(close, gt); if (c < 0) { pos = s; break; } end = c + close.length; }
        let el = buf.slice(s, end);
        if (prefix) el = el.replace(/<(\/?)[A-Za-z_][\w.-]*:/g, '<$1');
        pos = end;
        if (fn(el) === false) { await reader.cancel(); return true; }
      }
      buf = buf.slice(pos);
    }
    return true;
  }

  /** Returns {sheet, rows, total}: rows are arrays of string | number | Date | null.
      opts.maxRows: stop after that many rows (used to peek at headers).
      opts.filter(row, index): keep only rows for which it returns true (index = 0-based sheet row). Without a
      filter, missing rows are padded so rows[i] is sheet row i. total = rows found in the sheet. */
  async function read(buf, opts = {}) {
    const z = await unzip(buf);
    const wbPath = byType(await relsOf(z, ''), 'officeDocument') || 'xl/workbook.xml';
    const wb = await z.text(wbPath);
    if (!wb) throw new Error('the workbook part was not found');
    const wbRels = await relsOf(z, wbPath);
    const shared = [];
    await eachElement(z, byType(wbRels, 'sharedStrings') || 'xl/sharedStrings.xml', 'si', el => { shared.push(texts(el)); });
    const dateStyles = new Set();
    const st = await z.text(byType(wbRels, 'styles') || 'xl/styles.xml');
    if (st) {
      const custom = {};
      const nf = st.match(/<numFmts[\s\S]*?<\/numFmts>/);
      if (nf) for (const m of nf[0].matchAll(/<numFmt\b([^>]*)\/?>/g)) {
        const code = unxml(attr(m[1], 'formatCode') || '').replace(/"[^"]*"|\[[^\]]*\]/g, '').toLowerCase();
        custom[+attr(m[1], 'numFmtId')] = /[dy]/.test(code) || (code.includes('m') && !code.includes('h') && !code.includes('0'));
      }
      const xfs = st.match(/<cellXfs[\s\S]*?<\/cellXfs>/);
      if (xfs) [...xfs[0].matchAll(/<xf\b([^>]*)/g)].forEach((m, i) => {
        const id = +(attr(m[1], 'numFmtId') || 0);
        if (DATE_FMT_IDS.has(id) || custom[id]) dateStyles.add(String(i));
      });
    }
    const sm = wb.match(/<sheet\b([^>]*?)\/?>/);
    if (!sm) throw new Error('the workbook has no sheets');
    const sheet = unxml(attr(sm[1], 'name') || 'Sheet1');
    const ridM = sm[1].match(/\b[\w.-]+:id="([^"]*)"/);
    const rel = ridM && wbRels.get(ridM[1]);
    const path = rel ? rel.path : (byType(wbRels, 'worksheet') || 'xl/worksheets/sheet1.xml');

    const rows = [];
    const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    let total = 0, next = 0;
    const found = await eachElement(z, path, 'row', el => {
      const gt = el.indexOf('>');
      const head = el.slice(4, el.charCodeAt(gt - 1) === 47 ? gt - 1 : gt);
      const body = el.charCodeAt(gt - 1) === 47 ? '' : el.slice(gt + 1, el.length - 6);
      const r = attr(head, 'r');
      const idx = r ? +r - 1 : next;
      next = idx + 1;
      total++;
      const row = [];
      if (body) {
        let cm; cellRe.lastIndex = 0;
        while ((cm = cellRe.exec(body))) {
          const a = cm[1], cb = cm[2] || '';
          const ref = attr(a, 'r'); const ci = ref ? colIndex(ref) : row.length;
          const t = attr(a, 't'), s = attr(a, 's');
          const vm = cb.match(/<v>([^<]*)<\/v>/);
          let val = null;
          if (t === 's' && vm) val = shared[+vm[1]];
          else if (t === 'inlineStr') val = texts(cb);
          else if (t === 'str' || t === 'e') val = vm ? unxml(vm[1]) : null;
          else if (t === 'b') val = vm && vm[1] === '1' ? 'TRUE' : 'FALSE';
          else if (vm && vm[1] !== '') {
            const num = +vm[1];
            if (isNaN(num)) val = unxml(vm[1]);
            else val = dateStyles.has(s) ? new Date(EPOCH + Math.round(num * 864e5)) : num;
          }
          while (row.length < ci) row.push(null);
          row.push(val);
        }
      }
      if (opts.filter) { if (opts.filter(row, idx)) rows.push(row); }
      else { while (rows.length < idx) rows.push([]); rows.push(row); }
      if (opts.maxRows && total >= opts.maxRows) return false;
    });
    if (!found) throw new Error(`the first sheet ("${sheet}") was not found`);
    return { sheet, rows, total };
  }

  /* ----------------------------------------------------------- writing */
  const CRC = new Uint32Array(256).map((_, n) => { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; return c >>> 0; });
  const crc32 = (parts) => { let c = 0xffffffff; for (const p of parts) for (let i = 0; i < p.length; i++) c = CRC[(c ^ p[i]) & 255] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
  const letter = i => { let s = ''; i++; while (i) { const r = (i - 1) % 26; s = String.fromCharCode(65 + r) + s; i = Math.floor((i - 1) / 26); } return s; };

  async function deflate(parts) {
    const stream = new Blob(parts).stream().pipeThrough(new CompressionStream('deflate-raw'));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  const now = new Date();
  const DOS_DATE = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
  async function zip(files) {
    const out = [], central = [];
    let offset = 0;
    for (const [name, parts] of files) {
      const nameB = enc.encode(name);
      const size = parts.reduce((a, p) => a + p.length, 0);
      const crc = crc32(parts);
      const data = await deflate(parts);
      const h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true); h.setUint16(8, 8, true);
      h.setUint16(12, DOS_DATE, true);
      h.setUint32(14, crc, true); h.setUint32(18, data.length, true); h.setUint32(22, size, true); h.setUint16(26, nameB.length, true);
      out.push(new Uint8Array(h.buffer), nameB, data);
      const c = new DataView(new ArrayBuffer(46));
      c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true); c.setUint16(10, 8, true);
      c.setUint16(14, DOS_DATE, true);
      c.setUint32(16, crc, true); c.setUint32(20, data.length, true); c.setUint32(24, size, true); c.setUint16(28, nameB.length, true);
      c.setUint32(42, offset, true);
      central.push(new Uint8Array(c.buffer), nameB);
      offset += 30 + nameB.length + data.length;
    }
    const csize = central.reduce((a, p) => a + p.length, 0);
    const e = new DataView(new ArrayBuffer(22));
    e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true);
    e.setUint32(12, csize, true); e.setUint32(16, offset, true);
    return new Blob([...out, ...central, new Uint8Array(e.buffer)], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  /* Style registry: each distinct {fill, color, bold, date, wrap, center, size, border} gets one cellXfs entry. */
  function styleBook() {
    const fonts = ['<font><sz val="10"/><name val="Arial"/></font>'];
    const fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>'];
    const xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'];
    const keyIdx = new Map(), fontIdx = new Map([['0||', 0]]), fillIdx = new Map();
    return {
      get(s) {
        if (!s) return 0;
        const k = JSON.stringify(s);
        if (keyIdx.has(k)) return keyIdx.get(k);
        const fk = `${s.bold ? 1 : 0}|${s.color || ''}|${s.size || ''}`;
        if (!fontIdx.has(fk)) {
          fontIdx.set(fk, fonts.length);
          fonts.push(`<font>${s.bold ? '<b/>' : ''}<sz val="${s.size || 10}"/>${s.color ? `<color rgb="FF${s.color}"/>` : ''}<name val="Arial"/></font>`);
        }
        let fill = 0;
        if (s.fill) {
          if (!fillIdx.has(s.fill)) { fillIdx.set(s.fill, fills.length); fills.push(`<fill><patternFill patternType="solid"><fgColor rgb="FF${s.fill}"/><bgColor indexed="64"/></patternFill></fill>`); }
          fill = fillIdx.get(s.fill);
        }
        const align = s.wrap || s.center
          ? `<alignment${s.center ? ' horizontal="center"' : ''} vertical="${s.wrap ? 'top' : 'center'}"${s.wrap ? ' wrapText="1"' : ''}/>` : '';
        xfs.push(`<xf numFmtId="${s.date ? 164 : 0}" fontId="${fontIdx.get(fk)}" fillId="${fill}" borderId="${s.border ? 1 : 0}" xfId="0" applyFont="1"` +
          `${fill ? ' applyFill="1"' : ''}${s.date ? ' applyNumberFormat="1"' : ''}${s.border ? ' applyBorder="1"' : ''}` +
          (align ? ` applyAlignment="1">${align}</xf>` : '/>'));
        keyIdx.set(k, xfs.length - 1);
        return xfs.length - 1;
      },
      xml() {
        return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="m/d/yyyy"/></numFmts>
<fonts count="${fonts.length}">${fonts.join('')}</fonts><fills count="${fills.length}">${fills.join('')}</fills>
<borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FFD0D0D0"/></left><right style="thin"><color rgb="FFD0D0D0"/></right><top style="thin"><color rgb="FFD0D0D0"/></top><bottom style="thin"><color rgb="FFD0D0D0"/></bottom><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${xfs.length}">${xfs.join('')}</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
      },
    };
  }

  const absRef = ref => ref.replace(/([A-Z]+)(\d+)/g, '$$$1$$$2');

  /** sheets: [{name, rows, widths?, freeze?:{row,col}, autoFilter?:'A2:Z99', merges?:['A1:C1']}]
      A cell is string | number | Date(UTC) | null, or {v, s} where s is a style object
      ({fill:'RRGGBB', color, bold, date, wrap, center, size, border}). Returns a Blob. */
  async function writeBook(sheets) {
    const sb = styleBook();
    const files = [];
    sheets.forEach((sh, n) => {
      const parts = [];
      const fr = sh.freeze;
      let buf = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        `<sheetViews><sheetView workbookViewId="0"${n === 0 ? ' tabSelected="1"' : ''}>`;
      if (fr) {
        const tl = `${letter(fr.col || 0)}${(fr.row || 0) + 1}`;
        const pane = fr.col && fr.row ? 'bottomRight' : fr.row ? 'bottomLeft' : 'topRight';
        buf += `<pane${fr.col ? ` xSplit="${fr.col}"` : ''}${fr.row ? ` ySplit="${fr.row}"` : ''} topLeftCell="${tl}" activePane="${pane}" state="frozen"/>` +
          `<selection pane="${pane}" activeCell="${tl}" sqref="${tl}"/>`;
      }
      buf += '</sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/>';
      if (sh.widths && sh.widths.length) buf += '<cols>' + sh.widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('') + '</cols>';
      buf += '<sheetData>';
      sh.rows.forEach((row, k) => {
        const r = k + 1;
        buf += `<row r="${r}">`;
        for (let i = 0; i < row.length; i++) {
          let v = row[i], s = 0;
          if (v && typeof v === 'object' && !(v instanceof Date)) { s = sb.get(v.s); v = v.v; }
          const sa = s ? ` s="${s}"` : '';
          const ref = letter(i) + r;
          if (v === null || v === undefined || v === '') { if (s) buf += `<c r="${ref}"${sa}/>`; continue; }
          if (typeof v === 'number') buf += `<c r="${ref}"${sa}><v>${v}</v></c>`;
          else if (v instanceof Date) buf += `<c r="${ref}"${sa}><v>${(v.getTime() - EPOCH) / 864e5}</v></c>`;
          else { const t = xml(v); buf += `<c r="${ref}"${sa} t="inlineStr"><is><t${/^\s|\s$|\n/.test(t) ? ' xml:space="preserve"' : ''}>${t}</t></is></c>`; }
        }
        buf += '</row>';
        if (buf.length > 1 << 20) { parts.push(enc.encode(buf)); buf = ''; }
      });
      buf += '</sheetData>';
      if (sh.autoFilter) buf += `<autoFilter ref="${sh.autoFilter}"/>`;
      if (sh.merges && sh.merges.length) buf += `<mergeCells count="${sh.merges.length}">` + sh.merges.map(m => `<mergeCell ref="${m}"/>`).join('') + '</mergeCells>';
      buf += '</worksheet>';
      parts.push(enc.encode(buf));
      files.push([`xl/worksheets/sheet${n + 1}.xml`, parts]);
    });
    const t = s => [enc.encode(s)];
    const names = sheets.map(s => xml(s.name.slice(0, 31)));
    const defined = sheets.map((s, n) => s.autoFilter
      ? `<definedName name="_xlnm._FilterDatabase" localSheetId="${n}" hidden="1">'${names[n]}'!${absRef(s.autoFilter)}</definedName>` : '').join('');
    return zip([
      ['[Content_Types].xml', t(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${sheets.map((_, n) => `<Override PartName="/xl/worksheets/sheet${n + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`)],
      ['_rels/.rels', t(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`)],
      ['xl/workbook.xml', t(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${names.map((nm, n) => `<sheet name="${nm}" sheetId="${n + 1}" r:id="rId${n + 1}"/>`).join('')}</sheets>${defined ? `<definedNames>${defined}</definedNames>` : ''}</workbook>`)],
      ['xl/_rels/workbook.xml.rels', t(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_, n) => `<Relationship Id="rId${n + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${n + 1}.xml"/>`).join('')}<Relationship Id="rId${sheets.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`)],
      ['xl/styles.xml', t(sb.xml())],
      ...files,
    ]);
  }

  return { read, writeBook, letter, EPOCH };
})();
