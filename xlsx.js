'use strict';
/* Lectura y escritura de .xlsx en el navegador, sin librerías.
   Usa DecompressionStream / CompressionStream ('deflate-raw'). */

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
    if (eocd < 0) throw new Error('El archivo no es un .xlsx válido.');
    const n = dv.getUint16(eocd + 10, true);
    let p = dv.getUint32(eocd + 16, true);
    const entries = {};
    for (let k = 0; k < n; k++) {
      const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true);
      const nlen = dv.getUint16(p + 28, true), xlen = dv.getUint16(p + 30, true), clen = dv.getUint16(p + 32, true);
      const off = dv.getUint32(p + 42, true);
      const name = dec.decode(u8.subarray(p + 46, p + 46 + nlen));
      entries[name] = { method, csize, off };
      p += 46 + nlen + xlen + clen;
    }
    return {
      names: Object.keys(entries),
      async text(name) {
        const e = entries[name]; if (!e) return null;
        const start = e.off + 30 + dv.getUint16(e.off + 26, true) + dv.getUint16(e.off + 28, true);
        const raw = u8.subarray(start, start + e.csize);
        return dec.decode(e.method === 8 ? await inflate(raw) : raw);
      },
    };
  }

  const colIndex = ref => { let n = 0; for (const ch of ref) { const c = ch.charCodeAt(0); if (c < 65) break; n = n * 26 + (c & 31); } return n - 1; };
  const attr = (s, name) => { const m = s.match(new RegExp('\\b' + name + '="([^"]*)"')); return m ? m[1] : null; };
  const texts = s => { let out = ''; const re = /<t(?:\s[^>]*)?>([^<]*)<\/t>/g; let m; while ((m = re.exec(s))) out += m[1]; return unxml(out); };

  /** Devuelve {sheet, rows}: filas como arrays de string | number | Date | null */
  async function read(buf) {
    const z = await unzip(buf);
    const shared = [];
    const ss = await z.text('xl/sharedStrings.xml');
    if (ss) { const re = /<si>([\s\S]*?)<\/si>/g; let m; while ((m = re.exec(ss))) shared.push(texts(m[1])); }
    const dateStyles = new Set();
    const st = await z.text('xl/styles.xml');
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
    const wb = await z.text('xl/workbook.xml');
    const sm = wb.match(/<sheet\b([^>]*)\/?>/);
    const sheet = unxml(attr(sm[1], 'name') || 'Sheet1');
    const rid = attr(sm[1], 'r:id');
    let path = 'xl/worksheets/sheet1.xml';
    const rels = await z.text('xl/_rels/workbook.xml.rels');
    if (rels && rid) {
      for (const m of rels.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
        if (attr(m[1], 'Id') === rid) { const t = attr(m[1], 'Target').replace(/^\//, ''); path = t.startsWith('xl/') ? t : 'xl/' + t; }
      }
    }
    const x = await z.text(path);
    const rows = [];
    const rowRe = /<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g;
    const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    let rm;
    while ((rm = rowRe.exec(x))) {
      const r = attr(rm[1], 'r');
      const idx = r ? +r - 1 : rows.length;
      while (rows.length < idx) rows.push([]);
      const row = [];
      if (rm[2]) {
        let cm; cellRe.lastIndex = 0;
        while ((cm = cellRe.exec(rm[2]))) {
          const a = cm[1], body = cm[2] || '';
          const ref = attr(a, 'r'); const ci = ref ? colIndex(ref) : row.length;
          const t = attr(a, 't'), s = attr(a, 's');
          const vm = body.match(/<v>([^<]*)<\/v>/);
          let val = null;
          if (t === 's' && vm) val = shared[+vm[1]];
          else if (t === 'inlineStr') val = texts(body);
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
      rows.push(row);
    }
    return { sheet, rows };
  }

  /* ----------------------------------------------------------- escritura */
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

  const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>
<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FF1F3A5F"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;

  /** rows: arrays de string | number | Date(UTC) | null. Devuelve un Blob .xlsx */
  async function write(headers, rows, sheetName = 'Consolidado', widths = {}) {
    const name = xml(sheetName.slice(0, 31));
    const n = headers.length, L = headers.map((_, i) => letter(i));
    const last = `${L[n - 1]}${rows.length + 1}`;
    const sheet = [];
    let buf = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>' +
      headers.map((h, i) => `<col min="${i + 1}" max="${i + 1}" width="${widths[h] || 16}" customWidth="1"/>`).join('') +
      '</cols><sheetData><row r="1">' + headers.map((h, i) => `<c r="${L[i]}1" t="inlineStr" s="2"><is><t>${xml(h)}</t></is></c>`).join('') + '</row>';
    rows.forEach((row, k) => {
      const r = k + 2;
      buf += `<row r="${r}">`;
      for (let i = 0; i < row.length; i++) {
        const v = row[i];
        if (v === null || v === undefined || v === '') continue;
        if (typeof v === 'number') buf += `<c r="${L[i]}${r}"><v>${v}</v></c>`;
        else if (v instanceof Date) buf += `<c r="${L[i]}${r}" s="1"><v>${(v.getTime() - EPOCH) / 864e5}</v></c>`;
        else { const s = xml(v); buf += `<c r="${L[i]}${r}" t="inlineStr"><is><t${/^\s|\s$/.test(s) ? ' xml:space="preserve"' : ''}>${s}</t></is></c>`; }
      }
      buf += '</row>';
      if (buf.length > 1 << 20) { sheet.push(enc.encode(buf)); buf = ''; }
    });
    buf += `</sheetData><autoFilter ref="A1:${last}"/></worksheet>`;
    sheet.push(enc.encode(buf));
    const t = s => [enc.encode(s)];
    return zip([
      ['[Content_Types].xml', t(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`)],
      ['_rels/.rels', t(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`)],
      ['xl/workbook.xml', t(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="${name}" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'${name}'!$A$1:$${L[n - 1]}$${rows.length + 1}</definedName></definedNames></workbook>`)],
      ['xl/_rels/workbook.xml.rels', t(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`)],
      ['xl/styles.xml', t(STYLES)],
      ['xl/worksheets/sheet1.xml', sheet],
    ]);
  }

  return { read, write, EPOCH };
})();
