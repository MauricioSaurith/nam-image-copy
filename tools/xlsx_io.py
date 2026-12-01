"""Lectura y escritura de .xlsx sin dependencias externas (solo librería estándar)."""
import datetime as dt
import io
import re
import zipfile
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
RNS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
PKG = '{http://schemas.openxmlformats.org/package/2006/relationships}'
EPOCH = dt.datetime(1899, 12, 30)
DATE_FMT_IDS = set(range(14, 23)) | {45, 46, 47}
_ILLEGAL = re.compile(r'[\x00-\x08\x0b\x0c\x0e-\x1f]')


def _col_index(ref):
    n = 0
    for ch in ref:
        if ch.isalpha():
            n = n * 26 + (ord(ch.upper()) - 64)
        else:
            break
    return n - 1


def serial_to_datetime(v):
    return EPOCH + dt.timedelta(days=float(v))


def read_first_sheet(data):
    """Devuelve (nombre_hoja, filas) con filas como listas de str / float / datetime / None."""
    z = zipfile.ZipFile(io.BytesIO(data))
    names = set(z.namelist())
    shared = []
    if 'xl/sharedStrings.xml' in names:
        for _, el in ET.iterparse(z.open('xl/sharedStrings.xml')):
            if el.tag == NS + 'si':
                shared.append(''.join(t.text or '' for t in el.iter(NS + 't')))
                el.clear()
    date_styles = set()
    if 'xl/styles.xml' in names:
        st = ET.fromstring(z.read('xl/styles.xml'))
        custom = {}
        nf = st.find(NS + 'numFmts')
        if nf is not None:
            for f in nf:
                code = re.sub(r'"[^"]*"|\[[^\]]*\]', '', f.get('formatCode', '')).lower()
                custom[int(f.get('numFmtId'))] = bool(re.search(r'[dy]', code)) or ('m' in code and 'h' not in code and '0' not in code)
        xfs = st.find(NS + 'cellXfs')
        if xfs is not None:
            for i, xf in enumerate(xfs):
                fid = int(xf.get('numFmtId', 0))
                if fid in DATE_FMT_IDS or custom.get(fid):
                    date_styles.add(str(i))
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    sheet = next(wb.iter(NS + 'sheet'))
    sheet_name = sheet.get('name')
    rid = sheet.get(RNS + 'id')
    path = 'xl/worksheets/sheet1.xml'
    if 'xl/_rels/workbook.xml.rels' in names:
        for rel in ET.fromstring(z.read('xl/_rels/workbook.xml.rels')):
            if rel.get('Id') == rid:
                target = rel.get('Target').lstrip('/')
                path = target if target.startswith('xl/') else 'xl/' + target
    rows = []
    for _, el in ET.iterparse(z.open(path)):
        if el.tag != NS + 'row':
            continue
        r_idx = int(el.get('r', len(rows) + 1)) - 1
        while len(rows) < r_idx:
            rows.append([])
        row = []
        for c in el.iter(NS + 'c'):
            idx = _col_index(c.get('r', '')) if c.get('r') else len(row)
            t = c.get('t')
            v = c.find(NS + 'v')
            if t == 's' and v is not None:
                val = shared[int(v.text)]
            elif t == 'inlineStr':
                val = ''.join(x.text or '' for x in c.iter(NS + 't'))
            elif t in ('str', 'e'):
                val = v.text if v is not None else None
            elif t == 'b':
                val = 'TRUE' if v is not None and v.text == '1' else 'FALSE'
            elif v is not None and v.text not in (None, ''):
                try:
                    num = float(v.text)
                    val = serial_to_datetime(num) if c.get('s') in date_styles else num
                except ValueError:
                    val = v.text
            else:
                val = None
            while len(row) < idx:
                row.append(None)
            row.append(val)
        rows.append(row)
        el.clear()
    return sheet_name, rows


# ---------------------------------------------------------------- escritura

def _col_letter(i):
    s = ''
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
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
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>"""


def write_xlsx(headers, rows, sheet_name='Consolidado', widths=None):
    """rows: listas de str/int/float/date/datetime/None. Devuelve bytes."""
    buf = io.BytesIO()
    ncol = len(headers)
    last = _col_letter(ncol - 1) + str(len(rows) + 1)
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>""")
        z.writestr('_rels/.rels', """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>""")
        z.writestr('xl/workbook.xml', f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="{escape(sheet_name[:31])}" sheetId="1" r:id="rId1"/></sheets>
<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'{escape(sheet_name[:31])}'!$A$1:${last.rstrip('0123456789')}${len(rows) + 1}</definedName></definedNames>
</workbook>""")
        z.writestr('xl/_rels/workbook.xml.rels', """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>""")
        z.writestr('xl/styles.xml', STYLES)
        with z.open('xl/worksheets/sheet1.xml', 'w') as f:
            w = lambda s: f.write(s.encode('utf-8'))
            w('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
              '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
              '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
              '<sheetFormatPr defaultRowHeight="15"/><cols>')
            for i in range(ncol):
                wd = (widths or {}).get(headers[i], 16)
                w(f'<col min="{i + 1}" max="{i + 1}" width="{wd}" customWidth="1"/>')
            w('</cols><sheetData>')
            w('<row r="1">' + ''.join(
                f'<c r="{_col_letter(i)}1" t="inlineStr" s="2"><is><t>{escape(_ILLEGAL.sub("", str(h)))}</t></is></c>'
                for i, h in enumerate(headers)) + '</row>')
            letters = [_col_letter(i) for i in range(ncol)]
            for r, row in enumerate(rows, start=2):
                parts = [f'<row r="{r}">']
                for i, v in enumerate(row):
                    if v is None or v == '':
                        continue
                    ref = f'{letters[i]}{r}'
                    if isinstance(v, bool):
                        parts.append(f'<c r="{ref}" t="inlineStr"><is><t>{v}</t></is></c>')
                    elif isinstance(v, (int, float)):
                        parts.append(f'<c r="{ref}"><v>{v}</v></c>')
                    elif isinstance(v, (dt.date, dt.datetime)):
                        d = v if isinstance(v, dt.datetime) else dt.datetime(v.year, v.month, v.day)
                        serial = (d - EPOCH).total_seconds() / 86400
                        parts.append(f'<c r="{ref}" s="1"><v>{serial:g}</v></c>')
                    else:
                        s = escape(_ILLEGAL.sub('', str(v)))
                        sp = ' xml:space="preserve"' if s[:1].isspace() or s[-1:].isspace() else ''
                        parts.append(f'<c r="{ref}" t="inlineStr"><is><t{sp}>{s}</t></is></c>')
                parts.append('</row>')
                w(''.join(parts))
            w(f'</sheetData><autoFilter ref="A1:{last}"/></worksheet>')
    return buf.getvalue()
