"""Dependency-free XLSX input/output and landscape PDF output for Wage Calculatior."""
from __future__ import annotations
import calendar
import re
import zipfile
from datetime import date, datetime, timedelta
from decimal import Decimal
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape as xml_escape

MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'


def _col(n):
    s = ''
    while n:
        n, m = divmod(n - 1, 26)
        s = chr(65+m) + s
    return s


def _xml_text(value):
    return xml_escape(str(value), {'"': '&quot;', "'": '&apos;'})


def export_xlsx(path, headers, rows, title='', subtitle='', money_cols=(), widths=None):
    """Write styled Excel workbook with actual typed numeric cells, frozen headers and AutoFilter."""
    rows = [list(x) for x in rows]
    count = len(headers)
    widths = widths or [min(38, max(13, len(str(h)) + 3)) for h in headers]
    title = title or 'Wage Calculatior'
    # Two title rows, header row 4, data from row 5.
    out = [f'<row r="1" ht="36" customHeight="1"><c r="A1" s="1" t="inlineStr"><is><t>{_xml_text(title)}</t></is></c></row>',
           f'<row r="2" ht="23" customHeight="1"><c r="A2" s="2" t="inlineStr"><is><t>{_xml_text(subtitle)}</t></is></c></row>']
    h_cells = ''.join(f'<c r="{_col(i)}4" s="3" t="inlineStr"><is><t>{_xml_text(h)}</t></is></c>'
                      for i, h in enumerate(headers, 1))
    out.append(f'<row r="4" ht="34" customHeight="1">{h_cells}</row>')
    for ridx, values in enumerate(rows, 5):
        cells = []
        for j in range(count):
            v = values[j] if j < len(values) else ''
            if v is None or v == '':
                continue
            address = f'{_col(j + 1)}{ridx}'
            style = 5 if j in money_cols else (4 if ridx % 2 == 1 else 0)
            if isinstance(v, (int, float, Decimal)) and not isinstance(v, bool):
                cells.append(f'<c r="{address}" s="{style}"><v>{v}</v></c>')
            else:
                cells.append(f'<c r="{address}" s="{style}" t="inlineStr"><is><t>{_xml_text(v)}</t></is></c>')
        out.append(f'<row r="{ridx}" ht="23" customHeight="1">{"".join(cells)}</row>')
    end = max(4, 4+len(rows))
    cols = ''.join(f'<col min="{i}" max="{i}" width="{min(55, max(11, widths[i-1]))}" customWidth="1"/>' for i in range(1, count+1))
    sheet = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <worksheet xmlns="{MAIN}"><sheetViews><sheetView workbookViewId="0" showGridLines="0">
    <pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
    <sheetFormatPr defaultRowHeight="20"/><cols>{cols}</cols><sheetData>{''.join(out)}</sheetData>
    <mergeCells count="2"><mergeCell ref="A1:{_col(count)}1"/><mergeCell ref="A2:{_col(count)}2"/></mergeCells>
    <autoFilter ref="A4:{_col(count)}{end}"/><pageMargins left="0.3" right="0.3" top="0.5" bottom="0.5" header="0.2" footer="0.2"/>
    </worksheet>'''
    styles = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
    <fonts count="3"><font><sz val="10"/><name val="Aptos"/></font><font><sz val="18"/><b/><color rgb="FFFFFFFF"/><name val="Aptos Display"/></font><font><sz val="10"/><b/><color rgb="FFFFFFFF"/><name val="Aptos"/></font></fonts>
    <fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF14233D"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF3B63F1"/><bgColor indexed="64"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF0F5FD"/><bgColor indexed="64"/></patternFill></fill></fills>
    <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
    <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
    <cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="4" borderId="0" xfId="0" applyFill="1"/><xf numFmtId="2" fontId="0" fillId="4" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>
    </styleSheet>'''
    content_types = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'''
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', content_types)
        z.writestr('_rels/.rels', f'<?xml version="1.0"?><Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr('xl/workbook.xml', f'<?xml version="1.0"?><workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr('xl/_rels/workbook.xml.rels', f'<?xml version="1.0"?><Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{REL}/styles" Target="styles.xml"/></Relationships>')
        z.writestr('xl/worksheets/sheet1.xml', sheet)
        z.writestr('xl/styles.xml', styles)


def import_xlsx(path):
    """Read conventional .xlsx files, including Excel shared strings, inline strings and basic dates."""
    with zipfile.ZipFile(path) as z:
        items = set(z.namelist())
        strings = []
        if 'xl/sharedStrings.xml' in items:
            root = ET.fromstring(z.read('xl/sharedStrings.xml'))
            strings = [''.join(t.text or '' for t in si.iter(f'{{{MAIN}}}t')) for si in root.findall(f'{{{MAIN}}}si')]
        workbook = ET.fromstring(z.read('xl/workbook.xml'))
        sheet = workbook.find(f'.//{{{MAIN}}}sheet')
        if sheet is None:
            raise ValueError('Workbook contains no worksheets.')
        rid = sheet.attrib.get(f'{{{REL}}}id')
        target = None
        if 'xl/_rels/workbook.xml.rels' in items:
            relations = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
            for rel in relations:
                if rel.attrib.get('Id') == rid:
                    target = rel.attrib.get('Target')
                    break
        if target:
            from posixpath import normpath
            name = normpath(target.lstrip('/') if target.startswith('/') else 'xl/' + target)
        else:
            name = 'xl/worksheets/sheet1.xml'
        root = ET.fromstring(z.read(name))
        found = []
        for row in root.findall(f'.//{{{MAIN}}}sheetData/{{{MAIN}}}row'):
            record = {}
            for c in row.findall(f'{{{MAIN}}}c'):
                ref = c.get('r', '')
                letters = re.match(r'([A-Z]+)', ref)
                if not letters:
                    continue
                idx = 0
                for ch in letters.group(1):
                    idx = idx * 26 + ord(ch) - 64
                t = c.get('t', '')
                if t == 'inlineStr':
                    value = ''.join(tn.text or '' for tn in c.iter(f'{{{MAIN}}}t'))
                else:
                    v = c.find(f'{{{MAIN}}}v')
                    value = '' if v is None else v.text or ''
                    if t == 's' and value:
                        value = strings[int(value)]
                record[idx - 1] = value
            if record:
                found.append((int(row.get('r', '0')), record))
    return found


def normalize_headers(raw, required):
    """Locate header row in Excel exports/templates even when title rows precede it."""
    aliases = {'employee id': 'employee id', 'id': 'employee id', 'employee name': 'employee name',
               'name': 'employee name', 'department': 'department', 'monthly rate': 'monthly rate',
               'monthly wage for 1h/day (inr)': 'monthly rate', 'monthly rate (inr)': 'monthly rate',
               'current monthly rate for 1 hour/day (inr)': 'monthly rate', 'active': 'active',
               'status': 'active', 'date': 'date', 'work date': 'date', 'in time': 'in time',
               'out time': 'out time', 'break minutes': 'break minutes', 'unpaid break (minutes)': 'break minutes',
               'special hourly rate': 'special hourly rate', 'hourly rate': 'special hourly rate',
               'special hourly rate (inr)': 'special hourly rate', 'remarks': 'remarks'}
    for offset, (excel_line, record) in enumerate(raw[:20]):
        mapped = {}
        for col, val in record.items():
            key = re.sub(r'\s+', ' ', str(val).strip().lower())
            standard = aliases.get(key, key)
            if standard in mapped:
                raise ValueError(f'Duplicate column header {standard!r} at row {excel_line}.')
            mapped[standard] = col
        if all(k in mapped for k in required):
            return [(line, {k: values.get(idx, '') for k, idx in mapped.items()})
                    for line, values in raw[offset + 1:] if any(str(v).strip() for v in values.values())]
    raise ValueError('Excel headers not found. Use the Download Template button for the correct layout.')


def excel_date(raw):
    if isinstance(raw, date):
        return raw
    v = str(raw).strip()
    if not v:
        raise ValueError('Date is required.')
    if re.fullmatch(r'\d+(\.0+)?', v):
        num = int(float(v))
        if 20000 < num < 100000:
            return date(1899, 12, 30) + timedelta(days=num)
    for pattern in ('%Y-%m-%d', '%d/%m/%Y', '%d-%m-%Y', '%d.%m.%Y', '%Y/%m/%d', '%Y-%m-%d %H:%M:%S'):
        try:
            return datetime.strptime(v, pattern).date()
        except ValueError:
            pass
    raise ValueError(f'Invalid date {v!r}. Use YYYY-MM-DD or DD/MM/YYYY.')


def excel_time(raw):
    v = str(raw).strip()
    if not v:
        raise ValueError('Time is required.')
    if re.fullmatch(r'(0?\.\d+)', v):
        minute = round(float(v) * 1440)
        if minute == 1440:
            minute = 0
        return f'{minute // 60:02d}:{minute % 60:02d}'
    if ':' in v:
        hh, mm = v.split(':', 1)
        mm = mm[:2] if mm.endswith(':00') else mm
        if not hh.isdigit() or not mm.isdigit():
            raise ValueError('Time must be HH:MM or 4 digits.')
        hour, minute = int(hh), int(mm)
    elif v.replace('.0', '').isdigit():
        digits = v.split('.')[0].zfill(4)
        if len(digits) != 4:
            raise ValueError('Time must be HH:MM or 4 digits, e.g. 0930.')
        hour, minute = int(digits[:2]), int(digits[2:])
    else:
        raise ValueError('Time must be HH:MM or 4 digits.')
    if hour > 23 or minute > 59:
        raise ValueError('Time must be from 00:00 to 23:59.')
    return f'{hour:02d}:{minute:02d}'


def _pdf_safe(value):
    # Standard PDF font is WinAnsi; map unsupported glyphs instead of corrupting output.
    return str(value).replace('₹', 'Rs. ').replace('–','-').replace('—','-').encode('cp1252', 'replace').decode('cp1252')


def _pdf_escape(s):
    return _pdf_safe(s).replace('\\','\\\\').replace('(','\\(').replace(')','\\)')


def export_pdf(path, title, subtitle, headers, rows, totals=None):
    """Pure Python multipage landscape A4 payroll PDF; no external dependencies."""
    W, H = 842, 595
    x0, margin = 30, 30
    available = W - margin * 2
    count = len(headers)
    # Percentage widths suited to the 11-column wage sheet.
    if count == 11:
        weights = [35, 126, 84, 40, 61, 72, 60, 60, 78, 78, 88]
    else:
        weights = [max(45, len(str(h))*5) for h in headers]
    widths = [round(available * p / sum(weights), 1) for p in weights]
    widths[-1] = available - sum(widths[:-1])
    rows = [list(r) for r in rows]
    per_page = 18
    pages = [rows[i:i+per_page] for i in range(0, len(rows), per_page)] or [[]]
    objs = [None]
    def add(data):
        objs.append(data)
        return len(objs)-1
    catalog = add('')
    pages_id = add('')
    font = add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>')
    bold_font = add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>')
    page_ids = []
    for pageidx, chunk in enumerate(pages):
        cmds = []
        def fill(hexval):
            h = hexval.lstrip('#')
            cmds.append('%.3f %.3f %.3f rg' % tuple(int(h[i:i+2],16)/255 for i in (0,2,4)))
        def rect(x, y, w, h, color):
            fill(color)
            cmds.append(f'{x:.2f} {y:.2f} {w:.2f} {h:.2f} re f')
        def write(x, y, value, size=9, bold=False, color='#1C2A43', maxwidth=None, align='left'):
            s = _pdf_safe(value)
            if maxwidth is not None:
                maxchars = max(1, int(maxwidth / (size*0.54)))
                if len(s)>maxchars:
                    s=s[:max(1, maxchars-2)]+'..'
            if align == 'right':
                x = x - min(len(s)*size*.5, maxwidth if maxwidth else 999)
            fill(color)
            cmds.append(f'BT /F{2 if bold else 1} {size} Tf {x:.1f} {y:.1f} Td ({_pdf_escape(s)}) Tj ET')
        rect(0, H-88, W, 88, '#14233D')
        write(30, H-36, title, 19, True, '#FFFFFF', 700)
        write(30, H-60, subtitle, 10, False, '#DDE8FF', 730)
        rect(margin, H-138, available, 30, '#3B63F1')
        xpos = margin
        for i,h in enumerate(headers):
            write(xpos+3, H-128, h, 7.4, True, '#FFFFFF', widths[i]-6)
            xpos += widths[i]
        for ri,row in enumerate(chunk):
            ytop=H-138-ri*19
            if ri%2==0:
                rect(margin, ytop-19, available, 19, '#EFF4FA')
            xpos=margin
            for col,val in enumerate(row):
                isnum=col>=3
                write(xpos+(widths[col]-3 if isnum else 3),ytop-13,val,7.6,False,'#1C2A43',widths[col]-7,'right' if isnum else 'left')
                xpos+=widths[col]
        if pageidx==len(pages)-1 and totals:
            ypos=H-138-len(chunk)*19-36
            if ypos>74:
                rect(margin, ypos-14, available, 33, '#EAF0FB')
                write(margin+9,ypos+1,totals,11,True,'#14233D',available-18)
        rect(margin, 37, available, 0.75, '#E0E7F2')
        write(margin, 22, 'Wage Calculatior  |  Gross wages; subject to review',8,False,'#66758E')
        write(W-110,22,f'Page {pageidx+1} of {len(pages)}',8,False,'#66758E')
        raw=('\n'.join(cmds)+'\n').encode('cp1252',errors='replace')
        contents=add(f'<< /Length {len(raw)} >>\nstream\n'.encode('ascii')+raw+b'endstream')
        pid=add(f'<< /Type /Page /Parent {pages_id} 0 R /MediaBox [0 0 {W} {H}] /Resources << /Font << /F1 {font} 0 R /F2 {bold_font} 0 R >> >> /Contents {contents} 0 R >>')
        page_ids.append(pid)
    objs[catalog]=f'<< /Type /Catalog /Pages {pages_id} 0 R >>'
    objs[pages_id]=f'<< /Type /Pages /Kids [{" ".join(f"{p} 0 R" for p in page_ids)}] /Count {len(page_ids)} >>'
    with open(path,'wb') as f:
        f.write(b'%PDF-1.4\n%\xe2\xe3\xcf\xd3\n')
        offsets=[0]
        for i,ob in enumerate(objs[1:],1):
            offsets.append(f.tell())
            f.write(f'{i} 0 obj\n'.encode('ascii'))
            f.write(ob if isinstance(ob,bytes) else ob.encode('latin-1'))
            f.write(b'\nendobj\n')
        start=f.tell()
        f.write(f'xref\n0 {len(objs)}\n0000000000 65535 f \n'.encode('ascii'))
        for offset in offsets[1:]:
            f.write(f'{offset:010d} 00000 n \n'.encode('ascii'))
        f.write(f'trailer\n<< /Size {len(objs)} /Root {catalog} 0 R >>\nstartxref\n{start}\n%%EOF'.encode('ascii'))
