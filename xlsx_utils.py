"""Small, dependency-free XLSX reader/writer that preserves the user's workbook.

The master workbook is edited as an OOXML package: existing parts are copied
unchanged and only Sheet1's sheetData/dimension/filter plus a new Review Log
worksheet are touched. This avoids a workbook-wide reserialization.
"""
from __future__ import annotations
import copy, io, re, zipfile
from datetime import date, datetime
from xml.etree import ElementTree as ET

NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS_PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
ET.register_namespace('', NS_MAIN)
ET.register_namespace('r', NS_REL)

HEADERS = [
    'Date', 'Rating Agency', 'Rating Category', 'Issuer Name/Entity',
    'Promoter/Promoter Group', 'Industry/Sector', 'Group Name', 'Instrument Type',
    'Amount \n(Rs in Cr)', 'Rating Action', 'Rating', 'Remarks'
]
EXPECTED_HEADERS_NORMALIZED = [re.sub(r'\s+', ' ', x).strip() for x in HEADERS]


def qn(tag: str) -> str:
    return f'{{{NS_MAIN}}}{tag}'


def col_num(ref: str) -> int:
    m = re.match(r'([A-Z]+)', ref or '')
    n = 0
    for c in (m.group(1) if m else ''):
        n = n * 26 + ord(c) - 64
    return n


def col_name(n: int) -> str:
    out = ''
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def _shared_strings(z: zipfile.ZipFile) -> list[str]:
    if 'xl/sharedStrings.xml' not in z.namelist():
        return []
    root = ET.fromstring(z.read('xl/sharedStrings.xml'))
    out = []
    for si in root.findall(qn('si')):
        out.append(''.join(t.text or '' for t in si.iter(qn('t'))))
    return out


def _cell_value(cell: ET.Element, strings: list[str]):
    typ = cell.get('t')
    if typ == 'inlineStr':
        return ''.join(t.text or '' for t in cell.iter(qn('t')))
    v = cell.find(qn('v'))
    if v is None or v.text is None:
        return None
    raw = v.text
    if typ == 's':
        try: return strings[int(raw)]
        except Exception: return raw
    if typ == 'b': return raw == '1'
    try:
        f = float(raw)
        # Column B in the supplied tracker stores Excel serial dates.
        if re.match(r'B\d+$', cell.get('r', '')) and f > 20000:
            from datetime import timedelta
            return (datetime(1899, 12, 30) + timedelta(days=f)).strftime('%Y-%m-%d')
        if f.is_integer(): return int(f)
        return f
    except Exception:
        return raw


def _sheet_path(z: zipfile.ZipFile, sheet_name='Sheet1') -> str:
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    sheets = wb.find(qn('sheets'))
    sheet = next((s for s in list(sheets or []) if s.get('name') == sheet_name), None)
    if sheet is None:
        raise ValueError(f"Workbook is missing worksheet '{sheet_name}'.")
    rid = sheet.get(f'{{{NS_REL}}}id')
    rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    rel = next((x for x in list(rels) if x.get('Id') == rid), None)
    if rel is None: raise ValueError('Sheet relationship could not be resolved.')
    target = rel.get('Target', 'worksheets/sheet1.xml')
    if target.startswith('/'): return target.lstrip('/')
    return 'xl/' + target.replace('\\', '/')


def read_tracker(data: bytes) -> dict:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        path = _sheet_path(z, 'Sheet1')
        strings = _shared_strings(z)
        root = ET.fromstring(z.read(path))
        sheet_data = root.find(qn('sheetData'))
        rows = []
        header = None
        data_end = 2
        for row in list(sheet_data or []):
            rno = int(row.get('r', '0'))
            values = {}
            for cell in row.findall(qn('c')):
                values[col_num(cell.get('r', ''))] = _cell_value(cell, strings)
            if rno == 2:
                header = [values.get(i) for i in range(2, 14)]
            elif rno > 2:
                vals = [values.get(i) for i in range(2, 14)]
                if any(v not in (None, '') for v in vals):
                    rows.append(vals); data_end = max(data_end, rno)
        normalized = [re.sub(r'\s+', ' ', str(x or '')).strip() for x in (header or [])]
        # Header check intentionally strict on wording/order but normalizes line breaks.
        if normalized != EXPECTED_HEADERS_NORMALIZED:
            raise ValueError('Master tracker headers do not match the required 12-column layout B2:M2. Found: ' + repr(header))
        return {'headers': header, 'rows': rows, 'data_end_row': data_end, 'sheet_path': path}


def _excel_serial(value) -> float | None:
    if value in (None, ''): return None
    if isinstance(value, (datetime, date)):
        dt = datetime(value.year, value.month, value.day)
    else:
        s = str(value).strip()
        try:
            dt = datetime.fromisoformat(s.replace('Z', '+00:00')).replace(tzinfo=None)
        except Exception:
            for fmt in ('%d-%b-%y', '%d-%b-%Y', '%d/%m/%Y', '%Y/%m/%d'):
                try: dt = datetime.strptime(s, fmt); break
                except Exception: dt = None
            if dt is None: return None
    return (dt - datetime(1899, 12, 30)).total_seconds() / 86400


def _inline_cell(ref: str, value, style: str | None = None) -> ET.Element:
    attrs = {'r': ref}
    if style: attrs['s'] = style
    if value is None or value == '':
        return ET.Element(qn('c'), attrs)
    if ref.startswith('B'):
        serial = _excel_serial(value)
        if serial is not None:
            el = ET.Element(qn('c'), {**attrs, 't': 'n'})
            v = ET.SubElement(el, qn('v')); v.text = str(round(serial, 8))
            return el
    if ref.startswith('J'):
        try:
            num = float(str(value).replace(',', '').replace('₹', '').strip())
            el = ET.Element(qn('c'), {**attrs, 't': 'n'})
            v = ET.SubElement(el, qn('v')); v.text = str(num)
            return el
        except Exception: pass
    el = ET.Element(qn('c'), {**attrs, 't': 'inlineStr'})
    ins = ET.SubElement(el, qn('is'))
    t = ET.SubElement(ins, qn('t'))
    text = str(value)
    if text[:1].isspace() or text[-1:].isspace() or '\n' in text:
        t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
    t.text = text
    return el


def _append_rows_to_sheet(root: ET.Element, rows: list[list], clear_existing=False):
    sheet_data = root.find(qn('sheetData'))
    if sheet_data is None: raise ValueError('Worksheet is missing sheetData.')
    if clear_existing:
        for row in list(sheet_data):
            if int(row.get('r', '0')) > 2:
                sheet_data.remove(row)
    last = 2
    populated = set()
    for row in list(sheet_data):
        try: rno = int(row.get('r', '0'))
        except ValueError: continue
        has_value = False
        for cell in row.findall(qn('c')):
            cref = cell.get('r', '')
            if col_num(cref) < 2 or col_num(cref) > 13: continue
            if cell.get('t') == 'inlineStr' and ''.join(t.text or '' for t in cell.iter(qn('t'))).strip():
                has_value = True; break
            v = cell.find(qn('v'))
            if v is not None and (v.text or '').strip():
                has_value = True; break
        if has_value: populated.add(rno)
    last = max(populated or {2})
    # The supplied tracker contains formatting-only rows below its last record.
    # Remove those unused rows before appending so row numbers remain continuous.
    for row in list(sheet_data):
        try: rno = int(row.get('r', '0'))
        except ValueError: continue
        if rno > last and rno not in populated:
            sheet_data.remove(row)
    # Existing row formats: A style=12, B date=5, C-I/K-M body=4, J amount=17.
    for values in rows:
        if len(values) != 12: raise ValueError('Every exported record must contain exactly 12 columns.')
        last += 1
        row_el = ET.Element(qn('row'), {'r': str(last), 'spans': '1:13', 'ht': '45', '{http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac}dyDescent': '0.25', 'customHeight': '1'})
        row_el.append(_inline_cell(f'A{last}', None, '12'))
        for ix, value in enumerate(values):
            col = ix + 2
            style = '5' if ix == 0 else ('17' if ix == 8 else '4')
            row_el.append(_inline_cell(f'{col_name(col)}{last}', value, style))
        sheet_data.append(row_el)
    max_row = last
    dim = root.find(qn('dimension'))
    if dim is not None: dim.set('ref', f'A1:M{max_row}')
    af = root.find(qn('autoFilter'))
    if af is not None: af.set('ref', f'A2:M{max_row}')
    return max_row


def _worksheet_xml_for_log(log_rows: list[dict]) -> bytes:
    root = ET.Element(qn('worksheet'))
    dim = ET.SubElement(root, qn('dimension'), {'ref': f'A1:H{max(1, len(log_rows)+1)}'})
    sheet_views = ET.SubElement(root, qn('sheetViews'))
    ET.SubElement(sheet_views, qn('sheetView'), {'workbookViewId':'0','showGridLines':'1'})
    ET.SubElement(root, qn('sheetFormatPr'), {'defaultRowHeight':'18'})
    data = ET.SubElement(root, qn('sheetData'))
    headers = ['Source file / email', 'Email subject', 'Email date', 'Source rationale URL', 'Status / decision', 'Missing fields', 'Research source URL', 'Reviewer notes']
    for rno, vals in enumerate([headers] + [[x.get(k, '') for k in ('source','subject','email_date','url','status','missing','research_url','notes')] for x in log_rows], 1):
        row = ET.SubElement(data, qn('row'), {'r':str(rno)})
        for cno, val in enumerate(vals, 1):
            cell = _inline_cell(f'{col_name(cno)}{rno}', val)
            if rno == 1: cell.set('s', '31')
            row.append(cell)
    ET.SubElement(root, qn('autoFilter'), {'ref':f'A1:H{max(1,len(log_rows)+1)}'})
    return ET.tostring(root, encoding='utf-8', xml_declaration=True)


def _add_review_sheet(parts: dict[str, bytes], log_rows: list[dict]):
    wb = ET.fromstring(parts['xl/workbook.xml'])
    rels = ET.fromstring(parts['xl/_rels/workbook.xml.rels'])
    sheets = wb.find(qn('sheets'))
    existing = next((s for s in list(sheets or []) if s.get('name') == 'Review Log'), None)
    # Use a new sheet name if the workbook already includes a prior Review Log.
    if existing is not None:
        rid = existing.get(f'{{{NS_REL}}}id')
        rel = next((x for x in list(rels) if x.get('Id') == rid), None)
        path = 'xl/' + rel.get('Target', 'worksheets/sheet2.xml').lstrip('/') if rel is not None else 'xl/worksheets/sheet2.xml'
        parts[path] = _worksheet_xml_for_log(log_rows)
        return
    sheet_ids = [int(s.get('sheetId','0')) for s in list(sheets or [])]
    sid = max(sheet_ids or [0]) + 1
    ids = [int((x.get('Id','rId0').replace('rId','') or '0')) for x in list(rels) if x.get('Id','').startswith('rId')]
    rid = 'rId' + str(max(ids or [0]) + 1)
    target = f'worksheets/sheet{sid}.xml'
    ET.SubElement(sheets, qn('sheet'), {'name':'Review Log','sheetId':str(sid),f'{{{NS_REL}}}id':rid})
    ET.SubElement(rels, f'{{{NS_PKG}}}Relationship', {'Id':rid,'Type':'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet','Target':target})
    parts['xl/workbook.xml'] = ET.tostring(wb, encoding='utf-8', xml_declaration=True)
    parts['xl/_rels/workbook.xml.rels'] = ET.tostring(rels, encoding='utf-8', xml_declaration=True)
    ct = ET.fromstring(parts['[Content_Types].xml'])
    if not any(x.get('PartName') == '/' + 'xl/' + target for x in list(ct)):
        ET.SubElement(ct, f'{{{NS_CT}}}Override', {'PartName':'/xl/' + target,'ContentType':'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'})
    parts['[Content_Types].xml'] = ET.tostring(ct, encoding='utf-8', xml_declaration=True)
    parts['xl/' + target] = _worksheet_xml_for_log(log_rows)


def export_workbook(master_bytes: bytes, rows: list[list], log_rows: list[dict], daily=False) -> bytes:
    with zipfile.ZipFile(io.BytesIO(master_bytes), 'r') as src:
        parts = {n: src.read(n) for n in src.namelist()}
    sheet_path = _sheet_path(zipfile.ZipFile(io.BytesIO(master_bytes)), 'Sheet1')
    root = ET.fromstring(parts[sheet_path])
    _append_rows_to_sheet(root, rows, clear_existing=daily)
    parts[sheet_path] = ET.tostring(root, encoding='utf-8', xml_declaration=True)
    _add_review_sheet(parts, log_rows)
    out = io.BytesIO()
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, content in parts.items(): z.writestr(name, content)
    return out.getvalue()
