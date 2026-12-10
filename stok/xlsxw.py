"""Ek kütüphane gerektirmeyen basit .xlsx yazıcı.

Özellikler: kalın başlık, sabit (dondurulmuş) ilk satır, otomatik filtre, sütun genişliği,
gerçek tarih / sayı hücreleri ve açılır liste (veri doğrulama).
"""
import datetime
import io
import re
import zipfile
from xml.sax.saxutils import escape

_BAD = re.compile('[\x00-\x08\x0b\x0c\x0e-\x1f]')
_ISO = re.compile(r'^\d{4}-\d{2}-\d{2}$')


def col_letter(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _x(s):
    return escape(_BAD.sub('', str(s)), {'"': '&quot;'})


def _serial(iso):
    d = datetime.date.fromisoformat(iso)
    return (d - datetime.date(1899, 12, 30)).days


def _sheet_xml(sh):
    headers = sh.get('headers') or []
    rows = sh.get('rows') or []
    date_cols = set(sh.get('date_cols') or [])
    widths = sh.get('widths') or []
    ncol = max([len(headers)] + [len(r) for r in rows[:2000]] + [1])
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
           'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">']
    if headers:
        out.append('<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" '
                   'state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>')
    out.append('<cols>')
    for i in range(ncol):
        w = widths[i] if i < len(widths) and widths[i] else None
        if w is None:
            sample = [headers[i] if i < len(headers) else ''] + [r[i] if i < len(r) else '' for r in rows[:300]]
            w = min(60, max(8, max(len(str(v)) if v is not None else 0 for v in sample) + 2))
        out.append('<col min="%d" max="%d" width="%s" customWidth="1"/>' % (i + 1, i + 1, w))
    out.append('</cols><sheetData>')
    rnum = 0
    if headers:
        rnum = 1
        out.append('<row r="1">' + ''.join(
            '<c r="%s1" t="inlineStr" s="1"><is><t xml:space="preserve">%s</t></is></c>' % (col_letter(i + 1), _x(h))
            for i, h in enumerate(headers)) + '</row>')
    for r in rows:
        rnum += 1
        cells = []
        for i, v in enumerate(r):
            if v is None or v == '':
                continue
            ref = '%s%d' % (col_letter(i + 1), rnum)
            if isinstance(v, bool):
                v = int(v)
            if isinstance(v, (int, float)):
                cells.append('<c r="%s"><v>%s</v></c>' % (ref, repr(float(v)) if isinstance(v, float) and not v.is_integer() else int(v)))
            elif i in date_cols and isinstance(v, str) and _ISO.match(v):
                cells.append('<c r="%s" s="2"><v>%d</v></c>' % (ref, _serial(v)))
            else:
                cells.append('<c r="%s" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % (ref, _x(v)))
        out.append('<row r="%d">%s</row>' % (rnum, ''.join(cells)))
    out.append('</sheetData>')
    if headers:
        out.append('<autoFilter ref="A1:%s%d"/>' % (col_letter(max(1, len(headers))), max(rnum, 2)))
    vals = sh.get('validations') or []
    if vals:
        out.append('<dataValidations count="%d">' % len(vals))
        for v in vals:
            out.append('<dataValidation type="list" allowBlank="1" showErrorMessage="%d" sqref="%s"><formula1>%s</formula1></dataValidation>'
                       % (1 if v.get('strict') else 0, v['sqref'], _x(v['formula'])))
        out.append('</dataValidations>')
    out.append('<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/></worksheet>')
    return ''.join(out)


STYLES = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
          '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>'
          '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>'
          '<fill><patternFill patternType="solid"><fgColor rgb="FF1F5FD1"/><bgColor indexed="64"/></patternFill></fill></fills>'
          '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
          '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
          '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
          '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
          '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'
          '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')


def write_xlsx(sheets):
    """sheets: [{name, headers, rows, date_cols, widths, validations:[{sqref, formula, strict}]}] -> bytes"""
    buf = io.BytesIO()
    z = zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED)
    n = len(sheets)
    names = []
    for s in sheets:
        nm = re.sub(r'[\[\]\*\?/\\:]', ' ', str(s.get('name') or 'Sayfa'))[:31] or 'Sayfa'
        while nm in names:
            nm = nm[:28] + str(len(names))
        names.append(nm)
    z.writestr('[Content_Types].xml',
               '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
               '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
               '<Default Extension="xml" ContentType="application/xml"/>'
               '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
               '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
               + ''.join('<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' % (i + 1) for i in range(n))
               + '</Types>')
    z.writestr('_rels/.rels',
               '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
               '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
    defined = ''.join('<definedName name="_xlnm._FilterDatabase" localSheetId="%d" hidden="1">\'%s\'!$A$1:$%s$%d</definedName>'
                      % (i, _x(names[i]).replace("'", "''"), col_letter(max(1, len(s.get('headers') or []))), max(2, len(s.get('rows') or []) + 1))
                      for i, s in enumerate(sheets) if s.get('headers'))
    z.writestr('xl/workbook.xml',
               '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
               'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
               + ''.join('<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (_x(nm), i + 1, i + 1) for i, nm in enumerate(names))
               + '</sheets>' + ('<definedNames>%s</definedNames>' % defined if defined else '') + '</workbook>')
    z.writestr('xl/_rels/workbook.xml.rels',
               '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
               + ''.join('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet%d.xml"/>' % (i + 1, i + 1) for i in range(n))
               + '<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' % (n + 1))
    z.writestr('xl/styles.xml', STYLES)
    for i, s in enumerate(sheets):
        z.writestr('xl/worksheets/sheet%d.xml' % (i + 1), _sheet_xml(s))
    z.close()
    return buf.getvalue()
