"""Ek kütüphane gerektirmeyen basit .xlsx okuyucu (formüllerin son hesaplanan değerlerini okur)."""
import datetime
import re
import zipfile
import xml.etree.ElementTree as ET

_M = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
_R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'


def col2n(c):
    n = 0
    for ch in c:
        n = n * 26 + ord(ch) - 64
    return n


def excel_date(v):
    """Excel seri tarih / metin -> 'YYYY-MM-DD' (olmazsa None)."""
    if v is None or v == '':
        return None
    if isinstance(v, (int, float)):
        if 20000 < v < 80000:
            return (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(v))).isoformat()
        return None
    s = str(v).strip()
    # Nokta = Türkçe (gün.ay.yıl); eğik çizgi = Excel'e metin olarak girilmiş ABD biçimi (ay/gün/yıl)
    for fmt in ('%d.%m.%Y', '%Y-%m-%d', '%m/%d/%Y', '%d/%m/%Y', '%d.%m.%y'):
        try:
            return datetime.datetime.strptime(s[:10], fmt).date().isoformat()
        except ValueError:
            pass
    return None


class Workbook:
    def __init__(self, path):
        self.z = zipfile.ZipFile(path)
        wb = ET.fromstring(self.z.read('xl/workbook.xml'))
        rels = ET.fromstring(self.z.read('xl/_rels/workbook.xml.rels'))
        rmap = {r.get('Id'): r.get('Target') for r in rels}
        self.sheets = {}
        for s in wb.find(_M + 'sheets'):
            t = rmap[s.get(_R + 'id')].lstrip('/')
            if not t.startswith('xl/'):
                t = 'xl/' + t
            self.sheets[s.get('name')] = t
        self.ss = []
        if 'xl/sharedStrings.xml' in self.z.namelist():
            root = ET.fromstring(self.z.read('xl/sharedStrings.xml'))
            for si in root.findall(_M + 'si'):
                self.ss.append(''.join(t.text or '' for t in si.iter(_M + 't')))

    def has(self, name):
        return name in self.sheets

    def rows(self, name, min_row=1):
        """(satır_no, {sütun_no: değer}) üretir; boş hücreler atlanır."""
        if name not in self.sheets:
            return
        f = self.z.open(self.sheets[name])
        for _ev, el in ET.iterparse(f, events=('end',)):
            if el.tag != _M + 'row':
                continue
            r = int(el.get('r'))
            if r < min_row:
                el.clear()
                continue
            cells = {}
            for c in el.findall(_M + 'c'):
                col = col2n(re.match(r'[A-Z]+', c.get('r')).group())
                t = c.get('t')
                v = c.find(_M + 'v')
                val = None
                if t == 's' and v is not None:
                    val = self.ss[int(v.text)]
                elif t == 'inlineStr':
                    val = ''.join(x.text or '' for x in c.iter(_M + 't'))
                elif v is not None and v.text is not None:
                    val = v.text
                    if t not in ('str', 'e', 'b'):
                        try:
                            fv = float(val)
                            val = int(fv) if fv.is_integer() else fv
                        except ValueError:
                            pass
                    elif t == 'e':
                        val = None
                if isinstance(val, str):
                    val = val.strip()
                if val is not None and val != '':
                    cells[col] = val
            el.clear()
            if cells:
                yield r, cells
