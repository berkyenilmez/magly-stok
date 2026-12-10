"""Excel dosyalarından tanımları (kalem, ürün ağacı, makine, fason firma) ve açılış stoğunu alır.

1) Kod listesi  : 'Yeni Microsoft Excel Çalışma Sayfası.xlsx' (12 haneli kodlar, Sayfa1)
2) MRP dosyası  : 'magly plan v28 GÜNCEL STOK.xlsx' (MRP BOM, KALEM KARTLARI, STOK, Fason ...)
"""
import datetime
import glob
import os
import re

from . import db
from .xlsx import Workbook, excel_date

DESKTOP = os.path.join(os.path.expanduser('~'), 'Desktop')


def default_paths():
    code_list = os.path.join(DESKTOP, 'Yeni Microsoft Excel Çalışma Sayfası.xlsx')
    mrp = os.path.join(DESKTOP, 'magly plan v28 GÜNCEL STOK.xlsx')
    if not os.path.exists(mrp):
        cands = sorted(glob.glob(os.path.join(DESKTOP, 'magly plan v*.xlsx')), key=os.path.getmtime)
        if cands:
            mrp = cands[-1]
    return code_list, mrp


def code(v):
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    return s or None


def text(v):
    if v is None:
        return None
    s = str(v).strip()
    return s or None


def num(v):
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(',', '.'))
    except (TypeError, ValueError):
        return None


def is_code(k):
    return bool(k) and bool(re.fullmatch(r'\d{9,13}', k))


def guess_group(k):
    return {'1': 'Mamul', '2': 'Yarımamul', '3': 'İMM'}.get(k[:1], 'Diğer')


TYPE_BY_PREFIX = {
    '201': 'Plastik Kapak', '202': 'Plastik Gövde', '203': 'Plastik Diğer', '204': 'Ultrasonikli',
    '205': 'Mıknatıslı', '206': 'Paketli', '207': 'Montajlı', '209': 'TEKERLEK',
    '301': 'Hammadde', '302': 'Yardımcı Malzeme', '303': 'Ambalaj',
}


def import_definitions(con, code_list_path, mrp_path, log=print):
    """Kalem, BOM, eş parça, makine ve fason firmalarını yükler. Stok hareketlerine dokunmaz."""
    rep, warn = {}, []
    items = {}

    # ---- 1) Kod listesi ----
    machines = {}
    if code_list_path and os.path.exists(code_list_path):
        wb = Workbook(code_list_path)
        sheet = 'Sayfa1' if wb.has('Sayfa1') else list(wb.sheets)[0]
        for _r, c in wb.rows(sheet, min_row=2):
            k = code(c.get(1))
            if not is_code(k):
                continue
            grp = text(c.get(4))
            name = text(c.get(21))
            if grp == 'Ekipman ve Makine':
                if (text(c.get(7)) or '').lower().startswith('makine') and name:
                    kind = ((text(c.get(10)) or '') + ' ' + name).upper()
                    proc = 'ENJ' if 'ENJ' in kind else 'SONIK' if ('ULT' in kind or 'SON' in kind) else None
                    if proc:
                        machines[name] = proc
                continue
            if grp not in ('Mamul', 'Yarımamul', 'İMM'):
                continue          # kalıp / ekipman stok kalemi değil
            items[k] = dict(code=k, name=name, name2=text(c.get(20)), grp=grp, type=text(c.get(7)),
                            sub=text(c.get(10)), unit=None)
        rep['Kod listesinden kalem'] = len(items)
    else:
        warn.append('Kod listesi dosyası bulunamadı: %s' % code_list_path)

    if not (mrp_path and os.path.exists(mrp_path)):
        warn.append('MRP dosyası bulunamadı: %s' % mrp_path)
        wb2 = None
    else:
        wb2 = Workbook(mrp_path)

    bom = {}
    partners = {}
    firms = []
    if wb2:
        # ---- 2) Kalem kartları (birim + eksik kalemler) ----
        for _r, c in wb2.rows('KALEM KARTLARI', min_row=2):
            k = code(c.get(1))
            if not is_code(k):
                continue
            it = items.get(k)
            if it is None:
                it = items[k] = dict(code=k, name=text(c.get(2)), name2=None, grp=text(c.get(3)) or guess_group(k),
                                     type=text(c.get(4)), sub=None, unit=None)
            it['unit'] = text(c.get(5)) or it.get('unit')
            if not it.get('name'):
                it['name'] = text(c.get(2))
        # ---- 3) Ürün ağacı (tek seviye bağlar) ----
        names = {}
        for _r, c in wb2.rows('MRP BOM', min_row=5):
            ch = code(c.get(3))
            if ch and c.get(4):
                names.setdefault(ch, text(c.get(4)))
            if num(c.get(13)) != 1:
                continue
            p = code(c.get(11))
            q = num(c.get(12))
            if is_code(p) and is_code(ch) and q:
                bom.setdefault((p, ch), q)
        for (p, ch) in list(bom):
            for k in (p, ch):
                if k not in items:
                    items[k] = dict(code=k, name=names.get(k) or k, name2=None, grp=guess_group(k),
                                    type=TYPE_BY_PREFIX.get(k[:3]), sub=None, unit=None)
                elif not items[k].get('name'):
                    items[k]['name'] = names.get(k)
        rep['Ürün ağacı bağı'] = len(bom)
        # ---- 4) Aynı kalıptan çıkan eş parça ----
        for _r, c in wb2.rows('ENJEKSİYON PLAN', min_row=5):
            a, b = code(c.get(3)), code(c.get(5))
            if is_code(a) and is_code(b) and a != b:
                partners[a] = b
        rep['Eş parça (kalıp) eşleşmesi'] = len(partners)
        # ---- 5) Makine / hat ----
        for _r, c in wb2.rows('ÜRETİM KAYIT', min_row=6):
            m = text(c.get(15))
            if m and m.upper() not in ('MAKİNE / HAT',) and re.match(r'^[A-ZÇĞİÖŞÜ]{2,5}_', m.upper()):
                mu = m.upper()
                if mu.startswith(('ENJ', 'ULT', 'SON')):
                    machines.setdefault(m, 'ENJ' if mu.startswith('ENJ') else 'SONIK')
        # ---- 6) Fason firmaları ----
        for _r, c in wb2.rows('FASON FİRMALARI', min_row=2):
            a = text(c.get(1))
            if a and a.upper() not in ('BAKİYE', 'TOPLAM'):
                firms.append((a, text(c.get(7))))

    # İsimsiz kalan kalemler
    for it in items.values():
        if not it.get('name'):
            it['name'] = it.get('name2') or it['code']
        if not it.get('unit'):
            it['unit'] = 'kg' if it['code'].startswith('301') else 'adet'
        if not it.get('type'):
            it['type'] = TYPE_BY_PREFIX.get(it['code'][:3])

    cur = con.cursor()
    cur.execute('BEGIN')
    try:
        for it in items.values():
            cur.execute(
                'INSERT INTO items(code, name, grp, type, sub, unit, home, partner, active) VALUES (?,?,?,?,?,?,?,?,1) '
                'ON CONFLICT(code) DO UPDATE SET name=excluded.name, grp=excluded.grp, type=excluded.type, '
                'sub=excluded.sub, unit=excluded.unit, partner=excluded.partner',
                (it['code'], it['name'], it['grp'], it['type'], it['sub'], it['unit'],
                 db.home_depot(it['code']), partners.get(it['code'])))
        if bom:
            cur.execute('DELETE FROM bom')
            cur.executemany('INSERT INTO bom(parent, child, qty) VALUES (?,?,?)',
                            [(p, ch, q) for (p, ch), q in bom.items()])
        for m, proc in machines.items():
            cur.execute('INSERT OR IGNORE INTO machines(code, process) VALUES (?,?)', (m, proc))
        for name, note in firms:
            cur.execute("INSERT OR IGNORE INTO firms(name, kind, note) VALUES (?, 'FASON', ?)", (name, note))
        con.commit()
    except Exception:
        con.rollback()
        raise
    rep['Toplam kalem'] = len(items)
    rep['Makine / hat'] = len(machines)
    rep['Fason firma'] = len(firms)
    return rep, warn


def import_fason_opening(con, mrp_path, user='Excel'):
    """Excel 'Fason Gidenler' − 'Fason Gelenler' farkını firma bazında AÇILIŞ (DEVIR) belgesi olarak yazar.
    Daha önce yazılmış fason açılış belgeleri silinip yeniden oluşturulur."""
    rep, warn = {}, []
    wb = Workbook(mrp_path)
    known = {r['code'] for r in con.execute('SELECT code FROM items')}
    net = {}
    disp = {}
    by_name = {}      # mıknatıssız fason (ör. AHŞAP TOP): ürün adı -> giden kod (aynı kod geri döner)
    for _r, c in wb.rows('Fason Gidenler', min_row=2):
        firm = text(c.get(24)) or text(c.get(9))
        k = code(c.get(18))
        q = num(c.get(25))
        if not is_code(k):
            k = code(c.get(14))
            q = num(c.get(11))
            if is_code(k) and text(c.get(8)):
                by_name[text(c.get(8)).upper()] = k
        if firm and is_code(k) and q:
            disp.setdefault(firm.upper(), firm)
            net[(firm.upper(), k)] = net.get((firm.upper(), k), 0) + q
    last = None
    for _r, c in wb.rows('Fason Gelenler', min_row=2):
        firm = text(c.get(17)) or text(c.get(9))
        k = code(c.get(14))
        if not is_code(k):
            k = by_name.get((text(c.get(8)) or '').upper())
        q = num(c.get(11))
        d = excel_date(c.get(4)) or excel_date(c.get(2))
        if d and (last is None or d > last):
            last = d
        if firm and is_code(k) and q:
            disp.setdefault(firm.upper(), firm)
            net[(firm.upper(), k)] = net.get((firm.upper(), k), 0) - q
    firm_total = {}
    for (fu, k), q in net.items():
        firm_total[fu] = firm_total.get(fu, 0) + q
    fason, neg, bad_firms = {}, 0, []
    for (fu, k), q in net.items():
        if fu in ('BAKİYE', 'BAKIYE') or k not in known:
            continue
        if firm_total.get(fu, 0) <= 0:
            if disp[fu] not in bad_firms:
                bad_firms.append(disp[fu])
            continue
        q = round(q)
        if q > 0:
            fason.setdefault(disp[fu], []).append((k, q))
        elif q < 0:
            neg += 1
    if neg:
        warn.append("Excel'de ürün bazında eksi bakiye çıkan %d satır (veri hatası) alınmadı." % neg)
    if bad_firms:
        warn.append("Toplam bakiyesi Excel'de eksi/sıfır çıkan firmalar alınmadı: %s" % ', '.join(sorted(bad_firms)))
    odate = datetime.date.today().isoformat()
    now = datetime.datetime.now().isoformat(timespec='seconds')
    cur = con.cursor()
    cur.execute('BEGIN')
    try:
        for r in cur.execute("SELECT id FROM docs WHERE type='DEVIR' AND subtype='Fason bakiye'").fetchall():
            cur.execute('DELETE FROM lines WHERE doc_id=?', (r['id'],))
            cur.execute('DELETE FROM docs WHERE id=?', (r['id'],))
        n = 0
        for firm, rows in sorted(fason.items()):
            r = cur.execute("SELECT id FROM firms WHERE name=? COLLATE NOCASE AND kind='FASON'", (firm,)).fetchone()
            if r:
                fid = r['id']
            else:
                cur.execute("INSERT INTO firms(name, kind) VALUES (?, 'FASON')", (firm,))
                fid = cur.lastrowid
            n += 1
            cur.execute('INSERT INTO docs(no, type, subtype, date, created_at, user, firm_id, note) VALUES (?,?,?,?,?,?,?,?)',
                        ('DVR-F%03d' % n, 'DEVIR', 'Fason bakiye', odate, now, user, fid,
                         "Excel Fason Gidenler − Gelenler farkından açılış bakiyesi. Fasoncuda sayıp kontrol edin."))
            did = cur.lastrowid
            cur.executemany("INSERT INTO lines(doc_id, code, qty, src, dst, role) VALUES (?,?,?,NULL,?,'ANA')",
                            [(did, k, q, 'F:%d' % fid) for k, q in rows])
        con.commit()
    except Exception:
        con.rollback()
        raise
    rep['Fason açılış (firma)'] = n
    rep['Fason açılış (satır)'] = sum(len(v) for v in fason.values())
    rep['Fason toplam bakiye (adet)'] = int(sum(q for v in fason.values() for _k, q in v))
    if last:
        rep["Excel'deki son fason dönüşü"] = last
    return rep, warn


# --------------------------------------------------------------------------- Sade tanım Excel'i (taslak)
TANIM_SHEETS = {
    'Kalemler': ['Kod', 'Kalem adı', 'Grup', 'Tür', 'Alt tür / renk', 'Birim', 'Ana depo', 'Eş parça kodu', 'Aktif'],
    'Ürün Ağacı': ['Üst kod', 'Üst kalem adı', 'Alt kod', 'Alt kalem adı', 'Miktar (1 üst için)'],
    'Makineler': ['Makine', 'Proses', 'Aktif'],
    'Firmalar': ['Firma', 'Tür', 'Telefon', 'Not', 'Aktif'],
}
TANIM_HELP = [
    ['Bu dosya MAGLY STOK programının tanım dosyasıdır. Ayarlar → "Tanım Excel\'ini yükle" ile geri yüklenir.'],
    ['Kalemler: her satır bir stok kodu. Kod 9-13 haneli rakam olmalı. Var olan kod güncellenir, yeni kod eklenir.'],
    ['   Grup: Mamul / Yarımamul / İMM.  Birim: adet / kg / m / lt.  Aktif: E veya H (H = listelerde görünmez).'],
    ['   Ana depo boş bırakılırsa koddan bulunur: KRN Karantina, HMD Hammadde, ENJ Enjeksiyon, FSN Fason, MNT Montaj, SPP Sonik/Paket, MMD Mamul.'],
    ['   Eş parça kodu: aynı kalıptan birlikte çıkan parça (kapak → gövde). Enjeksiyon girişinde otomatik önerilir.'],
    ['Ürün Ağacı: bir üst kalemi yapmak için hangi alt kalemden ne kadar gerektiği (1 adet üst için).'],
    ['   Bu sayfada en az bir satır varsa programdaki ürün ağacının TAMAMI bu sayfayla değiştirilir. Sayfayı boşaltırsanız ürün ağacına dokunulmaz.'],
    ['   Kalem adı sütunları yalnızca bilgi içindir, okunmaz.'],
    ['Makineler: Proses ENJ (enjeksiyon) veya SONIK (ultrasonik).'],
    ['Firmalar: Tür FASON / TEDARIKCI / MUSTERI.'],
    ['Silme yoktur: satırı silmek programdan silmez. Kullanılmayacak kaydın Aktif sütununa H yazın.'],
    ['Stok miktarları ve hareketler bu dosyada yoktur; onlar Sayım ekranından girilir.'],
]


def export_definitions(con):
    """Programdaki tanımları sade Excel sayfaları olarak döndürür (write_xlsx biçimi)."""
    names = {r['code']: r['name'] for r in con.execute('SELECT code, name FROM items')}
    items = [[r['code'], r['name'], r['grp'], r['type'], r['sub'], r['unit'], r['home'], r['partner'], 'E' if r['active'] else 'H']
             for r in con.execute('SELECT * FROM items ORDER BY code')]
    bom = [[r['parent'], names.get(r['parent']), r['child'], names.get(r['child']), r['qty']]
           for r in con.execute('SELECT * FROM bom ORDER BY parent, child')]
    mach = [[r['code'], r['process'], 'E' if r['active'] else 'H'] for r in con.execute('SELECT * FROM machines ORDER BY process, code')]
    firms = [[r['name'], r['kind'], r['phone'], r['note'], 'E' if r['active'] else 'H']
             for r in con.execute('SELECT * FROM firms ORDER BY kind, name')]
    depots = ','.join(r['code'] for r in con.execute('SELECT code FROM depots ORDER BY sort, code'))
    n = 5000
    return [
        {'name': 'Açıklama', 'headers': ['NASIL DOLDURULUR'], 'rows': TANIM_HELP, 'widths': [150]},
        {'name': 'Kalemler', 'headers': TANIM_SHEETS['Kalemler'], 'rows': items, 'widths': [16, 46, 12, 18, 16, 8, 10, 16, 7],
         'validations': [{'sqref': 'C2:C%d' % n, 'formula': '"Mamul,Yarımamul,İMM"'},
                         {'sqref': 'F2:F%d' % n, 'formula': '"adet,kg,m,lt"'},
                         {'sqref': 'G2:G%d' % n, 'formula': '"%s"' % depots, 'strict': True},
                         {'sqref': 'I2:I%d' % n, 'formula': '"E,H"', 'strict': True}]},
        {'name': 'Ürün Ağacı', 'headers': TANIM_SHEETS['Ürün Ağacı'], 'rows': bom, 'widths': [16, 40, 16, 40, 12]},
        {'name': 'Makineler', 'headers': TANIM_SHEETS['Makineler'], 'rows': mach, 'widths': [22, 10, 7],
         'validations': [{'sqref': 'B2:B500', 'formula': '"ENJ,SONIK"', 'strict': True},
                         {'sqref': 'C2:C500', 'formula': '"E,H"', 'strict': True}]},
        {'name': 'Firmalar', 'headers': TANIM_SHEETS['Firmalar'], 'rows': firms, 'widths': [30, 12, 16, 40, 7],
         'validations': [{'sqref': 'B2:B2000', 'formula': '"FASON,TEDARIKCI,MUSTERI"', 'strict': True},
                         {'sqref': 'E2:E2000', 'formula': '"E,H"', 'strict': True}]},
    ]


def _up(s):
    return (s or '').replace('i', 'İ').replace('ı', 'I').upper().strip()


def _active(v):
    return 0 if _up(text(v) or 'E') in ('H', 'HAYIR', '0', 'PASİF', 'PASIF', 'YOK') else 1


def _sheet_rows(wb, sheet, headers):
    """Başlık adına göre okur; sütun sırası değişse de çalışır."""
    out, cols = [], None
    for _r, c in wb.rows(sheet):
        if cols is None:
            lab = {_up(text(v)): k for k, v in c.items() if text(v)}
            cols = [lab.get(_up(h)) for h in headers]
            if cols[0] is None:
                raise ValueError("'%s' sayfasının ilk satırında '%s' başlığı yok." % (sheet, headers[0]))
            continue
        row = [c.get(k) if k else None for k in cols]
        if any(v not in (None, '') for v in row):
            out.append((_r, row))
    return out


def import_tanim(con, path):
    wb = Workbook(path)
    if not any(wb.has(s) for s in TANIM_SHEETS):
        raise ValueError("Bu dosyada 'Kalemler', 'Ürün Ağacı', 'Makineler' ya da 'Firmalar' sayfası yok. "
                         "Programdan indirilen tanım Excel'ini kullanın.")
    rep, warn, errs = {}, [], []
    depots = {r['code'] for r in con.execute('SELECT code FROM depots')}
    known = {r['code'] for r in con.execute('SELECT code FROM items')}
    items, bom, mach, firms = [], [], [], []
    if wb.has('Kalemler'):
        for r, v in _sheet_rows(wb, 'Kalemler', TANIM_SHEETS['Kalemler']):
            k = code(v[0])
            if not is_code(k):
                errs.append('Kalemler satır %d: kod hatalı (%s)' % (r, v[0]))
                continue
            name = text(v[1])
            if not name:
                errs.append('Kalemler satır %d: %s için kalem adı boş' % (r, k))
                continue
            home = _up(text(v[6])) or db.home_depot(k)
            if home not in depots:
                errs.append('Kalemler satır %d: depo kodu bilinmiyor (%s)' % (r, v[6]))
                continue
            p = code(v[7])
            items.append((k, name, text(v[2]) or guess_group(k), text(v[3]) or TYPE_BY_PREFIX.get(k[:3]), text(v[4]),
                          text(v[5]) or ('kg' if k.startswith('301') else 'adet'), home, p if is_code(p) else None, _active(v[8])))
        known |= {i[0] for i in items}
    if wb.has('Ürün Ağacı'):
        seen = set()
        for r, v in _sheet_rows(wb, 'Ürün Ağacı', TANIM_SHEETS['Ürün Ağacı']):
            p, ch, q = code(v[0]), code(v[2]), num(v[4])
            if not (p in known and ch in known):
                errs.append('Ürün Ağacı satır %d: kod listede yok (%s → %s)' % (r, v[0], v[2]))
                continue
            if not q or q <= 0 or p == ch:
                errs.append('Ürün Ağacı satır %d: miktar hatalı' % r)
                continue
            if (p, ch) in seen:
                warn.append('Ürün Ağacı satır %d: %s → %s iki kez yazılmış, ilki alındı' % (r, p, ch))
                continue
            seen.add((p, ch))
            bom.append((p, ch, q))
    if wb.has('Makineler'):
        for r, v in _sheet_rows(wb, 'Makineler', TANIM_SHEETS['Makineler']):
            m, pr = (text(v[0]) or '').upper(), _up(text(v[1]))
            if not m or pr not in ('ENJ', 'SONIK'):
                errs.append('Makineler satır %d: makine adı ya da proses (ENJ/SONIK) hatalı' % r)
                continue
            mach.append((m, pr, _active(v[2])))
    if wb.has('Firmalar'):
        for r, v in _sheet_rows(wb, 'Firmalar', TANIM_SHEETS['Firmalar']):
            n, kd = (text(v[0]) or '').upper(), _up(text(v[1])).replace('İ', 'I').replace('Ş', 'S').replace('Ç', 'C').replace('Ü', 'U')
            if not n or kd not in ('FASON', 'TEDARIKCI', 'MUSTERI'):
                errs.append('Firmalar satır %d: firma adı ya da tür (FASON/TEDARIKCI/MUSTERI) hatalı' % r)
                continue
            firms.append((n, kd, text(v[2]), text(v[3]), _active(v[4])))
    if errs:
        raise ValueError('Dosyada hata var, hiçbir şey değiştirilmedi:\n' + '\n'.join(errs[:30])
                         + ('\n… ve %d hata daha' % (len(errs) - 30) if len(errs) > 30 else ''))
    cur = con.cursor()
    cur.execute('BEGIN')
    try:
        for it in items:
            cur.execute('INSERT INTO items(code, name, grp, type, sub, unit, home, partner, active) VALUES (?,?,?,?,?,?,?,?,?) '
                        'ON CONFLICT(code) DO UPDATE SET name=excluded.name, grp=excluded.grp, type=excluded.type, sub=excluded.sub, '
                        'unit=excluded.unit, home=excluded.home, partner=excluded.partner, active=excluded.active', it)
        if bom:
            cur.execute('DELETE FROM bom')
            cur.executemany('INSERT INTO bom(parent, child, qty) VALUES (?,?,?)', bom)
        for m in mach:
            cur.execute('INSERT INTO machines(code, process, active) VALUES (?,?,?) '
                        'ON CONFLICT(code) DO UPDATE SET process=excluded.process, active=excluded.active', m)
        for f in firms:
            cur.execute('INSERT INTO firms(name, kind, phone, note, active) VALUES (?,?,?,?,?) '
                        'ON CONFLICT(name, kind) DO UPDATE SET phone=excluded.phone, note=excluded.note, active=excluded.active', f)
        con.commit()
    except Exception:
        con.rollback()
        raise
    rep['Kalem (eklenen + güncellenen)'] = len(items)
    rep['Ürün ağacı bağı'] = len(bom) if bom else 'değiştirilmedi'
    rep['Makine'] = len(mach)
    rep['Firma'] = len(firms)
    return rep, warn
