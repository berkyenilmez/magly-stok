"""MAGLY STOK – web sunucusu (yalnızca Python standart kütüphanesi)."""
import datetime
import json
import mimetypes
import os
import re
import socket
import sys
import threading
import traceback
import webbrowser
from collections import defaultdict
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse, quote, unquote

from . import db, importer
from .xlsx import Workbook
from .xlsxw import write_xlsx

WEB = os.path.join(db.BASE, 'web')


class ApiError(Exception):
    def __init__(self, msg, status=400):
        super().__init__(msg)
        self.status = status


def tr_upper(s):
    if s is None:
        return ''
    return str(s).replace('i', 'İ').replace('ı', 'I').upper()


def open_db():
    con = db.connect()
    con.create_function('TRU', 1, tr_upper)
    return con


def now_iso():
    return datetime.datetime.now().isoformat(timespec='seconds')


def today():
    return datetime.date.today().isoformat()


def local_ips():
    ips = set()
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(('10.255.255.255', 1))       # paket gönderilmez, yalnızca yerel adresi öğrenmek için
        ips.add(s.getsockname()[0])
        s.close()
    except OSError:
        pass
    try:
        for ip in socket.gethostbyname_ex(socket.gethostname())[2]:
            if not ip.startswith('127.'):
                ips.add(ip)
    except OSError:
        pass
    return sorted(ips)


# --------------------------------------------------------------------------- yardımcılar
def depot_codes(con):
    return {r['code'] for r in con.execute('SELECT code FROM depots')}


def firm_ids(con):
    return {r['id'] for r in con.execute('SELECT id FROM firms')}


def valid_loc(con, loc, depots, firms):
    if loc in (None, ''):
        return True
    if loc in depots:
        return True
    if isinstance(loc, str) and loc.startswith('F:'):
        try:
            return int(loc[2:]) in firms
        except ValueError:
            return False
    return False


def stock_map(con, codes=None):
    """{(loc, code): qty} iptal edilmemiş belgelerden."""
    q = ("SELECT loc, code, SUM(q) AS qty FROM ("
         " SELECT l.dst AS loc, l.code, l.qty AS q FROM lines l JOIN docs d ON d.id=l.doc_id WHERE d.status='OK' AND l.dst IS NOT NULL"
         " UNION ALL"
         " SELECT l.src AS loc, l.code, -l.qty AS q FROM lines l JOIN docs d ON d.id=l.doc_id WHERE d.status='OK' AND l.src IS NOT NULL"
         ") GROUP BY loc, code")
    out = {}
    for r in con.execute(q):
        if codes is not None and r['code'] not in codes:
            continue
        if abs(r['qty']) > 1e-9:
            out[(r['loc'], r['code'])] = r['qty']
    return out


def next_no(con, prefix):
    r = con.execute("SELECT no FROM docs WHERE no LIKE ? ORDER BY id DESC LIMIT 1", (prefix + '-%',)).fetchone()
    n = 0
    if r:
        try:
            n = int(r['no'].split('-')[-1])
        except ValueError:
            n = con.execute("SELECT COUNT(*) FROM docs WHERE no LIKE ?", (prefix + '-%',)).fetchone()[0]
    # tam sıfırlamadan sonra eski kâğıt formlarla aynı numara tekrar verilmesin
    try:
        n = max(n, int(db.setting(con, 'seq_' + prefix, 0) or 0))
    except ValueError:
        pass
    while True:
        n += 1
        no = '%s-%06d' % (prefix, n)
        if not con.execute('SELECT 1 FROM docs WHERE no=?', (no,)).fetchone():
            return no


def ensure_party(con, name, kind):
    name = (name or '').strip()
    if not name:
        return
    if not con.execute('SELECT 1 FROM firms WHERE name=? COLLATE NOCASE AND kind=?', (name, kind)).fetchone():
        con.execute('INSERT INTO firms(name, kind) VALUES (?,?)', (name, kind))


def check_admin(con, pw):
    if str(pw or '') != str(db.setting(con, 'admin_pw', '1234')):
        raise ApiError('Yönetici şifresi yanlış.', 403)


def fnum(v, field='Miktar'):
    try:
        f = float(str(v).replace(',', '.')) if not isinstance(v, (int, float)) else float(v)
    except (TypeError, ValueError):
        raise ApiError('%s sayı olmalı: %r' % (field, v))
    return f


# --------------------------------------------------------------------------- API: okuma
def api_boot(con, qs):
    items = [[r['code'], r['name'], r['grp'], r['type'], r['sub'], r['unit'], r['home'], r['partner']]
             for r in con.execute('SELECT * FROM items WHERE active=1 ORDER BY code')]
    bom = defaultdict(list)
    for r in con.execute('SELECT parent, child, qty FROM bom ORDER BY parent, child'):
        bom[r['parent']].append([r['child'], r['qty']])
    return {
        'items': items,
        'bom': bom,
        'depots': [dict(r) for r in con.execute('SELECT * FROM depots ORDER BY sort, code')],
        'firms': [dict(r) for r in con.execute('SELECT * FROM firms ORDER BY kind, name')],
        'users': [dict(r) for r in con.execute('SELECT * FROM users ORDER BY name')],
        'machines': [dict(r) for r in con.execute('SELECT * FROM machines ORDER BY process, code')],
        'doc_types': {k: v[1] for k, v in db.DOC_TYPES.items()},
        'today': today(),
        'ips': local_ips(),
        'port': SERVER_PORT,
        'opening_date': db.setting(con, 'opening_date', ''),
        'has_docs': bool(con.execute('SELECT 1 FROM docs LIMIT 1').fetchone()),
    }


def api_stock(con, qs):
    return {'rows': [[loc, code, round(q, 4)] for (loc, code), q in stock_map(con).items()]}


def _doc_rows(con, where, args, limit):
    sql = ("SELECT d.*, f.name AS firm FROM docs d LEFT JOIN firms f ON f.id=d.firm_id"
           + (' WHERE ' + ' AND '.join(where) if where else '') + ' ORDER BY d.date DESC, d.id DESC LIMIT ?')
    docs = [dict(r) for r in con.execute(sql, args + [limit])]
    if not docs:
        return docs
    ids = [d['id'] for d in docs]
    lines = defaultdict(list)
    for i in range(0, len(ids), 500):
        chunk = ids[i:i + 500]
        for r in con.execute('SELECT l.*, i.name, i.unit FROM lines l LEFT JOIN items i ON i.code=l.code WHERE l.doc_id IN (%s) ORDER BY l.id'
                             % ','.join('?' * len(chunk)), chunk):
            lines[r['doc_id']].append(dict(r))
    for d in docs:
        d['lines'] = lines[d['id']]
    return docs


def api_docs(con, qs):
    g = lambda k: (qs.get(k) or [''])[0].strip()  # noqa: E731
    where, args = [], []
    if g('type'):
        where.append('d.type IN (%s)' % ','.join('?' * len(g('type').split(','))))
        args += g('type').split(',')
    if g('from'):
        where.append('d.date >= ?'); args.append(g('from'))
    if g('to'):
        where.append('d.date <= ?'); args.append(g('to'))
    if g('user'):
        where.append('d.user = ?'); args.append(g('user'))
    if g('firm'):
        where.append('d.firm_id = ?'); args.append(int(g('firm')))
    if g('status'):
        where.append('d.status = ?'); args.append(g('status'))
    if g('code'):
        where.append('EXISTS (SELECT 1 FROM lines l WHERE l.doc_id=d.id AND l.code=?)'); args.append(g('code'))
    if g('loc'):
        where.append('EXISTS (SELECT 1 FROM lines l WHERE l.doc_id=d.id AND (l.src=? OR l.dst=?))'); args += [g('loc'), g('loc')]
    if g('q'):
        t = '%' + tr_upper(g('q')) + '%'
        where.append("(TRU(d.no) LIKE ? OR TRU(d.ref) LIKE ? OR TRU(d.party) LIKE ? OR TRU(d.note) LIKE ? OR TRU(d.user) LIKE ?"
                     " OR TRU(f.name) LIKE ? OR TRU(d.operator) LIKE ? OR TRU(d.machine) LIKE ?"
                     " OR EXISTS (SELECT 1 FROM lines l JOIN items i ON i.code=l.code WHERE l.doc_id=d.id AND (l.code LIKE ? OR TRU(i.name) LIKE ?)))")
        args += [t] * 8 + ['%' + g('q') + '%', t]
    limit = min(int(g('limit') or 300), 3000)
    return {'docs': _doc_rows(con, where, args, limit)}


def api_doc(con, qs):
    i = int((qs.get('id') or ['0'])[0])
    rows = _doc_rows(con, ['d.id = ?'], [i], 1)
    if not rows:
        raise ApiError('Belge bulunamadı', 404)
    return rows[0]


def api_item(con, qs):
    code = (qs.get('code') or [''])[0]
    it = con.execute('SELECT * FROM items WHERE code=?', (code,)).fetchone()
    if not it:
        raise ApiError('Kalem bulunamadı', 404)
    stock = {loc: q for (loc, c), q in stock_map(con, {code}).items()}
    moves = [dict(r) for r in con.execute(
        "SELECT l.*, d.no, d.type, d.subtype, d.date, d.created_at, d.user, d.status, d.party, d.ref, d.machine, d.operator,"
        " f.name AS firm FROM lines l JOIN docs d ON d.id=l.doc_id LEFT JOIN firms f ON f.id=d.firm_id"
        " WHERE l.code=? ORDER BY d.date DESC, d.id DESC, l.id DESC LIMIT 500", (code,))]
    used_in = [dict(r) for r in con.execute(
        'SELECT b.parent AS code, b.qty, i.name FROM bom b LEFT JOIN items i ON i.code=b.parent WHERE b.child=? ORDER BY b.parent', (code,))]
    children = [dict(r) for r in con.execute(
        'SELECT b.child AS code, b.qty, i.name, i.unit FROM bom b LEFT JOIN items i ON i.code=b.child WHERE b.parent=? ORDER BY b.child', (code,))]
    return {'item': dict(it), 'stock': stock, 'moves': moves, 'used_in': used_in, 'children': children}


# Fason açılış/sıfırlama belgelerinin alt türleri
FASON_RESET = 'Fason sıfırlama'
DEPOT_RESET = 'Depo sıfırlama'
FASON_OPEN = 'Fason açılış'
FASON_OPEN_UNDATED = 'Fason açılış – tarihsiz'
UNDATED_SUBS = ('Fason bakiye', FASON_OPEN_UNDATED)   # gerçek gönderim tarihi bilinmeyen bakiye


def fason_status(con):
    """Firma × kod: giden, gelen, fire, bakiye, en eski açık gönderi (FIFO) ve form durumları.
    'Fason sıfırlama' belgesi o firma/kod için sayaçları sıfırlar: takip o andan itibaren baştan başlar."""
    firms = {r['id']: dict(r) for r in con.execute("SELECT * FROM firms")}
    ev = defaultdict(list)   # (fid, code) -> [(kind, row)]
    q = ("SELECT l.code, l.qty, l.src, l.dst, l.role, d.id AS doc_id, d.no, d.ref, d.date, d.type, d.subtype, d.created_at, d.user"
         " FROM lines l JOIN docs d ON d.id=l.doc_id WHERE d.status='OK' AND (l.src LIKE 'F:%' OR l.dst LIKE 'F:%')"
         " ORDER BY d.date, d.id, l.id")
    for r in con.execute(q).fetchall():
        if r['dst'] and r['dst'].startswith('F:'):
            ev[(int(r['dst'][2:]), r['code'])].append(('IN', r))
        if r['src'] and r['src'].startswith('F:'):
            ev[(int(r['src'][2:]), r['code'])].append(('OUT', r))
    names = {r['code']: r['name'] for r in con.execute('SELECT code, name FROM items')}
    last_reset = {r['firm_id']: r['id'] for r in con.execute(
        "SELECT firm_id, MAX(id) AS id FROM docs WHERE type='DEVIR' AND subtype=? AND status='OK' GROUP BY firm_id", (FASON_RESET,))}
    res = {}
    forms = {}
    tday = datetime.date.today()
    for (fid, code), events in ev.items():
        # firmada sıfırlama yapıldıysa, ondan önce girilmiş (id'si küçük) her şey yok sayılır
        cut = last_reset.get(fid)
        if cut:
            events = [(k, r) for k, r in events if r['doc_id'] > cut]
        # tarihi bilinmeyen açılış bakiyesi en eski maldır: gelenler önce ondan düşülür
        events.sort(key=lambda e: 0 if e[0] == 'IN' and e[1]['type'] == 'DEVIR' and e[1]['subtype'] in UNDATED_SUBS else 1)
        queue = []
        sent = recv = fire = 0.0
        last_sent = last_recv = None
        for kind, r in events:
            if kind == 'IN':
                sent += r['qty']
                last_sent = r['date']
                undated = r['type'] == 'DEVIR' and r['subtype'] in UNDATED_SUBS
                queue.append([r['date'], r['qty'], r['doc_id'], undated])
                f = forms.setdefault(r['doc_id'], dict(doc_id=r['doc_id'], no=r['no'], ref=r['ref'], date=None if undated else r['date'],
                                                        type=r['type'], subtype=r['subtype'], firm_id=fid, sent=0.0, open=0.0, user=r['user']))
                f['sent'] += r['qty']
            else:
                if r['type'] in ('FSN_FIRE', 'SAYIM', 'DEVIR') or r['role'] == 'FIRE':
                    fire += r['qty']
                else:
                    recv += r['qty']
                    last_recv = r['date']
                left = r['qty']
                while left > 1e-9 and queue:
                    take = min(left, queue[0][1])
                    queue[0][1] -= take
                    left -= take
                    if queue[0][1] <= 1e-9:
                        queue.pop(0)
        for d, rem, did, _u in queue:
            forms[did]['open'] += rem
        bal = sent - recv - fire
        if abs(sent) < 1e-9 and abs(recv) < 1e-9 and abs(fire) < 1e-9:
            continue
        dated = [x for x in queue if not x[3] and x[1] > 1e-9]
        undated_q = sum(x[1] for x in queue if x[3])
        oldest = min(x[0] for x in dated) if dated else None
        days = (tday - datetime.date.fromisoformat(oldest)).days if oldest else None
        f = res.setdefault(fid, dict(id=fid, name=firms.get(fid, {}).get('name', '?'), active=firms.get(fid, {}).get('active', 1),
                                     sent=0.0, recv=0.0, fire=0.0, bal=0.0, undated=0.0, oldest_days=None, rows=[], forms=[]))
        f['sent'] += sent
        f['recv'] += recv
        f['fire'] += fire
        f['bal'] += bal
        f['undated'] += undated_q
        if days is not None and (f['oldest_days'] is None or days > f['oldest_days']):
            f['oldest_days'] = days
        f['rows'].append(dict(code=code, name=names.get(code, code), sent=sent, recv=recv, fire=fire, bal=bal, undated=undated_q,
                              oldest=oldest, oldest_days=days, last_sent=last_sent, last_recv=last_recv))
    for fm in forms.values():
        if fm['firm_id'] in res:
            fm['status'] = 'KAPANDI' if fm['open'] <= 1e-6 else ('AÇIK' if fm['open'] >= fm['sent'] - 1e-6 else 'KISMİ')
            fm['days'] = (tday - datetime.date.fromisoformat(fm['date'])).days if fm['date'] else None
            res[fm['firm_id']]['forms'].append(fm)
    for f in res.values():
        f['rows'].sort(key=lambda x: (-x['bal'], x['code']))
        f['forms'].sort(key=lambda x: (x['status'] == 'KAPANDI', x['date'] or ''))
    return sorted(res.values(), key=lambda x: -x['bal'])


def api_fason(con, qs):
    return {'firms': fason_status(con)}


def api_home(con, qs):
    t = today()
    by_type = {r['type']: r['n'] for r in con.execute(
        "SELECT type, COUNT(*) AS n FROM docs WHERE date=? AND status='OK' GROUP BY type", (t,))}
    recent = _doc_rows(con, [], [], 12)
    st = stock_map(con)
    neg = sum(1 for (loc, c), q in st.items() if q < -1e-6 and not loc.startswith('F:'))
    fas = sum(q for (loc, c), q in st.items() if loc.startswith('F:'))
    return {'today': t, 'by_type': by_type, 'recent': recent, 'negatives': neg, 'fason_total': fas, 'live': dict(LIVE)}


# --------------------------------------------------------------------------- API: yazma
def api_save_doc(con, body):
    typ = body.get('type')
    if typ not in db.DOC_TYPES:
        raise ApiError('Geçersiz işlem türü')
    if typ == 'DEVIR':
        check_admin(con, body.get('pw'))
    user = (body.get('user') or '').strip()
    if not user:
        raise ApiError('Önce kullanıcı seçin (sağ üstte isminiz).')
    date = (body.get('date') or today())[:10]
    try:
        datetime.date.fromisoformat(date)
    except ValueError:
        raise ApiError('Tarih hatalı')
    depots = depot_codes(con)
    firms = firm_ids(con)
    known = {r['code'] for r in con.execute('SELECT code FROM items')}
    firm_id = body.get('firm_id') or None
    if firm_id is not None:
        firm_id = int(firm_id)
        if firm_id not in firms:
            raise ApiError('Firma bulunamadı')
    if typ in ('FSN_GIDEN', 'FSN_GELEN', 'FSN_FIRE') and not firm_id:
        raise ApiError('Fason firması seçin')

    lines = []
    if typ == 'SAYIM':
        lines = sayim_lines(con, body, depots, known)
        if not lines:
            raise ApiError('Sayımda sistemden farklı miktar yok – kaydedilecek fark bulunmadı.')
    else:
        for ln in body.get('lines') or []:
            code = str(ln.get('code') or '').strip()
            if not code:
                continue
            if code not in known:
                raise ApiError('Kod listede yok: %s' % code)
            qty = fnum(ln.get('qty'))
            fire = fnum(ln.get('fire') or 0, 'Fire')
            if qty < 0 or fire < 0:
                raise ApiError('Miktar eksi olamaz (%s)' % code)
            if qty == 0 and fire == 0:
                continue
            src = ln.get('src') or None
            dst = ln.get('dst') or None
            if not (valid_loc(con, src, depots, firms) and valid_loc(con, dst, depots, firms)):
                raise ApiError('Depo / konum hatalı (%s)' % code)
            if src and dst and src == dst:
                raise ApiError('Aynı depodan aynı depoya transfer olmaz (%s)' % code)
            if not src and not dst and qty:
                raise ApiError('Nereden / nereye bilgisi eksik (%s)' % code)
            lines.append((code, qty, src, dst, ln.get('role') or 'ANA', fire, (ln.get('note') or '').strip() or None))
    if not lines:
        raise ApiError('En az bir satıra miktar yazın.')

    party = (body.get('party') or '').strip() or None
    if typ == 'GIRIS' and party and (body.get('subtype') or '').startswith('Satın'):
        ensure_party(con, party, 'TEDARIKCI')
    if typ == 'CIKIS' and party and (body.get('subtype') or '').startswith('Satış'):
        ensure_party(con, party, 'MUSTERI')

    prefix = db.DOC_TYPES[typ][0]
    no = next_no(con, prefix)
    ref = (body.get('ref') or '').strip() or None
    if typ == 'FSN_GIDEN' and not ref:
        ref = no
    cur = con.cursor()
    cur.execute('INSERT INTO docs(no, type, subtype, date, created_at, user, firm_id, party, ref, machine, shift, operator, note)'
                ' VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)',
                (no, typ, (body.get('subtype') or '').strip() or None, date, now_iso(), user, firm_id, party, ref,
                 (body.get('machine') or '').strip() or None, (body.get('shift') or '').strip() or None,
                 (body.get('operator') or '').strip() or None, (body.get('note') or '').strip() or None))
    did = cur.lastrowid
    cur.executemany('INSERT INTO lines(doc_id, code, qty, src, dst, role, fire, note) VALUES (?,?,?,?,?,?,?,?)',
                    [(did,) + ln for ln in lines])
    if user:
        con.execute('INSERT OR IGNORE INTO users(name) VALUES (?)', (user,))
    con.commit()
    # kayıttan sonra eksiye düşen yerler
    touched = {(ln[2], ln[0]) for ln in lines if ln[2]}
    st = stock_map(con, {ln[0] for ln in lines})
    neg = [dict(loc=loc, code=c, qty=st.get((loc, c), 0)) for loc, c in touched if st.get((loc, c), 0) < -1e-6]
    return {'id': did, 'no': no, 'negatives': neg}


def sayim_lines(con, body, depots, known):
    depot = body.get('depot')
    if depot not in depots and not (isinstance(depot, str) and depot.startswith('F:') and valid_loc(con, depot, depots, firm_ids(con))):
        raise ApiError('Sayım için depo seçin')
    counts = {}
    for r in body.get('counts') or []:
        code = str(r.get('code') or '').strip()
        if not code or r.get('counted') in (None, ''):
            continue
        if code not in known:
            raise ApiError('Kod listede yok: %s' % code)
        c = fnum(r.get('counted'), 'Sayılan')
        if c < 0:
            raise ApiError('Sayılan miktar eksi olamaz (%s)' % code)
        counts[code] = c
    st = stock_map(con)
    sys_q = {c: q for (loc, c), q in st.items() if loc == depot}
    if body.get('zero_others'):
        for c, q in sys_q.items():
            if c not in counts:
                counts[c] = 0.0
    out = []
    for code, c in counts.items():
        s = sys_q.get(code, 0.0)
        diff = round(c - s, 6)
        if abs(diff) < 1e-9:
            continue
        note = 'Sistem %s → sayılan %s' % (_n(s), _n(c))
        if diff > 0:
            out.append((code, diff, None, depot, 'ANA', 0, note))
        else:
            out.append((code, -diff, depot, None, 'ANA', 0, note))
    return out


def _n(x):
    return ('%.3f' % x).rstrip('0').rstrip('.')


def api_cancel(con, body):
    did = int(body.get('id') or 0)
    user = (body.get('user') or '').strip()
    d = con.execute('SELECT * FROM docs WHERE id=?', (did,)).fetchone()
    if not d:
        raise ApiError('Belge bulunamadı', 404)
    if d['status'] != 'OK':
        raise ApiError('Belge zaten iptal edilmiş')
    if not user:
        raise ApiError('Önce kullanıcı seçin')
    own_today = d['user'] == user and (d['created_at'] or '')[:10] == today()
    if not own_today:
        check_admin(con, body.get('pw'))
    reason = (body.get('reason') or '').strip()
    if not reason:
        raise ApiError('İptal nedeni yazın')
    con.execute("UPDATE docs SET status='IPTAL', cancel_by=?, cancel_at=?, cancel_reason=? WHERE id=?",
                (user, now_iso(), reason, did))
    con.commit()
    return {'ok': True}


def api_firm(con, body):
    name = (body.get('name') or '').strip()
    kind = body.get('kind') or 'FASON'
    if kind not in ('FASON', 'TEDARIKCI', 'MUSTERI'):
        raise ApiError('Firma türü hatalı')
    if body.get('id'):
        check_admin(con, body.get('pw'))
        con.execute('UPDATE firms SET name=?, phone=?, note=?, active=? WHERE id=?',
                    (name, body.get('phone'), body.get('note'), 1 if body.get('active', 1) else 0, int(body['id'])))
    else:
        if not name:
            raise ApiError('Firma adı yazın')
        if con.execute('SELECT 1 FROM firms WHERE name=? COLLATE NOCASE AND kind=?', (name, kind)).fetchone():
            raise ApiError('Bu firma zaten var')
        con.execute('INSERT INTO firms(name, kind, phone, note) VALUES (?,?,?,?)', (name, kind, body.get('phone'), body.get('note')))
    con.commit()
    return {'ok': True}


def api_user(con, body):
    name = (body.get('name') or '').strip().upper()
    if not name:
        raise ApiError('İsim yazın')
    if body.get('delete'):
        check_admin(con, body.get('pw'))
        con.execute('UPDATE users SET active=0 WHERE name=?', (name,))
    else:
        con.execute('INSERT INTO users(name) VALUES (?) ON CONFLICT(name) DO UPDATE SET active=1', (name,))
    con.commit()
    return {'ok': True, 'name': name}


def api_machine(con, body):
    check_admin(con, body.get('pw'))
    code = (body.get('code') or '').strip()
    if not code:
        raise ApiError('Makine adı yazın')
    proc = body.get('process') or 'ENJ'
    con.execute('INSERT INTO machines(code, process, active) VALUES (?,?,?) ON CONFLICT(code) DO UPDATE SET process=excluded.process, active=excluded.active',
                (code, proc, 1 if body.get('active', 1) else 0))
    con.commit()
    return {'ok': True}


def api_depot(con, body):
    check_admin(con, body.get('pw'))
    code = (body.get('code') or '').strip().upper()
    if not code or len(code) > 6 or ':' in code:
        raise ApiError('Depo kodu 1-6 harf olmalı')
    con.execute('INSERT INTO depots(code, name, sort, active) VALUES (?,?,?,?) ON CONFLICT(code) DO UPDATE SET name=excluded.name, sort=excluded.sort, active=excluded.active',
                (code, (body.get('name') or code).strip(), int(body.get('sort') or 99), 1 if body.get('active', 1) else 0))
    con.commit()
    return {'ok': True}


def api_item_save(con, body):
    check_admin(con, body.get('pw'))
    code = (body.get('code') or '').strip()
    if not code.isdigit():
        raise ApiError('Kod yalnız rakam olmalı')
    name = (body.get('name') or '').strip()
    if not name:
        raise ApiError('Kalem adı yazın')
    home = body.get('home') or db.home_depot(code)
    con.execute('INSERT INTO items(code, name, grp, type, unit, home, active) VALUES (?,?,?,?,?,?,1) '
                'ON CONFLICT(code) DO UPDATE SET name=excluded.name, unit=excluded.unit, home=excluded.home, active=1',
                (code, name, importer.guess_group(code), importer.TYPE_BY_PREFIX.get(code[:3]), body.get('unit') or 'adet', home))
    con.commit()
    return {'ok': True}


def api_admin_check(con, body):
    check_admin(con, body.get('pw'))
    return {'ok': True}


def api_password(con, body):
    check_admin(con, body.get('pw'))
    new = str(body.get('new') or '').strip()
    if len(new) < 4:
        raise ApiError('Yeni şifre en az 4 karakter olmalı')
    con.execute("INSERT OR REPLACE INTO settings(key, value) VALUES ('admin_pw', ?)", (new,))
    con.commit()
    return {'ok': True}


def api_import(con, body):
    check_admin(con, body.get('pw'))
    cl = body.get('code_list') or importer.default_paths()[0]
    mrp = body.get('mrp') or importer.default_paths()[1]
    db.backup_now('excel_oncesi')
    rep, warn = importer.import_definitions(con, cl, mrp)
    if body.get('fason') and mrp and os.path.exists(mrp):
        r2, w2 = importer.import_fason_opening(con, mrp, user=body.get('user') or 'Excel')
        rep.update(r2)
        warn += w2
    return {'report': rep, 'warnings': warn}


# --------------------------------------------------------------------------- Sıfırlama ve fason açılış
def _zero_docs(con, locs, subtype, user, note):
    """Verilen konumlardaki bütün bakiyeyi 0'a getiren düzeltme belgeleri yazar (geçmiş silinmez)."""
    st = stock_map(con)
    per = defaultdict(list)
    for (loc, c), q in st.items():
        if loc in locs and abs(q) > 1e-9:
            per[loc].append((c, q))
    out = []
    for loc in sorted(per):
        fid = int(loc[2:]) if loc.startswith('F:') else None
        no = next_no(con, 'DVR')
        cur = con.execute('INSERT INTO docs(no, type, subtype, date, created_at, user, firm_id, note) VALUES (?,?,?,?,?,?,?,?)',
                          (no, 'DEVIR', subtype, today(), now_iso(), user, fid, note))
        did = cur.lastrowid
        con.executemany('INSERT INTO lines(doc_id, code, qty, src, dst, role, note) VALUES (?,?,?,?,?,?,?)',
                        [(did, c, abs(q), loc if q > 0 else None, None if q > 0 else loc, 'ANA', 'Önceki bakiye %s → 0' % _n(q))
                         for c, q in sorted(per[loc])])
        out.append((loc, no, sum(q for _c, q in per[loc]), len(per[loc])))
    return out


def api_reset(con, body):
    """scope: 'fason' | 'depo' → bakiyeler düzeltme belgesiyle 0'lanır (geçmiş kalır).
       scope: 'hepsi' → bütün hareket kayıtları silinir (tanımlar kalır). Her durumda önce yedek alınır."""
    check_admin(con, body.get('pw'))
    if tr_upper((body.get('confirm') or '').strip()).replace('İ', 'I') != 'SIFIRLA':
        raise ApiError("Onay için kutuya SIFIRLA yazın.")
    user = (body.get('user') or '').strip() or 'YÖNETİCİ'
    scope = body.get('scope')
    if scope not in ('fason', 'depo', 'hepsi'):
        raise ApiError('Sıfırlama türü hatalı')
    try:
        backup = db.backup_now('sifirlama_oncesi_' + scope)
    except Exception as e:  # noqa: BLE001
        raise ApiError('Yedek alınamadı (%s). Güvenlik için sıfırlama yapılmadı.' % e)
    if not backup:
        raise ApiError('Yedek alınamadı. Güvenlik için sıfırlama yapılmadı.')
    # sıfırlamadan önceki bütün kayıtların Excel'i arşivde kalsın
    try:
        db._mkdir(LIVE_ARCHIVE)
        with open(os.path.join(LIVE_ARCHIVE, 'Kayitlar_%s_%s_sifirlama_oncesi.xlsx'
                               % (today(), datetime.datetime.now().strftime('%H%M%S'))), 'wb') as f:
            f.write(build_all_xlsx(con))
    except Exception:  # noqa: BLE001
        pass
    rep = {'Yedek': os.path.basename(backup) if backup else '-'}
    if scope == 'hepsi':
        # numaralar kaldığı yerden devam etsin (eski kâğıt formlarla karışmasın)
        top = {}
        for r in con.execute('SELECT no FROM docs'):
            pre, _, num = (r['no'] or '').rpartition('-')
            if pre and num.isdigit():
                top[pre] = max(top.get(pre, 0), int(num))
        for pre, n in top.items():
            old = int(db.setting(con, 'seq_' + pre, 0) or 0)
            con.execute("INSERT OR REPLACE INTO settings(key, value) VALUES (?, ?)", ('seq_' + pre, str(max(old, n))))
        nd = con.execute('SELECT COUNT(*) FROM docs').fetchone()[0]
        con.execute('DELETE FROM lines')
        con.execute('DELETE FROM docs')
        con.execute("INSERT OR REPLACE INTO settings(key, value) VALUES ('reset_at', ?)", (now_iso(),))
        con.commit()
        rep['Silinen kayıt (belge)'] = nd
        rep['Durum'] = 'Bütün depolar ve fasoncular 0. Kalemler, ürün ağacı, firmalar, makineler, kullanıcılar duruyor.'
        return {'report': rep}
    if scope == 'fason':
        locs = {'F:%d' % r['id'] for r in con.execute('SELECT id FROM firms')}
        res = _zero_docs(con, locs, FASON_RESET, user, 'Fasoncu bakiyeleri sıfırlandı (yeni başlangıç).')
        # bakiyesi zaten 0 olan ama geçmişi olan firmalarda da sayaçlar sıfırlansın
        done = {loc for loc, *_ in res}
        last = {r['firm_id']: r['id'] for r in con.execute(
            "SELECT firm_id, MAX(id) AS id FROM docs WHERE type='DEVIR' AND subtype=? AND status='OK' GROUP BY firm_id", (FASON_RESET,))}
        for r in con.execute("SELECT DISTINCT l.dst AS loc, l.doc_id FROM lines l JOIN docs d ON d.id=l.doc_id WHERE d.status='OK' AND l.dst LIKE 'F:%'"
                             " UNION SELECT DISTINCT l.src, l.doc_id FROM lines l JOIN docs d ON d.id=l.doc_id WHERE d.status='OK' AND l.src LIKE 'F:%'").fetchall():
            loc = r['loc']
            if loc and loc not in done and loc in locs and r['doc_id'] > last.get(int(loc[2:]), 0):
                done.add(loc)
                con.execute('INSERT INTO docs(no, type, subtype, date, created_at, user, firm_id, note) VALUES (?,?,?,?,?,?,?,?)',
                            (next_no(con, 'DVR'), 'DEVIR', FASON_RESET, today(), now_iso(), user, int(loc[2:]),
                             'Fasoncu bakiyeleri sıfırlandı (yeni başlangıç). Bakiye zaten 0 idi.'))
        rep['Sıfırlanan fasoncu'] = len(res)
        rep['Sıfırlanan toplam (adet)'] = _n(sum(t for _l, _no, t, _k in res))
    else:
        locs = depot_codes(con)
        res = _zero_docs(con, locs, DEPOT_RESET, user, 'Depo stokları sıfırlandı (yeni başlangıç).')
        rep['Sıfırlanan depo'] = len(res)
        rep['Sıfırlanan kalem satırı'] = sum(k for *_x, k in res)
    con.commit()
    rep['Belgeler'] = ', '.join(no for _l, no, *_r in res) or '-'
    return {'report': rep}


def _opening_docs(con, groups, user):
    """groups: [(firm_id, date|None, ref, [(code, qty)], note)] → her grup bir açılış (DEVIR) belgesi."""
    nos = []
    for fid, date, ref, lines, note in groups:
        no = next_no(con, 'DVR')
        cur = con.execute('INSERT INTO docs(no, type, subtype, date, created_at, user, firm_id, ref, note) VALUES (?,?,?,?,?,?,?,?,?)',
                          (no, 'DEVIR', FASON_OPEN if date else FASON_OPEN_UNDATED, date or today(), now_iso(), user, fid,
                           ref or None, note or None))
        did = cur.lastrowid
        con.executemany("INSERT INTO lines(doc_id, code, qty, src, dst, role) VALUES (?,?,?,NULL,?,'ANA')",
                        [(did, c, q, 'F:%d' % fid) for c, q in lines])
        nos.append(no)
    if user:
        con.execute('INSERT OR IGNORE INTO users(name) VALUES (?)', (user,))
    con.commit()
    return nos


def _check_date(d, where=''):
    if not d:
        return None
    try:
        x = datetime.date.fromisoformat(str(d)[:10])
    except ValueError:
        raise ApiError('%sTarih hatalı: %s' % (where, d))
    if x > datetime.date.today():
        raise ApiError('%sGönderim tarihi ileri bir gün olamaz: %s' % (where, d))
    return x.isoformat()


def api_fason_opening(con, body):
    """Tek fasoncu için elle açılış bakiyesi: firmada şu an bekleyen ürünler."""
    check_admin(con, body.get('pw'))
    user = (body.get('user') or '').strip()
    if not user:
        raise ApiError('Önce kullanıcı seçin (sağ üstte isminiz).')
    fid = int(body.get('firm_id') or 0)
    if fid not in firm_ids(con):
        raise ApiError('Fasoncu seçin')
    date = _check_date(body.get('date'))
    known = {r['code'] for r in con.execute('SELECT code FROM items')}
    lines = {}
    for ln in body.get('lines') or []:
        c = str(ln.get('code') or '').strip()
        if not c:
            continue
        if c not in known:
            raise ApiError('Kod listede yok: %s' % c)
        q = fnum(ln.get('qty'))
        if q <= 0:
            raise ApiError('Adet sıfırdan büyük olmalı (%s)' % c)
        lines[c] = lines.get(c, 0) + q
    if not lines:
        raise ApiError('En az bir ürün ve adet yazın.')
    nos = _opening_docs(con, [(fid, date, (body.get('ref') or '').strip(), sorted(lines.items()), (body.get('note') or '').strip())], user)
    return {'no': nos[0], 'id': con.execute('SELECT id FROM docs WHERE no=?', (nos[0],)).fetchone()['id']}


FO_HEADERS = ['Fasoncu', 'Kod', 'Ürün', 'Adet', 'Gönderim tarihi', 'Form no', 'Not']


def x_fason_opening_template(con, qs):
    firms = [r['name'] for r in con.execute("SELECT name FROM firms WHERE kind='FASON' AND active=1 ORDER BY name")]
    prods = [(r['code'], r['name']) for r in con.execute("SELECT code, name FROM items WHERE active=1 ORDER BY code")
             if re.match(r'^(205|203|20[6-9])', r['code'])]
    help_rows = [
        ['Bu dosya fasoncularda ŞU AN bekleyen ürünleri programa açılış bakiyesi olarak girmek içindir.'],
        ['Her satır: bir fasoncu + bir ürün + firmada bekleyen adet.'],
        ['Fasoncu: listeden seçin (Fasoncular sayfası). Listede yoksa önce Ayarlar > Firmalar\'dan ekleyin.'],
        ['Kod ya da Ürün: ikisinden birini yazmanız yeterli. Ürün sütununda listeden seçebilirsiniz (Ürünler sayfası).'],
        ['Gönderim tarihi: biliyorsanız yazın (gg.aa.yyyy). Bekleme günü buradan hesaplanır. Bilmiyorsanız boş bırakın.'],
        ['Form no: biliyorsanız yazın. Aynı fasoncu + aynı tarih + aynı form no satırları tek belge olur.'],
        ['Yükleyince önce kontrol edilir, özet gösterilir; onaylamadan hiçbir şey kaydedilmez.'],
        ['Dosyada tek bir hata varsa hiçbir şey kaydedilmez, hatalı satırlar listelenir.'],
    ]
    return write_xlsx([
        {'name': 'Fason Açılış', 'headers': FO_HEADERS, 'rows': [], 'widths': [30, 16, 46, 12, 16, 14, 30],
         'date_cols': [4],
         'validations': [{'sqref': 'A2:A3000', 'formula': 'Fasoncular!$A$2:$A$%d' % max(2, len(firms) + 1), 'strict': True},
                         {'sqref': 'C2:C3000', 'formula': 'Ürünler!$B$2:$B$%d' % max(2, len(prods) + 1)}]},
        {'name': 'Açıklama', 'headers': ['Nasıl doldurulur'], 'rows': help_rows, 'widths': [110]},
        {'name': 'Fasoncular', 'headers': ['Fasoncu'], 'rows': [[n] for n in firms], 'widths': [40]},
        {'name': 'Ürünler', 'headers': ['Kod', 'Ürün'], 'rows': [list(p) for p in prods], 'widths': [16, 60]},
    ]), 'Fason_Acilis_Sablonu_%s.xlsx' % today()


def api_fason_opening_upload(con, raw, pw, user, dry):
    """Doldurulmuş fason açılış şablonunu okur. dry=True: yalnızca kontrol + özet; değilse kaydeder."""
    import tempfile
    check_admin(con, pw)
    user = (user or '').strip()
    if not dry and not user:
        raise ApiError('Önce kullanıcı seçin (sağ üstte isminiz).')
    if not raw:
        raise ApiError('Dosya boş')
    fd, tmp = tempfile.mkstemp(suffix='.xlsx')
    os.close(fd)
    try:
        with open(tmp, 'wb') as f:
            f.write(raw)
        try:
            wb = Workbook(tmp)
            sheet = 'Fason Açılış' if wb.has('Fason Açılış') else list(wb.sheets)[0]
            rows = importer._sheet_rows(wb, sheet, FO_HEADERS)
        except ValueError as e:
            raise ApiError(str(e))
        except Exception:  # noqa: BLE001
            raise ApiError('Dosya okunamadı. Excel (.xlsx) olarak kaydedip tekrar deneyin.')
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass
    firms = {importer._up(r['name']): r['id'] for r in con.execute("SELECT id, name FROM firms WHERE kind='FASON'")}
    fname = {v: k for k, v in firms.items()}
    items = {r['code']: r['name'] for r in con.execute('SELECT code, name FROM items')}
    by_name = defaultdict(list)
    for c, n in items.items():
        by_name[importer._up(n)].append(c)
    errs, groups = [], {}
    tday = datetime.date.today()
    for rn, (fm, k, pn, q, d, ref, note) in rows:
        where = 'Satır %d: ' % rn
        fu = importer._up(importer.text(fm))
        if not fu:
            errs.append(where + 'Fasoncu boş')
            continue
        if fu not in firms:
            errs.append(where + "Fasoncu bulunamadı: '%s' (önce Ayarlar > Firmalar'dan ekleyin)" % importer.text(fm))
            continue
        c = importer.code(k)
        if c:
            if c not in items:
                errs.append(where + 'Kod listede yok: %s' % c)
                continue
        else:
            cands = by_name.get(importer._up(importer.text(pn)), [])
            if not importer.text(pn):
                errs.append(where + 'Kod ya da Ürün yazın')
                continue
            if len(cands) != 1:
                errs.append(where + ("Ürün bulunamadı: '%s'" if not cands else "Aynı adda birden çok ürün var, Kod yazın: '%s'") % importer.text(pn))
                continue
            c = cands[0]
        qty = importer.num(q)
        if qty is None or qty <= 0:
            errs.append(where + 'Adet hatalı: %s' % (q if q not in (None, '') else 'boş'))
            continue
        dt = None
        if d not in (None, ''):
            dt = excel_date_safe(d)
            if not dt:
                errs.append(where + 'Gönderim tarihi okunamadı: %s (gg.aa.yyyy yazın)' % d)
                continue
            if datetime.date.fromisoformat(dt) > tday:
                errs.append(where + 'Gönderim tarihi ileri bir gün: %s' % dt)
                continue
        key = (firms[fu], dt, (importer.text(ref) or ''))
        g = groups.setdefault(key, {'lines': defaultdict(float), 'note': importer.text(note) or ''})
        g['lines'][c] += qty
    if errs:
        raise ApiError('Dosyada hata var, hiçbir şey kaydedilmedi:\n' + '\n'.join(errs[:60])
                       + ('\n… %d hata daha' % (len(errs) - 60) if len(errs) > 60 else ''))
    if not groups:
        raise ApiError('Dosyada dolu satır yok.')
    st = stock_map(con)
    summary = defaultdict(lambda: {'qty': 0.0, 'lines': 0, 'docs': 0, 'undated': 0.0})
    for (fid, dt, ref), g in groups.items():
        s = summary[fid]
        s['docs'] += 1
        s['lines'] += len(g['lines'])
        s['qty'] += sum(g['lines'].values())
        if not dt:
            s['undated'] += sum(g['lines'].values())
    out = [{'firm': fname[fid], 'firm_id': fid, 'qty': s['qty'], 'lines': s['lines'], 'docs': s['docs'], 'undated': s['undated'],
            'current': sum(q for (loc, _c), q in st.items() if loc == 'F:%d' % fid)} for fid, s in summary.items()]
    out.sort(key=lambda x: x['firm'])
    if dry:
        return {'summary': out}
    nos = _opening_docs(con, [(fid, dt, ref, sorted(g['lines'].items()), g['note'])
                              for (fid, dt, ref), g in sorted(groups.items(), key=lambda x: (fname[x[0][0]], x[0][1] or '', x[0][2]))], user)
    return {'summary': out, 'docs': nos}


def excel_date_safe(v):
    from .xlsx import excel_date
    try:
        return excel_date(v)
    except Exception:  # noqa: BLE001
        return None


def x_tanim(con, qs):
    return write_xlsx(importer.export_definitions(con)), 'MAGLY_TANIMLAR_%s.xlsx' % today()


def api_tanim_upload(con, raw, pw):
    """Programdan indirilmiş (ve düzenlenmiş) tanım Excel'ini geri yükler."""
    import tempfile
    check_admin(con, pw)
    if not raw:
        raise ApiError('Dosya boş')
    fd, tmp = tempfile.mkstemp(suffix='.xlsx')
    os.close(fd)
    try:
        with open(tmp, 'wb') as f:
            f.write(raw)
        db.backup_now('tanim_oncesi')
        try:
            rep, warn = importer.import_tanim(con, tmp)
        except ValueError as e:
            raise ApiError(str(e))
        except Exception as e:  # noqa: BLE001
            raise ApiError('Dosya okunamadı (%s). Excel (.xlsx) olarak kaydedip tekrar deneyin.' % e)
        return {'report': rep, 'warnings': warn}
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass


def api_sayim_upload(con, raw, qs):
    """Doldurulmuş sayım şablonunu okur: ilk sütun Kod, 'Sayılan' başlıklı sütun miktar."""
    import tempfile
    if not raw:
        raise ApiError('Dosya boş')
    fd, tmp = tempfile.mkstemp(suffix='.xlsx')
    os.close(fd)
    try:
        with open(tmp, 'wb') as f:
            f.write(raw)
        try:
            wb = Workbook(tmp)
        except Exception:
            raise ApiError('Dosya okunamadı. Excel (.xlsx) olarak kaydedip tekrar deneyin.')
        sheet = list(wb.sheets)[0]
        head = None
        out = []
        for r, cells in wb.rows(sheet):
            if head is None:
                labels = {c: tr_upper(v) for c, v in cells.items() if isinstance(v, str)}
                kc = next((c for c, v in labels.items() if v.startswith('KOD')), None)
                qc = next((c for c, v in labels.items() if 'SAYILAN' in v or v.startswith('MİKTAR')), None)
                if kc and qc:
                    head = (kc, qc)
                continue
            k = importer.code(cells.get(head[0]))
            v = cells.get(head[1])
            if not k or v in (None, ''):
                continue
            q = importer.num(v)
            if q is None:
                continue
            out.append({'code': k, 'counted': q})
        if head is None:
            raise ApiError("Başlık satırında 'Kod' ve 'Sayılan' sütunları bulunamadı.")
        return {'rows': out}
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass


# --------------------------------------------------------------------------- Excel çıktıları
def loc_name(con):
    m = {r['code']: r['name'] for r in con.execute('SELECT code, name FROM depots')}
    for r in con.execute('SELECT id, name FROM firms'):
        m['F:%d' % r['id']] = 'Fason: ' + r['name']
    return m


def x_stock(con, qs):
    return write_xlsx([stock_sheet(con)]), 'Magly_Stok_%s.xlsx' % today()


def stock_sheet(con):
    depots = [dict(r) for r in con.execute('SELECT * FROM depots WHERE active=1 ORDER BY sort, code')]
    st = stock_map(con)
    per = defaultdict(dict)
    fas = defaultdict(float)
    for (loc, c), q in st.items():
        if loc.startswith('F:'):
            fas[c] += q
        else:
            per[c][loc] = q
    rows = []
    for it in con.execute('SELECT * FROM items ORDER BY code'):
        c = it['code']
        vals = [round(per[c].get(d['code'], 0), 3) for d in depots]
        tot = sum(vals)
        if not any(vals) and not fas.get(c):
            continue
        rows.append([c, it['name'], it['grp'], it['type'], it['unit']] + [v or None for v in vals] + [round(tot, 3), round(fas.get(c, 0), 3) or None])
    headers = ['Kod', 'Kalem adı', 'Grup', 'Tür', 'Birim'] + [d['name'] for d in depots] + ['TOPLAM (depolar)', 'Fasonda']
    return {'name': 'Stok', 'headers': headers, 'rows': rows}


DOC_HEADERS = ['Tarih', 'Belge no', 'İşlem', 'Tür', 'Durum', 'Kod', 'Kalem adı', 'Miktar', 'Fire', 'Birim', 'Nereden', 'Nereye',
               'Satır', 'Firma / kişi', 'İrsaliye / form', 'Makine', 'Vardiya', 'Operatör', 'Giren kullanıcı', 'Kayıt zamanı', 'Not', 'Satır notu']
ROLE_TR = {'ANA': '', 'TUKETIM': 'Tüketim', 'ES_PARCA': 'Eş parça', 'FIRE': 'Fire'}


def doc_rows(con, docs):
    ln = loc_name(con)
    types = {k: v[1] for k, v in db.DOC_TYPES.items()}
    rows = []
    for d in docs:
        for l in d['lines']:
            rows.append([d['date'], d['no'], types.get(d['type'], d['type']), d.get('subtype'),
                         'İPTAL' if d['status'] == 'IPTAL' else 'Geçerli',
                         l['code'], l.get('name'), l['qty'], l.get('fire') or None, l.get('unit'),
                         ln.get(l['src'], l['src']) if l['src'] else 'DIŞARIDAN / ÜRETİM',
                         ln.get(l['dst'], l['dst']) if l['dst'] else 'DIŞARI / TÜKETİM',
                         ROLE_TR.get(l['role'], l['role']),
                         d.get('firm') or d.get('party'), d.get('ref'), d.get('machine'), d.get('shift'), d.get('operator'),
                         d['user'], (d['created_at'] or '').replace('T', ' ')[:19], d.get('note'), l.get('note')])
    return rows


def x_docs(con, qs):
    rows = doc_rows(con, api_docs(con, qs)['docs'])
    return write_xlsx([{'name': 'Hareketler', 'headers': DOC_HEADERS, 'rows': rows, 'date_cols': [0]}]), 'Magly_Hareketler_%s.xlsx' % today()


def x_fason(con, qs):
    return write_xlsx(fason_sheets(con, bool(qs.get('all')))), 'Magly_Fason_%s.xlsx' % today()


def fason_sheets(con, show_all=False):
    rows, frows = [], []
    for f in fason_status(con):
        for r in f['rows']:
            if abs(r['bal']) < 1e-6 and not show_all:
                continue
            rows.append([f['name'], r['code'], r['name'], r['sent'], r['recv'], r['fire'] or None, r['bal'], r['oldest'], r['oldest_days'],
                         r['last_sent'], r['last_recv']])
        for fm in f['forms']:
            if fm['status'] != 'KAPANDI':
                frows.append([f['name'], fm['no'], fm['ref'], fm['date'], fm['sent'], fm['open'], fm['status'], fm['user']])
    return [
        {'name': 'Fasonda Bekleyen', 'headers': ['Firma', 'Kod', 'Ürün', 'Giden', 'Gelen', 'Fire', 'Bakiye (firmada)',
                                                  'En eski açık gönderi', 'Bekleme (gün)', 'Son giden', 'Son gelen'],
         'rows': rows, 'date_cols': [7, 9, 10]},
        {'name': 'Açık Formlar', 'headers': ['Firma', 'Belge no', 'Form no', 'Tarih', 'Giden', 'Açık', 'Durum', 'Gönderen'],
         'rows': frows, 'date_cols': [3]},
    ]


def x_sayim_template(con, qs):
    depot = (qs.get('depot') or ['HMD'])[0]
    grp = (qs.get('grp') or [''])[0]
    st = stock_map(con)
    rows = []
    for it in con.execute('SELECT * FROM items WHERE active=1 ORDER BY code'):
        if grp and not it['code'].startswith(grp):
            continue
        q = st.get((depot, it['code']), 0)
        if not (it['home'] == depot or q):
            if not qs.get('all'):
                continue
        rows.append([it['code'], it['name'], it['unit'], round(q, 3), None])
    return write_xlsx([{'name': 'Sayım %s' % depot, 'headers': ['Kod', 'Kalem adı', 'Birim', 'Sistemdeki', 'Sayılan'],
                        'rows': rows, 'widths': [16, 46, 8, 14, 14]}]), 'Sayim_Sablonu_%s_%s.xlsx' % (depot, today())


# --------------------------------------------------------------------------- Canlı Excel (her kayıtta kendini yeniler)
LIVE_NAME = 'MAGLY_STOK_KAYITLAR.xlsx'
LIVE_PATH = os.path.join(db.BASE, LIVE_NAME)
LIVE_ARCHIVE = os.path.join(db.DATA_DIR, 'excel_arsiv')
LIVE = {'path': LIVE_PATH, 'at': None, 'error': None, 'archive': LIVE_ARCHIVE}
_live_kick = threading.Event()
PROD_TYPES = ('ENJ', 'SONIK', 'PAKET')
FASON_TYPES = ('FSN_GIDEN', 'FSN_GELEN', 'FSN_FIRE')


def build_all_xlsx(con):
    docs = _doc_rows(con, [], [], 10 ** 9)
    ok = [d for d in docs if d['status'] == 'OK']
    types = {k: v[1] for k, v in db.DOC_TYPES.items()}
    prod = []
    for d in ok:
        if d['type'] not in PROD_TYPES:
            continue
        for l in d['lines']:
            if l['role'] not in ('ANA', 'ES_PARCA'):
                continue
            prod.append([d['date'], d['no'], types.get(d['type'], d['type']), d.get('machine'), d.get('shift'), d.get('operator'),
                         l['code'], l.get('name'), l['qty'], l.get('fire') or None, l.get('unit'),
                         'Eş parça' if l['role'] == 'ES_PARCA' else '', d['user'],
                         (d['created_at'] or '').replace('T', ' ')[:19], d.get('note')])
    fason = doc_rows(con, [d for d in ok if d['type'] in FASON_TYPES])
    stamp = datetime.datetime.now().strftime('%d.%m.%Y %H:%M:%S')
    info = [['Son güncelleme', stamp],
            ['Belge sayısı', len(docs)],
            ['Uyarı', 'Bu dosyayı program yazar; her kayıt ve iptalde kendini yeniler. İçine elle yazmayın, yazılanlar silinir.'],
            ['Excel açıkken', 'Dosya açıksa program güncelleyemez. Kapatıp yeniden açınca en son hâli gelir.'],
            ['Günlük kopyalar', LIVE_ARCHIVE]]
    sheets = [
        {'name': 'Bilgi', 'headers': ['Bilgi', 'Değer'], 'rows': info, 'widths': [20, 110]},
        {'name': 'Üretim', 'headers': ['Tarih', 'Belge no', 'İşlem', 'Makine', 'Vardiya', 'Operatör', 'Kod', 'Kalem adı',
                                       'Sağlam', 'Fire', 'Birim', 'Satır', 'Giren kullanıcı', 'Kayıt zamanı', 'Not'],
         'rows': prod, 'date_cols': [0]},
        {'name': 'Fason Hareketleri', 'headers': DOC_HEADERS, 'rows': fason, 'date_cols': [0]},
        {'name': 'Tüm Hareketler', 'headers': DOC_HEADERS, 'rows': doc_rows(con, docs), 'date_cols': [0]},
        stock_sheet(con),
    ] + fason_sheets(con)
    return write_xlsx(sheets)


def x_all(con, qs):
    return build_all_xlsx(con), 'Magly_Kayitlar_%s.xlsx' % today()


def write_live_excel():
    con = open_db()
    try:
        data = build_all_xlsx(con)
    finally:
        con.close()
    db._mkdir(LIVE_ARCHIVE)
    arch = os.path.join(LIVE_ARCHIVE, 'Kayitlar_%s.xlsx' % today())
    for path in (arch, LIVE_PATH):
        tmp = path + '.tmp'
        with open(tmp, 'wb') as f:
            f.write(data)
        try:
            os.replace(tmp, path)
        except PermissionError:
            try:
                os.remove(tmp)
            except OSError:
                pass
            if path == LIVE_PATH:
                raise
    keep = sorted(n for n in os.listdir(LIVE_ARCHIVE) if n.startswith('Kayitlar_') and n.endswith('.xlsx'))
    for n in keep[:-120]:
        try:
            os.remove(os.path.join(LIVE_ARCHIVE, n))
        except OSError:
            pass


def live_excel_loop():
    _live_kick.set()
    while True:
        _live_kick.wait()
        threading.Event().wait(3)  # art arda kayıtları tek seferde yaz
        _live_kick.clear()
        try:
            write_live_excel()
            LIVE['at'] = now_iso()
            LIVE['error'] = None
        except PermissionError:
            LIVE['error'] = 'Excel dosyası açık olduğu için güncellenemedi. Kapatınca kendisi güncellenecek (kayıtlar kaybolmaz).'
            threading.Timer(30, _live_kick.set).start()
        except Exception as e:  # noqa: BLE001
            LIVE['error'] = 'Excel yazılamadı: %s' % e
            threading.Timer(60, _live_kick.set).start()


def api_live(con, qs):
    return dict(LIVE)


# --------------------------------------------------------------------------- HTTP
GET_API = {'/api/boot': api_boot, '/api/stock': api_stock, '/api/docs': api_docs, '/api/doc': api_doc,
           '/api/item': api_item, '/api/fason': api_fason, '/api/home': api_home, '/api/live': api_live}
POST_API = {'/api/doc': api_save_doc, '/api/cancel': api_cancel, '/api/firm': api_firm, '/api/user': api_user,
            '/api/machine': api_machine, '/api/depot': api_depot, '/api/item': api_item_save,
            '/api/admin/check': api_admin_check, '/api/admin/password': api_password, '/api/admin/import': api_import,
            '/api/admin/reset': api_reset, '/api/fason/opening': api_fason_opening}
XLSX = {'/x/stok.xlsx': x_stock, '/x/hareketler.xlsx': x_docs, '/x/fason.xlsx': x_fason, '/x/sayim.xlsx': x_sayim_template, '/x/kayitlar.xlsx': x_all, '/x/tanimlar.xlsx': x_tanim,
        '/x/fason-acilis.xlsx': x_fason_opening_template}
SERVER_PORT = 8780


class Handler(BaseHTTPRequestHandler):
    server_version = 'MaglyStok/1.0'

    def log_message(self, fmt, *args):
        pass

    def _send(self, status, body, ctype='application/json; charset=utf-8', extra=None):
        if isinstance(body, (dict, list)):
            body = json.dumps(body, ensure_ascii=False, default=str).encode('utf-8')
        elif isinstance(body, str):
            body = body.encode('utf-8')
        self.send_response(status)
        self.send_header('Content-Type', ctype)
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Cache-Control', 'no-store')
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _err(self, e):
        if isinstance(e, ApiError):
            self._send(e.status, {'error': str(e)})
        else:
            traceback.print_exc()
            self._send(500, {'error': 'Beklenmeyen hata: %s' % e})

    def do_GET(self):
        u = urlparse(self.path)
        qs = parse_qs(u.query)
        try:
            if u.path in GET_API:
                con = open_db()
                try:
                    self._send(200, GET_API[u.path](con, qs))
                finally:
                    con.close()
                return
            if u.path in XLSX:
                con = open_db()
                try:
                    data, fname = XLSX[u.path](con, qs)
                finally:
                    con.close()
                self._send(200, data, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                           {'Content-Disposition': "attachment; filename*=UTF-8''%s" % quote(fname)})
                return
            if u.path == '/kisayol.url':
                host = self.headers.get('Host') or ('localhost:%d' % SERVER_PORT)
                if not re.fullmatch(r'[A-Za-z0-9.\-:\[\]]{1,100}', host):
                    host = 'localhost:%d' % SERVER_PORT
                body = '[InternetShortcut]\r\nURL=http://%s/\r\n' % host
                self._send(200, body, 'application/octet-stream',
                           {'Content-Disposition': 'attachment; filename="MAGLY STOK.url"'})
                return
            self._static(u.path)
        except Exception as e:  # noqa: BLE001
            self._err(e)

    def do_POST(self):
        u = urlparse(self.path)
        try:
            n = int(self.headers.get('Content-Length') or 0)
            raw = self.rfile.read(n) if n else b''
            if u.path == '/api/sayim/upload':
                con = open_db()
                try:
                    self._send(200, api_sayim_upload(con, raw, parse_qs(u.query)))
                finally:
                    con.close()
                return
            if u.path == '/api/admin/tanim':
                with db.WRITE_LOCK:
                    con = open_db()
                    try:
                        res = api_tanim_upload(con, raw, unquote(self.headers.get('X-Admin-Pw') or ''))
                        _live_kick.set()
                        self._send(200, res)
                    finally:
                        con.close()
                return
            if u.path == '/api/fason/opening-upload':
                dry = bool(parse_qs(u.query).get('dry'))
                with db.WRITE_LOCK:
                    con = open_db()
                    try:
                        res = api_fason_opening_upload(con, raw, unquote(self.headers.get('X-Admin-Pw') or ''),
                                                       unquote(self.headers.get('X-User') or ''), dry)
                        if not dry:
                            _live_kick.set()
                        self._send(200, res)
                    finally:
                        con.close()
                return
            if u.path not in POST_API:
                raise ApiError('Bulunamadı', 404)
            body = json.loads(raw.decode('utf-8') or '{}')
            with db.WRITE_LOCK:
                con = open_db()
                try:
                    res = POST_API[u.path](con, body)
                    _live_kick.set()
                    self._send(200, res)
                except Exception:
                    con.rollback()
                    raise
                finally:
                    con.close()
        except Exception as e:  # noqa: BLE001
            self._err(e)

    def _static(self, path):
        if path in ('', '/'):
            path = '/index.html'
        full = os.path.normpath(os.path.join(WEB, path.lstrip('/')))
        if not full.startswith(os.path.normpath(WEB)) or not os.path.isfile(full):
            full = os.path.join(WEB, 'index.html')
        ctype = mimetypes.guess_type(full)[0] or 'application/octet-stream'
        if ctype.startswith('text/') or ctype in ('application/javascript',):
            ctype += '; charset=utf-8'
        with open(full, 'rb') as f:
            self._send(200, f.read(), ctype)


class TekServer(ThreadingHTTPServer):
    """Windows'ta aynı porta ikinci program bağlanamasın (iki kopya aynı anda çalışmasın)."""
    allow_reuse_address = os.name != 'nt'

    def server_bind(self):
        if os.name == 'nt' and hasattr(socket, 'SO_EXCLUSIVEADDRUSE'):
            self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        super().server_bind()


def run(host='0.0.0.0', port=8780, open_browser=True):
    global SERVER_PORT
    SERVER_PORT = port
    con = open_db()
    db.init(con)
    empty = not con.execute('SELECT 1 FROM items LIMIT 1').fetchone()
    if empty:
        cl, mrp = importer.default_paths()
        print('İlk açılış: kalem listesi Excel\'den yükleniyor...')
        try:
            rep, warn = importer.import_definitions(con, cl, mrp)
            if mrp and os.path.exists(mrp) and not con.execute('SELECT 1 FROM docs LIMIT 1').fetchone():
                print('Fasoncu açılış bakiyeleri Excel\'den alınıyor...')
                r2, w2 = importer.import_fason_opening(con, mrp)
                rep.update(r2)
                warn += w2
            for k, v in rep.items():
                print('  %-28s %s' % (k, v))
            for w in warn:
                print('  ! ' + w)
        except Exception as e:  # noqa: BLE001
            print('  Excel okunamadı (%s). Ayarlar sayfasından tekrar deneyebilirsiniz.' % e)
    con.close()
    db.daily_backup()
    url = 'http://localhost:%d' % port
    try:
        srv = TekServer((host, port), Handler)
    except OSError:
        print()
        print('=' * 62)
        print('  MAGLY STOK ZATEN AÇIK (başka bir siyah pencerede çalışıyor).')
        print('  İkinci kez açılmaz. Açık olan pencereyi kullanın: %s' % url)
        print('=' * 62)
        if open_browser:
            webbrowser.open(url)
        return
    srv.daemon_threads = True
    print()
    print('=' * 62)
    print('  MAGLY STOK çalışıyor.  Bu bilgisayarda:  %s' % url)
    if host == '0.0.0.0':
        for ip in local_ips():
            print('  Telefon / tablet (aynı Wi-Fi):  http://%s:%d' % (ip, port))
    print('  Kapatmak için bu pencereyi kapatın.')
    print('=' * 62)
    if open_browser:
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()

    def backups():
        while True:
            threading.Event().wait(3600)
            try:
                db.daily_backup()
            except Exception:  # noqa: BLE001
                pass
    threading.Thread(target=backups, daemon=True).start()
    threading.Thread(target=live_excel_loop, daemon=True).start()
    print('  Canlı Excel (her kayıtta güncellenir):  %s' % LIVE_PATH)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == '__main__':
    run()
    sys.exit(0)
