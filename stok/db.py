"""MAGLY STOK – veritabanı (SQLite, ek kurulum gerektirmez).

Her işlem bir BELGE (docs) ve onun SATIRLARI (lines) olarak saklanır.
Her satır "nereden (src) → nereye (dst)" bilgisini taşır:
  src boş  = dışarıdan gelen / üretilen (stoğa giriş)
  dst boş  = dışarı giden / tüketilen (stoktan çıkış)
  'F:<id>' = fason firmasında bekleyen (mıknatıslı parça karşılığı)
Stok = o konuma giren − o konumdan çıkan (iptal edilmemiş belgeler).
"""
import datetime
import os
import sqlite3
import threading

# realpath: kısa (8.3, ör. BERKYE~1) yolla başlatılsa da uzun yol kullanılsın; yoksa Windows dosyaları "yok" sanabiliyor
BASE = os.path.dirname(os.path.dirname(os.path.realpath(__file__)))
DATA_DIR = os.path.join(BASE, 'veriler')
DB_PATH = os.path.join(DATA_DIR, 'magly_stok.db')
BACKUP_DIR = os.path.join(DATA_DIR, 'yedek')

WRITE_LOCK = threading.Lock()

# Kullanıcının tanımladığı depo listesi (sıra önemli: akış sırası)
DEFAULT_DEPOTS = [
    ('KRN', 'Hammadde Karantina', 1),
    ('HMD', 'Hammadde Depo', 2),
    ('ENJ', 'Enjeksiyon Depo', 3),
    ('FSN', 'Fason Depo (giden/gelen)', 4),
    ('MNT', 'Montaj Depo (fasondan dönen)', 5),
    ('SPP', 'Sonik / Paketleme Proses Depo', 6),
    ('MMD', 'Mamul Depo', 7),
]

# Belge türleri: kod -> (ön ek, ekranda görünen ad)
DOC_TYPES = {
    'GIRIS': ('GRS', 'Mal Girişi'),
    'CIKIS': ('CKS', 'Mal Çıkışı'),
    'TRANSFER': ('TRF', 'Depo Transferi'),
    'ENJ': ('ENJ', 'Enjeksiyon Üretimi'),
    'FSN_GIDEN': ('FSG', 'Fasona Gönderim'),
    'FSN_GELEN': ('FSA', 'Fasondan Teslim Alma'),
    'FSN_FIRE': ('FSF', 'Fason Fire / Kapatma'),
    'SONIK': ('SNK', 'Ultrasonik Üretimi'),
    'PAKET': ('PKT', 'Paketleme / Montaj'),
    'SAYIM': ('SYM', 'Sayım Düzeltmesi'),
    'DEVIR': ('DVR', 'Açılış / Devir'),
}

SCHEMA = """
CREATE TABLE IF NOT EXISTS items (
    code TEXT PRIMARY KEY,
    name TEXT NOT NULL,
    grp TEXT,            -- Mamul / Yarımamul / İMM
    type TEXT,           -- Plastik Kapak, Mıknatıslı, Hammadde, Ambalaj ...
    sub TEXT,            -- renk / alt tür
    unit TEXT,
    home TEXT,           -- varsayılan depo
    partner TEXT,        -- aynı kalıptan birlikte çıkan parça
    active INTEGER DEFAULT 1
);
CREATE TABLE IF NOT EXISTS bom (
    parent TEXT NOT NULL,
    child TEXT NOT NULL,
    qty REAL NOT NULL,
    PRIMARY KEY (parent, child)
);
CREATE TABLE IF NOT EXISTS depots (
    code TEXT PRIMARY KEY,
    name TEXT NOT NULL,
    sort INTEGER DEFAULT 99,
    active INTEGER DEFAULT 1
);
CREATE TABLE IF NOT EXISTS firms (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    kind TEXT NOT NULL,          -- FASON / TEDARIKCI / MUSTERI
    phone TEXT,
    note TEXT,
    active INTEGER DEFAULT 1,
    UNIQUE (name, kind)
);
CREATE TABLE IF NOT EXISTS users (
    name TEXT PRIMARY KEY,
    active INTEGER DEFAULT 1
);
CREATE TABLE IF NOT EXISTS machines (
    code TEXT PRIMARY KEY,
    process TEXT NOT NULL,       -- ENJ / SONIK / PAKET
    active INTEGER DEFAULT 1
);
CREATE TABLE IF NOT EXISTS docs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    no TEXT UNIQUE,
    type TEXT NOT NULL,
    subtype TEXT,                -- giriş/çıkış nedeni
    date TEXT NOT NULL,          -- işlemin tarihi (YYYY-MM-DD)
    created_at TEXT NOT NULL,    -- kaydın girildiği an
    user TEXT,
    firm_id INTEGER,
    party TEXT,                  -- müşteri / tedarikçi / teslim eden kişi (serbest)
    ref TEXT,                    -- irsaliye / form no
    machine TEXT,
    shift TEXT,
    operator TEXT,
    note TEXT,
    status TEXT DEFAULT 'OK',    -- OK / IPTAL
    cancel_by TEXT,
    cancel_at TEXT,
    cancel_reason TEXT
);
CREATE TABLE IF NOT EXISTS lines (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    doc_id INTEGER NOT NULL REFERENCES docs(id),
    code TEXT NOT NULL,
    qty REAL NOT NULL,
    src TEXT,
    dst TEXT,
    role TEXT DEFAULT 'ANA',     -- ANA / TUKETIM / ES_PARCA
    fire REAL DEFAULT 0,
    note TEXT
);
CREATE INDEX IF NOT EXISTS ix_lines_doc ON lines(doc_id);
CREATE INDEX IF NOT EXISTS ix_lines_code ON lines(code);
CREATE INDEX IF NOT EXISTS ix_lines_src ON lines(src);
CREATE INDEX IF NOT EXISTS ix_lines_dst ON lines(dst);
CREATE INDEX IF NOT EXISTS ix_docs_date ON docs(date);
CREATE TABLE IF NOT EXISTS settings (
    key TEXT PRIMARY KEY,
    value TEXT
);
"""


def _mkdir(p):
    try:
        os.makedirs(p, exist_ok=True)
    except FileExistsError:
        pass


def connect():
    _mkdir(DATA_DIR)
    con = sqlite3.connect(DB_PATH, timeout=30, check_same_thread=False)
    con.row_factory = sqlite3.Row
    con.execute('PRAGMA journal_mode=WAL')
    con.execute('PRAGMA foreign_keys=ON')
    return con


def init(con):
    con.executescript(SCHEMA)
    if not con.execute('SELECT 1 FROM depots').fetchone():
        con.executemany('INSERT INTO depots(code, name, sort) VALUES (?,?,?)', DEFAULT_DEPOTS)
    defaults = {'admin_pw': '1234'}
    for k, v in defaults.items():
        con.execute('INSERT OR IGNORE INTO settings(key, value) VALUES (?,?)', (k, v))
    con.commit()


def setting(con, key, default=None):
    r = con.execute('SELECT value FROM settings WHERE key=?', (key,)).fetchone()
    return r['value'] if r else default


def _exists(p):
    """Bazı Windows ortamlarında os.path.exists var olan dosyaya False diyor; açmayı deneyerek bakar."""
    if os.path.exists(p):
        return True
    try:
        with open(p, 'rb'):
            return True
    except OSError:
        return False


def daily_backup():
    """Günde bir kez veritabanının kopyasını alır, son 30 kopyayı tutar."""
    if not _exists(DB_PATH):
        return
    _mkdir(BACKUP_DIR)
    name = 'magly_stok_%s.db' % datetime.date.today().isoformat()
    target = os.path.join(BACKUP_DIR, name)
    if _exists(target) or name in os.listdir(BACKUP_DIR):
        return
    src = sqlite3.connect(DB_PATH)
    dst = sqlite3.connect(target)
    with dst:
        src.backup(dst)
    src.close()
    dst.close()
    files = sorted(f for f in os.listdir(BACKUP_DIR) if f.startswith('magly_stok_') and f.endswith('.db'))
    for f in files[:-30]:
        try:
            os.remove(os.path.join(BACKUP_DIR, f))
        except OSError:
            pass


def backup_now(tag):
    if not _exists(DB_PATH):
        return None
    _mkdir(BACKUP_DIR)
    target = os.path.join(BACKUP_DIR, 'magly_stok_%s_%s.db' % (
        datetime.datetime.now().strftime('%Y-%m-%d_%H%M%S'), tag))
    src = sqlite3.connect(DB_PATH)
    dst = sqlite3.connect(target)
    with dst:
        src.backup(dst)
    src.close()
    dst.close()
    return target


def home_depot(code, grp=None):
    """Kod yapısına göre kalemin varsayılan (yaşadığı) deposu."""
    c = str(code)
    if c.startswith('1'):
        return 'MMD'
    if c[:3] in ('201', '202', '203'):
        return 'ENJ'
    if c.startswith('205'):
        return 'MNT'
    if c[:3] in ('204', '206', '207', '208', '209'):
        return 'SPP'
    if c.startswith('3'):
        return 'HMD'
    return 'HMD'
