"""MAGLY STOK'u başlatır.

    python baslat.py                 -> ağa açık (telefon / tablet bağlanabilir)
    python baslat.py --yerel         -> yalnızca bu bilgisayar
    python baslat.py --port=8781     -> başka port
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
try:
    sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    pass

from stok import server  # noqa: E402

if __name__ == '__main__':
    host = '127.0.0.1' if '--yerel' in sys.argv else '0.0.0.0'
    port = 8780
    for a in sys.argv[1:]:
        if a.startswith('--port='):
            port = int(a.split('=', 1)[1])
    server.run(host=host, port=port, open_browser='--tarayici-acma' not in sys.argv)
