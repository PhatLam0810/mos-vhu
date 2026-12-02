"""Kiem thu module tu cap nhat: so sanh phien ban, doc manifest, tai + kiem SHA256."""
import hashlib, http.server, json, os, sys, tempfile, threading
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
from moslab import updater

assert updater.is_newer('15.4.0', '15.3.0')
assert updater.is_newer('v15.10.0', '15.9.9')
assert not updater.is_newer('15.3.0', '15.3.0')
assert not updater.is_newer('15.2.9', '15.3.0')
assert updater.check_and_update() is False  # chay tu ma nguon: khong cap nhat

d = tempfile.mkdtemp()
payload = os.urandom(300_000)
open(os.path.join(d, 'setup.exe'), 'wb').write(payload)
sha = hashlib.sha256(payload).hexdigest()
open(os.path.join(d, 'latest.json'), 'w', encoding='utf-8-sig').write(json.dumps({'version': '15.4.0', 'url': 'x', 'sha256': sha}))
H = lambda *a, **k: http.server.SimpleHTTPRequestHandler(*a, directory=d, **k)
srv = http.server.ThreadingHTTPServer(('127.0.0.1', 0), H)
threading.Thread(target=srv.serve_forever, daemon=True).start()
base = f'http://127.0.0.1:{srv.server_port}'
H.log_message = lambda *a: None

m = updater.fetch_manifest(base + '/latest.json')
assert m['version'] == '15.4.0' and m['sha256'] == sha
dest = os.path.join(d, 'got.exe'); seen = []
updater.download(base + '/setup.exe', sha, dest, seen.append)
assert open(dest, 'rb').read() == payload and seen[-1] == 1.0
try:
    updater.download(base + '/setup.exe', '0' * 64, dest)
    raise SystemExit('FAIL: sai checksum ma khong bao loi')
except ValueError:
    assert not os.path.exists(dest)  # file hong bi xoa
srv.shutdown()
print('OK: 9 kiem tra updater dat')
