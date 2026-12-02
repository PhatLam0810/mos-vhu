"""Tu cap nhat bat buoc cho ban cai dat (EXE).

Moi lan mo app: doc latest.json tren GitHub Releases cua repo
mos-vhu. Neu co ban moi hon -> tai bo cai, kiem SHA256, chay cai dat im lang
(giu nguyen thu muc da cai) roi thoat; bo cai tu mo lai app sau khi xong.
"""
from __future__ import annotations
import hashlib, json, os, subprocess, sys, tempfile, urllib.request

from .version import VERSION

# Duong dan "releases/latest/download" khong bi gioi han 60 lan/gio nhu API
# GitHub, nen 100 may chung 1 IP mo app cung luc van on.
MANIFEST_URL = ('https://github.com/PhatLam0810/mos-vhu/'
                'releases/latest/download/latest.json')
TIMEOUT = 15
LOG = os.path.join(os.environ.get('LOCALAPPDATA', tempfile.gettempdir()), 'MOS_VHU', 'update.log')


def log(msg: str) -> None:
    try:
        os.makedirs(os.path.dirname(LOG), exist_ok=True)
        import datetime
        with open(LOG, 'a', encoding='utf-8') as f:
            f.write(f'{datetime.datetime.now():%Y-%m-%d %H:%M:%S} v{VERSION} {msg}\n')
    except OSError:
        pass


def parse_version(v: str) -> tuple:
    return tuple(int(x) for x in str(v).strip().lstrip('vV').split('.'))


def is_newer(remote: str, local: str = VERSION) -> bool:
    return parse_version(remote) > parse_version(local)


def fetch_manifest(url: str = MANIFEST_URL) -> dict:
    req = urllib.request.Request(url, headers={'User-Agent': 'MOS-VHU-Updater'})
    with urllib.request.urlopen(req, timeout=TIMEOUT) as r:
        return json.loads(r.read().decode('utf-8-sig'))


def download(url: str, sha256: str, dest: str, progress=None) -> None:
    req = urllib.request.Request(url, headers={'User-Agent': 'MOS-VHU-Updater'})
    h = hashlib.sha256()
    with urllib.request.urlopen(req, timeout=60) as r, open(dest, 'wb') as f:
        total = int(r.headers.get('Content-Length') or 0)
        done = 0
        while True:
            chunk = r.read(1 << 16)
            if not chunk:
                break
            f.write(chunk)
            h.update(chunk)
            done += len(chunk)
            if progress and total:
                progress(done / total)
    if h.hexdigest().lower() != sha256.lower():
        os.remove(dest)
        raise ValueError('sha256 mismatch')


def check_and_update() -> bool:
    """True = dang cap nhat, app phai thoat ngay. Chi chay o ban EXE."""
    if not getattr(sys, 'frozen', False):
        return False
    try:
        m = fetch_manifest()
    except Exception as exc:
        # Khong ra Internet / GitHub bi chan: cho vao, dang nhap se tu bao loi mang.
        log(f'khong doc duoc manifest: {exc!r}')
        return False
    log(f"ban moi nhat {m.get('version')}")
    if not is_newer(m.get('version', '0')):
        return False
    return _run_update(m)


def _run_update(m: dict) -> bool:
    import tkinter as tk
    from tkinter import ttk, messagebox

    root = tk.Tk()
    root.title('MOS - Trung tâm Tin học VHU')
    root.resizable(False, False)
    tk.Label(root, text=f"Đang cập nhật lên phiên bản {m['version']}…\n"
                        "Vui lòng chờ, app sẽ tự mở lại.",
             font=('Segoe UI', 11), padx=24, pady=16).pack()
    bar = ttk.Progressbar(root, length=320, mode='determinate', maximum=1.0)
    bar.pack(padx=24, pady=(0, 20))
    state = {'error': None}

    def work():
        dest = os.path.join(tempfile.gettempdir(), f"MOS_VHU_Setup_{m['version']}.exe")
        try:
            download(m['url'], m['sha256'], dest,
                     lambda p: root.after(0, bar.configure, {'value': p}))
            # /CLOSEAPPLICATIONS: bo cai doi app nay thoat roi moi ghi de file.
            subprocess.Popen([dest, '/VERYSILENT', '/SUPPRESSMSGBOXES',
                              '/NORESTART', '/CLOSEAPPLICATIONS'],
                             close_fds=True)
        except Exception as exc:  # mat mang giua chung, sai checksum...
            log(f'cap nhat loi: {exc!r}')
            state['error'] = exc
        root.after(0, root.destroy)

    import threading
    threading.Thread(target=work, daemon=True).start()
    root.mainloop()
    if state['error'] is not None:
        # Bat buoc cap nhat: khong cho dung ban cu.
        messagebox.showerror(
            'MOS - Trung tâm Tin học VHU',
            'Không tải được bản cập nhật bắt buộc. Hãy kiểm tra Internet '
            'rồi mở lại app.\n\nChi tiết: ' + str(state['error']))
    return True
