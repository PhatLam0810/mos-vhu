"""Dang nhap + dong bo qua may chu LearnNest (khong con Supabase).

App chi giu token tam trong bo nho; khong luu mat khau. Tai khoan la tai khoan
LearnNest (MSSV hoac email + mat khau); quyen dung app do admin bat tren web.
"""
from __future__ import annotations
from pathlib import Path
from urllib.parse import urlparse
import json, mimetypes, re, secrets, socket, urllib.request, urllib.error

STUDENT_RE = re.compile(r'^[A-Za-z0-9._@+-]{3,100}$')


class AuthError(Exception):
    def __init__(self, code: str):
        self.code = code
        super().__init__(code)


class AuthClient:
    def __init__(self, config_file: Path):
        self.config_file = Path(config_file)
        self._token = None
        self._student_id = None

    def endpoint(self):
        try:
            cfg = json.loads(self.config_file.read_text(encoding='utf-8-sig'))
        except (OSError, ValueError) as exc:
            raise AuthError('not_configured') from exc
        url = str(cfg.get('server_url', '')).strip().rstrip('/')
        p = urlparse(url)
        local = p.hostname in ('localhost', '127.0.0.1')
        if not p.hostname or (p.scheme != 'https' and not (local and p.scheme == 'http')) or p.path not in ('', '/'):
            raise AuthError('not_configured')
        return url

    def request(self, method, path, *, payload=None, files=None, auth=True, timeout=30, raw=False):
        """Goi API. payload=JSON; files={'file': Path} -> multipart. Tra ve JSON (hoac bytes neu raw)."""
        headers = {'Accept': 'application/json', 'User-Agent': 'MOS-VHU-Desktop/8'}
        data = None
        if auth and self._token:
            headers['Authorization'] = 'Bearer ' + self._token
        if files:
            boundary = '----mos' + secrets.token_hex(12)
            body = b''
            for name, fp in files.items():
                fp = Path(fp)
                ctype = mimetypes.guess_type(fp.name)[0] or 'application/octet-stream'
                body += (f'--{boundary}\r\nContent-Disposition: form-data; name="{name}"; '
                         f'filename="{fp.name}"\r\nContent-Type: {ctype}\r\n\r\n').encode('utf-8') + fp.read_bytes() + b'\r\n'
            data = body + f'--{boundary}--\r\n'.encode()
            headers['Content-Type'] = 'multipart/form-data; boundary=' + boundary
        elif payload is not None:
            headers['Content-Type'] = 'application/json'
            data = json.dumps(payload, ensure_ascii=False).encode('utf-8')
        req = urllib.request.Request(self.endpoint() + path, data=data, headers=headers, method=method)
        try:
            with urllib.request.urlopen(req, timeout=timeout) as r:
                content = r.read(30_000_000)
                if raw:
                    return content
                return json.loads(content.decode('utf-8-sig')) if content else None
        except urllib.error.HTTPError as exc:
            try:
                err = json.loads(exc.read(20000).decode('utf-8-sig'))
            except Exception:
                err = {}
            code = str((err.get('code') if isinstance(err, dict) else '') or '')
            if exc.code == 403 and code in ('inactive', 'expired'):
                raise AuthError(code) from exc
            if exc.code == 403 and code == 'MUST_CHANGE_PASSWORD':
                raise AuthError('must_change') from exc
            if exc.code == 403:
                raise AuthError('locked') from exc  # vd de chua toi luot trong khoa, giong web
            if exc.code in (400, 401):
                raise AuthError('invalid') from exc
            if exc.code == 429:
                raise AuthError('rate_limited') from exc
            raise AuthError('server_error') from exc
        except (urllib.error.URLError, TimeoutError, socket.timeout, OSError) as exc:
            raise AuthError('offline') from exc
        except (UnicodeError, ValueError) as exc:
            raise AuthError('server_error') from exc

    def login(self, student_id, password):
        self.logout()
        sid = str(student_id).strip()
        if not STUDENT_RE.fullmatch(sid) or not password or len(password) > 256:
            raise AuthError('invalid')
        res = self.request('POST', '/auth/login', payload={'email': sid, 'password': password}, auth=False)
        token = ((res or {}).get('data') or {}).get('accessToken')
        if not token:
            raise AuthError('server_error')
        self._token = token
        try:
            return self._me()  # kiem tra quyen dung app (admin da bat chua / het han)
        except AuthError:
            self.logout()
            raise

    def _me(self):
        d = (self.request('GET', '/mos/me') or {}).get('data') or {}
        sid = str(d.get('studentId', '')).strip().upper()
        if not sid:
            raise AuthError('server_error')
        self._student_id = sid
        return {'student_id': sid, 'full_name': str(d.get('fullName') or sid).strip()}

    def verify_access(self):
        if not self._token:
            raise AuthError('invalid')
        return self._me()['full_name']

    def sync_session(self, payload):
        """Dong bo ket qua len web. Loi mang khong lam hong buoi hoc -> nuot AuthError."""
        if not self._token:
            return False
        try:
            self.request('POST', '/mos/sessions', payload=payload)
            return True
        except AuthError:
            return False

    def logout(self):
        self._token = None
        self._student_id = None
