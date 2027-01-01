"""Enroll Sync - Servis Tyres. UFace 800 / UFace 900 (ZKTeco), talks to the machines through the ZKTeco SDK (zkemkeeper).
 * Dashboard tab: Leave Posting Dashboard (CP Balance from the template -> CPL Entitlement page -> verification with the WH + LB reports -> LeaveUplift, with rejection / progress files).
 * Sourcing tab (was Verification Reports): Employee list, Work Hour (WH) and Leave Balance (LB) reports are downloaded from Decibel and updated automatically by a timer.
 * Attendance punch logs of the machines are collected (read only) and can be downloaded as Excel.
 * Daily punch logs + report files are e-mailed automatically (Email tab).
 * Protected: the exe needs the password to open, and every entry / edit / Stop / Restore / Exit needs it too. The reset key (built into the exe, see PW_HASH) is needed to change the password and works on any PC / network.
Needs the ZKTeco SDK registered on this PC (zkemkeeper.dll) and a 32-bit build of this exe."""
import base64, csv, hashlib, hmac, http.cookiejar, io, json, os, queue, re, shutil, smtplib, socket, sqlite3, ssl, tempfile, threading, time, urllib.parse, urllib.request, uuid
from datetime import date, datetime, timedelta, time as dtime
from email.message import EmailMessage
import html as htmllib
from html.parser import HTMLParser
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

LOGO_B64 = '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'
ICON_LP_B64 = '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'      # taskbar / window icon: "LP" (the Servis logo stays in the header)
ICON_LP_SM_B64 = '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'
# ===== Crypto fallback. When this exe has no 'cryptography' package, a built-in pure-Python version (AES-GCM, X25519, HKDF) takes its place =====
# It writes the SAME file format as the real package (a file made by one can be opened by the other), so the data folder is encrypted with or without it.
def _crypto_classes():
    import types
    P25519 = 2 ** 255 - 19
    sbox, p, q = [0] * 256, 1, 1
    while True:
        p = (p ^ ((p << 1) & 0xFF) ^ (0x1B if p & 0x80 else 0)) & 0xFF
        q ^= (q << 1) & 0xFF; q ^= (q << 2) & 0xFF; q ^= (q << 4) & 0xFF
        if q & 0x80: q ^= 0x09
        x = q ^ (((q << 1) | (q >> 7)) & 0xFF) ^ (((q << 2) | (q >> 6)) & 0xFF) ^ (((q << 3) | (q >> 5)) & 0xFF) ^ (((q << 4) | (q >> 4)) & 0xFF)
        sbox[p] = (x ^ 0x63) & 0xFF
        if p == 1: break
    sbox[0] = 0x63
    xt = lambda a: (((a << 1) ^ 0x11B) & 0xFF) if a & 0x80 else (a << 1)
    te0 = [(xt(s) << 24) | (s << 16) | (s << 8) | (xt(s) ^ s) for s in sbox]
    ror = lambda w, n: ((w >> n) | (w << (32 - n))) & 0xFFFFFFFF
    te1, te2, te3 = [ror(w, 8) for w in te0], [ror(w, 16) for w in te0], [ror(w, 24) for w in te0]

    def key_schedule(key):
        nk = len(key) // 4; nr = nk + 6
        w = [int.from_bytes(key[4 * i:4 * i + 4], 'big') for i in range(nk)]
        rcon = 1
        for i in range(nk, 4 * (nr + 1)):
            t = w[i - 1]
            if i % nk == 0:
                t = ((t << 8) | (t >> 24)) & 0xFFFFFFFF
                t = (sbox[t >> 24] << 24) | (sbox[(t >> 16) & 255] << 16) | (sbox[(t >> 8) & 255] << 8) | sbox[t & 255]
                t ^= rcon << 24; rcon = xt(rcon)
            elif nk > 6 and i % nk == 4:
                t = (sbox[t >> 24] << 24) | (sbox[(t >> 16) & 255] << 16) | (sbox[(t >> 8) & 255] << 8) | sbox[t & 255]
            w.append(w[i - nk] ^ t)
        return w, nr

    def enc_block(rk, nr, s0, s1, s2, s3):
        s0 ^= rk[0]; s1 ^= rk[1]; s2 ^= rk[2]; s3 ^= rk[3]; k = 4
        for _ in range(nr - 1):
            t0 = te0[s0 >> 24] ^ te1[(s1 >> 16) & 255] ^ te2[(s2 >> 8) & 255] ^ te3[s3 & 255] ^ rk[k]
            t1 = te0[s1 >> 24] ^ te1[(s2 >> 16) & 255] ^ te2[(s3 >> 8) & 255] ^ te3[s0 & 255] ^ rk[k + 1]
            t2 = te0[s2 >> 24] ^ te1[(s3 >> 16) & 255] ^ te2[(s0 >> 8) & 255] ^ te3[s1 & 255] ^ rk[k + 2]
            t3 = te0[s3 >> 24] ^ te1[(s0 >> 16) & 255] ^ te2[(s1 >> 8) & 255] ^ te3[s2 & 255] ^ rk[k + 3]
            s0, s1, s2, s3 = t0, t1, t2, t3; k += 4
        o0 = ((sbox[s0 >> 24] << 24) | (sbox[(s1 >> 16) & 255] << 16) | (sbox[(s2 >> 8) & 255] << 8) | sbox[s3 & 255]) ^ rk[k]
        o1 = ((sbox[s1 >> 24] << 24) | (sbox[(s2 >> 16) & 255] << 16) | (sbox[(s3 >> 8) & 255] << 8) | sbox[s0 & 255]) ^ rk[k + 1]
        o2 = ((sbox[s2 >> 24] << 24) | (sbox[(s3 >> 16) & 255] << 16) | (sbox[(s0 >> 8) & 255] << 8) | sbox[s1 & 255]) ^ rk[k + 2]
        o3 = ((sbox[s3 >> 24] << 24) | (sbox[(s0 >> 16) & 255] << 16) | (sbox[(s1 >> 8) & 255] << 8) | sbox[s2 & 255]) ^ rk[k + 3]
        return o0, o1, o2, o3

    class InvalidTag(Exception): pass

    class AESGCM:
        _objs = {}

        def __new__(cls, key):
            key = bytes(key)
            if len(key) not in (16, 24, 32): raise ValueError('AESGCM key must be 128, 192 or 256 bits.')
            o = cls._objs.get(key)
            if o is None:
                if len(cls._objs) > 64: cls._objs.clear()
                o = object.__new__(cls); o._init(key); cls._objs[key] = o
            return o

        def _init(self, key):
            self.rk, self.nr = key_schedule(key); self.cache = {}
            h = self._block(b'\0' * 16); v = int.from_bytes(h, 'big'); vs = []
            for _ in range(128):
                vs.append(v); v = (v >> 1) ^ (0xE1 << 120 if v & 1 else 0)
            self.tab = []
            for k in range(16):
                t = [0] * 256
                for b in range(256):
                    z = 0
                    for j in range(8):
                        if b & (0x80 >> j): z ^= vs[8 * k + j]
                    t[b] = z
                self.tab.append(t)

        def _block(self, b):
            return b''.join(w.to_bytes(4, 'big') for w in enc_block(self.rk, self.nr, *[int.from_bytes(b[i:i + 4], 'big') for i in (0, 4, 8, 12)]))

        def _ctr(self, nonce, start, n):
            rk, nr, n0, n1, n2 = self.rk, self.nr, int.from_bytes(nonce[0:4], 'big'), int.from_bytes(nonce[4:8], 'big'), int.from_bytes(nonce[8:12], 'big')
            out = []
            for c in range(start, start + (n + 15) // 16):
                out.append(b''.join(w.to_bytes(4, 'big') for w in enc_block(rk, nr, n0, n1, n2, c & 0xFFFFFFFF)))
            return b''.join(out)[:n]

        def _ghash(self, aad, ct):
            tab, y = self.tab, 0
            def feed(data):
                nonlocal y
                for i in range(0, len(data), 16):
                    blk = data[i:i + 16]
                    if len(blk) < 16: blk = blk + b'\0' * (16 - len(blk))
                    xb = (y ^ int.from_bytes(blk, 'big')).to_bytes(16, 'big'); z = 0
                    for k in range(16): z ^= tab[k][xb[k]]
                    y = z
            feed(aad); feed(ct); feed(((len(aad) * 8) << 64 | (len(ct) * 8)).to_bytes(16, 'big'))
            return y

        def _tag(self, nonce, aad, ct):
            ek = int.from_bytes(self._ctr(nonce, 1, 16), 'big')
            return (self._ghash(aad, ct) ^ ek).to_bytes(16, 'big')

        @staticmethod
        def _xor(a, b): return (int.from_bytes(a, 'big') ^ int.from_bytes(b, 'big')).to_bytes(len(a), 'big') if a else b''

        def encrypt(self, nonce, data, associated_data):
            nonce, data, aad = bytes(nonce), bytes(data), bytes(associated_data or b'')
            if len(nonce) != 12: raise ValueError('only 12-byte nonces are supported')
            ct = self._xor(data, self._ctr(nonce, 2, len(data)))
            return ct + self._tag(nonce, aad, ct)

        def decrypt(self, nonce, data, associated_data):
            nonce, data, aad = bytes(nonce), bytes(data), bytes(associated_data or b'')
            ck = (nonce, data, aad)
            if ck in self.cache: return self.cache[ck]
            if len(nonce) != 12 or len(data) < 16: raise InvalidTag()
            ct, tag = data[:-16], data[-16:]
            import hmac as _h
            if not _h.compare_digest(tag, self._tag(nonce, aad, ct)): raise InvalidTag()
            pt = self._xor(ct, self._ctr(nonce, 2, len(ct)))
            if len(self.cache) > 60000: self.cache.clear()
            self.cache[ck] = pt
            return pt

    def x25519(k, u):
        k = bytearray(k); k[0] &= 248; k[31] &= 127; k[31] |= 64
        kn = int.from_bytes(k, 'little'); x1 = int.from_bytes(u, 'little') & ((1 << 255) - 1)
        x2, z2, x3, z3, swap, P = 1, 0, x1, 1, 0, P25519
        for t in range(254, -1, -1):
            kt = (kn >> t) & 1; swap ^= kt
            if swap: x2, x3, z2, z3 = x3, x2, z3, z2
            swap = kt
            a = (x2 + z2) % P; aa = a * a % P; b = (x2 - z2) % P; bb = b * b % P; e = (aa - bb) % P
            c = (x3 + z3) % P; d = (x3 - z3) % P; da = d * a % P; cb = c * b % P
            x3 = (da + cb) ** 2 % P; z3 = x1 * ((da - cb) ** 2) % P; x2 = aa * bb % P; z2 = e * (aa + 121665 * e) % P
        if swap: x2, x3, z2, z3 = x3, x2, z3, z2
        return (x2 * pow(z2, P - 2, P) % P).to_bytes(32, 'little')

    class X25519PublicKey:
        def __init__(self, b): self._b = bytes(b)
        @classmethod
        def from_public_bytes(cls, b):
            if len(b) != 32: raise ValueError('An X25519 public key is 32 bytes long')
            return cls(b)
        def public_bytes(self, encoding=None, format=None): return self._b

    class X25519PrivateKey:
        def __init__(self, b): self._b = bytes(b)
        @classmethod
        def generate(cls): return cls(os.urandom(32))
        @classmethod
        def from_private_bytes(cls, b):
            if len(b) != 32: raise ValueError('An X25519 private key is 32 bytes long')
            return cls(b)
        def public_key(self): return X25519PublicKey(x25519(self._b, b'\x09' + b'\0' * 31))
        def private_bytes(self, encoding=None, format=None, encryption_algorithm=None): return self._b
        def exchange(self, peer):
            out = x25519(self._b, peer._b)
            if out == b'\0' * 32: raise ValueError('Invalid key')
            return out

    class SHA256: name = 'sha256'

    class HKDF:
        def __init__(self, algorithm, length, salt, info): self.n, self.salt, self.info = length, salt, info or b''
        def derive(self, ikm):
            prk = hmac.new(self.salt or b'\0' * 32, ikm, hashlib.sha256).digest(); t, okm, i = b'', b'', 1
            while len(okm) < self.n:
                t = hmac.new(prk, t + self.info + bytes([i]), hashlib.sha256).digest(); okm += t; i += 1
            return okm[:self.n]

    class NoEncryption: pass
    ns = types.SimpleNamespace
    return ns(AESGCM=AESGCM, InvalidTag=InvalidTag, X25519PrivateKey=X25519PrivateKey, X25519PublicKey=X25519PublicKey, SHA256=SHA256, HKDF=HKDF, NoEncryption=NoEncryption,
              Encoding=ns(Raw='Raw'), PrivateFormat=ns(Raw='Raw'), PublicFormat=ns(Raw='Raw'))


def _crypto_fallback():
    import sys, types
    try:
        import cryptography.hazmat.primitives.ciphers.aead, cryptography.hazmat.primitives.asymmetric.x25519    # noqa: F401
        import cryptography.hazmat.primitives.kdf.hkdf, cryptography.hazmat.primitives.serialization, cryptography.hazmat.primitives.hashes    # noqa: F401
        return 'package'
    except Exception: pass
    c = _crypto_classes()
    def mod(name, **kw):
        m = types.ModuleType(name); m.__path__ = []; m.__dict__.update(kw); sys.modules[name] = m; return m
    top = mod('cryptography'); haz = mod('cryptography.hazmat'); prim = mod('cryptography.hazmat.primitives')
    ciph = mod('cryptography.hazmat.primitives.ciphers'); asym = mod('cryptography.hazmat.primitives.asymmetric'); kdf = mod('cryptography.hazmat.primitives.kdf')
    aead = mod('cryptography.hazmat.primitives.ciphers.aead', AESGCM=c.AESGCM)
    x = mod('cryptography.hazmat.primitives.asymmetric.x25519', X25519PrivateKey=c.X25519PrivateKey, X25519PublicKey=c.X25519PublicKey)
    hk = mod('cryptography.hazmat.primitives.kdf.hkdf', HKDF=c.HKDF)
    hs = mod('cryptography.hazmat.primitives.hashes', SHA256=c.SHA256)
    se = mod('cryptography.hazmat.primitives.serialization', Encoding=c.Encoding, PrivateFormat=c.PrivateFormat, PublicFormat=c.PublicFormat, NoEncryption=c.NoEncryption)
    top.hazmat = haz; haz.primitives = prim; prim.ciphers = ciph; prim.asymmetric = asym; prim.kdf = kdf; prim.hashes = hs; prim.serialization = se
    ciph.aead = aead; asym.x25519 = x; kdf.hkdf = hk
    return 'built-in'


CRYPTO_ENGINE = _crypto_fallback()


APP = os.path.join(os.environ.get('APPDATA') or os.path.dirname(os.path.abspath(__file__)), 'EnrollSync')
os.makedirs(APP, exist_ok=True)
CFG_FILE, SNAP_FILE, LIST_FILE = os.path.join(APP, 'config.json'), os.path.join(APP, 'snapshot.json'), os.path.join(APP, 'employee_list.dat')
BULK_LIMIT = 20                                   # more deletions than this in one cycle are skipped unless "Allow bulk delete" is ticked
q, STOP = queue.Queue(), threading.Event()
def log(msg): q.put(msg)


# ---------------------------------------------------------------- password
# RESET KEY: built into the exe (so it is never lost when the exe is copied to another PC / network). It is needed to set a new password,
#            and it is also the password until a new one is set. To change the reset key itself:
#   python -c "import hashlib;print(hashlib.pbkdf2_hmac('sha256', b'NEWKEY', b'EnrollSync-Servis', 200000).hex())"   -> paste into PW_HASH -> build the exe again.
# The everyday password set with "Reset password" is kept (hashed) in access.dat in the settings folder of this PC.
PW_SALT, PW_HASH = b'EnrollSync-Servis', 'b9386cd8c24bbd726abb598cb01765d2ff8a5d11f3f201f73f941ce893adf80b'
PW_FILE = os.path.join(APP, 'access.dat')
PW_FAIL = {'n': 0, 'until': 0.0}


def _hash(p, salt): return hashlib.pbkdf2_hmac('sha256', p.encode('utf-8'), salt, 200000).hex()


def check_master(p): return hmac.compare_digest(_hash(p, PW_SALT), PW_HASH)


def _custom():
    try:
        d = load_json(PW_FILE, None)
        return bytes.fromhex(d['salt']), d['hash']
    except Exception:
        return None


def check_password(p):
    """The password that was set with 'Reset password'; until then the built-in key."""
    c = _custom()
    return hmac.compare_digest(_hash(p, c[0]), c[1]) if c else check_master(p)


def set_password(p):
    salt = os.urandom(16); save_json(PW_FILE, {'salt': salt.hex(), 'hash': _hash(p, salt)})


# ===== Local files of this PC (settings, passwords, logs, diagnostic pages) are encrypted with a key that only this Windows user can open (Windows DPAPI).
# Not touched: the Excel files downloaded from Decibel (reports, employee list) and the Excel files the program makes for the user.
import builtins as _bi
LOCAL_MAGIC = b'ESENC1'
LOCAL_JSON = ('config.json', 'snapshot.json', 'access.dat', 'leaveuplift_done.json', 'roster_done.json')
LOCAL = {'key': None, 'why': '', 'tried': False}


def _dpapi(data, protect):
    """Windows Data Protection API: the blob can be opened only by the same Windows user on the same PC."""
    if os.name != 'nt': return bytes(b ^ 0x5A for b in data)                 # not Windows (tests only)
    import ctypes
    from ctypes import wintypes as wt

    class BLOB(ctypes.Structure): _fields_ = [('cbData', wt.DWORD), ('pbData', ctypes.POINTER(ctypes.c_char))]
    buf = ctypes.create_string_buffer(data, len(data)); inb = BLOB(len(data), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    ent = b'EnrollSync-local-v1'; ebuf = ctypes.create_string_buffer(ent, len(ent)); eb = BLOB(len(ent), ctypes.cast(ebuf, ctypes.POINTER(ctypes.c_char)))
    out = BLOB(); f = ctypes.windll.crypt32.CryptProtectData if protect else ctypes.windll.crypt32.CryptUnprotectData
    if not f(ctypes.byref(inb), None, ctypes.byref(eb), None, None, 0x01, ctypes.byref(out)): raise OSError('Windows could not ' + ('protect' if protect else 'open') + ' the local key')
    try: return ctypes.string_at(out.pbData, out.cbData)
    finally: ctypes.windll.kernel32.LocalFree(out.pbData)


def local_key():
    if LOCAL['tried']: return LOCAL['key']
    LOCAL['tried'] = True; kp = os.path.join(APP, 'local.key')
    try:
        if os.path.isfile(kp):
            with _bi.open(kp, 'rb') as f: raw = f.read()
            try:
                k = _dpapi(raw[4:], False) if raw[:4] == b'LK1\0' else b''
                if len(k) == 32: LOCAL['key'] = k
            except Exception: pass
            if not LOCAL['key']:                                              # another Windows user / PC: the old files cannot be opened any more
                try: os.replace(kp, kp + datetime.now().strftime('.old_%Y%m%d_%H%M%S'))
                except OSError: pass
        if not LOCAL['key']:
            k = os.urandom(32); blob = _dpapi(k, True)
            if _dpapi(blob, False) != k: raise OSError('the local key could not be verified')
            with _bi.open(kp, 'wb') as f: f.write(b'LK1\0' + blob)
            LOCAL['key'] = k
    except Exception as e: LOCAL['key'], LOCAL['why'] = None, str(e)
    return LOCAL['key']


def _aead(key):
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    return AESGCM(key)


def local_seal(data, key=None):
    n = os.urandom(12); return LOCAL_MAGIC + n + _aead(key or local_key()).encrypt(n, bytes(data), b'EnrollSync')


def local_open(blob, key=None):
    return _aead(key or local_key()).decrypt(blob[6:18], blob[18:], b'EnrollSync')


def _under_app(path):
    try: return os.path.dirname(os.path.abspath(str(path))) == os.path.abspath(APP)
    except Exception: return False


def _local_kind(path, mode):
    """Which files are written encrypted: ('block' = whole file, 'lines' = one encrypted record per line) or None."""
    if 'r' in mode and '+' not in mode: return None
    if not isinstance(path, (str, bytes, os.PathLike)): return None
    p = os.fsdecode(path); b = os.path.basename(p).lower()
    if b == 'tamper.log': return 'lines'
    if not _under_app(p): return None
    if b == 'server_check.log' or b.endswith('_log.csv'): return 'lines'
    if b.startswith('last_') and b.endswith(('.html', '.htm', '.txt')): return 'block'
    return None


def _line_seal(text, path):
    dk = CRY.get('dk') if os.path.basename(str(path)).lower() == 'tamper.log' and 'CRY' in globals() else None
    key = dk or local_key()
    if not key: return text
    n = os.urandom(12); return ('ESL2:' if dk else 'ESL1:') + base64.b64encode(n + _aead(key).encrypt(n, text.encode('utf-8'), b'EnrollSync')).decode('ascii')


def _line_open(line):
    tag, body = line[:5], base64.b64decode(line[5:].strip()); n, c = body[:12], body[12:]
    key = (CRY.get('dk') if tag == 'ESL2:' and 'CRY' in globals() else None) if tag == 'ESL2:' else local_key()
    return _aead(key).decrypt(n, c, b'EnrollSync').decode('utf-8', 'replace')


class _EncWriter:
    """Looks like a file opened for writing; what is written is encrypted when it is closed."""
    def __init__(self, path, mode, kind):
        self.name, self.kind, self.append, self.buf, self.closed = os.fsdecode(path), kind, 'a' in mode, bytearray(), False

    def write(self, s):
        self.buf += s if isinstance(s, (bytes, bytearray)) else str(s).encode('utf-8'); return len(s)

    def writelines(self, lines):
        for x in lines: self.write(x)

    def flush(self): pass
    def writable(self): return True
    def tell(self): return len(self.buf)

    def close(self):
        if self.closed: return
        self.closed = True
        try:
            if self.kind == 'lines':
                out = ''.join(_line_seal(l.rstrip('\r\n'), self.name) + '\n' for l in bytes(self.buf).decode('utf-8-sig', 'replace').splitlines() if l.strip())
                with _bi.open(self.name, 'a' if self.append else 'w', encoding='utf-8') as f: f.write(out)
            elif local_key():
                tmp = self.name + '.tmp'
                with _bi.open(tmp, 'wb') as f: f.write(local_seal(bytes(self.buf)))
                os.replace(tmp, self.name)
            else:
                with _bi.open(self.name, 'wb') as f: f.write(bytes(self.buf))
        except OSError: pass

    def __enter__(self): return self
    def __exit__(self, *a): self.close()
    def __del__(self):
        try: self.close()
        except Exception: pass


def open(file, mode='r', *args, **kw):                                         # noqa: A001  - the program's own open(): same as the normal one, except for its log / diagnostic files
    kind = _local_kind(file, mode) if isinstance(mode, str) else None
    if kind and (kind == 'lines' or local_key()): return _EncWriter(file, mode, kind)
    return _bi.open(file, mode, *args, **kw)


def local_migrate():
    """Files that an older version left readable are encrypted once."""
    try:
        if not local_key(): return
        for fn in os.listdir(APP):
            p = os.path.join(APP, fn); b = fn.lower()
            if not os.path.isfile(p): continue
            if b.startswith('last_') and b.endswith(('.html', '.htm', '.txt')):
                with _bi.open(p, 'rb') as f: raw = f.read()
                if raw[:6] != LOCAL_MAGIC:
                    with _bi.open(p, 'wb') as f: f.write(local_seal(raw))
            elif b == 'server_check.log' or b.endswith('_log.csv'):
                with _bi.open(p, encoding='utf-8-sig', errors='replace') as f: lines = [l.rstrip('\r\n') for l in f if l.strip()]
                if any(not l.startswith(('ESL1:', 'ESL2:')) for l in lines):
                    with _bi.open(p, 'w', encoding='utf-8') as f: f.write(''.join((l if l.startswith(('ESL1:', 'ESL2:')) else _line_seal(l, p)) + '\n' for l in lines))
    except Exception: pass


def local_status():
    if local_key(): return "This PC's files (settings, passwords, logs, diagnostics): ENCRYPTED - only this Windows user can open them."
    return "This PC's files (settings, logs, diagnostics): NOT encrypted - " + (LOCAL['why'] or 'unknown reason')


def load_json(path, default):
    try:
        if _under_app(path) and os.path.basename(str(path)).lower() in LOCAL_JSON:
            with _bi.open(path, 'rb') as f: raw = f.read()
            if raw[:6] == LOCAL_MAGIC: return json.loads(local_open(raw).decode('utf-8'))
            d = json.loads(raw.decode('utf-8-sig'))
            try: save_json(path, d)                                           # an older, readable file: encrypted from now on
            except Exception: pass
            return d
        with _bi.open(path, encoding='utf-8') as f: return json.load(f)
    except Exception:
        return default


def save_json(path, data):
    if _under_app(path) and os.path.basename(str(path)).lower() in LOCAL_JSON and local_key():
        tmp = str(path) + '.tmp'
        with _bi.open(tmp, 'wb') as f: f.write(local_seal(json.dumps(data).encode('utf-8')))
        os.replace(tmp, path); return
    with _bi.open(path, 'w', encoding='utf-8') as f: json.dump(data, f)


def _default_machines():
    names = [f'IN {i:02d}' for i in range(1, 6)] + [f'OUT {i:02d}' for i in range(6, 11)] + ['Colony Gate IN', 'Colony Gate OUT']
    return [{'name': n, 'ip': '', 'on': True} for n in names]


cfg = {'port': 4370, 'comm_key': 0, 'interval': 60, 'machines': None,
       'list_url': 'https://mydecibel.com/EDM/Originate.aspx?AR=none&ReportIndex=278', 'login_url': 'https://bpo.mydecibel.com/login.aspx', 'list_min': 60, 'del_leavers': False, 'dc_user': 'ST.404473', 'dc_pass': '',
       'backup_dir': '', 'wh_url': 'https://mydecibel.com/TMS/OriginateAt02.aspx?AR=none&ReportIndex=846', 'lb_url': 'https://mydecibel.com/TMS/OriginateAt02.aspx?AR=none&ReportIndex=39',
       'dash_box': 'td.timeoffice@servis.com', 'dash_sec': 60, 'dash_days': 7, 'rep_dir': '', 'rep_auto': True, 'rep_min': 60,
       'mail_on': True, 'mail_to': '', 'mail_server': 'smtp.gmail.com', 'mail_port': 587, 'mail_user': '', 'mail_pass': '', 'mail_time': '20:00', 'mail_last': ''}
local_migrate()
cfg.update(load_json(CFG_FILE, {}))
if 'reportindex=1839' in str(cfg.get('list_url', '')).lower(): cfg['list_url'] = 'https://mydecibel.com/EDM/Originate.aspx?AR=none&ReportIndex=278'      # old Attendance Register link -> new employee report (ReportIndex=278)
cfg['list_url'] = cfg.get('list_url', '').replace('CustomAttendanceReport.aspx?&ReportIndex', 'CustomAttendanceReport.aspx?ReportIndex')   # old saved link -> link of the steps file
for _k, _v in (('wh_url', 'https://mydecibel.com/TMS/OriginateAt02.aspx?AR=none&ReportIndex=846'), ('lb_url', 'https://mydecibel.com/TMS/OriginateAt02.aspx?AR=none&ReportIndex=39')):
    if not str(cfg.get(_k, '')).strip(): cfg[_k] = _v                                  # saved empty by the older version -> the real link
if not cfg.get('dc_user') or not cfg.get('dc_pass'): cfg['dc_user'], cfg['dc_pass'] = 'ST.404473', ''                   # User ID / Password of step 2
if not cfg.get('machines'):                                                   # first run, or settings of the older version (fixed IN / OUT rows)
    old, ms = cfg.get('rows') or {}, []
    for m in _default_machines():
        r = old.get(m['name'], {})
        on = bool(r.get('ip')) if m['name'].startswith('IN') else r.get('on', True)
        ms.append({'name': m['name'], 'ip': r.get('ip', ''), 'on': on})
    cfg['machines'] = ms
_blank_user = lambda: {'id': '', 'pw': '', 'active': True}
if not isinstance(cfg.get('dc_admin_user'), dict):                            # older settings: the Admin was one of the 5 slots -> now a separate entry on top
    _old = cfg.get('dc_users') or []
    try: _ai = int(cfg.get('dc_admin', 0))
    except Exception: _ai = 0
    _ad = _old[_ai] if 0 <= _ai < len(_old) else {}
    cfg['dc_admin_user'] = {'id': _ad.get('id') or cfg.get('dc_user', ''), 'pw': _ad.get('pw') or cfg.get('dc_pass', '')}
    cfg['dc_users'] = [u for k, u in enumerate(_old) if k != _ai and (u.get('id') or u.get('pw'))]
cfg['dc_users'] = (list(cfg.get('dc_users') or []) + [_blank_user() for _ in range(5)])[:5]          # up to 5 normal users, besides the Admin
for _m in cfg['machines']: _m.setdefault('logs', bool(_m.get('on', True)))      # older settings: the punch logs follow the old tick


def norm(s):
    """Employee IDs from the list and from the machines are compared in this form (spaces, '.0' and leading zeros ignored)."""
    s = str(s if s is not None else '').strip()
    if s.endswith('.0'): s = s[:-2]
    return s.lstrip('0') or ('0' if s else '')


# ---------------------------------------------------------------- shared users + activity (ONE folder that every PC uses)
# Users (sign-up, approval, Active, passwords as hashes) and the activity records live in the "shared data folder". When the exe runs on more than one PC, all of them point
# to the same folder (a network share), so a user signs up ONCE and can sign in on every PC. Set SHARED_DEFAULT before building the exe and no PC needs any setup.
SHARE_USER_DEFAULT = ''      # optional: the Windows account that is allowed into the locked folder (built into the exe) - or set it in the Admin setup / Users panel
SHARE_PASS_DEFAULT = ''      # and its password (a setup file / the Admin setup can also set it, so nothing has to be typed here)
SHARED_DEFAULT = r'\\STPL-BACKUP\HR-Time Office_Share Folder$'      # the server folder of this company (a folder saved on a PC / setup file only replaces it when it is the same server)


def unc_path(path):
    """'Y:\\folder' of a mapped network drive -> '\\\\server\\share\\folder', which works even when the drive letter is not connected. Any other path stays as it is."""
    if os.name != 'nt' or not re.match(r'^[A-Za-z]:', path): return path
    remote = ''
    try:
        import ctypes
        buf, n = ctypes.create_unicode_buffer(1024), ctypes.c_ulong(1024)
        if ctypes.windll.mpr.WNetGetConnectionW(path[:2], buf, ctypes.byref(n)) in (0, 1201): remote = buf.value      # 1201 = remembered drive, not connected now
    except Exception: pass
    if not remote:                                                                    # 'Run as administrator' does not see the drive letter: read the saved mapping
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, 'Network\\' + path[0].upper()) as k: remote = winreg.QueryValueEx(k, 'RemotePath')[0]
        except Exception: pass
    return remote.rstrip('\\') + (path[2:] or '\\') if remote.startswith('\\\\') else path


def shared_dir():
    d = (cfg.get('shared_dir') or SHARED_DEFAULT or '').strip() or os.path.join(APP, 'Shared')
    u = unc_path(d)
    if u != d and os.path.isdir(u):                                                   # remember the full server path on this PC from now on
        d = u
        if cfg.get('shared_dir'): set_shared_dir(u)
    try: os.makedirs(d, exist_ok=True)
    except OSError: pass
    return d


def set_shared_dir(d):
    cfg['shared_dir'] = unc_path(str(d).strip()); save_json(CFG_FILE, cfg)


def shared_is_set(): return bool((cfg.get('shared_dir') or SHARED_DEFAULT or '').strip())


def on_network(path):
    """True when the path is on a network share (a UNC path or a mapped network drive)."""
    try: return unc_path(os.path.abspath(path)).startswith('\\\\')
    except Exception: return False


def _obf(text, enc):
    """Not shown in clear in the settings / setup file (a light cover, not encryption: the exe has to be able to read it)."""
    k = hashlib.sha256(b'LeaveUploader-share-login|' + PW_SALT).digest()
    if enc: return base64.b64encode(bytes(c ^ k[i % 32] for i, c in enumerate(str(text).encode('utf-8')))).decode('ascii')
    return bytes(c ^ k[i % 32] for i, c in enumerate(base64.b64decode(text))).decode('utf-8')


def share_login():
    """(account, password) that unlocks the data folder on the server. ('', '') = the folder needs no extra login (Windows login of the user is used)."""
    u = (cfg.get('share_user') or SHARE_USER_DEFAULT or '').strip()
    try: p = _obf(cfg['share_pw'], False) if cfg.get('share_pw') else SHARE_PASS_DEFAULT
    except Exception: p = SHARE_PASS_DEFAULT
    return u, p


def set_share_login(user, pw):
    cfg['share_user'] = str(user or '').strip(); cfg['share_pw'] = _obf(pw, True) if pw else ''; save_json(CFG_FILE, cfg)


def _share_root(path):
    m = re.match(r'^(\\\\[^\\]+\\[^\\]+)', unc_path(str(path or '').strip()))
    return m.group(1) if m else ''


def _share_err(rc):
    return {1219: 'Windows already has a connection to this server with another account (for example the mapped drive Z:). Write the SERVER NAME instead of the IP address in the folder path (or the IP instead of the name), or disconnect the other drive.',
            1326: 'The folder account or its password is wrong.', 86: 'The folder account or its password is wrong.', 1244: 'The server wants a login.',
            53: 'The server or the share was not found (check the path and the network).', 67: 'The share name was not found on the server.', 5: 'Access denied for the folder account.',
            1203: 'The server was not found.', 1222: 'There is no network connection.'}.get(rc, f'Windows could not connect to the folder (error {rc}).')


def share_connect(path=None, force=False):
    """Logs in to the share of the data folder with the folder account - the same as typing the folder password - before the folder is used. -> (ok, message).
    Nothing to do when no folder account is set, when the folder is open already, or when this is not Windows."""
    u, pw = share_login(); path = path or (shared_dir() if shared_is_set() else '')
    if not u or not path or os.name != 'nt': return True, ''
    root = _share_root(path)
    if not root: return True, ''
    try:
        if not force and os.path.isdir(path): return True, ''
    except OSError: pass
    try:
        import ctypes
        from ctypes import wintypes

        class NETRESOURCE(ctypes.Structure):
            _fields_ = [('dwScope', wintypes.DWORD), ('dwType', wintypes.DWORD), ('dwDisplayType', wintypes.DWORD), ('dwUsage', wintypes.DWORD), ('lpLocalName', wintypes.LPWSTR),
                        ('lpRemoteName', wintypes.LPWSTR), ('lpComment', wintypes.LPWSTR), ('lpProvider', wintypes.LPWSTR)]
        mpr = ctypes.WinDLL('mpr')
        mpr.WNetAddConnection2W.argtypes = [ctypes.POINTER(NETRESOURCE), wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD]
        mpr.WNetCancelConnection2W.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.BOOL]
        nr = NETRESOURCE(); nr.dwType = 1; nr.lpRemoteName = root                  # RESOURCETYPE_DISK, no drive letter: only this program uses the connection
        try: mpr.WNetCancelConnection2W(root, 0, True)                              # an old connection (lost / with a wrong password) is dropped first
        except Exception: pass
        rc = mpr.WNetAddConnection2W(ctypes.byref(nr), pw, u, 0)
    except Exception as e: return False, f'The folder could not be unlocked: {e}'
    if rc == 0 or (rc == 1219 and os.path.isdir(path)): return True, ''
    log(f'Folder login failed ({rc}) for {root}'); return False, _share_err(rc)


def auto_link():
    """The exe lies in the access folder (a network folder): the data folder is  <exe folder>\\Data  - nobody types a path and no setup file is needed.
    The data of an older server folder is copied once. Returns a message for the sign-in page or ''."""
    try:
        base = app_dir()
        if not on_network(base): return ''
        cand = os.path.join(base, 'Data')
        if not os.path.isdir(cand) and os.path.exists(os.path.join(base, 'users.json')): cand = base      # the data already lies beside the exe
        cand = unc_path(cand)
        same = lambda a, b: os.path.normcase(os.path.normpath(a)) == os.path.normcase(os.path.normpath(b))
        if cfg.get('shared_dir') and same(cfg['shared_dir'], cand): return ''
        os.makedirs(cand, exist_ok=True)
        msg, old = '', (shared_dir() if shared_is_set() else '')
        if old and not same(old, cand) and not os.path.exists(os.path.join(cand, 'users.json')) and os.path.exists(os.path.join(old, 'users.json')):
            for fn in ('users.json', 'users.json.bak', 'keys.json', 'keys.json.bak', 'activity.jsonl', 'mail_state.json'):                 # first start in the access folder: the older data comes along
                if os.path.exists(os.path.join(old, fn)): shutil.copy2(os.path.join(old, fn), os.path.join(cand, fn))
            msg = 'The users and records of the older data folder were copied into the access folder.'; log(f'Data copied from {old} to {cand}')
        pinned = cfg.get('server_id', '')
        if pinned and folder_server_id(cand) != pinned:
            log(f'Access folder ignored (not the registered data): {cand}')
            return 'The exe lies in a folder whose data is not the data registered on this PC, so it was ignored.'
        set_shared_dir(cand); log(f'Data folder linked automatically: {cand}')
        return msg
    except Exception as e:
        log(f'Auto link: {e}'); return ''


def setup_this_pc():
    """First start from the access folder on a PC: asks once, then puts a "Leave Uploader" shortcut to THIS exe on the Desktop (the exe stays in the access folder, so every PC always runs the newest one)."""
    import sys, subprocess
    try:
        if not getattr(sys, 'frozen', False) or cfg.get('pc_setup') or not on_network(app_dir()): return
        if not messagebox.askyesno('Set up this PC', 'This PC is not set up yet.\n\nSet it up now?\nThe access folder is remembered on this PC and a "Leave Uploader" shortcut is put on the Desktop.', parent=root): return
        exe = unc_path(sys.executable).replace("'", "''")
        ps = ("$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Desktop')+'\\Leave Uploader.lnk'); "
              f"$s.TargetPath='{exe}'; $s.WorkingDirectory='{APP}'; $s.IconLocation='{exe},0'; $s.Save()")
        subprocess.run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', ps], creationflags=0x08000000, timeout=40)
        cfg['pc_setup'] = True; save_json(CFG_FILE, cfg); log('This PC was set up from the access folder (Desktop shortcut created).')
        messagebox.showinfo('Set up this PC', 'Done. Next time open "Leave Uploader" from the Desktop.', parent=root)
    except Exception as e: log(f'Set up this PC: {e}')


def shared_test(path):
    """Tries to write / read / delete a small file in the folder -> (True, '') or (False, reason)."""
    path = str(path or '').strip().strip('"').strip("'")
    if not path: return False, 'Enter the path of the server folder.'
    try:
        os.makedirs(path, exist_ok=True); t = os.path.join(path, f'_test_{os.getpid()}.tmp')
        with open(t, 'w') as f: f.write('ok')
        with open(t) as f: assert f.read() == 'ok'
        os.remove(t)
    except Exception as e: return False, f'This folder cannot be used: {e}'
    return True, ''


def folder_server_id(path):
    """Identity of the server folder. '' = folder has no identity yet, None = cannot be read. (Encrypted folder: kept readable in keys.json.)"""
    k = _load_keys(os.path.join(path, 'keys.json')) or _load_keys(os.path.join(path, 'keys.json.bak'))
    if k is not None: return str(k.get('server_id', ''))
    try: return str(((_read_file(os.path.join(path, 'users.json')).get('settings')) or {}).get('server_id', ''))
    except Exception: return None


def shared_apply(path, user=None, pw=None):
    """Test the folder, remember it on this PC, open (or create) the user list in it -> (ok, message).
    Once this PC is registered with a server, only that server's folder (or the same data moved to a new place) is accepted - never another folder."""
    path = str(path or '').strip().strip('"').strip("'")
    keep = (cfg.get('share_user'), cfg.get('share_pw'))
    if user is not None and (user.strip() or pw):                                  # a folder account was typed: the folder is unlocked with it
        set_share_login(user or cfg.get('share_user', ''), pw if pw else (_obf(cfg['share_pw'], False) if cfg.get('share_pw') else ''))
    ok, msg = share_connect(path, True)
    if ok: ok, msg = shared_test(path)
    if not ok:
        cfg['share_user'], cfg['share_pw'] = keep; save_json(CFG_FILE, cfg); return False, msg
    pinned, old = cfg.get('server_id', ''), (shared_dir() if shared_is_set() else '')
    same = bool(old) and os.path.normcase(os.path.normpath(unc_path(path))) == os.path.normcase(os.path.normpath(old))
    moving = bool(pinned) and not same
    if moving:
        newu = os.path.join(path, 'users.json')
        if not os.path.exists(newu):                                                  # the Admin moves the server: the data of the registered folder is copied first
            try:
                for fn in ('users.json', 'users.json.bak', 'keys.json', 'keys.json.bak', 'activity.jsonl', 'mail_state.json'):
                    if os.path.exists(os.path.join(old, fn)): shutil.copy2(os.path.join(old, fn), os.path.join(path, fn))
            except Exception as e: return False, f'The data of the registered server folder could not be copied to this folder: {e}'
        if folder_server_id(path) != pinned:
            return False, 'This is not the registered server folder. This PC can only work with the server folder that the Admin registered (or a copy of that same folder).'
        _mv = {'path': unc_path(path), 'by': SESSION.get('id', ''), 'on': _now()}
        try:                                                                          # written in the OLD folder: every other PC follows by itself
            if _crypto_on(): keys_update(lambda k: k.__setitem__('moved_to', _mv))
            else: users_update(lambda d: d.setdefault('settings', {}).__setitem__('moved_to', _mv))
        except Exception: pass
    set_shared_dir(path); _KEYS_SEEN[0] = False
    try:
        if moving and _crypto_on(): keys_update(lambda k: k.pop('moved_to', None))
        elif moving: users_update(lambda d: d.setdefault('settings', {}).pop('moved_to', None))
        try: n = len(users_read()['users'])
        except NeedSignIn: n = len((keys_read() or {}).get('slots') or {})
    except Exception as e: return False, f'The folder works but the user list could not be opened: {e}'
    ok, msg = server_check()
    if not ok: return False, msg
    return True, f'Connected to the server folder. {n} user(s) found.' + (' Every other PC follows to the new folder automatically.' if moving else '')


def app_dir():
    import sys
    return os.path.dirname(os.path.abspath(sys.executable if getattr(sys, 'frozen', False) else __file__))


def setup_import():
    """A setup file (*.lus) made by the Admin, lying beside the exe (or given as an argument), tells this PC which server folder to use. Returns a message or ''."""
    import glob, sys
    files = [a for a in sys.argv[1:] if a.lower().endswith('.lus') and os.path.isfile(a)] + sorted(glob.glob(os.path.join(app_dir(), '*.lus')))
    for p in files:
        d = load_json(p, None)
        if not isinstance(d, dict) or d.get('type') != 'LeaveUploaderSetup' or not str(d.get('server_folder', '')).strip(): continue
        path = str(d['server_folder']).strip()
        if shared_is_set() and os.path.normcase(os.path.normpath(shared_dir())) == os.path.normcase(os.path.normpath(path)): return ''
        pinned = cfg.get('server_id', '')
        if pinned and d.get('share_user') and not cfg.get('share_user'): cfg['share_user'], cfg['share_pw'] = str(d['share_user']), str(d.get('share_pw', '')); share_connect(path, True)
        if pinned and folder_server_id(path) != pinned:                              # this PC is registered with ONE server: a setup file of another (or unreachable) folder is ignored
            log(f'Setup file ignored (not the registered server folder): {path}')
            return 'A setup file for a different server folder was ignored. This PC stays connected to the registered server folder only.'
        if d.get('server_id') and not pinned: cfg['server_id'] = str(d['server_id'])   # a new PC is tied to the Admin's server from the setup file
        if d.get('share_user'): cfg['share_user'], cfg['share_pw'] = str(d['share_user']), str(d.get('share_pw', ''))
        set_shared_dir(path); log(f'Server folder set from the setup file: {path}')
        ok, msg = share_connect(path, True)
        if ok: ok, msg = shared_test(path)
        return 'This PC was set up from the Admin setup file.' + ('' if ok else ' The server folder is not reachable right now.')
    return ''


class _FLock:
    """Tiny lock file so two PCs never write the same shared file at the same moment."""
    def __init__(self, path): self.p = path + '.lock'

    def __enter__(self):
        t0 = time.time()
        while True:
            try: os.close(os.open(self.p, os.O_CREAT | os.O_EXCL | os.O_WRONLY)); return self
            except FileExistsError:
                try:
                    if time.time() - os.path.getmtime(self.p) > 20: os.remove(self.p); continue          # left behind by a PC that closed in the middle
                except OSError: pass
                if time.time() - t0 > 12: raise TimeoutError('the shared data file is busy - try again')
                time.sleep(0.1)

    def __exit__(self, *a):
        try: os.remove(self.p)
        except OSError: pass


def nz(t):
    """Invisible characters / non-breaking spaces / full-width letters copied with an ID or password do not matter."""
    import unicodedata
    t = unicodedata.normalize('NFKC', str(t or '')).replace('\u00a0', ' ')
    return ''.join(c for c in t if c not in '\u200b\u200c\u200d\u200e\u200f\ufeff').strip()


def uid_norm(s):
    t = nz(s).upper().replace(' ', '')
    return 'ST.' + t[2:] if re.fullmatch(r'ST[0-9]+', t) else t                                  # ST404473 -> ST.404473


def uid_ok(t): return bool(re.fullmatch(r'ST\.[0-9A-Z]{3,12}', t))


def ukey(uid): return uid_norm(uid).lower()


def _now(): return datetime.now().strftime('%Y-%m-%d %H:%M:%S')


def _new_user(uid, name, pw, role, status, active):
    salt = os.urandom(16)
    return {'id': uid, 'name': name, 'salt': salt.hex(), 'hash': _hash(nz(pw), salt), 'role': role, 'status': status, 'active': bool(active), 'requested': _now(), 'decided_by': '', 'decided_on': ''}


def _users_file(): return os.path.join(shared_dir(), 'users.json')


def _migrate():
    """First start on a new data folder: the Admin + users of the older version (Sourcing > Login) are carried over, so nobody has to sign up again."""
    users, a = {}, cfg.get('dc_admin_user') or {}
    if a.get('id') and a.get('pw'): users[ukey(a['id'])] = _new_user(uid_norm(a['id']), uid_norm(a['id']), a['pw'], 'admin', 'approved', True)
    for u in cfg.get('dc_users') or []:
        if u.get('id') and u.get('pw') and ukey(u['id']) not in users: users[ukey(u['id'])] = _new_user(uid_norm(u['id']), uid_norm(u['id']), u['pw'], 'user', 'approved', u.get('active', True))
    return {'users': users, 'settings': {'server_id': uuid.uuid4().hex}}


_SEAL_KEY = hashlib.sha256(b'LeaveUploader-data-seal-v1|' + PW_SALT).digest()          # built into the exe


def _seal_of(obj):
    return hmac.new(_SEAL_KEY, json.dumps(obj, sort_keys=True, ensure_ascii=False, separators=(',', ':')).encode('utf-8'), hashlib.sha256).hexdigest()


def _tamper_note(p, msg):
    try:
        with open(os.path.join(os.path.dirname(p), 'tamper.log'), 'a', encoding='utf-8') as f: f.write(f'{_now()}  {socket.gethostname()}  {SESSION.get("id", "")}  {msg}\n')
    except Exception: pass
    log(f'DATA WARNING: {msg}')


def _backup_files(p):
    d, stem = os.path.join(os.path.dirname(p), 'Backup'), os.path.splitext(os.path.basename(p))[0]
    try: return [os.path.join(d, x) for x in sorted(os.listdir(d), reverse=True) if x.startswith(stem + '_') and x.endswith('.json')]
    except OSError: return []


# ---------------------------------------------------------------- encrypted data: every file in the Data folder is AES-256-GCM encrypted with ONE data key (DK).
# DK is never stored in the clear: keys.json holds one "slot" per user = DK locked with a key made from THAT user's password (scrypt).
# Only a user who signs in with his own password can open DK; nobody can read the Data files with Explorer / Notepad / a copy of the folder.
CRY = {'dk': None}                                                                     # the data key of this signed-in session (memory only)
_KEYS_SEEN = [False]


class NeedSignIn(Exception): pass


def _crypto_ok():
    try:
        from cryptography.hazmat.primitives.ciphers.aead import AESGCM  # noqa: F401
        from cryptography.hazmat.primitives.asymmetric.x25519 import X25519PrivateKey  # noqa: F401
        return hasattr(hashlib, 'scrypt')
    except Exception: return False


def _b64(b): return base64.b64encode(b).decode('ascii')


def _ub64(t): return base64.b64decode(t)


def _kek(pw, salt): return hashlib.scrypt(nz(pw).encode('utf-8'), salt=salt, n=2 ** 14, r=8, p=1, maxmem=64 * 1024 * 1024, dklen=32)


def _hk(secret):
    from cryptography.hazmat.primitives import hashes
    from cryptography.hazmat.primitives.kdf.hkdf import HKDF
    return HKDF(algorithm=hashes.SHA256(), length=32, salt=None, info=b'LeaveUploader-slot-v2').derive(secret)


def _enc(key, data):
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    n = os.urandom(12); return _b64(n), _b64(AESGCM(key).encrypt(n, data, None))


def _dec(key, n, c):
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    return AESGCM(key).decrypt(_ub64(n), _ub64(c), None)


def _keys_file(): return os.path.join(shared_dir(), 'keys.json')


def _crypto_on():
    """True when this data folder is encrypted (keys.json exists). Once seen it stays True for this run."""
    if _KEYS_SEEN[0]: return True
    try:
        if os.path.exists(_keys_file()) or os.path.exists(_keys_file() + '.bak'): _KEYS_SEEN[0] = True
    except Exception: pass
    return _KEYS_SEEN[0]


def _load_keys(path):
    try:
        with open(path, encoding='utf-8') as f: d = json.load(f)
    except Exception: return None
    if not isinstance(d, dict): return None
    seal = d.pop('_seal', None)
    return d if seal and hmac.compare_digest(str(seal), _seal_of(d)) else None


def keys_read():
    p = _keys_file()
    for c in (p, p + '.bak'):
        d = _load_keys(c)
        if d is not None: return d
    return None


def _keys_write(k):
    p = _keys_file(); body = {x: v for x, v in k.items() if x != '_seal'}; out = dict(body); out['_seal'] = _seal_of(body)
    tmp = p + '.tmp'
    with open(tmp, 'w', encoding='utf-8') as f: json.dump(out, f, indent=1)
    if _load_keys(p) is not None:
        try:
            shutil.copyfile(p, p + '.bak'); bd = os.path.join(os.path.dirname(p), 'Backup'); os.makedirs(bd, exist_ok=True)
            bf = os.path.join(bd, f'keys_{datetime.now():%Y%m%d}.json')
            if not os.path.exists(bf): shutil.copyfile(p, bf)
        except OSError: pass
    os.replace(tmp, p); _KEYS_SEEN[0] = True


def keys_update(fn):
    p = _keys_file()
    with _FLock(p):
        k = keys_read() or {'v': 2, 'slots': {}, 'pending': {}}
        res = fn(k); _keys_write(k)
    return res


def _pw_slot(dk, uid, pw):
    salt = os.urandom(16); n, w = _enc(_kek(pw, salt), dk)
    return {'t': 'pw', 'id': uid_norm(uid), 's': _b64(salt), 'n': n, 'w': w}


def _rec_key_new():
    import secrets
    t = secrets.token_hex(10).upper(); return '-'.join(t[i:i + 4] for i in range(0, 20, 4))


def _rec_norm(t): return re.sub(r'[^0-9A-F]', '', str(t).upper())


def _rec_slot(dk, rkey):
    salt = os.urandom(16); n, w = _enc(_kek(_rec_norm(rkey), salt), dk)
    return {'s': _b64(salt), 'n': n, 'w': w}


def crypto_open(uid, pw):
    """Opens the data key with the password of THIS user -> (True, '') or (False, reason). Reasons: 'unknown', 'pending', 'rejected', 'wrong'."""
    k = keys_read() or {}; uk = ukey(uid); sl = (k.get('slots') or {}).get(uk)
    if not sl:
        if uk in (k.get('pending') or {}): return False, 'pending'
        if uk in (k.get('rejected') or {}): return False, 'rejected'
        return False, 'unknown'
    try:
        t = sl.get('t')
        if t == 'pw': dk = _dec(_kek(pw, _ub64(sl['s'])), sl['n'], sl['w'])
        elif t == 'box':                                                               # approved by the Admin, first sign-in of the user
            from cryptography.hazmat.primitives.asymmetric.x25519 import X25519PrivateKey, X25519PublicKey
            priv = X25519PrivateKey.from_private_bytes(_dec(_kek(pw, _ub64(sl['s'])), sl['pn'], sl['pc']))
            dk = _dec(_hk(priv.exchange(X25519PublicKey.from_public_bytes(_ub64(sl['e'])))), sl['n'], sl['w'])
        elif t == 'mig':                                                               # carried over from the older version: the old password hash opens it once
            dk = _dec(_hk(bytes.fromhex(_hash(nz(pw), bytes.fromhex(sl['s'])))), sl['n'], sl['w'])
        else: return False, 'wrong'
    except Exception: return False, 'wrong'
    CRY['dk'] = dk
    if sl.get('t') != 'pw':                                                            # from now on this user's own password locks the key
        try: keys_update(lambda kk: kk['slots'].__setitem__(uk, _pw_slot(dk, sl.get('id') or uid, pw)))
        except Exception as e: log(f'Key slot could not be upgraded: {e}')
    return True, ''


def crypto_open_rec(rkey):
    k = keys_read() or {}; r = k.get('rec')
    if not r: return False, 'wrong'
    try: CRY['dk'] = _dec(_kek(_rec_norm(rkey), _ub64(r['s'])), r['n'], r['w'])
    except Exception: return False, 'wrong'
    return True, ''


def crypto_set_pw(uid, new):
    """Locks the data key with a NEW password of this user (needs the data key = a signed-in session)."""
    dk = CRY['dk']
    if not dk: raise NeedSignIn('sign in first')
    uk = ukey(uid); keys_update(lambda kk: kk.setdefault('slots', {}).__setitem__(uk, _pw_slot(dk, uid, new)))


def crypto_signup_pending(uid, name, pw):
    """A new user (no access yet): his own key pair; the private key is locked with HIS password. The Admin approves -> DK is sent to his public key."""
    from cryptography.hazmat.primitives.asymmetric.x25519 import X25519PrivateKey
    from cryptography.hazmat.primitives.serialization import Encoding, PrivateFormat, PublicFormat, NoEncryption
    priv = X25519PrivateKey.generate()
    raw, pub = priv.private_bytes(Encoding.Raw, PrivateFormat.Raw, NoEncryption()), priv.public_key().public_bytes(Encoding.Raw, PublicFormat.Raw)
    salt = os.urandom(16); pn, pc = _enc(_kek(pw, salt), raw)
    keys_update(lambda k: k.setdefault('pending', {}).__setitem__(ukey(uid), {'id': uid_norm(uid), 'name': name, 's': _b64(salt), 'pub': _b64(pub), 'pn': pn, 'pc': pc, 'requested': _now()}))


def crypto_grant(uid):
    """The Admin approves a request: the data key is locked for that user's public key. Needs the data key (Admin signed in)."""
    dk = CRY['dk']
    if not dk: raise NeedSignIn('sign in first')
    uk = ukey(uid)

    def fn(k):
        pv = (k.get('pending') or {}).get(uk)
        if not pv: return False
        if pv.get('legacy'):
            n, w = _enc(_hk(bytes.fromhex(pv['legacy']['h'])), dk); sl = {'t': 'mig', 'id': pv['id'], 's': pv['legacy']['s'], 'n': n, 'w': w}
        else:
            from cryptography.hazmat.primitives.asymmetric.x25519 import X25519PrivateKey, X25519PublicKey
            from cryptography.hazmat.primitives.serialization import Encoding, PublicFormat
            eph = X25519PrivateKey.generate()
            n, w = _enc(_hk(eph.exchange(X25519PublicKey.from_public_bytes(_ub64(pv['pub'])))), dk)
            sl = {'t': 'box', 'id': pv['id'], 's': pv['s'], 'pn': pv['pn'], 'pc': pv['pc'], 'e': _b64(eph.public_key().public_bytes(Encoding.Raw, PublicFormat.Raw)), 'n': n, 'w': w}
        k.setdefault('slots', {})[uk] = sl; k['pending'].pop(uk, None); (k.get('rejected') or {}).pop(uk, None); return True
    return keys_update(fn)


def crypto_reject(uid):
    uk = ukey(uid)
    def fn(k): k.get('pending', {}).pop(uk, None); k.setdefault('rejected', {})[uk] = _now()
    keys_update(fn)


def crypto_bootstrap(entries, server_id=None):
    """New data folder: makes the data key + the first users. entries = [(uid, name, password, role, status, active)] -> the RECOVERY KEY (shown once)."""
    dk = os.urandom(32); CRY['dk'] = dk; rkey = _rec_key_new(); users = {}
    k = {'v': 2, 'server_id': server_id or uuid.uuid4().hex, 'slots': {}, 'pending': {}, 'rec': _rec_slot(dk, rkey)}
    for uid, name, pw, role, status, active in entries:
        users[ukey(uid)] = _new_user(uid_norm(uid), name, pw, role, status, active)
        if status == 'approved': k['slots'][ukey(uid)] = _pw_slot(dk, uid, pw)
    os.makedirs(shared_dir(), exist_ok=True); _keys_write(k)                           # keys first, then the (now encrypted) user file
    _write_file(_users_file(), {'users': users, 'settings': {'server_id': k['server_id']}})
    return rkey


def crypto_migrate(adm_uid, adm_pw, d):
    """The Admin signs in on data of the older (readable) version: everything is encrypted now. d = the user list read before. -> the RECOVERY KEY."""
    p = _users_file(); uk_adm = ukey(adm_uid)
    dk = os.urandom(32); CRY['dk'] = dk; rkey = _rec_key_new()
    k = {'v': 2, 'server_id': (d.get('settings') or {}).get('server_id') or uuid.uuid4().hex, 'slots': {}, 'pending': {}, 'rec': _rec_slot(dk, rkey), 'migrating': True}
    for uk, u in d['users'].items():
        st, has = u.get('status'), bool(u.get('salt') and u.get('hash'))
        if uk == uk_adm: k['slots'][uk] = _pw_slot(dk, u['id'], adm_pw)
        elif st == 'approved' and has:
            n, w = _enc(_hk(bytes.fromhex(u['hash'])), dk); k['slots'][uk] = {'t': 'mig', 'id': u['id'], 's': u['salt'], 'n': n, 'w': w}
        elif st == 'pending' and has: k['pending'][uk] = {'id': u['id'], 'name': u.get('name', ''), 'legacy': {'s': u['salt'], 'h': u['hash']}, 'requested': u.get('requested', _now())}
    _keys_write(k)
    base = os.path.dirname(p); marker = os.path.join(base, '.sealed')
    d2 = {x: v for x, v in d.items()}
    _write_file(p, d2)                                                                  # users.json (+ .bak + Backup copy) encrypted
    bd = os.path.join(base, 'Backup')
    if os.path.isdir(bd):
        for x in os.listdir(bd):
            f = os.path.join(bd, x)
            try:
                if x.startswith('keys_'): continue
                with open(f, encoding='utf-8') as fh: raw = json.load(fh)
                if isinstance(raw, dict) and 'c' not in raw: raw.pop('_seal', None); _dump_sealed(f, raw)
            except Exception:
                try: os.remove(f)
                except OSError: pass
    ap = os.path.join(base, 'activity.jsonl')                                           # the records: every line encrypted
    if os.path.exists(ap):
        out = []
        with open(ap, encoding='utf-8') as fh:
            for ln in fh:
                try: r = json.loads(ln)
                except ValueError: continue
                if 'c' in r and 'n' in r: out.append(ln.strip()); continue
                r.pop('_s', None); n, c = _enc(dk, json.dumps(r, ensure_ascii=False).encode('utf-8')); out.append(json.dumps({'n': n, 'c': c}))
        with _FLock(ap):
            with open(ap + '.tmp', 'w', encoding='utf-8') as fh: fh.write(''.join(x + '\n' for x in out))
            os.replace(ap + '.tmp', ap)
    mp = os.path.join(base, 'mail_state.json')
    if os.path.exists(mp): _mail_save(mp, load_json(mp, {}))
    keys_update(lambda kk: kk.pop('migrating', None))
    log('The data folder was encrypted (every user now opens it with his own password).')
    return rkey


def _load_sealed(path, marker):
    """The document of a file, or None when it was changed, damaged or does not exist (encrypted file -> needs the data key of the signed-in user)."""
    try:
        with open(path, encoding='utf-8') as f: d = json.load(f)
    except Exception: return None
    if not isinstance(d, dict): return None
    if 'c' in d and 'n' in d:
        if not CRY['dk']: raise NeedSignIn('Sign in first.')
        try:
            body = json.loads(_dec(CRY['dk'], d['n'], d['c']).decode('utf-8'))
            return body if isinstance(body, dict) else None
        except Exception: return None
    if _crypto_on() and not (keys_read() or {}).get('migrating'): return None          # in an encrypted folder a readable file is never accepted
    seal = d.pop('_seal', None)
    if seal is None: return d if not os.path.exists(marker) else None                # a file of the older version is accepted only until the first sealed save
    return d if hmac.compare_digest(str(seal), _seal_of(d)) else None


def _read_file(p):
    """users.json is sealed with a signature: a file that somebody edited (role, active, password hash ...) is refused and the last good copy comes back."""
    marker = os.path.join(os.path.dirname(p), '.sealed')
    for i, c in enumerate([p, p + '.bak'] + _backup_files(p)):
        d = _load_sealed(c, marker)
        if d is not None:
            if i:
                _tamper_note(p, f'{os.path.basename(p)} was changed, damaged or missing - the copy {os.path.basename(c)} was put back')
                try: shutil.copyfile(c, p)
                except OSError: pass
            d.setdefault('users', {}); return d
    raise ValueError(f'the user file was changed or damaged and no good copy was found: {p}')


def _dump_sealed(path, body):
    body = {k: v for k, v in body.items() if k != '_seal'}
    if _crypto_on():
        if not CRY['dk']: raise NeedSignIn('Sign in first.')
        n, c = _enc(CRY['dk'], json.dumps(body, ensure_ascii=False).encode('utf-8')); out = {'v': 2, 'n': n, 'c': c}
    else:
        out = dict(body); out['_seal'] = _seal_of(body)
    tmp = path + '.tmp'
    with open(tmp, 'w', encoding='utf-8') as f: json.dump(out, f, indent=1)
    os.replace(tmp, path)


def _write_file(p, d):
    marker = os.path.join(os.path.dirname(p), '.sealed')
    cur = _load_sealed(p, marker)                                                     # only a file that is still good becomes a backup (a changed file never overwrites a good copy)
    if cur is not None:
        try:                                                                          # one copy per day, the last 30 days are kept (Backup folder next to users.json)
            bd = os.path.join(os.path.dirname(p), 'Backup'); os.makedirs(bd, exist_ok=True)
            bf = os.path.join(bd, f'{os.path.splitext(os.path.basename(p))[0]}_{datetime.now():%Y%m%d}.json')
            if not os.path.exists(bf): _dump_sealed(bf, cur)
            for x in sorted(os.listdir(bd))[:-30]: os.remove(os.path.join(bd, x))
        except OSError: pass
    _dump_sealed(p, d)
    try: _dump_sealed(p + '.bak', d)                                                  # a second copy of the newest version: if users.json is changed or deleted, this one comes back
    except OSError: pass
    try:
        if not os.path.exists(marker): open(marker, 'w').close()
    except OSError: pass


def _legacy_cfg_users():
    a, out = cfg.get('dc_admin_user') or {}, [u for u in (cfg.get('dc_users') or []) if u.get('id') and u.get('pw')]
    return bool((a.get('id') and a.get('pw')) or out)


def _users_doc(p):
    """The user list of an encrypted folder (needs the data key) + the requests that are still waiting for the Admin (they live in keys.json)."""
    if not CRY['dk']: raise NeedSignIn('Sign in first.')
    d = _read_file(p)
    for uk, pv in ((keys_read() or {}).get('pending') or {}).items():
        if uk not in d['users']: d['users'][uk] = {'id': pv['id'], 'name': pv.get('name', ''), 'salt': '', 'hash': '', 'role': 'user', 'status': 'pending', 'active': True, 'requested': pv.get('requested', ''), 'decided_by': '', 'decided_on': ''}
    return d


def users_read():
    p = _users_file()
    if not os.path.isdir(os.path.dirname(p)):
        raise OSError('the server folder is not reachable. Check the network, open the folder once in File Explorer, then sign in again.')
    if _crypto_on(): return _users_doc(p)
    if not os.path.exists(p):
        if _crypto_ok(): return _migrate() if _legacy_cfg_users() else {'users': {}, 'settings': {}}          # a new folder is not written here: the first sign-up / the older Admin's sign-in makes it
        with _FLock(p):
            if not os.path.exists(p): _write_file(p, _migrate())
    return _read_file(p)


def users_update(fn):
    """Locked read - change - write of the shared user file. fn(d) changes d and returns the result."""
    users_read(); p = _users_file()
    if not _crypto_on() and _crypto_ok() and not os.path.exists(p): raise OSError('This data folder is not set up yet. The Admin has to sign in first.')
    with _FLock(p):
        d = _users_doc(p) if _crypto_on() else _read_file(p); res = fn(d); _write_file(p, d)
    return res


def _pw_ok(rec, pw): return hmac.compare_digest(_hash(nz(pw), bytes.fromhex(rec['salt'])), rec['hash'])


def prot_info():
    """The protection password (set by the Admin only) lives in the shared file: {'salt','hash','set_by','set_on'} or None."""
    return (users_read().get('settings') or {}).get('prot')


def prot_set(new, by):
    def fn(d):
        salt = os.urandom(16); d.setdefault('settings', {})['prot'] = {'salt': salt.hex(), 'hash': _hash(nz(new), salt), 'set_by': by, 'set_on': _now()}
    users_update(fn)


def prot_ok(p):
    st = prot_info()
    return bool(st) and hmac.compare_digest(_hash(nz(p), bytes.fromhex(st['salt'])), st['hash'])


def _signup_crypto(uid, name, pw):
    uk = ukey(uid)
    if not _crypto_on():                                                              # a new data folder: the first user is the Admin and makes the keys
        if _legacy_cfg_users(): return False, 'The Admin of the older version has to sign in first (the users are carried over). Then you can sign up.'
        rkey = crypto_bootstrap([(uid_norm(uid), name, pw, 'admin', 'approved', True)])
        cfg['server_id'] = (keys_read() or {}).get('server_id', ''); save_json(CFG_FILE, cfg); CRY['dk'] = None
        return True, 'You are the first user, so this account is the Admin account. You can sign in now.\n\nRECOVERY KEY - write it down and keep it safe.\nIt is the only way back if the Admin password is forgotten:\n\n' + rkey
    k = keys_read() or {}
    if uk in (k.get('slots') or {}): return False, 'This User ID is already registered. Use Sign In (or Change password).'
    if uk in (k.get('pending') or {}): return False, 'A request for this User ID is already waiting for the Admin.'
    crypto_signup_pending(uid, name, pw)
    return True, 'Your request was sent to the Admin. You can sign in after the Admin approves it.'


def users_signup(uid, name, pw):
    if _crypto_ok() and (_crypto_on() or not os.path.exists(_users_file())): return _signup_crypto(uid, name, pw)
    def fn(d):
        u = d['users'].get(ukey(uid))
        if u and u.get('status') == 'approved': return False, 'This User ID is already registered. Use Sign In (or Change password).'
        if u and u.get('status') == 'pending': return False, 'A request for this User ID is already waiting for the Admin.'
        first = not any(x.get('role') == 'admin' and x.get('status') == 'approved' for x in d['users'].values())          # nobody is Admin yet: the first account becomes the Admin
        d['users'][ukey(uid)] = _new_user(uid, name, pw, 'admin' if first else 'user', 'approved' if first else 'pending', True)
        return True, ('You are the first user, so this account is the Admin account. You can sign in now.' if first else 'Your request was sent to the Admin. You can sign in after the Admin approves it.')
    return users_update(fn)


def users_signin(uid, pw):
    """-> (record, '', note) when the password is right, else (None, reason, ''). Reasons: unknown / pending / rejected / wrong.
    In an encrypted folder the password itself opens the data key (a wrong password simply cannot open it). note = a message to show once (recovery key)."""
    uk = ukey(uid)
    if _crypto_on():
        ok, why = crypto_open(uid, pw)
        if not ok: return None, why, ''
        d = users_read(); rec = d['users'].get(uk)
        if rec is None: CRY['dk'] = None; return None, 'unknown', ''
        if not rec.get('hash') or not _pw_ok(rec, pw):                                # first sign-in after the approval / a changed password: the check value is stored (self-healing)
            def fx(dd):
                u = dd['users'].get(uk)
                if u: salt = os.urandom(16); u['salt'], u['hash'] = salt.hex(), _hash(nz(pw), salt)
            try: users_update(fx); rec = users_read()['users'].get(uk) or rec
            except Exception as e: log(f'Password check value not stored: {e}')
        return rec, '', ''
    d = users_read(); rec = d['users'].get(uk)
    if rec is None: return None, 'unknown', ''
    ok = _pw_ok(rec, pw)
    if not ok and rec.get('role') == 'admin' and (check_password(pw) or check_master(pw)): ok = True      # way back in if the Admin password is forgotten: the program password
    if not ok: return None, 'wrong', ''
    note = ''
    if rec.get('role') == 'admin' and rec.get('status') == 'approved' and _pw_ok(rec, pw) and not _crypto_ok(): note = 'The data folder is NOT encrypted: ' + crypto_diag()
    elif _crypto_ok() and rec.get('role') == 'admin' and rec.get('status') == 'approved' and _pw_ok(rec, pw):          # data of the older version: the Admin's sign-in encrypts everything
        try:
            rkey = crypto_migrate(rec['id'], pw, d); rec = users_read()['users'].get(uk) or rec
            note = 'All data in the server folder is encrypted now. From now on everybody opens it with his own password.\n\nRECOVERY KEY - write it down and keep it safe.\nIt is the only way back if the Admin password is forgotten:\n\n' + rkey
        except Exception as e: log(f'Encryption of the data failed: {e}'); CRY['dk'] = None; note = f'The data folder could NOT be encrypted ({e}). It is still readable. Please send the log file to the program owner.'
    return rec, '', note


def users_decide(uid, approve, by):
    def fn(d):
        u = d['users'].get(ukey(uid))
        if u: u.update(status='approved' if approve else 'rejected', active=bool(approve) or u.get('active', True), decided_by=by, decided_on=_now())
    users_update(fn)
    if _crypto_on():
        if approve: crypto_grant(uid)
        else: crypto_reject(uid)


def users_make_admin(uid, by):
    """The Admin role moves to this user (there is always exactly one Admin): the new Admin is approved + active, the old Admin(s) become normal users."""
    def fn(d):
        u = d['users'].get(ukey(uid))
        if not u or u.get('status') != 'approved': return False
        for x in d['users'].values():
            if x.get('role') == 'admin': x['role'] = 'user'
        u.update(role='admin', active=True, decided_by=by, decided_on=_now()); return True
    return users_update(fn)


def users_set_active(uid, on):
    def fn(d):
        u = d['users'].get(ukey(uid))
        if u and u.get('role') != 'admin': u['active'] = bool(on)
    users_update(fn)


def users_set_pw(uid, new):
    if _crypto_on(): crypto_set_pw(uid, new)
    def fn(d):
        u = d['users'].get(ukey(uid))
        if u: salt = os.urandom(16); u['salt'], u['hash'] = salt.hex(), _hash(nz(new), salt)
    users_update(fn)


def users_change_pw(uid, old, new):
    if _crypto_on():
        k = keys_read() or {}; uk = ukey(uid)
        if uk in (k.get('pending') or {}): return False, 'This User ID is not approved yet.'
        if uk not in (k.get('slots') or {}): return False, 'This User ID is not registered (or not approved yet).'
        ok, why = crypto_open(uid, old)
        if not ok: return False, 'The old password is wrong.'
        crypto_set_pw(uid, new)
        def fx(d):
            u = d['users'].get(uk)
            if u: salt = os.urandom(16); u['salt'], u['hash'] = salt.hex(), _hash(nz(new), salt)
        try: users_update(fx)
        except Exception as e: log(f'Password check value not stored: {e}')
        if not SESSION.get('id'): CRY['dk'] = None                                       # at the sign-in page nobody is signed in
        return True, 'Your password was changed.'
    def fn(d):
        u = d['users'].get(ukey(uid))
        if not u or u.get('status') != 'approved': return False, 'This User ID is not registered (or not approved yet).'
        if not _pw_ok(u, old): return False, 'The old password is wrong.'
        salt = os.urandom(16); u['salt'], u['hash'] = salt.hex(), _hash(nz(new), salt); return True, 'Your password was changed.'
    return users_update(fn)


def admin_recover(uid, rkey, new):
    """Admin forgot the password: the RECOVERY KEY opens the data key once, the Admin gets a new password."""
    if not _crypto_on(): return False, 'The recovery key is only for the encrypted data folder.'
    ok, _w = crypto_open_rec(rkey)
    if not ok: return False, 'The recovery key is wrong.'
    try:
        rec = users_read()['users'].get(ukey(uid))
        if not rec or rec.get('role') != 'admin' or rec.get('status') != 'approved': return False, 'This is not the Admin User ID.'
        users_set_pw(uid, new)
    finally: CRY['dk'] = None
    return True, 'The Admin password was changed. Sign in with the new password.'


# ---------------------------------------------------------------- server identity: this PC works ONLY with the server folder that the Admin registered
SRV_LAST = {'code': ''}


def _srv_note(code, detail):
    """Why a sign-in was refused goes to server_check.log on this PC only - the sign-in screen never shows the folder name."""
    if code != 'S0': SRV_LAST['code'] = code
    try:
        with open(os.path.join(APP, 'server_check.log'), 'a', encoding='utf-8') as f: f.write(f'{_now()}  {code}  {detail}  | folder: {shared_dir()}\n')
    except Exception: pass


def _server_check_crypto():
    pinned = cfg.get('server_id', '')
    if not os.path.isdir(shared_dir()): _srv_note('S1', 'folder not reachable'); return False, 'The registered server folder is not reachable. Sign-in is not possible until it is reachable again. [S1]'
    k = keys_read()
    if k is None or not k.get('server_id'): _srv_note('S2', 'keys.json unreadable'); return False, 'The key file of the registered server folder is missing or was changed. Please tell the Admin. [S2]'
    sid = str(k['server_id'])
    if pinned and pinned != sid: _srv_note('S3', 'other server id'); return False, 'This is not the server folder registered for this PC. Sign-in is not possible with another folder. [S3]'
    if not pinned: cfg['server_id'] = sid; save_json(CFG_FILE, cfg)
    SRV_LAST['code'] = ''
    return True, ''


def server_check():
    share_connect()                                                                   # the connection can be lost (sleep, network): the folder is unlocked again
    if _crypto_on(): return _server_check_crypto()
    if _crypto_ok() and not os.path.exists(_users_file()) and os.path.isdir(os.path.dirname(_users_file())) and not cfg.get('server_id'): return True, ''      # a new folder: the first sign-up makes it
    """-> (ok, message). The registered server folder must be reachable AND must be the same server this PC was registered with (id kept inside users.json).
    If it cannot be reached, nothing else is used instead: no other folder, no sign-in. Messages never contain the folder name (see server_check.log)."""
    pinned, p = cfg.get('server_id', ''), _users_file()
    if pinned and not os.path.exists(p):
        for _ in range(3):                                                           # a network share can answer late: ask again before deciding
            time.sleep(0.7)
            if os.path.exists(p): break
        else:
            if os.path.isdir(os.path.dirname(p)) and os.path.exists(p + '.bak'):
                try: shutil.copyfile(p + '.bak', p); _srv_note('S0', 'users.json restored from users.json.bak')    # the user list was lost: the last backup copy comes back
                except OSError: pass
            if not os.path.exists(p):
                if os.path.isdir(os.path.dirname(p)): _srv_note('S2', 'users.json not found'); return False, 'The user list was not found in the registered server folder. Please tell the Admin. [S2]'
                _srv_note('S1', 'folder not reachable'); return False, 'The registered server folder is not reachable. Sign-in is not possible until it is reachable again. [S1]'
    try: d = users_read()
    except Exception as e: _srv_note('S1', str(e)); return False, 'The registered server folder is not reachable. Sign-in is not possible until it is reachable again. [S1]'
    try:
        sid = str((d.get('settings') or {}).get('server_id', '')) or users_update(lambda x: x.setdefault('settings', {}).setdefault('server_id', uuid.uuid4().hex))
    except Exception as e: _srv_note('S4', str(e)); return False, 'The server folder could not be checked. Please try again, or tell the Admin. [S4]'
    if pinned and pinned != sid: _srv_note('S3', 'other server id'); return False, 'This is not the server folder registered for this PC. Sign-in is not possible with another folder. [S3]'
    if not pinned: cfg['server_id'] = sid; save_json(CFG_FILE, cfg)
    SRV_LAST['code'] = ''
    return True, ''


def server_follow_move():
    """The Admin moved the server folder -> this PC switches to the new place by itself (only if it is the same server). True when it switched."""
    try:
        m = ((keys_read() or {}).get('moved_to') if _crypto_on() else (users_read().get('settings') or {}).get('moved_to')) or {}
    except Exception: return False
    path = str(m.get('path', '')).strip()
    if not path or os.path.normcase(os.path.normpath(path)) == os.path.normcase(os.path.normpath(shared_dir())): return False
    if not cfg.get('server_id') or folder_server_id(path) != cfg.get('server_id'): return False
    set_shared_dir(path); _KEYS_SEEN[0] = False; log(f'Server folder changed by the Admin - now: {path}'); return True


def server_follow_all():
    n = 0
    while n < 5 and server_follow_move(): n += 1
    return n


# ---------------------------------------------------------------- shared settings: every setting the Admin / a user saves is kept in the server folder and taken over by every PC
SHARED_KEYS = ('port', 'comm_key', 'interval', 'machines', 'list_url', 'login_url', 'wh_url', 'lb_url', 'list_min', 'rep_min', 'rep_auto', 'del_leavers', 'dash_box', 'dash_sec', 'dash_days', 'dash_auto',
               'mail_on', 'mail_to', 'mail_server', 'mail_port', 'mail_user', 'mail_pass', 'mail_time',
               'lu_auto', 'lu_cpl_type', 'lu_date_fmt', 'lu_type_map', 'lu_mark_read', 'lu_chunk', 'ru_auto', 'ru_mark_read', 'reply_text', 'lp_workers', 'lp_check')
SECRET_KEYS = ('mail_pass',)                                                      # kept scrambled (not readable at a glance) in the server folder
# NOT shared (belong to one PC / one person): server folder + server id, backup / report folders of this PC, the signed-in Decibel ID + password, mail_last / mail_log_id (this PC's own punch mails)
SETTINGS_UI = {'dirty': False}


def _sv(k, v): return _cpl_x(str(v), True) if k in SECRET_KEYS and v else v


def _sd(k, v):
    try: return _cpl_x(v, False) if k in SECRET_KEYS and v else v
    except Exception: return ''


def settings_publish(force=False):
    """Write this PC's shared settings into the server folder (revision + 1). Every other PC takes them over within about 20 seconds. Raises if the server is not reachable."""
    vals = {k: _sv(k, cfg[k]) for k in SHARED_KEYS if k in cfg}
    def fn(d):
        st = d.setdefault('settings', {}); cur = st.get('app') or {}
        if not force and cur.get('values') == vals: return int(cur.get('rev', 0))
        st['app'] = {'rev': int(cur.get('rev', 0)) + 1, 'values': vals, 'by': SESSION.get('id', ''), 'on': _now(), 'pc': socket.gethostname()}
        return st['app']['rev']
    rev = users_update(fn); cfg['settings_rev'] = rev; save_json(CFG_FILE, cfg); return rev


def settings_pull():
    """Take over newer shared settings from the server folder -> True when cfg changed (the screen is refreshed by the main loop)."""
    app = (users_read().get('settings') or {}).get('app')
    if not app or int(app.get('rev', 0)) == int(cfg.get('settings_rev', 0)): return False
    old = {k: json.dumps(cfg.get(k), sort_keys=True, default=str) for k in SHARED_KEYS}
    for k, v in (app.get('values') or {}).items():
        if k in SHARED_KEYS: cfg[k] = _sd(k, v)
    cfg['settings_rev'] = int(app.get('rev', 0)); save_json(CFG_FILE, cfg)
    ch = [k for k in SHARED_KEYS if json.dumps(cfg.get(k), sort_keys=True, default=str) != old[k]]
    if ch: log('Settings updated from the server folder (' + ', '.join(ch[:6]) + (' ...' if len(ch) > 6 else '') + ')')
    return bool(ch)


def settings_push_bg():
    """Publish in the background (used by the check boxes that save at once)."""
    def work():
        try:
            if SESSION.get('id'): settings_publish()
        except Exception as e: log(f'Settings could not be saved to the server folder: {e}')
    threading.Thread(target=work, daemon=True).start()


def settings_watch():
    """Every 20 s: a change made on another PC (settings, passwords, server folder) is taken over here, nobody has to set anything again."""
    while True:
        time.sleep(20)
        try:
            if not SESSION.get('id'): continue
            server_follow_all()
            if settings_pull(): SETTINGS_UI['dirty'] = True
        except Exception as e: log(f'Settings check: {e}')


# ---------------------------------------------------------------- punch log database (SQLite, one file)
def db_path():
    d = cfg.get('backup_dir') or os.path.join(APP, 'Backup')
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, 'enroll_backup.db')


def db():
    c = sqlite3.connect(db_path(), timeout=30)
    c.execute('CREATE TABLE IF NOT EXISTS users (id TEXT PRIMARY KEY, name TEXT, priv INTEGER, pw TEXT, card TEXT, fp TEXT, face TEXT, first_seen TEXT, updated TEXT, source TEXT, status TEXT, deleted_on TEXT, reason TEXT)')
    c.execute('CREATE TABLE IF NOT EXISTS events (id INTEGER PRIMARY KEY AUTOINCREMENT, ts TEXT, day TEXT, kind TEXT, uid TEXT, name TEXT, machine TEXT, detail TEXT)')
    c.execute('CREATE TABLE IF NOT EXISTS punches (id INTEGER PRIMARY KEY AUTOINCREMENT, ts TEXT, day TEXT, uid TEXT, name TEXT, machine TEXT, ip TEXT, mode TEXT, inout INTEGER)')
    c.execute('CREATE UNIQUE INDEX IF NOT EXISTS ux_punch ON punches (ip, uid, ts)')
    return c


EV_BUF, EV_LOCK = [], threading.Lock()


def ev(kind, uid='', name='', machine='', detail=''):
    now = datetime.now()
    with EV_LOCK: EV_BUF.append((now.strftime('%Y-%m-%d %H:%M:%S'), now.strftime('%Y-%m-%d'), kind, str(uid), name or '', machine, detail))


def flush_events():
    with EV_LOCK: rows, EV_BUF[:] = list(EV_BUF), []
    if not rows: return
    try:
        c = db(); c.executemany('INSERT INTO events (ts, day, kind, uid, name, machine, detail) VALUES (?,?,?,?,?,?,?)', rows); c.commit(); c.close()
    except Exception as e:
        log(f'report database error: {e}')
        with EV_LOCK: EV_BUF[:0] = rows












VERIFY_NAME = {0: 'PW', 1: 'FP', 2: 'RF', 3: 'PW', 4: 'RF', 15: 'FACE'}     # verify mode of a punch as the machine reports it: RF = RFID card


def save_punches(rows):
    """rows: (time, day, ID, name, machine, ip, verify mode, in/out). A punch that is already stored is ignored -> number of NEW punches."""
    c = db()
    try:
        n0 = c.total_changes
        c.executemany('INSERT OR IGNORE INTO punches (ts, day, uid, name, machine, ip, mode, inout) VALUES (?,?,?,?,?,?,?,?)', rows); c.commit()
        return c.total_changes - n0
    finally: c.close()


def query_punches(d1=None, d2=None, machine='', search='', after_id=0):
    """-> [(row id, time, ID, name, machine, verify mode)] oldest first. `search`: IDs (exact, several separated by comma / space) or part of a name."""
    sql, args = 'SELECT id, ts, uid, name, machine, mode FROM punches WHERE id > ?', [int(after_id)]
    if d1: sql += ' AND day >= ?'; args.append(d1.isoformat())
    if d2: sql += ' AND day <= ?'; args.append(d2.isoformat())
    if machine: sql += ' AND machine = ?'; args.append(machine)
    c = db()
    try: rows = c.execute(sql + ' ORDER BY ts, id', args).fetchall()
    finally: c.close()
    terms = [t.lower() for t in re.split(r'[;,\s]+', search.strip()) if t]
    if terms: rows = [r for r in rows if any(norm(t) == norm(r[2]) or t in (r[3] or '').lower() for t in terms)]
    return rows


def export_punches(path, rows):
    """Excel like the attendance software: Ac-No, Name, Time, Machine, Verify Mode (a new sheet after 900 000 rows)."""
    import openpyxl
    from openpyxl.cell import WriteOnlyCell
    wb = openpyxl.Workbook(write_only=True); ws = None
    def new_sheet(k):
        w = wb.create_sheet('Punch logs' if k == 0 else f'Punch logs {k + 1}')
        for col, wd in zip('ABCDE', (14, 24, 22, 16, 14)): w.column_dimensions[col].width = wd
        w.append(['Ac-No', 'Name', 'Time', 'Machine', 'Verify Mode']); return w
    ws = new_sheet(0)
    for i, (_id, ts, uid, name, mach, mode) in enumerate(rows):
        if i and i % 900000 == 0: ws = new_sheet(i // 900000)
        try: cell = WriteOnlyCell(ws, value=datetime.strptime(ts, '%Y-%m-%d %H:%M:%S')); cell.number_format = 'dd/mm/yyyy hh:mm:ss'
        except ValueError: cell = ts
        ws.append([uid, name or uid, cell, mach, mode])
    wb.save(path); return len(rows)












# ---------------------------------------------------------------- e-mail (daily punch logs + report files)
def _smtp_login():
    """Connect to the sender account (Gmail / Outlook ...) and log in with the saved sender e-mail + password -> server object."""
    if not (cfg['mail_server'] and cfg['mail_user'] and cfg['mail_pass']): raise ValueError('enter the sender e-mail settings (server, e-mail, password)')
    port, ctx = int(cfg['mail_port']), ssl.create_default_context()
    s, errs = None, []
    for p in [port] + [x for x in (587, 465) if x != port]:                         # the network may close one of the two usual ports
        try:
            s = smtplib.SMTP_SSL(cfg['mail_server'], p, timeout=60, context=ctx) if p == 465 else smtplib.SMTP(cfg['mail_server'], p, timeout=60)
            if p != 465: s.starttls(context=ctx)
            break
        except Exception as e:
            errs.append(f'port {p}: {e}')
            try: s.close()
            except Exception: pass
            s = None
    if s is None: raise ValueError('cannot connect to the mail server (' + '; '.join(errs) + '). Check the SMTP server name (smtp.gmail.com) - or the network / firewall blocks e-mail ports 587 and 465: ask IT to open them.')
    try:
        pw = cfg['mail_pass'].replace(' ', '') if any(k in cfg['mail_server'].lower() for k in ('gmail', 'google')) else cfg['mail_pass']   # Google shows App passwords in groups with spaces
        try: s.login(cfg['mail_user'].strip(), pw)
        except smtplib.SMTPAuthenticationError: raise ValueError('the mail server refused the login - check the sender e-mail and password (Gmail needs a 16-letter App password, not the normal password)')
    except Exception:
        try: s.quit()
        except Exception: pass
        raise
    return s


def send_mail(subject, body, attachments, to=None):
    """Logs in to the sender account with the saved e-mail + password and sends. No 'Send to' address = the sender's own address."""
    to = to or [x for x in re.split(r'[;,\s]+', cfg['mail_to']) if x] or [cfg['mail_user'].strip()]
    s = _smtp_login()
    try:
        msg = EmailMessage(); msg['From'], msg['To'], msg['Subject'] = cfg['mail_user'].strip(), ', '.join(to), subject; msg.set_content(body)
        for name, data in attachments: msg.add_attachment(data, maintype='application', subtype='octet-stream', filename=name)
        s.send_message(msg)
    finally:
        try: s.quit()
        except Exception: pass




def parse_day(s):
    for f in ('%d-%m-%Y', '%Y-%m-%d', '%d/%m/%Y', '%d.%m.%Y'):
        try: return datetime.strptime(s.strip(), f).date()
        except ValueError: pass
    raise ValueError(f'"{s}" is not a date (use dd-mm-yyyy)')


# ---------------------------------------------------------------- employee list (link -> ID + service end date)
LIST = {'emp': {}, 'time': '-', 'result': 'No employee list loaded yet', 'next': 0, 'cols': '', 'rows': 0, 'bad': 0, 'refused': None}
REG = {'file': ''}                                 # the attendance register file saved by the last download
ID_WORDS = ('employeeid', 'employee id', 'emp id', 'empid', 'emp code', 'employee code', 'emp no', 'employee no', 'emp. id', 'staff id', 'personnel no')
END_WORDS = ('serviceenddate', 'service end', 'end of service', 'end date', 'last working', 'leaving', 'resign', 'termination', 'separation', 'left date', 'exit date', 'last day')
DATE_FORMATS = ('%d-%b-%Y', '%d/%m/%Y', '%d-%m-%Y', '%Y-%m-%d', '%d.%m.%Y', '%d %b %Y', '%d-%b-%y', '%d/%m/%y', '%d-%m-%y', '%Y/%m/%d', '%d %B %Y', '%b %d, %Y')


class _Html(HTMLParser):
    def __init__(self):
        super().__init__(); self.rows, self.row, self.cell = [], None, None
    def handle_starttag(self, t, a):
        if t == 'tr': self.row = []
        elif t in ('td', 'th') and self.row is not None: self.cell = []
    def handle_data(self, d):
        if self.cell is not None: self.cell.append(d)
    def handle_endtag(self, t):
        if t in ('td', 'th') and self.cell is not None and self.row is not None: self.row.append(' '.join(''.join(self.cell).split())); self.cell = None
        elif t == 'tr' and self.row is not None: self.rows.append(self.row); self.row = None


def read_sheets(raw):
    """File bytes (.xlsx, .xls binary, .xls that is really HTML, or .csv) -> list of sheets, each a list of rows."""
    if raw[:2] == b'PK':
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        return [[list(r) for r in ws.iter_rows(values_only=True)] for ws in wb.worksheets]
    if raw[:4] == b'\xd0\xcf\x11\xe0':
        import xlrd
        wb = xlrd.open_workbook(file_contents=raw)
        return [[[xlrd.xldate_as_datetime(c.value, wb.datemode) if c.ctype == 3 else c.value for c in ws.row(i)] for i in range(ws.nrows)] for ws in wb.sheets()]
    try: text = raw.decode('utf-8-sig')
    except UnicodeDecodeError: text = raw.decode('cp1252', 'replace')
    if '<table' in text.lower():
        h = _Html(); h.feed(text); return [h.rows]
    try: dialect = csv.Sniffer().sniff(text[:4000], delimiters=',;\t|')
    except csv.Error: dialect = csv.excel
    return [list(csv.reader(io.StringIO(text), dialect))]


def parse_date(v):
    """-> date, or None if empty / not a readable date (day first: 05/11/2026 = 5 November)."""
    if v is None or v == '': return None
    if isinstance(v, datetime): return v.date()
    if isinstance(v, date): return v
    if isinstance(v, (int, float)) and 20000 < v < 80000: return (datetime(1899, 12, 30) + timedelta(days=float(v))).date()
    t = str(v).strip()
    for cand in (t, t.split(' ')[0], t.split('T')[0]):
        for f in DATE_FORMATS:
            try: return datetime.strptime(cand, f).date()
            except ValueError: pass
    return None


def parse_list(raw):
    """-> ({normalised ID: end date or None}, info text, rows with an unreadable end date). Raises ValueError if the columns are not found."""
    for rows in read_sheets(raw):
        for i, row in enumerate(rows[:25]):
            h = [str(c if c is not None else '').strip().lower() for c in row]
            idc = next((j for j, t in enumerate(h) if t in ('id', 'code', 'emp') or any(k in t for k in ID_WORDS)), None)
            endc = next((j for j, t in enumerate(h) if any(k in t for k in END_WORDS)), None)
            if idc is None or endc is None or idc == endc: continue
            emp, bad = {}, 0
            for r in rows[i + 1:]:
                if idc >= len(r) or r[idc] in (None, ''): continue
                k = norm(r[idc]); raw_end = r[endc] if endc < len(r) else None
                e = parse_date(raw_end)
                if e is not None and e.year <= 1900: e = None                          # 01/01/1900 = no end date = still in service
                elif e is None and raw_end not in (None, '') and not (isinstance(raw_end, (int, float)) and raw_end < 100): bad += 1
                emp[k] = e
            if emp: return emp, f'ID column "{row[idc]}", end date column "{row[endc]}"', bad
    raise ValueError('could not find an Employee ID column and a service end date column in the file')


class _Form(HTMLParser):
    """The fields of an ASP.NET page: inputs (with the text next to each checkbox), selects, the form action."""
    def __init__(self):
        super().__init__(); self.inputs, self.selects, self.action = [], [], None
        self._labels, self._for, self._pending, self._sel = {}, None, None, None
        self._opt, self.links, self._link = False, [], None
    def handle_starttag(self, t, a):
        a = {k: (v if v is not None else '') for k, v in a}
        if t == 'form' and self.action is None: self.action = a.get('action', '')
        elif t == 'input': self.inputs.append(dict(a, type=a.get('type', 'text').lower(), text='', checked='checked' in a)); self._pending = len(self.inputs) - 1
        elif t == 'label': self._for, self._pending = a.get('for'), None
        elif t == 'select': self._sel = {'name': a.get('name', ''), 'options': [], 'texts': []}; self.selects.append(self._sel)
        elif t == 'option' and self._sel is not None: self._sel['options'].append((a.get('value', ''), 'selected' in a)); self._sel['texts'].append(''); self._opt = True
        elif t == 'button': self.inputs.append(dict(a, type=a.get('type', 'submit').lower(), text='', checked=False)); self._pending = len(self.inputs) - 1
        elif t == 'a': self._link = {'text': '', 'href': a.get('href', ''), 'onclick': a.get('onclick', '')}; self.links.append(self._link)
    def handle_data(self, d):
        d = d.strip()
        if not d: return
        if self._opt and self._sel is not None: self._sel['texts'][-1] = (self._sel['texts'][-1] + ' ' + d).strip(); return
        if self._link is not None: self._link['text'] = (self._link['text'] + ' ' + d).strip()
        if self._for: self._labels[self._for] = (self._labels.get(self._for, '') + ' ' + d).strip()
        elif self._pending is not None: self.inputs[self._pending]['text'] = d; self._pending = None
    def handle_endtag(self, t):
        if t == 'label': self._for = None
        elif t == 'option': self._opt = False
        elif t == 'a': self._link = None
        elif t == 'select': self._sel = None; self._opt = False
    def done(self):
        for i in self.inputs:
            if not i['text']: i['text'] = self._labels.get(i.get('id', ''), '')
        return self


def parse_form(html):
    f = _Form(); f.feed(html); return f.done()


def form_data(f, skip_types=('checkbox', 'radio', 'submit', 'image', 'button', 'reset', 'file'), override=None):
    """Hidden / text / select values of the form, as the browser would send them."""
    out = [(i['name'], i.get('value', '')) for i in f.inputs if i.get('name') and i['type'] not in skip_types]
    for sel in f.selects:
        if sel['name'] and sel['options']: out.append((sel['name'], next((v for v, on in sel['options'] if on), sel['options'][0][0])))
    out += [(i['name'], i.get('value', 'on')) for i in f.inputs if i.get('name') and i['type'] == 'radio' and i['checked']]
    if override:
        out = [(k, override.get(k, v)) for k, v in out]; have = {k for k, _ in out}; out += [(k, v) for k, v in override.items() if k not in have]
    return out


def press(f, words, exact=None):
    """The button to press -> form fields to send. `exact` = its caption, so 'Get Report' is not mixed up with 'Get Report List'."""
    cap = lambda i: ' '.join((i.get('value', '') + ' ' + i['text']).lower().split())
    subs = [i for i in f.inputs if i['type'] in ('submit', 'image') and i.get('name')]
    b = (next((i for i in subs if exact and cap(i) == exact), None) or next((i for i in subs if any(w in cap(i) for w in words) and 'list' not in cap(i)), None)
         or next((i for i in subs if any(w in cap(i) for w in words)), None))
    if not b:
        for l in f.links:                                                         # a link that does an ASP.NET postback
            m = re.search(r"__doPostBack\('([^']*)'\s*,\s*'([^']*)'", l['href'] + ' ' + l['onclick'])
            if m and any(w in l['text'].lower() for w in words): return [('__EVENTTARGET', m.group(1)), ('__EVENTARGUMENT', m.group(2))]
        b = subs[0] if subs else None
    if not b: return []
    return [(b['name'] + '.x', '1'), (b['name'] + '.y', '1')] if b['type'] == 'image' else [(b['name'], b.get('value', ''))]


def with_event(data, extra):
    """A postback event (__EVENTTARGET ...) replaces the empty hidden one of the form."""
    keys = {k for k, _ in extra if k.startswith('__EVENT')}
    return [(k, v) for k, v in data if k not in keys] + extra


def group_of(name): return re.sub(r'\$\d+$', '', name)


def report_checks(f):
    """The Decibel report form as in the screenshot: fields Emp Id + Service End Date + Export To Excel ticked, every other field unticked;
    ALL service statuses and ALL grades ticked so that leavers (Resigned, Terminated ...) are included. Anything else keeps its default."""
    boxes = [i for i in f.inputs if i['type'] == 'checkbox' and i.get('name')]
    text = lambda i: ' '.join(i['text'].lower().split())               # also 'Emp&nbsp;Id'
    find = lambda label: next((group_of(i['name']) for i in boxes if text(i) == label), None)
    g_status, g_grade, g_field = find('in service'), find('eg1'), find('emp id')
    if not g_field: raise ValueError(f'the "Emp Id" field was not found on the report page ({len(boxes)} tick boxes seen: ' + ', '.join((text(i) or i["name"][-18:]) for i in boxes[:8]) + ') - the page was saved as last_report_page.html in the EnrollSync settings folder')
    out = []
    for i in boxes:
        t, g = text(i), group_of(i['name'])
        if t == 'select all': continue
        if t == 'export to excel': on = True
        elif g == g_field: on = t in ('emp id', 'service end date')
        elif g in (g_status, g_grade): on = True
        else: on = i['checked']
        if on: out.append((i['name'], i.get('value') or 'on'))
    if not any(t == 'service end date' for t in map(text, boxes)): raise ValueError('report form changed: the "Service End Date" field was not found')
    return out


# ---------------------------------------------------------------- Decibel session: the SAME method as the kiosk's Work Hour / Leave Balance download
# (plain regex form reader, log in with the form the site shows, press the report page's own buttons, keep the cookies)
class LoginFailed(ValueError):
    pass


_DC_TAG = re.compile(r'<(/?)(form|input|select|option|textarea|button)\b((?:"[^"]*"|\'[^\']*\'|[^\'">])*)>', re.I)
_DC_ATTR = re.compile(r'([\w:.-]+)(?:\s*=\s*("[^"]*"|\'[^\']*\'|[^\s"\'>]+))?')


def _dc_attrs(s):
    out = {}
    for m in _DC_ATTR.finditer(s):
        v = m.group(2)
        out[m.group(1).lower()] = htmllib.unescape(v[1:-1] if v and v[0] in '"\'' else v) if v is not None else ''
    return out


def _dc_forms(page):
    """Forms of an HTML page as [{'action', 'els': [...]}]."""
    forms, f, sel = [], None, None
    ms = list(_DC_TAG.finditer(page))
    for k, m in enumerate(ms):
        close, tag, a = m.group(1), m.group(2).lower(), _dc_attrs(m.group(3))
        nxt = ms[k + 1].start() if k + 1 < len(ms) else len(page)
        if close:
            if tag == 'select': sel = None
            elif tag == 'form': f = None
            continue
        if tag == 'form':
            f = {'action': a.get('action', ''), 'els': []}; forms.append(f)
        elif f is None:
            continue
        elif tag == 'input':
            t, v = (a.get('type') or 'text').lower(), a.get('value')
            f['els'].append({'t': t, 'n': a.get('name'), 'v': ('on' if v is None and t in ('checkbox', 'radio') else v or ''), 'c': 'checked' in a, 'dis': 'disabled' in a, 'id': a.get('id', ''), 'oc': a.get('onclick', '')})
        elif tag == 'button':
            f['els'].append({'t': (a.get('type') or 'submit').lower(), 'n': a.get('name'), 'v': a.get('value', ''), 'c': False, 'dis': 'disabled' in a, 'id': a.get('id', ''), 'oc': a.get('onclick', ''), 'x': ' '.join(htmllib.unescape(page[m.end():nxt].split('<', 1)[0]).split())})
        elif tag == 'select':
            sel = {'t': 'select', 'n': a.get('name'), 'opts': [], 'dis': 'disabled' in a}; f['els'].append(sel)
        elif tag == 'option' and sel is not None:
            text = htmllib.unescape(page[m.end():nxt].split('<', 1)[0])
            sel['opts'].append([a['value'] if 'value' in a else text.strip(), text, 'selected' in a])
        elif tag == 'textarea':
            f['els'].append({'t': 'textarea', 'n': a.get('name'), 'v': htmllib.unescape(page[m.end():nxt].split('<', 1)[0]), 'dis': 'disabled' in a})
    return forms


def _dc_has_login(page, url=''):
    """Is this the LOGIN page? Logged-in Decibel pages also carry a hidden 'Change Password' box (New / Re-Type password), so a password box alone does not mean login:
    the report page itself never counts, and a page with several password boxes is a login page only when its address says login."""
    for f in _dc_forms(page):
        pws = [e for e in f['els'] if e['t'] == 'password']
        if not pws: continue
        names = ' '.join((e.get('n') or '') for e in f['els']).lower()
        if 'btn_getreport' in names or 'pb_getreport' in names or 'ddl_companyname' in names or 'cbl_fields' in names or 'wc_ddl_employee' in names or 'ddl_searchoptions' in names or 'gv_deletions' in names: continue          # the report page (with its hidden Change Password box)
        if len(pws) == 1 or 'login' in url.lower(): return True
    return False


def _dc_plain(page):
    t = re.sub(r'<(script|style)[^>]*>.*?</\1>', ' ', page, flags=re.S | re.I)
    return ' '.join(htmllib.unescape(re.sub(r'<[^>]+>', ' ', t)).split())


def _dc_payload(form, over=None, button=None):
    """What a browser would send for this form: hidden / text fields, ticked boxes, the selected option of every list; `over` {name: value | None} changes or
    removes fields; `button` = name of the submit button that was pressed."""
    out = []
    for e in form['els']:
        n, t = e.get('n'), e['t']
        if not n or e.get('dis'): continue
        if t in ('submit', 'button', 'image', 'reset', 'file'):
            if t in ('submit', 'image') and n == button: out += [(n + '.x', '1'), (n + '.y', '1')] if t == 'image' else [(n, e['v'])]
            continue
        if t in ('checkbox', 'radio'):
            if e['c']: out.append((n, e['v']))
        elif t == 'select':
            sel = next((o for o in e['opts'] if o[2]), e['opts'][0] if e['opts'] else None)
            if sel: out.append((n, sel[0]))
        else:
            out.append((n, e['v']))
    for n, v in (over or {}).items():
        out = [(a, b) for a, b in out if a != n]
        if v is not None: out.append((n, v))
    return out


def _dc_option(form, name, want=None, text=None):
    """(list name, option value) of the list whose name ends with `name`: the option whose value == want or whose text contains `text`. Option None = not in the list."""
    for e in form['els']:
        if e['t'] == 'select' and e.get('n') and e['n'].lower().endswith(name.lower()):
            for v, tx, _ in e['opts']:
                if (want is not None and v == str(want)) or (text and text in ' '.join(tx.lower().split())): return e['n'], v
            return e['n'], None
    return None, None


def _dc_find_option(form, text):
    """Any list that has an option containing `text` (used when the list's name is not what was expected) -> (list name, option value)."""
    for e in form['els']:
        if e['t'] == 'select' and e.get('n'):
            for v, tx, _ in e['opts']:
                if text in ' '.join(tx.lower().split()): return e['n'], v
    return None, None


def _dc_name(form, suffix): return next((e['n'] for e in form['els'] if e.get('n') and e['n'].lower().endswith(suffix.lower())), None)


_DC_A = re.compile(r'<a\b((?:"[^"]*"|\'[^\']*\'|[^\'">])*)>(.*?)</a>', re.I | re.S)
_DC_PB = re.compile(r"__doPostBack\(\s*['\"]([^'\"]*)['\"]\s*,\s*['\"]([^'\"]*)['\"]")
_DC_GOOD = ('login', 'log in', 'sign in', 'signin')
_DC_BAD = ('forgot', 'otp', 'cancel', 'reset', 'change', 'send', 'disclaimer', 'privacy', 'close', 'register')


def _dc_with_event(data, extra):
    """A postback event (__EVENTTARGET ...) replaces the empty hidden one of the form."""
    keys = {k for k, _ in extra if k.startswith('__EVENT')}
    return [(k, v) for k, v in data if k not in keys] + extra


def _dc_login_actions(page, form):
    """What can 'press Login' on this page, best first -> [(label, fields to send)]: a button that says Login, the first submit button, a postback link that
    says Login, a control named *login*. Forgot Password / Send OTP / Cancel are never used."""
    acts, seen = [], set()
    def add(label, fields):
        if tuple(fields) not in seen: seen.add(tuple(fields)); acts.append((label, fields))
    has = lambda c, ws: any(w in c for w in ws)
    cap = lambda e: ' '.join((e.get('n') or '', e.get('id', ''), e.get('v') or '', e.get('x', ''))).lower()
    def pb(text):
        m = _DC_PB.search(text or '')
        return [('__EVENTTARGET', m.group(1)), ('__EVENTARGUMENT', m.group(2))] if m else None
    def fields_of(e):
        return pb(e.get('oc')) or ([(e['n'] + '.x', '1'), (e['n'] + '.y', '1')] if e['t'] == 'image' else [(e['n'], e['v'])])
    btns = [e for e in form['els'] if e['t'] in ('submit', 'image', 'button') and e.get('n') and not e.get('dis')]
    for e in btns:
        if has(cap(e), _DC_GOOD) and not has(cap(e), _DC_BAD): add(f'button {e["n"].split("$")[-1]}', fields_of(e))
    for e in btns:
        if e['t'] in ('submit', 'image') and not has(cap(e), _DC_BAD): add(f'button {e["n"].split("$")[-1]}', fields_of(e)); break
    for m in _DC_A.finditer(page):
        at = _dc_attrs(m.group(1)); text = ' '.join(htmllib.unescape(re.sub(r'<[^>]+>', ' ', m.group(2))).split()); c = (text + ' ' + at.get('id', '')).lower()
        ev = pb(at.get('href', '') + ' ' + at.get('onclick', ''))
        if ev and has(c, _DC_GOOD) and not has(c, _DC_BAD): add(f'link {text or at.get("id")}', ev)
    for e in form['els']:
        n = e.get('n') or ''
        if 'login' in n.lower() and e['t'] not in ('text', 'password', 'hidden', 'email', 'checkbox', 'radio', 'select', 'textarea') and not has(n.lower(), _DC_BAD):
            add(f'event {n.split("$")[-1]}', [('__EVENTTARGET', n), ('__EVENTARGUMENT', '')])
    return acts


def _dc_controls(page):
    """Short list of the controls of a page (no values, no secrets) - shown when the login fails, so the page can be understood."""
    out = []
    for f in _dc_forms(page):
        for e in f['els']:
            if e['t'] == 'hidden': continue
            nm = (e.get('n') or e.get('id') or '?').split('$')[-1]
            out.append(f'{e["t"]}:{nm}' + (f'="{e.get("v") or e.get("x")}"' if e['t'] in ('submit', 'button', 'image') and (e.get('v') or e.get('x')) else ''))
    for m in _DC_A.finditer(page):
        at = _dc_attrs(m.group(1)); ev = _DC_PB.search(at.get('href', '') + ' ' + at.get('onclick', ''))
        if ev: out.append(f'link:{" ".join(htmllib.unescape(re.sub(r"<[^>]+>", " ", m.group(2))).split()) or at.get("id", "?")}->{ev.group(1).split("$")[-1]}')
    return ', '.join(out[:30])


def _dc_date(d, existing=''):
    """The date as the page writes it (same pattern as the value already in the box); default 'November 23, 2026'."""
    t = (existing or '').strip()
    for f in ('%d-%b-%Y', '%d %b %Y', '%Y-%m-%d', '%b %d, %Y'):
        try:
            datetime.strptime(t, f); return d.strftime(f)
        except ValueError: pass
    return f'{MONTHS[d.month - 1]} {d.day}, {d.year}'


class DcSession:
    def __init__(self, user, pw):
        self.user, self.pw, self.url, self.page, self.after_login, self.tried = user, pw, '', '', '', []
        self.jar, self.insecure, self.timeout = http.cookiejar.CookieJar(), False, 120
        self._mk(True)

    def _mk(self, verify):
        """verify=False only for the Decibel site itself, when this PC cannot verify its certificate chain (server sends an incomplete chain / company proxy)."""
        ctx = ssl.create_default_context() if verify else ssl._create_unverified_context()
        self.op = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(self.jar), urllib.request.HTTPSHandler(context=ctx))
        self.op.addheaders = [('User-Agent', 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) EnrollSync')]

    @staticmethod
    def transient(e):
        """True for a dropped / reset / timed-out connection (WinError 10054, 10053, 10060, RemoteDisconnected, timeout ...) - NOT for certificate or HTTP-status errors."""
        import http.client
        r = getattr(e, 'reason', e)
        if isinstance(r, ssl.SSLCertVerificationError) or 'CERTIFICATE_VERIFY_FAILED' in str(e): return False
        if isinstance(r, (ConnectionError, socket.timeout, TimeoutError, http.client.RemoteDisconnected, http.client.IncompleteRead, http.client.BadStatusLine)): return True
        if isinstance(r, (ssl.SSLError, OSError)) and getattr(r, 'winerror', None) in (10053, 10054, 10060, 10061): return True
        return any(k in str(e) for k in ('10054', '10053', '10060', 'forcibly closed', 'Connection reset', 'Remote end closed', 'timed out', 'EOF occurred'))

    def _open(self, url, data, retry=True):
        """One request. A dropped connection is retried (new connection, 3 attempts, 2 / 5 s pause) - unless retry=False (used for the final Post: a resend could post twice)."""
        last = None
        for attempt in range(3 if retry else 1):
            if attempt: time.sleep((2, 5)[attempt - 1])
            t0 = time.time()
            try:
                req = urllib.request.Request(url, data=data, headers={'Connection': 'close', 'Accept-Encoding': 'gzip'})   # gzip: big reports travel much smaller (if the server supports it)
                with self.op.open(req, timeout=self.timeout) as r:
                    first = time.time() - t0                                   # waiting for the server
                    body = r.read(); wire = len(body)
                    if r.headers.get('Content-Encoding', '').strip().lower() == 'gzip':
                        import gzip
                        body = gzip.decompress(body)
                    if time.time() - t0 >= 3 or wire >= 1 << 20:
                        log(f'Timing: server {first:.1f}s + transfer {time.time() - t0 - first:.1f}s, {wire // 1024} KB received' + (f' ({len(body) // 1024} KB unpacked)' if len(body) != wire else ' (not compressed)'))
                    return r.geturl(), body, r.headers
            except Exception as e:
                if not self.transient(e): raise
                last = e
                log(f'Timing: connection failed after {time.time() - t0:.1f}s (attempt {attempt + 1}): {e}')
        raise last

    def go(self, url, fields=None, retry=True):
        """GET (fields=None) or POST; returns (headers, body bytes). Redirects are followed; self.url = final address."""
        data = urllib.parse.urlencode(fields).encode('utf-8') if fields is not None else None
        try:
            self.url, body, hd = self._open(url, data, retry)
        except Exception as e:
            host = (urllib.parse.urlparse(url).hostname or '').lower()
            if 'CERTIFICATE_VERIFY_FAILED' in str(e) and host.endswith('mydecibel.com') and not self.insecure:
                self.insecure = True; self._mk(False)                          # certificate chain not verifiable on this PC: retry once for the Decibel host only
                self.url, body, hd = self._open(url, data, retry)
            else: raise
        ctype, disp = hd.get('Content-Type', '').lower(), hd.get('Content-Disposition', '').lower()
        if 'text/html' in ctype and 'attachment' not in disp:
            enc = re.search(r'charset=([\w-]+)', ctype)
            self.page = body.decode(enc.group(1) if enc else 'utf-8', 'replace')
        return hd, body

    def login_on(self, max_tries=None):
        """Sign in on the login page now shown: the User ID and Password go in, then the page's Login control is pressed (button, postback link ...). Each control is tried
        only once (a wrong password is never sent twice through the same button). True = the login page is gone."""
        login_form = lambda: next((f for f in _dc_forms(self.page) if any(e['t'] == 'password' for e in f['els'])), None)
        form = login_form()
        if form is None: return True
        acts = _dc_login_actions(self.page, form)
        if not acts: raise LoginFailed('the login page has no Login button / link that could be found')
        for label, fields in acts[:max_tries]:
            form = login_form()
            if form is None: return True
            els = form['els']
            pw = next(i for i, e in enumerate(els) if e['t'] == 'password')
            usr = next((e for e in reversed(els[:pw]) if e['t'] in ('text', 'email', 'tel') and e.get('n')), None)
            if usr is None: raise LoginFailed('login form not recognised (no User ID box)')
            base = _dc_payload(form, {usr['n']: self.user, els[pw]['n']: self.pw})
            self.go(urllib.parse.urljoin(self.url, form['action']), _dc_with_event(base, fields))
            self.after_login = self.page; self.tried.append(label)
            if not _dc_has_login(self.page, self.url): return True
        return False


LOGIN_URL = 'https://bpo.mydecibel.com/login.aspx'
MONTHS = ('January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December')
COMPANY_WORD = 'service tyre'                      # the company to pick: "Service Tyres Private Limited"


def _dc_getbtn(form): return _dc_name(form, 'pb_GetReport') or _dc_name(form, 'btn_GetReport')


ALT_HOST = 'https://mydecibel.com'                 # the main Decibel site (the kiosk's login page): second way in if the HRMS portal login cannot be used


def decibel_download(url, user, pw, login_url=''):
    """The attendance register, through the address given; if the login there is refused, through the same page on the main Decibel site."""
    try: return _decibel_browser(url, user, pw)                                    # 1) real browser (hidden Edge / Chrome) - the most reliable way
    except BrowserUnavailable as e: log(f'Browser method not available ({e}) - using the direct method instead')
    alt = re.sub(r'^https?://[^/]+', ALT_HOST, url)                                # 2) fallback: direct method (no browser needed)
    urls = [url] + ([alt] if alt != url else []); errs = []
    for i, u in enumerate(urls):
        try: return _decibel_register(u, user, pw, login_url)
        except LoginFailed as e: errs.append(f'[{urllib.parse.urlparse(u).netloc}] {e}')
        except Exception as e:
            if i == 0: raise
            errs.append(f'[{urllib.parse.urlparse(u).netloc}] {e}')
    raise LoginFailed(' || '.join(errs))


def _decibel_register(url, user, pw, login_url=''):
    """Log in to Decibel, open the attendance register page, pick the company (Service Tyres Private Limited), put today in From and To,
    press Get Report and return what Decibel sends back (the register: Excel file or table)."""
    def dump(name, content):                                                       # what Decibel really sent, for diagnosis
        try:
            with open(os.path.join(APP, name), 'wb') as f: f.write(content if isinstance(content, bytes) else content.encode('utf-8', 'replace'))
        except Exception: pass
    if not (user and pw): raise ValueError('enter the Decibel User ID and Password in the Data window')
    ses = DcSession(user, pw)
    ses.go(url)
    if _dc_has_login(ses.page, ses.url):                                           # not signed in: use the login page the site shows (each Login control once)
        dump('last_login_page.html', ses.page); controls = _dc_controls(ses.page)
        dump('last_login_controls.txt', f'{ses.url}\n{controls}')
        ok = ses.login_on()
        if ok: ses.go(url)
        if not ok or _dc_has_login(ses.page, ses.url):
            dump('last_login.html', ses.after_login or ses.page)
            m = re.search(r'.{0,80}(invalid|incorrect|wrong|not correct|captcha|locked|expired|blocked|inactive|does not exist|disabled|authenticat).{0,120}', _dc_plain(ses.after_login or ses.page).split('Change Password')[0], re.I)
            raise LoginFailed(('Decibel did not accept the login' if not ok else 'Decibel accepted the login but asked for it again on the report page (session not kept)')
                              + (f' (Decibel says: {m.group(0).strip()})' if m else '') + f'. Pressed: {", ".join(ses.tried) or "nothing"}. Login page controls: {controls}')
    elif not any(_dc_getbtn(f) for f in _dc_forms(ses.page)) and login_url:
        ses.go(login_url)
        if ses.login_on(): ses.go(url)
    report = lambda: next((f for f in _dc_forms(ses.page) if _dc_getbtn(f)), None)
    form = report()
    if not form:
        dump('last_report_page.html', ses.page)
        hint = ' Decibel may be asking for a NEW PASSWORD (Change Password): log in once in the browser, change it, then type the new password in the Data window.' if 'change password' in _dc_plain(ses.page).lower() else ''
        raise ValueError('Attendance Register page not recognised (the Get Report button was not found) - saved as last_report_page.html in the EnrollSync settings folder.' + hint)
    action = urllib.parse.urljoin(ses.url, form['action'])
    n, cv = _dc_option(form, 'ddl_CompanyName', text=COMPANY_WORD)                 # 1) company: the page may reload itself when it changes
    if n is None or cv is None: n, cv = _dc_find_option(form, COMPANY_WORD)
    if n is None or cv is None:
        dump('last_report_page.html', ses.page); raise ValueError('company "Service Tyres Private Limited" not in the list of the register page')
    try:
        ses.go(action, _dc_payload(form, {n: cv, '__EVENTTARGET': n, '__EVENTARGUMENT': ''}))
        f2 = report()
        if f2: form, action = f2, urllib.parse.urljoin(ses.url, f2['action'])      # (if the reload failed, the first form is simply used)
    except Exception: pass
    today = date.today()
    over = {'__EVENTTARGET': '', '__EVENTARGUMENT': '', n: cv}
    ex = _dc_name(form, 'cb_ExportToExcel')
    if ex: over[ex] = 'on'
    new_rep = any((e.get('n') or '').lower().find('cbl_fields') >= 0 for e in form['els'])
    if new_rep:                                                                    # employee report (ReportIndex=278): only Emp ID (Fields$1) + Service End Date (Fields$25)
        for e in form['els']:
            if e['t'] == 'checkbox' and e.get('n') and 'cbl_fields' in e['n'].lower(): over[e['n']] = e['v'] if e['n'].split('$')[-1] in ('1', '25') else None
    dated = False                                                                  # 2) From / To = today (old register page only) (text boxes tb_CheckIn / tb_CheckOut, or day / month / year lists)
    for suf in ('tb_CheckIn', 'tb_CheckOut'):
        e = next((e for e in form['els'] if e.get('n') and e['n'].lower().endswith(suf.lower())), None)
        if e: over[e['n']] = _dc_date(today, e.get('v')); dated = True
    for pre in ('F', 'T'):
        for suf, val in (('Day', today.day), ('Month', today.month), ('Year', today.year)):
            sn, ov = _dc_option(form, f'ddl_{pre}{suf}', want=val)
            if sn and ov is not None: over[sn] = ov; dated = True
    if not dated and not new_rep:
        dump('last_report_page.html', ses.page); raise ValueError('From Date / To Date fields not found on the register page')
    hd, body = ses.go(action, _dc_payload(form, over, _dc_getbtn(form)))       # 3) Get Report
    if not body.strip() or (b'<table' not in body.lower() and body[:2] != b'PK' and body[:4] != b'\xd0\xcf\x11\xe0' and b',' not in body[:2000]):
        dump('last_download.html', body); raise ValueError('Decibel did not send a register (saved as last_download.html in the EnrollSync settings folder)')
    return body


class BrowserUnavailable(Exception):
    """Selenium / Edge / Chrome cannot be started on this PC -> the old direct method is used instead."""


def _decibel_browser(url, user, pw):
    """Real-browser way (recommended): a hidden Microsoft Edge (Chrome as second choice) opens the Decibel page, types the User ID + Password, logs in exactly like a person,
    picks Service Tyres Private Limited, puts today in From / To, ticks Export To Excel, presses Get Report and takes the downloaded file.
    Because it is a real browser, JavaScript logins / hidden fields / cookies all work. The password is sent ONCE only (a wrong password is never retried)."""
    try:
        from selenium import webdriver
        from selenium.webdriver.common.by import By
        from selenium.webdriver.common.keys import Keys
        from selenium.webdriver.support.ui import Select
        from selenium.webdriver.edge.service import Service as EdgeService
        from selenium.webdriver.chrome.service import Service as ChromeService
    except Exception as e: raise BrowserUnavailable(f'selenium is not installed ({e})')
    if not (user and pw): raise ValueError('enter the Decibel User ID and Password in the Data window')
    dl = tempfile.mkdtemp(prefix='decibel_'); drv = None; alerts = []

    def dump(name, content):
        try:
            with open(os.path.join(APP, name), 'wb') as f: f.write(content if isinstance(content, bytes) else content.encode('utf-8', 'replace'))
        except Exception: pass

    def start():
        last = None
        for kind in ('edge', 'chrome'):
            try:
                o = webdriver.EdgeOptions() if kind == 'edge' else webdriver.ChromeOptions()
                svc = EdgeService() if kind == 'edge' else ChromeService()
                for a in ('--headless=new', '--disable-gpu', '--window-size=1400,1000', '--no-sandbox', '--disable-dev-shm-usage'): o.add_argument(a)
                o.add_experimental_option('prefs', {'download.default_directory': dl, 'download.prompt_for_download': False, 'download.directory_upgrade': True,
                                                    'safebrowsing.enabled': False, 'safebrowsing.disable_download_protection': True})
                try: svc.creation_flags = 0x08000000                                   # no black console window
                except Exception: pass
                return (webdriver.Edge if kind == 'edge' else webdriver.Chrome)(options=o, service=svc)
            except Exception as e: last = e
        raise BrowserUnavailable(f'Edge / Chrome could not be started ({str(last).splitlines()[0] if last else "?"})')

    def alert_text():
        try:
            a = drv.switch_to.alert; t = a.text; a.accept(); return t
        except Exception: return ''

    def wait(cond, secs, step=0.5):
        end = time.time() + secs
        while time.time() < end:
            t = alert_text()
            if t: alerts.append(t)
            try:
                v = cond()
                if v: return v
            except Exception: pass
            time.sleep(step)
        return None

    vis = lambda css: [e for e in drv.find_elements(By.CSS_SELECTOR, css) if e.is_displayed()]
    pick = lambda suf: next(iter(drv.find_elements(By.CSS_SELECTOR, f"[id$='{suf}'],[name$='{suf}']")), None)
    co_ok = lambda t: re.search(r'servi(s|ce)\s*tyre', ' '.join(t.lower().split())) is not None      # "Service Tyre(s)" / "Servis Tyre(s)"

    def client_sel():
        for sl in drv.find_elements(By.TAG_NAME, 'select'):
            try:
                if any(co_ok(o.text) for o in sl.find_elements(By.TAG_NAME, 'option')): return sl
            except Exception: pass
        return None
    on_report = lambda: pick('pb_GetReport') is not None or pick('btn_GetReport') is not None or (pick('cb_ExportToExcel') is not None and client_sel() is not None)

    def body_text():
        try: return ' '.join(drv.find_element(By.TAG_NAME, 'body').text.split())[:300]
        except Exception: return ''

    def gone(el):
        try: el.tag_name; return False
        except Exception: return True

    try:
        drv = start(); drv.set_page_load_timeout(120)
        drv.get(url); t = alert_text()
        if t: alerts.append(t)
        pws = [] if on_report() else vis('input[type=password]')
        if pws:                                                                       # ---- login page
            if len(pws) > 1: raise LoginFailed('Decibel is asking for a NEW PASSWORD (Change Password): log in once in the browser, change it, then type the new password in the Data window')
            pwe = pws[0]
            users = [e for e in pwe.find_elements(By.XPATH, "preceding::input[@type='text' or @type='email' or @type='tel' or not(@type)]") if e.is_displayed()]
            if not users: raise LoginFailed('login form not recognised (no User ID box)')
            for el, val in ((users[-1], user), (pwe, pw)):
                el.clear(); el.send_keys(val)
            btn = None
            for e in vis('input[type=submit], input[type=button], input[type=image], button, a'):
                cap = ' '.join((e.get_attribute('value') or '', e.text or '', e.get_attribute('id') or '', e.get_attribute('name') or '', e.get_attribute('title') or '')).lower()
                if any(w in cap for w in _DC_GOOD) and not any(w in cap for w in _DC_BAD): btn = e; break
            try: btn.click() if btn else pwe.send_keys(Keys.ENTER)                    # pressed ONCE
            except Exception:
                try: pwe.send_keys(Keys.ENTER)
                except Exception: pass
            if not wait(lambda: not vis('input[type=password]') or on_report(), 40):
                try: drv.save_screenshot(os.path.join(APP, 'last_login.png'))
                except Exception: pass
                raise LoginFailed('Decibel did not accept the login - check the User ID and Password' + (f' (Decibel says: {" ".join(alerts)[:200] or body_text()})' if (alerts or body_text()) else '')
                                  + ' - a screenshot was saved as last_login.png in the EnrollSync settings folder')
            if len(vis('input[type=password]')) > 1: raise LoginFailed('Decibel is asking for a NEW PASSWORD (Change Password): log in once in the browser, change it, then type the new password in the Data window')
            if not on_report(): drv.get(url)                                          # logged in: open the attendance register page
        if not wait(on_report, 25):
            dump('last_report_page.html', drv.page_source)
            try: drv.save_screenshot(os.path.join(APP, 'last_report.png'))
            except Exception: pass
            raise ValueError('Attendance Register page not recognised (the Get Report button was not found) - saved as last_report_page.html / last_report.png in the EnrollSync settings folder')
        new_mode = pick('pb_GetReport') is not None or 'reportindex=278' in drv.current_url.lower() or (pick('cb_ExportToExcel') is not None and pick('ddl_CompanyName') is None and pick('tb_CheckIn') is None and pick('ddl_FDay') is None)
        if new_mode:                                                                  # ---- employee report (ReportIndex=278): Client, Emp ID, Service End Date, Export To Excel
            co = client_sel()
            if co is None:
                dump('last_report_page.html', drv.page_source); raise ValueError('Client list with \"Service Tyre(s) Private Limited\" not found on the report page - saved as last_report_page.html in the EnrollSync settings folder')
            sel = Select(co); opt = next(o for o in sel.options if co_ok(o.text))
            if not opt.is_selected():
                sel.select_by_visible_text(opt.text)                                   # the page reloads itself here: the fields + Get Report appear
                wait(lambda: gone(co), 6); wait(lambda: pick('pb_GetReport') is not None and client_sel() is not None, 40)
                s2 = Select(client_sel())
                if not co_ok(s2.first_selected_option.text): s2.select_by_visible_text(opt.text)
                wait(lambda: pick('pb_GetReport') is not None and pick('cbl_Fields_1') is not None, 20)
            def box(suffix, label):
                e = pick(suffix)
                if e is not None: return e
                for lb in drv.find_elements(By.TAG_NAME, 'label'):
                    if ' '.join(lb.text.lower().split()) == label and lb.get_attribute('for'):
                        f = drv.find_elements(By.ID, lb.get_attribute('for'))
                        if f: return f[0]
                return None
            b_id, b_end = box('cbl_Fields_1', 'emp id'), box('cbl_Fields_25', 'service end date')
            if b_id is None or b_end is None:
                dump('last_report_page.html', drv.page_source); raise ValueError('Emp ID / Service End Date check boxes not found on the report page - saved as last_report_page.html in the EnrollSync settings folder')
            keep = [b_id.get_attribute('id'), b_end.get_attribute('id')]
            drv.execute_script("var k=arguments[0];document.querySelectorAll(\"input[type=checkbox][id*='cbl_Fields_']\").forEach(function(c){c.checked=(k.indexOf(c.id)>=0);});", keep)
            ex = pick('cb_ExportToExcel')
            if ex is not None and not ex.is_selected(): drv.execute_script('arguments[0].checked=true;', ex)
        else:
            co = pick('ddl_CompanyName')                                                  # ---- company
            if co is None: raise ValueError('company list (ddl_CompanyName) not found on the register page')
            sel = Select(co); opt = next((o for o in sel.options if COMPANY_WORD in ' '.join(o.text.lower().split())), None)
            if opt is None: raise ValueError('company "Service Tyres Private Limited" not in the list of the register page')
            if not opt.is_selected():
                sel.select_by_visible_text(opt.text)                                       # the page may reload itself here
                wait(lambda: gone(co), 6); wait(lambda: pick('btn_GetReport') is not None and pick('ddl_CompanyName') is not None, 30)
                s2 = Select(pick('ddl_CompanyName'))
                if COMPANY_WORD not in ' '.join(s2.first_selected_option.text.lower().split()): s2.select_by_visible_text(opt.text)
            today = date.today(); dated = False                                           # ---- From / To = today
            for suf in ('tb_CheckIn', 'tb_CheckOut'):
                e = pick(suf)
                if e is not None:
                    drv.execute_script("var e=arguments[0];e.removeAttribute('readonly');e.value=arguments[1];", e, _dc_date(today, e.get_attribute('value'))); dated = True
            for pre in ('F', 'T'):
                for suf, val in (('Day', today.day), ('Month', today.month), ('Year', today.year)):
                    e = pick(f'ddl_{pre}{suf}')
                    if e is not None:
                        try: Select(e).select_by_value(str(val)); dated = True
                        except Exception: pass
            if not dated:
                dump('last_report_page.html', drv.page_source); raise ValueError('From Date / To Date fields not found on the register page')
            ex = pick('cb_ExportToExcel')
            if ex is not None and not ex.is_selected(): drv.execute_script('arguments[0].checked=true;', ex)
        for f in os.listdir(dl):
            try: os.remove(os.path.join(dl, f))
            except OSError: pass
        drv.execute_script('arguments[0].click();', pick('pb_GetReport') or pick('btn_GetReport'))             # ---- Get Report
        def got():
            fs = [f for f in os.listdir(dl) if not f.lower().endswith(('.crdownload', '.tmp'))]
            return os.path.join(dl, fs[0]) if fs else None
        p = wait(got, 90, 1)
        if p:
            time.sleep(1)
            with open(p, 'rb') as f: body = f.read()
            if body.strip(): return body
        src = drv.page_source                                                         # no file: the register may be shown on the page itself
        if '<table' in src.lower() and any(k in src.lower() for k in ('serviceenddate', 'service end date', 'emp id', 'empid')): return src.encode('utf-8')
        dump('last_download.html', src)
        try: drv.save_screenshot(os.path.join(APP, 'last_report.png'))
        except Exception: pass
        raise ValueError('Decibel did not send a register (page saved as last_download.html / last_report.png in the EnrollSync settings folder)')
    finally:
        try:
            if drv is not None: drv.quit()
        except Exception: pass
        shutil.rmtree(dl, ignore_errors=True)



def fetch_list_bytes(cfg):
    src = cfg['list_url'].strip()
    if not src: raise ValueError('the employee list link is empty')
    if re.match(r'https?://', src, re.I):
        if 'originate.aspx' in src.lower() or 'attendancereport' in src.lower() or cfg.get('dc_user'): return decibel_download(src, cfg.get('dc_user', ''), cfg.get('dc_pass', ''), cfg.get('login_url', ''))
        m = re.match(r'(https://docs\.google\.com/spreadsheets/d/[^/]+)', src)
        if m and 'export' not in src: src = m.group(1) + '/export?format=csv'          # a normal Google Sheets link works too
        req = urllib.request.Request(src, headers={'User-Agent': 'EnrollSync', 'Cache-Control': 'no-cache'})
        with urllib.request.urlopen(req, timeout=30) as r: return r.read()
    with open(src.strip('"'), 'rb') as f: return f.read()                            # a file on this PC / network folder also works


def apply_list(raw, keep_file=True):
    emp, info, bad = parse_list(raw)
    LIST.update(emp=emp, cols=info, bad=bad, rows=len(emp), time=datetime.now().strftime('%d %b %H:%M'))
    if keep_file:
        with open(LIST_FILE, 'wb') as f: f.write(raw)
    return len(emp)


def save_register(raw):
    """Keep the downloaded attendance register as a file (one per day, replaced by the next download of that day)."""
    ext = '.xlsx' if raw[:2] == b'PK' else '.xls'
    d = os.path.join(APP, 'Register'); os.makedirs(d, exist_ok=True)
    p = os.path.join(d, f'Attendance Register {date.today():%Y-%m-%d}{ext}')
    with open(p, 'wb') as f: f.write(raw)
    REG['file'] = p


def refresh_list(cfg, manual=False):
    """Download (or read) the employee list now. On any problem the previous list stays in use. A refused login is not retried by the timer (only by 'Download now')."""
    who = (cfg.get('dc_user', ''), cfg.get('dc_pass', ''))
    if LIST.get('refused') == who and not manual:
        LIST['next'] = time.time() + max(1, int(cfg['list_min'])) * 60; return False
    try:
        raw = fetch_list_bytes(cfg)
        try: n = apply_list(raw)
        except Exception:
            with open(os.path.join(APP, 'last_download.html'), 'wb') as f: f.write(raw)       # what Decibel really sent, for diagnosis
            raise
        LIST['refused'] = None
        if re.match(r'https?://', cfg['list_url'].strip(), re.I):
            try: save_register(raw)
            except OSError as e: log(f'Register file could not be saved ({e})')
        LIST['result'] = f'OK - {n} employees, {len(leavers_now(cfg, True))} with an end date before today'
        log(f'Employee list: {n} employees ({LIST["cols"]})' + (f', {LIST["bad"]} unreadable end dates ignored' if LIST['bad'] else ''))
        LIST['next'] = time.time() + max(1, int(cfg['list_min'])) * 60
        return True
    except Exception as e:
        if isinstance(e, LoginFailed): LIST['refused'] = who
        LIST['result'] = f'FAILED - {e}' + (' (the last good list stays in use)' if LIST['emp'] else '') + (' - the timer will not retry this login; press Download now after correcting it' if isinstance(e, LoginFailed) else '')
        log(f'Employee list: download failed ({e})')
        LIST['next'] = time.time() + 5 * 60                                          # try again in 5 minutes
        return False


def leavers_now(cfg, ignore_switch=False):
    """Normalised IDs whose service end date is before today."""
    if not ignore_switch and not cfg.get('del_leavers', True): return set()
    today = date.today()
    return {k for k, e in LIST['emp'].items() if e and e < today}


def load_cached_list():
    try:
        with open(LIST_FILE, 'rb') as f: apply_list(f.read(), keep_file=False)
        LIST['result'] = 'Saved list from the last run (not downloaded yet)'
    except Exception:
        pass






class Dev:
    """One machine through the ZKTeco SDK (COM object zkemkeeper.ZKEM)."""
    def __init__(self, ip, port, key):
        import pythoncom
        pythoncom.CoInitialize(); self._co = pythoncom; self.ip, self.card_err, self.count_err = ip, '', ''
        from win32com.client import Dispatch, gencache
        try: self.z = gencache.EnsureDispatch('zkemkeeper.ZKEM')
        except Exception: self.z = Dispatch('zkemkeeper.ZKEM')
        if key: self.z.SetCommPassword(int(key))
        if not self.z.Connect_Net(ip, int(port)): raise RuntimeError('cannot connect (check IP / Comm Key / SDK)')

    def disable(self): self.z.EnableDevice(1, False)
    def enable(self): self.z.EnableDevice(1, True)
    def refresh(self): self.z.RefreshData(1)




    def counts(self):
        """The numbers the machine shows itself: registered users and attendance records."""
        out, self.count_err = {}, ''
        for k, code in (('users', 2), ('logs', 6)):
            v = None
            for args in ((1, code), (1, code, 0)):                 # some SDK versions want the (out) value as an argument too
                try:
                    r = self.z.GetDeviceStatus(*args)              # (ok, value) - the flag is not reliable on these machines, the value is
                    x = int(r[-1] if isinstance(r, tuple) else r)
                    if x > 0 or not isinstance(r, tuple) or r[0]: v = x
                    break
                except Exception as e: self.count_err = self.count_err or repr(e)
            out[k] = v
        return out

    def logs(self):
        """Every attendance record on the machine -> [(ID, 'YYYY-MM-DD HH:MM:SS', verify mode, in/out)]. Nothing is deleted from the machine."""
        self.z.ReadGeneralLogData(1)
        fn = r = None
        for name, args in (('SSR_GetGeneralLogData', (1,)), ('SSR_GetGeneralLogData', (1, 0)), ('GetGeneralLogData', (1,))):
            try: r = getattr(self.z, name)(*args); fn = (name, args); break
            except Exception as e: self.card_err = self.card_err or f'{name}: {e!r}'
        if fn is None: raise RuntimeError('cannot read the attendance records (' + self.card_err + ')')
        out = []
        while r[0]:
            v = r[1:]
            if fn[0] == 'GetGeneralLogData': uid, vm, io, t = str(v[1]), v[3], v[4], v[5:11]     # (machine, ID, machine, verify, in/out, y, m, d, h, mi, s)
            else: uid, vm, io, t = str(v[0]), v[1], v[2], v[3:9]                                 # (ID, verify, in/out, y, m, d, h, mi, s, workcode)
            try: out.append((uid, datetime(*[int(x) for x in t]).strftime('%Y-%m-%d %H:%M:%S'), int(vm), int(io)))
            except (ValueError, TypeError): pass
            r = getattr(self.z, fn[0])(*fn[1])
        return out



    def close(self):
        try: self.z.Disconnect()
        except Exception: pass
        try: self._co.CoUninitialize()
        except Exception: pass


# ---------------------------------------------------------------- machine connectivity (shown next to every machine)
COUNT_LOGGED = set()
MINFO = {}                                         # ip -> {'users', 'fp', 'face', 'logs', 'time'}  as the machine itself reports them
MSTAT, WATCH = {}, []                              # ip -> {'online', 'last'};  WATCH = IPs to check (kept up to date by the window)


def status_loop():
    while True:
        for ip in list(WATCH):
            if not ip: continue
            try: socket.create_connection((ip, int(cfg.get('port') or 4370)), 2).close(); ok = True
            except Exception: ok = False
            MSTAT.setdefault(ip, {'online': None, 'last': ''})['online'] = ok
        time.sleep(15)


def set_last(ip, text): MSTAT.setdefault(ip, {'online': None, 'last': ''})['last'] = text


# ---------------------------------------------------------------- sync engine






# ---------------------------------------------------------------- machines that are connected for the punch logs only
def log_only_machines(cfg): return [m for m in cfg['machines'] if m['ip'] and m.get('logs', True)]


def collect_logs_only(cfg):
    """Punch logs ticked: read the attendance records and the counts. Nothing is changed on the machine."""
    for m in log_only_machines(cfg):
        if STOP.is_set(): break
        name, ip = m['name'], m['ip']
        try:
            d = Dev(ip, cfg['port'], cfg['comm_key'])
            try:
                recs = d.logs(); new = save_punches([(ts, ts[:10], uid, uid, name, ip, VERIFY_NAME.get(vm, f'Mode {vm}'), io) for uid, ts, vm, io in recs]) if recs else 0
                c = d.counts()
                if c.get('logs') is None and recs: c['logs'] = len(recs)
                MINFO[ip] = dict(c, time=time.time())
            finally: d.close()
            set_last(ip, f'punch logs: +{new}  ({datetime.now():%H:%M})')
            if new: log(f'{name} {ip}: +{new} punch logs')
        except Exception as e: set_last(ip, f'FAILED ({e})'); log(f'{name} {ip}: punch logs FAILED ({e})')


















# ---------------------------------------------------------------- window
PRIMARY, PRIMARY_D, INK, MUTED, LINE, BG, GREEN = '#1565c0', '#0d47a1', '#1a1a1a', '#6b6b6b', '#e3e3e3', '#ffffff', '#1a7f37'  # PRIMARY = theme accent (was red, now blue)
ERROR_RED = '#c8000f'  # kept only for error / offline status text - a status colour, not a theme colour
FN, FB = ('Segoe UI', 10), ('Segoe UI', 10, 'bold')
try:
    import ctypes; ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID('ServisTyres.LeaveUploader.LP')     # own taskbar identity -> shows the LP icon, not the Python one
except Exception: pass
root = tk.Tk(); root.withdraw(); root.title('Leave Uploader - Servis Tyres'); root.configure(bg=BG)
try: logo = tk.PhotoImage(data=LOGO_B64)
except Exception: logo = None
try: _lp_icons = [tk.PhotoImage(data=ICON_LP_B64), tk.PhotoImage(data=ICON_LP_SM_B64)]; root.iconphoto(True, *_lp_icons)
except Exception:
    _lp_icons = None
    if logo:
        try: root.iconphoto(True, logo)
        except Exception: pass
LP_ICO = None


def _png_rgba(b):
    """Reads an 8-bit RGBA PNG with the standard library only -> (width, height, rows of bytearray RGBA)."""
    import struct, zlib
    pos, idat, w, h = 8, b'', 0, 0
    while pos < len(b):
        ln, typ = struct.unpack('>I4s', b[pos:pos + 8]); data = b[pos + 8:pos + 8 + ln]; pos += 12 + ln
        if typ == b'IHDR': w, h, bd, ct, _c, _f, il = struct.unpack('>IIBBBBB', data)
        elif typ == b'IDAT': idat += data
        elif typ == b'IEND': break
    if bd != 8 or ct != 6 or il != 0: raise ValueError('icon PNG must be 8-bit RGBA')
    raw, stride, rows, prev, p = zlib.decompress(idat), w * 4, [], bytearray(w * 4), 0
    for _y in range(h):
        f, line = raw[p], bytearray(raw[p + 1:p + 1 + stride]); p += 1 + stride
        for i in range(stride):
            a = line[i - 4] if i >= 4 else 0; u = prev[i]; c = prev[i - 4] if i >= 4 else 0
            if f == 1: line[i] = (line[i] + a) & 255
            elif f == 2: line[i] = (line[i] + u) & 255
            elif f == 3: line[i] = (line[i] + ((a + u) >> 1)) & 255
            elif f == 4:
                pa, pb, pc = abs(u - c), abs(a - c), abs(a + u - 2 * c)
                line[i] = (line[i] + (a if pa <= pb and pa <= pc else (u if pb <= pc else c))) & 255
        rows.append(line); prev = line
    return w, h, rows


def _png_resize(img, t):
    """Area-average resize (alpha weighted) to t x t -> rows of bytearray RGBA."""
    w, h, rows = img
    if w == t and h == t: return rows
    out = []
    for y in range(t):
        y0, y1 = y * h / t, (y + 1) * h / t; line = bytearray()
        for x in range(t):
            x0, x1 = x * w / t, (x + 1) * w / t; r = g = b = a = wt = 0.0
            for sy in range(int(y0), min(h, int(y1 + 0.999))):
                wy = min(sy + 1, y1) - max(sy, y0)
                for sx in range(int(x0), min(w, int(x1 + 0.999))):
                    k = wy * (min(sx + 1, x1) - max(sx, x0)); px = rows[sy]; o = sx * 4; al = px[o + 3] * k
                    r += px[o] * al; g += px[o + 1] * al; b += px[o + 2] * al; a += al; wt += k
            if a > 0: line += bytes((int(r / a + .5), int(g / a + .5), int(b / a + .5), int(a / wt + .5)))
            else: line += b'\x00\x00\x00\x00'
        out.append(line)
    return out


def _make_lp_ico():
    """Builds a real Windows .ico (16/24/32/48/64/128 px, classic BMP entries with alpha). Tk and the Windows taskbar do NOT read PNG-inside-ICO, which is why the LP icon did not show before."""
    import base64, struct
    big, small = _png_rgba(base64.b64decode(ICON_LP_B64)), _png_rgba(base64.b64decode(ICON_LP_SM_B64))
    entries = []
    for t in (16, 24, 32, 48, 64, 128):
        rows = _png_resize(small if t == 48 else big, t); pix = bytearray()
        for line in reversed(rows):                                                  # BMP rows run bottom-up, pixels are B G R A
            for x in range(t): o = x * 4; pix += bytes((line[o + 2], line[o + 1], line[o], line[o + 3]))
        mask = bytes(((t + 31) // 32) * 4 * t)
        entries.append((t, struct.pack('<IiiHHIIiiII', 40, t, t * 2, 1, 32, 0, len(pix) + len(mask), 0, 0, 0, 0) + bytes(pix) + mask))
    head, body, off = struct.pack('<HHH', 0, 1, len(entries)), b'', 6 + 16 * len(entries)
    for t, data in entries:
        head += struct.pack('<BBBBHHII', t if t < 256 else 0, t if t < 256 else 0, 0, 0, 1, 32, len(data), off); body += data; off += len(data)
    path = os.path.join(APP, 'lp.ico')
    with open(path, 'wb') as f: f.write(head + body)
    return path


try: LP_ICO = _make_lp_ico()
except Exception: LP_ICO = None
try:
    if LP_ICO: root.iconbitmap(default=LP_ICO)                                       # default = also the sign-in window and every dialog
except Exception: pass                                                               # (the WM_SETICON helper below still gives the icon to every window)


def set_win_icon(win):
    """Windows: hands the LP icon straight to the window (title bar + taskbar button) with WM_SETICON, so it shows even when Tk's own icon handling is skipped."""
    try:
        import ctypes
        if not LP_ICO or not hasattr(ctypes, 'windll'): return
        win.update_idletasks(); u = ctypes.windll.user32
        u.LoadImageW.restype = ctypes.c_void_p; u.LoadImageW.argtypes = [ctypes.c_void_p, ctypes.c_wchar_p, ctypes.c_uint, ctypes.c_int, ctypes.c_int, ctypes.c_uint]
        u.SendMessageW.argtypes = [ctypes.c_void_p, ctypes.c_uint, ctypes.c_void_p, ctypes.c_void_p]
        u.GetParent.restype = ctypes.c_void_p; u.GetParent.argtypes = [ctypes.c_void_p]
        hwnd = u.GetParent(win.winfo_id()) or win.winfo_id()
        for kind, metric in ((1, 11), (0, 49)):                                      # ICON_BIG / ICON_SMALL
            sz = u.GetSystemMetrics(metric); h = u.LoadImageW(None, LP_ICO, 1, sz, sz, 0x10)
            if h: u.SendMessageW(hwnd, 0x80, kind, h)
    except Exception: pass

_w, _h = min(1120, root.winfo_screenwidth() - 40), min(930, root.winfo_screenheight() - 90)
root.geometry(f'{_w}x{_h}+{max(0, (root.winfo_screenwidth() - _w) // 2)}+10'); root.minsize(min(980, _w), min(640, _h))


def setup_style():
    s = ttk.Style()
    try: s.theme_use('clam')
    except tk.TclError: pass
    s.configure('.', font=FN, background=BG, foreground=INK, focuscolor=BG)
    s.configure('TNotebook', background=BG, borderwidth=0, bordercolor=BG, lightcolor=BG, darkcolor=BG, tabmargins=(14, 8, 14, 0))
    s.configure('TNotebook.Tab', font=('Segoe UI', 11, 'bold'), padding=(26, 10), background='#f1f1f1', foreground=MUTED, bordercolor=BG, lightcolor=BG, darkcolor=BG)
    s.map('TNotebook.Tab', background=[('selected', PRIMARY), ('active', '#e2e2e2')], foreground=[('selected', 'white')], bordercolor=[('selected', PRIMARY)], lightcolor=[('selected', PRIMARY)], darkcolor=[('selected', PRIMARY)], expand=[('selected', (0, 0, 0, 0))])
    s.configure('TButton', font=FB, padding=(14, 7), background='#f2f2f2', foreground='#111111', bordercolor='#d0d0d0', lightcolor='#f2f2f2', darkcolor='#f2f2f2', relief='flat', focusthickness=0)
    s.map('TButton', background=[('pressed', '#d8d8d8'), ('active', '#e2e2e2')], foreground=[('disabled', '#a8a8a8')])
    s.configure('Primary.TButton', background=PRIMARY, foreground='white', bordercolor=PRIMARY, lightcolor=PRIMARY, darkcolor=PRIMARY)
    s.map('Primary.TButton', background=[('pressed', '#0a3d91'), ('active', PRIMARY_D)])
    s.configure('Ghost.TButton', padding=(6, 3), foreground=PRIMARY)
    for w in ('TEntry', 'TCombobox'):
        s.configure(w, padding=(7, 5), fieldbackground='white', bordercolor=LINE, lightcolor=LINE, darkcolor=LINE, insertcolor=PRIMARY)
        s.map(w, bordercolor=[('focus', PRIMARY)], lightcolor=[('focus', PRIMARY)], darkcolor=[('focus', PRIMARY)])
    s.configure('Card.TCheckbutton', background='white', foreground=INK, font=FN, indicatorbackground='white', indicatorforeground=INK, focuscolor='white', indicatorsize=17, indicatormargin=(0, 0, 8, 0))
    s.map('Card.TCheckbutton', background=[('active', 'white')], indicatorbackground=[('selected', PRIMARY), ('!selected', 'white')], indicatorforeground=[('selected', 'white')])
    s.configure('Treeview', rowheight=24, fieldbackground='white', background='white', bordercolor=LINE, font=('Segoe UI', 9))
    s.configure('Treeview.Heading', font=FB, background='#f1f1f1', foreground=INK, relief='flat', padding=(6, 5))
    s.map('Treeview', background=[('selected', '#fde3e5')], foreground=[('selected', INK)])
    s.configure('Vertical.TScrollbar', background='#c9c9c9', troughcolor=BG, bordercolor=BG, lightcolor='#c9c9c9', darkcolor='#c9c9c9', arrowcolor=INK, gripcount=0)


setup_style()


def make_card(parent, title=None, px=16, py=12):
    outer = tk.Frame(parent, bg=LINE); inner = tk.Frame(outer, bg='white'); inner.pack(fill='both', expand=True, padx=1, pady=1)
    if title:
        tk.Label(inner, text=title, font=('Segoe UI', 11, 'bold'), fg=INK, bg='white').pack(anchor='w', padx=px, pady=(py, 0))
        tk.Frame(inner, bg=LINE, height=1).pack(fill='x', padx=px, pady=(7, 0))
    body = tk.Frame(inner, bg='white'); body.pack(fill='both', expand=True, padx=px, pady=py)
    return outer, body


def note(parent, text, **kw): return tk.Label(parent, text=text, bg='white', fg=MUTED, font=('Segoe UI', 9), justify='left', wraplength=kw.pop('wrap', 980), **kw)
def lbl(parent, text, **kw): return tk.Label(parent, text=text, bg='white', fg=kw.pop('fg', MUTED), font=kw.pop('font', FN), **kw)


CANVAS = {}


def scroll_tab(tab):
    """A tab whose content scrolls (small laptop screens). Returns the frame to put the content in."""
    c = tk.Canvas(tab, bg=BG, highlightthickness=0); sc = ttk.Scrollbar(tab, orient='vertical', command=c.yview)
    inner = tk.Frame(c, bg=BG); win = c.create_window((0, 0), window=inner, anchor='nw')
    inner.bind('<Configure>', lambda e: c.configure(scrollregion=c.bbox('all'))); c.bind('<Configure>', lambda e: c.itemconfig(win, width=e.width))
    c.configure(yscrollcommand=sc.set); sc.pack(side='right', fill='y'); c.pack(side='left', fill='both', expand=True)
    CANVAS[str(tab)] = c
    return inner


def _wheel(e):
    c = CANVAS.get(nb.select())
    if c and e.widget.winfo_toplevel() is root and not isinstance(e.widget, (tk.Text, ttk.Treeview, ttk.Combobox)): c.yview_scroll(-1 * (e.delta // 120), 'units')


root.bind_all('<MouseWheel>', _wheel)


def _dialog(title, parent):
    win = tk.Toplevel(root); win.title(title); win.configure(bg='white'); win.resizable(False, False)
    if parent is not None and parent.winfo_viewable():
        try: win.transient(parent)
        except tk.TclError: pass
    win.attributes('-topmost', True)
    return win


def _center(win, parent):
    win.update_idletasks()
    if parent is not None and parent.winfo_viewable(): x, y = parent.winfo_rootx() + (parent.winfo_width() - win.winfo_width()) // 2, parent.winfo_rooty() + 120
    else: x, y = (win.winfo_screenwidth() - win.winfo_width()) // 2, (win.winfo_screenheight() - win.winfo_height()) // 3
    win.geometry('+%d+%d' % (max(0, x), max(0, y)))


def _wrong(win, err):
    PW_FAIL['n'] += 1
    if PW_FAIL['n'] >= 5: PW_FAIL.update(n=0, until=time.time() + 60); win.destroy(); log('5 wrong passwords - locked for 60 seconds.'); return
    err.set(f'Wrong password ({5 - PW_FAIL["n"]} tries left)')


def _locked_msg():
    if time.time() < PW_FAIL['until']:
        messagebox.showwarning('Locked', f'Too many wrong passwords. Try again in {int(PW_FAIL["until"] - time.time()) + 1} seconds.'); return True
    return False


def _verify_session(p):
    """The protection password set by the Admin. The Admin may also use his own sign-in password or the reset key (so he can never lock himself out)."""
    try:
        if prot_ok(p): return True
        if SESSION.get('admin'):
            rec = users_read()['users'].get(ukey(SESSION.get('id', '')))
            return bool(rec and _pw_ok(rec, p)) or check_master(nz(p)) or check_password(nz(p))
    except Exception: pass
    return False


def ask_password(why='This action', login=False):
    """Everything except the Dashboard (other tabs, Unlock to edit, Save of changed settings, Stop, Exit) needs the PROTECTION password. Only the Admin sets it; users cannot change it."""
    if not LOGIN_REQUIRED or not SESSION.get('id'): return True
    if EDIT['on'] and time.time() <= EDIT['until']:                                 # already unlocked with 'Unlock to edit': the password is not asked again
        EDIT['until'] = time.time() + EDIT_SECS; return True
    try: is_set = bool(prot_info())
    except Exception: is_set = True
    if not is_set:
        if SESSION.get('admin'): return True                                     # nothing to enter until the Admin has set it (Sourcing > Login > Protection password)
        messagebox.showwarning('Password', 'The Admin has not set the protection password yet. Ask the Admin.', parent=root if root.winfo_viewable() else None); return False
    if _locked_msg(): return False
    win = _dialog('Password', root if root.winfo_viewable() else None); pw, err, res = tk.StringVar(), tk.StringVar(), {'ok': False}
    tk.Label(win, text='Enter the password', font=('Segoe UI', 12, 'bold'), fg=INK, bg='white').pack(anchor='w', padx=22, pady=(16, 2))
    tk.Label(win, text=f'{why}\n(the password is set by the Admin)', font=('Segoe UI', 9), fg=MUTED, bg='white', justify='left', wraplength=340).pack(anchor='w', padx=22, pady=(0, 8))
    e = ttk.Entry(win, textvariable=pw, show='*', width=32, font=('Segoe UI', 11)); e.pack(padx=22, pady=(0, 6))
    tk.Label(win, textvariable=err, font=('Segoe UI', 9), fg=ERROR_RED, bg='white').pack(anchor='w', padx=22)

    def go(_e=None):
        if _verify_session(pw.get()): PW_FAIL['n'] = 0; res['ok'] = True; win.destroy()
        else: pw.set(''); _wrong(win, err)
    bf = tk.Frame(win, bg='white'); bf.pack(anchor='e', padx=22, pady=14)
    ttk.Button(bf, text='OK', style='Primary.TButton', command=go).pack(side='left'); ttk.Button(bf, text='Cancel', command=win.destroy).pack(side='left', padx=(8, 0))
    win.bind('<Return>', go); win.bind('<Escape>', lambda _e: win.destroy())
    _center(win, root if root.winfo_viewable() else None); win.grab_set(); e.focus_set(); root.wait_window(win)
    return res['ok']


def reset_password(parent=None):
    """Set a new password. Needs the reset key (built into the exe)."""
    if _locked_msg(): return
    win = _dialog('Reset password', parent); vk, vn, vc, err = tk.StringVar(), tk.StringVar(), tk.StringVar(), tk.StringVar(); first = None
    tk.Label(win, text='Reset password', font=('Segoe UI', 12, 'bold'), fg=INK, bg='white').pack(anchor='w', padx=22, pady=(16, 6))
    for text, var in (('Reset key', vk), ('New password  (at least 6 characters)', vn), ('Confirm new password', vc)):
        tk.Label(win, text=text, font=('Segoe UI', 9), fg=MUTED, bg='white').pack(anchor='w', padx=22)
        e = ttk.Entry(win, textvariable=var, show='*', width=30, font=('Segoe UI', 11)); e.pack(padx=22, pady=(0, 6)); first = first or e
    tk.Label(win, textvariable=err, font=('Segoe UI', 9), fg=ERROR_RED, bg='white').pack(anchor='w', padx=22)

    def go(_e=None):
        if not check_master(vk.get()): vk.set(''); _wrong(win, err); return
        if len(vn.get()) < 6: err.set('The new password needs at least 6 characters'); return
        if vn.get() != vc.get(): err.set('The two passwords are different'); return
        set_password(vn.get()); PW_FAIL['n'] = 0; log('Password changed.'); win.destroy(); messagebox.showinfo('Password', 'The new password is saved.')

    bf = tk.Frame(win, bg='white'); bf.pack(anchor='e', padx=22, pady=14)
    ttk.Button(bf, text='Save password', style='Primary.TButton', command=go).pack(side='left'); ttk.Button(bf, text='Cancel', command=win.destroy).pack(side='left', padx=(8, 0))
    win.bind('<Return>', go); win.bind('<Escape>', lambda _e: win.destroy())
    _center(win, parent); win.grab_set(); first.focus_set(); root.wait_window(win)


# ---- editing is locked: entries, tick boxes, add / remove machine are disabled until the password is entered (one password unlocks everything; re-locks by the lock button, Sign Out or 3 minutes without use)
EDIT, EDIT_SECS = {'on': False, 'until': 0.0}, 180
LOCK_BTNS = ('+ Add machine', '\u2715', 'Browse')


def _walk(w):
    yield w
    for c in w.winfo_children():
        if isinstance(c, tk.Toplevel) and c is not globals().get('data_win'): continue         # other windows (restore / password boxes) manage themselves
        yield from _walk(c)


def apply_lock():
    try: free = {str(mt_box), str(mt_n), str(mt_save), str(dash_on), str(src_show), str(src_login), str(src_email)}                                                               # the report date filters only choose what to look at
    except NameError: free = set()
    for _n in ('lp_cpl_v', 'lp_upl_v', 'adm_show'):
        _v = globals().get(_n)
        if _v is not None: free.add(str(_v))
    free.update(globals().get('SR_FREE', ()))
    st = ['!disabled'] if EDIT['on'] else ['disabled']
    for w in _walk(root):
        if isinstance(w, ttk.Combobox): continue
        if str(w) in globals().get('ADMIN_W', ()): continue                                              # Login users table: only the Admin unlocks it
        if isinstance(w, ttk.Entry) and str(w.cget('textvariable')) in free: continue
        if isinstance(w, ttk.Checkbutton) and str(w.cget('variable')) in free: continue                     # Mail Test options are not settings
        if isinstance(w, (ttk.Entry, ttk.Checkbutton)) or (isinstance(w, ttk.Button) and str(w.cget('text')) in LOCK_BTNS): w.state(st)


def set_lock(locked):
    EDIT['on'] = not locked; EDIT['until'] = time.time() + EDIT_SECS; apply_lock()
    b = globals().get('edit_btn')
    if b is not None: b.config(text='Editing - click to lock' if EDIT['on'] else 'Unlock to edit')


def unlock_ui():
    if ask_password('Enter the password to edit'): set_lock(False)


def toggle_edit(): set_lock(True) if EDIT['on'] else unlock_ui()


def _activity(e):
    try:
        w = e.widget
        if EDIT['on']: EDIT['until'] = time.time() + EDIT_SECS
        elif e.type == tk.EventType.ButtonPress and isinstance(w, (ttk.Entry, ttk.Checkbutton, ttk.Button)) and not isinstance(w, ttk.Combobox) and w.winfo_toplevel() in (root, globals().get('data_win')) and str(w) not in globals().get('ADMIN_W', ()) and w.instate(['disabled']): unlock_ui()
    except Exception: pass


root.bind_all('<Button-1>', _activity, add='+'); root.bind_all('<Key>', _activity, add='+')


def guarded(fn, why):
    if ask_password(why): return fn()


def stop_sync():
    if ask_password('Stop the sync'): STOP.set(); log('Stopped (password entered).')


def exit_app():
    unlocked = EDIT['on'] and time.time() <= EDIT['until']
    if not ask_password('Exit Leave Uploader - the sync and the daily e-mail stop'): return
    if unlocked and not messagebox.askyesno('Exit', 'Exit Leave Uploader? The sync and the daily e-mail stop.', parent=root): return
    STOP.set(); flush_events(); root.destroy()


def sign_out():
    """Back to the sign-in page: the screen is cleared of this user's data, another user (or the same one) signs in. The sync / e-mail keep running in the background."""
    if LP_STATE.get('busy'): messagebox.showinfo('Sign out', 'A file is still being processed - please wait until it is finished, then sign out.', parent=root); return
    if not messagebox.askyesno('Sign out', f'Sign out {SESSION.get("id", "")}?', parent=root): return
    log(f'Signed out: {SESSION.get("id", "")}'); root.withdraw()
    try:
        lp_refresh(); sr_tree.delete(*sr_tree.get_children()); SR_ROWS.clear(); sr_cnt.set(''); sr_reset()             # the next user must not see this user's file, results or searches
    except Exception: pass
    SESSION.update(id='', name='', admin=False); PEND.update(n=0, popup=True); pend_lbl.pack_forget(); set_lock(True)
    try: nb.select(tab_dash); TAB['cur'] = nb.select()
    except Exception: pass
    users_refresh()
    if decibel_login_gate(): root.deiconify(); set_win_icon(root); users_refresh()
    else: STOP.set(); flush_events(); root.destroy()                                                       # the sign-in page was closed without signing in: the program closes


# ---- header: logo, title, status pill
hd = tk.Frame(root, bg='white'); hd.pack(fill='x')
if logo: tk.Label(hd, image=logo, bg='white').pack(side='left', padx=(18, 14), pady=4)
tb = tk.Frame(hd, bg='white'); tb.pack(side='left')
tk.Label(tb, text='Leave Uploader', font=('Segoe UI', 21, 'bold'), fg=INK, bg='white').pack(anchor='w')
tk.Label(tb, text='Servis Tyres  |  Leave posting and Decibel verification', font=('Segoe UI', 9), fg=MUTED, bg='white').pack(anchor='w')
pill = tk.Label(hd, text='\u25cf  STOPPED', font=('Segoe UI', 10, 'bold'), fg=INK, bg='#eeeeee', padx=16, pady=6)                       # status pill is no longer shown
ttk.Button(hd, text='Exit', style='Primary.TButton', command=lambda: exit_app()).pack(side='right', padx=(0, 4))
edit_btn = ttk.Button(hd, text='Unlock to edit', command=lambda: toggle_edit()); edit_btn.pack(side='right', padx=(0, 4))
ttk.Button(hd, text='Change Password', command=lambda: change_pw_dialog(root, SESSION.get('id', ''))).pack(side='right', padx=(0, 4))
ttk.Button(hd, text='Sign Out', command=lambda: sign_out()).pack(side='right', padx=(0, 4))
pend_lbl = tk.Label(hd, text='', font=FB, fg='white', bg=ERROR_RED, padx=12, pady=5, cursor='hand2'); pend_lbl.bind('<Button-1>', lambda _e: open_users_panel())      # shown to the Admin while sign-up requests wait
tk.Frame(root, bg=PRIMARY, height=4).pack(fill='x')

nb = ttk.Notebook(root); nb.pack(fill='both', expand=True, padx=8, pady=(4, 4))
tab_dash, tab_data, tab_mt, tab_conn, tab_rep, tab_mail = (tk.Frame(nb, bg=BG) for _ in range(6))
# visible tabs: Dashboard + Verification Reports. Login opens as its own window (button on the Dashboard). Mail Test / Connectivity / Email frames are NOT added to the notebook (hidden).
for t, n in ((tab_dash, 'Dashboard'), (tab_rep, 'Sourcing')): nb.add(t, text=n)
TAB = {'cur': nb.select() or nb.tabs()[0]}


def _tab_click(e):
    """Clicking another tab asks for the password every time; the tab changes only when it is right."""
    try: idx = nb.index(f'@{e.x},{e.y}')
    except tk.TclError: return None                                                  # not on a tab
    if nb.tabs()[idx] == TAB['cur']: return None
    if ask_password('Enter the password to open the tab "' + nb.tab(idx, 'text') + '"'):
        TAB['cur'] = nb.tabs()[idx]; nb.select(idx)
    return 'break'


def _tab_changed(_e=None):
    c = nb.select()
    if c != TAB['cur']: nb.select(TAB['cur'])                                          # any other way of switching (keyboard ...) is undone


nb.bind('<Button-1>', _tab_click); nb.bind('<<NotebookTabChanged>>', _tab_changed)
for _k in ('<Control-Tab>', '<Control-Shift-Tab>', '<Control-ISO_Left_Tab>', '<Control-Prior>', '<Control-Next>', '<Left>', '<Right>'):
    try: nb.bind(_k, lambda _e: 'break')
    except tk.TclError: pass   # ISO_Left_Tab sirf Linux/X11 par hota hai
# buttons of the Connectivity tab stay visible at the bottom of the tab; everything above them scrolls
bt = tk.Frame(tab_conn, bg='#f6f6f6', highlightthickness=1, highlightbackground=LINE); bt.pack(side='bottom', fill='x')
ttk.Button(bt, text='Save + Start auto logs', style='Primary.TButton', command=lambda: start_auto()).pack(side='left', padx=(12, 0), pady=8)
ttk.Button(bt, text='Collect logs now', command=lambda: sync_now()).pack(side='left', padx=8, pady=8)
ttk.Button(bt, text='Stop', command=lambda: stop_sync()).pack(side='left', pady=8)
bc, br, bm = scroll_tab(tab_conn), scroll_tab(tab_rep), scroll_tab(tab_mail)
data_win = tk.Toplevel(root); data_win.withdraw(); data_win.title('Login'); data_win.configure(bg=BG); data_win.resizable(False, False)       # opened with the Login button
data_win.protocol('WM_DELETE_WINDOW', data_win.withdraw); data_win.bind('<Escape>', lambda _e: data_win.withdraw())
bd = data_win

# ---- settings variables
S = lambda k: tk.StringVar(value=str(cfg[k])); B = lambda k: tk.BooleanVar(value=bool(cfg[k]))
interval, comm = S('interval'), S('comm_key')
list_url, dc_user, dc_pass = S('list_url'), S('dc_user'), S('dc_pass')
wh_url, lb_url, rep_dir, rep_min, rep_auto = S('wh_url'), S('lb_url'), S('rep_dir'), S('rep_min'), B('rep_auto')
dash_box, dash_sec, dash_days, dash_on = S('dash_box'), S('dash_sec'), S('dash_days'), tk.BooleanVar(value=True)
mail_on, mail_to, mail_server, mail_port, mail_user, mail_pass, mail_time = B('mail_on'), S('mail_to'), S('mail_server'), S('mail_port'), S('mail_user'), S('mail_pass'), S('mail_time')

# ================================================================ Connectivity tab
c2o, c2 = make_card(bc, 'Machines  (IN / OUT / Colony gates)'); c2o.pack(fill='x', padx=12, pady=6)
minner = tk.Frame(c2, bg='white'); minner.pack(fill='x')
for c, t in enumerate(('Punch logs', 'Machine name', 'IP address', 'Connectivity', 'UserCount', 'Log Count', 'Last sync', '')): lbl(minner, t, font=('Segoe UI', 9, 'bold')).grid(row=0, column=c, sticky='w', padx=(0, 8), pady=(0, 4))
mrows = []


def regrid():
    for i, r in enumerate(mrows, 1):
        for c, w in enumerate(r['w']): w.grid(row=i, column=c, sticky='w', padx=(0, 8), pady=2)


def add_row(m=None):
    m = m or {'name': f'Machine {len(mrows) + 1}', 'ip': '', 'on': True, 'logs': True}
    r = {'on': tk.BooleanVar(value=bool(m.get('on', True))), 'logs': tk.BooleanVar(value=bool(m.get('logs', True))), 'name': tk.StringVar(value=m.get('name', '')), 'ip': tk.StringVar(value=m.get('ip', ''))}
    r['st'] = lbl(minner, '-', width=14, anchor='w'); r['last'] = lbl(minner, '', font=('Segoe UI', 9), width=30, anchor='w'); r['cnt'] = [lbl(minner, '-', width=9, anchor='center', fg=INK) for _ in range(2)]
    r['w'] = [ttk.Checkbutton(minner, variable=r['logs'], style='Card.TCheckbutton'), ttk.Entry(minner, textvariable=r['name'], width=16), ttk.Entry(minner, textvariable=r['ip'], width=16),
              r['st'], *r['cnt'], r['last'], ttk.Button(minner, text='\u2715', width=3, style='Ghost.TButton', command=lambda r=r: remove_row(r))]
    mrows.append(r); regrid(); apply_lock()


def remove_row(r):
    for w in r['w']: w.destroy()
    mrows.remove(r); regrid()


for _m in cfg['machines']: add_row(_m)
mb = tk.Frame(c2, bg='white'); mb.pack(fill='x', pady=(8, 0))
ttk.Button(mb, text='+ Add machine', command=lambda: add_row()).pack(side='left'); ttk.Button(mb, text='Refresh counts', command=lambda: refresh_counts()).pack(side='left', padx=(8, 0))
note(mb, 'Punch logs = the attendance records of this machine are collected (nothing is ever changed on the machine).  \u2715 = remove the machine from the list.', wrap=640).pack(side='left', padx=14)

c3o, c3 = make_card(bc, 'Options'); c3o.pack(fill='x', padx=12, pady=6)
r3 = tk.Frame(c3, bg='white'); r3.pack(fill='x')
lbl(r3, 'Check every').pack(side='left'); ttk.Entry(r3, textvariable=interval, width=6, justify='center').pack(side='left', padx=6); lbl(r3, 'seconds').pack(side='left', padx=(0, 22))
lbl(r3, 'Comm Key').pack(side='left'); ttk.Entry(r3, textvariable=comm, width=8, justify='center').pack(side='left', padx=6)

busy, auto_t = threading.Lock(), [None]


def refresh_counts():
    """Ask every machine for UserCount / Fp Count / Fc Count / Log Count now."""
    if not busy.acquire(blocking=False): messagebox.showinfo('Machines', 'A sync is running - the numbers are updated at the end of every sync.'); return

    def work():
        try:
            for m in [x for x in cfg['machines'] if x['ip']]:
                try:
                    d = Dev(m['ip'], cfg['port'], cfg['comm_key'])
                    try:
                        c = d.counts()
                        if c.get('logs') is None: c['logs'] = len(d.logs())
                        MINFO[m['ip']] = dict(c, time=time.time())
                    finally: d.close()
                except Exception as e: log(f'{m["name"]} {m["ip"]}: counts failed ({e})')
        finally: busy.release()
    threading.Thread(target=work, daemon=True).start()


def save():
    """Writes the settings. A change needs the password; when nothing was changed nothing is asked."""
    try:
        mt = datetime.strptime(mail_time.get().strip(), '%H:%M').strftime('%H:%M')      # 8:00 is kept as 08:00
        new = dict(interval=max(10, int(interval.get())), comm_key=int(comm.get()),
                   list_url=list_url.get().strip(), wh_url=wh_url.get().strip(), lb_url=lb_url.get().strip(), rep_dir=rep_dir.get().strip(), rep_min=max(1, int(rep_min.get())), list_min=max(1, int(rep_min.get())), rep_auto=rep_auto.get(), dash_box=dash_box.get().strip(), dash_sec=max(15, int(dash_sec.get())), dash_days=max(1, int(dash_days.get())), dc_user=dc_user.get().strip(), dc_pass=dc_pass.get(),
                   mail_on=mail_on.get(), mail_to=mail_to.get().strip(), mail_server=mail_server.get().strip(), mail_port=int(mail_port.get()), mail_user=mail_user.get().strip(),
                   mail_pass=mail_pass.get(), mail_time=mt)
    except ValueError:
        messagebox.showerror('Check settings', 'Seconds, minutes, Comm Key and port must be numbers, and the e-mail time must look like 20:00'); return False
    new['machines'] = [{'name': r['name'].get().strip() or 'Machine', 'ip': r['ip'].get().strip(), 'on': r['on'].get(), 'logs': r['logs'].get()} for r in mrows]
    changed = any(cfg.get(k) != v for k, v in new.items())
    if changed and not EDIT['on'] and not ask_password('Save the changed settings'): return False
    retime = cfg.get('rep_min') != new['rep_min'] or (new['rep_auto'] and not cfg.get('rep_auto'))             # new interval / timer switched on -> the next run is counted from now
    cfg.update(new); save_json(CFG_FILE, cfg)
    if retime: REP_NEXT[0] = time.time() + new['rep_min'] * 60
    if changed and SESSION.get('id'):                                                      # every PC takes the new settings from the server folder
        try: settings_publish(); log('Settings saved to the server folder - every PC takes them over automatically.')
        except Exception as e: messagebox.showwarning('Settings', f'The settings are saved on this PC only - the server folder could not be reached:\n{e}', parent=root)
    return True


def cycle():
    """Collect the punch logs of the machines (the reports have their own timer)."""
    if not busy.acquire(blocking=False): log('A log collection is already running.'); return
    try: collect_logs_only(cfg)
    except Exception as e: log(f'Error: {e}')
    finally: busy.release()


def sync_now(force=False, full=False):
    if not save(): return
    if not log_only_machines(cfg): messagebox.showinfo('Leave Uploader', 'Enter at least one machine IP and tick Punch logs'); return
    if not (auto_t[0] and auto_t[0].is_alive()): STOP.clear()
    threading.Thread(target=cycle, daemon=True).start()


def loop():
    while not STOP.is_set():
        cycle(); STOP.wait(cfg['interval'])
    log('Auto log collection stopped')


def start_auto():
    if not save(): return
    if not log_only_machines(cfg): messagebox.showinfo('Leave Uploader', 'Enter at least one machine IP and tick Punch logs'); return
    if auto_t[0] and auto_t[0].is_alive() and not STOP.is_set(): log('Auto log collection is already running.'); return
    STOP.clear(); auto_t[0] = threading.Thread(target=loop, daemon=True); auto_t[0].start(); log(f'Auto log collection started (every {cfg["interval"]} s)')


# ================================================================ Data tab: employee list
d1o, d1 = make_card(bd); d1o.pack(fill='x', padx=12, pady=(10, 6))                  # (card title, description and the 'Employee list link' row were removed - the link stays as saved in the settings)
lc = tk.Frame(d1, bg='white'); lc.pack(fill='x', pady=3)
lbl(lc, 'Decibel User ID', width=18, anchor='w').pack(side='left'); ttk.Entry(lc, textvariable=dc_user, width=20).pack(side='left', padx=(0, 20))
lbl(lc, 'Password').pack(side='left'); dc_pw_e = ttk.Entry(lc, textvariable=dc_pass, width=22, show='*'); dc_pw_e.pack(side='left', padx=8)
dc_show = tk.BooleanVar(value=False)
tk.Checkbutton(lc, text='Show', variable=dc_show, bg='white', activebackground='white', fg=MUTED, font=FN, bd=0, highlightthickness=0, command=lambda: dc_pw_e.config(show='' if dc_show.get() else '*')).pack(side='left')


def list_now():
    if save(): threading.Thread(target=lambda: refresh_list(cfg, True), daemon=True).start()


def open_login():
    data_win.deiconify(); _center(data_win, root); data_win.lift(); data_win.focus_force()


def open_register_folder():
    d = os.path.join(APP, 'Register'); os.makedirs(d, exist_ok=True)
    try: os.startfile(d)
    except Exception: messagebox.showinfo('Register folder', d)


ld = tk.Frame(d1, bg='white'); ld.pack(fill='x', pady=(8, 0))
ttk.Button(ld, text='Save', command=save).pack(side='left'); ttk.Button(ld, text='Download / check list now', style='Primary.TButton', command=list_now).pack(side='left', padx=8)
ttk.Button(ld, text='Open register folder', command=open_register_folder).pack(side='left')
# ================================================================ Mail Test tab: read the Outlook mailbox (READ ONLY - nothing is deleted / moved / replied / marked as read)
mt_box, mt_n, mt_save = tk.StringVar(value='td.timeoffice@servis.com'), tk.StringVar(value='30'), tk.BooleanVar(value=False)
MT_DIR, mt_res = os.path.join(APP, 'MailTest'), queue.Queue()
m1o, m1 = make_card(tab_mt, 'Mail test  (Outlook, read only)'); m1o.pack(fill='x', padx=12, pady=(10, 6))
note(m1, 'Reads the latest mails of the mailbox through the Outlook desktop app on this PC (Outlook must be open) and shows sender, subject, attachments and the start of the mail text. '
         '"Run mail test" changes nothing (nothing is deleted, moved, answered or marked as read). "Reply OK to the unread mail" shows the newest unread mail, asks you to confirm, and then sends the reply "OK" to its sender only.').pack(anchor='w', pady=(0, 8))
mr = tk.Frame(m1, bg='white'); mr.pack(fill='x', pady=3)
lbl(mr, 'Mailbox', fg=INK, font=FB, width=10, anchor='w').pack(side='left'); ttk.Entry(mr, textvariable=mt_box, width=38).pack(side='left', padx=(0, 20))
lbl(mr, 'Latest mails').pack(side='left'); ttk.Entry(mr, textvariable=mt_n, width=6, justify='center').pack(side='left', padx=8)
mr2 = tk.Frame(m1, bg='white'); mr2.pack(fill='x', pady=3)
ttk.Checkbutton(mr2, text='Also save the Excel / CSV attachments to the test folder', variable=mt_save, style='Card.TCheckbutton').pack(side='left')
mr3 = tk.Frame(m1, bg='white'); mr3.pack(fill='x', pady=(8, 0))
mt_run = ttk.Button(mr3, text='Run mail test', style='Primary.TButton'); mt_run.pack(side='left')
mt_rep = ttk.Button(mr3, text='Reply "OK" to the unread mail', command=lambda: run_reply_test()); mt_rep.pack(side='left', padx=(8, 0))
mt_st = tk.StringVar(value='')


def mt_copy():
    root.clipboard_clear(); root.clipboard_append(mt_text.get('1.0', 'end').strip()); mt_st.set('Result copied - paste it in the chat.')


def mt_folder():
    os.makedirs(MT_DIR, exist_ok=True)
    try: os.startfile(MT_DIR)
    except Exception: messagebox.showinfo('Test folder', MT_DIR)


ttk.Button(mr3, text='Copy result', command=mt_copy).pack(side='left', padx=8); ttk.Button(mr3, text='Open test folder', command=mt_folder).pack(side='left')
tk.Label(mr3, textvariable=mt_st, bg='white', fg=MUTED, font=FN).pack(side='left', padx=14)
m2o, m2 = make_card(tab_mt, 'Result'); m2o.pack(fill='both', expand=True, padx=12, pady=(6, 10))
mt_text = tk.Text(m2, height=16, font=('Consolas', 10), bg='#f6f6f6', fg=INK, relief='flat', bd=0, padx=10, pady=8, wrap='word'); mt_sb = ttk.Scrollbar(m2, orient='vertical', command=mt_text.yview)
mt_text.configure(yscrollcommand=mt_sb.set); mt_sb.pack(side='right', fill='y'); mt_text.pack(fill='both', expand=True)


def mt_inbox(ns, mailbox, out):
    """Inbox of the mailbox: one of the Outlook accounts, or a shared mailbox, or (if neither) the default Inbox of this Outlook."""
    inbox = None
    for st in ns.Folders:                                                            # the mailbox is one of the accounts ...
        if mailbox.lower() in st.Name.lower():
            try: inbox = st.Folders['Inbox']; break
            except Exception: pass
    if inbox is None:                                                                # ... or a shared mailbox
        try:
            rcp = ns.CreateRecipient(mailbox); rcp.Resolve()
            if rcp.Resolved: inbox = ns.GetSharedDefaultFolder(rcp, 6)
        except Exception: out.append('(not a shared mailbox)')
    if inbox is None: out.append(f'\n{mailbox} is not a separate mailbox here - using the default Inbox of this Outlook (the mails that arrive on this PC).'); inbox = ns.GetDefaultFolder(6)
    return inbox


def mail_test_worker(mailbox, n, save):
    """Runs in its own thread (Outlook = COM, so the thread needs CoInitialize). Returns the report as one text."""
    out = []
    try:
        import pythoncom
        from win32com.client import Dispatch
    except ImportError: return 'pywin32 is not installed on this PC (needed for Outlook). Install it:  pip install pywin32'
    try: import win32timezone                                                        # only needed to read the mail dates; if it is missing the dates show "(date n/a)" and everything else works
    except ImportError: pass
    pythoncom.CoInitialize()
    try:
        ns = Dispatch('Outlook.Application').GetNamespace('MAPI')
        out.append('=== Accounts / mailboxes in Outlook ===')
        out += ['  - ' + st.Name for st in ns.Folders]
        try:
            cu = ns.CurrentUser; ad = ''
            try: ad = cu.AddressEntry.GetExchangeUser().PrimarySmtpAddress
            except Exception: ad = cu.Address
            out.append(f'Signed in as: {cu.Name}  <{ad}>')
        except Exception: pass
        inbox = mt_inbox(ns, mailbox, out)
        out.append(f'\nFolder: {inbox.FolderPath}   |   mails in it: {inbox.Items.Count}')
        items = inbox.Items; items.Sort('[ReceivedTime]', True)                      # newest first
        out.append(f'\n=== Latest {n} mails ===')
        k = 0
        for m in items:
            if k >= n: break
            try:
                if m.Class != 43: continue                                           # normal mail items only
                k += 1
                names = [m.Attachments.Item(i).FileName for i in range(1, m.Attachments.Count + 1)]
                sender = ''
                try:
                    if m.SenderEmailType == 'EX': sender = m.Sender.GetExchangeUser().PrimarySmtpAddress
                except Exception: pass
                sender = sender or m.SenderEmailAddress
                body = ' '.join((m.Body or '').split())
                try: rt = f'{m.ReceivedTime:%d-%b-%Y %H:%M}'
                except Exception: rt = '(date n/a)'
                out += [f'\n#{k}  {rt}   {"UNREAD" if m.UnRead else "read"}', f'   From   : {m.SenderName}  <{sender}>', f'   Subject: {m.Subject}',
                        f'   Attach : {", ".join(names) if names else "- none -"}', f'   Body   : {body[:200]}{"..." if len(body) > 200 else ""}']
                if save:
                    for i, nm in enumerate(names, 1):
                        if nm.lower().endswith(('.xlsx', '.xls', '.xlsm', '.csv')):
                            os.makedirs(MT_DIR, exist_ok=True); m.Attachments.Item(i).SaveAsFile(os.path.join(MT_DIR, f'{k}_{re.sub(r"[^A-Za-z0-9._ -]", "_", nm)}'))
            except Exception as e: out.append(f'   (mail #{k} could not be read: {e})')
        out.append(f'\nTest complete - {k} mails read.' + (f'  Attachments saved in {MT_DIR}' if save else ''))
    except Exception as e: out.append(f'\nOutlook error: {e}\n(Outlook desktop must be installed and open on this PC.)')
    finally: pythoncom.CoUninitialize()
    return '\n'.join(out)


def reply_find_worker(mailbox):
    """Finds the newest UNREAD mail (nothing is changed yet). Result goes to mt_res as ('confirm', info) or text."""
    try:
        import pythoncom
        from win32com.client import Dispatch
    except ImportError: return 'pywin32 is not installed on this PC (needed for Outlook). Install it:  pip install pywin32'
    try: import win32timezone                                                        # only needed to read the mail dates; if it is missing the dates show "(date n/a)" and everything else works
    except ImportError: pass
    pythoncom.CoInitialize()
    try:
        ns, out = Dispatch('Outlook.Application').GetNamespace('MAPI'), []
        inbox = mt_inbox(ns, mailbox, out)
        items = inbox.Items.Restrict('[UnRead] = true'); items.Sort('[ReceivedTime]', True)
        for m in items:
            if m.Class != 43: continue
            sender = ''
            try:
                if m.SenderEmailType == 'EX': sender = m.Sender.GetExchangeUser().PrimarySmtpAddress
            except Exception: pass
            try: rt = f'{m.ReceivedTime:%d-%b-%Y %H:%M}'
            except Exception: rt = ''
            return ('confirm', {'id': m.EntryID, 'name': m.SenderName, 'addr': sender or m.SenderEmailAddress, 'subject': m.Subject, 'time': rt, 'unread': items.Count})
        return 'No unread mail found in ' + inbox.FolderPath + '. Nothing was sent.'
    except Exception as e: return f'Outlook error: {e}'
    finally: pythoncom.CoUninitialize()


def reply_send_worker(entry_id):
    """Replies "OK" to the sender only (Reply, not Reply All) and marks the mail as read so it is never answered twice."""
    try:
        import pythoncom
        from win32com.client import Dispatch
    except ImportError: return 'pywin32 is not installed on this PC.'
    try: import win32timezone                                                        # only needed to read the mail dates; if it is missing the dates show "(date n/a)" and everything else works
    except ImportError: pass
    pythoncom.CoInitialize()
    try:
        ns = Dispatch('Outlook.Application').GetNamespace('MAPI'); m = ns.GetItemFromID(entry_id)
        r = m.Reply()
        try: r.HTMLBody = '<p>OK</p>' + r.HTMLBody                                   # "OK" on top, the original mail stays quoted below
        except Exception: r.Body = 'OK\n\n' + r.Body
        to = r.To; r.Send()
        try: m.UnRead = False; m.Save()
        except Exception: pass
        log(f'Mail test: replied "OK" to {to} (subject: {m.Subject})')
        return f'Reply "OK" sent to: {to}\nSubject: {m.Subject}\n\nThe mail is now marked as read. Check the Sent Items folder in Outlook.'
    except Exception as e: return f'The reply could not be sent: {e}'
    finally: pythoncom.CoUninitialize()


def run_reply_test():
    mt_run.config(state='disabled'); mt_rep.config(state='disabled'); mt_st.set('Looking for the unread mail ... please wait'); mt_text.delete('1.0', 'end')
    box = mt_box.get().strip(); threading.Thread(target=lambda: mt_res.put(reply_find_worker(box)), daemon=True).start()


def run_mail_test():
    try: n = max(1, min(500, int(mt_n.get())))
    except ValueError: messagebox.showinfo('Mail test', 'Latest mails must be a number.'); return
    mt_run.config(state='disabled'); mt_rep.config(state='disabled'); mt_st.set('Reading Outlook ... please wait'); mt_text.delete('1.0', 'end')
    box, sv = mt_box.get().strip(), mt_save.get()
    threading.Thread(target=lambda: mt_res.put(mail_test_worker(box, n, sv)), daemon=True).start()


def mt_poll():
    try: r = mt_res.get_nowait()
    except queue.Empty: r = None
    if isinstance(r, tuple) and r[0] == 'confirm':
        i = r[1]; info = f"From   : {i['name']}  <{i['addr']}>\nSubject: {i['subject']}\nReceived: {i['time']}"
        mt_text.delete('1.0', 'end'); mt_text.insert('end', 'Newest unread mail:\n\n' + info + f"\n\n(unread mails in total: {i['unread']})")
        if messagebox.askyesno('Reply OK', 'Send the reply "OK" to the sender of this mail?\n\n' + info + '\n\nOnly the sender gets the reply (not Reply All).'):
            mt_st.set('Sending ...'); threading.Thread(target=lambda: mt_res.put(reply_send_worker(i['id'])), daemon=True).start()
        else: mt_st.set('Cancelled - nothing was sent.'); mt_run.config(state='normal'); mt_rep.config(state='normal')
    elif r is not None:
        if isinstance(r, str) and r.startswith('Reply "OK" sent'): dash_fire('reply')                    # a reply was really sent -> the mail goes into the Email Replies box
        mt_text.delete('1.0', 'end'); mt_text.insert('end', r); mt_run.config(state='normal'); mt_rep.config(state='normal'); mt_st.set('Done.')
    root.after(300, mt_poll)


mt_run.config(command=run_mail_test); mt_poll()


# ================================================================ Verification Reports tab: Employee list + Work Hour + Leave Balance reports with an automatic timer, then punch logs
REP_DIR_DEFAULT = os.path.join(APP, 'Reports')
# ---- three checkboxes on top: "Login", "Verification reports" and "Email". Ticked = that portion is shown, not ticked = hidden
src_top = tk.Frame(br, bg=BG); src_top.pack(fill='x', padx=12, pady=(10, 0))
src_login, src_show, src_email = tk.BooleanVar(value=False), tk.BooleanVar(value=False), tk.BooleanVar(value=False)
ttk.Checkbutton(src_top, text='Login', variable=src_login, style='Card.TCheckbutton', command=lambda: src_layout()).pack(side='left', padx=(0, 26))
ttk.Checkbutton(src_top, text='Verification reports', variable=src_show, style='Card.TCheckbutton', command=lambda: src_layout()).pack(side='left', padx=(0, 26))
ttk.Checkbutton(src_top, text='Email', variable=src_email, style='Card.TCheckbutton', command=lambda: src_layout()).pack(side='left')
l1o, l1 = make_card(br, 'Users  (sign-up requests, approval, Active)')                # shown only while "Login" is ticked
v1o, v1 = make_card(br, 'Verification reports  (Decibel links)')                   # shown only while "Verification reports" is ticked
em_f = tk.Frame(br, bg=BG)                                                           # the Email settings (built further down) - shown only while "Email" is ticked


def src_layout():
    prev = src_top
    for on, card in ((src_login.get(), l1o), (src_show.get(), v1o), (src_show.get(), t1o), (src_email.get(), em_f)):
        card.pack_forget()
        if on: card.pack(fill='x', padx=12, pady=(6, 6), after=prev); prev = card
    try:                                                                         # the Status Board (bottom of the tab) follows the "Verification reports" tick too
        bd_o.pack_forget()
        if src_show.get(): bd_o.pack(side='bottom', fill='x', padx=12, pady=(4, 6), before=BD_ANCHOR)
    except NameError: pass


# ================================================================ Login section: users. Sign-up requests -> Admin approves / rejects -> approved users appear in the list with an Active tick.
SESSION = {'id': '', 'name': '', 'admin': False}                                 # who signed in when the exe was opened
ADMIN_W, _ADM, PEND = set(), {'open': False}, {'n': 0, 'popup': True}                           # ADMIN_W = widgets that the edit-lock leaves alone
note(l1, 'New users sign up on the sign-in page with their User ID (ST.xxxxx), Name and Password. The request comes here and ONLY the Admin can Approve or Reject it. '
         'An approved user is added to the list below; remove the Active tick to switch the user off (he is signed out on every PC within about 30 seconds). '
         'The users are kept in the shared data folder, so the same sign-in works on every PC that uses that folder.').pack(anchor='w', pady=(0, 8))
us_dir_v, us_msg = tk.StringVar(), tk.StringVar()
_dr = tk.Frame(l1, bg='white'); _dr.pack(fill='x', pady=(0, 6))
lbl(_dr, 'Server folder', fg=INK, font=FB, width=14, anchor='w').pack(side='left')
_de = ttk.Entry(_dr, textvariable=us_dir_v); _de.pack(side='left', fill='x', expand=True, padx=(0, 8)); ADMIN_W.add(str(_de))
ttk.Button(_dr, text='Browse', command=lambda: choose_shared_dir()).pack(side='right')
ttk.Button(_dr, text='Save & connect', style='Primary.TButton', command=lambda: ui_dir_apply()).pack(side='right', padx=(0, 6))
us_acc_v, us_pwd_v = tk.StringVar(), tk.StringVar()
_ar = tk.Frame(l1, bg='white'); _ar.pack(fill='x', pady=(0, 6))
lbl(_ar, 'Folder account', fg=INK, font=FB, width=14, anchor='w').pack(side='left')
_ae = ttk.Entry(_ar, textvariable=us_acc_v, width=26); _ae.pack(side='left', padx=(0, 10)); ADMIN_W.add(str(_ae))
lbl(_ar, 'Password', fg=INK, font=FB, anchor='w').pack(side='left', padx=(0, 6))
_ape = ttk.Entry(_ar, textvariable=us_pwd_v, width=22, show='*'); _ape.pack(side='left'); ADMIN_W.add(str(_ape))
us_enc_v = tk.StringVar()
tk.Label(l1, textvariable=us_enc_v, bg='white', fg=MUTED, font=('Segoe UI', 9, 'bold'), anchor='w').pack(anchor='w', pady=(0, 6))
us_prot_v = tk.StringVar()
_pr = tk.Frame(l1, bg='white'); _pr.pack(fill='x', pady=(0, 6))
_pb = ttk.Button(_pr, text='Set / change protection password', command=lambda: ui_prot_set()); _pb.pack(side='left'); ADMIN_W.add(str(_pb))
tk.Label(_pr, textvariable=us_prot_v, bg='white', fg=MUTED, font=('Segoe UI', 9)).pack(side='left', padx=10)
_br = tk.Frame(l1, bg='white'); _br.pack(anchor='w', pady=(0, 6))
_be = ttk.Button(_br, text='Encrypt data folder now', command=lambda: ui_encrypt_now()); _be.pack(side='left'); ADMIN_W.add(str(_be))
_bx = ttk.Button(_br, text='Export diagnostics (readable zip)', command=lambda: ui_export_diag()); _bx.pack(side='left', padx=(8, 0)); ADMIN_W.add(str(_bx))
# ---- Backup settings (PC 2)
bk_dir_v, bk_min_v, bk_keep_v, bk_msg_v = tk.StringVar(), tk.StringVar(value='30'), tk.StringVar(value='30'), tk.StringVar()
tk.Frame(l1, bg=LINE, height=1).pack(fill='x', pady=(4, 8))
tk.Label(l1, text='Backup (a folder on another PC, e.g. PC 2)', bg='white', fg=INK, font=FB).pack(anchor='w', pady=(0, 4))
_bd = tk.Frame(l1, bg='white'); _bd.pack(fill='x', pady=(0, 6))
lbl(_bd, 'Backup folder', fg=INK, font=FB, width=14, anchor='w').pack(side='left')
_bde = ttk.Entry(_bd, textvariable=bk_dir_v); _bde.pack(side='left', fill='x', expand=True, padx=(0, 8)); ADMIN_W.add(str(_bde))
_bds = ttk.Button(_bd, text='Search PCs', command=lambda: bk_search_dialog()); _bds.pack(side='right'); ADMIN_W.add(str(_bds))
_bdb = ttk.Button(_bd, text='Browse', command=lambda: bk_browse()); _bdb.pack(side='right', padx=(0, 6)); ADMIN_W.add(str(_bdb))
_bt = tk.Frame(l1, bg='white'); _bt.pack(fill='x', pady=(0, 6))
lbl(_bt, 'Snapshot every', fg=INK, font=FB, width=14, anchor='w').pack(side='left')
_bm = ttk.Spinbox(_bt, from_=1, to=1440, width=6, textvariable=bk_min_v); _bm.pack(side='left'); ADMIN_W.add(str(_bm))
lbl(_bt, 'minutes      keep', fg=INK, font=FN).pack(side='left', padx=8)
_bk = ttk.Spinbox(_bt, from_=1, to=365, width=5, textvariable=bk_keep_v); _bk.pack(side='left'); ADMIN_W.add(str(_bk))
lbl(_bt, 'days', fg=INK, font=FN).pack(side='left', padx=8)
_bs = ttk.Button(_bt, text='Save backup settings', style='Primary.TButton', command=lambda: ui_bk_save()); _bs.pack(side='left', padx=(18, 6)); ADMIN_W.add(str(_bs))
_bn = ttk.Button(_bt, text='Back up now', command=lambda: ui_bk_now()); _bn.pack(side='left'); ADMIN_W.add(str(_bn))
tk.Label(l1, textvariable=bk_msg_v, bg='white', fg=MUTED, font=('Segoe UI', 9), anchor='w', justify='left', wraplength=900).pack(anchor='w')
note(l1, 'Every change the program makes to its data files is copied to the backup folder at once (Data sub-folder). If someone changes or deletes a file by hand, the last saved copy is put back automatically within about 15 seconds. '
         'Besides that, a dated copy of the whole data folder is kept in the Snapshots sub-folder every N minutes (only when something changed) and removed after the days set here.').pack(anchor='w', pady=(2, 8))
_sr_ = ttk.Button(l1, text='Create setup for another PC', command=lambda: create_setup_package()); _sr_.pack(anchor='w', pady=(0, 8)); ADMIN_W.add(str(_sr_))
note(l1, 'Folder account + password: when the folder on the server is locked (only one Windows account may enter), type that account here. The exe logs in with it by itself every time, so nobody types a folder password; the setup for another PC carries it. Empty = the Windows login of the PC is used. Folder path: type the path of the shared folder on the server, e.g.  \\\\SERVER\\LeaveUploaderData  (or the folder of a mapped drive), then press Save & connect. For another PC press "Create setup for another PC": the Admin gives that setup to the user, so nobody types the path.').pack(anchor='w', pady=(0, 6))
tk.Label(l1, textvariable=us_msg, bg='white', fg=ERROR_RED, font=('Segoe UI', 9), anchor='w', justify='left', wraplength=900).pack(anchor='w')
pend_box = tk.Frame(l1, bg='white'); pend_box.pack(fill='x')
tk.Frame(l1, bg=LINE, height=1).pack(fill='x', pady=8)
list_box = tk.Frame(l1, bg='white'); list_box.pack(fill='x')


def enc_status():
    """One line for the Users panel: is the data folder encrypted?"""
    if _crypto_on(): return 'Data folder: ENCRYPTED - every user opens it with his own password.\n' + local_status()
    if _crypto_ok(): return 'Data folder: not encrypted yet - everything is encrypted when the Admin signs in.\n' + local_status()
    return 'Data folder: NOT encrypted - ' + crypto_diag() + '\n' + local_status()


def choose_shared_dir(parent=None):
    d = filedialog.askdirectory(parent=parent or root, title='Server folder (the SAME folder on every PC)', initialdir=shared_dir())
    if d: us_dir_v.set(os.path.normpath(d))
    return bool(d)


def ui_dir_apply():
    if not SESSION.get('admin'): messagebox.showinfo('Server folder', 'Only the Admin can change the server folder.', parent=root); us_dir_v.set(shared_dir()); return
    ok, msg = shared_apply(us_dir_v.get(), us_acc_v.get(), us_pwd_v.get())
    if ok: us_pwd_v.set(''); log(f'Server folder: {shared_dir()}'); users_refresh(); messagebox.showinfo('Server folder', msg, parent=root)
    else: messagebox.showerror('Server folder', msg, parent=root)


def ui_prot_set():
    if not SESSION.get('admin'): messagebox.showinfo('Protection password', 'Only the Admin can set the protection password.', parent=root); return
    p1 = simpledialog.askstring('Protection password', 'New protection password  (at least 4 characters)\nEveryone needs it for the Sourcing tab, Unlock to edit, Stop and Exit.', show='*', parent=root)
    if p1 is None: return
    if len(nz(p1)) < 4: messagebox.showwarning('Protection password', 'At least 4 characters, please.', parent=root); return
    p2 = simpledialog.askstring('Protection password', 'Type it again to confirm', show='*', parent=root)
    if p2 is None: return
    if nz(p1) != nz(p2): messagebox.showwarning('Protection password', 'The two entries are different - nothing was changed.', parent=root); return
    try: prot_set(p1, SESSION.get('id', '')); log(f'Protection password set by {SESSION.get("id", "")}'); us_prot_v.set('Protection password: set'); messagebox.showinfo('Protection password', 'The protection password is saved. Tell it only to the people who may use the Sourcing tab and edit settings.', parent=root)
    except Exception as e: us_msg.set(f'Could not save: {e}')


def create_setup_package():
    """The Admin makes the files for another PC: a setup file with the server folder (+ the exe and Install.bat when this is the exe)."""
    import sys
    if not shared_is_set(): messagebox.showinfo('Setup for another PC', 'Save the server folder first (Save & connect).', parent=root); return
    server_check()                                                                    # makes sure the server id exists, so the other PC is tied to this server too
    out = filedialog.askdirectory(parent=root, title='Folder where the setup for the other PC is created (a server folder is fine)')
    if not out: return
    try:
        folder = os.path.join(out, 'LeaveUploader_Setup'); os.makedirs(folder, exist_ok=True)
        save_json(os.path.join(folder, 'LeaveUploader_Setup.lus'), {'type': 'LeaveUploaderSetup', 'server_folder': shared_dir(), 'share_user': share_login()[0], 'share_pw': cfg.get('share_pw', '') or (_obf(SHARE_PASS_DEFAULT, True) if SHARE_PASS_DEFAULT else ''), 'server_id': cfg.get('server_id', ''), 'created_by': SESSION.get('id', ''), 'created_on': _now()})
        if getattr(sys, 'frozen', False):
            name = os.path.basename(sys.executable); shutil.copy2(sys.executable, os.path.join(folder, name))
            if LP_ICO and os.path.exists(LP_ICO): shutil.copy2(LP_ICO, os.path.join(folder, 'LeaveUploader.ico'))          # the logo of the desktop shortcut
            bat = ('@echo off\r\nset "DEST=%LOCALAPPDATA%\\LeaveUploader"\r\nmkdir "%DEST%" 2>nul\r\ncopy /Y "%~dp0@EXE@" "%DEST%\\" >nul\r\ncopy /Y "%~dp0LeaveUploader_Setup.lus" "%DEST%\\" >nul\r\ncopy /Y "%~dp0LeaveUploader.ico" "%DEST%\\" >nul\r\n'
                   'powershell -NoProfile -ExecutionPolicy Bypass -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath(\'Desktop\')+\'\\Leave Uploader.lnk\'); $s.TargetPath=\'%DEST%\\@EXE@\'; $s.WorkingDirectory=\'%DEST%\'; $s.IconLocation=\'%DEST%\\LeaveUploader.ico\'; $s.Save()"\r\n'
                   'start "" "%DEST%\\@EXE@"\r\n').replace('@EXE@', name)
            with open(os.path.join(folder, 'Install.bat'), 'w', newline='') as f: f.write(bat)
            how = 'On the other PC: open this folder and double-click Install.bat. It copies the program, puts a shortcut on the Desktop and opens it.\nThe folder can also be put on the server and opened from the other PC.'
        else: how = 'Put LeaveUploader_Setup.lus in the same folder as the exe on the other PC and open the exe.'
    except Exception as e: messagebox.showerror('Setup for another PC', f'The setup could not be created:\n{e}', parent=root); return
    log(f'Setup for another PC created: {folder}')
    messagebox.showinfo('Setup for another PC', f'Created:\n{folder}\n\n{how}\n\nThe user then presses Sign up and you approve the request here.', parent=root)
    try: os.startfile(folder)
    except Exception: pass


def ui_decide(uid, ok):
    try: users_decide(uid, ok, SESSION.get('id', '')); log(f'User {uid} {"approved" if ok else "rejected"} by {SESSION.get("id", "")}')
    except Exception as e: us_msg.set(f'Could not save: {e}')
    users_refresh()


def ui_active(uid, var):
    try: users_set_active(uid, var.get()); log(f'User {uid} set {"Active" if var.get() else "NOT active"} by {SESSION.get("id", "")}')
    except Exception as e: us_msg.set(f'Could not save: {e}'); var.set(not var.get())


def ui_reset(uid):
    pw = simpledialog.askstring('Reset password', f'New password for {uid}  (at least 4 characters)', show='*', parent=root)
    if pw is None: return
    if len(nz(pw)) < 4: messagebox.showwarning('Reset password', 'The password needs at least 4 characters.', parent=root); return
    try: users_set_pw(uid, pw); log(f'Password of {uid} reset by {SESSION.get("id", "")}'); messagebox.showinfo('Reset password', f'The password of {uid} was changed. Tell him the new password.', parent=root)
    except Exception as e: us_msg.set(f'Could not save: {e}')


def users_refresh():
    for f in (pend_box, list_box):
        for c in f.winfo_children(): c.destroy()
    us_dir_v.set(shared_dir()); us_acc_v.set(share_login()[0]); us_enc_v.set(enc_status())
    try: us_prot_v.set('Protection password: ' + ('set' if prot_info() else 'NOT set - set it now'))
    except Exception: us_prot_v.set('')
    if not SESSION.get('admin'):
        tk.Label(pend_box, text='Only the Admin can see and change the users.', font=FN, fg=MUTED, bg='white').pack(anchor='w'); return
    try: d = users_read()
    except Exception as e: us_msg.set(f'The user list could not be read: {e}'); return
    us_msg.set('')
    pend = sorted((u for u in d['users'].values() if u.get('status') == 'pending'), key=lambda u: u.get('requested', ''))
    PEND['n'] = len(pend)
    tk.Label(pend_box, text=f'Sign-up requests waiting for approval  ({len(pend)})', font=FB, fg=INK, bg='white').pack(anchor='w', pady=(0, 4))
    if not pend: tk.Label(pend_box, text='No request is waiting.', font=FN, fg=MUTED, bg='white').pack(anchor='w')
    for u in pend:
        r = tk.Frame(pend_box, bg='white'); r.pack(fill='x', pady=2)
        tk.Label(r, text=u['id'], font=FB, fg=INK, bg='white', width=14, anchor='w').pack(side='left')
        tk.Label(r, text=u.get('name', ''), font=FN, fg=INK, bg='white', width=28, anchor='w').pack(side='left')
        tk.Label(r, text='requested ' + u.get('requested', ''), font=('Segoe UI', 9), fg=MUTED, bg='white').pack(side='left', padx=8)
        b2 = ttk.Button(r, text='Reject', command=lambda i=u['id']: ui_decide(i, False)); b2.pack(side='right', padx=(6, 0))
        b1 = ttk.Button(r, text='Approve', style='Primary.TButton', command=lambda i=u['id']: ui_decide(i, True)); b1.pack(side='right')
    users = sorted((u for u in d['users'].values() if u.get('status') == 'approved'), key=lambda u: (u.get('role') != 'admin', u['id']))
    tk.Label(list_box, text=f'User list  ({len(users)})', font=FB, fg=INK, bg='white').grid(row=0, column=0, columnspan=7, sticky='w', pady=(0, 4))
    for c, t in enumerate(('#', 'User ID', 'Name', 'Role', 'Active', '', '')): tk.Label(list_box, text=t, font=FB, fg=INK, bg='white').grid(row=1, column=c, padx=6, pady=(0, 4), sticky='w')
    for n, u in enumerate(users, 1):
        tk.Label(list_box, text=str(n), font=FN, fg=MUTED, bg='white').grid(row=n + 1, column=0, padx=6, pady=2, sticky='w')
        tk.Label(list_box, text=u['id'], font=FN, fg=INK, bg='white').grid(row=n + 1, column=1, padx=6, sticky='w')
        tk.Label(list_box, text=u.get('name', ''), font=FN, fg=INK, bg='white').grid(row=n + 1, column=2, padx=6, sticky='w')
        tk.Label(list_box, text='Admin' if u.get('role') == 'admin' else 'User', font=FN, fg=MUTED, bg='white').grid(row=n + 1, column=3, padx=6, sticky='w')
        v = tk.BooleanVar(value=bool(u.get('active', True)))
        cb = ttk.Checkbutton(list_box, variable=v, style='Card.TCheckbutton', command=lambda i=u['id'], vv=v: ui_active(i, vv)); cb.grid(row=n + 1, column=4, padx=6)
        if u.get('role') == 'admin': cb.state(['disabled'])
        rb = ttk.Button(list_box, text='Reset password', command=lambda i=u['id']: ui_reset(i)); rb.grid(row=n + 1, column=5, padx=6)
        ADMIN_W.update((str(cb), str(rb)))
        if u.get('role') != 'admin' and u.get('status') == 'approved':
            mb = ttk.Button(list_box, text='Make Admin', command=lambda i=u['id']: ui_make_admin(i)); mb.grid(row=n + 1, column=6, padx=6); ADMIN_W.add(str(mb))


def ui_make_admin(uid):
    if not SESSION.get('admin'): return
    if not messagebox.askyesno('Make Admin', f'{uid} becomes the Admin.\n\nYou ({SESSION.get("id", "")}) become a normal user and lose the Admin rights (user list, protection password, Admin ID) on every PC.\n\nContinue?', parent=root): return
    try: ok = users_make_admin(uid, SESSION.get('id', ''))
    except Exception as e: us_msg.set(f'Could not change the Admin: {e}'); return
    if not ok: us_msg.set('This user is not approved - nothing was changed.'); return
    log(f'Admin changed: {uid} is the Admin now (by {SESSION.get("id", "")})')
    if ukey(SESSION.get('id', '')) != ukey(uid): SESSION['admin'] = False
    users_refresh(); messagebox.showinfo('Make Admin', f'{uid} is the Admin now. Next time {uid} signs in he will have the Admin rights.' + ('\n\nYour own Admin rights ended just now.' if not SESSION.get('admin') else ''), parent=root)


def open_users_panel(_e=None):
    nb.select(tab_rep); TAB['cur'] = nb.select(); src_login.set(True); src_layout(); users_refresh()


def dc_allowed(kind):
    """'' when the person who signed in may download this report, otherwise the reason (switched off by the Admin)."""
    if SESSION.get('admin') or not SESSION.get('id'): return ''
    try: u = users_read()['users'].get(ukey(SESSION['id']))
    except Exception: return ''                                                  # the shared folder is not reachable right now: do not stop the work
    if u is None or u.get('status') != 'approved': return f'the login {SESSION["id"]} was removed by the Admin'
    if not u.get('active', True): return f'the login {SESSION["id"]} is switched off by the Admin'
    return ''


def session_watch():
    """Every 30 s: a user whom the Admin switched off is signed out on every PC; the Admin sees how many sign-up requests wait."""
    try:
        if SESSION.get('id'):
            d = users_read(); u = d['users'].get(ukey(SESSION['id']))
            if u is None or u.get('status') != 'approved' or not u.get('active', True):
                messagebox.showwarning('Leave Uploader', 'The Admin switched your login off. The program closes now.', parent=root)
                STOP.set(); flush_events(); root.destroy(); return
            if SESSION.get('admin'):
                n = sum(1 for x in d['users'].values() if x.get('status') == 'pending')
                if n != PEND['n']:
                    more = n > PEND['n']; PEND['n'] = n; users_refresh()
                    if more: log(f'{n} sign-up request(s) waiting for the Admin')
                if n: pend_lbl.config(text=f'\u25cf  {n} sign-up request(s)'); pend_lbl.pack(side='right', padx=(0, 10))
                else: pend_lbl.pack_forget()
                if n and PEND['popup']: PEND['popup'] = False; messagebox.showinfo('Leave Uploader', f'{n} sign-up request(s) are waiting for your approval.\nOpen the red "sign-up request" button on top (Sourcing > Login).', parent=root)
    except Exception as e: log(f'User check: {e}')
    root.after(30000, session_watch)


users_refresh()


note(v1, 'Two reports: Work Hour (WH) and Leave Balance (LB). The tool logs in to Decibel with the User ID / Password of the Login section of this tab, opens each link and updates the data. '
         'WH and LB are downloaded the same way as in the Slip Kiosk and saved as "WH Report" / "LB Report" in the reports folder (the old file is replaced). Any other Excel / CSV link or a file path also works.').pack(anchor='w', pady=(0, 8))
vstat = {'EMP': tk.StringVar(value=''), 'WH': tk.StringVar(value=''), 'LB': tk.StringVar(value='')}
REP_LOCK = threading.Lock()                                                      # the three reports run one after another, never at the same time
REP_NEXT = [time.time() + 20]


def rep_folder():
    d = rep_dir.get().strip() or REP_DIR_DEFAULT
    os.makedirs(d, exist_ok=True); return d


def fetch_report_bytes(url):
    url = url.strip()
    if not url: raise ValueError('the report link is empty')
    if re.match(r'https?://', url, re.I):
        if 'originate.aspx' in url.lower() or 'report' in url.lower() or cfg.get('dc_user'): return decibel_download(url, cfg.get('dc_user', ''), cfg.get('dc_pass', ''), cfg.get('login_url', ''))
        req = urllib.request.Request(url, headers={'User-Agent': 'EnrollSync', 'Cache-Control': 'no-cache'})
        with urllib.request.urlopen(req, timeout=60) as r: return r.read()
    with open(url.strip('"'), 'rb') as f: return f.read()


# ---- Work Hour (WH) + Leave Balance (LB): the SAME method as the Slip Kiosk (client, service status, dates, Export To Excel, Get Report)
REPORT_NAMES = {'WH': 'WH Report', 'LB': 'LB Report'}
REPORT_EXT = ('.xls', '.xlsx', '.xlsm', '.csv', '.tsv', '.txt', '.htm', '.html')
WH_NEED = ('attendance date', 'emp id', 'employee name', 'emp in', 'emp out', 'remarks')
CLIENT_RE = re.compile(r'servi(s|ce)\s*tyre')                   # "Service Tyre(s)" / "Servis Tyre(s)"
STATUS_WORD, CYCLE_DAY = 'in service', 26                       # the WH period starts on the 26th of last month


def _wh_dates(today=None):
    """From = the 26th of LAST month, To = the last day of the CURRENT month."""
    t = today or date.today()
    start = (t.replace(day=1) - timedelta(days=1)).replace(day=CYCLE_DAY)
    end = (t.replace(day=28) + timedelta(days=4)).replace(day=1) - timedelta(days=1)
    return start, end


def download_kiosk_report(kind, url, ses):
    """Download one report ('WH' or 'LB') -> (file bytes, extension, period text). Raises on any problem."""
    def dump(content, why):
        try:
            with open(os.path.join(APP, f'last_{kind}_download.html'), 'w', encoding='utf-8') as f: f.write(f'<!-- {why} -->\n{content}')
        except OSError: pass
    has_login = lambda: _dc_has_login(ses.page, ses.url)
    ses.go(url)
    if has_login():                                              # log in with the form the site shows; else with the portal page
        ses.login_on(1); ses.go(url)
        site = cfg.get('login_url') or LOGIN_URL
        if has_login():
            ses.go(site)
            if has_login(): ses.login_on(1)
            ses.go(url)
    if has_login():
        dump(ses.page, 'still on the login page')
        raise LoginFailed('Decibel login failed - check the User ID / password')
    report = lambda: next((f for f in _dc_forms(ses.page) if _dc_name(f, 'pb_GetReport')), None)
    form = report()
    if not form:
        dump(ses.page, 'report form not found'); raise ValueError(f'report page not recognised (see last_{kind}_download.html)')
    action = urllib.parse.urljoin(ses.url, form['action'])
    n = cv = None                                                # 1) client: the page reloads itself when it changes
    for e in form['els']:
        if e['t'] == 'select' and (e.get('n') or '').lower().endswith('ddl_client'):
            n, cv = e['n'], next((v for v, tx, _ in e['opts'] if CLIENT_RE.search(' '.join(tx.lower().split()))), None)
    if n is None or cv is None:
        dump(ses.page, 'client not in the list'); raise ValueError('client "Service / Servis Tyres" not in the list')
    ses.go(action, _dc_payload(form, {n: cv, '__EVENTTARGET': n, '__EVENTARGUMENT': ''}))
    form = report()
    if not form:
        dump(ses.page, 'report form lost after choosing the client'); raise ValueError('report page not recognised after choosing the client')
    action = urllib.parse.urljoin(ses.url, form['action'])
    over = {'__EVENTTARGET': '', '__EVENTARGUMENT': '', n: cv}
    ex = _dc_name(form, 'cb_ExportToExcel')
    if ex: over[ex] = 'on'
    sn, sv = _dc_option(form, 'ddl_ServiceStatus', text=STATUS_WORD)     # 2) service status = In Service
    if sn:
        if sv is None: raise ValueError(f'service status "{STATUS_WORD}" not in the list')
        over[sn] = sv
    if kind == 'WH':                                                     # 3) date range
        a, b = _wh_dates(); period = f'{a:%d %b %Y} to {b:%d %b %Y}'
        for pre, d in (('F', a), ('T', b)):
            for suf, val in (('Day', d.day), ('Month', d.month), ('Year', d.year)):
                dn, ov = _dc_option(form, f'ddl_{pre}{suf}', want=val)
                if dn is None or ov is None: raise ValueError(f'{pre}{suf} {val} not in the list')
                over[dn] = ov
    else:                                                                # LB: always the present month / year
        now = date.today(); period = f'{now:%b %Y}'
        for suf, val in (('Month', now.month), ('Year', now.year)):
            dn, ov = _dc_option(form, f'ddl_F{suf}', want=val)
            if dn and ov is not None: over[dn] = ov
    hd, body = ses.go(action, _dc_payload(form, over, _dc_name(form, 'pb_GetReport')))     # 4) Get Report
    disp, ctype = hd.get('Content-Disposition', ''), hd.get('Content-Type', '').lower()
    is_file = 'attachment' in disp.lower() or 'text/html' not in ctype or (b'aspnetForm' not in body[:200000] and b'<table' in body.lower())
    if not is_file or not body.strip():
        dump(ses.page, 'no file came back'); raise ValueError(f'no report file came back (see last_{kind}_download.html)')
    m = re.search(r'filename\*?=(?:UTF-8\'\')?"?([^";]+)', disp, re.I)
    ext = os.path.splitext(urllib.parse.unquote(m.group(1)).strip())[1].lower() if m else ''
    if ext not in REPORT_EXT: ext = '.xlsx' if body[:2] == b'PK' else '.xls'
    return body, ext, period


# ---- the Slip Kiosk's report reader (HTML-table .xls, .xlsx, .csv, old .xls)
_ROW = re.compile(r'<tr[^>]*>(.*?)</tr>', re.S | re.I)
_CELL = re.compile(r'<t[dh][^>]*>(.*?)</t[dh]>', re.S | re.I)
_TAG = re.compile(r'<[^>]+>')


def _text_enc(head):
    return 'utf-16' if head[:2] in (b'\xff\xfe', b'\xfe\xff') else 'utf-8-sig'


def html_rows(path, enc='utf-8-sig'):
    """Stream the rows of an HTML-table '.xls' export (e.g. Decibel reports) as lists of cell text."""
    buf, first = '', True
    with open(path, encoding=enc, errors='replace') as f:
        while True:
            chunk = f.read(4 << 20)
            if not chunk:
                break
            if first and re.search(r'<frameset|Excel Workbook Frameset', chunk[:20000], re.I):
                raise ValueError('web-page style .xls (needs its _files folder): open it in Excel and save as .xlsx')
            first, buf = False, buf + chunk
            cut = buf.lower().rfind('</tr>')
            if cut < 0:
                continue
            part, buf = buf[:cut + 5], buf[cut + 5:]
            for m in _ROW.finditer(part):
                yield [htmllib.unescape(_TAG.sub('', c)).replace('\xa0', ' ').strip() for c in _CELL.findall(m.group(1))]


def csv_rows(path, enc='utf-8-sig'):
    try:
        with open(path, encoding=enc) as f:
            sample = f.read(1 << 16)
    except UnicodeDecodeError:
        enc = 'cp1252'
        with open(path, encoding=enc, errors='replace') as f:
            sample = f.read(1 << 16)
    first = sample.split('\n', 1)[0]
    delim = max(',;\t|', key=lambda d: first.count(d))
    if first.count(delim) == 0:
        delim = ','
    with open(path, encoding=enc, errors='replace', newline='') as f:
        for r in csv.reader(f, delimiter=delim):
            yield [c.strip() for c in r]


_DATE_BUILTIN = set(range(14, 23)) | set(range(27, 37)) | set(range(45, 48)) | set(range(50, 59))
_EPOCH = datetime(1899, 12, 30)


def _is_date_fmt(code):
    code = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.|_.|\*.', '', code)
    return bool(re.search(r'[ymdhs]', code, re.I))


def _serial(v):
    """Excel date/time number -> text: 2026-11-05 | 07:45:00 | 2026-11-05 07:45:00."""
    r = _sercache.get(v)
    if r is None:
        r = _sercache[v] = _serial_calc(v)
    return r


def _serial_calc(v):
    try:
        x = float(v)
        dt = _EPOCH + timedelta(seconds=round(x * 86400))
    except Exception:
        return v
    if x < 1:
        return dt.strftime('%H:%M:%S')
    return dt.strftime('%Y-%m-%d') if x == int(x) else dt.strftime('%Y-%m-%d %H:%M:%S')


def _col_index(ref):
    n = 0
    for ch in ref:
        if ch.isalpha():
            n = n * 26 + ord(ch.upper()) - 64
        else:
            break
    return n - 1


_CELL_X = re.compile(r'<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>(?:<f\b[^>]*/>|<f\b[^>]*>.*?</f>)?(?:<v>([^<]*)</v>|<is>(.*?)</is>)?</c>)', re.S)
_A_T, _A_S = re.compile(r'\bt="(\w+)"'), re.compile(r'\bs="(\d+)"')
_T = re.compile(r'<t\b[^>]*>(.*?)</t>', re.S)
_colcache, _sercache = {}, {}


def xlsx_rows(path):
    """Fast streaming reader for .xlsx / .xlsm (first sheet). Dates and times come out as text."""
    import zipfile, codecs
    z = zipfile.ZipFile(path)
    names = set(z.namelist())
    ss = []
    if 'xl/sharedStrings.xml' in names:
        data = re.sub(r'<si\s*/>', '<si></si>', z.read('xl/sharedStrings.xml').decode('utf-8', 'replace'))
        for m in re.finditer(r'<si\b[^>]*>(.*?)</si>', data, re.S):
            ss.append(htmllib.unescape(''.join(_T.findall(re.sub(r'<rPh\b.*?</rPh>', '', m.group(1), flags=re.S)))).strip())
        del data
    isdate = []                                                    # per cell style: is it a date / time format?
    if 'xl/styles.xml' in names:
        st = z.read('xl/styles.xml').decode('utf-8', 'replace')
        custom = {}
        for tag in re.findall(r'<numFmt\b[^>]*>', st):
            i, c = re.search(r'numFmtId="(\d+)"', tag), re.search(r'formatCode="([^"]*)"', tag)
            if i and c:
                custom[int(i.group(1))] = htmllib.unescape(c.group(1))
        blk = re.search(r'<cellXfs\b[^>]*>(.*?)</cellXfs>', st, re.S)
        for tag in re.findall(r'<xf\b[^>]*>', blk.group(1) if blk else ''):
            m = re.search(r'numFmtId="(\d+)"', tag)
            n = int(m.group(1)) if m else 0
            isdate.append(n in _DATE_BUILTIN or (n in custom and _is_date_fmt(custom[n])))
    sheet = None
    try:
        rid = re.search(r'<sheet\b[^>]*\br:id="([^"]+)"', z.read('xl/workbook.xml').decode('utf-8', 'replace')).group(1)
        for tag in re.findall(r'<Relationship\b[^>]*>', z.read('xl/_rels/workbook.xml.rels').decode('utf-8', 'replace')):
            if f'Id="{rid}"' in tag:
                tgt = re.search(r'Target="([^"]+)"', tag).group(1)
                sheet = tgt.lstrip('/') if tgt.startswith('/') else 'xl/' + tgt
    except Exception:
        sheet = None
    if sheet not in names:
        sheets = sorted((n for n in names if re.match(r'xl/worksheets/sheet\d+\.xml$', n)), key=lambda n: int(re.search(r'(\d+)\.xml', n).group(1)))
        if not sheets:
            raise ValueError('no worksheet found in this .xlsx file')
        sheet = sheets[0]
    dec, buf, acache = codecs.getincrementaldecoder('utf-8')('replace'), '', {}
    with z.open(sheet) as f:
        while True:
            raw = f.read(4 << 20)
            buf += dec.decode(raw, final=not raw)
            cut = buf.rfind('</row>')
            if not raw or cut >= 0:
                part, buf = (buf, '') if not raw else (buf[:cut + 6], buf[cut + 6:])
                for rm in re.finditer(r'<row\b[^>]*?(?<!/)>(.*?)</row>', part, re.S):
                    got, top = [], -1
                    for col, attrs, v, inl in _CELL_X.findall(rm.group(1)):
                        if not v and not inl:
                            continue
                        k = acache.get(attrs)
                        if k is None:
                            t, st = _A_T.search(attrs), _A_S.search(attrs)
                            si = int(st.group(1)) if st else 0
                            k = acache[attrs] = (t.group(1) if t else 'n', bool(isdate[si]) if si < len(isdate) else False)
                        t, dflag = k
                        if t == 's':
                            val = ss[int(v)] if v.isdigit() and int(v) < len(ss) else ''
                        elif t == 'inlineStr' or (inl and not v):
                            val = htmllib.unescape(''.join(_T.findall(inl))).strip()
                        elif t == 'e':
                            continue
                        elif t == 'str':
                            val = htmllib.unescape(v).strip()
                        elif t == 'b':
                            val = 'TRUE' if v == '1' else 'FALSE'
                        elif dflag:
                            val = _serial(v)
                        else:
                            val = v
                        c = _colcache.get(col)
                        if c is None:
                            c = _colcache[col] = _col_index(col)
                        got.append((c, val))
                        if c > top:
                            top = c
                    if top >= 0:
                        row = [''] * (top + 1)
                        for c, val in got:
                            row[c] = val
                        yield row
            if not raw:
                break


def xls_rows(path):
    """Old binary .xls (needs the xlrd library)."""
    try:
        import xlrd
    except ImportError:
        raise ValueError('old binary .xls needs the xlrd library: open the file in Excel and save as .xlsx (or .csv)')
    book = xlrd.open_workbook(path, on_demand=True)
    sh = book.sheet_by_index(0)
    for i in range(sh.nrows):
        row = []
        for c in sh.row(i):
            if c.ctype == xlrd.XL_CELL_DATE:
                row.append(_serial(c.value))
            elif c.ctype == xlrd.XL_CELL_NUMBER:
                row.append(str(int(c.value)) if c.value == int(c.value) else repr(c.value))
            elif c.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK, xlrd.XL_CELL_ERROR):
                row.append('')
            else:
                row.append(str(c.value).strip())
        yield row


def iter_rows(path):
    """Look at what is really inside the file (not at its extension) and read it."""
    with open(path, 'rb') as f:
        head = f.read(4096)
    if head[:2] == b'PK':
        return xlsx_rows(path)
    if head[:4] == b'\xd0\xcf\x11\xe0':
        return xls_rows(path)
    enc = _text_enc(head)
    probe = head.decode(enc if enc == 'utf-16' else 'utf-8', 'ignore').lstrip('\ufeff \t\r\n\x00').lower()
    if probe.startswith(('<html', '<!doctype', '<table', '<?xml', '<meta', '<head', '<body')) or '<table' in probe[:3000]:
        return html_rows(path, enc)
    return csv_rows(path, enc)


def check_report(raw, kind):
    """The first rows (read with the Slip Kiosk's reader) must hold the report's header and data, else ValueError (a bad download never replaces the good file).
    A refused file is kept in the settings folder as rejected_WH / rejected_LB, and the message says what was in it."""
    ext = '.xlsx' if raw[:2] == b'PK' else '.xls'
    fd, tmp = tempfile.mkstemp(suffix=ext); rows = []
    try:
        with os.fdopen(fd, 'wb') as f: f.write(raw)
        need = WH_NEED if kind == 'WH' else ('emp id',)
        try:
            col, start = None, 0
            reader = iter_rows(tmp)
            try:
                for i, r in enumerate(reader):
                    if len(rows) < 3 and any(str(c).strip() for c in r): rows.append(' | '.join(str(c).strip() for c in r if str(c).strip()))
                    if col is None:
                        h = [' '.join(str(c).split()).lower() for c in r]
                        if all(x in h for x in need): col, start = h.index('emp id'), i
                        elif i >= 120: break
                    elif len(r) > col and re.search(r'\d', str(r[col])): return
                    elif i - start > 400: break
            finally: reader.close()
            why = f'no data rows found in the {kind} report' if col is not None else f'the file received is not a {kind} report (header row not found)'
        except Exception as e: why = f'the {kind} file could not be read ({e})'
    finally:
        try: os.remove(tmp)
        except OSError: pass
    seen = ' // '.join(rows) or _dc_plain(raw[:200000].decode('utf-8', 'replace'))
    keep = os.path.join(APP, f'rejected_{kind}{ext}')
    try:
        with open(keep, 'wb') as f: f.write(raw)
    except OSError: pass
    raise ValueError(f'{why}. {len(raw) // 1024} KB received, saved as {os.path.basename(keep)} in the EnrollSync settings folder. It starts with: {seen[:220] or "(nothing readable)"}')


def save_report(kind, raw, ext):
    """Save as 'WH Report' / 'LB Report' in the reports folder, replacing the old file."""
    d = rep_folder(); path = os.path.join(d, REPORT_NAMES[kind] + ext); tmp = path + '.tmp'
    try:
        with open(tmp, 'wb') as f: f.write(raw)
        os.replace(tmp, path)
    finally:
        if os.path.exists(tmp): os.remove(tmp)
    for e in REPORT_EXT:                                          # same report saved earlier with another extension
        old = os.path.join(d, REPORT_NAMES[kind] + e)
        if e != ext and os.path.exists(old):
            try: os.remove(old)
            except OSError: pass
    return path


RUN = {}                                    # kind -> {'state': 'run' | 'ok' | 'fail', 'note'}: the last attempt of this run of the program


def run_report(kind, manual=False, ses=None):
    """Download one report now (EMP = employee list, WH, LB). Returns the status text. Called by the buttons and by the timer."""
    RUN[kind] = {'state': 'run', 'note': 'Downloading ...'}; good = False
    who = (cfg.get('dc_user', ''), cfg.get('dc_pass', '')); started = time.time()
    try:
        if kind == 'EMP':
            if not cfg['list_url'].strip(): msg = 'No link'
            else: good = refresh_list(cfg, manual=manual); msg = f'{datetime.now():%d %b %H:%M}  {LIST["result"]}'
        else:
            _deny = dc_allowed(kind)
            if _deny: raise PermissionError(_deny)
            url = ((cfg.get('wh_url') if kind == 'WH' else cfg.get('lb_url')) or '').strip()
            if not url: msg = 'No link'
            elif not manual and LIST.get('refused') == who:
                msg = 'Skipped: this login was refused. Correct it, then press the Download button.'
            else:
                if re.match(r'https?://', url, re.I) and 'originateat' in url.lower():
                    if not all(who): raise ValueError('enter the Decibel User ID and Password in the Login section (Sourcing tab)')
                    if ses is None: ses = DcSession(*who)
                    ses.timeout = 300
                    raw, ext, period = download_kiosk_report(kind, url, ses)
                    LIST['refused'] = None
                else:                                             # any other link or a file path
                    raw, period = fetch_report_bytes(url), ''
                    ext = '.xlsx' if raw[:2] == b'PK' else ('.csv' if raw[:1] not in (b'<', b'\xd0') and b',' in raw[:400] and b'<' not in raw[:50] else '.xls')
                check_report(raw, kind)
                path = save_report(kind, raw, ext)
                good = True
                msg = f'Saved {datetime.now():%d %b %H:%M}: {os.path.basename(path)} ({len(raw) // 1024} KB)' + (f'  [{period}]' if period else ''); log(f'{kind} report saved: {path}')
    except Exception as e:
        if isinstance(e, LoginFailed): LIST['refused'] = who
        msg = f'FAILED {datetime.now():%d %b %H:%M}: {e}'; log(f'{kind} report download failed: {e}')
    msg += f'  (took {time.time() - started:.0f}s)'; log(f'Timing: {kind} total {time.time() - started:.1f}s')
    RUN[kind] = {'state': 'ok' if good else 'fail', 'note': msg}
    vstat[kind].set(msg); return msg


def run_all_reports(manual=False):
    who = (cfg.get('dc_user', ''), cfg.get('dc_pass', ''))
    try:
        with REP_LOCK:
            ses = DcSession(*who)                                    # WH + LB share one login
            for k in ('EMP', 'WH', 'LB'):                            # 1) Employee list  2) Work Hour  3) Leave Balance: one after another
                RUN[k] = {'state': 'wait'}; vstat[k].set('Waiting for its turn ...')
            for k in ('EMP', 'WH', 'LB'):
                vstat[k].set('Downloading ...'); run_report(k, manual, ses if k != 'EMP' else None)
                if LIST.get('refused') == who: manual = False        # a refused password is not sent again for the next report
    finally:                                                         # the next automatic run is ALWAYS planned, even if this one crashed
        gap = max(1, int(cfg.get('rep_min') or 60)) * 60
        failed = any((RUN.get(k) or {}).get('state') == 'fail' for k in ('WH', 'LB')) and LIST.get('refused') != who
        REP_NEXT[0] = time.time() + (min(gap, 300) if failed else gap)    # WH / LB failed (busy server ...) -> try again in 5 minutes, not after a full interval


def download_vreport(kind):
    if not save(): return
    def work():
        if REP_LOCK.locked(): vstat[kind].set('Another report download is running - try again in a moment'); return
        with REP_LOCK: vstat[kind].set('Downloading ...'); run_report(kind, True)
    threading.Thread(target=work, daemon=True).start()


def run_all_now():
    if save(): threading.Thread(target=run_all_reports, args=(True,), daemon=True).start()


for _lbl, _k, _var in (('Work Hour report link', 'WH', wh_url), ('Leave Balance report link', 'LB', lb_url)):
    _r = tk.Frame(v1, bg='white'); _r.pack(fill='x', pady=3)
    lbl(_r, _lbl, fg=INK, font=FB, width=24, anchor='w').pack(side='left'); ttk.Entry(_r, textvariable=_var).pack(side='left', fill='x', expand=True)
    ttk.Button(_r, text='Download ' + {'EMP': 'list', 'WH': 'WH', 'LB': 'LB'}[_k], style='Primary.TButton', command=lambda k=_k: download_vreport(k)).pack(side='left', padx=(8, 0))
    tk.Label(v1, textvariable=vstat[_k], bg='white', fg=MUTED, font=('Segoe UI', 9), wraplength=900, justify='left').pack(anchor='w', padx=(190, 0))

# ---- automatic timer: all three reports
t1o, t1 = make_card(br, 'Automatic update  (timer)')                                  # shown only while "Verification reports" is ticked
_tr = tk.Frame(t1, bg='white'); _tr.pack(fill='x')
ttk.Checkbutton(_tr, text='Run reports automatically every', variable=rep_auto, style='Card.TCheckbutton').pack(side='left')
ttk.Entry(_tr, textvariable=rep_min, width=6, justify='center').pack(side='left', padx=8); lbl(_tr, 'minutes').pack(side='left', padx=(0, 18))
ttk.Button(_tr, text='Save', command=save).pack(side='left'); ttk.Button(_tr, text='Run reports now', style='Primary.TButton', command=run_all_now).pack(side='left', padx=8)
rep_timer_txt = tk.StringVar(value='')
tk.Label(t1, textvariable=rep_timer_txt, bg='white', fg=INK, font=FN).pack(anchor='w', pady=(8, 0))


def reports_loop():
    """Background timer: when the time is up the Employee list, Work Hour and Leave Balance reports run one after another and the data is updated."""
    REP_NEXT[0] = time.time() + 20                                              # first run shortly after the program starts
    while True:
        time.sleep(5)
        try:
            if cfg.get('rep_auto') and time.time() >= REP_NEXT[0] and not REP_LOCK.locked(): run_all_reports()
        except Exception as e:
            log(f'Reports timer: {e}'); REP_NEXT[0] = time.time() + 300


def rep_timer_update():
    if REP_LOCK.locked(): rep_timer_txt.set('Reports are running now ...')
    elif cfg.get('rep_auto'): rep_timer_txt.set(f'Next automatic run at {datetime.fromtimestamp(REP_NEXT[0]):%H:%M:%S}  (every {cfg.get("rep_min", 60)} minutes)')
    else: rep_timer_txt.set('Automatic update is switched off')


# ================================================================ Dashboard tab: live mails of the Outlook mailbox (READ ONLY - nothing is deleted, moved, answered or marked as read by the dashboard itself)
import math
LEAVE_WORDS = ('leave', 'absent', 'chutti', 'lwp', 'sick', 'half day', 'casual', 'annual', 'medical')         # a mail with one of these words (subject / start of text) = Leave Posting
DELETE_WORDS = ('cancel', 'delete', 'revoke', 'withdraw', 'remove leave')                                      # ... with one of these words in the subject = Leave Deletion
ROSTER_WORDS = ('roster', 'rooster', 'duty chart', 'shift schedule')                                          # ... in the subject or an attachment name = Roster Updating
XL_EXT = ('.xlsx', '.xls', '.xlsm', '.csv')
DASH = {'q': queue.Queue(), 'wake': threading.Event(), 'seen': set(), 'first': True, 'live': True, 'force': False, 'status': ('Starting ...', MUTED), 'new': set()}
CPL_RE = re.compile(r'(?<![a-z])(cpls?|c\.p\.l|cp[\s_-]*leaves?|compensatory|comp[\s_-]*off)(?![a-z])')       # ... = CPL Posting
MODULES = ('leave', 'cpl', 'delete', 'roster')
MODS = {'leave':  {'title': 'Simple Leaves\nPosting Module', 'color': '#1565c0'},
        'cpl':    {'title': 'CPL Posting\nModule',           'color': '#6a1b9a'},
        'delete': {'title': 'Leave Deletion\nModule',        'color': '#c62828'},
        'roster': {'title': 'Roster Updating\nModule',       'color': '#e08a00'},
        'reply':  {'title': 'Email Replies',          'color': '#1a7f37'}}
T_IN, T_ENTER, T_CLOSE, T_WORK, T_OUT, T_FLY = 1.1, 0.7, 0.5, 1.0, 0.6, 1.3             # seconds: mail flies from Unread Mails into the module box -> in -> lid closes -> module works -> lid opens, mail comes out -> flies to Email Replies
A1 = T_IN; A2 = A1 + T_ENTER; A3 = A2 + T_CLOSE; A4 = A3 + T_WORK; A5 = A4 + T_OUT; A6 = A5 + T_FLY; A7 = A6 + T_ENTER; A8 = A7 + 0.6   # time marks of the whole run (Email Replies: enter A6..A7, lid closes A7..A8)
LID_OPEN = 78.0                                                                          # lid angle in degrees when open


def mix(c1, c2, t):
    """Colour between c1 (t=0) and c2 (t=1)."""
    a, b = [int(c1[i:i + 2], 16) for i in (1, 3, 5)], [int(c2[i:i + 2], 16) for i in (1, 3, 5)]
    return '#%02x%02x%02x' % tuple(int(a[i] + (b[i] - a[i]) * max(0.0, min(1.0, t))) for i in range(3))


def _ease(t): t = max(0.0, min(1.0, t)); return t * t * (3 - 2 * t)


dstyle = ttk.Style(); dstyle.configure('Dash.TButton', padding=(8, 2), font=('Segoe UI', 8, 'bold')); dstyle.configure('DashP.TButton', padding=(8, 2), font=('Segoe UI', 8, 'bold'), background=PRIMARY, foreground='white', bordercolor=PRIMARY, lightcolor=PRIMARY, darkcolor=PRIMARY); dstyle.map('DashP.TButton', background=[('pressed', '#0a3d91'), ('active', PRIMARY_D)])
dstyle.configure('Dash.Treeview', rowheight=27, font=('Segoe UI', 9), fieldbackground='white', background='white', bordercolor=LINE)
dstyle.configure('Dash.Treeview.Heading', font=('Segoe UI', 9, 'bold'), background='#f1f1f1', foreground=INK, relief='flat', padding=(6, 6))
dstyle.map('Dash.Treeview', background=[('selected', '#dbe8fb')], foreground=[('selected', INK)])
dash_sub = tk.StringVar(value='')

# ---- top bar
dash_hold = tk.Frame(root, bg=BG)                                   # hidden holder: the Dashboard tab is empty, the old widgets live here unseen
dh = tk.Frame(dash_hold, bg=BG); dh.pack(fill='x', padx=12, pady=(10, 2))
dh_l = tk.Frame(dh, bg=BG); dh_l.pack(side='left')
tk.Label(dh_l, text='Live Mail Dashboard', font=('Segoe UI', 14, 'bold'), fg=INK, bg=BG).pack(anchor='w')
tk.Label(dh_l, textvariable=dash_sub, font=('Segoe UI', 9), fg=MUTED, bg=BG).pack(anchor='w')
dh_r = tk.Frame(dh, bg=BG); dh_r.pack(side='right')
dash_state = tk.Label(dh_r, text='\u25cf  Starting ...', font=('Segoe UI', 10, 'bold'), fg=MUTED, bg=BG); dash_state.pack(side='right', padx=(14, 0))
ttk.Button(dh_r, text='Refresh now', style='DashP.TButton', command=lambda: dash_refresh()).pack(side='right')
ttk.Checkbutton(dh_r, text='Live', variable=dash_on, style='Card.TCheckbutton', command=lambda: DASH.__setitem__('live', dash_on.get())).pack(side='right', padx=(0, 10))
ttk.Button(dh_r, text='Login', style='DashP.TButton', command=lambda: open_login()).pack(side='right', padx=(0, 18))

# ---- settings strip
dc = tk.Frame(dash_hold, bg=BG); dc.pack(fill='x', padx=12, pady=(2, 4))
for _t, _v, _w in (('Mailbox', dash_box, 30), ('Refresh every (sec)', dash_sec, 6), ('Look back (days)', dash_days, 5)):
    tk.Label(dc, text=_t, font=FN, fg=MUTED, bg=BG).pack(side='left', padx=(0, 6)); ttk.Entry(dc, textvariable=_v, width=_w, justify='center' if _w < 10 else 'left').pack(side='left', padx=(0, 16))
ttk.Button(dc, style='Dash.TButton', text='Save', command=lambda: save()).pack(side='left')
ttk.Button(dc, style='Dash.TButton', text='Test effect', command=lambda: dash_test_fx()).pack(side='right')

# ---- body: left = Unread Mails, right = 3 module boxes + Email Replies box
dbody = tk.Frame(dash_hold, bg=BG); dbody.pack(fill='both', expand=True, padx=12, pady=(4, 10))
dbody.columnconfigure(0, weight=2, uniform='dash'); dbody.columnconfigure(1, weight=3, uniform='dash'); dbody.rowconfigure(0, weight=1)

dleft = tk.Frame(dbody, bg='white', highlightthickness=2, highlightbackground=INK, highlightcolor=INK); dleft.grid(row=0, column=0, sticky='nsew')
dlh = tk.Frame(dleft, bg='#f4f7fc'); dlh.pack(fill='x')
tk.Frame(dlh, bg=PRIMARY, width=5).pack(side='left', fill='y')
tk.Label(dlh, text='Unread Mails', font=('Segoe UI', 13, 'bold'), fg=INK, bg='#f4f7fc').pack(side='left', padx=14, pady=14)
unread_badge = tk.Label(dlh, text='0', font=('Segoe UI', 11, 'bold'), fg='white', bg=PRIMARY, padx=14, pady=2); unread_badge.pack(side='right', padx=14)
tk.Frame(dleft, bg=INK, height=2).pack(fill='x')
dbar = tk.Frame(dleft, bg='white'); dbar.pack(fill='x', padx=6, pady=(8, 0))                    # one button per box: tick the mails, then press the box they should go into
for _i, (_k, _t) in enumerate((('leave', 'Leaves'), ('cpl', 'CPL'), ('delete', 'Deletion'), ('roster', 'Roster'), ('reply', 'Replies'))):
    dbar.columnconfigure(_i, weight=1, uniform='bx')
    tk.Button(dbar, text=_t, font=('Segoe UI', 7, 'bold'), fg='white', bg=MODS[_k]['color'], activebackground=mix(MODS[_k]['color'], '#000000', 0.2), activeforeground='white',
              relief='flat', bd=0, pady=1, cursor='hand2', command=lambda k=_k: bx_click(k)).grid(row=0, column=_i, sticky='ew', padx=2)
dwrap = tk.Frame(dleft, bg='white'); dwrap.pack(fill='both', expand=True, padx=6, pady=(6, 0))
unread_tv = ttk.Treeview(dwrap, columns=('time', 'from', 'subj', 'att', 'state'), show='headings', style='Dash.Treeview', selectmode='extended')
for _k, _t, _w, _st in (('time', 'Received', 72, False), ('from', 'From', 96, False), ('subj', 'Subject', 120, True), ('att', 'Att', 30, False), ('state', 'Status', 92, False)): unread_tv.heading(_k, text=_t); unread_tv.column(_k, width=_w, anchor='w', stretch=_st)
_sc = ttk.Scrollbar(dwrap, orient='vertical', command=unread_tv.yview); unread_tv.configure(yscrollcommand=_sc.set); _sc.pack(side='right', fill='y'); unread_tv.pack(side='left', fill='both', expand=True)
unread_tv.tag_configure('odd', background='#f8f9fb'); unread_tv.tag_configure('new', background='#e3f4e6')
DASH.setdefault('chk', set()); DASH.setdefault('mstate', {})                                         # ticked mails / what happened to each mail (box + Processing | Completed | ...)

def sel_click(ev):
    """Click on a mail = select it (click again = unselect). Several mails can be selected one after the other."""
    if unread_tv.identify_region(ev.x, ev.y) != 'cell': return
    iid = unread_tv.identify_row(ev.y)
    if iid: unread_tv.selection_toggle(iid)
    return 'break'


def sel_all(ev=None):
    unread_tv.selection_set(unread_tv.get_children()); return 'break'


unread_tv.bind('<Button-1>', sel_click); unread_tv.bind('<Control-a>', sel_all); unread_tv.bind('<Control-A>', sel_all)
unread_foot = tk.Label(dleft, text='', font=('Segoe UI', 8), fg=MUTED, bg='white', anchor='w'); unread_foot.pack(fill='x', padx=12, pady=(4, 8))

CV = tk.Canvas(dbody, bg=BG, highlightthickness=0); CV.grid(row=0, column=1, sticky='nsew', padx=(14, 0))
G = {'box': {}, 'counts': {k: 0 for k in MODS}, 'status': {k: 'Idle' for k in MODS}, 'jobs': [], 'days': 7, 'test': 0, 'dyn': set(), 'err': False, 'badge': {}, 'dirty': False}


def dash_layout(w, h):
    """Three rows: Simple Leaves + CPL  /  Leave Deletion + Roster Updating  /  Email Replies in the middle at the bottom."""
    low = h < 470                                                                          # low window: Email Replies moves between the two rows, so nothing overlaps
    bw = max(100, min(w * 0.22, 150, (h - 70) / 1.8 if low else (h - 84) / 2.7)); bh = bw * 0.56; lid = bw * 0.26
    top1 = lid + 34; top3 = h - bh - 24; top2 = top3 if low else (top1 + top3) / 2
    cl = lambda x: max(bw / 2 + 8, min(w - bw / 2 - 8, x))
    left, right, centre = cl(w * 0.18), cl(w * (0.82 if low else 0.77)), cl(w * (0.50 if low else 0.48))
    G['box'] = {'leave': {'cx': left, 'top': top1}, 'cpl': {'cx': right, 'top': top1}, 'delete': {'cx': left, 'top': top2}, 'roster': {'cx': right, 'top': top2},
                'reply': {'cx': centre, 'top': (top1 + top2) / 2 if low else top3}}
    for b in G['box'].values(): b.update({'w': bw, 'h': bh, 'lid': lid})


def _env(x, y, s, col, tag):
    """A small envelope (the mail) centred at x, y."""
    w, h = 40 * s, 27 * s
    CV.create_oval(x - w * 0.85, y - w * 0.7, x + w * 0.85, y + w * 0.7, fill=mix(col, '#ffffff', 0.88), outline='', tags=tag)
    CV.create_rectangle(x - w / 2, y - h / 2, x + w / 2, y + h / 2, fill='white', outline=col, width=2, tags=tag)
    CV.create_line(x - w / 2, y - h / 2, x, y + h * 0.08, x + w / 2, y - h / 2, fill=col, width=2, tags=tag)


def _draw_box(k, theta, envs, glow, ring, tag):
    """One box (all four look and behave the same): a lid that opens, a mail slot, a count, a title and a status line.
    theta = lid angle (0 closed .. LID_OPEN open); envs = [(x, y, scale)] mails inside the slot (hidden by the front when they are low); ring = ripple phases while the module works."""
    b = G['box'][k]; col = MODS[k]['color']; x0, x1, y0, y1 = b['cx'] - b['w'] / 2, b['cx'] + b['w'] / 2, b['top'], b['top'] + b['h']; sn = math.sin(math.radians(theta))
    for ph in ring: CV.create_rectangle(x0 - 4 - 16 * ph, y0 - 4 - 16 * ph, x1 + 4 + 16 * ph, y1 + 4 + 16 * ph, outline=mix(col, '#ffffff', ph), width=3, tags=tag)
    lh = 12 + (b['lid'] - 12) * sn; sh = 14 * sn
    CV.create_polygon([(x0 - 4, y0), (x1 + 4, y0), (x1 + 4 - sh, y0 - lh), (x0 - 4 + sh, y0 - lh)], fill=mix(col, '#ffffff', 0.78), outline=col, width=3, joinstyle='round', tags=tag)    # lid (hinged at the top edge)
    if sn > 0.05: CV.create_rectangle(x0 + 6, y0 - 2, x1 - 6, y0 + 16 * sn, fill=mix(col, '#000000', 0.35), outline='', tags=tag)                                                           # dark opening
    for (ex, ey, es) in envs: _env(ex, ey, es, col, tag)
    if glow > 0: CV.create_rectangle(x0 - 5 - 5 * glow, y0 - 5 - 5 * glow, x1 + 5 + 5 * glow, y1 + 5 + 5 * glow, outline=mix(col, '#ffffff', 1 - glow), width=3, tags=tag)                    # soft light ring
    CV.create_rectangle(x0, y0, x1, y1, fill=mix(col, '#ffffff', 0.90), outline=col, width=3, tags=tag)                                                                                       # front of the box
    CV.create_rectangle(x0 + 16, y0 + 9, x1 - 16, y0 + 15, fill=mix(col, '#000000', 0.30), outline='', tags=tag)                                                                              # mail slot
    nf, tf = max(16, int(b['h'] * 0.21)), max(7, min(9, int(b['w'] * 0.05)))
    CV.create_text(b['cx'], y0 + b['h'] * 0.50, text=MODS[k]['title'], fill=INK, font=('Segoe UI', tf + 2, 'bold'), justify='center', tags=tag)
    CV.create_text(b['cx'], y0 + b['h'] * 0.88, text=G['status'][k] if G['status'][k] != 'Idle' or k == 'reply' else f"last {G['days']} days", fill=MUTED, font=('Segoe UI', 8), tags=tag)
    bd = G['badge'].get(k)                                                         # status ABOVE the box: Processing ... / Completed / Failed
    if bd: CV.create_text(b['cx'], y0 - b['lid'] - 14, text=bd[0], fill={'busy': '#e08a00', 'ok': '#1a7f37', 'bad': '#c62828'}.get(bd[1], MUTED), font=('Segoe UI', 10, 'bold'), tags=tag)


def dash_draw_static():
    CV.delete('box')
    if not G['box']: return
    for k in MODS:
        if k not in G['dyn']: _draw_box(k, 0, [], 0, [], ('box', 'box_' + k))


def _on_cfg(e):
    if e.width > 300 and e.height > 300: dash_layout(e.width, e.height); dash_draw_static()


CV.bind('<Configure>', _on_cfg)


def dash_fire(key):
    """A mail was processed: it flies from Unread Mails into the module box (lid opens, mail goes in, lid closes), the module works, the lid opens again,
    the mail comes out and flies to the Email Replies box, which opens, takes the mail and closes. key = leave / roster / delete.
    key = 'reply' -> only the Email Replies box animation (use it when a reply was really sent)."""
    if key == 'reply': G['counts']['reply'] += 1
    G['jobs'].append({'key': key, 't0': time.time(), 'stage': 0})
    G['status'][key] = 'Mail received' if key != 'reply' else 'Receiving ...'
    dash_draw_static()


def dash_test_fx():
    G['test'] += 1; dash_fire(MODULES[(G['test'] - 1) % len(MODULES)])


def _bez(p0, p1, p2, t): u = 1 - t; return u * u * p0[0] + 2 * u * t * p1[0] + t * t * p2[0], u * u * p0[1] + 2 * u * t * p1[1] + t * t * p2[1]


def _fx_tick():
    try:
        if G['jobs'] and G['box']:
            now = time.time(); CV.delete('fx'); S, fly, redraw, keep = {}, [], False, []
            rb = G['box']['reply']; rslot = (rb['cx'], rb['top'] - 50)

            def st(k): return S.setdefault(k, {'theta': 0.0, 'envs': [], 'glow': 0.0, 'ring': []})

            def path(p0, p1, p, col, trail=True):                                       # the flying mail with a light trail behind it
                ctrl = ((p0[0] + p1[0]) / 2, max(24, min(p0[1], p1[1]) - 50)); pe = _ease(p)
                if trail:
                    for i in range(7, 0, -1):
                        xx, yy = _bez(p0, ctrl, p1, max(0.0, pe - i * 0.045)); rr = 8 - i * 0.9; fly.append(('dot', xx, yy, rr, mix(col, '#ffffff', 0.35 + i * 0.09)))
                x, y = _bez(p0, ctrl, p1, pe); fly.append(('env', x, y, 1.0, col)); return pe

            for j in G['jobs']:
                k = j['key']; col = MODS[k]['color']; e = now - j['t0'] + (A6 - 0.5 if k == 'reply' else 0)
                if j.get('mode') == 'in':                                                # mail goes into the box, the lid closes, the mail stays inside
                    if e >= A3: redraw = True; continue
                    keep.append(j); b = G['box'][k]; slot = (b['cx'], b['top'] - 50); s = st(k); inside = b['top'] + 16
                    if e < A1: path((10, slot[1] + 45), slot, e / A1, col); s['theta'] = max(s['theta'], LID_OPEN * _ease((e / A1 - 0.45) / 0.55))
                    elif e < A2: p = _ease((e - A1) / T_ENTER); s['theta'] = LID_OPEN; s['envs'].append((slot[0], slot[1] + (inside - slot[1]) * p, 1.0 - 0.15 * p))
                    else: p = (e - A2) / T_CLOSE; s['theta'] = max(s['theta'], LID_OPEN * (1 - _ease(p * 1.4))); s['glow'] = max(s['glow'], math.sin(p * math.pi))
                    continue
                if e >= A8:                                                              # finished
                    G['status'][k] = 'Idle' if k != 'reply' else G['status'][k]; G['status']['reply'] = 'Last reply ' + datetime.now().strftime('%H:%M:%S'); redraw = True; continue
                keep.append(j)
                if k != 'reply':
                    b = G['box'][k]; slot = (b['cx'], b['top'] - 50); s = st(k); inside = b['top'] + 16
                    if e >= A3 and j['stage'] < 1: j['stage'] = 1; G['status'][k] = 'Processing ...'; redraw = True
                    if e >= A4 and j['stage'] < 2: j['stage'] = 2; G['status'][k] = 'Done ' + datetime.now().strftime('%H:%M:%S'); redraw = True
                    if e < A1:                                                           # 1) the mail flies from Unread Mails (left) to the box, the lid opens
                        p = path((10, slot[1] + 45), slot, e / A1, col); s['theta'] = max(s['theta'], LID_OPEN * _ease((e / A1 - 0.45) / 0.55))
                    elif e < A2:                                                         # 2) the mail goes into the box
                        p = _ease((e - A1) / T_ENTER); s['theta'] = LID_OPEN; s['envs'].append((slot[0], slot[1] + (inside - slot[1]) * p, 1.0 - 0.15 * p))
                    elif e < A3:                                                         # 3) the lid closes
                        p = (e - A2) / T_CLOSE; s['theta'] = max(s['theta'], LID_OPEN * (1 - _ease(p * 1.4))); s['glow'] = max(s['glow'], math.sin(p * math.pi))
                    elif e < A4:                                                         # 4) the module works (ripple)
                        p = (e - A3) / T_WORK; s['ring'] += [(p * 1.6) % 1.0, (p * 1.6 + 0.5) % 1.0]
                    elif e < A5:                                                         # 5) the lid opens and the mail comes out
                        p = (e - A4) / T_OUT; s['theta'] = max(s['theta'], LID_OPEN * _ease(p / 0.5))
                        if p > 0.4: s['envs'].append((slot[0], inside + (slot[1] - inside) * _ease((p - 0.4) / 0.6), 1.0))
                    elif e < A6:                                                         # 6) the mail flies to Email Replies, the module lid closes, the Email Replies lid opens
                        q = (e - A5) / T_FLY; path(slot, rslot, q, col); st(k)['theta'] = max(st(k)['theta'], LID_OPEN * (1 - _ease(q * 3)))
                        st('reply')['theta'] = max(st('reply')['theta'], LID_OPEN * _ease((q - 0.45) / 0.55))
                else:                                                                    # a reply was sent: the Email Replies lid opens above the waiting mail
                    if e < A6: st('reply')['theta'] = max(st('reply')['theta'], LID_OPEN * _ease((e - (A6 - 0.5)) / 0.5)); fly.append(('env', rslot[0], rslot[1], 1.0, col))
                if e >= A6:
                    r = st('reply')
                    if e < A7:                                                           # 7) the mail goes into the Email Replies box
                        p = _ease((e - A6) / T_ENTER); r['theta'] = LID_OPEN; r['envs'].append((rslot[0], rslot[1] + (rb['top'] + 16 - rslot[1]) * p, 1.0 - 0.15 * p))
                        if j['stage'] < 3: j['stage'] = 3; G['status']['reply'] = 'Receiving ...'; redraw = True
                    else:                                                                # 8) the Email Replies lid closes, the box glows
                        p = (e - A7) / (A8 - A7); r['theta'] = max(r['theta'], LID_OPEN * (1 - _ease(p * 1.4))); r['glow'] = max(r['glow'], math.sin(p * math.pi))
                        if j['stage'] < 4:
                            j['stage'] = 4; redraw = True; G['status']['reply'] = 'Mail received'
                            if k != 'reply': G['counts']['reply'] += 1
            G['jobs'] = keep
            for k in S:
                if k not in G['dyn']: CV.delete('box_' + k)
                _draw_box(k, S[k]['theta'], S[k]['envs'], S[k]['glow'], S[k]['ring'], 'fx')
            for it in fly:                                                               # the flying mails are drawn above everything
                if it[0] == 'dot': CV.create_oval(it[1] - it[3], it[2] - it[3], it[1] + it[3], it[2] + it[3], fill=it[4], outline='', tags='fx')
                else: _env(it[1], it[2], it[3], it[4], 'fx')
            if set(S) != G['dyn']: redraw = True
            G['dyn'] = set(S)
            if redraw: dash_draw_static()
            CV.tag_raise('fx')
        elif G['dyn']: G['dyn'] = set(); CV.delete('fx'); dash_draw_static()
    except Exception as ex:
        if not G['err']: G['err'] = True; log(f'Dashboard effect error: {ex}')
    root.after(40, _fx_tick)


_fx_tick()


# ---- mails
def dash_refresh():
    if save(): DASH['force'] = True; DASH['wake'].set()


def dash_info(m):
    """One mail -> dict. Only reads."""
    subj, sender = (m.Subject or ''), (m.SenderName or '')
    try: ts = f'{m.ReceivedTime:%d %b %H:%M}'
    except Exception: ts = 'n/a'
    names = []
    try: names = [m.Attachments.Item(i).FileName for i in range(1, min(m.Attachments.Count, 15) + 1)]
    except Exception: pass
    body = ' '.join((m.Body or '')[:600].split())
    low_s, low_n, low_b = subj.lower(), ' '.join(names).lower(), body[:300].lower()
    roster = any(w in low_s or w in low_n for w in ROSTER_WORDS)
    is_cpl = bool(CPL_RE.search(low_s) or CPL_RE.search(low_n) or CPL_RE.search(low_b))
    delete = (not roster) and any(w in low_s for w in DELETE_WORDS) and (is_cpl or any(w in low_s or w in low_b for w in LEAVE_WORDS))
    cpl = (not roster) and (not delete) and is_cpl
    leave = (not roster) and (not delete) and (not cpl) and any(w in low_s or w in low_b for w in LEAVE_WORDS)
    ids = re.findall(r'\b\d{5,7}\b', subj + ' ' + body[:300])
    xl = [n for n in names if n.lower().endswith(XL_EXT)]
    return {'id': m.EntryID, 'time': ts, 'from': sender, 'subj': subj, 'att': str(len(names)) if names else '', 'unread': bool(m.UnRead),
            'emp': ids[0] if ids else '-', 'file': (xl[0] if xl else (names[0] if names else '-')), 'leave': leave, 'cpl': cpl, 'roster': roster, 'delete': delete}


def dash_fetch(mailbox, days):
    try:
        import pythoncom
        from win32com.client import Dispatch
    except ImportError: return {'err': 'pywin32 is not installed on this PC (needed for Outlook): pip install pywin32'}
    try: import win32timezone                                                    # only needed to read the mail dates
    except ImportError: pass
    pythoncom.CoInitialize()
    try:
        ns = Dispatch('Outlook.Application').GetNamespace('MAPI')
        inbox = mt_inbox(ns, mailbox, [])

        def rows(flt, cap):
            its = inbox.Items; its.Sort('[ReceivedTime]', True); out = []
            for m in its.Restrict(flt):
                if len(out) >= cap: break
                try:
                    if m.Class == 43: out.append(dash_info(m))
                except Exception: continue
            return out

        pending = rows('[UnRead] = True', 300)
        recent = rows("[ReceivedTime] >= '" + (datetime.now() - timedelta(days=days)).strftime('%m/%d/%Y %I:%M %p') + "'", 400)
        return {'err': '', 'time': datetime.now(), 'pending': pending, **{k: [r for r in recent if r[k]] for k in MODULES},
                'folder': str(inbox.FolderPath), 'days': days}
    except Exception as e: return {'err': f'Outlook: {e}  (Outlook desktop must be installed and open on this PC)'}
    finally: pythoncom.CoUninitialize()


def dash_loop():
    DASH['wake'].wait(5)
    while True:
        DASH['wake'].clear()
        try:
            if DASH['live'] or DASH['force']:
                DASH['force'] = False
                DASH['q'].put(dash_fetch(str(cfg.get('dash_box') or '').strip(), max(1, int(cfg.get('dash_days') or 7))))
        except Exception as e: DASH['q'].put({'err': str(e)})
        DASH['wake'].wait(max(15, int(cfg.get('dash_sec') or 60)))


def rows_ids(rows): return [r['id'] for r in rows]


def dash_fill_unread(rows):
    y = unread_tv.yview()[0]; keep = set(unread_tv.selection())
    unread_tv.delete(*unread_tv.get_children())
    DASH['rows'] = {r['id']: r for r in rows}
    for i, r in enumerate(rows):
        unread_tv.insert('', 'end', iid=r['id'], values=[r['time'], r['from'], r['subj'], r['att'], bx_state_text(r['id'])],
                         tags=(['odd'] if i % 2 else []) + (['new'] if r['id'] in DASH['new'] else []))
    unread_tv.selection_set([i for i in rows_ids(rows) if i in keep]); unread_tv.yview_moveto(y); unread_badge.config(text=str(len(rows)))


def dash_drain():
    res = None
    while not DASH['q'].empty(): res = DASH['q'].get()
    if res is None: return
    if res.get('err'):
        if not DASH['status'][0].endswith(res['err'][:90]): log(f'Dashboard: {res["err"]}')
        DASH['status'] = ('\u25cf  ' + res['err'][:90], ERROR_RED); return
    ids = {r['id'] for k in ('pending',) + MODULES for r in res[k]}
    DASH['new'] = set() if DASH['first'] else ids - DASH['seen']
    DASH['first'] = False; DASH['seen'] |= ids
    if DASH['new']: log(f'Dashboard: {len(DASH["new"])} new mail(s)')
    dash_fill_unread(res['pending'])
    unread_foot.config(text=f'{len(res["pending"])} unread  |  newest first  |  updated {res["time"]:%H:%M:%S}')
    G['days'] = res['days']
    for k in MODULES: G['counts'][k] = len(res[k])
    dash_draw_static()
    if cfg.get('dash_auto'):                                                         # old behaviour (config.json: "dash_auto": true) - normally OFF: the box buttons decide
        for k in MODULES:                                                               # new mail of a module -> the mail goes into the Email Replies box
            if any(r['id'] in DASH['new'] for r in res[k]): dash_fire(k)
        for k in ('leave', 'cpl'):                                                      # new unread Leave / CPL mail -> LeaveUplift (preview + Yes, or straight away with Auto-post)
            for r in res[k]:
                if r['id'] in DASH['new'] and r.get('unread'): lu_enqueue(k, r)
        for r in res['roster']:                                                         # new unread Roster mail -> tm_UploadRoster.aspx (preview + Yes, or straight away with Auto-upload)
            if r['id'] in DASH['new'] and r.get('unread'): ru_enqueue(r)
        for r in res['delete']:                                                         # new unread Leave Deletion mail -> the leaves are looked up on MULeavesDel (read only)
            if r['id'] in DASH['new'] and r.get('unread'): ld_enqueue(r)
    dash_sub.set(f'{res["folder"]}   |   modules are detected from the mail subject / attachment names')
    DASH['status'] = ('\u25cf  LIVE  ' + f'{res["time"]:%H:%M:%S}', GREEN)


def dash_state_update():
    txt, col = DASH['status']
    if not DASH['live'] and not txt.startswith('\u25cf  Outlook'): txt, col = '\u25cf  PAUSED', MUTED
    dash_state.config(text=txt if len(txt) <= 40 else txt[:39] + '\u2026', fg=col)                 # a long error never pushes the Login button out (full text: log)


# ================================================================ LeaveUplift backend: Simple Leaves Posting + CPL Posting
# BOTH modules post through the SAME Decibel page: https://mydecibel.com/TMS/LeaveUplift.aspx  (Client list -> paste box -> Post button).
# Mail (Excel / CSV attachment) -> rows in the 11 LeaveUplift columns -> preview / confirm -> paste into the box -> Post.
#   Simple Leaves : the leave type comes from the Excel (optionally mapped with 'lu_type_map' in config.json)
#   CPL           : the leave type is always 'lu_cpl_type' (default CPL)
LU_URL = 'https://mydecibel.com/TMS/LeaveUplift.aspx'
LU_COLS = ('EmployeeIndex', 'EmployeeId', 'LeaveType', 'FromDate', 'ToDate', 'TotalDays', 'Remarks', 'Address', 'ContactNo', 'ContactPerson', 'UserId')      # the order the page wants
for _k, _v in (('lu_auto', False), ('lu_cpl_type', 'CPL'), ('lu_userid', ''), ('lu_date_fmt', '%d-%b-%Y'), ('lu_type_map', {}), ('lu_mark_read', False)): cfg.setdefault(_k, _v)
LU_DONE_FILE, LU_LOG_FILE = os.path.join(APP, 'leaveuplift_done.json'), os.path.join(APP, 'leaveuplift_log.csv')
LU_UI, LU_LOCK = queue.Queue(), threading.Lock()
LU_HEAD = {'EmployeeIndex': ('employeeindex', 'employee index', 'emp index'),                                   # Excel header names (exact match, case / spaces ignored, any column order)
           'EmployeeId': ('employeeid', 'employee id', 'emp id', 'empid', 'emp code', 'employee code', 'emp no', 'employee no', 'emp. id', 'staff id'),
           'LeaveType': ('leavetype', 'leave type', 'type', 'leave'),
           'FromDate': ('fromdate', 'from date', 'from', 'start date', 'start', 'leave from'),
           'ToDate': ('todate', 'to date', 'to', 'end date', 'end', 'leave to'),
           'TotalDays': ('totaldays', 'total days', 'days', 'no of days', 'no. of days'),
           'Remarks': ('remarks', 'remark', 'reason', 'comments'),
           'Address': ('address',), 'ContactNo': ('contactno', 'contact no', 'contact number', 'phone', 'mobile'), 'ContactPerson': ('contactperson', 'contact person')}


def lu_norm(s): return ' '.join(str(s if s is not None else '').lower().split())


def lu_cell(v):
    """One cell as clean text (no tabs / line breaks - they would shift the columns in the paste box; 12345.0 -> 12345)."""
    if v is None: return ''
    if isinstance(v, float) and v == int(v): v = int(v)
    return ' '.join(str(v).split())


def lu_rows_from_sheet(raw, kind):
    """Excel / CSV bytes -> ([rows in the 11 LeaveUplift columns], [problems]). kind = 'leave' | 'cpl'. Raises ValueError if no header row with Employee ID + From Date is found."""
    for sheet in read_sheets(raw):
        for i, row in enumerate(sheet[:30]):
            h, col = [lu_norm(c) for c in row], {}
            for key, names in LU_HEAD.items():
                for j, t in enumerate(h):
                    if t in names: col.setdefault(key, j); break
            if 'EmployeeId' not in col or 'FromDate' not in col: continue
            if kind == 'leave' and 'LeaveType' not in col: continue                                    # 'cpl' / 'delete' mails may have no Leave Type column
            out, bad, fmt = [], [], cfg.get('lu_date_fmt') or '%d-%b-%Y'
            uid = (SESSION.get('id') or cfg.get('dc_user') or '').strip()
            for n, r in enumerate(sheet[i + 1:], i + 2):
                rv = lambda k: (r[col[k]] if k in col and col[k] < len(r) else None)
                eid = lu_cell(rv('EmployeeId'))
                if not eid and rv('FromDate') in (None, ''): continue                                             # empty line
                try:
                    if not eid: raise ValueError('Employee ID is empty')
                    d1 = parse_date(rv('FromDate'))
                    if d1 is None: raise ValueError(f'From date "{rv("FromDate")}" is not a date')
                    d2 = parse_date(rv('ToDate')) if rv('ToDate') not in (None, '') else d1                           # no To date = one day
                    if d2 is None: raise ValueError(f'To date "{rv("ToDate")}" is not a date')
                    if d2 < d1: raise ValueError('To date is before From date')
                    lt = (cfg.get('lu_cpl_type') or 'CPL') if kind == 'cpl' else lu_cell(rv('LeaveType'))
                    lt = (cfg.get('lu_type_map') or {}).get(lt.lower(), lt)
                    if not lt and kind != 'delete': raise ValueError('Leave type is empty')
                    out.append([lu_cell(rv('EmployeeIndex')), eid, lt, d1.strftime(fmt), d2.strftime(fmt), lu_cell(rv('TotalDays')) or str((d2 - d1).days + 1),
                                lu_cell(rv('Remarks')), lu_cell(rv('Address')), lu_cell(rv('ContactNo')), lu_cell(rv('ContactPerson')), uid])
                except ValueError as e: bad.append(f'row {n}: {e}')
            return out, bad
    raise ValueError('header row not found - the Excel needs at least the columns Employee ID and From Date' + (' and Leave Type' if kind == 'leave' else ''))


def lu_text(rows): return '\r\n'.join('\t'.join(r) for r in rows)                                                 # exactly what Excel puts on the clipboard


def lu_log(kind, subj, n, ok, msg):
    try:
        new = not os.path.isfile(LU_LOG_FILE)
        with open(LU_LOG_FILE, 'a', newline='', encoding='utf-8-sig') as f:
            w = csv.writer(f)
            if new: w.writerow(['Time', 'Module', 'Mail subject', 'Rows', 'Result', 'Page message'])
            w.writerow([datetime.now().strftime('%Y-%m-%d %H:%M:%S'), 'CPL' if kind == 'cpl' else 'Simple Leaves', subj, n, {True: 'POSTED', False: 'FAILED', None: 'NOT CONFIRMED'}[ok], msg])
    except OSError: pass


_LU_BAD = ('error', 'invalid', 'failed', 'not found', 'already', 'cannot', 'can not', 'mismatch', 'wrong', 'not posted', 'exception', 'does not', 'not valid', 'duplicate')
_LU_GOOD = ('success', 'posted', 'uploaded', 'saved', 'inserted', 'updated', 'processed', 'completed')


def lu_echo_rows(page):
    """The list that LeaveUplift.aspx shows under 'Successfully Posted..' (EmployeeIndex, EmployeeId, LeaveType, FromDate ...) -> [(employee id, from date)]."""
    out = []
    for m in re.finditer(r'<table\b(?:(?!<table\b).)*?</table>', page, re.S | re.I):                  # innermost tables only
        if 'employeeid' not in re.sub(r'[^a-z]', '', m.group(0).lower()): continue
        h = _Html(); h.feed(m.group(0)); rows = [r for r in h.rows if any(r)]
        if len(rows) < 2: continue
        head = [re.sub(r'[^a-z]', '', str(c).lower()) for c in rows[0]]
        if 'employeeid' not in head or 'fromdate' not in head: continue
        ie, ifd = head.index('employeeid'), head.index('fromdate')
        for r in rows[1:]:
            if len(r) > max(ie, ifd) and lp_date(r[ifd]): out.append((str(r[ie]).strip(), lp_date(r[ifd])))
    return out


def lu_post(rows, url=None, manual=True, echo=None, ses=None, again=True):
    """The LeaveUplift page itself: log in, Client = Service Tyres, paste the rows into the box, press Post -> (ok, page message).
    ok = True (page says success) / False (page says error) / None (the page gave no clear answer - look at last_leaveuplift.html)."""
    url, who = url or LU_URL, (cfg.get('dc_user', ''), cfg.get('dc_pass', ''))
    if not all(who): raise ValueError('enter the Decibel User ID and Password in the Login section (Sourcing tab)')
    if not manual and LIST.get('refused') == who: raise LoginFailed('this Decibel login was refused earlier - correct it in the Login section (Sourcing tab) (a wrong password is not sent again)')
    ses = ses or DcSession(*who); ses.timeout = 180; t0 = time.time()                  # a session that is already signed in is used again
    has_login = lambda: _dc_has_login(ses.page, ses.url)

    def dump(why):
        try:
            with open(os.path.join(APP, 'last_leaveuplift.html'), 'w', encoding='utf-8') as f: f.write(f'<!-- {why} -->\n{ses.page}')
        except OSError: pass

    ses.go(url)
    if has_login():                                                                    # same login steps as the report downloads
        ses.login_on(1); ses.go(url)
        if has_login():
            ses.go(cfg.get('login_url') or LOGIN_URL)
            if has_login(): ses.login_on(1)
            ses.go(url)
    if has_login(): LIST['refused'] = who; dump('still on the login page'); raise LoginFailed('Decibel login failed - check the User ID / password')

    def find():
        forms = _dc_forms(ses.page)
        isel = lambda f: next((e for e in f['els'] if e['t'] == 'select' and e.get('n') and any(CLIENT_RE.search(' '.join(tx.lower().split())) for _, tx, _ in e['opts'])), None)
        f = next((f for f in forms if isel(f) and any(e['t'] == 'textarea' and e.get('n') for e in f['els'])), None) or next((f for f in forms if isel(f)), None)
        if f is None:
            seen = '; '.join(', '.join(f"{e['t']}:{e.get('n') or '-'}" for e in fm['els'])[:150] for fm in forms)[:400]
            dump('client list not found'); raise ValueError(f'LeaveUplift page not recognised (no Client list found; page url {ses.url}; fields: {seen or "no form"}) - saved as last_leaveuplift.html in the EnrollSync settings folder')
        sel = isel(f)
        cv, on = next((v, s_) for v, tx, s_ in sel['opts'] if CLIENT_RE.search(' '.join(tx.lower().split())))
        ta = next((e['n'] for e in f['els'] if e['t'] == 'textarea' and e.get('n')), None)
        return f, ta, sel['n'], cv, on, urllib.parse.urljoin(ses.url, f['action'])

    form, ta, sn, cv, on, action = find()
    if not on or ta is None:                                                           # choose the client: the page reloads itself and the paste box can appear only now
        ses.go(action, _dc_payload(form, {sn: cv, '__EVENTTARGET': sn, '__EVENTARGUMENT': ''}))
        form, ta, sn, cv, on, action = find()
    if ta is None:                                                                     # the Client list may sit on a master page: open LeaveUplift.aspx again now that the client is chosen
        for _try in range(2):
            ses.go(url)
            if has_login(): ses.login_on(1); ses.go(url)
            try: form, ta, sn, cv, on, action = find()
            except ValueError: continue
            if ta is not None: break
            ses.go(action, _dc_payload(form, {sn: cv, '__EVENTTARGET': sn, '__EVENTARGUMENT': ''}))
            try: form, ta, sn, cv, on, action = find()
            except ValueError: continue
            if ta is not None: break
    if ta is None:
        dump(f'paste box not found after choosing the client (page url {ses.url})')
        raise ValueError(f'LeaveUplift page: the paste box was not found even after choosing the Client (page url {ses.url}) - saved as last_leaveuplift.html in the EnrollSync settings folder (fields: ' + ', '.join(f"{e['t']}:{e.get('n') or '-'}" for e in form['els'])[:300] + ')')
    btn = next((e for e in form['els'] if e['t'] in ('submit', 'image', 'button') and e.get('n') and not e.get('dis')
                and (re.search(r'\bpost\b', ' '.join((e.get('v') or '', e.get('x') or '')).lower()) or (e['n'] or '').lower().endswith('post'))), None)
    if btn is None: dump('Post button not found'); raise ValueError('the Post button was not found on the LeaveUplift page - saved as last_leaveuplift.html')
    before = set(re.split(r'(?<=[.!?])\s+', _dc_plain(ses.page)))
    t1 = time.time()
    try: ses.go(action, _dc_payload(form, {sn: cv, ta: lu_text(rows), '__EVENTTARGET': '', '__EVENTARGUMENT': ''}, btn['n']), retry=False)          # Post (pressed once, never resent automatically)
    except Exception as e:
        if DcSession.transient(e):                                                     # the connection dropped while / after sending: the server may or may not have saved the rows -> do NOT resend, let the Decibel check decide
            return None, f'Connection dropped while posting ({e}) - not resent (could double-post); checking in Decibel whether the leaves were saved'
        raise
    if has_login():                                                                    # the session had expired at the Post: Decibel showed the login page, so these rows were not taken
        if again:
            log('Leave Posting [LeaveUplift] the Decibel session had expired - signing in again and posting the same rows')
            return lu_post(rows, url, manual, echo, ses, again=False)
        dump('login page after Post'); return False, 'Decibel session expired at the Post, also after signing in again - these rows were not posted'
    dump(f'{len(rows)} row(s) posted')
    log(f'Leave Posting [time] login + page: {t1 - t0:.0f} s, Post of {len(rows)} row(s): {time.time() - t1:.0f} s')
    if echo is not None:
        try: echo.extend(lu_echo_rows(ses.page))
        except Exception: pass
    alerts = [htmllib.unescape(m[1]).strip() for m in re.findall(r"alert\(\s*(['\"])(.*?)\1\s*\)", ses.page, re.S)]          # ASP.NET often answers with a JavaScript alert
    new = [s for s in re.split(r'(?<=[.!?])\s+', _dc_plain(ses.page)) if s and s not in before]
    msg = ' | '.join(alerts + new)[:400] or 'the page showed no message (see last_leaveuplift.html)'
    low = msg.lower()
    return (False if any(w in low for w in _LU_BAD) else True if any(w in low for w in _LU_GOOD) else None), msg


def lu_read_mail(entry_id, body=False):
    """Outlook (COM, own thread): subject + the Excel / CSV attachments of one mail -> (subject, [(file name, bytes)]). Nothing in the mailbox is changed."""
    import pythoncom
    from win32com.client import Dispatch
    pythoncom.CoInitialize(); tmp = tempfile.mkdtemp(prefix='lu_'); files = []
    try:
        m = Dispatch('Outlook.Application').GetNamespace('MAPI').GetItemFromID(entry_id)
        for i in range(1, m.Attachments.Count + 1):
            a = m.Attachments.Item(i); nm = str(a.FileName)
            if nm.lower().endswith(XL_EXT):
                p = os.path.join(tmp, f'{i}_{re.sub(r"[^A-Za-z0-9._ -]", "_", nm)}'); a.SaveAsFile(p)
                with open(p, 'rb') as f: files.append((nm, f.read()))
        if not body: return str(m.Subject or ''), files
        try: text = str(m.Body or '')
        except Exception: text = ''
        if not text.strip():
            try: text = re.sub(r'<[^>]+>', ' ', htmllib.unescape(re.sub(r'(?is)<(script|style).*?</\1>|<br\s*/?>|</p>|</div>|</tr>', '\n', str(m.HTMLBody or ''))))
            except Exception: text = ''
        try: recv = m.ReceivedTime.date() if hasattr(m.ReceivedTime, 'date') else None
        except Exception: recv = None
        return str(m.Subject or ''), files, text, recv
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
        try: pythoncom.CoUninitialize()
        except Exception: pass


def lu_mark_read(entry_id):
    import pythoncom
    from win32com.client import Dispatch
    pythoncom.CoInitialize()
    try:
        m = Dispatch('Outlook.Application').GetNamespace('MAPI').GetItemFromID(entry_id); m.UnRead = False; m.Save()
    except Exception as e: log(f'LeaveUplift: could not mark the mail as read ({e})')
    finally:
        try: pythoncom.CoUninitialize()
        except Exception: pass


def lu_job(job):
    """Thread: read the mail, build the rows, hand them to the window (preview / confirm)."""
    try:
        subj, files = lu_read_mail(job['id']); rows, problems = [], []
        if not files: problems.append('no Excel / CSV attachment in this mail')
        for name, raw in files:
            try: r, p = lu_rows_from_sheet(raw, job['kind']); rows += r; problems += [f'{name}: {x}' for x in p]
            except Exception as e: problems.append(f'{name}: {e}')
        LU_UI.put((job, subj, rows, problems))
    except Exception as e: log(f'LeaveUplift: mail could not be read ({e})'); bx_end(job, 'bad')


def lu_enqueue(kind, r, manual=False, bx=None):
    """kind = 'leave' | 'cpl'; r = a mail row of the dashboard."""
    threading.Thread(target=lu_job, args=({'id': r['id'], 'kind': kind, 'manual': manual, 'bx': bx},), daemon=True).start()


def lu_post_thread(job, subj, rows):
    kind = job['kind']; mod = 'CPL' if kind == 'cpl' else 'Simple Leaves'
    with LU_LOCK:                                                                      # one post at a time
        try: ok, msg = lu_post(rows, manual=job.get('manual', False))
        except Exception as e: ok, msg = False, str(e)
    lu_log(kind, subj, len(rows), ok, msg)
    log(f'LeaveUplift [{mod}] {len(rows)} row(s) from "{subj}": ' + {True: 'POSTED', False: 'FAILED', None: 'NOT CONFIRMED - check the result in Decibel'}[ok] + f' - {msg}')
    bx_end(job, 'bad' if ok is False else 'ok')
    if ok is not False:
        done = load_json(LU_DONE_FILE, {}); done[job['id']] = datetime.now().strftime('%Y-%m-%d %H:%M:%S'); save_json(LU_DONE_FILE, done)
        if cfg.get('lu_mark_read'): lu_mark_read(job['id'])


# ---- LeaveUplift UI
def lu_preview(mod, subj, rows, problems, again):
    t = f'{mod}\nMail: {subj}\n\n{len(rows)} row(s) will be posted to LeaveUplift (Client: Service Tyres Private Limited):\n\n'
    t += '\n'.join(f'  {r[1]}   {r[2]}   {r[3]} to {r[4]}   {r[5]} day(s)' for r in rows[:15]) + (f'\n  ... and {len(rows) - 15} more' if len(rows) > 15 else '')
    if problems: t += f'\n\n{len(problems)} row(s) will be SKIPPED:\n' + '\n'.join('  ' + p for p in problems[:8])
    if again: t += '\n\nWARNING: this mail was already posted before.'
    return t + '\n\nPost now?'


def lu_poll():
    """Called by the window timer: one finished mail at a time -> preview / confirm (or post straight away when Auto-post is on and everything is clean)."""
    try: job, subj, rows, problems = LU_UI.get_nowait()
    except queue.Empty: return
    mod = 'CPL Posting' if job['kind'] == 'cpl' else 'Simple Leaves Posting'
    if not rows:
        log(f'LeaveUplift [{mod}] "{subj}": nothing to post - ' + '; '.join(problems[:3])); bx_end(job, 'bad')
        if job.get('manual'): messagebox.showwarning(mod, 'Nothing to post.\n\n' + '\n'.join(problems[:8]))
        return
    again = job['id'] in load_json(LU_DONE_FILE, {})
    if cfg.get('lu_auto') and not problems and not again and not job.get('manual'): go = True
    else: go = messagebox.askyesno(mod, lu_preview(mod, subj, rows, problems, again))
    if go: threading.Thread(target=lu_post_thread, args=(job, subj, rows), daemon=True).start()
    else: log(f'LeaveUplift [{mod}] "{subj}": cancelled - nothing was posted'); bx_end(job, 'cancel')


# ---- LeaveUplift controls on the Dashboard strip
lu_auto_v = tk.BooleanVar(value=bool(cfg.get('lu_auto')))


def lu_auto_changed():
    cfg['lu_auto'] = lu_auto_v.get(); save_json(CFG_FILE, cfg); settings_push_bg()
    log('LeaveUplift auto-post is ' + ('ON: new Leave / CPL mails with a clean Excel are posted without asking' if cfg['lu_auto'] else 'OFF: every post is shown first and needs a click on Yes'))


def lu_post_selected():
    sel = unread_tv.selection()
    if not sel or sel[0] not in DASH.get('rows', {}): messagebox.showinfo('LeaveUplift', 'Click one mail in the Unread Mails list first.'); return
    r = DASH['rows'][sel[0]]
    if r.get('cpl'): kind = 'cpl'
    elif r.get('leave'): kind = 'leave'
    else:
        a = messagebox.askyesnocancel('LeaveUplift', 'This mail was not recognised as a leave mail.\n\nYes = post it as CPL\nNo = post it as Simple Leaves\nCancel = do nothing')
        if a is None: return
        kind = 'cpl' if a else 'leave'
    lu_enqueue(kind, r, manual=True); log(f'LeaveUplift: reading "{r["subj"]}" ...')


ttk.Checkbutton(dc, text='Auto-post to LeaveUplift', variable=lu_auto_v, style='Card.TCheckbutton', command=lu_auto_changed).pack(side='left', padx=(16, 0))
ttk.Button(dc, style='Dash.TButton', text='Post selected mail \u2192 LeaveUplift', command=lu_post_selected).pack(side='left', padx=(10, 0))


# ================================================================ Leave Deletion backend: MULeavesDel.aspx (hrms1.mydecibel.com)
# Flow of the page: Company Name -> Search Option (Employee ID) + Keyword + Search -> Employee -> Leave Type + Leave Search Date (month) -> Get -> list of leaves.
# This version goes up to "Get" and READS the list of leaves (nothing is deleted). The Delete click is added after the list page was seen.
LD_URL = 'https://hrms1.mydecibel.com/TMS/MULeavesDel.aspx'
LD_UI, LD_LOCK = queue.Queue(), threading.Lock()


def dc_enter(ses, url):
    """Open `url` with the Decibel login. This host (hrms1) has its own login page, so every login page on the way is tried: the one the site shows by itself,
    the main login page, and /login.aspx of the host itself. Each Login control of a page is pressed at most once. Raises LoginFailed (with what was tried) if refused."""
    has_login = lambda: _dc_has_login(ses.page, ses.url)
    pu = urllib.parse.urlparse(url); own = f'{pu.scheme}://{pu.netloc}/login.aspx'

    def dump(why):
        try:
            with open(os.path.join(APP, 'last_leavedel_login.html'), 'w', encoding='utf-8') as f: f.write(f'<!-- {why} | url: {ses.url} | tried: {ses.tried} -->\n{ses.page}')
        except OSError: pass

    ses.go(url)
    for login_page in (None, cfg.get('login_url') or LOGIN_URL, own):
        if not has_login(): break
        try:
            if login_page: ses.go(login_page)
            if has_login(): ses.login_on(3)
        except LoginFailed: raise
        except Exception as e: log(f'Leave Deletion: login step failed ({e})')
        ses.go(url)
    if has_login():
        dump('still on the login page'); raise LoginFailed(f'Decibel login failed on {pu.netloc} - check the User ID / password (page: {ses.url}; tried: {", ".join(ses.tried) or "nothing"}; saved as last_leavedel_login.html)')


def ld_form(ses): return next((f for f in _dc_forms(ses.page) if _dc_name(f, 'ddl_Client') or _dc_name(f, 'wc_ddl_Employee')), None)


def ld_lookup(ses, emp_id, leave_type, month, url=None):
    """One search on the Leave Deletion page -> (rows of the leaves grid incl. its header row, note). Nothing is changed in Decibel.
    FAST: the session stays on the page between searches (no new page load / Company choice each time) and the same employee is not searched again.
    If a reused page fails, the search is repeated once with a fresh page load."""
    reuse = bool(getattr(ses, 'ld_ok', False)); ses.ld_ok = False
    try: res = _ld_lookup(ses, emp_id, leave_type, month, url, reuse)
    except LoginFailed: raise
    except Exception:
        if not reuse: raise
        res = _ld_lookup(ses, emp_id, leave_type, month, url, False)
    ses.ld_ok = True; return res


def _ld_lookup(ses, emp_id, leave_type, month, url=None, reuse=False):
    url = url or LD_URL

    def dump(why):
        try:
            with open(os.path.join(APP, 'last_leavedel.html'), 'w', encoding='utf-8') as f: f.write(f'<!-- {why} -->\n{ses.page}')
        except OSError: pass

    if not reuse: dc_enter(ses, url); ses.ld_emp = None
    st = {'f': ld_form(ses)}
    if st['f'] is None: dump('form not found'); raise ValueError('Leave Deletion page not recognised - saved as last_leavedel.html in the EnrollSync settings folder')

    def step(over=None, button=None, event=None):
        f = st['f']; data = _dc_payload(f, over, button)
        if event: data = _dc_with_event(data, [('__EVENTTARGET', event), ('__EVENTARGUMENT', '')])
        ses.go(urllib.parse.urljoin(ses.url, f['action']), data); st['f'] = ld_form(ses)
        if st['f'] is None: dump('form lost'); raise ValueError('the page changed unexpectedly - saved as last_leavedel.html')

    f = st['f']                                                                                          # 1) Company Name
    sel = next((e for e in f['els'] if e['t'] == 'select' and (e.get('n') or '').endswith('ddl_Client')), None)
    cv, on = next(((v, s) for v, tx, s in (sel['opts'] if sel else []) if CLIENT_RE.search(' '.join(tx.lower().split()))), (None, False))
    if cv is None: dump('client not in the list'); raise ValueError('company "Service Tyres Private Limited" not in the Company Name list')
    if not on: step({sel['n']: cv}, event=sel['n'])
    if not (reuse and getattr(ses, 'ld_emp', None) == str(emp_id)):                                      # same employee as the last search on this page: steps 2 + 3 are already done
        ses.ld_emp = None
        f = st['f']                                                                                      # 2) Search Option = Employee ID, Keyword = ID, Search
        so, sv = _dc_option(f, 'ddl_SearchOptions', text='employee id'); tb, btn = _dc_name(f, 'tb_SearchUser'), _dc_name(f, 'btn_Search')
        if not (so and sv is not None and tb and btn): dump('search controls not found'); raise ValueError('Search Option / Keyword / Search button not found on the page')
        step({so: sv, tb: str(emp_id)}, button=btn)
        f = st['f']; en = _dc_name(f, 'wc_ddl_Employee')                                                # 3) Employee list -> the found employee
        sel = next((e for e in f['els'] if en and e.get('n') == en), None)
        cands = [v for v, tx, _ in (sel['opts'] if sel else []) if v not in ('', '0')]
        if not cands: return [], f'employee {emp_id} was not found by the search'
        if len(cands) > 1: raise ValueError(f'the search for {emp_id} found {len(cands)} employees - not sure which one')
        step({en: cands[0]}, event=en); ses.ld_emp = str(emp_id)
    f = st['f']; known = ('ddl_Client', 'ddl_SearchOptions', 'wc_ddl_Employee'); over = {}                # 4) Leave Type + Leave Search Date (month) + Get
    lt = next((e for e in f['els'] if e['t'] == 'select' and e.get('n') and not e['n'].endswith(known)), None)
    want = lu_norm(leave_type)
    if lt is not None and want:
        texts = [(v, lu_norm(tx)) for v, tx, _ in lt['opts']]
        pick = (next((v for v, t in texts if t == want), None) or next((v for v, t in texts if t.startswith(want)), None) or next((v for v, t in texts if want in t), None))
        if pick is None: return [], f'leave type "{leave_type}" is not in the Leave Type list'
        over[lt['n']] = pick
    dt = next((e for e in f['els'] if e['t'] == 'text' and e.get('n') and not e['n'].endswith('tb_SearchUser')), None)
    get = next((e for e in f['els'] if e['t'] in ('submit', 'button') and e.get('n') and (e.get('v') or e.get('x') or '').strip().lower() == 'get'), None)
    if dt is None or get is None: dump('Leave Search Date / Get not found'); raise ValueError('Leave Search Date box or Get button not found - saved as last_leavedel.html')
    over[dt['n']] = month.strftime('%B, %Y')
    step(over, button=get['n'])
    if not getattr(ses, 'bulk', False): dump(f'search {emp_id} {leave_type} {month:%B %Y}')
    alerts = ' | '.join(htmllib.unescape(m[1]).strip() for m in re.findall(r"alert\(\s*(['\"])(.*?)\1\s*\)", ses.page, re.S))
    m = re.search(r'<table\b[^>]*id="gv_Deletions".*?</table>', ses.page, re.S | re.I)
    if not m: return [], 'no leaves list on the page after Get' + (f' ({alerts})' if alerts else '')
    h = _Html(); h.feed(m.group(0)); rows = [r for r in h.rows if any(r)]
    return rows, alerts


def lp_workers():
    """How many Decibel lookups run at the same time after a Leave Posting (config.json key \"lp_workers\", default 5; 1 = one by one like before)."""
    try: return max(1, min(12, int(cfg.get('lp_workers') or 5)))
    except (TypeError, ValueError): return 5


def ld_run(items, manual=True, workers=1):
    """items = [(employee ID, leave type or '', first day of a month)] -> [((emp, type, month), rows, note)] (same order as items).
    workers = 1: ONE login, one search after the other. workers > 1: that many logins work in parallel, every employee stays with ONE worker (so his searches are done together);
    searches that failed in the parallel run are repeated one by one at the end, so a busy server never turns into a false rejection."""
    who = (cfg.get('dc_user', ''), cfg.get('dc_pass', ''))
    if not all(who): raise ValueError('enter the Decibel User ID and Password in the Login section (Sourcing tab)')
    if not manual and LIST.get('refused') == who: raise LoginFailed('this Decibel login was refused earlier - correct it in the Login section (Sourcing tab)')
    items = list(items); n = len(items); out = [None] * n

    def one(ses, i):
        emp, lt, mo = items[i]
        try: rows, note = ld_lookup(ses, emp, lt, mo)
        except LoginFailed: raise
        except Exception as e: rows, note = [], f'failed: {e}'
        out[i] = ((emp, lt, mo), rows, note)

    workers = max(1, min(int(workers or 1), 12, n or 1))
    if workers == 1:
        ses = DcSession(*who); ses.timeout = 180
        for i in range(n): one(ses, i)
        return out
    groups = {}
    for i in sorted(range(n), key=lambda i: (str(items[i][0]), items[i][2], str(items[i][1]))): groups.setdefault(str(items[i][0]), []).append(i)
    buckets = [[] for _ in range(workers)]
    for idxs in sorted(groups.values(), key=len, reverse=True): min(buckets, key=len).extend(idxs)
    lock, done = threading.Lock(), [0]

    def work(bucket):
        ses = DcSession(*who); ses.timeout = 180; ses.bulk = True; dead = None
        for i in bucket:
            if dead is None:
                try: one(ses, i)
                except LoginFailed as e: dead = str(e)                                                  # this worker could not log in: its rest is left to the one-by-one pass
            with lock:
                done[0] += 1
                if done[0] % 50 == 0 or done[0] == n: log(f'Leave Posting [Decibel check] {done[0]} / {n} lookups done ({workers} parallel)')
    ts = [threading.Thread(target=work, args=(b,), daemon=True) for b in buckets if b]
    for t in ts: t.start()
    for t in ts: t.join()
    bad = [i for i in range(n) if out[i] is None or str(out[i][2]).startswith('failed:')]
    if bad:
        log(f'Leave Posting [Decibel check] {len(bad)} lookup(s) did not work in parallel - repeating them one by one')
        ses = DcSession(*who); ses.timeout = 180
        for i in bad: one(ses, i)
    return out


def ld_items(rows):
    """Rows of the mail (11 LeaveUplift columns) -> unique searches (employee, type, month) for every month a leave touches."""
    seen, out = set(), []
    for r in rows:
        d1, d2 = parse_date(r[3]), parse_date(r[4])
        if d1 is None or d2 is None: continue
        mo = date(d1.year, d1.month, 1)
        for _ in range(4):
            if mo > d2: break
            k = (r[1], r[2], mo)
            if k not in seen: seen.add(k); out.append(k)
            mo = date(mo.year + (mo.month == 12), mo.month % 12 + 1, 1)
    return out


LD_ID_RE = re.compile(r'(?:emp(?:loyee)?\s*(?:id|code|no\.?|#)?|e\.?\s*id|id|code)\s*[:#=\-]?\s*(\d{4,8})', re.I)
LD_DATE_RES = (re.compile(r'\b(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})\b'), re.compile(r'\b(\d{1,2})[/.-](\d{1,2})[/.-](\d{4}|\d{2})\b'),
               re.compile(r'\b(\d{1,2})(?:st|nd|rd|th)?[\s-]+([A-Za-z]{3,9})[\s,.-]+(\d{4})\b'), re.compile(r'\b([A-Za-z]{3,9})\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})\b'))


def ld_dates(t):
    """All dates written in a text -> [date]. 11/29/2026 (month first) and 29/11/2026 (day first) are both understood; 05/11/2026 is read day first."""
    out = []
    def add(y, m, d):
        try: out.append((date(int(y), int(m), int(d))))
        except ValueError: pass
    for m in LD_DATE_RES[0].finditer(t): add(m[1], m[2], m[3])
    for m in LD_DATE_RES[1].finditer(t):
        a, b, y = int(m[1]), int(m[2]), int(m[3]); y += 2000 if y < 100 else 0
        if b > 12 >= a: add(y, a, b)                  # 11/29/2026 -> month first
        else: add(y, b, a)                            # 29/11/2026, 05/11/2026 -> day first
    for m in LD_DATE_RES[2].finditer(t):
        d = parse_date(f'{m[1]} {m[2][:3]} {m[3]}')
        if d: out.append(d)
    for m in LD_DATE_RES[3].finditer(t):
        d = parse_date(f'{m[2]} {m[1][:3]} {m[3]}')
        if d: out.append(d)
    return out


def ld_rows_from_text(subj, text, recv=None):
    """A Leave Deletion mail WITHOUT Excel: Employee ID(s) + date(s) are read from the mail text (top part only, the quoted older mails and the signature are cut off)
    -> ([rows in the 11 LeaveUplift columns], [problems])."""
    top = re.split(r'(?im)^\s*(?:-{2,}\s*original message|from\s*:|sent\s*:|on .{5,60} wrote\s*:|thanks\s*(?:&|and)?\s*regards|regards|best regards|thank you|\bthanks\b)', text or '', maxsplit=1)[0]
    blob = (subj or '') + '\n' + top; lines = [ln for ln in blob.splitlines() if ln.strip()]
    ids = []
    for ln in lines:
        for m in LD_ID_RE.finditer(ln):
            if m[1] not in [i for i, _ in ids]: ids.append((m[1], ln))
    if not ids:                                                                  # no "ID:" word -> any 5-7 digit number of the text
        for m in re.finditer(r'(?<![\d/.-])(\d{5,7})(?![\d/.-])', blob):
            if m[1] not in [i for i, _ in ids]: ids.append((m[1], ''))
    if not ids: return [], ['no Employee ID found in the mail text']
    problems, glob = [], ld_dates(top) or ld_dates(blob)
    if not glob and recv: glob = [recv]; problems.append(f'no date in the mail - the mail date {recv:%d-%b-%Y} was used')
    if not glob: return [], ['no date found in the mail text']
    fmt, uid, out = cfg.get('lu_date_fmt') or '%d-%b-%Y', (SESSION.get('id') or cfg.get('dc_user') or '').strip(), []
    for eid, ln in ids:
        ds = ld_dates(ln) or glob; d1, d2 = min(ds), max(ds)
        out.append(['', eid, '', d1.strftime(fmt), d2.strftime(fmt), str((d2 - d1).days + 1), '', '', '', '', uid])
    return out, problems


def ld_job(job):
    """Thread: read the mail, build the searches, run them (read only), hand the result to the window."""
    subj = ''
    try:
        subj, files, text, recv = lu_read_mail(job['id'], body=True); rows, problems = [], []
        for name, raw in files:                                                                   # Excel / CSV is optional
            try: r, p = lu_rows_from_sheet(raw, 'delete'); rows += r; problems += [f'{name}: {x}' for x in p]
            except Exception as e: problems.append(f'{name}: {e}')
        if not rows:                                                                              # no (usable) attachment -> the whole mail text is read
            r, p = ld_rows_from_text(subj, text, recv); rows += r; problems += p
            if r: log(f'Leave Deletion: "{subj}" has no usable Excel / CSV - ID / date read from the mail text: ' + ', '.join(f'{x[1]} {x[3]}' for x in r))
        res = []
        if rows:
            with LD_LOCK: res = ld_run(ld_items(rows), manual=job.get('manual', False))
        LD_UI.put((job, subj, res, problems))
    except Exception as e: log(f'Leave Deletion: {e}'); LD_UI.put((job, subj, [], [str(e)]))


def ld_enqueue(r, manual=False, bx=None): threading.Thread(target=ld_job, args=({'id': r['id'], 'manual': manual, 'bx': bx},), daemon=True).start()


def ld_text(res, problems):
    t = ''
    for (emp, lt, mo), rows, note in res:
        body = rows[1:] if len(rows) > 1 else []
        t += f'{emp}  {lt or "(any type)"}  {mo:%b %Y}:  ' + (f'{len(body)} leave row(s) found' if body else 'nothing found') + (f'  [{note}]' if note else '') + '\n'
        t += ''.join('      ' + ' | '.join(c for c in r if c) + '\n' for r in body[:6])
    if problems: t += '\nProblem: ' + '; '.join(problems[:5]) + '\n'
    return t or 'nothing to look up\n'


def ld_poll():
    try: job, subj, res, problems = LD_UI.get_nowait()
    except queue.Empty: return
    bx_end(job, 'ok' if res else 'bad')
    t = ld_text(res, problems); log(f'Leave Deletion lookup for "{subj}":\n' + t.rstrip())
    if res or job.get('manual'): messagebox.showinfo('Leave Deletion Module', f'Mail: {subj}\n\n{t}\nNothing was deleted - this step only looks the leaves up.')


def ld_check_selected():
    sel = unread_tv.selection()
    if not sel or sel[0] not in DASH.get('rows', {}): messagebox.showinfo('Leave Deletion', 'Click one mail in the Unread Mails list first.'); return
    ld_enqueue(DASH['rows'][sel[0]], manual=True); log('Leave Deletion: reading the selected mail ...')


def ld_manual():
    from tkinter import simpledialog
    emp = simpledialog.askstring('Leave Deletion lookup', 'Employee ID to look up (this month, any leave type):', parent=root)
    if not emp or not emp.strip(): return
    def work():
        try:
            with LD_LOCK: res = ld_run([(emp.strip(), '', date.today().replace(day=1))], manual=True)
            LD_UI.put(({'manual': True}, f'manual lookup {emp.strip()}', res, []))
        except Exception as e: LD_UI.put(({'manual': True}, 'manual lookup', [], [str(e)]))
    threading.Thread(target=work, daemon=True).start(); log(f'Leave Deletion: looking up {emp.strip()} ...')


dc2 = tk.Frame(dash_hold, bg=BG); dc2.pack(fill='x', padx=12, pady=(0, 4), after=dc)
ttk.Button(dc2, style='Dash.TButton', text='Deletion: look up Emp ID', command=ld_manual).pack(side='left')
ttk.Button(dc2, style='Dash.TButton', text='Deletion: check selected mail', command=ld_check_selected).pack(side='left', padx=(10, 0))


# ================================================================ Dashboard tab: LEAVE POSTING DASHBOARD
# Same steps as the CP Balance bookmarklet (cp-balance-uploader.js) but inside the exe, without a browser:
#   Download Template -> Choose File (Emp ID, Leave Type, Leave Date, OT Date/Remarks) ->
#   1) Tm_CplEntitlementAdd.aspx: login, Client = Service Tyres, From = oldest OT date, To = today, GET, grid scan:
#        Delete visible = 'Already posted', no row = 'Not Found', else the box is ticked (CPL balance < 1 with 6:00+ Actual Hours -> 1), then SAVED  -> [1] CPL Balance / [2] CPL Rejections
#   2) the ticked CP rows (as type 9) + the other leave types = AVC_Upload rows are posted to LeaveUplift.aspx and verified in Decibel -> [3] Leave Uplifter / [4] Leave Uplifter Rejections
# Box 1 downloads AVC_Upload (Emp ID, Attendance Date, Leave Type, Remarks), box 2 CP_Balance_Rejection (..., Rejection Reason) - the same files as the bookmarklet.
# Both files are also saved automatically (like the bookmarklet's auto-download) to <Reports folder>\CPL Balance after the run; Export to Excel = the CPL Entitlement grid (CP_Balance_Table).
LP_URL = 'https://mydecibel.com/Tms/Tm_CplEntitlementAdd.aspx'
LP_Q = queue.Queue()
LP_STATE = {'busy': False, 'file': '', 'ctx': None, 'jobs': []}
LP_TEMPLATE = ['Emp ID', 'Leave Type', 'Leave Date', 'OT Date/Remarks']
LP_ON, LP_OFF = '\u2611', '\u2610'
LP_OK_FG, LP_BAD_FG = '#1a7f37', '#9b1c1c'                                   # row text: green (OK boxes) / dark red (rejection boxes)
LP_MON = ('jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec')


def lp_num(v, default=1.0):
    try: return float(str(v).replace(',', '').strip())
    except ValueError: return default


def _lp_xl_styles():
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    thin = Side(style='thin', color='C9D3E0')
    return dict(head_font=Font(name='Segoe UI', bold=True, color='FFFFFF', size=11), head_fill=PatternFill('solid', fgColor='1565C0'),
                head_al=Alignment(horizontal='center', vertical='center', wrap_text=True), body_font=Font(name='Segoe UI', size=10),
                band=PatternFill('solid', fgColor='F2F6FC'), border=Border(left=thin, right=thin, top=thin, bottom=thin),
                body_al=Alignment(horizontal='left', vertical='center'), Alignment=Alignment, Font=Font, PatternFill=PatternFill)


def lp_write_table(path, headers, rows):
    """Formatted .xlsx (blue header, borders, banded rows, auto column width, filter, frozen header). A path ending in .csv still writes a plain CSV."""
    if path.lower().endswith('.csv'):
        with open(path, 'w', newline='', encoding='utf-8-sig') as f: w = csv.writer(f); w.writerow(headers); w.writerows(rows)
        return
    import openpyxl
    from openpyxl.utils import get_column_letter
    S = _lp_xl_styles()
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Data'; ws.append(list(headers)); ws.row_dimensions[1].height = 24
    for c in ws[1]: c.font, c.fill, c.alignment, c.border = S['head_font'], S['head_fill'], S['head_al'], S['border']
    for n, r in enumerate(rows):
        ws.append([str(x) for x in r])
        for c in ws[n + 2]:
            c.font, c.border, c.alignment = S['body_font'], S['border'], S['body_al']
            if n % 2: c.fill = S['band']
    for i, h in enumerate(headers, 1):
        w = max([len(str(h))] + [len(str(r[i - 1])) for r in rows if i - 1 < len(r)]) + 4
        ws.column_dimensions[get_column_letter(i)].width = min(max(w, 14), 60)
    ws.freeze_panes = 'A2'
    if rows: ws.auto_filter.ref = f'A1:{get_column_letter(len(headers))}{len(rows) + 1}'
    ws.sheet_view.showGridLines = False; ws.page_setup.orientation = 'landscape'; ws.page_setup.fitToWidth = 1; ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.page_setup.fitToHeight = 0
    wb.save(path)


def lp_write_template(path):
    """The CP Balance template as a formatted Excel file: sheet 1 'Template' (header on row 1 + 500 ready-formatted empty rows, this is what the app reads),
    sheet 2 'Instructions' (how to fill it + an example). No sample rows in sheet 1, so nothing fake can be posted by mistake."""
    import openpyxl
    from openpyxl.utils import get_column_letter
    S = _lp_xl_styles(); Al, Fo, Pf = S['Alignment'], S['Font'], S['PatternFill']
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Template'; ws.append(list(LP_TEMPLATE)); ws.row_dimensions[1].height = 28
    for c in ws[1]: c.font, c.fill, c.alignment, c.border = S['head_font'], S['head_fill'], S['head_al'], S['border']
    fmts = ['@', '@', 'DD-MMM-YYYY', 'DD-MMM-YYYY']                                                   # Emp ID / Leave Type stay text (no 404473 -> 4.04E+05); dates show as 01-Dec-2026
    for n in range(2, 502):
        for k, c in enumerate(ws[n][:4]):
            c.number_format = fmts[k]; c.font, c.border = S['body_font'], S['border']; c.alignment = Al(horizontal='center' if k < 2 else 'left', vertical='center')
            if n % 2: c.fill = S['band']
    for i, w in enumerate((16, 16, 20, 26), 1): ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A2'; ws.auto_filter.ref = 'A1:D501'; ws.sheet_view.showGridLines = False
    ws2 = wb.create_sheet('Instructions'); ws2.sheet_view.showGridLines = False
    ws2.column_dimensions['A'].width = 22; ws2.column_dimensions['B'].width = 70
    ws2['A1'] = 'Leave Posting Template - how to fill'; ws2['A1'].font = Fo(name='Segoe UI', size=14, bold=True, color='1565C0'); ws2.merge_cells('A1:B1')
    guide = [('Emp ID', 'Employee ID, e.g. 404473 (required).'),
             ('Leave Type', 'CPL / CP / 9 / Compensatory = CPL balance. Any other leave type is sent to Leave Uplifter as it is (required).'),
             ('Leave Date', 'The date the leave is taken, e.g. 01-Dec-2026 (day-Mon-year is the safest).'),
             ('OT Date/Remarks', 'The OT date the CPL is earned for, e.g. 28-Nov-2026 (or a remark).')]
    for r, (k, v) in enumerate(guide, 3):
        ws2.cell(r, 1, k).font = Fo(name='Segoe UI', bold=True, size=10); ws2.cell(r, 2, v).font = Fo(name='Segoe UI', size=10); ws2.cell(r, 2).alignment = Al(wrap_text=True, vertical='top')
        for c in (ws2.cell(r, 1), ws2.cell(r, 2)): c.border = S['border']; c.alignment = Al(wrap_text=True, vertical='center')
    ws2['A8'] = 'Example (do not copy the header row):'; ws2['A8'].font = Fo(name='Segoe UI', bold=True, size=10); ws2.merge_cells('A8:B8')
    ex = [LP_TEMPLATE, ['404473', 'CPL', '01-Dec-2026', '28-Nov-2026']]
    for r, row in enumerate(ex, 9):
        for k, v in enumerate(row, 1):
            c = ws2.cell(r, k, v); c.border = S['border']; c.font = S['head_font'] if r == 9 else S['body_font']
            if r == 9: c.fill, c.alignment = S['head_fill'], S['head_al']
    ws2['A12'] = 'Fill the rows in the "Template" sheet only, save, then use Choose File in the app.'; ws2['A12'].font = Fo(name='Segoe UI', italic=True, size=9, color='6B6B6B'); ws2.merge_cells('A12:B12')
    ws2.column_dimensions['C'].width = 20; ws2.column_dimensions['D'].width = 20
    wb.active = 0; wb.save(path)


def lp_date(v):
    """Same reading as the bookmarklet: yyyy-mm-dd | dd-Mon-yyyy | Mon dd, yyyy | 12/15/2026 (month first; if the first number is above 12 it is the day) -> date or None."""
    if isinstance(v, datetime): return v.date()
    if isinstance(v, date): return v
    if isinstance(v, (int, float)) and 20000 < v < 80000: return (datetime(1899, 12, 30) + timedelta(days=float(v))).date()
    s = str(v or ''); fy = lambda y: y + 2000 if y < 100 else y

    def mk(y, m, d):
        try: return date(y, m, d)
        except ValueError: return None
    m = re.search(r'(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})', s)
    if m: return mk(int(m[1]), int(m[2]), int(m[3]))
    m = re.search(r'(\d{1,2})[-/. ]([A-Za-z]{3,9})[-/. ,]*(\d{2,4})', s)
    if m and m[2][:3].lower() in LP_MON: return mk(fy(int(m[3])), LP_MON.index(m[2][:3].lower()) + 1, int(m[1]))
    m = re.search(r'([A-Za-z]{3,9})[ .-]+(\d{1,2}),?[ .-]+(\d{4})', s)
    if m and m[1][:3].lower() in LP_MON: return mk(int(m[3]), LP_MON.index(m[1][:3].lower()) + 1, int(m[2]))
    m = re.search(r'(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})', s)
    if m:
        mm, dd = int(m[1]), int(m[2])
        if mm > 12 >= dd: mm, dd = dd, mm
        return mk(fy(int(m[3])), mm, dd)
    return None


def lp_us(v): d = lp_date(v); return d.strftime('%m/%d/%Y') if d else lp_txt(v)
def lp_txt(v): return v.strftime('%m/%d/%Y') if isinstance(v, (datetime, date)) else lu_cell(v)
def lp_is_cp(t): return bool(re.match(r'^(9|cpl?|compensatory(\s+leave)?)$', str(t).strip(), re.I))
def lp_key(emp, d): return f'{emp}|{d.year}-{d.month}-{d.day}'


def lp_parse_file(path):
    """Template (Excel or CSV): first row = header -> [{'id', 'type', 'leave', 'ot', 'od' (OT date or None)}]."""
    reader = iter_rows(path)
    try: raw = [list(r) for r in reader]
    finally:
        try: reader.close()
        except Exception: pass
    raw = [r for r in raw if any(str(c if c is not None else '').strip() for c in r)]
    if not raw: raise ValueError('the file is empty')
    rows = []
    for r in raw[1:]:
        r = list(r) + [''] * 4
        if not lu_cell(r[0]) or not lu_cell(r[1]): continue
        rows.append({'id': lu_cell(r[0]), 'type': lu_cell(r[1]), 'leave': lp_txt(r[2]), 'ot': lp_txt(r[3]), 'od': lp_date(r[3])})
    if not rows: raise ValueError('no data rows found (columns: Emp ID, Leave Type, Leave Date, OT Date/Remarks)')
    return rows


def lp_dump(ses, why):
    try:
        with open(os.path.join(APP, 'last_cplentitlement.html'), 'w', encoding='utf-8') as f: f.write(f'<!-- {why} -->\n{ses.page}')
    except OSError: pass


def lp_form(ses): return next((f for f in _dc_forms(ses.page) if _dc_name(f, 'pb_Get') or _dc_name(f, 'ddl_Client')), None)


def lp_set_drop(form, suffix, val):
    e = next((e for e in form['els'] if e['t'] == 'select' and e.get('n') and e['n'].lower().endswith(suffix.lower())), None)
    if e is None: return None
    nm = lambda t: LP_MON[val - 1] if 1 <= val <= 12 and t == 'm' else None
    by_val = next((v for v, _tx, _ in e['opts'] if v == str(val)), None) or next((v for v, _tx, _ in e['opts'] if v.strip().isdigit() and int(v) == val), None)
    by_txt = next((v for v, tx, _ in e['opts'] if tx.strip().lower() == nm('m') or (tx.strip().isdigit() and int(tx.strip()) == val)), None)
    pick = (by_txt or by_val) if 'month' in suffix.lower() else (by_val or by_txt)
    return (e['n'], pick) if pick is not None else None


def lp_grid(page):
    """The employee grid after GET -> (rows, actual-hours column) or None. Row = {emp, date, cb (name, value, ticked), cpl (name, value), hours, posted}."""
    m = re.search(r'<table\b[^>]*id="[^"]*gv_GetEmployees".*?</table>', page, re.S | re.I)
    if not m: return None
    out, hcol, ocol = [], -1, -1
    for tr in re.findall(r'<tr\b.*?</tr>', m.group(0), re.S | re.I):
        cells = re.findall(r'<t([dh])\b[^>]*>(.*?)</t\1>', tr, re.S | re.I)
        if any(k.lower() == 'h' for k, _ in cells):
            hcol = next((i for i, (_k, c) in enumerate(cells) if re.match(r'^actual\s*hours$', _dc_plain(c), re.I)), -1)
            ocol = next((i for i, (_k, c) in enumerate(cells) if re.match(r'^ot\s*hours$', _dc_plain(c), re.I)), -1); continue
        if len(cells) < 9: continue
        emp = _dc_plain(cells[1][1]); sp = re.search(r'<span\b[^>]*id="[^"]*gv_lbl_ATDate"[^>]*>(.*?)</span>', tr, re.S | re.I)
        dt = lp_date(_dc_plain(sp.group(1)) if sp else _dc_plain(cells[8][1]))
        if not emp or dt is None: continue
        shown = re.sub(r'<(a|span|button|div)\b[^>]*display\s*:\s*none[^>]*>.*?</\1>', ' ', tr, flags=re.S | re.I)
        posted = bool(re.search('delete', _dc_plain(shown), re.I))
        cb = cpl = None
        for tag in re.finditer(r'<(input|a|img|button)\b((?:"[^"]*"|\'[^\']*\'|[^\'">])*)>', shown, re.I):
            a = _dc_attrs(tag.group(2))
            if re.search('delete', ' '.join((a.get('value', ''), a.get('title', ''), a.get('alt', ''))), re.I): posted = True
            if tag.group(1).lower() != 'input': continue
            if (a.get('type') or '').lower() == 'checkbox' and cb is None and a.get('name'): cb = (a['name'], a.get('value') or 'on', 'checked' in a)
            if a.get('id', '').endswith('gv_tb_CPLBalance') and a.get('name'): cpl = (a['name'], a.get('value', ''))
        out.append({'emp': emp, 'date': dt, 'cb': cb, 'cpl': cpl, 'hours': _dc_plain(cells[hcol][1]) if 0 <= hcol < len(cells) else '', 'ot': _dc_plain(cells[ocol][1]) if 0 <= ocol < len(cells) else '', 'posted': posted})
    return out


def lp_grid_table(page, over=None):
    """The whole gv_GetEmployees grid -> (headers, rows) as the bookmarklet exports it: text boxes give their value (with the CPL balance fix), check boxes give ''."""
    m = re.search(r'<table\b[^>]*id="[^"]*gv_GetEmployees".*?</table>', page or '', re.S | re.I)
    if not m: return None
    over, head, rows = over or {}, [], []
    for tr in re.findall(r'<tr\b.*?</tr>', m.group(0), re.S | re.I):
        cells = re.findall(r'<t([dh])\b[^>]*>(.*?)</t\1>', tr, re.S | re.I)
        if not cells: continue
        vals = []
        for _k, c in cells:
            txt = chk = None
            for tag in re.finditer(r'<input\b((?:"[^"]*"|\'[^\']*\'|[^\'">])*)>', c, re.I):
                a = _dc_attrs(tag.group(1)); t = (a.get('type') or 'text').lower()
                if t == 'text' and txt is None: txt = over.get(a.get('name', ''), a.get('value', ''))
                elif t == 'checkbox': chk = True
            vals.append(txt if txt is not None else '' if chk else _dc_plain(c))
        if any(k.lower() == 'h' for k, _ in cells): head = vals
        else: rows.append(vals)
    return head, rows


def lp_save_btn(form):
    bad, good = {'get', 'search', 'delete', 'reset', 'cancel', 'clear', 'close', 'export', 'excel', 'back', 'login', 'refresh', 'print'}, {'save', 'submit', 'post', 'add', 'insert', 'entitle', 'update', 'confirm', 'apply', 'upload', 'create', 'proceed'}
    for e in form['els']:
        if e['t'] not in ('submit', 'button', 'image') or not e.get('n') or e.get('dis'): continue
        words = re.findall(r'[a-z]+', ' '.join((e.get('v') or '', e.get('x') or '', e['n'].split('$')[-1])).lower())
        if not (set(words) & bad) and (set(words) & good or any(w.startswith('sav') for w in words)): return e
    return None


def lp_message(ses, before):
    alerts = [htmllib.unescape(m[1]).strip() for m in re.findall(r"alert\(\s*(['\"])(.*?)\1\s*\)", ses.page, re.S)]
    new = [s for s in re.split(r'(?<=[.!?])\s+', _dc_plain(ses.page)) if s and s not in before]
    msg = ' | '.join(alerts + new)[:400] or 'the page showed no message'; low = msg.lower()
    return (False if any(w in low for w in _LU_BAD) else True if any(w in low for w in _LU_GOOD) else None), msg


def lp_open_grid(ses, d_from, d_to):
    """CPL Entitlement page -> client -> dates -> GET. -> (grid rows, form, the client / date fields). Raises ValueError when the list does not load."""
    dc_enter(ses, LP_URL); form = lp_form(ses)
    if form is None: lp_dump(ses, 'form not found'); raise ValueError('CPL Entitlement page not recognised - saved as last_cplentitlement.html in the EnrollSync settings folder')
    sel = next((e for e in form['els'] if e['t'] == 'select' and (e.get('n') or '').endswith('ddl_Client')), None)
    cv, on = next(((v, s) for v, tx, s in (sel['opts'] if sel else []) if CLIENT_RE.search(' '.join(tx.lower().split()))), (None, False))
    if cv is None: lp_dump(ses, 'client not in the list'); raise ValueError("Client 'Service Tyres Private Limited' not found in the list")
    if not on:                                                                                  # choose the client (the page answers with its own postback)
        ses.go(urllib.parse.urljoin(ses.url, form['action']), _dc_payload(form, {sel['n']: cv, '__EVENTTARGET': sel['n'], '__EVENTARGUMENT': ''})); form = lp_form(ses)
        if form is None: lp_dump(ses, 'form lost after client'); raise ValueError('the page changed unexpectedly after choosing the client - saved as last_cplentitlement.html')
    over, bad_drop = {sel['n']: cv}, []
    for suf, v in (('ddl_FDay', d_from.day), ('ddl_FMonth', d_from.month), ('ddl_FYear', d_from.year), ('ddl_TDay', d_to.day), ('ddl_TMonth', d_to.month), ('ddl_TYear', d_to.year)):
        r_ = lp_set_drop(form, suf, v)
        if r_: over[r_[0]] = r_[1]
        else: bad_drop.append(suf)
    if bad_drop: lp_dump(ses, 'dates'); raise ValueError(f'Could not set the From/To date in the dropdown ({d_from} -> {d_to}; missing: {", ".join(bad_drop)})')
    sb, get = _dc_name(form, 'tb_SearchUser'), _dc_name(form, 'pb_Get')
    if sb: over[sb] = ''
    if not get: lp_dump(ses, 'GET button not found'); raise ValueError('the GET button was not found on the CPL Entitlement page - saved as last_cplentitlement.html')
    data = [(a, b) for a, b in _dc_payload(form, over, get) if a != get] + [(get, 'GET')]
    ses.go(urllib.parse.urljoin(ses.url, form['action']), _dc_with_event(data, [('__EVENTTARGET', ''), ('__EVENTARGUMENT', '')])); lp_dump(ses, f'after GET {d_from} -> {d_to}')
    grid, form = lp_grid(ses.page), lp_form(ses)
    if not grid or form is None:
        em = re.search(r'id="[^"]*ErrMsg"[^>]*>(.*?)</', ses.page, re.S | re.I)
        raise ValueError('The list did not load after GET (' + ('table found but empty' if grid is not None else 'table not found') + (f' | Message: {_dc_plain(em.group(1))}' if em and _dc_plain(em.group(1)) else '') + f' | Date range: {d_from} -> {d_to})')
    return grid, form, over


def lp_stage1(path, upl=True):
    """Thread (read only): file -> login -> client -> dates -> GET -> match + tick in memory. Nothing is saved here."""
    try:
        rows = lp_parse_file(path); cp = [r for r in rows if lp_is_cp(r['type']) and r['od']]
        if not cp:                                                                                  # no CPL data in the file = no balance to make: the other leaves go straight on (CPL Entitlement page is skipped)
            if not upl: raise ValueError('The file has no valid CP (9 / CP) row with an OT Date, and Leave Uplift is not ticked - nothing to do')
            fd0 = lambda d, raw='': d.strftime('%d-%b-%Y') if d else raw
            items, rej = [], []
            for r in rows:
                d = lp_date(r['leave'])
                if lp_is_cp(r['type']): rej.append({'show': [r['id'], fd0(d, r['leave']), fd0(d, r['leave']), '0', 'OT Date missing / invalid'], 'file': [r['id'], r['type'], r['leave'], r['ot'], 'OT Date missing / invalid']})
                else: items.append({'avc': [r['id'], lp_us(r['leave']), r['type'], r['ot']], 'cp': False, 'status': 'Other leave', 'show': [r['id'], fd0(d, r['leave']), fd0(d, r['leave']), '1'], 'src': r})
            LP_Q.put(('a1', {'upl': True, 'ses': None, 'form': None, 'over': {}, 'btn': None, 'items': items, 'rej': rej, 'fixed': 0, 'range': None, 'page': ''})); return
        who, how = LP_STATE.get('cpl_who') or lp_cpl_who(), LP_STATE.get('cpl_as', 'Self')          # chosen on the main thread when the file was picked. Self = the User ID that signed in, Admin = the Admin ID saved with the 'Admin ID' button
        if not all(who): raise ValueError('the Admin Decibel User ID / Password is not saved yet - the Admin has to press the "Admin ID" button next to CPL Balance' if how == 'Admin' else 'enter the Decibel User ID and Password in the Login section (Sourcing tab)')
        log(f'Leave Posting [CPL Balance]: logging in to Decibel as {who[0]} ({how})')
        ses = DcSession(*who); ses.timeout = 180
        d_from = min(r['od'] for r in cp); d_to = date.today()
        if d_to < d_from: d_to = d_from
        grid, form, client = lp_open_grid(ses, d_from, d_to)
        avail, posted, n_posted = {}, set(), {}
        for g in grid:
            k = lp_key(g['emp'], g['date'])
            if g['posted']: posted.add(k); n_posted[k] = n_posted.get(k, 0) + 1
            elif g['cb'] and k not in avail: avail[k] = g
        items, rej, fixed, over2 = [], [], 0, {}
        fd = lambda d, raw='': d.strftime('%d-%b-%Y') if d else raw

        def rj(r, why):                                                                             # box 2 shows Employee ID, From, To, Days, Reason; the file keeps the bookmarklet columns
            d = r['od'] or lp_date(r['leave']); rej.append({'show': [r['id'], fd(d, r['ot'] or r['leave']), fd(d, r['ot'] or r['leave']), '0', why], 'file': [r['id'], r['type'], r['leave'], r['ot'], why]})
        for r in rows:
            if not lp_is_cp(r['type']):
                if not upl: continue                                                                 # CPL Balance only: other leave types are not touched
                d = lp_date(r['leave']); items.append({'avc': [r['id'], lp_us(r['leave']), r['type'], r['ot']], 'cp': False, 'status': 'Other leave', 'show': [r['id'], fd(d, r['leave']), fd(d, r['leave']), '1'], 'src': r}); continue
            if not r['od']: rj(r, 'OT Date missing / invalid'); continue
            if paid_ot_is(r['id'], r['od']): rj(r, 'Overtime already paid (Paid OT file) - no CPL balance entitlement'); continue
            k = lp_key(r['id'], r['od']); g = avail.get(k); was = k in posted
            if g is None: rj(r, 'CPL already availed against this OT' if was else 'Overtime Not found'); continue
            ok_, why_ = lp_cpl_check(g, was)
            if not ok_: rj(r, why_); continue
            if g.get('used'): rj(r, 'Duplicate row in the template (already selected)'); continue
            g['used'] = True; LP_CPLX[(norm(r['id']), r['od'])] = {'ot': g.get('ot', ''), 'act': g.get('hours', ''), 'off': lp_is_offday(g)}; days = (g['cpl'][1] or '1') if g['cpl'] else '1'
            m = re.match(r'^(\d{1,3}):(\d{2})', g['hours'])
            if g['cpl'] and m and int(m[1]) * 60 + int(m[2]) >= 360 and lp_num(g['cpl'][1], 99.0) < 1: over2[g['cpl'][0]] = '1'; fixed += 1; days = '1'       # 6:00+ hours but balance below 1 -> 1
            over2[g['cb'][0]] = g['cb'][1]
            items.append({'avc': [r['id'], lp_us(r['leave']), '9', r['ot']], 'cp': True, 'status': 'Selected', 'key': k, 'n_posted': n_posted.get(k, 0), 'show': [r['id'], fd(r['od']), fd(r['od']), days], 'src': r})
        n_cp = sum(1 for i in items if i['cp']); btn = lp_save_btn(form) if n_cp else None
        if n_cp and btn is None: lp_dump(ses, 'save button not found'); raise ValueError('the Save button was not found on the CPL Entitlement page - nothing was saved. last_cplentitlement.html is in the EnrollSync settings folder')
        LP_Q.put(('a1', {'upl': upl, 'ses': ses, 'form': form, 'over': {**client, **over2}, 'client': client, 'btn': btn, 'items': items, 'rej': rej, 'fixed': fixed, 'range': (d_from, d_to), 'page': ses.page}))
    except Exception as e: LP_Q.put(('error', str(e)))


def lp_stage_uplift(path):
    """Leave Uplift only (CPL Balance unticked): no CPL Entitlement page. CPL rows are rejected (handled in 'u1'), the other leave types go through the usual verification + uplift."""
    try:
        rows = lp_parse_file(path)
        LP_Q.put(('u1', [[r['id'], lp_us(r['leave']), '9' if lp_is_cp(r['type']) else r['type'], r['ot']] for r in rows]))
    except Exception as e: LP_Q.put(('error', str(e)))


def lp_why(msg):
    """The server's own sentence out of the page text, when it can be found."""
    m = re.search(r'CPL already (?:posted|availed)[^.|]*', msg or '', re.I)
    return m.group(0).strip() if m else msg


def lp_save_rows(ses, form, btn, over):
    """One press of Save for the ticked rows in `over` -> (True / False / None, message)."""
    before = set(re.split(r'(?<=[.!?])\s+', _dc_plain(ses.page)))
    ses.go(urllib.parse.urljoin(ses.url, form['action']), _dc_payload(form, over, btn['n'])); lp_dump(ses, 'after Save')
    return lp_message(ses, before)


def lp_ticks(g):
    """The fields that tick one grid row (6:00+ Actual Hours with a CPL balance below 1 -> 1)."""
    over, m = {g['cb'][0]: g['cb'][1]}, lp_mins(g.get('hours'))
    if g['cpl'] and m is not None and m >= 360 and lp_num(g['cpl'][1], 99.0) < 1: over[g['cpl'][0]] = '1'
    return over


def lp_save_all(ctx):
    """All CP rows are saved together. Decibel refuses the whole Save for one bad row and does not name it, so a refused group is cut in halves until the bad
    row is alone. The list is loaded again after every Save and is the proof of what went in. -> [(ok, reason)] in the order of the CP items."""
    cps = [i for i in ctx['items'] if i['cp']]; out = [None] * len(cps); ses = ctx['ses']
    rows_of = lambda grid, k: [g for g in grid if lp_key(g['emp'], g['date']) == k]
    done = lambda grid, n: sum(1 for g in rows_of(grid, cps[n]['key']) if g['posted']) > cps[n]['n_posted']
    free = lambda grid, n: next((g for g in rows_of(grid, cps[n]['key']) if not g['posted'] and g['cb']), None)
    def load():                                                                                  # only the dates that are still open: a shorter list loads faster
        ds = [cps[n]['src']['od'] for n in range(len(cps)) if out[n] is None] or list(ctx['range'])
        return lp_open_grid(ses, min(ds), max(ds))
    page = (lp_grid(ses.page), ctx['form'], ctx['client'])                                       # the list of step 1 is still open
    first = [n for n, it in enumerate(cps) if not it['n_posted']]
    groups = ([first] if first else []) + [[n] for n, it in enumerate(cps) if it['n_posted']]      # a second CPL on the same date is the risky one: saved on its own, after the others
    errors = saves = 0
    while groups:
        grp = groups.pop(0); sent = []
        try:
            if page is None: page = load()
            grid, form, base = page
            over, btn = dict(base), lp_save_btn(form)
            if btn is None: raise ValueError('the Save button was not found')
            for n in grp:
                if done(grid, n): out[n] = (True, 'saved'); continue
                g = free(grid, n)
                if g is None: out[n] = (False, 'the row is no longer in the CPL Entitlement list'); continue
                over.update(lp_ticks(g)); sent.append(n)
            if not sent: continue
            saves += 1; LP_Q.put(('say', f'Saving {len(sent)} CPL row(s) together (Save {saves}), {out.count(None)} row(s) left ...'))
            page = None
            ok, msg = lp_save_rows(ses, form, btn, over)
            page = load(); errors = 0
            left = []
            for n in sent:
                if done(page[0], n): out[n] = (True, msg)
                elif free(page[0], n) is not None: left.append(n)
                else: out[n] = (ok, lp_why(msg))
            if len(sent) == 1 and left: out[left[0]] = (False, lp_why(msg) if ok is False else 'the row is still open after Save')
            elif left:
                h = (len(left) + 1) // 2; groups[:0] = [x for x in (left[:h], left[h:]) if x]
        except Exception as e:
            page = None; errors += 1; log(f'Leave Posting [CPL Entitlement]: {e}')
            for n in sent: out[n] = (None, str(e))                                              # sent but not checked
            if not sent: groups.insert(0, grp)
            if errors >= 3:                                                                      # the site does not answer: stop trying
                out = [x if x is not None else (False, str(e)) for x in out]; break
    return out


def lp_stage2(ctx):
    """Thread: SAVE the ticked rows on the CPL Entitlement page."""
    n_cp = sum(1 for i in ctx['items'] if i['cp']); each = None
    try:
        each = lp_save_all(ctx); good = sum(1 for o, _ in each if o is not False)
        ok = True if all(o for o, _ in each) else None if good else False
        msg = f'{good} of {n_cp} row(s) went through, {n_cp - good} rejected'
        bad = next((r for o, r in each if o is False), '')
        if bad: msg += f' ({lp_why(bad)})'
    except Exception as e: ok, msg = False, str(e)
    lu_log('cpl', LP_STATE['file'], n_cp, ok, msg); log(f'Leave Posting [CPL Entitlement] "{LP_STATE["file"]}": ' + {True: 'SAVED', False: 'FAILED', None: 'NOT CONFIRMED / PARTLY'}[ok] + f' - {msg}')
    LP_Q.put(('saved', ok, msg, each))


LP_REM = {}                                                                                      # (emp, date) -> the Remarks text that goes to LeaveUplift (for the progress report)


LP_CPLX = {}                                                                                     # (emp, OT date) -> {'ot': OT hours text, 'act': actual hours text, 'off': True = Off Day} read from the CPL Entitlement grid


def lp_mins(t):
    m = re.match(r'^\s*(\d{1,3}):(\d{2})', str(t or ''))
    return int(m[1]) * 60 + int(m[2]) if m else None


def lp_is_offday(g):
    """Off Day = the whole duty is overtime (OT Hours = Actual Hours, within an hour); Extra Duty = a normal shift plus extra hours (OT Hours are clearly less than Actual Hours)."""
    a, o = lp_mins(g.get('hours')), lp_mins(g.get('ot'))
    return a is not None and o is not None and a > 0 and a - o <= 60


def lp_cpl_check(g, was_posted):
    """(True, '') or (False, reason). A date that already has its CPL is refused; a second CPL on the same date only for an Off Day with at least 14:00 duty hours."""
    if not was_posted: return True, ''
    act = lp_mins(g.get('hours'))
    if lp_is_offday(g) and act is not None and act >= 14 * 60: return True, ''
    why = 'CPL already availed against this OT'
    if lp_is_offday(g) and act is not None: why += f' (Off Day duty is {act // 60:02d}:{act % 60:02d} - a second CPL needs 14:00 hours)'
    return False, why


def lp_cpl_text(emp, od):
    """CPL remarks: OT Date, OT Hours, CPL Against Off Day / Extra Duty."""
    x = LP_CPLX.get((norm(emp), od))
    if not x: return f'OT Date: {od:%d-%b-%Y}, CPL Against OT'
    return f'OT Date: {od:%d-%b-%Y}, OT Hours: {x["ot"] or "-"}, CPL Against {"Off Day" if x["off"] else "Extra Duty"}'


def lp_remark(avc):
    rem = str(avc[3] or '').strip() or 'Leave'
    if lp_is_cp(avc[2]):                                                                         # CPL: OT Date, OT Hours and the kind of duty go into the remarks as plain TEXT
        od = lp_date(avc[3])
        rem = lp_cpl_text(avc[0], od) if od else rem
    return rem


def lp_lu_row(avc):
    """AVC_Upload row (Emp ID, Attendance Date, Leave Type, Remarks) -> the 11 LeaveUplift columns.
    The 7 required ones are always filled: EmpIndex (LB report), EmpID, LeaveType (code), FromDate, ToDate, TotalDays, Remarks."""
    d = lp_date(avc[1]); fmt = cfg.get('lu_date_fmt') or '%d-%b-%Y'; uid = (SESSION.get('id') or cfg.get('dc_user') or '').strip()
    if d is None: return None
    if lp_is_cp(avc[2]): c_ = str(cfg.get('lu_cpl_type') or '').strip(); lt = '9' if c_.upper() in ('', 'CPL') else c_          # Decibel wants the leave-type CODE (9 = Compensatory Leave), not the word CPL
    else: code = lp_ltype(avc[2])[0]; lt = code or avc[2]                                      # 1 / 2 / 3 / 5 ... as in the template
    lt = (cfg.get('lu_type_map') or {}).get(str(lt).lower(), lt)
    idx = LP_IDX.get(norm(avc[0]), ''); rem = lp_remark(avc)
    if not idx: return None
    ds = d.strftime('%m/%d/%Y')                                                                 # the Leave Uplifter box takes exactly 7 columns, dates month-first: EmpIndex, EmpID, LeaveType, FromDate, ToDate, TotalDays, Remarks
    return [idx, avc[0], lt, ds, ds, '1', rem]


def lu_dup_rows(left, msg):
    """The row(s) that an 'Already Entered' message names (ID + From Date) -> [(row number, row)]; [] = not that message / row not found."""
    m = re.search(r'already entered.*?\bID\s*:\s*(\d+).*?From Date\s*:\s*(\d{4}-\d{2}-\d{2})', str(msg), re.I | re.S)
    if not m: return []
    return [(i, r) for i, r in left if str(r[1]).strip() == m[1] and lp_date(r[3]) and lp_date(r[3]).isoformat() == m[2]]


def lp_stage3(rows):
    """Thread: post the AVC rows to LeaveUplift (in chunks of cfg 'lu_chunk', default 400 rows, so a big file never runs into the page time-out), then look them up in Decibel (read only, in parallel)."""
    try: chunk = max(50, int(cfg.get('lu_chunk') or 400))
    except (TypeError, ValueError): chunk = 400
    parts, res_parts, failed, echoed = [rows[i:i + chunk] for i in range(0, len(rows), chunk)], [], {}, set()       # failed: row number -> why
    with LU_LOCK:
        ses = DcSession(cfg.get('dc_user', ''), cfg.get('dc_pass', ''))                        # one login for all parts and re-posts
        for pi, part in enumerate(parts):
            tag = f' (part {pi + 1} / {len(parts)})' if len(parts) > 1 else ''
            left = list(enumerate(part, pi * chunk))
            while left:                                                                                # Decibel refuses the WHOLE paste for one 'Already Entered' row: take that row out and post the rest again
                send, echo = [r for _, r in left], []
                try: ok, msg = lu_post(send, manual=True, echo=echo, ses=ses)
                except Exception as e: ok, msg = False, str(e)
                if ok is True: echoed.update(echo)                                                     # Decibel itself listed these rows under 'Successfully Posted..'
                log('Leave Posting [LeaveUplift] rows sent' + tag + ': ' + ' || '.join(' | '.join(map(str, r)) for r in send)[:1500])
                lu_log('leave', LP_STATE['file'] + tag, len(send), ok, msg); log(f'Leave Posting [LeaveUplift] {len(send)} row(s) from "{LP_STATE["file"]}"{tag}: ' + {True: 'POSTED', False: 'FAILED', None: 'NOT CONFIRMED - check the result in Decibel'}[ok] + f' - {msg}')
                dup = lu_dup_rows(left, msg) if ok is False else []
                if not dup:
                    res_parts.append((ok, msg))
                    if ok is False: failed.update({i: f'Posting failed: {msg}'[:300] for i, _ in left})
                    break
                for i, r in dup: failed[i] = f'Already Entered in Decibel ({r[1]}, {lp_date(r[3]):%d-%b-%Y})'
                left = [x for x in left if x not in dup]
    if not res_parts: res_parts = [(False, 'every row is already entered in Decibel')]
    oks = [o for o, _ in res_parts]
    ok = False if all(o is False for o in oks) else True if all(o is True for o in oks) else None
    msg = res_parts[0][1] if len(res_parts) == 1 else f'{len(parts)} parts: ' + ' | '.join(f'{i + 1}: {m}'[:120] for i, (_, m) in enumerate(res_parts))
    LP_Q.put(('posted', ok, msg, failed))
    if ok is False: return
    try:
        ln = lambda t: LP_TYPES.get(str(t).strip(), t)                                                 # code 9 -> 'Compensatory Leave' (name shown in the Decibel Leave Type list)
        keyof = lambda r: (str(r[1]).strip(), lp_date(r[3]))
        confirmed = set() if str(cfg.get('lp_check') or 'echo').lower() == 'full' else echoed       # cfg 'lp_check' = 'full' -> every leave is searched in Decibel as before
        look = [r for i, r in enumerate(rows) if i not in failed and keyof(r) not in confirmed]
        log(f'Leave Posting [Decibel check] {sum(1 for i, r in enumerate(rows) if i not in failed and keyof(r) in confirmed)} row(s) confirmed by the Decibel "Successfully Posted" list, {len(look)} row(s) searched in Decibel')
        t2 = time.time()
        with LD_LOCK: res = ld_run(ld_items([[*r[:2], ln(r[2]), lp_date(r[3]), lp_date(r[4]), *r[5:]] for r in look]), manual=True, workers=lp_workers())
        log(f'Leave Posting [time] Decibel check of {len(look)} row(s): {time.time() - t2:.0f} s')
    except Exception as e: LP_Q.put(('verified', None, str(e))); return
    out = []
    for i, r in enumerate(rows):
        d1 = d2 = lp_date(r[3]) or parse_date(r[3]); found, note = False, ''
        if i in failed: out.append((False, failed[i])); continue                                           # this row was not posted
        if keyof(r) in confirmed: out.append((True, '')); continue                                         # listed by Decibel itself after the Post
        if d1 is None: out.append((False, 'Date is not readable')); continue
        for (emp, lt, _mo), grid, nt in res:
            if emp != r[1] or lt != LP_TYPES.get(str(r[2]).strip(), r[2]): continue
            note = nt or note
            if any(d1 <= d <= d2 for g in grid[1:] for d in ld_dates(' '.join(str(c) for c in g if c))): found = True
        out.append((found, '' if found else (note or 'Leave not found in Decibel after posting')))
    LP_Q.put(('verified', out, ''))


# ---- Verification BEFORE the uplift: the Smart Uploader rules (bookmarklet) run inside the exe on the WH report (daily remarks) + the LB report (joining date + balances)
LP_TYPES = {'1': 'Casual', '2': 'Sick', '3': 'Annual', '5': 'Leave Without Pay', '9': 'Compensatory Leave', '10': 'Paternity Leave', '20': 'Official Visit', '21': 'Social Security Leave', '84': 'Lay Off Leave'}
LP_KIND = {'1': 'CL', '2': 'SL', '3': 'AL'}                                       # only these three are paid leaves with a balance
LP_LEAVEISH = re.compile(r'casual|sick|annual|leave|cpl|compensat|lwp|paternity|official|social|lay\s*off|\bcl\b|\bsl\b|\bal\b', re.I)


def lp_ltype(t):
    """Template leave type (code or name) -> (code, name). Unknown names have code ''."""
    s = str(t or '').strip(); low = s.lower()
    if s.isdigit() and s in LP_TYPES: return s, LP_TYPES[s]
    for rx, c in ((r'^(casual|cl)\b', '1'), (r'^(sick|sl)\b', '2'), (r'^(annual|al|pl|privilege)\b', '3'), (r'^(lwp|leave without pay)', '5'), (r'^(cpl?|compensat)', '9')):
        if re.match(rx, low): return c, LP_TYPES[c]
    return '', s


def lp_fmt_bal(v): return '' if v is None else (str(int(v)) if float(v) == int(v) else f'{v:g}')


def lp_bal_text(info):
    if not info: return 'Not in LB report'
    parts = [f'{k}:{lp_fmt_bal(info.get(k))}' if info.get(k) is not None else f'{k}:?' for k in ('CL', 'SL', 'AL')]
    if info.get('CPL') is not None: parts.append(f'CPL:{lp_fmt_bal(info["CPL"])}')
    return ', '.join(parts)


def _lp_read_table(path, need):
    """First row that holds all the header words in `need` -> (header list, iterator of the rows below it). The reader is closed by the caller's loop end."""
    reader = iter_rows(path); head = None; rows = []
    try:
        for i, r in enumerate(reader):
            if head is None:
                h = [' '.join(str(c if c is not None else '').split()).lower() for c in r]
                if all(any(w in x for x in h) for w in need): head = h
                elif i >= 150: break
            else: rows.append(list(r))
    finally:
        try: reader.close()
        except Exception: pass
    if head is None: raise ValueError('header row not found (' + ', '.join(need) + ')')
    return head, rows


_LP_CACHE, _LP_LOCK = {}, threading.Lock()


def _lp_cached(kind, p, build):
    """The WH / LB report is read and parsed ONCE per downloaded file (same path + time + size) - every next upload uses the parsed data (the WH file is ~30 MB)."""
    try: st = os.stat(p); key = (p, st.st_mtime, st.st_size)
    except OSError: return build()
    with _LP_LOCK:
        c = _LP_CACHE.get(kind)
        if c and c[0] == key: return c[1]
        v = build(); _LP_CACHE[kind] = (key, v); return v


def lp_load_wh():
    p = report_file('WH')
    if not p: raise ValueError('the WH report is not downloaded yet (Sourcing tab -> Work Hour report)')
    return _lp_cached('WH', p, lambda: _lp_load_wh(p))


def _lp_load_wh(p):
    """WH report -> ({(emp, date): remark}, {emp: {'cl': set(dates), 'slcl': set(dates)}}, (first date, last date))."""
    head, rows = _lp_read_table(p, ('emp id', 'attendance date', 'remarks'))
    ci, cd, cr = (next(i for i, x in enumerate(head) if w in x) for w in ('emp id', 'attendance date', 'remarks'))
    wh, hist, lo, hi = {}, {}, None, None
    for r in rows:
        if len(r) <= max(ci, cd, cr): continue
        emp, d = norm(r[ci]), lp_date(r[cd])
        if not emp or d is None: continue
        rem = ' '.join(str(r[cr] if r[cr] is not None else '').split()); wh[(emp, d)] = rem; lo = d if lo is None or d < lo else lo; hi = d if hi is None or d > hi else hi
        low = rem.lower()
        if re.match(r'^(casual|cl)\b', low): hist.setdefault(emp, {'cl': set(), 'slcl': set()})['cl'].add(d); hist[emp]['slcl'].add(d)
        elif re.match(r'^(sick|sl)\b', low): hist.setdefault(emp, {'cl': set(), 'slcl': set()})['slcl'].add(d)
    if not wh: raise ValueError('no data rows in the WH report')
    return wh, hist, (lo, hi)


def lp_merge_head(head, rows):
    """LB report with a 2-row header (row 1: Casual Leave / Sick Leave / Annual Leave, row 2: Allowed / Availed / Ded./Encash / Closing).
    HTML exports do not repeat the group name over its columns (colspan), so without this the leave columns shift (CL = Allowed, SL = CL Availed, AL = CL Ded.).
    -> (full header, data rows). A header without a second row is returned unchanged."""
    if not rows: return head, rows
    sub = [' '.join(str(c if c is not None else '').split()).lower() for c in rows[0]]
    names = ('allowed', 'availed', 'ded', 'encash', 'closing', 'opening', 'balance', 'bal')
    idx = [i for i, x in enumerate(sub) if x and any(x.startswith(n) for n in names)]
    if len(idx) < 3: return head, rows
    rows = rows[1:]
    if idx[0] > 0 and len(sub) >= len(head):                                                     # merged cells (xlsx): same width as the data, group name only over its first column
        out, grp = [], ''
        for i in range(len(sub)):
            h = head[i] if i < len(head) else ''
            if sub[i]: grp = h or grp; out.append((grp + ' ' + sub[i]).strip())
            else: out.append(h)
        return out, rows
    ng = max(1, sum(1 for x in sub if x.startswith('closing') or x.startswith('balance') or x == 'bal'))      # HTML: row 2 holds only the sub columns
    per = len(idx) // ng; groups = head[len(head) - ng:]; fixed = head[:len(head) - ng]
    out = list(fixed)
    for g, gname in enumerate(groups): out += [(gname + ' ' + x).strip() for x in sub[g * per:(g + 1) * per]]
    return out, rows


def lp_load_lb():
    p = report_file('LB')
    if not p: raise ValueError('the LB report is not downloaded yet (Sourcing tab -> Leave Balance report)')
    return _lp_cached('LB', p, lambda: _lp_load_lb(p))


def _lp_load_lb(p):
    """LB report -> {emp: {'join': date, 'CL': n, 'SL': n, 'AL': n, 'CPL': n}} + a note with the columns that were used (so a wrong guess is visible in the log).
    Wide report (one column per leave type) and long report (Leave Type + Balance columns) are both understood."""
    head, rows = _lp_read_table(p, ('emp id',)); head, rows = lp_merge_head(head, rows)
    ci = next(i for i, x in enumerate(head) if x == 'emp id' or 'emp id' in x)
    cx = next((i for i, x in enumerate(head) if x in ('emp index', 'employee index', 'empindex', 'employeeindex')), None)
    cj = next((i for i, x in enumerate(head) if 'join' in x or x in ('doj', 'date of joining')), None)
    num = lambda v: (lp_num(v, None) if str(v if v is not None else '').strip() else None)
    out, used = {}, []
    ct = next((i for i, x in enumerate(head) if x in ('leave type', 'leave', 'leavetype', 'leave name', 'type')), None)
    cb = next((i for i, x in enumerate(head) if 'bal' in x), None)
    if ct is not None and cb is not None:                                                        # long report
        used.append(f'{head[ct]} / {head[cb]}')
        for r in rows:
            if len(r) <= max(ci, ct, cb): continue
            emp = norm(r[ci])
            if not emp: continue
            o = out.setdefault(emp, {'join': None, 'idx': ''})
            if cx is not None and len(r) > cx and not o['idx']: o['idx'] = lu_cell(r[cx])
            if cj is not None and len(r) > cj and o['join'] is None: o['join'] = lp_date(r[cj])
            lt = lp_ltype(r[ct])[0]; k = LP_KIND.get(lt) or ('CPL' if lt == '9' else None)
            if k: o[k] = num(r[cb])
    else:                                                                                        # wide report
        cols = {}
        for k, words in (('CL', ('casual', 'cl')), ('SL', ('sick', 'sl')), ('AL', ('annual', 'al', 'privilege')), ('CPL', ('cpl', 'compensat', 'comp off'))):
            c = [i for i, x in enumerate(head) if any(x == w or x.startswith(w + ' ') or x.endswith(' ' + w) or (len(w) > 3 and w in x) for w in words)]
            b = [i for i in c if 'closing' in head[i]] or [i for i in c if 'bal' in head[i]]
            pick = b[0] if b else (c[0] if len(c) == 1 else (c[-1] if c else None))
            if pick is not None: cols[k] = pick; used.append(f'{k}={head[pick]}')
        for r in rows:
            if len(r) <= ci: continue
            emp = norm(r[ci])
            if not emp: continue
            o = {'join': lp_date(r[cj]) if cj is not None and len(r) > cj else None, 'idx': lu_cell(r[cx]) if cx is not None and len(r) > cx else ''}
            for k, c in cols.items(): o[k] = num(r[c]) if len(r) > c else None
            out[emp] = o
    if cj is not None: used.append(f'join={head[cj]}')
    if cx is not None: used.append(f'index={head[cx]}')
    if not out: raise ValueError('no data rows in the LB report')
    return out, 'LB columns used: ' + (', '.join(used) or 'none recognised')


LP_IDX = {}                                                                    # emp -> EmpIndex (from the LB report), required in the backend row
LP_VINFO = {}                                                                  # (emp, date, leave type) -> (WH remark, balance text) of every row that PASSED the verification


def lp_verify_rows(avc_rows, wh, hist, lb, rng, lberr=''):
    """The Smart Uploader rules. avc_rows = [Emp ID, MM/DD/YYYY, Leave Type, Remarks] -> (ok rows, [{'a', 'wh', 'bal', 'why'}]).
    Order: record -> status (Absent / Fullday Ded. only) -> [CL/SL/AL only] joining month -> first 30 days -> probation (1 paid leave) -> 3 consecutive CL -> balance (running).
    CPL and the other unpaid / special leaves have no balance check here (CPL balance was already created on the CPL Entitlement page)."""
    good, bad, seen, run, cl_run, slcl_run = [], [], set(), {}, {}, {}
    for a in avc_rows:
        emp, d = norm(a[0]), lp_date(a[1]); code, name = lp_ltype(a[2]); kk = LP_KIND.get(code, ''); info = lb.get(emp) if lb else None
        if kk and info is not None and emp not in run: run[emp] = {k: info.get(k) for k in ('CL', 'SL', 'AL')}
        cur = dict(info or {}); cur.update(run.get(emp, {})); remark = wh.get((emp, d)) if d else None

        def rj(why): bad.append({'a': a, 'wh': remark or '', 'bal': lp_bal_text(cur if info else None) if (lb or kk) else '', 'why': why})
        if d is None: rj('Date is not readable'); continue
        if (emp, d) in seen: rj('Duplicate row in the file (same employee + date)'); continue
        seen.add((emp, d))
        today = date.today()
        if d > today:                                                                                 # FUTURE leave (date after today): the WH report has no Absent / Fullday Ded. status for it yet -> record + status checks are skipped, the leave goes to the uplift (an already posted leave is still rejected)
            if remark and LP_LEAVEISH.search(remark): rj(f'Already Posted / Leave ({remark})'); continue
            remark = remark or 'Future date'
        elif d == today and remark is None: remark = 'No record (current date)'                      # CURRENT date and the WH report has no record for it yet -> the leave goes to the uplift
        else:
            if remark is None:
                rj(f'No Record in WH report (WH report covers {rng[0]:%d-%b-%Y} to {rng[1]:%d-%b-%Y})' if d < rng[0] or d > rng[1] else 'No Record in WH report'); continue
            if re.sub(r'[^a-z]', '', remark.lower()) not in ('absent', 'fulldayded'):
                rj(f'Already Posted / Leave ({remark})' if LP_LEAVEISH.search(remark) else f'Not Applicable ({remark})'); continue
        if lberr: rj(f'LB report: {lberr}'); continue
        if info is None: rj('Employee not found in the LB report'); continue
        if not info.get('idx'): rj('EmpIndex not found in the LB report'); continue                           # EmpIndex is a required backend column
        if not kk: LP_IDX[emp] = info['idx']; good.append(a); continue
        jd = info.get('join')
        if jd is None: rj('Joining date not found in the LB report'); continue
        pd = (d - jd).days
        if jd.month == d.month and jd.year == d.year: rj('No Paid Leave in Joining Month'); continue
        if kk in ('CL', 'SL') and pd < 30: rj('No Paid Leave in First 30 Days'); continue
        past = (hist.get(emp, {}).get('slcl', set()) | slcl_run.get(emp, set()))
        if kk in ('CL', 'SL') and pd < 90 and any(jd + timedelta(days=30) <= x < d for x in past): rj('Only 1 Paid Leave in Probation'); continue
        if kk == 'CL':
            cl = hist.get(emp, {}).get('cl', set()) | cl_run.get(emp, set()); one = timedelta(days=1)
            if any(((d + one * x) in cl and (d + one * y) in cl) for x, y in ((-2, -1), (-1, 1), (1, 2))): rj('3 Consecutive CL Not Allowed'); continue
        bal = run[emp].get(kk)
        if bal is None: rj(f'{kk} balance not found in the LB report'); continue
        if bal < 1: rj('Zero Balance'); continue
        run[emp][kk] = bal - 1
        if kk == 'CL': cl_run.setdefault(emp, set()).add(d)
        if kk in ('CL', 'SL'): slcl_run.setdefault(emp, set()).add(d)
        LP_IDX[emp] = info['idx']; good.append(a)
        LP_VINFO[(norm(a[0]), d, code or a[2])] = (remark, lp_bal_text(cur))
    return good, bad


def lp_stage_verify(avc_rows):
    """Thread (read only): WH + LB reports -> Smart Uploader rules -> ('v1', ok rows, rejected rows, note)."""
    try:
        wh, hist, rng = lp_load_wh(); lb, note, lberr = None, '', ''
        try: lb, note = lp_load_lb()                                                                # needed for EmpIndex (every row) + joining date / balances (CL / SL / AL)
        except Exception as e: lberr = str(e)
        good, bad = lp_verify_rows(avc_rows, wh, hist, lb, rng, lberr)
        if note: log(f'Leave Posting [Verification] {note}')
        LP_Q.put(('v1', good, bad, lberr))
    except Exception as e: LP_Q.put(('error', f'Verification could not be done, nothing was posted to LeaveUplift (a CPL balance saved before this is not affected): {e}'))


def lp4_add(emp, d_from, d_to, lt, why, wh='', bal=''): LP4.add([emp, d_from, d_to, lt, wh, bal, why])


def lp4_add_posted(r, why):
    """A row that PASSED the verification but failed afterwards (posting / Decibel check): keep the verification data + the leave NAME in the rejection list."""
    d = lp_date(r[3]); code, name = lp_ltype('9' if str(r[2]).upper() == (cfg.get('lu_cpl_type') or 'CPL').upper() else r[2])
    wh, bal = LP_VINFO.get((norm(r[1]), d, code or r[2]), ('', ''))
    fd = lambda v: (lp_date(v).strftime('%d-%b-%Y') if lp_date(v) else v)
    lp4_add(r[1], fd(r[3]), fd(r[4]), name or r[2], why, wh, bal)


def lp_save_box(box):
    """Rejection file of a box is saved automatically to <Reports folder>\\CPL Balance (like the bookmarklet's Rejected_Leaves.csv download)."""
    try:
        rows = box.file_rows()
        if not rows: return
        d = os.path.join(rep_folder(), 'CPL Balance'); os.makedirs(d, exist_ok=True); fp = os.path.join(d, f'{box.stub}_{datetime.now():%Y%m%d_%H%M%S}.xlsx'); lp_write_table(fp, box.export_cols, rows)
        LP_STATE['out'] = d; lp_out.config(text=lp_out.cget('text') + f'   |   {box.stub} saved ({len(rows)})', cursor='hand2'); log(f'Leave Posting: {box.stub} saved: {fp}')
    except Exception as e: log(f'Leave Posting: {box.stub} could not be saved automatically: {e}')


class LPData:
    """Data only (no widgets): the rows of one result list. The dashboard shows just the STATUS of these lists; the progress reports are built from them."""
    def __init__(self, stub, export_cols):
        self.stub, self.export_cols, self.items, self._n = stub, export_cols, {}, 0

    def clear(self): self.items.clear()

    def add(self, vals, export=None):
        self._n += 1; iid = f'r{self._n}'; self.items[iid] = [False, list(vals), list(export) if export else None]; return iid

    def rows(self): return [list(v[1]) for v in self.items.values()]

    def file_rows(self, ticked_only=False):
        vs = [v for v in self.items.values() if v[0]] if ticked_only else []
        return [(v[2] if v[2] else v[1])[:len(self.export_cols)] for v in (vs or list(self.items.values()))]

    def remove(self, iid): self.items.pop(iid, None)

    def set_status(self, iid, text):
        if iid in self.items: self.items[iid][1][-1] = text


class LPCard(tk.Frame):
    """One status card: title, three numbers, a status line and ONE button (Download Progress Report)."""
    def __init__(self, parent, title, desc, color, labels, btn_text, command, btn2_text=None, command2=None):
        super().__init__(parent, bg=LINE)
        inner = tk.Frame(self, bg='white'); inner.pack(fill='both', expand=True, padx=1, pady=1)
        tk.Frame(inner, bg=color, width=5).pack(side='left', fill='y')
        body = tk.Frame(inner, bg='white'); body.pack(side='left', fill='both', expand=True, padx=16, pady=14)
        tk.Label(body, text=title, font=('Segoe UI', 13, 'bold'), fg=INK, bg='white', anchor='w').pack(fill='x')
        tk.Frame(body, bg='white', height=10).pack(fill='x')                                    # card description is no longer shown
        tiles = tk.Frame(body, bg='white'); tiles.pack(fill='x'); self.vals = []
        for i, (txt, fg) in enumerate(labels):
            tl = tk.Frame(tiles, bg='#f7f9fc', highlightbackground=LINE, highlightthickness=1); tl.grid(row=0, column=i, sticky='nsew', padx=(0 if i == 0 else 8, 0)); tiles.columnconfigure(i, weight=1, uniform='lpt')
            v = tk.Label(tl, text='0', font=('Segoe UI', 22, 'bold'), fg=fg, bg='#f7f9fc'); v.pack(pady=(10, 0))
            tk.Label(tl, text=txt, font=('Segoe UI', 9), fg=MUTED, bg='#f7f9fc').pack(pady=(0, 10)); self.vals.append(v)
        self.state = tk.Label(body, text='Waiting for template', font=('Segoe UI', 10, 'bold'), fg=MUTED, bg='white', anchor='w', justify='left', wraplength=440); self.state.pack(fill='x', pady=(12, 0))
        bf = tk.Frame(body, bg='white'); bf.pack(anchor='e', pady=(12, 0))
        self.btn2 = None
        if btn2_text: self.btn2 = ttk.Button(bf, text=btn2_text, command=command2); self.btn2.pack(side='left', padx=(0, 8)); self.btn2.state(['disabled'])
        self.btn = ttk.Button(bf, text=btn_text, style='Primary.TButton', command=command); self.btn.pack(side='left'); self.btn.state(['disabled'])

    def show(self, nums, text, fg, can_download, can2=False):
        for lb, n in zip(self.vals, nums): lb.config(text=str(n))
        self.state.config(text=text, fg=fg); self.btn.state(['!disabled'] if can_download else ['disabled'])
        if self.btn2 is not None: self.btn2.state(['!disabled'] if can2 else ['disabled'])


lp_in = scroll_tab(tab_dash)
lp_hd = tk.Frame(lp_in, bg=BG); lp_hd.pack(fill='x', padx=14, pady=(12, 0))
tk.Label(lp_hd, text='Leave Posting Dashboard', font=('Segoe UI', 14, 'bold'), fg=INK, bg=BG).pack(side='left')
lp_bar = tk.Frame(lp_in, bg=BG); lp_bar.pack(fill='x', padx=14, pady=(10, 4))
lp_status = tk.Label(lp_in, text='Step 1: Download Template, fill it, then Choose File.', font=('Segoe UI', 9), fg=MUTED, bg=BG, anchor='w', justify='left', wraplength=1000)
lp_file = tk.Label(lp_bar, text='No file chosen', font=('Segoe UI', 9), fg=MUTED, bg=BG)


def lp_say(text, fg=MUTED): log(f'Leave Posting: {text}')                                      # progress / result messages go to the log only, not on the dashboard


def lp_reports_ready():
    """(True, []) only while BOTH the Work Hour and the Leave Balance report show 'Updated' on the Status Board; else (False, [names that are not ready])."""
    bad = []
    for k, n in BOARD_ROWS:
        try: ok = status_row(k)[3] == 'Updated'
        except Exception: ok = False
        if not ok: bad.append(n)
    return not bad, bad


def lp_gate_ok():
    """Silent: the buttons are disabled while the reports are not Updated (no message, no red text); this is only a second guard."""
    return lp_reports_ready()[0]


def lp_template():
    if not lp_gate_ok(): return
    d = dl_folder()                                                                                 # asked once on this PC, then always the same folder
    if not d: return
    path = os.path.join(d, f'Leave Posting Template_{datetime.now():%Y%m%d_%H%M%S}.xlsx')
    try: os.makedirs(d, exist_ok=True); lp_write_template(path)
    except Exception as e: messagebox.showerror('Download Template', f'The template could not be saved:\n{e}', parent=root); return
    LP_STATE['out'] = d; lp_say(f'Template saved: {path}', GREEN)
    try: os.startfile(path)
    except Exception: pass


def lp_export_grid():
    """Export to Excel: the CPL Entitlement grid of the last run (text box values incl. the CPL balance fix), like CP_Balance_Table.xls of the bookmarklet."""
    ctx = LP_STATE.get('ctx'); t = lp_grid_table(ctx['page'], ctx['over']) if ctx else None
    if not t or not t[1]: messagebox.showinfo('Export to Excel', 'Table not found - please choose the template file first (the table appears after GET).', parent=root); return
    d = dl_folder()
    if not d: return
    path = os.path.join(d, f'CP_Balance_Table_{datetime.now():%Y%m%d_%H%M%S}.xlsx')
    head = t[0] or [f'Col {i + 1}' for i in range(max(len(r) for r in t[1]))]
    try: lp_write_table(path, head, t[1])
    except Exception as e: messagebox.showerror('Export to Excel', f'The file could not be saved:\n{e}', parent=root); return
    lp_say(f'Table exported ({len(t[1])} rows): {path}', GREEN)


def lp_autosave():
    """Like the bookmarklet's automatic downloads: AVC_Upload + CP_Balance_Rejection are saved to <Reports folder>\\CPL Balance (only the files that have rows)."""
    try:
        d = os.path.join(rep_folder(), 'CPL Balance'); os.makedirs(d, exist_ok=True); st = f'{datetime.now():%Y%m%d_%H%M%S}'; done = []
        for box in (LP1, LP2):
            rows = box.file_rows()
            if rows: fp = os.path.join(d, f'{box.stub}_{st}.xlsx'); lp_write_table(fp, box.export_cols, rows); done.append(f'{box.stub} ({len(rows)})')
        LP_STATE['out'] = d
        txt = ('Files saved: ' + ', '.join(done) + (' - no rejections, rejection file not created' if not LP2.items else '') if done else 'No rows - no file was created') + f'  \u2192  {d}  (click to open)'
        lp_out.config(text=txt, fg=GREEN if done else MUTED, cursor='hand2'); log(f'Leave Posting [CPL Balance] {txt}')
    except Exception as e: lp_out.config(text=f'The files could not be saved automatically: {e}', fg=ERROR_RED, cursor='')


def lp_open_out(_e=None):
    if LP_STATE.get('out'):
        try: os.startfile(LP_STATE['out'])
        except Exception: pass


lp_tpl_btn = ttk.Button(lp_bar, text='Download Template', command=lp_template); lp_tpl_btn.pack(side='left')
lp_xl_btn = ttk.Button(lp_bar, text='Export to Excel', command=lp_export_grid); lp_xl_btn.state(['disabled'])                # not packed = not shown
ttk.Button(lp_bar, text='\u21bb Refresh', command=lambda: lp_refresh()).pack(side='left', padx=(10, 0))
lp_cpl_v, lp_upl_v = tk.BooleanVar(value=True), tk.BooleanVar(value=True)                              # which parts of the process run for the next template
ttk.Checkbutton(lp_bar, text='CPL Balance', variable=lp_cpl_v, style='Card.TCheckbutton').pack(side='left', padx=(18, 0))
lp_cpl_login_v = tk.StringVar(value='Self')                                                           # CPL balance login: Self = who signed in, Admin = the saved Admin ID. Leave Posting always uses the User ID that signed in.
tk.Label(lp_bar, text='CPL login:', font=('Segoe UI', 9), fg=MUTED, bg=BG).pack(side='left', padx=(10, 3))
ttk.Combobox(lp_bar, textvariable=lp_cpl_login_v, values=('Self', 'Admin'), state='readonly', width=7).pack(side='left')


def _cpl_x(b, enc):
    import base64
    k = hashlib.sha256(b'LeaveUploader-CPL-admin').digest()
    if enc: return base64.b64encode(bytes(c ^ k[i % 32] for i, c in enumerate(b.encode('utf-8')))).decode('ascii')
    return bytes(c ^ k[i % 32] for i, c in enumerate(base64.b64decode(b))).decode('utf-8')


def cpl_admin_get():
    """The Admin Decibel ID / Password for CPL Balance, kept in the SHARED user file -> every PC has the same one. Returns (id, pw) or ('', '')."""
    try:
        a = (users_read().get('settings') or {}).get('cpl_admin') or {}
        if a.get('id') and a.get('pw'): return a['id'], _cpl_x(a['pw'], False)
    except Exception as e: log(f'CPL Admin ID could not be read from the shared folder: {e}')
    return '', ''


def cpl_admin_set(uid, pw, by):
    def fn(d): d.setdefault('settings', {})['cpl_admin'] = {'id': uid, 'pw': _cpl_x(pw, True), 'set_by': by, 'set_on': _now()}
    users_update(fn)


def lp_cpl_who():
    """(User ID, Password) used ONLY for the CPL Entitlement (CPL Balance) page."""
    if lp_cpl_login_v.get() == 'Admin':
        return cpl_admin_get()                                                                  # set once by the Admin, the same on every PC
    return (cfg.get('dc_user', ''), cfg.get('dc_pass', ''))


def lp_admin_id_dialog():
    """Change the Admin Decibel User ID / Password that the 'Admin' option of CPL login uses (needs the protection password)."""
    if not SESSION.get('admin'): messagebox.showinfo('Admin ID', 'Only the Admin can change the Admin ID. It is saved in the shared folder, so every PC uses it.', parent=root); return
    if not ask_password('Enter the password to open the Admin ID'): return
    a = dict(zip(('id', 'pw'), cpl_admin_get()))
    win = tk.Toplevel(root); win.title('Admin ID (CPL Balance)'); win.configure(bg='white'); win.resizable(False, False); win.transient(root)
    u_v, p_v, sh = tk.StringVar(value=a.get('id', '')), tk.StringVar(value=a.get('pw', '')), tk.BooleanVar(value=False)
    tk.Label(win, text='Decibel User ID and Password of the Admin.\nSaved in the shared folder: every PC uses it when\n\"CPL login\" is set to Admin.', bg='white', fg=MUTED, font=('Segoe UI', 9), justify='left').grid(row=0, column=0, columnspan=2, padx=16, pady=(14, 8), sticky='w')
    tk.Label(win, text='Admin User ID', bg='white', font=('Segoe UI', 9)).grid(row=1, column=0, padx=(16, 6), pady=4, sticky='w'); ttk.Entry(win, textvariable=u_v, width=24).grid(row=1, column=1, padx=(0, 16), pady=4)
    tk.Label(win, text='Password', bg='white', font=('Segoe UI', 9)).grid(row=2, column=0, padx=(16, 6), pady=4, sticky='w'); pe = ttk.Entry(win, textvariable=p_v, width=24, show='*'); pe.grid(row=2, column=1, padx=(0, 16), pady=4)
    tk.Checkbutton(win, text='Show', variable=sh, bg='white', bd=0, highlightthickness=0, command=lambda: pe.config(show='' if sh.get() else '*')).grid(row=3, column=1, sticky='w')

    def ok():
        if not u_v.get().strip() or not p_v.get().strip(): messagebox.showwarning('Admin ID', 'Enter both the User ID and the Password.', parent=win); return
        try: cpl_admin_set(uid_norm(u_v.get().strip()), p_v.get().strip(), SESSION.get('id', ''))
        except Exception as e: messagebox.showerror('Admin ID', f'Could not save in the shared folder: {e}', parent=win); return
        log(f'CPL Balance Admin ID changed to {uid_norm(u_v.get().strip())} by {SESSION.get("id", "")} (saved in the shared folder, valid on every PC)'); win.destroy()
    bf = tk.Frame(win, bg='white'); bf.grid(row=4, column=0, columnspan=2, pady=(10, 14))
    ttk.Button(bf, text='Save', style='Primary.TButton', command=ok).pack(side='left', padx=4); ttk.Button(bf, text='Cancel', command=win.destroy).pack(side='left', padx=4)
    _center(win, root); win.grab_set(); win.focus_force()


ttk.Button(lp_bar, text='Admin ID', command=lp_admin_id_dialog).pack(side='left', padx=(6, 0))
ttk.Checkbutton(lp_bar, text='Leave Posting', variable=lp_upl_v, style='Card.TCheckbutton').pack(side='left', padx=(10, 0))
lp_choose_btn = ttk.Button(lp_bar, text='Choose File', style='Primary.TButton', command=lambda: lp_choose()); lp_choose_btn.pack(side='right'); lp_file.pack(side='right', padx=(0, 10))
lp_gate = {'ok': None}
lp_out = tk.Label(lp_in, text='', font=('Segoe UI', 9), fg=MUTED, bg=BG, anchor='w', justify='left', wraplength=1000); lp_out.bind('<Button-1>', lp_open_out)
tk.Frame(lp_in, bg=LINE, height=1).pack(fill='x', padx=14, pady=(2, 6))
lp_grid_f = tk.Frame(lp_in, bg=BG); lp_grid_f.pack(fill='both', expand=True, padx=8, pady=(0, 12))
for _i in (0, 1): lp_grid_f.columnconfigure(_i, weight=1, uniform='lp')
LP1 = LPData('AVC_Upload', ['Emp ID', 'Attendance Date', 'Leave Type', 'Remarks'])                                    # CPL rows: Employee ID, From, To, Days, Status
LP2 = LPData('CP_Balance_Rejection', ['Emp ID', 'Leave Type', 'Leave Date', 'OT Date/Remarks', 'Rejection Reason'])      # CPL rejections: Employee ID, From, To, Days, Reason
LP3 = LPData('Leave_Uplifter', ['Emp ID', 'From Date', 'To Date', 'Leave Type', 'Status'])                              # leaves posted: Emp ID, From, To, Leave Type, Status
LP4 = LPData('Leave_Uplifter_Rejections', ['Emp ID', 'From Date', 'To Date', 'Leave Type', 'Workhour Remarks', 'Leave Balance', 'Reason'])
LP_CPL_ST = {'Selected': 'Processing', 'Saved': 'CPL Balance Open', 'Not confirmed': 'CPL Balance Open (not confirmed)', 'Not saved': 'Not saved'}
LP_LV_ST = {'Uplifted': 'Leave Posted', 'Posting ...': 'Processing', 'Awaiting verification': 'Processing'}


LP_SHORT = (('overtime already paid', 'Overtime Already Paid'), ('already availed', 'CPL Already Availed'), ('already entered', 'Already Entered'), ('posting failed', 'Posting Failed'), ('save failed', 'Save Failed'), ('already posted', 'Already Posted'),
            ('no record in wh', 'No WH Record'), ('not applicable', 'Not Applicable'), ('duplicate', 'Duplicate'), ('ot date missing', 'OT Date Missing'),
            ('overtime not found', 'Overtime Not Found'), ('cpl balance not opened', 'CPL Balance Not Opened'), ('not confirmed', 'CPL Balance Open'),
            ('date is not readable', 'Invalid Date'), ('lb report:', 'LB Report Error'), ('not found in the lb report', 'Not in LB Report'),
            ('empindex', 'EmpIndex Missing'), ('joining date', 'Joining Date Missing'), ('joining month', 'Joining Month'), ('first 30 days', 'First 30 Days'),
            ('probation', 'Probation'), ('consecutive', '3 Consecutive CL'), ('zero balance', 'Zero Balance'), ('balance not found', 'Balance Not Found'),
            ('not found in decibel', 'Not Found in Decibel'), ('check manually', 'Check Manually'))


def lp_short(t):
    """Progress report: the long reasons / messages become short statuses."""
    low = str(t or '').lower()
    for k, v in LP_SHORT:
        if k in low: return v
    return str(t or '')[:30]


def lp_cpl_report():
    """Progress report of CPL Balance: every CPL row of the template with a SHORT status."""
    out = [v[:4] + [lp_short(LP_CPL_ST.get(v[-1], v[-1]))] for v in LP1.rows() if v[-1] != 'Other leave']
    return out + [v[:4] + [lp_short(v[4])] for v in LP2.rows()]


def lp_leave_report():
    """Progress report of Leave Posting: posted + rejected leaves, SHORT status + the Remarks that were sent to LeaveUplift."""
    rem = lambda v: LP_REM.get((norm(v[0]), lp_date(v[1])), '')
    out = [v[:4] + [lp_short(LP_LV_ST.get(v[4], v[4])), rem(v), '', ''] for v in LP3.rows()]
    out += [v[:4] + [lp_short(v[6]), rem(v), v[4], v[5]] for v in LP4.rows()]
    have = {(norm(v[0]), v[1]) for v in LP4.rows() if str(v[3]) == 'Compensatory Leave' and 'cpl balance not opened' in str(v[6]).lower()}          # these are in the list above already
    for v, f in zip(LP2.rows(), (x[2] for x in LP2.items.values())):                                  # CPL rejections of the CPL Balance step (OT not found / already posted / save failed ...): f = [Emp ID, Leave Type, Leave Date, OT Date, Reason]
        ok_f = bool(f) and len(f) > 4
        ld = lp_date(f[2]) if ok_f else None; ld_s = ld.strftime('%d-%b-%Y') if ld else v[1]
        if (norm(v[0]), ld_s) in have: continue
        od = lp_date(f[3]) if ok_f else None
        out.append([v[0], ld_s, ld_s, 'Compensatory Leave', lp_short(v[4]), lp_cpl_text(v[0], od) if od else '', '', ''])
    return out


def lp_reject_report():
    """ONLY the rejected rows of the provided file, from both steps (CPL Balance + Leave Posting): who, which leave, where it stopped and why (short + full reason)."""
    rem = lambda v: LP_REM.get((norm(v[0]), lp_date(v[1])), '')
    out, have = [], set()
    for v in LP4.rows():                                                                           # [Emp ID, From, To, Leave Type, Workhour Remarks, Leave Balance, Reason]
        cpl = 'cpl balance not opened' in str(v[6]).lower()
        if cpl and str(v[3]) == 'Compensatory Leave': have.add((norm(v[0]), v[1]))
        out.append([v[0], v[3], v[1], v[2], 'CPL Balance' if cpl else 'Leave Posting', lp_short(v[6]), v[6], rem(v), v[4], v[5]])
    for v, f in zip(LP2.rows(), (x[2] for x in LP2.items.values())):                              # f = [Emp ID, Leave Type, Leave Date, OT Date, Reason]
        ok_f = bool(f) and len(f) > 4
        ld = lp_date(f[2]) if ok_f else None; ld_s = ld.strftime('%d-%b-%Y') if ld else v[1]
        if (norm(v[0]), ld_s) in have: continue
        od = lp_date(f[3]) if ok_f else None
        out.append([v[0], 'Compensatory Leave', ld_s, ld_s, 'CPL Balance', lp_short(v[4]), v[4], lp_cpl_text(v[0], od) if od else (f[3] if ok_f else ''), '', ''])
    return out


def lp_download_report(kind):
    if kind == 'cpl': head, rows, stub = ['Employee ID', 'From Date', 'To Date', 'Days', 'Status'], lp_cpl_report(), 'CPL_Balance_Progress_Report'
    elif kind == 'reject': head, rows, stub = ['Emp ID', 'Leave Type', 'From Date', 'To Date', 'Rejected At', 'Rejection', 'Full Reason', 'Remarks', 'Workhour Remarks', 'Leave Balance'], lp_reject_report(), 'Leave_Posting_Rejection_Report'
    else: head, rows, stub = ['Emp ID', 'From Date', 'To Date', 'Leave Type', 'Status', 'Remarks', 'Workhour Remarks', 'Leave Balance'], lp_leave_report(), 'Leave_Posting_Progress_Report'
    if not rows: messagebox.showinfo('Progress Report', 'There are no rejected rows.' if kind == 'reject' else 'No data yet - choose the template file first.', parent=root); return
    d = dl_folder()
    if not d: return
    path = os.path.join(d, f'{stub}_{datetime.now():%Y%m%d_%H%M%S}.xlsx')
    try: lp_write_table(path, head, rows)
    except Exception as e: messagebox.showerror('Progress Report', f'The file could not be saved:\n{e}', parent=root); return
    messagebox.showinfo('Progress Report', f'{len(rows)} row(s) saved:\n{path}', parent=root)


LPC1 = LPCard(lp_grid_f, 'CPL Balance', 'Status of the CPL rows of the uploaded template. The CPL data is in the progress report only.', GREEN,
              [('Uploaded', INK), ('CPL Balance Open', GREEN), ('Rejected', ERROR_RED)], 'Download CPL Balance Progress Report', lambda: lp_download_report('cpl'))
LPC2 = LPCard(lp_grid_f, 'Leave Posting', 'Status of the leaves (other leaves + CPL leaves whose balance was opened). The leave data is in the progress report only.', PRIMARY,
              [('Uploaded', INK), ('Posted', GREEN), ('Rejected', ERROR_RED)], 'Download Leave Posting Progress Report', lambda: lp_download_report('leave'), 'Download Rejection Report', lambda: lp_download_report('reject'))
for _c, _col in ((LPC1, 0), (LPC2, 1)): _c.grid(row=0, column=_col, sticky='nsew', padx=6, pady=6)


def lp_update_cards():
    mode, busy, has_file = LP_STATE.get('mode', ''), LP_STATE['busy'], bool(LP_STATE.get('file'))
    cpl = [v for v in LP1.rows() if v[-1] != 'Other leave']; rej = LP2.rows()
    opened = sum(1 for v in cpl if v[-1] in ('Saved', 'Not confirmed')); total = len(cpl) + len(rej)
    if not has_file: txt, fg = 'Waiting for template', MUTED
    elif mode == 'Leave Uplift': txt, fg = (f'CPL Balance not opened - {len(rej)} CPL row(s) rejected', ERROR_RED) if rej else ('CPL Balance was not ticked for this file', MUTED)
    elif busy and (not total or any(v[-1] == 'Selected' for v in cpl)): txt, fg = 'Processing ...', PRIMARY
    elif not total: txt, fg = 'No CPL data in the template', MUTED
    else: txt, fg = f'{opened} CPL balance open successfully, {len(rej)} rejected', GREEN if not rej else INK
    LPC1.show((total, opened, len(rej)), txt, fg, bool(total))
    ok, bad = LP3.rows(), LP4.rows()
    posted, manual = sum(1 for v in ok if v[-1] == 'Uplifted'), sum(1 for v in ok if v[-1] == 'Posted - check manually')
    n_all = max(LP_STATE.get('lv_total', 0), len(ok) + len(bad))
    if not has_file: txt, fg = 'Waiting for template', MUTED
    elif mode == 'CPL Balance': txt, fg = 'Leave Posting was not ticked for this file', MUTED
    elif busy: txt, fg = 'Processing ...', PRIMARY
    elif not n_all: txt, fg = 'No leaves to post', MUTED
    else: txt, fg = f'{posted} leave(s) posted, {len(bad)} rejected' + (f', {manual} to check manually in Decibel' if manual else ''), GREEN if not bad else INK
    LPC2.show((n_all, posted, len(bad)), txt, fg, bool(ok or bad), bool(bad or rej))


def lp_refresh():
    """Refresh the dashboard page: all four boxes, the file name, the status line and the saved-files line go back to the start (not while a file is being processed)."""
    if LP_STATE['busy']: messagebox.showinfo('Leave Posting', 'A file is still being processed - please wait until it is finished, then refresh.', parent=root); return
    for b in (LP1, LP2, LP3, LP4): b.clear()
    LP_REM.clear(); LP_CPLX.clear()
    LP_STATE.update(file='', ctx=None, jobs=[], out='', mode='', lv_total=0); lp_xl_btn.state(['disabled']); lp_out.config(text='', cursor=''); lp_file.config(text='No file chosen', fg=MUTED)
    lp_update_cards(); lp_say('Page refreshed. Step 1: Download Template, fill it, then Choose File.')


def lp_choose():
    if not lp_gate_ok(): return
    if LP_STATE['busy']: messagebox.showinfo('Leave Posting', 'The last file is still being processed - please wait.', parent=root); return
    path = filedialog.askopenfilename(parent=root, title='Choose the filled template', filetypes=[('Excel', '*.xlsx *.xls *.xlsm'), ('Excel / CSV', '*.xlsx *.xls *.xlsm *.csv'), ('All files', '*.*')])
    if not path: return
    cpl_on, upl_on = lp_cpl_v.get(), lp_upl_v.get()
    if not cpl_on and not upl_on: messagebox.showinfo('Leave Posting', 'Tick at least one of CPL Balance / Leave Posting.', parent=root); return
    for b in (LP1, LP2, LP3, LP4): b.clear()
    LP_REM.clear(); LP_CPLX.clear()
    LP_STATE.update(busy=True, file=os.path.basename(path), ctx=None, jobs=[], lv_total=0); lp_xl_btn.state(['disabled']); lp_out.config(text='', cursor=''); lp_file.config(text=LP_STATE['file'], fg=INK); LP_STATE['mode'] = ('CPL Balance + Leave Uplift' if cpl_on and upl_on else 'CPL Balance' if cpl_on else 'Leave Uplift')
    LP_STATE['cpl_who'], LP_STATE['cpl_as'] = lp_cpl_who(), lp_cpl_login_v.get()
    if cpl_on: lp_say('Logging in to Decibel and reading the CPL Entitlement list ...'); threading.Thread(target=lp_stage1, args=(path, upl_on), daemon=True).start()
    else: lp_say('Leave Uplift only: reading the file ...'); threading.Thread(target=lp_stage_uplift, args=(path,), daemon=True).start()


def lp_start_uplift(avc_rows):
    """Main thread: every row that survived the CPL step is verified FIRST (WH report remarks + LB report balances / joining date). Only the OK rows are posted."""
    LP_STATE['jobs'] = []; LP_STATE['lv_total'] = len(avc_rows)
    for a in avc_rows:
        d_ = lp_date(a[1])
        if d_: LP_REM[(norm(a[0]), d_)] = lp_remark(a)
    if not avc_rows: LP_STATE['busy'] = False; lp_say('Done - nothing to post to the Leave Uplifter.', INK); return
    lp_say(f'Verifying {len(avc_rows)} row(s) with the Work Hour and Leave Balance reports ...'); threading.Thread(target=lp_stage_verify, args=(list(avc_rows),), daemon=True).start()


def lp_post_rows(avc_rows):
    """Main thread: the verified AVC rows -> Leave Uplifter box -> thread that posts + verifies in Decibel."""
    rows, LP_STATE['jobs'] = [], []
    for a in avc_rows:
        r = lp_lu_row(a)
        if r is None: lp4_add(a[0], a[1], a[1], a[2], 'Date is not readable or EmpIndex missing'); continue
        rows.append(r); LP_STATE['jobs'].append({'r': r, 'i3': LP3.add([r[1], lp_date(r[3]).strftime('%d-%b-%Y'), lp_date(r[4]).strftime('%d-%b-%Y'), 'CPL' if r[2] == '9' else r[2], 'Posting ...'])})
    if not rows: LP_STATE['busy'] = False; lp_say('Done - nothing to post to the Leave Uplifter.', INK); return
    lp_say(f'Posting {len(rows)} verified row(s) to the Leave Uplifter ...'); threading.Thread(target=lp_stage3, args=(rows,), daemon=True).start()


def lp_handle(m):
    kind = m[0]
    if kind == 'error':
        LP_STATE['busy'] = False; lp_say(f'Could not continue: {m[1]}', ERROR_RED); messagebox.showerror('Leave Posting', f'Could not continue:\n{m[1]}', parent=root)
    elif kind == 'say': lp_say(m[1], INK)
    elif kind == 'a1':
        ctx = m[1]; LP_STATE['ctx'] = ctx
        for it in ctx['items']: it['i1'] = LP1.add(it['show'] + [it['status']], it['avc'])
        for r in ctx['rej']: LP2.add(r['show'], r['file'])
        lp_xl_btn.state(['!disabled'])
        n_cp = sum(1 for i in ctx['items'] if i['cp']); n_ot = len(ctx['items']) - n_cp
        lp_say(f'{n_cp} CP row(s) selected, {len(ctx["rej"])} rejected, {n_ot} other leave row(s).' + (f'  CPL balance set to 1 for {ctx["fixed"]} row(s).' if ctx['fixed'] else ''), INK)
        if not ctx['items']: LP_STATE['busy'] = False; lp_autosave(); return
        t = f'File: {LP_STATE["file"]}\n' + (f'CPL Entitlement list: {ctx["range"][0]:%d-%b-%Y} to {ctx["range"][1]:%d-%b-%Y}\n\n' if ctx['range'] else 'No CPL data in the file - the CPL Entitlement page is skipped, the other leaves go straight to the verification.\n\n')
        t += (f'Step 1 - {n_cp} CP row(s) will be ticked and SAVED on the CPL Entitlement page (button: {ctx["btn"].get("v") or ctx["btn"].get("x") or ctx["btn"]["n"]}).\n' if n_cp else '')
        t += (f'Step 2 - {len(ctx["items"])} row(s) (AVC_Upload) will be posted to LeaveUplift and verified in Decibel.\n' if ctx['upl'] else 'Leave Uplift is not ticked - nothing will be posted to LeaveUplift.\n')
        t += f'{len(ctx["rej"])} row(s) are rejected and will not be posted.\n\nContinue?'
        if ctx['upl'] or lu_auto_v.get() or messagebox.askyesno('Leave Posting', t, parent=root):          # CPL Balance + Leave Uplift both ticked -> moves on automatically
            if n_cp: lp_say(f'Saving {n_cp} row(s) on the CPL Entitlement page ...'); threading.Thread(target=lp_stage2, args=(ctx,), daemon=True).start()
            else: lp_autosave(); lp_start_uplift([i['avc'] for i in ctx['items']])
        else:
            for it in ctx['items']: LP1.set_status(it['i1'], 'Not saved')
            LP_STATE['busy'] = False; lp_say('Cancelled - nothing was saved or posted.')
    elif kind == 'saved':
        _, ok, msg, each = m; ctx = LP_STATE['ctx']; keep = []; res = iter(each or [])
        for it in ctx['items']:
            r_ok, r_msg = next(res, (ok, msg)) if it['cp'] else (True, '')
            if it['cp'] and r_ok is False:
                why = f'Save failed: {lp_why(r_msg)}'[:200]; r = it['src']; LP1.remove(it['i1']); LP2.add(it['show'][:3] + ['0', why], [r['id'], r['type'], r['leave'], r['ot'], why])
            else:
                if it['cp']: LP1.set_status(it['i1'], 'Saved' if r_ok else 'Not confirmed')
                keep.append(it['avc'])
        if ok is False: lp_say(f'The CPL Entitlement page did not save: {msg}', ERROR_RED)
        elif each: lp_say(f'CPL save: {msg}', INK)
        if not ctx['upl']:                                                                          # CPL Balance only: the process ends after the save
            LP_STATE['busy'] = False; lp_autosave()
            if each and ok is not False: lp_say(f'Done: CPL save {msg}. Leave Uplift was not ticked.', GREEN if ok else INK)
            elif ok is not False: lp_say(f'Done: CPL balance {"saved" if ok else "sent (not confirmed)"} for {len(keep)} row(s). Leave Uplift was not ticked.', GREEN if ok else INK)
            return
        lp_autosave(); lp_start_uplift(keep)
    elif kind == 'u1':                                                                              # Leave Uplift only
        allr = m[1]; LP_STATE['ctx'] = None
        cpl = [a for a in allr if lp_is_cp(a[2])]; avc = [a for a in allr if not lp_is_cp(a[2])]
        for a in cpl:                                                                               # CPL needs BOTH boxes ticked (balance is created first, then the leave) -> rejected right away
            d = lp_date(a[1]); f = d.strftime('%d-%b-%Y') if d else a[1]
            lp4_add(a[0], f, f, 'Compensatory Leave', 'CPL Balance not opened')
            LP2.add([a[0], f, f, '0', 'CPL Balance not opened'], [a[0], a[2], a[1], a[3], 'CPL Balance not opened'])          # also shown in the CPL Balance box + its progress report
        if cpl: lp_save_box(LP4); lp_save_box(LP2)
        if not avc:
            LP_STATE['busy'] = False; lp_say(f'Done - {len(cpl)} CPL row(s) rejected (CPL Balance not opened), no other leave to post.', ERROR_RED); return
        lp_start_uplift(avc)                                                                        # CPL Balance unticked: the data goes straight to Leave Posting, no question
    elif kind == 'v1':                                                                              # verification finished
        _, good, bad, lberr = m
        for x in bad:
            a = x['a']; d = lp_date(a[1]); f = d.strftime('%d-%b-%Y') if d else a[1]; lp4_add(a[0], f, f, lp_ltype(a[2])[1] or a[2], x['why'], x['wh'], x['bal'])
        if bad: lp_save_box(LP4)
        lp_say(f'Verification done: {len(good)} OK (going to the Leave Uplifter), {len(bad)} rejected.' + (f'  LB report problem: {lberr}' if lberr else ''), INK if not lberr else ERROR_RED)
        if not good: LP_STATE['busy'] = False; return
        lp_post_rows(good)
    elif kind == 'posted':
        _, ok, msg, failed = m
        if ok is False:
            for i, j in enumerate(LP_STATE['jobs']): LP3.remove(j['i3']); lp4_add_posted(j['r'], failed.get(i, f'Posting failed: {msg}'[:300]))
            LP_STATE['jobs'] = []; LP_STATE['busy'] = False; lp_say(f'Leave Uplifter posting failed: {msg}', ERROR_RED); return
        for j in LP_STATE['jobs']: LP3.set_status(j['i3'], 'Awaiting verification')
        lp_say('Posted. Verifying the leaves in Decibel ...')
    elif kind == 'verified':
        _, out, err = m; LP_STATE['busy'] = False
        if out is None:
            for j in LP_STATE['jobs']: LP3.set_status(j['i3'], 'Verification failed')
            lp_say(f'Verification could not be done: {err}', ERROR_RED); return
        good = bad = 0
        for j, (found, why) in zip(LP_STATE['jobs'], out):
            if found: LP3.set_status(j['i3'], 'Uplifted'); good += 1
            elif 'leave type' in why.lower() and 'list' in why.lower(): LP3.set_status(j['i3'], 'Posted - check manually')          # this leave type name is not in the lookup list: cannot be verified, not a rejection
            else: LP3.remove(j['i3']); lp4_add_posted(j['r'], why); bad += 1
        lp_say(f'Done: {good} uplifted, {bad} rejected in verification.', GREEN if not bad else INK)


def lp_gate_refresh():
    """Download Template + Choose File stay disabled until the WH and LB reports are both 'Updated'; when they become ready the parsed data is prepared in the background (faster first upload)."""
    ok, bad = lp_reports_ready()
    if ok == lp_gate['ok']: return
    lp_gate['ok'] = ok
    for b in (lp_tpl_btn, lp_choose_btn): b.state(['!disabled'] if ok else ['disabled'])
    if ok:
        def pre():
            for f in (lp_load_wh, lp_load_lb):
                try: f()
                except Exception: pass
        threading.Thread(target=pre, daemon=True).start()


def lp_poll():
    try:
        while True: lp_handle(LP_Q.get_nowait())
    except queue.Empty: pass
    except Exception as e: LP_STATE['busy'] = False; log(f'Leave Posting Dashboard: {e}')
    try: lp_update_cards()
    except Exception: pass
    try: lp_activity_watch()
    except Exception as e: log(f'Activity: {e}')
    try: lp_gate_refresh()
    except Exception: pass
    root.after(400, lp_poll)


root.after(800, lp_poll)


# ================================================================ Activity records (shared) + dashboard search + Leave Status Report e-mail
# Every finished run of the dashboard writes its results (who did it, which employee, which dates, posted / rejected) into activity.jsonl of the shared data folder.
ACT_CATS = ('Posted Leave', 'Rejected Leave', 'Overtime Balance Entitlement', 'Overtime Balance Rejection')
ACT_HEAD = ['Date / Time', 'User ID', 'Category', 'Emp ID', 'From Date', 'To Date', 'Leave Type', 'Status', 'Reason']
ACT_STATE = {'busy': False}


def act_file(): return os.path.join(shared_dir(), 'activity.jsonl')


def _act_marker(): return os.path.join(shared_dir(), '.act_sealed')


def _act_marker(): return os.path.join(shared_dir(), '.act_sealed')


def act_write(recs):
    if not recs: return
    p = act_file()
    if _crypto_on():
        if not CRY['dk']: raise NeedSignIn('Sign in first.')
        lines = ''.join(json.dumps(dict(zip(('n', 'c'), _enc(CRY['dk'], json.dumps(r, ensure_ascii=False).encode('utf-8'))))) + '\n' for r in recs)
        with _FLock(p):
            with open(p, 'a', encoding='utf-8') as f: f.write(lines)
        return
    with _FLock(p):
        if not os.path.exists(_act_marker()):                                          # first sealed write: the older records are signed once, so nothing of the history is lost
            old = []
            try:
                with open(p, encoding='utf-8') as f:
                    for ln in f:
                        try: old.append(json.loads(ln))
                        except ValueError: pass
            except OSError: pass
            if old:
                with open(p, 'w', encoding='utf-8') as f: f.write(''.join(json.dumps({**{k: v for k, v in r.items() if k != '_s'}, '_s': _seal_of({k: v for k, v in r.items() if k != '_s'})}, ensure_ascii=False) + '\n' for r in old))
            try: open(_act_marker(), 'w').close()
            except OSError: pass
        with open(p, 'a', encoding='utf-8') as f: f.write(''.join(json.dumps({**r, '_s': _seal_of(r)}, ensure_ascii=False) + '\n' for r in recs))


def act_read():
    out, bad = [], 0
    crypto = _crypto_on()
    if crypto and not CRY['dk']: raise NeedSignIn('Sign in first.')
    try:
        with open(act_file(), encoding='utf-8') as f:
            for ln in f:
                try: r = json.loads(ln)
                except ValueError: continue
                if crypto:
                    try: r = json.loads(_dec(CRY['dk'], r['n'], r['c']).decode('utf-8'))
                    except Exception: bad += 1; continue                               # a line that is not encrypted with the data key (typed / changed by hand) is not shown
                else:
                    sig = r.pop('_s', None)
                    if os.path.exists(_act_marker()) and (sig is None or not hmac.compare_digest(str(sig), _seal_of(r))): bad += 1; continue
                out.append(r)
    except OSError: pass
    if bad: _tamper_note(act_file(), f'{bad} activity line(s) were not valid and were ignored')
    return out


def act_snapshot():
    """A dashboard run just finished: its final rows (CPL balance opened / rejected, leaves posted / rejected) are written with the User ID of the person who signed in."""
    ts, uid, pc, recs = _now(), SESSION.get('id') or cfg.get('dc_user', ''), socket.gethostname(), []

    def add(cat, emp, f, t, lt, status, reason=''):
        d1, d2 = lp_date(f), lp_date(t)
        recs.append({'ts': ts, 'uid': uid, 'pc': pc, 'cat': cat, 'emp': str(emp), 'from': d1.isoformat() if d1 else str(f), 'to': d2.isoformat() if d2 else str(t), 'type': str(lt), 'status': str(status), 'reason': str(reason)})
    for v, x in zip(LP1.rows(), LP1.items.values()):
        if v[-1] in ('Saved', 'Not confirmed'): add('Overtime Balance Entitlement', v[0], v[1], v[2], 'CPL', 'CPL Balance Open', f'OT date {x[2][3]}' if x[2] and len(x[2]) > 3 and x[2][3] else '')
    for v in LP2.rows(): add('Overtime Balance Rejection', v[0], v[1], v[2], 'CPL', lp_short(v[4]), v[4])
    for v in LP3.rows():
        if v[-1] in ('Uplifted', 'Posted - check manually'): add('Posted Leave', v[0], v[1], v[2], v[3], 'Posted' if v[-1] == 'Uplifted' else 'Posted - check manually')
    for v in LP4.rows(): add('Rejected Leave', v[0], v[1], v[2], v[3], lp_short(v[6]), v[6])
    if recs:
        try: act_write(recs); log(f'Activity saved: {len(recs)} record(s) for {uid}')
        except Exception as e: log(f'Activity could not be saved: {e}')


def lp_activity_watch():
    b = bool(LP_STATE['busy'])
    if ACT_STATE['busy'] and not b: act_snapshot()                              # a run just finished
    ACT_STATE['busy'] = b


def act_query(cats, d1, d2, by='Activity date', uid='', text=''):
    uid, text, out = uid.strip().lower(), text.strip().lower(), []
    for r in act_read():
        if r.get('cat') not in cats: continue
        if uid and uid not in str(r.get('uid', '')).lower(): continue
        if text and text not in ' '.join(str(r.get(k, '')) for k in ('emp', 'type', 'status', 'reason')).lower(): continue
        if by == 'Activity date':
            day = lp_date(str(r.get('ts', ''))[:10])
            if day is None or (d1 and day < d1) or (d2 and day > d2): continue
        else:
            a, b = lp_date(r.get('from')), lp_date(r.get('to')) or lp_date(r.get('from'))
            if a is None or (d1 and b < d1) or (d2 and a > d2): continue
        out.append(r)
    out.sort(key=lambda r: r.get('ts', ''), reverse=True); return out


def act_row(r):
    f, t = lp_date(r.get('from')), lp_date(r.get('to'))
    return [r.get('ts', ''), r.get('uid', ''), r.get('cat', ''), r.get('emp', ''), f.strftime('%d-%b-%Y') if f else r.get('from', ''), t.strftime('%d-%b-%Y') if t else r.get('to', ''), r.get('type', ''), r.get('status', ''), r.get('reason', '')]


def lsr_period(today=None):
    """From the 26th of last month to the last day of the current month."""
    t = today or date.today(); first = t.replace(day=1)
    return (first - timedelta(days=1)).replace(day=26), (first + timedelta(days=32)).replace(day=1) - timedelta(days=1)


def sr_date(s):
    s = s.strip()
    if not s: return None
    for f in ('%d-%b-%Y', '%d-%m-%Y', '%d/%m/%Y', '%Y-%m-%d', '%d %b %Y', '%d.%m.%Y'):
        try: return datetime.strptime(s, f).date()
        except ValueError: pass
    raise ValueError(f'The date \"{s}\" is not readable. Use 26-Nov-2026 or 26-11-2026.')


# ---- search bar on the Dashboard
_p1, _p2 = lsr_period()
sr_cat = {c: tk.BooleanVar(value=True) for c in ACT_CATS}
sr_from, sr_to, sr_by, sr_uid, sr_txt, sr_cnt = tk.StringVar(value=_p1.strftime('%d-%b-%Y')), tk.StringVar(value=_p2.strftime('%d-%b-%Y')), tk.StringVar(value='Activity date'), tk.StringVar(), tk.StringVar(), tk.StringVar()
SR_FREE = {str(v) for v in list(sr_cat.values()) + [sr_from, sr_to, sr_uid, sr_txt]}                    # these boxes work while the settings are locked (they only choose what to look at)
SR_ROWS = []
sr_f = tk.Frame(lp_in, bg=BG); sr_f.pack(fill='x', padx=14, pady=(0, 14))
tk.Frame(sr_f, bg=LINE, height=1).pack(fill='x', pady=(0, 8))
tk.Label(sr_f, text='Search Records', font=('Segoe UI', 13, 'bold'), fg=INK, bg=BG).pack(anchor='w')
_r1 = tk.Frame(sr_f, bg=BG); _r1.pack(fill='x', pady=(6, 2))
for _c in ACT_CATS: ttk.Checkbutton(_r1, text=_c, variable=sr_cat[_c], style='Card.TCheckbutton').pack(side='left', padx=(0, 18))
_r2 = tk.Frame(sr_f, bg=BG); _r2.pack(fill='x', pady=(4, 4))
_bl = lambda p, t: tk.Label(p, text=t, bg=BG, fg=MUTED, font=FN)
_bl(_r2, 'From date').pack(side='left'); ttk.Entry(_r2, textvariable=sr_from, width=13).pack(side='left', padx=(6, 12))
_bl(_r2, 'To date').pack(side='left'); ttk.Entry(_r2, textvariable=sr_to, width=13).pack(side='left', padx=(6, 12))
_bl(_r2, 'Date of').pack(side='left'); ttk.Combobox(_r2, textvariable=sr_by, values=('Activity date', 'Leave date'), width=12, state='readonly').pack(side='left', padx=(6, 12))
_bl(_r2, 'User ID').pack(side='left'); ttk.Entry(_r2, textvariable=sr_uid, width=13).pack(side='left', padx=(6, 12))
_bl(_r2, 'Emp ID / text').pack(side='left'); ttk.Entry(_r2, textvariable=sr_txt, width=14).pack(side='left', padx=(6, 12))
_r3 = tk.Frame(sr_f, bg=BG); _r3.pack(fill='x', pady=(2, 6))


def sr_search(_e=None):
    try:
        d1, d2 = sr_date(sr_from.get()), sr_date(sr_to.get())
        if d1 and d2 and d1 > d2: raise ValueError('From date is after To date.')
        cats = {c for c, v in sr_cat.items() if v.get()}
        if not cats: raise ValueError('Tick at least one of the four record types.')
        rows = [act_row(r) for r in act_query(cats, d1, d2, sr_by.get(), sr_uid.get(), sr_txt.get())]
    except Exception as e: messagebox.showwarning('Search', str(e), parent=root); return
    SR_ROWS[:] = rows; sr_tree.delete(*sr_tree.get_children())
    for r in rows[:3000]: sr_tree.insert('', 'end', values=r[:8] + [str(r[8])[:90]])
    sr_cnt.set(f'{len(rows)} record(s)' + (' - the first 3000 are shown, Export to Excel has all of them' if len(rows) > 3000 else ''))


def sr_export():
    if not SR_ROWS: messagebox.showinfo('Export to Excel', 'Search first - there is nothing to export.', parent=root); return
    path = filedialog.asksaveasfilename(parent=root, title='Save the search result', defaultextension='.xlsx', initialfile=f'Leave_Records_{datetime.now():%Y%m%d_%H%M}.xlsx', filetypes=[('Excel', '*.xlsx')])
    if not path: return
    try: lp_write_table(path, ACT_HEAD, SR_ROWS)
    except Exception as e: messagebox.showerror('Export to Excel', f'The file could not be saved:\n{e}', parent=root); return
    messagebox.showinfo('Export to Excel', f'{len(SR_ROWS)} row(s) saved:\n{path}', parent=root)


def sr_reset():
    a, b = lsr_period(); sr_from.set(a.strftime('%d-%b-%Y')); sr_to.set(b.strftime('%d-%b-%Y')); sr_uid.set(''); sr_txt.set(''); sr_by.set('Activity date')
    for v in sr_cat.values(): v.set(True)


ttk.Button(_r3, text='Search', style='Primary.TButton', command=sr_search).pack(side='left')
ttk.Button(_r3, text='Export to Excel', command=sr_export).pack(side='left', padx=8)
ttk.Button(_r3, text='Reset', command=sr_reset).pack(side='left')
tk.Label(_r3, textvariable=sr_cnt, font=('Segoe UI', 9), fg=MUTED, bg=BG).pack(side='left', padx=12)
_tf = tk.Frame(sr_f, bg=BG); _tf.pack(fill='x')
sr_tree = ttk.Treeview(_tf, columns=ACT_HEAD[:8] + ['Reason'], show='headings', height=9)
for _c, _w in zip(ACT_HEAD, (135, 85, 200, 75, 90, 90, 90, 130, 200)): sr_tree.heading(_c, text=_c); sr_tree.column(_c, width=_w, anchor='w', stretch=(_c == 'Reason'))
_sb = ttk.Scrollbar(_tf, orient='vertical', command=sr_tree.yview); sr_tree.configure(yscrollcommand=_sb.set); sr_tree.pack(side='left', fill='x', expand=True); _sb.pack(side='right', fill='y')


# ---- Leave Status Report: every day by e-mail, from the 26th of last month to the last day of this month
LSR = {'tried': 0.0}


def lsr_state_file(): return os.path.join(shared_dir(), 'mail_state.json')


def _mail_load(p):
    d = load_json(p, {})
    if isinstance(d, dict) and 'c' in d and 'n' in d and CRY['dk']:
        try: return json.loads(_dec(CRY['dk'], d['n'], d['c']).decode('utf-8'))
        except Exception: return {}
    return d if isinstance(d, dict) and 'c' not in d else {}


def _mail_save(p, s):
    if _crypto_on() and CRY['dk']:
        n, c = _enc(CRY['dk'], json.dumps(s, ensure_ascii=False).encode('utf-8')); save_json(p, {'v': 2, 'n': n, 'c': c})
    else: save_json(p, s)


def lsr_claim():
    """True for ONE PC per day: when several PCs run the exe only one of them sends the daily Leave Status Report."""
    p, today = lsr_state_file(), date.today().isoformat()
    with _FLock(p):
        s = _mail_load(p)
        if s.get('lsr_last') == today: return False
        if s.get('lsr_claim_day') == today and time.time() - float(s.get('lsr_claim_ts', 0)) < 900: return False
        s.update(lsr_claim_day=today, lsr_claim_ts=time.time(), lsr_claim_pc=socket.gethostname()); _mail_save(p, s)
    return True


def lsr_done(ok):
    p = lsr_state_file()
    with _FLock(p):
        s = _mail_load(p)
        if ok: s['lsr_last'] = date.today().isoformat()
        s['lsr_claim_ts'] = 0; _mail_save(p, s)


def data_backup_attach():
    """The Data files of the server folder as ONE zip for the daily e-mail (keys.json first): if the folder is ever deleted this mail is the copy.
    The files are encrypted - the zip can only be opened with a user password / the recovery key, so it is safe in a mailbox. -> ([(name, bytes)], text for the mail body)"""
    import zipfile
    if not _crypto_on(): return [], '\nData backup: not attached (the data folder is not encrypted yet).\n'
    base, buf, skipped = shared_dir(), io.BytesIO(), []
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        for fn in ('keys.json', 'keys.json.bak', 'users.json', 'users.json.bak', 'mail_state.json', 'activity.jsonl'):
            f = os.path.join(base, fn)
            if not os.path.exists(f): continue
            if fn == 'activity.jsonl' and os.path.getsize(f) > 12 * 1024 * 1024: skipped.append(fn); continue          # too big for a mail: the file backup of the Data folder covers it
            z.write(f, fn)
    data = buf.getvalue()
    if len(data) > 18 * 1024 * 1024: return [], '\nData backup: not attached (too big for e-mail).\n'
    return [(f'LeaveUploader_Data_Backup_{date.today():%Y%m%d}.zip', data)], '\nData backup (encrypted) is attached: keys.json, users and mail state' + (' (activity.jsonl was too big - back it up from the folder).' if skipped else ', activity records.') + '\nKeep this mail: it is the copy if the Data folder is ever deleted.\n'


def lsr_send(auto=False):
    """Builds the complete record file of the period and sends it. Subject: Leave Status Report (From Date ~ To Date)."""
    d1, d2 = lsr_period(); tmp = tempfile.mkdtemp()
    rows = [act_row(r) for r in sorted(act_query(set(ACT_CATS), d1, d2, 'Activity date'), key=lambda r: r.get('ts', ''))]
    name = f'Leave_Status_Report_{d1:%d%b%Y}_to_{d2:%d%b%Y}.xlsx'; fp = os.path.join(tmp, name); lp_write_table(fp, ACT_HEAD, rows)
    cnt = {c: sum(1 for r in rows if r[2] == c) for c in ACT_CATS}
    body = f'Leave Status Report  {d1:%d-%b-%Y} ~ {d2:%d-%b-%Y}\n\nTotal records: {len(rows)}\n' + ''.join(f'  {c}: {n}\n' for c, n in cnt.items())
    body += '\nThe complete record file is attached (every user, every record of the period).\n' + ('' if rows else 'There are no records in this period yet.\n')
    ra, rt = report_attach(); body += rt                                              # + the last available Work Hour and Leave Balance report
    try: da, dt = data_backup_attach()                                                 # + the encrypted Data files (keys.json ...) = the off-site backup
    except Exception as e: da, dt = [], f'\nData backup: not attached ({e})\n'
    body += dt
    send_mail(f'Leave Status Report ({d1:%d-%b-%Y} ~ {d2:%d-%b-%Y})', body, [(name, open(fp, 'rb').read())] + ra + da)
    return len(rows)


def lsr_send_thread(auto=False):
    try:
        if auto and not lsr_claim(): return
    except Exception as e: log(f'Leave Status Report: shared folder not reachable: {e}'); return
    try:
        n = lsr_send(auto); MAIL['status'] = f'Leave Status Report sent {datetime.now():%d %b %H:%M} ({n} records)'; log(MAIL['status'])
        if auto: lsr_done(True)
    except Exception as e:
        MAIL['status'] = f'Leave Status Report FAILED: {e}'; log(MAIL['status'])
        if auto:
            try: lsr_done(False)
            except Exception: pass


# ================================================================ Email tab
e1o, e1 = make_card(em_f, 'Automatic daily e-mail'); e1o.pack(fill='x', pady=(0, 6))
ttk.Checkbutton(e1, text='Send the daily punch logs + report files by e-mail automatically', variable=mail_on, style='Card.TCheckbutton').pack(anchor='w')
er = tk.Frame(e1, bg='white'); er.pack(fill='x', pady=(10, 4))
lbl(er, 'Send to (e-mail address)', fg=INK, font=FB, width=24, anchor='w').pack(side='left'); ttk.Entry(er, textvariable=mail_to).pack(side='left', fill='x', expand=True)
note(e1, 'Several addresses: separate them with a comma. Empty = the report is sent to the sender e-mail itself.').pack(anchor='w')
et = tk.Frame(e1, bg='white'); et.pack(fill='x', pady=4)
lbl(et, 'Send every day at', width=24, anchor='w').pack(side='left'); ttk.Entry(et, textvariable=mail_time, width=8, justify='center').pack(side='left'); lbl(et, '  (24-hour, e.g. 20:00)').pack(side='left')
e2o, e2 = make_card(em_f, 'Sender account  (the e-mail the reports are sent FROM)'); e2o.pack(fill='x', pady=6)
for text, var, wd, show in (('SMTP server', mail_server, 28, ''), ('Port', mail_port, 8, ''), ('Sender e-mail', mail_user, 34, ''), ('Password', mail_pass, 30, '*')):
    rr = tk.Frame(e2, bg='white'); rr.pack(fill='x', pady=2); lbl(rr, text, width=24, anchor='w').pack(side='left'); en = ttk.Entry(rr, textvariable=var, width=wd, show=show); en.pack(side='left')
    if text == 'Password': mail_pw = en; ttk.Checkbutton(rr, text='Show', style='Card.TCheckbutton', command=lambda: mail_pw.config(show='' if mail_pw.cget('show') else '*')).pack(side='left', padx=12)
note(e2, 'Gmail: server smtp.gmail.com, port 587, and use an "App password" (Google account > Security > 2-Step Verification > App passwords) - not the normal password. '
         'Outlook / Office 365: smtp.office365.com, port 587. The sender account is saved in the server folder, so every PC uses the same one (set it once).').pack(anchor='w', pady=(6, 0))
MAIL = {'status': 'Not sent yet', 'tried': 0.0}


def latest_reports():
    """The newest Work Hour (WH) and Leave Balance (LB) report that exist in the reports folder, whatever day they were downloaded -> [(label, file name, path, downloaded at)]."""
    out = []
    try: d = rep_folder(); names = os.listdir(d)
    except OSError: return out
    for label, pref in (('Work Hour report', 'WH Report.'), ('Leave Balance report', 'LB Report.')):
        c = [os.path.join(d, n) for n in names if n.startswith(pref) and not n.endswith('.tmp')]
        if c:
            f = max(c, key=os.path.getmtime); out.append((label, os.path.basename(f), f, datetime.fromtimestamp(os.path.getmtime(f))))
        else: out.append((label, '', '', None))
    return out


def report_attach():
    """-> (attachments, text for the mail body): the last available Work Hour + Leave Balance report, with the time they were downloaded."""
    atts, txt = [], '\nLast available reports (attached):\n'
    for label, fn, fp, at in latest_reports():
        if not fp: txt += f'  {label}: not available yet\n'; continue
        try:
            if os.path.getsize(fp) <= 20 * 1024 * 1024:
                with open(fp, 'rb') as f: atts.append((fn, f.read()))
                txt += f'  {label}: {fn}  (downloaded {at:%d %b %Y %H:%M})\n'
            else: txt += f'  {label}: {fn} is too big to attach ({fp})\n'
        except OSError as e: txt += f'  {label}: could not be read ({e})\n'
    return atts, txt


def daily_mail():
    """Send the new punch logs + today's report files. Raises on any problem. Returns the number of punches sent."""
    day = date.today(); tmp = tempfile.mkdtemp(); atts = []; body = f'Enroll Sync - daily report {day:%d %b %Y}\n'
    pr = query_punches(after_id=int(cfg.get('mail_log_id') or 0))                  # every punch that was not e-mailed yet
    if pr:
        pp = os.path.join(tmp, f'Punch_Logs_{day:%Y-%m-%d}.xlsx'); export_punches(pp, pr)
        body += f'\nPunch logs in the attached Excel file: {len(pr)} punches ({pr[0][1]} to {pr[-1][1]}).\n'
        if os.path.getsize(pp) <= 20 * 1024 * 1024: atts.append((os.path.basename(pp), open(pp, 'rb').read()))
        else: body += f'The punch log file is too big to attach: {pp}\n'
    else: body += '\nNo new punch logs since the last e-mail.\n'
    ra, rt = report_attach(); atts += ra; body += rt                                  # the last available Work Hour + Leave Balance report (any day), always
    send_mail(f'Enroll Sync daily report {day:%d %b %Y}', body, atts)
    if pr: cfg['mail_log_id'] = max(r[0] for r in pr); save_json(CFG_FILE, cfg)      # only after the e-mail really went out
    return len(pr)


def send_daily(auto=False):
    try:
        n = daily_mail()
        if auto: cfg['mail_last'] = date.today().isoformat(); save_json(CFG_FILE, cfg)          # only the scheduled e-mail counts as 'sent today'
        MAIL['status'] = f'Last e-mail sent {datetime.now():%d %b %H:%M} ({n} punches)'; log(MAIL['status'])
    except Exception as e:
        MAIL['status'] = f'E-mail FAILED: {e}'; log(MAIL['status'])


def send_test():
    try: send_mail('Enroll Sync test', 'This is a test e-mail from Enroll Sync. The daily report will arrive the same way.', [], to=None); MAIL['status'] = f'Test e-mail sent {datetime.now():%H:%M}'
    except Exception as e: MAIL['status'] = f'E-mail FAILED: {e}'
    log(MAIL['status'])


def check_gmail():
    """Log in with the saved sender e-mail + password (nothing is sent) and show whether it works."""
    try:
        _smtp_login().quit()
        MAIL['status'] = f'Gmail login OK ({cfg["mail_user"]}) - ' + ('daily e-mails are sent from this account' if cfg.get('mail_on') else 'tick "Send ... automatically" and Save to start the daily e-mails')
    except Exception as e: MAIL['status'] = f'Gmail login FAILED: {e}'
    log(MAIL['status'])


def save_mail():
    if save() and cfg['mail_user'] and cfg['mail_pass']: threading.Thread(target=check_gmail, daemon=True).start()     # after saving the account, log in at once to prove it works


def mail_due():
    """True from the set time on (every day)."""
    try: h, m = (int(x) for x in cfg.get('mail_time', '20:00').split(':'))
    except ValueError: h, m = 20, 0
    return datetime.now() >= datetime.combine(date.today(), dtime(h, m))


def mail_loop():
    while True:
        time.sleep(30)
        try:
            if cfg.get('mail_on') and cfg.get('mail_user') and cfg.get('mail_pass') and mail_due() and cfg.get('mail_last') != date.today().isoformat() and time.time() - MAIL['tried'] > 600:
                MAIL['tried'] = time.time(); send_daily(True)
            if cfg.get('mail_on') and cfg.get('mail_user') and cfg.get('mail_pass') and mail_due() and time.time() - LSR['tried'] > 600:
                LSR['tried'] = time.time(); lsr_send_thread(True)               # Leave Status Report: once a day, from one PC only
        except Exception as e: log(f'E-mail timer: {e}')


eb = tk.Frame(em_f, bg=BG); eb.pack(fill='x', pady=8)
ttk.Button(eb, text='Save', style='Primary.TButton', command=save_mail).pack(side='left')
ttk.Button(eb, text='Check Gmail login', command=lambda: save() and threading.Thread(target=check_gmail, daemon=True).start()).pack(side='left', padx=8)
ttk.Button(eb, text='Send test e-mail', command=lambda: save() and threading.Thread(target=send_test, daemon=True).start()).pack(side='left', padx=8)
ttk.Button(eb, text='Send daily report now', command=lambda: save() and threading.Thread(target=send_daily, daemon=True).start()).pack(side='left')
ttk.Button(eb, text='Send Leave Status Report now', command=lambda: save() and threading.Thread(target=lsr_send_thread, daemon=True).start()).pack(side='left', padx=8)
mstat = tk.StringVar(); tk.Label(em_f, textvariable=mstat, bg=BG, fg=INK, font=FN).pack(anchor='w', padx=2)

# ---- Status Board (bottom of the Verification Reports tab): when Employee list / WH / LB were last updated + tick / cross + the reason
BOARD_ROWS = (('WH', 'Work Hour Report'), ('LB', 'Leave Balance Report'))


def report_file(kind):
    """The saved file of a report, or None."""
    if kind == 'EMP': return LIST_FILE if os.path.isfile(LIST_FILE) else None
    d = rep_dir.get().strip() or REP_DIR_DEFAULT
    found = [os.path.join(d, REPORT_NAMES[kind] + e) for e in REPORT_EXT]
    found = [p for p in found if os.path.isfile(p)]
    return max(found, key=os.path.getmtime) if found else None


def status_row(kind):
    """-> (last updated, mark, colour, note). Tick = the last attempt worked (or none yet in this run) and the saved file is not too old."""
    run = RUN.get(kind) or {}
    try:
        p = report_file(kind); mt = os.path.getmtime(p) if p else None
    except OSError: mt = None
    when = f'{datetime.fromtimestamp(mt):%d %b %Y %H:%M}' if mt else '-'
    if run.get('state') == 'wait': return when, '\u23f3', MUTED, 'Waiting for its turn ...'
    if run.get('state') == 'run': return when, '⏳', MUTED, 'Downloading ...'
    if run.get('state') == 'fail': return when, '❌', ERROR_RED, run['note'] + ('  (the older file stays in use)' if mt else '')
    if not mt: return when, '❌', ERROR_RED, 'Not downloaded yet'
    limit = max(1, int(cfg.get('rep_min') or 60)) * 2 + 2
    if cfg.get('rep_auto') and (time.time() - mt) / 60 > limit: return when, '❌', ERROR_RED, f'Old: not updated for more than {limit} minutes'
    return when, '✔', GREEN, 'Updated'


bd_o, bd_b = make_card(tab_rep, None, px=12, py=6)
tk.Label(bd_b, text='Status Board', font=FB, fg=INK, bg='white').grid(row=0, column=0, sticky='w', padx=(0, 18))
for _c, _t in enumerate(('Last updated', 'Status', 'Details'), 1): tk.Label(bd_b, text=_t, font=('Segoe UI', 9), fg=MUTED, bg='white').grid(row=0, column=_c, sticky='w', padx=(0, 18))
bd_b.columnconfigure(3, weight=1)
BOARD = {}
for _r, (_k, _n) in enumerate(BOARD_ROWS, 1):
    tk.Label(bd_b, text=_n, font=FN, fg=INK, bg='white').grid(row=_r, column=0, sticky='w', padx=(0, 18))
    _t = tk.Label(bd_b, text='-', font=FN, fg=INK, bg='white', width=18, anchor='w'); _t.grid(row=_r, column=1, sticky='w', padx=(0, 18))
    _m = tk.Label(bd_b, text='❌', font=('Segoe UI Symbol', 11), fg=ERROR_RED, bg='white'); _m.grid(row=_r, column=2, padx=(0, 18))
    _d = tk.Label(bd_b, text='', font=('Segoe UI', 9), fg=MUTED, bg='white', anchor='w', justify='left', width=1); _d.grid(row=_r, column=3, sticky='ew')      # width=1: a long reason never widens the window, it wraps
    _d.bind('<Configure>', lambda e: e.widget.config(wraplength=max(100, e.width - 6)))
    BOARD[_k] = (_t, _m, _d)


def board_update():
    for k, (t, m, d) in BOARD.items():
        when, mark, col, text = status_row(k)
        t.config(text=when); m.config(text=mark, fg=col); d.config(text=' '.join(text.split()), fg=col if col == ERROR_RED else MUTED)


# ---- live log (under every tab)
lo_o, lo_b = make_card(root, None, px=8, py=6)
box = tk.Text(lo_b, height=2, font=('Consolas', 9), bg='#111111', fg='#f2f2f2', relief='flat', wrap='word', bd=0, padx=8, pady=6); box.pack(fill='both', expand=True)
BD_ANCHOR = tab_rep.pack_slaves()[0]
src_layout()                                                                                      # Status Board + timer are shown only while "Verification reports" is ticked; stays at the bottom of the tab, the rest scrolls above it
# lo_o.pack(...)   # live log is kept as a backend only (still written to the log file), not shown on screen


def info_vals(ip):
    m = MINFO.get(ip) or {}
    return ['-' if m.get(k) is None else f'{m[k]:,}' for k in ('users', 'logs')]


def conn_text(ip):
    ms = MSTAT.get(ip) if ip else None
    if not ip: return '-', MUTED
    if not ms or ms['online'] is None: return '\u25cb Checking...', MUTED
    return ('\u25cf Connected', GREEN) if ms['online'] else ('\u25cf Offline', ERROR_RED)

# ================================================================ Roster Updating backend: https://mydecibel.com/TMS/tm_UploadRoster.aspx
# Page flow (from the saved page): Client list (Service Tyres Private Limited) -> Choose File (the roster Excel) -> [Upload File] button.
# The form is multipart/form-data, so the Excel is sent as a file part together with the ASP.NET hidden fields (__VIEWSTATE ...).
# Mail (roster Excel / CSV attachment) -> preview / confirm (or straight away with 'Auto-upload roster') -> upload -> page message is logged.
RU_URL = 'https://mydecibel.com/TMS/tm_UploadRoster.aspx'
cfg.setdefault('ru_auto', False); cfg.setdefault('ru_mark_read', False)
RU_DONE_FILE, RU_LOG_FILE = os.path.join(APP, 'roster_done.json'), os.path.join(APP, 'roster_log.csv')
RU_UI, RU_LOCK = queue.Queue(), threading.Lock()


def ru_multipart(fields, file_field, file_name, file_bytes):
    """fields = [(name, value)], one file part -> (body bytes, content-type)."""
    b = '----EnrollSync' + hashlib.md5(os.urandom(16)).hexdigest(); out = io.BytesIO()
    for n, v in fields:
        out.write(f'--{b}\r\nContent-Disposition: form-data; name="{n}"\r\n\r\n'.encode('utf-8')); out.write(str(v).encode('utf-8')); out.write(b'\r\n')
    ctype = 'application/vnd.ms-excel' if file_name.lower().endswith(('.xls', '.csv')) else 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    out.write(f'--{b}\r\nContent-Disposition: form-data; name="{file_field}"; filename="{file_name}"\r\nContent-Type: {ctype}\r\n\r\n'.encode('utf-8'))
    out.write(file_bytes); out.write(f'\r\n--{b}--\r\n'.encode('utf-8'))
    return out.getvalue(), f'multipart/form-data; boundary={b}'


def ru_log(subj, fname, ok, msg):
    try:
        new = not os.path.isfile(RU_LOG_FILE)
        with open(RU_LOG_FILE, 'a', newline='', encoding='utf-8-sig') as f:
            w = csv.writer(f)
            if new: w.writerow(['Time', 'Mail subject', 'File', 'Result', 'Page message'])
            w.writerow([datetime.now().strftime('%Y-%m-%d %H:%M:%S'), subj, fname, {True: 'UPLOADED', False: 'FAILED', None: 'NOT CONFIRMED'}[ok], msg])
    except OSError: pass


def ru_upload(files, manual=True):
    """files = [(file name, bytes)] -> [(file name, ok, page message)]. Every file is uploaded once (Upload File pressed once per file)."""
    who = (cfg.get('dc_user', ''), cfg.get('dc_pass', ''))
    if not all(who): raise ValueError('enter the Decibel User ID and Password in the Login section (Sourcing tab)')
    if not manual and LIST.get('refused') == who: raise LoginFailed('this Decibel login was refused earlier - correct it in the Login section (Sourcing tab)')
    ses = DcSession(*who); ses.timeout = 300
    has_login = lambda: _dc_has_login(ses.page, ses.url)

    def dump(why):
        try:
            with open(os.path.join(APP, 'last_roster.html'), 'w', encoding='utf-8') as f: f.write(f'<!-- {why} -->\n{ses.page}')
        except OSError: pass

    def enter():
        ses.go(RU_URL)
        if has_login():                                                                # same login steps as the other modules
            ses.login_on(1); ses.go(RU_URL)
            if has_login():
                ses.go(cfg.get('login_url') or LOGIN_URL)
                if has_login(): ses.login_on(1)
                ses.go(RU_URL)
        if has_login(): LIST['refused'] = who; dump('still on the login page'); raise LoginFailed('Decibel login failed - check the User ID / password')

    def find():
        f = next((f for f in _dc_forms(ses.page) if any(e['t'] == 'file' and e.get('n') for e in f['els'])), None)
        if f is None: dump('upload form not found'); raise ValueError('Upload Roster page not recognised (no file box) - saved as last_roster.html in the EnrollSync settings folder')
        fn = next(e['n'] for e in f['els'] if e['t'] == 'file' and e.get('n'))
        sel = next((e for e in f['els'] if e['t'] == 'select' and e.get('n') and any(CLIENT_RE.search(' '.join(tx.lower().split())) for _, tx, _ in e['opts'])), None)
        if sel is None: dump('client not in the list'); raise ValueError('client "Service Tyres Private Limited" not in the Client list')
        cv = next(v for v, tx, s in sel['opts'] if CLIENT_RE.search(' '.join(tx.lower().split())))
        btn = next((e for e in f['els'] if e['t'] in ('submit', 'button') and e.get('n') and not e.get('dis')
                    and ((e.get('n') or '').lower().endswith('pb_uploadfile') or (e.get('v') or '').strip().lower() == 'upload file')), None)
        if btn is None: dump('Upload File button not found'); raise ValueError('the Upload File button was not found - saved as last_roster.html')
        return f, fn, sel['n'], cv, btn, urllib.parse.urljoin(ses.url, f['action'])

    out = []
    for name, raw in files:
        try:
            enter(); form, fn, sn, cv, btn, action = find()                           # fresh page (fresh __VIEWSTATE) for every file
            before = set(re.split(r'(?<=[.!?])\s+', _dc_plain(ses.page)))
            body, ctype = ru_multipart(_dc_payload(form, {sn: cv, '__EVENTTARGET': '', '__EVENTARGUMENT': ''}, btn['n']), fn, name, raw)
            with ses.op.open(urllib.request.Request(action, data=body, headers={'Content-Type': ctype}), timeout=ses.timeout) as r:
                ses.url, resp, hd = r.geturl(), r.read(), r.headers
            enc = re.search(r'charset=([\w-]+)', hd.get('Content-Type', '').lower())
            ses.page = resp.decode(enc.group(1) if enc else 'utf-8', 'replace')
            dump(f'uploaded {name}')
            alerts = [htmllib.unescape(m[1]).strip() for m in re.findall(r"alert\(\s*(['\"])(.*?)\1\s*\)", ses.page, re.S)]          # ASP.NET often answers with a JavaScript alert
            spans = [_dc_plain(m) for m in re.findall(r'<span[^>]*id="[^"]*(?:_Msg|lbl_Status)"[^>]*>(.*?)</span>', ses.page, re.S | re.I)]
            new = [s for s in re.split(r'(?<=[.!?])\s+', _dc_plain(ses.page)) if s and s not in before]
            msg = ' | '.join([m for m in alerts + spans if m] or new)[:400] or 'the page showed no message (see last_roster.html)'
            low = msg.lower()
            ok = False if any(w in low for w in _LU_BAD) else True if any(w in low for w in _LU_GOOD) else None
            out.append((name, ok, msg))
        except LoginFailed: raise
        except Exception as e: out.append((name, False, str(e)))
    return out


def ru_job(job):
    """Thread: read the mail's Excel / CSV attachments and hand them to the window (preview / confirm)."""
    try:
        subj, files = lu_read_mail(job['id']); RU_UI.put((job, subj, files))
    except Exception as e: log(f'Roster Updating: mail could not be read ({e})'); bx_end(job, 'bad')


def ru_enqueue(r, manual=False, bx=None): threading.Thread(target=ru_job, args=({'id': r['id'], 'manual': manual, 'bx': bx},), daemon=True).start()


def ru_thread(job, subj, files):
    with RU_LOCK:                                                                      # one upload at a time
        try: res = ru_upload(files, manual=job.get('manual', False))
        except Exception as e: res = [(n, False, str(e)) for n, _ in files]
    for name, ok, msg in res:
        ru_log(subj, name, ok, msg)
        log(f'Roster Updating "{subj}" / {name}: ' + {True: 'UPLOADED', False: 'FAILED', None: 'NOT CONFIRMED - check the result in Decibel'}[ok] + f' - {msg}')
    bx_end(job, 'ok' if res and all(ok is not False for _, ok, _ in res) else 'bad')
    if res and all(ok is not False for _, ok, _ in res):
        done = load_json(RU_DONE_FILE, {}); done[job['id']] = datetime.now().strftime('%Y-%m-%d %H:%M:%S'); save_json(RU_DONE_FILE, done)
        if cfg.get('ru_mark_read'): lu_mark_read(job['id'])


def ru_poll():
    try: job, subj, files = RU_UI.get_nowait()
    except queue.Empty: return
    if not files:
        log(f'Roster Updating "{subj}": no Excel / CSV attachment - nothing to upload'); bx_end(job, 'bad')
        if job.get('manual'): messagebox.showwarning('Roster Updating', 'This mail has no Excel / CSV attachment.')
        return
    again = job['id'] in load_json(RU_DONE_FILE, {})
    t = f'Roster Updating\nMail: {subj}\n\nThese file(s) will be uploaded to Upload Roster (Client: Service Tyres Private Limited):\n\n' + '\n'.join(f'  {n}   ({max(1, len(b) // 1024)} KB)' for n, b in files)
    if again: t += '\n\nWARNING: this mail was already uploaded before.'
    if cfg.get('ru_auto') and not again and not job.get('manual'): go = True
    else: go = messagebox.askyesno('Roster Updating', t + '\n\nUpload now?')
    if go: threading.Thread(target=ru_thread, args=(job, subj, files), daemon=True).start()
    else: log(f'Roster Updating "{subj}": cancelled - nothing was uploaded'); bx_end(job, 'cancel')


ru_auto_v = tk.BooleanVar(value=bool(cfg.get('ru_auto')))


def ru_auto_changed():
    cfg['ru_auto'] = ru_auto_v.get(); save_json(CFG_FILE, cfg); settings_push_bg()
    log('Roster auto-upload is ' + ('ON: new roster mails with an Excel are uploaded without asking' if cfg['ru_auto'] else 'OFF: every upload is shown first and needs a click on Yes'))


def ru_upload_selected():
    sel = unread_tv.selection()
    if not sel or sel[0] not in DASH.get('rows', {}): messagebox.showinfo('Roster Updating', 'Click one mail in the Unread Mails list first.'); return
    r = DASH['rows'][sel[0]]; ru_enqueue(r, manual=True); log(f'Roster Updating: reading "{r["subj"]}" ...')




# ================================================================ Unread Mails -> tick the mails -> press the button of the box -> Processing ... / Completed above the box
#                                                                  -> Email Replies button: Reply All is sent in Outlook and the mail goes into the Email Replies box
cfg.setdefault('dash_auto', False); cfg.setdefault('reply_text', 'OK')
BX = {k: {'busy': 0, 'ok': 0, 'bad': 0} for k in ('leave', 'cpl', 'delete', 'roster')}
BX_SHORT = {'leave': 'Leaves', 'cpl': 'CPL', 'delete': 'Deletion', 'roster': 'Roster'}
BX_LOCK, RP_Q, RP = threading.Lock(), queue.Queue(), {'pending': 0, 'ok': 0, 'bad': 0}


def bx_refresh(k):
    b = BX[k]
    if b['busy']: bd = ('Processing ...' if b['busy'] == 1 else f"Processing ... ({b['busy']})", 'busy')
    elif b['ok'] and b['bad']: bd = (f"Completed {b['ok']}, failed {b['bad']}", 'bad')
    elif b['bad']: bd = ('Failed' if b['bad'] == 1 else f"Failed ({b['bad']})", 'bad')
    elif b['ok']: bd = ('Completed' if b['ok'] == 1 else f"Completed ({b['ok']})", 'ok')
    else: bd = None
    if bd: G['badge'][k] = bd
    else: G['badge'].pop(k, None)
    G['dirty'] = True


def bx_start(k, mid):
    with BX_LOCK:
        b = BX[k]
        if not b['busy']: b['ok'] = b['bad'] = 0                                        # a new batch starts
        b['busy'] += 1; DASH['mstate'][mid] = (k, 'Processing'); bx_refresh(k)


def bx_end(job, state):
    """Called by the modules when a mail they were given by a box button is finished. state = 'ok' | 'bad' | 'cancel'."""
    k = (job or {}).get('bx')
    if not k: return
    with BX_LOCK:
        b = BX[k]; b['busy'] = max(0, b['busy'] - 1)
        if state in ('ok', 'bad'): b[state] += 1
        DASH['mstate'][job['id']] = (k, {'ok': 'Completed', 'bad': 'Failed', 'cancel': 'Cancelled'}[state]); bx_refresh(k)


def bx_state_text(mid):
    ms = DASH['mstate'].get(mid)
    if not ms: return ''
    k, t = ms
    if k == 'reply': return {'Sending': '\u2709 Sending ...', 'Replied': '\u2709 Replied'}.get(t, '\u2716 Reply failed')
    return {'Processing': '\u23f3', 'Completed': '\u2714', 'Failed': '\u2716', 'Cancelled': '\u2014'}.get(t, '') + ' ' + BX_SHORT[k]


def bx_list_refresh():
    for iid in unread_tv.get_children(): unread_tv.set(iid, 'state', bx_state_text(iid))


def dash_put(k):
    G['jobs'].append({'key': k, 't0': time.time(), 'stage': 0, 'mode': 'in'}); dash_draw_static()


def bx_pick():
    ids = [i for i in unread_tv.get_children() if i in set(unread_tv.selection())]                       # selected mails (click on a mail)
    return [DASH['rows'][i] for i in ids if i in DASH.get('rows', {})]


def bx_click(k):
    picked = bx_pick()
    if not picked:
        messagebox.showinfo('Select a mail', 'First click a mail in Unread Mails to select it, then press the button of that box.'); return
    if k == 'reply': rp_start(picked); return
    n = 0
    for r in picked:
        if (DASH['mstate'].get(r['id']) or ('', ''))[1] == 'Processing': continue          # already running
        bx_start(k, r['id'])
        if k in ('leave', 'cpl'): lu_enqueue(k, r, manual=True, bx=k)
        elif k == 'delete': ld_enqueue(r, manual=True, bx=k)
        else: ru_enqueue(r, manual=True, bx=k)
        n += 1
    if n: dash_put(k); log(f'Dashboard: {n} mail(s) sent to the {MODS[k]["title"].replace(chr(10), " ")} box')
    bx_list_refresh()


def rp_start(picked):
    ok_states = ('Completed', 'Reply failed')
    done = [r for r in picked if (DASH['mstate'].get(r['id']) or ('', ''))[1] in ok_states]
    if not done:
        messagebox.showinfo('Email Replies', 'A reply is sent only for mails whose process is Completed.\n\nFirst process the mail with the button of its box; when Completed shows above the box, press Email Replies.'); return
    skip, txt = len(picked) - len(done), cfg.get('reply_text') or 'OK'
    t = f'Reply All will be sent to {len(done)} mail(s) (text: "{txt}"):\n\n' + '\n'.join('  ' + r['subj'][:70] for r in done[:10]) + (f'\n  ... and {len(done) - 10} more' if len(done) > 10 else '')
    if skip: t += f'\n\n{skip} mail(s) will be skipped (their process is not Completed).'
    if not messagebox.askyesno('Email Replies', t + '\n\nSend now?'): return
    RP['pending'] += len(done); G['badge']['reply'] = ('Sending ...', 'busy'); G['dirty'] = True
    for r in done: DASH['mstate'][r['id']] = ('reply', 'Sending')
    bx_list_refresh(); threading.Thread(target=rp_worker, args=([r['id'] for r in done], txt), daemon=True).start()


def rp_worker(ids, txt):
    """Outlook (own thread): Reply All with `txt` on top (the original stays quoted below), then the mail is marked as read so it is never answered twice."""
    try:
        import pythoncom
        from win32com.client import Dispatch
    except ImportError:
        for i in ids: RP_Q.put(('bad', i, 'pywin32 is not installed on this PC'))
        return
    try: import win32timezone
    except ImportError: pass
    pythoncom.CoInitialize()
    try:
        ns = Dispatch('Outlook.Application').GetNamespace('MAPI')
        for mid in ids:
            try:
                m = ns.GetItemFromID(mid); r = m.ReplyAll(); subj = str(m.Subject or '')
                try: r.HTMLBody = '<p>' + htmllib.escape(txt) + '</p>' + r.HTMLBody
                except Exception: r.Body = txt + '\n\n' + r.Body
                to = str(r.To or ''); r.Send()
                try: m.UnRead = False; m.Save()
                except Exception: pass
                RP_Q.put(('ok', mid, f'{to}  (subject: {subj})'))
            except Exception as e: RP_Q.put(('bad', mid, str(e)))
    except Exception as e:
        for i in ids: RP_Q.put(('bad', i, str(e)))
    finally:
        try: pythoncom.CoUninitialize()
        except Exception: pass


def rp_poll():
    while True:
        try: st, mid, d = RP_Q.get_nowait()
        except queue.Empty: break
        RP['pending'] = max(0, RP['pending'] - 1); RP[st] += 1
        if st == 'ok': DASH['mstate'][mid] = ('reply', 'Replied'); dash_fire('reply'); log(f'Email Replies: Reply All sent to {d}')
        else: DASH['mstate'][mid] = ('reply', 'Reply failed'); log(f'Email Replies: the reply could not be sent ({d})')
        if not RP['pending']:
            G['badge']['reply'] = (f"Reply sent ({RP['ok']})", 'ok') if not RP['bad'] else (f"Sent {RP['ok']}, failed {RP['bad']}", 'bad')
            RP['ok'] = RP['bad'] = 0
        G['dirty'] = True
    if G['dirty']: G['dirty'] = False; dash_draw_static(); bx_list_refresh()


tick = [0]


def settings_apply_ui():
    """Shows the settings that came from the server folder (cfg is already updated). Not while someone is typing in an unlocked form."""
    old_min, old_auto = rep_min.get(), rep_auto.get()
    for var, k in ((interval, 'interval'), (comm, 'comm_key'), (list_url, 'list_url'), (wh_url, 'wh_url'), (lb_url, 'lb_url'), (rep_min, 'rep_min'), (dash_box, 'dash_box'), (dash_sec, 'dash_sec'), (dash_days, 'dash_days'),
                   (mail_to, 'mail_to'), (mail_server, 'mail_server'), (mail_port, 'mail_port'), (mail_user, 'mail_user'), (mail_pass, 'mail_pass'), (mail_time, 'mail_time')):
        if k in cfg: var.set(str(cfg[k]))
    rep_auto.set(bool(cfg.get('rep_auto'))); mail_on.set(bool(cfg.get('mail_on'))); lu_auto_v.set(bool(cfg.get('lu_auto'))); ru_auto_v.set(bool(cfg.get('ru_auto')))
    for r in list(mrows): remove_row(r)
    for m in cfg.get('machines') or []: add_row(m)
    apply_lock()
    if str(old_min) != str(cfg.get('rep_min')) or (cfg.get('rep_auto') and not old_auto): REP_NEXT[0] = time.time() + int(cfg.get('rep_min') or 60) * 60


def fix_shortcut_icons():
    """Desktop shortcuts that point to this exe get the LP logo (a shortcut made without an icon shows the plain exe icon). Runs hidden, in the background."""
    import sys, subprocess
    if os.name != 'nt' or not getattr(sys, 'frozen', False) or not LP_ICO: return
    q_ = lambda t: str(t).replace("'", "''")
    ps = (f"$exe=[IO.Path]::GetFullPath('{q_(sys.executable)}'); $ico='{q_(LP_ICO)},0'; $w=New-Object -ComObject WScript.Shell; "
          "foreach($d in @([Environment]::GetFolderPath('Desktop'),[Environment]::GetFolderPath('CommonDesktopDirectory'))){ if($d -and (Test-Path $d)){ foreach($f in Get-ChildItem $d -Filter *.lnk){ "
          "$s=$w.CreateShortcut($f.FullName); if($s.TargetPath -ieq $exe -and $s.IconLocation -ne $ico){ $s.IconLocation=$ico; try{$s.Save()}catch{} } } } }")
    try: subprocess.Popen(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-Command', ps], creationflags=0x08000000)
    except Exception as e: log(f'Shortcut icon: {e}')


def settings_startup():
    """After sign-in: take over the shared settings (a new PC needs no set-up). The very first Admin sign-in publishes the settings of that PC."""
    try:
        server_follow_all()
        if settings_pull(): settings_apply_ui()
        elif SESSION.get('admin') and not (users_read().get('settings') or {}).get('app'): settings_publish(); log('Settings of this PC saved to the server folder - every PC will use them.')
    except Exception as e: log(f'Settings: {e}')


def poll():
    while not q.empty(): box.insert('end', q.get() + '\n'); box.see('end')
    if EDIT['on'] and time.time() > EDIT['until']: set_lock(True)
    if SETTINGS_UI['dirty'] and not EDIT['on']:
        SETTINGS_UI['dirty'] = False
        try: settings_apply_ui()
        except Exception as e: log(f'Settings refresh: {e}')
    tick[0] += 1
    WATCH[:] = [r['ip'].get().strip() for r in mrows]
    for r in mrows:
        ip = r['ip'].get().strip(); t, c = conn_text(ip); r['st'].config(text=t, fg=c); r['last'].config(text=(MSTAT.get(ip) or {}).get('last', ''))
        for lb_, v_ in zip(r['cnt'], info_vals(ip)): lb_.config(text=v_)
    run = bool(auto_t[0] and auto_t[0].is_alive() and not STOP.is_set())
    pill.config(text='\u25cf  RUNNING' if run else '\u25cf  STOPPED', bg=PRIMARY if run else '#eeeeee', fg='white' if run else INK)
    rep_timer_update(); dash_drain(); dash_state_update(); lu_poll(); ld_poll(); ru_poll(); rp_poll()
    if tick[0] % 4 == 1: board_update()
    root.after(500, poll)


LOGIN_REQUIRED = True                                                            # True = the sign-in page comes first; only the Admin / users of Sourcing > Login (and only if Active) can open the program


def _pw_row(win, text, var, show='*'):
    tk.Label(win, text=text, font=('Segoe UI', 9), fg=MUTED, bg='white').pack(anchor='w', padx=22)
    e = ttk.Entry(win, textvariable=var, show=show, width=32, font=('Segoe UI', 11)); e.pack(padx=22, pady=(0, 6)); return e


def signup_dialog(parent=None):
    """New user: User ID (ST.xxxxx), Name, Password -> a request that goes to the Admin."""
    win = _dialog('Sign up', parent); v_id, v_nm, v_pw, v_pc, err = (tk.StringVar() for _ in range(5)); first = None
    tk.Label(win, text='Sign up', font=('Segoe UI', 12, 'bold'), fg=INK, bg='white').pack(anchor='w', padx=22, pady=(16, 2))
    tk.Label(win, text='Use your Decibel User ID and the same password as in Decibel (the reports are downloaded with it).\nThe Admin must approve the request before you can sign in.',
             font=('Segoe UI', 9), fg=MUTED, bg='white', justify='left').pack(anchor='w', padx=22, pady=(0, 8))
    first = _pw_row(win, 'User ID  (ST.123456)', v_id, ''); _pw_row(win, 'Name', v_nm, ''); _pw_row(win, 'Password  (at least 4 characters)', v_pw); _pw_row(win, 'Confirm password', v_pc)
    tk.Label(win, textvariable=err, font=('Segoe UI', 9), fg=ERROR_RED, bg='white', wraplength=340, justify='left').pack(anchor='w', padx=22)

    def go(_e=None):
        try:
            uid, nm, p = uid_norm(v_id.get()), ' '.join(nz(v_nm.get()).split()), nz(v_pw.get())
            if not uid_ok(uid): err.set('The User ID must look like ST.123456'); return
            if len(nm) < 3: err.set('Enter your name'); return
            if len(p) < 4: err.set('The password needs at least 4 characters'); return
            if p != nz(v_pc.get()): err.set('The two passwords are different'); return
            ok, msg = users_signup(uid, nm, p)
        except Exception as e: err.set(f'Sign up error: {e}'); return
        if not ok: err.set(msg); return
        win.destroy(); messagebox.showinfo('Sign up', msg, parent=parent); log(f'Sign-up: {uid} ({nm})')
    bf = tk.Frame(win, bg='white'); bf.pack(anchor='e', padx=22, pady=14)
    ttk.Button(bf, text='Send request', style='Primary.TButton', command=go).pack(side='left'); ttk.Button(bf, text='Cancel', command=win.destroy).pack(side='left', padx=(8, 0))
    win.bind('<Return>', go); win.bind('<Escape>', lambda _e: win.destroy())
    _center(win, parent); win.grab_set(); first.focus_set(); root.wait_window(win)


def change_pw_dialog(parent=None, uid0=''):
    win = _dialog('Change password', parent); v_id, v_old, v_new, v_pc, err = tk.StringVar(value=uid0), tk.StringVar(), tk.StringVar(), tk.StringVar(), tk.StringVar()
    tk.Label(win, text='Change password', font=('Segoe UI', 12, 'bold'), fg=INK, bg='white').pack(anchor='w', padx=22, pady=(16, 2))
    tk.Label(win, text='Keep it the same as your Decibel password - the reports are downloaded with it.', font=('Segoe UI', 9), fg=MUTED, bg='white').pack(anchor='w', padx=22, pady=(0, 8))
    e0 = _pw_row(win, 'User ID', v_id, ''); eo = _pw_row(win, 'Old password', v_old); _pw_row(win, 'New password  (at least 4 characters)', v_new); _pw_row(win, 'Confirm new password', v_pc)
    if uid0: e0.state(['readonly'])
    tk.Label(win, textvariable=err, font=('Segoe UI', 9), fg=ERROR_RED, bg='white', wraplength=340, justify='left').pack(anchor='w', padx=22)

    def go(_e=None):
        try:
            uid, new = uid_norm(v_id.get()), nz(v_new.get())
            if not uid: err.set('Enter the User ID'); return
            if len(new) < 4: err.set('The new password needs at least 4 characters'); return
            if new != nz(v_pc.get()): err.set('The two new passwords are different'); return
            ok, msg = users_change_pw(uid, v_old.get(), new)
        except Exception as e: err.set(f'Error: {e}'); return
        if not ok: err.set(msg); return
        if SESSION.get('id') and ukey(SESSION['id']) == ukey(uid): cfg['dc_pass'] = v_new.get().strip(); dc_pass.set(v_new.get().strip())          # the running session keeps working with the new password
        win.destroy(); messagebox.showinfo('Change password', msg, parent=parent); log(f'Password changed: {uid}')
    bf = tk.Frame(win, bg='white'); bf.pack(anchor='e', padx=22, pady=14)
    ttk.Button(bf, text='Change password', style='Primary.TButton', command=go).pack(side='left'); ttk.Button(bf, text='Cancel', command=win.destroy).pack(side='left', padx=(8, 0))
    win.bind('<Return>', go); win.bind('<Escape>', lambda _e: win.destroy())
    _center(win, parent); win.grab_set(); (eo if uid0 else e0).focus_set(); root.wait_window(win)


def server_folder_dialog(parent=None, skip_key=False, relink=False):
    """Admin only (needs the reset key): sets the server folder on this PC - used for the very first set-up, or when the server is not reachable."""
    if not skip_key:
        key = simpledialog.askstring('Admin setup', 'Enter the reset key (or the Admin password of this PC)', show='*', parent=parent)
        if key is None: return False
        la = cfg.get('dc_admin_user') or {}
        if not (check_master(key) or (la.get('pw') and nz(la['pw']) == nz(key))): messagebox.showerror('Admin setup', 'Wrong key.', parent=parent); return False
    win = _dialog('Server folder', parent); v = tk.StringVar(value=shared_dir() if shared_is_set() else ''); res = {'ok': False}
    tk.Label(win, text='Server folder', font=('Segoe UI', 12, 'bold'), fg=INK, bg='white').pack(anchor='w', padx=22, pady=(16, 2))
    tk.Label(win, text='Path of the shared folder on the server, e.g.  \\\\\\\\SERVER\\\\LeaveUploaderData', font=('Segoe UI', 9), fg=MUTED, bg='white').pack(anchor='w', padx=22, pady=(0, 8))
    e = ttk.Entry(win, textvariable=v, width=48, font=('Segoe UI', 10)); e.pack(padx=22, pady=(0, 6))
    au, ap = tk.StringVar(value=share_login()[0]), tk.StringVar()
    tk.Label(win, text='Folder account (the Windows account that is allowed into the folder) - empty = the Windows login of this PC', font=('Segoe UI', 9), fg=MUTED, bg='white').pack(anchor='w', padx=22, pady=(4, 2))
    ttk.Entry(win, textvariable=au, width=48, font=('Segoe UI', 10)).pack(padx=22, pady=(0, 4))
    tk.Label(win, text='Password of the folder account (empty = keep the saved one)', font=('Segoe UI', 9), fg=MUTED, bg='white').pack(anchor='w', padx=22, pady=(2, 2))
    ttk.Entry(win, textvariable=ap, width=48, show='*', font=('Segoe UI', 10)).pack(padx=22, pady=(0, 6))

    def go(_e=None):
        old_pin = cfg.pop('server_id', None) if relink else None                      # relink: the registered folder has no user list any more -> register the folder again
        ok, msg = shared_apply(v.get(), au.get(), ap.get())
        if not ok and old_pin: cfg['server_id'] = old_pin; save_json(CFG_FILE, cfg)
        if ok: res['ok'] = True; win.destroy(); messagebox.showinfo('Server folder', msg, parent=parent)
        else: messagebox.showerror('Server folder', msg, parent=win)

    def browse():
        d = filedialog.askdirectory(parent=win, title='Server folder')
        if d: v.set(os.path.normpath(d))
    bf = tk.Frame(win, bg='white'); bf.pack(anchor='e', padx=22, pady=14)
    ttk.Button(bf, text='Save & connect', style='Primary.TButton', command=go).pack(side='left'); ttk.Button(bf, text='Browse', command=browse).pack(side='left', padx=8); ttk.Button(bf, text='Cancel', command=win.destroy).pack(side='left')
    win.bind('<Return>', go); win.bind('<Escape>', lambda _e: win.destroy())
    _center(win, parent); win.grab_set(); e.focus_set(); root.wait_window(win); return res['ok']


def admin_recover_dialog(parent):
    """Admin forgot the password (encrypted data): User ID + RECOVERY KEY + a new password."""
    uid = simpledialog.askstring('Forgot Admin password', 'Admin User ID (ST.xxxxx)', parent=parent)
    if not uid: return
    rk = simpledialog.askstring('Forgot Admin password', 'RECOVERY KEY (shown once when the data was encrypted)', parent=parent)
    if not rk: return
    p1 = simpledialog.askstring('Forgot Admin password', 'New password (at least 4 characters)', show='*', parent=parent)
    if not p1 or len(nz(p1)) < 4: return
    if simpledialog.askstring('Forgot Admin password', 'Confirm the new password', show='*', parent=parent) != p1: messagebox.showwarning('Forgot Admin password', 'The two passwords are different.', parent=parent); return
    try: ok, msg = admin_recover(uid_norm(uid), rk, nz(p1))
    except Exception as e: ok, msg = False, f'Error: {e}'
    (messagebox.showinfo if ok else messagebox.showerror)('Forgot Admin password', msg, parent=parent)


def decibel_login_gate():
    """Sign-in window shown when the exe opens. Users sign up here, the Admin approves them (Sourcing > Login); the same sign-in then works on every PC that uses the shared data folder."""
    if not LOGIN_REQUIRED: return True                                           # (kept for testing only - the release has LOGIN_REQUIRED = True)
    share_connect()
    problem = setup_import() or auto_link()
    if not shared_is_set(): problem = 'This PC is not set up yet. Ask the Admin for the setup (Install.bat / LeaveUploader_Setup.lus) and run it.'
    else:
        server_follow_all()                                                       # the Admin moved the server folder -> follow it
        _ok, _m = server_check()
        if not _ok: problem = (problem + ' ' if problem else '') + _m
    win = tk.Toplevel(root); win.title('Leave Uploader - Sign in'); win.configure(bg=BG); win.resizable(False, False)
    try: win.iconphoto(True, *(_lp_icons or [logo]))
    except Exception: pass
    try:
        if LP_ICO: win.iconbitmap(LP_ICO)                                          # LP icon on the taskbar while the sign-in page is open
    except Exception: pass
    W, H = 620, 690
    win.geometry(f'{W}x{H}+{max(0, (win.winfo_screenwidth() - W) // 2)}+{max(0, (win.winfo_screenheight() - H) // 4)}')
    res, tries = {'ok': False}, [0]
    uid, pw, err, show, where = tk.StringVar(), tk.StringVar(), tk.StringVar(value=problem), tk.BooleanVar(value=False), tk.StringVar()
    hd_ = tk.Frame(win, bg='white'); hd_.pack(fill='x')                          # same header as the main window: logo + title
    if logo: tk.Label(hd_, image=logo, bg='white').pack(side='left', padx=(18, 14), pady=4)
    tb_ = tk.Frame(hd_, bg='white'); tb_.pack(side='left', pady=6)
    tk.Label(tb_, text='Leave Uploader', font=('Segoe UI', 21, 'bold'), fg=INK, bg='white').pack(anchor='w')
    tk.Label(tb_, text='Servis Tyres  |  Leave posting and Decibel verification', font=('Segoe UI', 9), fg=MUTED, bg='white').pack(anchor='w')
    tk.Frame(win, bg=PRIMARY, height=4).pack(fill='x')
    tk.Label(win, text='Sign in', font=('Segoe UI', 16, 'bold'), fg=INK, bg=BG).pack(pady=(30, 2))
    tk.Label(win, text='Use your User ID (ST.xxxxx) and Password to open the program', font=('Segoe UI', 9), fg=MUTED, bg=BG).pack(pady=(0, 14))
    outer, card = make_card(win, None, px=26, py=22); outer.pack(padx=70, fill='x')
    tk.Label(card, text='User ID', font=FB, fg=INK, bg='white').pack(anchor='w')
    e1 = ttk.Entry(card, textvariable=uid, font=('Segoe UI', 11)); e1.pack(fill='x', pady=(4, 14), ipady=3)
    tk.Label(card, text='Password', font=FB, fg=INK, bg='white').pack(anchor='w')
    e2 = ttk.Entry(card, textvariable=pw, font=('Segoe UI', 11), show='*'); e2.pack(fill='x', pady=(4, 6), ipady=3)
    tk.Checkbutton(card, text='Show password', variable=show, bg='white', activebackground='white', fg=MUTED, font=('Segoe UI', 9), bd=0, highlightthickness=0,
                   command=lambda: e2.config(show='' if show.get() else '*')).pack(anchor='w')
    tk.Label(card, textvariable=err, font=('Segoe UI', 9), fg=ERROR_RED, bg='white', wraplength=400, justify='left').pack(anchor='w', pady=(8, 0))

    def _go():
        u, p = uid_norm(uid.get()), nz(pw.get())
        if not shared_is_set():
            la = cfg.get('dc_admin_user') or {}                                  # the Admin of the older version signs in once with his old User ID / Password and chooses the server folder
            if u and p and la.get('id') and ukey(la['id']) == ukey(u) and nz(la.get('pw')) == p:
                if not server_folder_dialog(win, skip_key=True): err.set('The server folder was not set. It is needed once on this PC.'); return
                err.set('')
            else: err.set('This PC is not set up yet. Ask the Admin for the setup.'); return
        if not u or not p: err.set('Enter the User ID and the Password'); return
        _ok, _m = server_check()                                                 # the registered server folder must be reachable - no other folder, no sign-in without it
        if not _ok: err.set(_m); return
        rec, why, note = users_signin(u, p)
        if rec is None:
            if why == 'unknown': err.set(f'The User ID \"{u}\" is not registered. Press \"Sign up\" - the Admin has to approve it.'); return
            if why == 'pending': err.set('Your sign-up request is still waiting for the Admin. Try again after the Admin approved it.'); return
            if why == 'rejected': err.set('Your sign-up request was rejected by the Admin. You can Sign up again or ask the Admin.'); return
            tries[0] += 1
            if tries[0] >= 5: win.destroy(); return                              # 5 wrong tries: the program closes
            err.set(f'Wrong password for {u}  ({5 - tries[0]} tries left).'); pw.set(''); e2.focus_set(); return
        is_adm = rec.get('role') == 'admin'
        if note: messagebox.showinfo('Recovery key', note, parent=win)
        if rec.get('status') == 'pending': err.set('Your sign-up request is still waiting for the Admin. Try again after the Admin approved it.'); return
        if rec.get('status') == 'rejected': err.set('Your sign-up request was rejected by the Admin. You can Sign up again or ask the Admin.'); return
        if not is_adm and not rec.get('active', True): err.set('This user is switched off by the Admin (Active is not ticked)'); return
        raw = pw.get().strip()
        SESSION.update(id=rec['id'], name=rec.get('name', ''), admin=is_adm); cfg['dc_user'], cfg['dc_pass'] = rec['id'], raw; dc_user.set(rec['id']); dc_pass.set(raw)
        LIST['refused'] = None; res['ok'] = True; log(f'Signed in: {rec["id"]}' + (' (Admin)' if is_adm else '')); win.destroy()

    def go(_e=None):
        try: _go()
        except Exception as e: err.set(f'Sign-in error: {e}')                    # never fails silently
    bf_ = tk.Frame(card, bg='white'); bf_.pack(fill='x', pady=(14, 0))
    ttk.Button(bf_, text='Sign In', style='Primary.TButton', command=go).pack(side='right')
    ttk.Button(bf_, text='Exit', command=win.destroy).pack(side='right', padx=(0, 8))
    tk.Frame(card, bg=LINE, height=1).pack(fill='x', pady=(16, 10))
    lk = tk.Frame(card, bg='white'); lk.pack(fill='x')

    def need_dir():
        if not shared_is_set(): err.set('This PC is not set up yet. Ask the Admin for the setup (Install.bat / LeaveUploader_Setup.lus).'); return True
        _ok, _m = server_check()
        if not _ok: err.set(_m); return True
        return False
    ttk.Button(lk, text='Sign up (new user)', command=lambda: None if need_dir() else signup_dialog(win)).pack(side='left')
    ttk.Button(lk, text='Change password', command=lambda: None if need_dir() else change_pw_dialog(win, uid_norm(uid.get()) if uid_ok(uid_norm(uid.get())) else '')).pack(side='left', padx=8)
    tk.Label(win, text='New here? Press Sign up. The Admin approves your request, then you can sign in on any PC.', font=('Segoe UI', 9), fg=MUTED, bg=BG).pack(pady=(14, 0))
    if not shared_is_set() or SRV_LAST['code'] == 'S2': ttk.Button(win, text='Admin setup', command=lambda: (server_folder_dialog(win, relink=SRV_LAST['code'] == 'S2'), err.set(''))).pack(pady=(14, 0))     # only while the PC is not connected; needs the reset key
    ttk.Button(win, text='Forgot Admin password', command=lambda: admin_recover_dialog(win)).pack(pady=(6, 0))
    win.bind('<Return>', go); win.bind('<Escape>', lambda _e: win.destroy()); win.protocol('WM_DELETE_WINDOW', win.destroy)
    win.lift(); win.attributes('-topmost', True); win.after(300, lambda: win.attributes('-topmost', False)); win.after(100, lambda: set_win_icon(win)); win.grab_set(); e1.focus_force()
    root.wait_window(win)
    return res['ok']


# ===== PC 2 backup: live copy + timed snapshots + automatic put-back, Admin-first sign-in, Dashboard-only for users, e-mail with all folder files =====
BK_FILES = ('keys.json', 'users.json', 'mail_state.json', 'paid_ot.json')
BK_PENDING, BK_SEEN, BK_CACHE, BK_STATUS = set(), set(), {'t': 0.0, 'v': None}, {'live': '', 'snap': '', 'err': ''}
BK_DEFAULT = {'dir': '', 'min': 30, 'keep': 30}


def bk_conf():
    """Backup settings the Admin saved (shared by every PC through the user file); this PC's own copy is used when the user file cannot be read."""
    c = dict(BK_DEFAULT); c.update(cfg.get('bk') or {})
    if time.time() - BK_CACHE['t'] > 30:
        BK_CACHE['t'] = time.time()
        try:
            s = (users_read().get('settings') or {}).get('bk')
            if s: BK_CACHE['v'] = s; cfg['bk'] = s; save_json(CFG_FILE, cfg)
        except Exception: pass
    c.update(BK_CACHE['v'] or {})
    return c


def bk_dir():
    d = (bk_conf().get('dir') or '').strip()
    return os.path.join(d, 'Data') if d else ''


def _bk_read(path):
    try:
        with open(path, 'rb') as f: return f.read()
    except OSError: return None


def _bk_write(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + '.tmp'
    with open(tmp, 'wb') as f: f.write(data)
    try: os.replace(tmp, path)
    except OSError:                                          # no right to rename / delete on the share: write straight into the file
        with open(path, 'wb') as f: f.write(data)
        try: os.remove(tmp)
        except OSError: pass


def bk_test(d):
    """(True, '') when this PC can write into the folder and read it back."""
    try:
        t = os.path.join(d, 'Data', '.test_' + socket.gethostname())
        _bk_write(t, b'ok')
        if _bk_read(t) != b'ok': return False, 'the test file could not be read back'
        os.remove(t); return True, ''
    except Exception as e: return False, str(e)


def bk_push(name):
    d = bk_dir()
    try:
        data = _bk_read(os.path.join(shared_dir(), name))
        if d and data is not None: _bk_write(os.path.join(d, name), data); BK_STATUS.update(live=_now(), err='')
        BK_PENDING.discard(name)
    except Exception as e:
        BK_PENDING.add(name); BK_STATUS['err'] = f'backup folder not reachable: {e}'; log(f'backup of {name} pending: {e}')


def bk_check(name):
    d = bk_dir()
    if not d: return
    path = os.path.join(shared_dir(), name)
    if name in BK_PENDING: return bk_push(name)
    bpath = os.path.join(d, name)
    backup, local = _bk_read(bpath), _bk_read(path)
    if backup is None:
        if local is not None: _bk_write(bpath, local)        # first time: make the backup
        return
    if local == backup: return
    time.sleep(10)                                           # time for the program's own write to reach the backup
    backup, local = _bk_read(bpath), _bk_read(path)
    if name in BK_PENDING or local == backup or backup is None: return
    with _FLock(path): _bk_write(path, backup)
    log(f'{name} was changed outside the program - the last saved copy was put back')
    _tamper_note(path, f'{name} changed outside the program - restored from the backup folder')


def bk_activity():
    d = bk_dir()
    if not d: return
    name = 'activity.jsonl'; path = os.path.join(shared_dir(), name); bpath = os.path.join(d, name)
    ok = (lambda l: l.strip() and b'"n"' in l and b'"c"' in l) if _crypto_on() else (lambda l: l.strip())
    backup = (_bk_read(bpath) or b'').splitlines()
    with _FLock(path):
        local = (_bk_read(path) or b'').splitlines()
        seen = set(backup)
        merged = backup + [l for l in local if ok(l) and l not in seen]      # deleted lines come back, hand-written lines go
        if merged != local: _bk_write(path, b'\n'.join(merged) + b'\n')
    if merged != backup: _bk_write(bpath, b'\n'.join(merged) + b'\n')


def bk_restore_missing(startup=False):
    d = bk_dir()
    if not d: return
    for n in ('keys.json', 'users.json', 'mail_state.json', 'paid_ot.json', 'activity.jsonl'):     # keys.json first
        path = os.path.join(shared_dir(), n)                  # shared_dir() makes the folder again
        if os.path.isfile(path): BK_SEEN.add(n); continue
        if not startup and n not in BK_SEEN: continue
        try:
            data = _bk_read(os.path.join(d, n))
            if data is None: continue
            _bk_write(path, data); BK_SEEN.add(n); log(f'{n} was missing - restored from the backup folder')
        except Exception as e: log(f'restore {n}: {e}')


def _bk_sig():
    h = hashlib.sha1()
    for r, ds, fs in os.walk(shared_dir()):
        ds[:] = [x for x in ds if x != 'Snapshots']
        for f in sorted(fs):
            try: s = os.stat(os.path.join(r, f)); h.update(f'{r}|{f}|{s.st_size}|{int(s.st_mtime)}'.encode())
            except OSError: pass
    return h.hexdigest()


def bk_snapshot(force=False):
    """A dated copy of the WHOLE data folder (every file) in <backup folder>\\Snapshots. Taken every N minutes (set by the Admin) when something changed."""
    c = bk_conf(); root_dir = (c.get('dir') or '').strip()
    if not root_dir: return ''
    snaps, fmt = os.path.join(root_dir, 'Snapshots'), '%Y-%m-%d_%H%M'
    os.makedirs(snaps, exist_ok=True)
    names = sorted(n for n in os.listdir(snaps) if re.match(r'^\d{4}-\d\d-\d\d_\d{4}$', n))
    cutoff = datetime.now() - timedelta(days=int(c.get('keep', 30)))
    for n in names:
        try:
            if datetime.strptime(n, fmt) < cutoff: shutil.rmtree(os.path.join(snaps, n), ignore_errors=True)       # older than the days set by the Admin
        except ValueError: pass
    names = [n for n in names if os.path.isdir(os.path.join(snaps, n))]
    if names and not force:
        try:
            if datetime.now() - datetime.strptime(names[-1], fmt) < timedelta(minutes=int(c.get('min', 30))): return ''
        except ValueError: pass
    for f in BK_FILES: bk_check(f)                                   # a changed file is put back BEFORE it is copied
    sig, sigf = _bk_sig(), os.path.join(snaps, '.last_sig')
    if not force and _bk_read(sigf) == sig.encode(): return ''       # nothing changed since the last snapshot
    dest = os.path.join(snaps, datetime.now().strftime(fmt))
    try: os.mkdir(dest)
    except FileExistsError:
        if not force: return ''                                      # another PC took this minute
    shutil.copytree(shared_dir(), dest, dirs_exist_ok=True, ignore=shutil.ignore_patterns('*.tmp', '*.lock', '*.lck', 'Snapshots'))
    _bk_write(sigf, sig.encode())
    BK_STATUS.update(snap=os.path.basename(dest), err=''); log(f'backup snapshot saved: {dest}')
    return dest


def bk_full_backup():
    """'Back up now': live copy checked, then a snapshot right away."""
    for f in BK_FILES: bk_check(f)
    bk_activity(); return bk_snapshot(True)


def _bk_hook(fn_name, pick):
    orig = globals()[fn_name]
    def wrapped(*a, **k):
        r = orig(*a, **k)
        try: name = pick(*a)
        except Exception: name = None
        if name in BK_FILES: threading.Thread(target=bk_push, args=(name,), daemon=True).start()
        return r
    globals()[fn_name] = wrapped


_bk_hook('_write_file', lambda p, d: os.path.basename(p))
_bk_hook('_keys_write', lambda k: 'keys.json')
_bk_hook('_mail_save', lambda p, s: os.path.basename(p))


def bk_guard_loop():
    n = 0
    while not STOP.is_set():
        try:
            if bk_dir():
                for f in BK_FILES: bk_check(f)
                if n % 4 == 0: bk_activity(); bk_snapshot()
        except Exception as e: BK_STATUS['err'] = f'backup folder not reachable: {e}'; log(f'backup check: {e}')
        n += 1; STOP.wait(15)


def bk_missing_loop():
    while not STOP.is_set():
        STOP.wait(5)
        try: bk_restore_missing()
        except Exception as e: log(f'backup restore: {e}')


# ---- Backup settings (Admin): folder, snapshot time, keep days
def bk_browse():
    d = filedialog.askdirectory(parent=root, title='Backup folder (a folder on PC 2)')
    if d: bk_dir_v.set(os.path.normpath(d))


def _net_view(args):
    import subprocess
    r = subprocess.run(['net', 'view'] + args, capture_output=True, text=True, timeout=25, creationflags=0x08000000)
    return (r.stdout or '') + (r.stderr or '')


def bk_search_dialog():
    win = _dialog('Search PCs on the network', root); st = {'pc': ''}
    tk.Label(win, text='Double-click the PC, then the shared folder.', font=('Segoe UI', 10, 'bold'), fg=INK, bg='white').pack(anchor='w', padx=18, pady=(14, 4))
    lb = tk.Listbox(win, width=52, height=12, font=('Segoe UI', 10)); lb.pack(padx=18, pady=4)
    msg = tk.StringVar(); tk.Label(win, textvariable=msg, font=('Segoe UI', 9), fg=MUTED, bg='white', wraplength=380, justify='left').pack(anchor='w', padx=18)

    def load_pcs():
        st['pc'] = ''; lb.delete(0, 'end'); msg.set('Searching ...'); win.update_idletasks()
        try:
            pcs = re.findall(r'^\\\\(\S+)', _net_view([]), re.M)
            for p in pcs: lb.insert('end', p)
            msg.set('' if pcs else 'No PC was found automatically. Close this window and use Browse, or type the path (like \\\\PC-NAME\\FolderName).')
        except Exception as e: msg.set(f'The search failed ({e}). Use Browse or type the path.')

    def load_shares(pc):
        msg.set(f'Folders shared by {pc} ...'); win.update_idletasks()
        try:
            sh = re.findall(r'^(\S.*?)\s{2,}Disk', _net_view([f'\\\\{pc}', '/all']), re.M)
            if not sh: msg.set(f'No shared folder is visible on {pc} (or this PC may not enter it).'); return
            st['pc'] = pc; lb.delete(0, 'end')
            for s in sh: lb.insert('end', s.strip())
            msg.set(f'Double-click the folder on {pc}.')
        except Exception as e: msg.set(f'Could not read {pc}: {e}')

    def pick(_e=None):
        sel = lb.curselection()
        if not sel: return
        v = lb.get(sel[0])
        if not st['pc']: load_shares(v)
        else: bk_dir_v.set(f'\\\\{st["pc"]}\\{v}'); win.destroy()
    lb.bind('<Double-Button-1>', pick)
    bf = tk.Frame(win, bg='white'); bf.pack(anchor='e', padx=18, pady=12)
    ttk.Button(bf, text='Search again', command=load_pcs).pack(side='left'); ttk.Button(bf, text='Close', command=win.destroy).pack(side='left', padx=(8, 0))
    _center(win, root); win.after(150, load_pcs); win.grab_set()


def ui_bk_save():
    if not SESSION.get('admin'): messagebox.showinfo('Backup', 'Only the Admin can change the backup settings.', parent=root); return
    d = os.path.normpath(bk_dir_v.get().strip()) if bk_dir_v.get().strip() else ''
    try:
        m, k = int(bk_min_v.get()), int(bk_keep_v.get())
        if not (1 <= m <= 1440 and 1 <= k <= 365): raise ValueError
    except ValueError: messagebox.showwarning('Backup', 'Snapshot every: 1 - 1440 minutes.   Keep: 1 - 365 days.', parent=root); return
    if d:
        ok, why = bk_test(d)
        if not ok: messagebox.showerror('Backup folder', f'This folder cannot be used:\n{why}\n\nGive the Windows account of this PC the right to write in it (Sharing + Security).', parent=root); return
    conf = {'dir': d, 'min': m, 'keep': k}
    try: users_update(lambda doc: doc.setdefault('settings', {}).__setitem__('bk', conf))
    except Exception as e: messagebox.showerror('Backup', f'Could not save: {e}', parent=root); return
    cfg['bk'] = conf; save_json(CFG_FILE, cfg); BK_CACHE.update(t=time.time(), v=conf)
    log(f'Backup settings saved by {SESSION.get("id", "")}: {d} / every {m} min / keep {k} days')
    bk_msg_v.set('Saved. Every PC uses these settings.' if d else 'Saved. The backup is switched off (no folder).')
    if d: threading.Thread(target=lambda: (bk_check('keys.json'), bk_check('users.json'), bk_check('mail_state.json'), bk_activity()), daemon=True).start()


def ui_bk_now():
    if not bk_dir(): messagebox.showinfo('Backup', 'Choose the backup folder and press Save first.', parent=root); return
    bk_msg_v.set('Backing up ...')
    def run():
        try: r = bk_full_backup(); root.after(0, lambda: bk_msg_v.set('Backup done.' + (f'  Snapshot: {os.path.basename(r)}' if r else '')))
        except Exception as e:
            err = str(e); root.after(0, lambda: bk_msg_v.set(f'Backup failed: {err}'))
    threading.Thread(target=run, daemon=True).start()


def _bk_ui_tick():
    try:
        if not bk_msg_v.get().startswith(('Backing', 'Saved', 'Backup done', 'Backup failed')) or not SESSION.get('admin'):
            c = bk_conf(); t = 'Backup folder not set - the Admin chooses it in Sourcing > Login.' if not c.get('dir') else f"Live copy: {BK_STATUS['live'] or '-'}   Last snapshot: {BK_STATUS['snap'] or '-'}" + (f"   !  {BK_STATUS['err']}" if BK_STATUS['err'] else '')
            bk_msg_v.set(t)
    except Exception: pass
    root.after(5000, _bk_ui_tick)


# ---- Admin first: nobody else can sign in on this PC until an Admin has signed in
ADMIN_SEEN = [None]                      # the day (this program run) on which an Admin signed in
_users_signin_orig = users_signin


def users_signin(uid, pw):
    """Nobody except the Admin can sign in on a day until an Admin has signed in - on ANY PC (the day is stored inside the encrypted user file)."""
    rec, why, note = _users_signin_orig(uid, pw)
    if rec is not None and rec.get('status') == 'approved':
        today = date.today().isoformat()
        if rec.get('role') == 'admin':
            ADMIN_SEEN[0] = today
            try: users_update(lambda d: d.setdefault('settings', {}).__setitem__('admin_day', {'date': today, 'by': rec.get('id', ''), 'pc': socket.gethostname(), 'at': _now()}))
            except Exception as e: log(f'Admin sign-in of the day not stored: {e}')
        elif ADMIN_SEEN[0] != today:
            try: ok = ((users_read().get('settings') or {}).get('admin_day') or {}).get('date') == today
            except Exception: ok = False
            if ok: ADMIN_SEEN[0] = today
            else:
                CRY['dk'] = None                                   # data key stays closed
                raise RuntimeError('The Admin has not signed in yet today. Please ask the Admin to sign in first (on any PC), then you can sign in.')
    return rec, why, note


# ---- Users (not Admin) see only the Dashboard; the Sourcing tab is for the Admin
def _apply_role_tabs():
    try:
        if SESSION.get('admin'):
            if str(nb.tab(tab_rep, 'state')) == 'hidden': nb.add(tab_rep)
        else:
            if str(nb.tab(tab_rep, 'state')) != 'hidden':
                nb.select(tab_dash); TAB['cur'] = nb.select(); nb.hide(tab_rep)
    except Exception: pass


_users_refresh_orig = users_refresh


BK_UI = {'loaded': False}


def users_refresh():
    _users_refresh_orig(); _apply_role_tabs()
    try:
        if SESSION.get('admin') and not BK_UI['loaded']:
            c = bk_conf(); bk_dir_v.set(c.get('dir', '')); bk_min_v.set(str(c.get('min', 30))); bk_keep_v.set(str(c.get('keep', 30))); BK_UI['loaded'] = True
        elif not SESSION.get('admin'): BK_UI['loaded'] = False
    except Exception: pass


# ---- E-mail: the data backup of the daily mail = EVERY file of the data folder (keys, users, mail state, activity, .bak copies, the daily Backup folder, tamper log)
def data_backup_attach():
    import zipfile
    if not _crypto_on(): return [], '\nData backup: not attached (the data folder is not encrypted yet).\n'
    base = shared_dir(); files = []
    for r, ds, fs in os.walk(base):
        ds[:] = [x for x in ds if x != 'Snapshots']
        for f in fs:
            if not f.lower().endswith(('.tmp', '.lock', '.lck')): files.append(os.path.relpath(os.path.join(r, f), base))
    files.sort(key=lambda p: (p != 'keys.json', p.count(os.sep), p))

    def build(parts):
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
            for rel in parts: z.write(os.path.join(base, rel), rel)
        return buf.getvalue()
    data, note = build(files), ''
    if len(data) > 18 * 1024 * 1024:
        files = [p for p in files if os.sep not in p]; data, note = build(files), ' (the daily Backup sub-folder was left out - too big for e-mail)'
    if len(data) > 18 * 1024 * 1024:
        files = [p for p in files if p != 'activity.jsonl']; data, note = build(files), ' (activity.jsonl was left out - too big for e-mail, back it up from the folder)'
    if len(data) > 18 * 1024 * 1024: return [], '\nData backup: not attached (too big for e-mail).\n'
    return [(f'LeaveUploader_Data_Backup_{date.today():%Y%m%d}.zip', data)], f'\nData backup (encrypted): {len(files)} file(s) of the data folder are attached{note}.\n' + 'Files: ' + ', '.join(files[:25]) + ('' if len(files) <= 25 else ' ...') + '\nKeep this mail: it is the copy if the Data folder is ever deleted.\n'


# ===== Paid OT file (no CPL entitlement for paid overtime), Status Board on the Dashboard, automatic downloads, encryption helpers =====
def crypto_diag():
    """Why encryption cannot be used here (one line for the Admin)."""
    try: from cryptography.hazmat.primitives.ciphers.aead import AESGCM  # noqa: F401
    except Exception as e: return f'AES-GCM is not available ({e})'
    try: from cryptography.hazmat.primitives.asymmetric.x25519 import X25519PrivateKey  # noqa: F401
    except Exception as e: return f'X25519 is not available ({e})'
    if not hasattr(hashlib, 'scrypt'): return "the Python of this exe has no scrypt (hashlib.scrypt) - build the exe with a Python that includes OpenSSL"
    return 'unknown reason - see the log file'


def ui_encrypt_now():
    if not SESSION.get('admin'): messagebox.showinfo('Encryption', 'Only the Admin can do this.', parent=root); return
    if _crypto_on(): messagebox.showinfo('Encryption', 'The data folder is already encrypted.', parent=root); return
    if not _crypto_ok(): messagebox.showerror('Encryption', 'Encryption is not available here: ' + crypto_diag(), parent=root); return
    if not messagebox.askyesno('Encrypt data folder', 'Every file of the data folder (users, records, mail state ...) will be encrypted now.\n\nMake sure nobody else is using the program on another PC.\n\nContinue?', parent=root): return
    pw = simpledialog.askstring('Encrypt data folder', 'Enter your Admin password to confirm:', show='*', parent=root)
    if not pw: return
    try:
        d = users_read(); rec = d['users'].get(ukey(SESSION.get('id', '')))
        if not rec or rec.get('role') != 'admin' or not _pw_ok(rec, pw): messagebox.showerror('Encryption', 'Wrong password.', parent=root); return
        rkey = crypto_migrate(rec['id'], pw, d)
    except Exception as e:
        log(f'Encryption of the data failed: {e}'); CRY['dk'] = None
        messagebox.showerror('Encryption', f'The data folder could not be encrypted:\n{e}\n\nPlease send the log file to the program owner.', parent=root); return
    try: root.clipboard_clear(); root.clipboard_append(rkey)
    except Exception: pass
    messagebox.showinfo('Encrypted', 'All data in the server folder is encrypted now. From now on everybody opens it with his own password.\n\nRECOVERY KEY - write it down and keep it safe (it is also copied to the clipboard).\nIt is the only way back if the Admin password is forgotten:\n\n' + rkey, parent=root)
    users_refresh()


# ---- Paid OT file: Emp ID | Attendance Date | Calculated OverTime. A paid overtime of an employee on a date gets NO CPL balance entitlement.
PAID_NAME = 'paid_ot.json'
PAID = {'sig': None, 'rows': [], 'keys': set(), 'meta': {}}


def paid_path(): return os.path.join(shared_dir(), PAID_NAME)


def paid_ot_load(force=False):
    p = paid_path()
    try: st = os.stat(p); sig = (st.st_mtime_ns, st.st_size)
    except OSError: PAID.update(sig=None, rows=[], keys=set(), meta={}); return PAID
    if not force and PAID['sig'] == sig: return PAID
    d = _read_file(p)
    if d is None: raise ValueError('The Paid OT list of the data folder is damaged or was changed - it was not used. The Admin has to load the Paid OT file again.')
    rows = d.get('rows') or []
    PAID.update(sig=sig, rows=rows, meta=d.get('meta') or {}, keys={lp_key(r[0], date.fromisoformat(r[1])) for r in rows})
    return PAID


def paid_ot_is(emp, d):
    """True when this employee's overtime of that date is in the Paid OT list."""
    return bool(d) and lp_key(lu_cell(emp).upper(), d) in paid_ot_load()['keys']


def _ot_txt(v):
    import datetime as _dtm
    if isinstance(v, (_dtm.datetime, _dtm.time)): return v.strftime('%H:%M')
    if isinstance(v, (int, float)) and 0 <= v < 1: m = round(v * 1440); return f'{m // 60:02d}:{m % 60:02d}'
    s = lu_cell(v); m = re.match(r'^(\d{1,3}):(\d{2})', s)
    if m: return f'{int(m[1]):02d}:{m[2]}'
    try: f = float(s)                                                  # an Excel time / duration arrives as a fraction of a day (0.338 = 08:07)
    except ValueError: return s
    if 0 <= f < 10: mm = round(f * 1440); return f'{mm // 60:02d}:{mm % 60:02d}'
    return s


def paid_ot_parse(path):
    """-> (rows [emp, 'YYYY-MM-DD', 'HH:MM'], number of rows skipped)."""
    reader = iter_rows(path)
    try: raw = [list(r) for r in reader]
    finally:
        try: reader.close()
        except Exception: pass
    raw = [r for r in raw if any(str(c if c is not None else '').strip() for c in r)]
    if not raw: raise ValueError('the file is empty')
    head = [lu_cell(c).lower() for c in raw[0]]

    def col(key, default):
        return next((i for i, h in enumerate(head) if key in h), default)
    ci, cd = col('emp', 0), col('date', 1); co = col('over', col('ot', 2))
    start = 0 if (lp_date(raw[0][cd] if cd < len(raw[0]) else '') and not any('date' in h for h in head)) else 1
    out, skipped = {}, 0
    for r in raw[start:]:
        r = list(r) + [''] * 3
        emp, d = lu_cell(r[ci]).upper(), lp_date(r[cd])
        if not emp or not d: skipped += 1; continue
        out[(emp, d.isoformat())] = [emp, d.isoformat(), _ot_txt(r[co])]
    return list(out.values()), skipped


def paid_ot_save(new_rows, replace):
    p = paid_path(); cur = {}
    with _FLock(p):
        if not replace:
            for r in paid_ot_load(True)['rows']: cur[(r[0], r[1])] = r
        added = changed = 0
        for r in new_rows:
            k = (r[0], r[1])
            if k in cur: changed += cur[k][2] != r[2]
            else: added += 1
            cur[k] = r
        rows = sorted(cur.values(), key=lambda r: (r[1], r[0]))
        _write_file(p, {'rows': rows, 'meta': {'updated': _now(), 'by': SESSION.get('id', ''), 'pc': socket.gethostname(), 'count': len(rows)}})
    paid_ot_load(True)
    return added, changed, len(rows)


def ui_paid_ot():
    path = filedialog.askopenfilename(parent=root, title='Choose the processed overtime file (Excel / CSV)', filetypes=[('Excel / CSV', '*.xlsx *.xls *.csv'), ('All files', '*.*')])
    if not path: return
    try: rows, skipped = paid_ot_parse(path)
    except Exception as e: messagebox.showerror('Paid OT file', f'The file could not be read:\n{e}', parent=root); return
    if not rows: messagebox.showwarning('Paid OT file', 'No valid row found.\n\nColumns: Emp ID, Attendance Date, Calculated OverTime.', parent=root); return
    try: cur = len(paid_ot_load(True)['rows'])
    except Exception: cur = 0
    d1, d2 = min(r[1] for r in rows), max(r[1] for r in rows)
    msg = f'{len(rows)} paid overtime row(s) found  ({d1} to {d2})' + (f', {skipped} row(s) without a valid Emp ID / date were skipped' if skipped else '') + '.\n\n'
    if cur:
        a = messagebox.askyesnocancel('Paid OT file', msg + f'The list holds {cur} row(s) now.\n\nYes = ADD these rows to the list\nNo = REPLACE the whole list with this file\nCancel = do nothing', parent=root)
        if a is None: return
        replace = not a
    else:
        if not messagebox.askyesno('Paid OT file', msg + 'Load these rows?', parent=root): return
        replace = False
    try: added, changed, total = paid_ot_save(rows, replace)
    except Exception as e: messagebox.showerror('Paid OT file', f'The list could not be saved:\n{e}', parent=root); return
    log(f'Paid OT file {os.path.basename(path)}: {added} new, {changed} changed, {total} in the list ({"replaced" if replace else "added"}) by {SESSION.get("id", "")}')
    _dboard_update()
    messagebox.showinfo('Paid OT file', f'Paid OT list updated:  {added} new, {changed} changed.  Total {total} row(s).\n\nFrom now on no CPL balance is opened for these employees on these dates.', parent=root)


# ---- Paid OT file button: Sourcing tab, "Verification reports" card
tk.Frame(v1, bg=LINE, height=1).pack(fill='x', pady=(10, 8))
_pr = tk.Frame(v1, bg='white'); _pr.pack(fill='x')
tk.Label(_pr, text='Paid OT file', font=FB, fg=INK, bg='white', width=14, anchor='w').pack(side='left')
_pob = ttk.Button(_pr, text='Update Paid OT File', command=ui_paid_ot); _pob.pack(side='left'); ADMIN_W.add(str(_pob))
po_msg_v = tk.StringVar(); tk.Label(_pr, textvariable=po_msg_v, font=('Segoe UI', 9), fg=MUTED, bg='white', anchor='w', justify='left').pack(side='left', padx=(14, 0))
note(v1, 'Excel / CSV with the columns  Emp ID | Attendance Date | Calculated OverTime  (the processed overtime). For an employee and a date that are in this list NO CPL balance entitlement is opened; '
         'the row goes to the rejection file ("Overtime already paid"). The list is kept encrypted in the shared data folder, so every PC uses the same one.').pack(anchor='w', pady=(6, 0))


# ---- Status Board: ONE line at the bottom of the Dashboard (fixed): Work Hour report, Leave Balance report, Paid OT
def _po_status():
    try: st = paid_ot_load()
    except Exception as e: return '-', '\u274c', ERROR_RED, str(e)
    rows = st['rows']
    if not rows: return '-', '\u274c', ERROR_RED, 'No Paid OT file loaded yet - the Admin loads it in Sourcing > Verification reports (until then paid overtime is not blocked).'
    try: when = f'{datetime.fromtimestamp(os.path.getmtime(paid_path())):%d %b %Y %H:%M}'
    except OSError: when = '-'
    return when, '\u2714', GREEN, f"Updated: {len(rows):,} paid overtime record(s), {min(r[1] for r in rows)} to {max(r[1] for r in rows)}"


db_o = tk.Frame(tab_dash, bg='white', highlightbackground=LINE, highlightthickness=1)
try: db_o.pack(side='bottom', fill='x', padx=14, pady=(4, 8), before=tab_dash.pack_slaves()[0])
except Exception: db_o.pack(side='bottom', fill='x', padx=14, pady=(4, 8))
db_b = tk.Frame(db_o, bg='white'); db_b.pack(fill='x', padx=10, pady=5)
tk.Label(db_b, text='Status Board', font=FB, fg=INK, bg='white').pack(side='left', padx=(0, 6))
DBOARD, _TIP = {}, {'w': None}


def _tip_show(widget, text):
    _tip_hide()
    try:
        w = tk.Toplevel(root); w.wm_overrideredirect(True); w.wm_geometry(f'+{widget.winfo_rootx()}+{widget.winfo_rooty() - 34}')
        tk.Label(w, text=text, font=('Segoe UI', 9), bg='#fffbe6', fg=INK, relief='solid', bd=1, padx=6, pady=3, wraplength=520, justify='left').pack(); _TIP['w'] = w
    except Exception: pass


def _tip_hide(_e=None):
    try:
        if _TIP['w']: _TIP['w'].destroy()
    except Exception: pass
    _TIP['w'] = None


for _k, _n in (('WH', 'Work Hour Report'), ('LB', 'Leave Balance Report'), ('PO', 'Paid OT')):
    tk.Label(db_b, text='|', font=FN, fg=LINE, bg='white').pack(side='left', padx=6)
    tk.Label(db_b, text=_n, font=FN, fg=INK, bg='white').pack(side='left', padx=(0, 6))
    _t = tk.Label(db_b, text='-', font=('Segoe UI', 9), fg=MUTED, bg='white'); _t.pack(side='left', padx=(0, 4))
    _m = tk.Label(db_b, text='\u274c', font=('Segoe UI Symbol', 10), fg=ERROR_RED, bg='white'); _m.pack(side='left', padx=(0, 4))
    _d = tk.Label(db_b, text='', font=('Segoe UI', 9), fg=MUTED, bg='white'); _d.pack(side='left')
    DBOARD[_k] = (_t, _m, _d, {'full': ''})
    for _w in (_t, _m, _d): _w.bind('<Enter>', lambda e, k=_k: _tip_show(e.widget, DBOARD[k][3]['full'])); _w.bind('<Leave>', _tip_hide)


def _dboard_update():
    for k, (t, m, d, tip) in DBOARD.items():
        try: when, mark, col, text = _po_status() if k == 'PO' else status_row(k)
        except Exception: continue
        text = ' '.join(str(text).split()); tip['full'] = text
        t.config(text=when.replace(f' {datetime.now():%Y}', '') if when else '-'); m.config(text=mark, fg=col)
        d.config(text=(text if len(text) <= 34 else text[:33] + '\u2026'), fg=col if col == ERROR_RED else MUTED)
        if k == 'PO':
            try: po_msg_v.set(_po_status()[3] if mark == '\u2714' else 'No Paid OT file loaded yet.')
            except Exception: pass


_board_update_orig = board_update


def board_update():
    _board_update_orig(); _dboard_update()


# ---- Admin: the encrypted diagnostic files of this PC (Decibel page dumps, logs, tamper log) as one readable zip, for the program owner
def _diag_text(p):
    with _bi.open(p, 'rb') as f: raw = f.read()
    if raw[:6] == LOCAL_MAGIC: return local_open(raw)
    out = []
    for l in raw.decode('utf-8-sig', 'replace').splitlines():
        if l.startswith(('ESL1:', 'ESL2:')):
            try: l = _line_open(l)
            except Exception: l = '[could not be opened with this key] ' + l[:40]
        out.append(l)
    return ('\n'.join(out) + '\n').encode('utf-8')


def ui_export_diag():
    if not SESSION.get('admin'): messagebox.showinfo('Diagnostics', 'Only the Admin can do this.', parent=root); return
    import zipfile
    d = os.path.join(rep_folder(), 'Diagnostics'); os.makedirs(d, exist_ok=True)
    out = os.path.join(d, f'EnrollSync_Diagnostics_{datetime.now():%Y%m%d_%H%M%S}.zip'); n = 0; files = []
    for fn in sorted(os.listdir(APP)):
        b = fn.lower()
        if os.path.isfile(os.path.join(APP, fn)) and ((b.startswith('last_') and b.endswith(('.html', '.htm', '.txt'))) or b == 'server_check.log' or b.endswith('_log.csv')): files.append((fn, os.path.join(APP, fn)))
    tl = os.path.join(shared_dir(), 'tamper.log')
    if os.path.isfile(tl): files.append(('tamper.log', tl))
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        for fn, p in files:
            try: z.writestr(fn, _diag_text(p)); n += 1
            except Exception as e: z.writestr(fn + '.error.txt', str(e))
    LP_STATE['out'] = d; log(f'Diagnostics exported ({n} file(s)): {out}')
    messagebox.showinfo('Diagnostics', f'{n} file(s) were opened and saved as a readable zip:\n{out}\n\nIt contains pages and records of Decibel - send it only to the program owner and delete it afterwards.', parent=root)
    try: os.startfile(d)
    except Exception: pass


# ---- Download folder of the template and the status / progress / rejection files: asked the FIRST time on a PC, then always the same folder
def dl_folder(ask=True):
    d = cfg.get('dl_dir') or ''
    if d and os.path.isdir(d): return d
    if not ask: return ''
    d = filedialog.askdirectory(parent=root, title='Choose the folder for the template and the status files (asked only this once on this PC)')
    if not d: return ''
    d = os.path.normpath(d); cfg['dl_dir'] = d; save_json(CFG_FILE, cfg); log(f'Download folder of this PC: {d}')
    return d


def dl_change():
    d = filedialog.askdirectory(parent=root, title='New folder for the template and the status files', initialdir=cfg.get('dl_dir') or None)
    if not d: return
    cfg['dl_dir'] = os.path.normpath(d); save_json(CFG_FILE, cfg)
    messagebox.showinfo('Download folder', f'From now on the template and the status files are saved in:\n{cfg["dl_dir"]}', parent=root)


ttk.Button(lp_bar, text='Download folder', command=dl_change).pack(side='left', padx=(10, 0))


# ---- The rejection file of every finished run is saved by itself (Reports folder \ Leave Posting), the name has the date and time
LP_REJ_HEAD = ['Emp ID', 'Leave Type', 'From Date', 'To Date', 'Rejected At', 'Rejection', 'Full Reason', 'Remarks', 'Workhour Remarks', 'Leave Balance']


def lp_auto_reject():
    rows = lp_reject_report()
    if not rows: return
    d = dl_folder(False) or os.path.join(rep_folder(), 'Leave Posting'); os.makedirs(d, exist_ok=True)           # the chosen folder; before one is chosen: Reports folder\Leave Posting
    fp = os.path.join(d, f'Leave_Posting_Rejection_Report_{datetime.now():%Y%m%d_%H%M%S}.xlsx'); lp_write_table(fp, LP_REJ_HEAD, rows)
    LP_STATE['out'] = d; log(f'Leave Posting: rejection file saved automatically ({len(rows)} row(s)): {fp}')
    try: lp_out.config(text=lp_out.cget('text') + f'   |   Rejection file saved ({len(rows)})', cursor='hand2')
    except Exception: pass


_act_snapshot_orig = act_snapshot


def act_snapshot():
    _act_snapshot_orig()
    try: lp_auto_reject()
    except Exception as e: log(f'Leave Posting: the rejection file could not be saved automatically: {e}')


try: _dboard_update()
except Exception: pass


root.protocol('WM_DELETE_WINDOW', lambda: (root.iconify(), log('The window cannot be closed - it was minimized. To exit use the Exit button (password).')))
try: share_connect(); bk_restore_missing(True)       # files / folder deleted -> back from the backup folder before the sign-in
except Exception as _e: log(f'startup restore: {_e}')
root.after(5000, _bk_ui_tick)
if decibel_login_gate():
    root.deiconify(); set_lock(True); set_win_icon(root); root.after(600, lambda: set_win_icon(root)); users_refresh(); root.after(1500, session_watch)
    settings_startup(); fix_shortcut_icons(); setup_this_pc()
    for _fn in (status_loop, mail_loop, reports_loop, settings_watch, bk_guard_loop, bk_missing_loop): threading.Thread(target=_fn, daemon=True).start()
    load_cached_list()
    poll(); root.mainloop()
else:
    root.destroy()

# build 2026-11-28 (mail test: win32timezone optional, reply OK button)
# build 2026-11-28 (light dashboard: Unread Mails + 3 module boxes + Email Replies box; mail flies into a box, lid opens/closes, mail comes out and goes to Email Replies)
# build 2026-11-29 (Roster Updating module: roster Excel from the mail -> tm_UploadRoster.aspx, Client = Service Tyres, Upload File)
# build 2026-11-29 (Unread Mails: tick boxes + 5 box buttons; Processing / Completed above each box; Email Replies button = Reply All)
# build 2026-12-09 (Leave Posting verification: a leave dated after today skips the WH record / status check and is uplifted)
# build 2026-12-09 (Leave Posting: current date without WH record is uplifted; CPL rejections in the Leave Posting progress report; template + upload only while WH + LB are Updated; faster: parsed WH/LB cached, parallel Decibel check with page reuse, posting in chunks)
# build 2026-12-09 (Sign-in page switched ON: the exe opens only after the Admin or one of the 5 users signs in; wrong ID / password / switched-off user = the program does not open)
# build 2026-12-09 (Sourcing: third checkbox "Email" shows the Email settings - daily e-mail, sender account, Save / Check Gmail login / Send test / Send daily report now)
# build 2026-12-09 (sign-in: tolerant compare + exact reason; Show passwords for the Admin; LP .ico written at start and used for every window / taskbar)
# build 2026-12-10 (LP icon: real BMP .ico + WM_SETICON; sign-up + Admin approval + Active; shared users for every PC; Change password; dashboard Search Records; daily Leave Status Report e-mail)
# build 2026-12-11 (CPL Balance: 'CPL login' box Self / Admin + 'Admin ID' button; CPL page logs in with the chosen ID, Leave Posting always with the User ID that signed in)
# build 2026-12-11 (CPL Admin ID is kept in the shared user file: the Admin sets it once, every PC uses it; only the signed-in Admin can change it)
# build 2026-12-12 (CPL remarks: OT Date, OT Hours, CPL Against Off Day / Extra Duty; 'CPL already availed against this OT' + second CPL on the same date only for an Off Day with 14:00+ hours; Download Rejection Report)
# build 2026-12-12 (Sign Out button in the header: back to the sign-in page, the screen is cleared, another user can sign in)
# build 2026-12-19 (access folder: the exe finds its Data folder by itself, this PC is set up once from it; users.json + activity are signed, a changed file is refused and the last good copy comes back, daily Backup folder)
# build 2026-12-21 (ENCRYPTED data folder: AES-256-GCM, the data key is locked per user with HIS password; new users get access through the Admin's approval; recovery key for the Admin; older data is encrypted when the Admin signs in)
# build 2026-12-21 (daily e-mail: the encrypted Data files (keys.json, users, mail state, activity) are attached as LeaveUploader_Data_Backup_<date>.zip)
# build 2026-12-21 (locked folder: the exe logs in to the share with the folder account by itself; the account is set in Admin setup / Users panel and goes into the setup file)
# build 2026-12-21 (Users panel shows whether the data folder is encrypted)
# build 2026-12-21 (User list: 'Make Admin' button moves the Admin role to another approved user)
# build 2027-01-01 (CPL Balance: all rows are saved together; a refused Save is cut in halves, so only the bad row is rejected)
