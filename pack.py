"""Packs the app code into site/data.txt (compressed + base64).
If the code file is missing (deleted), data.txt is published with a DISABLED marker, so every exe stops working.
password.json (optional: {"salt":"<hex>","hash":"<hex>"}) replaces the built-in reset key (PW_SALT / PW_HASH) = one shared reset key for all PCs.
A syntax error in the code file stops the deploy (the previous version stays live)."""
import base64, json, os, zlib
FILES = ['enroll_sync.py']
code, missing = {}, []
for f in FILES:
    if not os.path.isfile(f):
        missing.append(f)
        continue
    src = open(f, encoding='utf-8').read()
    if f == 'enroll_sync.py' and os.path.isfile('password.json'):         # shared reset key for every PC
        pw = json.load(open('password.json', encoding='utf-8'))
        assert set(pw) >= {'salt', 'hash'}, 'password.json must contain salt and hash'
        bytes.fromhex(pw['salt'])                                            # must be valid hex
        lines = src.split('\n')
        idx = [i for i, l in enumerate(lines) if l.startswith('PW_SALT, PW_HASH =') and '# PACK_PW' in l]
        assert len(idx) == 1, 'PACK_PW marker line missing in enroll_sync.py'
        lines[idx[0]] = 'PW_SALT, PW_HASH = bytes.fromhex(%r), %r  # from password.json' % (pw['salt'], pw['hash'])
        src = '\n'.join(lines)
        print('shared reset key injected')
    compile(src, f, 'exec')
    code[f] = src
if missing:
    print('MISSING FILES:', missing, '-> publishing DISABLED marker')
    code = {'__disabled__': 'missing ' + ', '.join(missing)}
blob = zlib.compress(json.dumps(code).encode('utf-8'), 9)
os.makedirs('site', exist_ok=True)
open('site/data.txt', 'w').write(base64.b64encode(blob).decode('ascii'))
open('site/index.html', 'w').write('<!DOCTYPE html><meta charset="utf-8"><title>OK</title>OK')
open('site/.nojekyll', 'w').close()
print('packed', os.path.getsize('site/data.txt'), 'bytes')
