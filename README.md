# Enroll Sync - code repo

Asli code: `enroll_sync.py` (root me).
Har commit par GitHub Actions ise pack karke Pages par `data.txt` bana deta hai.

Pages setting (ek dafa): Settings > Pages > Source = **GitHub Actions**.

Optional: `password.json` ({"salt": "<hex>", "hash": "<hex>"}) rakhein to wo built-in reset key (PW_HASH) ki jagah
sab PCs par lag jati hai. Banane ke liye:
`python -c "import hashlib,os,json;s=os.urandom(16);print(json.dumps({'salt':s.hex(),'hash':hashlib.pbkdf2_hmac('sha256',b'NEWKEY',s,200000).hex()}))"`
