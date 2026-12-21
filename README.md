# Enroll Sync - code repo

Asli code: `enroll_sync.py` (root me).
Har commit par GitHub Actions ise pack karke Pages par `data.txt` bana deta hai (pack.py). Exe ye code Pages se leti hai,
to **`enroll_sync.py` push karte hi sab PCs naya code chalane lagte hain**.

Pages setting (ek dafa): Settings > Pages > Source = **GitHub Actions**.

## Is version me naya kya hai
- Data folder AES-256 se **encrypt**; chabi har user ke apne password se (keys.json). Naya user Admin ke approve par chabi pata hai.
- Recovery key (Admin ka password bhool jaye to). Purana data: Admin ki ek sign-in par encrypt ho jata hai.
- users.json / activity par dastkhat, badli hui file wapas theek copy se, `Data\Backup` (30 din).
- Daily e-mail me encrypted Data backup zip.
- Locked folder: "Folder account" + password (Users panel / Admin setup) - exe khud share me login karti hai.
- Exe access folder me ho to apna `Data` folder khud dhoondti hai (auto link) + "Set up this PC".
- Users panel me "Make Admin" aur CPL Balance ke liye Self / Admin login + shared Admin ID.

## ZAROORI: exe me `cryptography` honi chahiye
Code exe ke andar `exec` hota hai, isliye PyInstaller `cryptography` khud nahi dekhta. **Loader exe ek dafa dobara banayen**:
`pip install cryptography` phir PyInstaller me `--collect-all cryptography` (ya loader script me
`import cryptography.hazmat.primitives.ciphers.aead, cryptography.hazmat.primitives.asymmetric.x25519, cryptography.hazmat.primitives.kdf.hkdf` likh dein).
Users panel me line dekhein: **"Data folder: ENCRYPTED"** = theek. **"NOT encrypted - this exe has no cryptography"** = exe dobara banani hai
(tab tak program purani tarah chalta hai, kuch bigarta nahi).

## Update ke steps
Dekhein `UPDATE_STEPS.txt`. Folder / server ki tafseel: `docs/README_ACCESS_FOLDER.txt`.

Optional: `password.json` ({"salt": "<hex>", "hash": "<hex>"}) rakhein to wo built-in reset key (PW_HASH) ki jagah
sab PCs par lag jati hai. Banane ke liye:
`python -c "import hashlib,os,json;s=os.urandom(16);print(json.dumps({'salt':s.hex(),'hash':hashlib.pbkdf2_hmac('sha256',b'NEWKEY',s,200000).hex()}))"`
