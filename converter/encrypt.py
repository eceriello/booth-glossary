#!/usr/bin/env python3
"""Encrypt glossary.json for publishing: python3 encrypt.py glossary.json glossary.enc "passphrase"
AES-256-GCM, key from PBKDF2-SHA256 (250k iterations). The app asks for the passphrase once per device."""
import sys, os, json, gzip, base64
from cryptography.hazmat.primitives.ciphers.aead import AESGCM
from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
from cryptography.hazmat.primitives import hashes
src, dst, pw = sys.argv[1], sys.argv[2], sys.argv[3]
raw = gzip.compress(open(src, 'rb').read(), 9)
salt, iv, it = os.urandom(16), os.urandom(12), 250000
if os.path.exists(dst):            # keep the salt so devices that already unlocked don't need the passphrase again
    try: salt = base64.b64decode(json.load(open(dst))['salt'])
    except Exception: pass
built = json.loads(open(src, encoding='utf-8').read()).get('built', '')
key = PBKDF2HMAC(algorithm=hashes.SHA256(), length=32, salt=salt, iterations=it).derive(pw.encode('utf-8'))
ct = AESGCM(key).encrypt(iv, raw, None)
b = lambda x: base64.b64encode(x).decode()
json.dump({'v': 1, 'built': built, 'kdf': 'PBKDF2-SHA256', 'iter': it, 'salt': b(salt), 'iv': b(iv), 'gz': True, 'data': b(ct)}, open(dst, 'w'))
print('wrote', dst, os.path.getsize(dst), 'bytes')
