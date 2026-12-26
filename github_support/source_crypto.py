"""AES-256-GCM for the private collector bundle; no key in repository/logs."""
import ast
import hashlib
import base64
import getpass
import io
import os
from pathlib import Path
import shutil
import sys
import zipfile
from cryptography.hazmat.primitives.ciphers.aead import AESGCM

MAGIC = b'NABZ-SOURCE-V1\x00'
EXPECTED = {'TSETMC_COLLECTOR_FINAL_V4.py', 'TOPKISH_SHTABRIZ_HISTORY_20261201_225050.zip'}
NEW_EXPECTED = EXPECTED | {'FIVE_SYMBOLS_HISTORY_20261204_133618.zip'}
DEC05_EXPECTED = NEW_EXPECTED | {'FAZAR_SHARANOL_MOJ_FASOOJ_KAZAR_HISTORY_20261205_214444.zip'}
BRS_EXPECTED = ['FAZAR_SHARANOL_MOJ_FASOOJ_KAZAR_HISTORY_20261205_214444.zip', 'FIVE_SYMBOLS_HISTORY_20261204_133618.zip', 'NABZ_SYMBOLS.csv', 'TOPKISH_SHTABRIZ_HISTORY_20261201_225050.zip', 'TSETMC_COLLECTOR_FINAL_V4.py', 'brs_delivery_bridge.py', 'brs_integrated.py', 'brs_persistent.py', 'brs_runtime.py', 'brs_shadow.py', 'cache_import.py', 'check_db.py', 'history-cache.gpg', 'launcher.py']
MAX_MEMBER = 20 * 1024 * 1024


def decode_key(text):
    try:
        key = base64.b64decode(text.strip(), altchars=b'-_', validate=True)
        if len(key) != 32: raise ValueError()
    except (ValueError, TypeError):
        raise ValueError('NABZ_CODE_KEY must be a URL-safe base64 encoded 32-byte key') from None
    return key


def encrypt(payload, key):
    nonce = os.urandom(12)
    return MAGIC + nonce + AESGCM(key).encrypt(nonce, payload, MAGIC)


def decrypt(blob, key):
    if not blob.startswith(MAGIC) or len(blob) < len(MAGIC)+28:
        raise ValueError('Invalid source package')
    offset = len(MAGIC)
    return AESGCM(key).decrypt(blob[offset:offset+12], blob[offset+12:], MAGIC)


def unpack(payload, target):
    target = Path(target)
    with zipfile.ZipFile(io.BytesIO(payload)) as z:
        members = set(z.namelist())
        if members not in (EXPECTED, NEW_EXPECTED, DEC05_EXPECTED, set(BRS_EXPECTED)) or len(z.infolist()) != len(members):
            raise ValueError('Unexpected source package members')
        if any(i.file_size > MAX_MEMBER or i.is_dir() for i in z.infolist()):
            raise ValueError('Invalid source package size')
        target.mkdir(mode=0o700, parents=False, exist_ok=False)
        try:
            for name in sorted(members):
                path = target/name
                with path.open('xb') as f: f.write(z.read(name))
                path.chmod(0o600)
        except BaseException:
            shutil.rmtree(target)
            raise


# Do not ship the private archive identity in the new source kit.
# Reuse it only after the reviewed V4 source has been authenticated by AES-GCM.
REVIEWED_V4='3269ddd25858e2e99a22b6958beef459c98404c4e90869496ceacaa80bf10424'

def legacy_history_identity(legacy):
    with zipfile.ZipFile(io.BytesIO(legacy)) as z:
        if set(z.namelist())!=DEC05_EXPECTED or len(z.infolist())!=len(DEC05_EXPECTED):
            raise ValueError('Legacy bundle differs from the reviewed four members')
        if any(m.file_size>MAX_MEMBER for m in z.infolist()):
            raise ValueError('Legacy file too large')
        source=z.read('TSETMC_COLLECTOR_FINAL_V4.py')
    digest=hashlib.sha256(source).hexdigest()
    print('Previous V4 SHA256',digest)
    if digest!=REVIEWED_V4:
        raise ValueError('Unreviewed V4. No cutover allowed.')
    for node in ast.parse(source).body:
        if isinstance(node,ast.Assign) and ast.unparse(node.targets[0])=='_FLOW_ARCHIVE_PRIVATE':
            expr=node.value
            if isinstance(expr,ast.Call) and ast.unparse(expr.func)=='bytes.fromhex':
                identity=bytes.fromhex(ast.literal_eval(expr.args[0]))
                if len(identity)==32: return identity
    raise ValueError('Missing V4 archive identity')

def install_history_identity(directory,identity):
    path=Path(directory)/'.history-id'
    with os.fdopen(os.open(path,os.O_WRONLY|os.O_CREAT|os.O_EXCL,0o600),'wb') as out:
        out.write(identity)

def main():
    os.umask(0o077)
    if len(sys.argv) != 4 or sys.argv[1] not in ('seal','open'):
        raise SystemExit('Usage: source_crypto.py seal PRIVATE.zip SOURCE.enc | open SOURCE.enc PRIVATE_DIR')
    action, source, dest = sys.argv[1:]
    try:
        secret = os.environ.get('NABZ_CODE_KEY')
        if action == 'seal' and not secret:
            secret = getpass.getpass('NABZ_CODE_KEY (input hidden): ')
        key = decode_key(secret or '')
        if action == 'seal':
            with Path(dest).open('xb') as f: f.write(encrypt(Path(source).read_bytes(), key))
        else:
            unpack(decrypt(Path(source).read_bytes(), key), dest)
        print('Source package operation completed.')
    except Exception:
        raise SystemExit('Source package operation failed; verify key, package and destination.') from None


if __name__ == '__main__':
    main()
