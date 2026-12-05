"""AES-256-GCM for the private collector bundle; no key in repository/logs."""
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
        if members not in (EXPECTED, NEW_EXPECTED, DEC05_EXPECTED) or len(z.infolist()) != len(members):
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
