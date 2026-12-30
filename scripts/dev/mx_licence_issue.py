# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""MapeXlsm - licence issuing tool : creates the RSA-2048 key pair, signs licence codes, verifies
them, and prints the test vectors of the VBA crypto self-test.

Python signs and the add-in only verifies : verifying uses the public exponent 65537 (17 modular
multiplications, feasible in VBA), signing uses the 2048-bit private exponent (thousands of them).

The private key never enters the repository : the script refuses to write it or read it under
dist/. Default location : %APPDATA%\\MapeXlsm_keys\\licence_private.pem (--key to override).

Usage
-----
    python mx_licence_issue.py keygen
    python mx_licence_issue.py issue --name "ACME SARL" --seats 5 --until 2027-09-15
    python mx_licence_issue.py issue --type TRIAL --name "ACME SARL" --until 2027-02-28
    python mx_licence_issue.py verify --code "Vj0xfEtJRD0x...."
    python mx_licence_issue.py vectors        # test data for the VBA staged self-test
"""
import argparse
import base64
import datetime
import hashlib
import io
import os
import re
import sys

from cryptography.exceptions import InvalidSignature
from cryptography.hazmat.primitives import hashes, serialization
from cryptography.hazmat.primitives.asymmetric import padding, rsa

sys.stdout.reconfigure(encoding='utf-8')

# ---------------------------------------------------------------- the contract
#     The field names are signed : adding one after the first licence is issued invalidates every
#     licence already sold. mxMapsLicence parses exactly this set.
FIELD_ORDER = ('V', 'KID', 'TYPE', 'NAME', 'SEATS', 'UPDATES_UNTIL')
FIELD_SPLIT = '|'          # ThisWorkbook.PROJECTFIELDSPLITTER
PAIR_SPLIT = '='           # ThisWorkbook.PROJECTPAIRSPLITTER
#     INSTITUTIONAL and COMMERCIAL grant the same rights : they differ only in who may hold one.
#     TRIAL is free and unlocks nothing : it is the written extension of an evaluation, and its
#     UPDATES_UNTIL is the end of that evaluation. Releases up to 0.994 refuse it as unknown.
TYPES = ('COMMERCIAL', 'INSTITUTIONAL', 'TRIAL')
#     The licence code is two standard Base64 parts joined by a dot :
#         b64(payload utf-8) + "." + b64(signature)
#     Being pure ASCII, it survives a mail client, a clipboard and a VBA textbox, any of which could
#     re-encode an accented licensee name ; VBA decodes part 1 back to exactly the signed bytes.
CODE_SEPARATOR = '.'

#     The signature covers the UTF-8 payload bytes. VBA reads a licence file in binary
#     (fmodFilesFunctions>ReadWholeFile), so the bytes reach it unchanged ; only the NAME field is
#     decoded, for display.
PAYLOAD_ENCODING = 'utf-8'

PROJECT_ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..'))   # the repository : dist
DEFAULT_KEY_DIR = os.path.join(os.environ.get('APPDATA', os.path.expanduser('~')), 'MapeXlsm_keys')
DEFAULT_KEY = os.path.join(DEFAULT_KEY_DIR, 'licence_private.pem')


def _refuse_inside_repo(path):
    """The private key must never sit where git can see it."""
    full = os.path.abspath(path)
    if os.path.commonpath([full, PROJECT_ROOT]) == PROJECT_ROOT:
        raise SystemExit('REFUSED : %s is inside the project tree. The private key never '
                         'enters the repository.' % full)
    return full


# ================================================================ keygen
def keygen(args):
    path = _refuse_inside_repo(args.key)
    if os.path.exists(path) and not args.force:
        raise SystemExit('REFUSED : %s already exists. Overwriting it would invalidate every '
                         'licence already issued. Pass --force only if you mean exactly that.'
                         % path)
    os.makedirs(os.path.dirname(path), exist_ok=True)

    key = rsa.generate_private_key(public_exponent=65537, key_size=2048)
    with open(path, 'wb') as f:
        f.write(key.private_bytes(serialization.Encoding.PEM,
                                  serialization.PrivateFormat.PKCS8,
                                  serialization.NoEncryption()))
    try:
        os.chmod(path, 0o600)
    except OSError:
        pass

    n = key.public_key().public_numbers().n
    modulus = n.to_bytes(256, 'big')
    print('private key written : %s' % path)
    print('  keep it out of the repository, and back it up : losing it means no new licence')
    print()
    print('PASTE THIS INTO mxMapsLicence (public key, harmless on GitHub) :')
    print()
    for line in _vba_constant(modulus):
        print(line)


def _vba_constant(modulus):
    """The 256-byte modulus as base64, split into VBA-legal continuation lines."""
    b64 = base64.b64encode(modulus).decode('ascii')
    chunks = [b64[i:i + 60] for i in range(0, len(b64), 60)]
    out = ["Private Const csPUBKEY_MODULUS_B64  As String = _"]
    for i, c in enumerate(chunks):
        tail = '' if i == len(chunks) - 1 else ' & _'
        out.append('    "%s"%s' % (c, tail))
    return out


# ================================================================ issue
def _payload(kid, ltype, name, seats, until):
    if ltype not in TYPES:
        raise SystemExit('unknown type %r : expected one of %s' % (ltype, ', '.join(TYPES)))
    if not re.match(r'^\d{4}-\d{2}-\d{2}$', until):
        raise SystemExit('--until must be YYYY-MM-DD')
    datetime.date.fromisoformat(until)                      # refuses 2027-13-45
    for value in (name, ltype, until):
        if FIELD_SPLIT in str(value) or PAIR_SPLIT in str(value):
            raise SystemExit('a field may not contain %r or %r : %r'
                             % (FIELD_SPLIT, PAIR_SPLIT, value))
    values = {'V': '1', 'KID': str(kid), 'TYPE': ltype, 'NAME': name,
              'SEATS': str(int(seats)), 'UPDATES_UNTIL': until}
    return FIELD_SPLIT.join('%s%s%s' % (k, PAIR_SPLIT, values[k]) for k in FIELD_ORDER)


def _sign(private_key, payload_bytes):
    return private_key.sign(payload_bytes, padding.PKCS1v15(), hashes.SHA256())


def _make_code(payload_bytes, sig):
    return (base64.b64encode(payload_bytes).decode('ascii') + CODE_SEPARATOR
            + base64.b64encode(sig).decode('ascii'))


def _split_code(code):
    if CODE_SEPARATOR not in code:
        raise SystemExit('the code holds no %r separator' % CODE_SEPARATOR)
    left, right = code.rsplit(CODE_SEPARATOR, 1)
    return base64.b64decode(left), base64.b64decode(right)


def issue(args):
    path = _refuse_inside_repo(args.key)
    if not os.path.exists(path):
        raise SystemExit('no private key at %s - run keygen first' % path)
    with open(path, 'rb') as f:
        key = serialization.load_pem_private_key(f.read(), password=None)

    payload = _payload(args.kid, args.type, args.name, args.seats, args.until)
    payload_bytes = payload.encode(PAYLOAD_ENCODING)
    sig = _sign(key, payload_bytes)
    code = _make_code(payload_bytes, sig)

    print('payload   : %s' % payload)
    print('bytes     : %d (UTF-8)' % len(payload_bytes))
    print('sha256    : %s' % hashlib.sha256(payload_bytes).hexdigest())
    print()
    print('LICENCE CODE - this is what the customer pastes :')
    print()
    print(code)
    if args.out:
        out = os.path.abspath(args.out)
        with io.open(out, 'w', encoding=PAYLOAD_ENCODING, newline='') as f:
            f.write(code)
        print()
        print('written : %s' % out)


# ================================================================ verify (the Python twin)
def verify(args):
    """What mxMapsLicence>VerifySignature must reproduce, so a VBA failure can be localised."""
    path = _refuse_inside_repo(args.key)
    with open(path, 'rb') as f:
        key = serialization.load_pem_private_key(f.read(), password=None)

    payload_bytes, sig = _split_code(args.code.strip())
    print('payload : %s' % payload_bytes.decode(PAYLOAD_ENCODING))
    try:
        key.public_key().verify(sig, payload_bytes, padding.PKCS1v15(), hashes.SHA256())
    except InvalidSignature:
        raise SystemExit('SIGNATURE REFUSED')
    print('SIGNATURE OK')


# ================================================================ vectors
def vectors(args):
    """Test data for fmodCryptoFunctions>xdevTestCryptoAll : each VBA layer (base64, SHA-256, modular exponentiation,
    PKCS#1 padding) is checked on its own, in order, so the first failing layer is named.
    """
    path = _refuse_inside_repo(args.key)
    if not os.path.exists(path):
        raise SystemExit('no private key at %s - run keygen first' % path)
    with open(path, 'rb') as f:
        key = serialization.load_pem_private_key(f.read(), password=None)
    pub = key.public_key().public_numbers()

    print('=' * 78)
    print("LAYER 1 - base64 decode      (fmodCrypto_Base64Decode)")
    print('=' * 78)
    for raw in (b'', b'M', b'Ma', b'Map', b'MapeXlsm'):
        print('  %-12r -> %s' % (raw.decode('ascii'), base64.b64encode(raw).decode('ascii')))

    print()
    print('=' * 78)
    print("LAYER 2 - SHA-256            (fmodCrypto_Sha256Hex)")
    print('=' * 78)
    for s in ('', 'abc', 'MapeXlsm'):
        print('  %-12r -> %s' % (s, hashlib.sha256(s.encode('ascii')).hexdigest()))
    long_s = 'a' * 1000
    print("  %-12s -> %s" % ("'a' x 1000", hashlib.sha256(long_s.encode()).hexdigest()))

    print()
    print('=' * 78)
    print("LAYER 3 - modular exponentiation   (fmodCrypto_PowMod, e = 65537)")
    print('=' * 78)
    small_n = 3233          # 61 * 53, the textbook RSA modulus
    print('  small check : 2^65537 mod %d = %d' % (small_n, pow(2, 65537, small_n)))
    print('  small check : 790^65537 mod %d = %d' % (small_n, pow(790, 65537, small_n)))

    print()
    print('=' * 78)
    print("LAYER 4 - the real public key")
    print('=' * 78)
    print('  e = %d' % pub.e)
    print('  n (base64, 256 bytes) :')
    for line in _vba_constant(pub.n.to_bytes(256, 'big')):
        print('    ' + line)

    print()
    print('=' * 78)
    print("LAYER 5 - a full licence, and what each step must produce")
    print('=' * 78)
    payload = _payload(1, 'COMMERCIAL', 'ACME SARL', 5, '2027-09-15')
    pb = payload.encode(PAYLOAD_ENCODING)
    sig = _sign(key, pb)
    code = _make_code(pb, sig)
    m = pow(int.from_bytes(sig, 'big'), pub.e, pub.n)
    em = m.to_bytes(256, 'big')
    print('  payload           : %s' % payload)
    print('  sha256(payload)   : %s' % hashlib.sha256(pb).hexdigest())
    print('  s^e mod n, hex    : %s' % em.hex())
    print('    -> that is the PKCS#1 v1.5 block : 00 01 FF..FF 00 <DigestInfo> <32-byte hash>')
    print('  expected prefix   : 0001' + 'ff' * 8 + '...')
    print('  DigestInfo SHA256 : 3031300d060960864801650304020105000420')
    print()
    print('  FULL CODE :')
    print('  ' + code)

    print()
    print('=' * 78)
    print("LAYER 6 - an accented name, the byte trap")
    print('=' * 78)
    payload2 = _payload(1, 'COMMERCIAL', 'Société Générale', 250, '2028-01-31')
    pb2 = payload2.encode(PAYLOAD_ENCODING)
    print('  payload           : %s' % payload2)
    print('  bytes (UTF-8)     : %d, hex of NAME area : %s'
          % (len(pb2), pb2[pb2.index(b'NAME='):pb2.index(b'|SEATS')].hex()))
    print('  sha256(payload)   : %s' % hashlib.sha256(pb2).hexdigest())
    print('  -> VBA must hash the RAW BYTES it read, never a re-encoded string')
    sig2 = _sign(key, pb2)
    print('  FULL CODE (pure ASCII, accents and all) :')
    print('  ' + _make_code(pb2, sig2))


# ================================================================ main
def main():
    p = argparse.ArgumentParser(description=__doc__,
                                formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument('--key', default=DEFAULT_KEY, help='private key path (never in the repo)')
    sub = p.add_subparsers(dest='cmd', required=True)

    s = sub.add_parser('keygen', help='create the RSA-2048 keypair')
    s.add_argument('--force', action='store_true')
    s.set_defaults(func=keygen)

    s = sub.add_parser('issue', help='sign one licence')
    s.add_argument('--name', required=True)
    s.add_argument('--seats', type=int, default=1)
    s.add_argument('--until', required=True,
                   help='YYYY-MM-DD : last covered release date, or the end of a TRIAL')
    s.add_argument('--type', default='COMMERCIAL', choices=TYPES)
    s.add_argument('--kid', type=int, default=1)
    s.add_argument('--out', help='also write the code to this file')
    s.set_defaults(func=issue)

    s = sub.add_parser('verify', help='check a code, the Python twin of the VBA path')
    s.add_argument('--code', required=True)
    s.set_defaults(func=verify)

    s = sub.add_parser('vectors', help='test data for the VBA staged self-test')
    s.set_defaults(func=vectors)

    args = p.parse_args()
    args.func(args)


if __name__ == '__main__':
    main()
