# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Fetches the raw geodata the chains read, as listed in sources.tsv, and checks every byte of it.

Usage :
  python fetch.py                       every dataset
  python fetch.py --dataset "Natural Earth" ...   the datasets named
  python fetch.py --force               extracts the archives again even when their folder exists

Each row of sources.tsv is a file or an archive, with its SHA-256 :
  - a file (archive column empty) is downloaded straight into the raw folder ;
  - an archive is kept in the zips folder, then its member folder is extracted into the raw folder ;
  - a "manual" row cannot be downloaded by a script (a licence form, a page) : drop the file named in the
    zips folder, from the page given, and run fetch.py again.
A file whose SHA-256 differs from sources.tsv raises : the chains would no longer reproduce the outputs.
The folders are those of paths.py ; .7z archives need 7-Zip (7z.exe on the PATH or in Program Files).
"""
import argparse
import csv
import hashlib
import os
import shutil
import subprocess
import sys
import tempfile
import urllib.request
import zipfile

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '_common'))
import paths

HERE = os.path.dirname(os.path.abspath(__file__))
MANIFEST = os.path.join(HERE, 'sources.tsv')
COLUMNS = ['dataset', 'target', 'archive', 'member', 'access', 'source', 'sha256', 'version', 'licence']
USER_AGENT = 'MapeXlsm-geodata-fetch'
RAW_DIRS = {d.replace('\\', '/').split('/')[0] for d in (paths.NE10_DIR, paths.NE50_DIR, paths.NE110_DIR,
                                                          paths.EGM_DIR, paths.NUTS_DIR, paths.ADMIN_EXPRESS_DIR,
                                                          paths.ISTAT_DIR)}


def sha256(path):
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for block in iter(lambda: f.read(1 << 20), b''):
            h.update(block)
    return h.hexdigest()


def read_manifest():
    """Returns the rows of sources.tsv ; raises on a wrong header or a target outside the declared folders."""
    with open(MANIFEST, encoding='utf-8', newline='') as f:
        rows = list(csv.reader(f, delimiter='\t'))
    if rows[0] != COLUMNS:
        raise SystemExit('sources.tsv : header %s, expected %s' % (rows[0], COLUMNS))
    out = []
    for n, r in enumerate(rows[1:], 2):
        row = dict(zip(COLUMNS, r))
        if row['target'].split('/')[0] not in RAW_DIRS:
            raise SystemExit('sources.tsv line %d : %s is not under a raw folder of paths.py' % (n, row['target']))
        if row['access'] not in ('direct', 'manual'):
            raise SystemExit('sources.tsv line %d : access must be direct or manual' % n)
        out.append(row)
    return out


def download(url, dest):
    """Downloads url to dest through a .part file, so that an interrupted download leaves nothing behind."""
    part = dest + '.part'
    print('    download %s' % url, flush=True)
    req = urllib.request.Request(url, headers={'User-Agent': USER_AGENT})
    with urllib.request.urlopen(req) as r, open(part, 'wb') as f:
        shutil.copyfileobj(r, f, 1 << 20)
    os.replace(part, dest)


def checked(path, expected):
    """Raises when the file at path does not have the expected SHA-256."""
    got = sha256(path)
    if got != expected:
        raise SystemExit('SHA-256 mismatch for %s :\n  found    %s\n  expected %s' % (path, got, expected))


def seven_zip():
    exe = shutil.which('7z') or shutil.which('7za')
    for cand in (exe, r'C:\Program Files\7-Zip\7z.exe', r'C:\Program Files (x86)\7-Zip\7z.exe'):
        if cand and os.path.isfile(cand):
            return cand
    raise SystemExit('7-Zip not found : install it, or put 7z.exe on the PATH')


def extract(archive, member, target):
    """Extracts the member folder of archive into target, through a temporary folder renamed at the end. The
    temporary folder sits beside the target, so that the final rename stays on one disk : its parent is
    created first, a target may lie deeper than the raw folder."""
    os.makedirs(os.path.dirname(target), exist_ok=True)
    tmp = tempfile.mkdtemp(prefix='mx_fetch_', dir=os.path.dirname(target))
    try:
        if archive.lower().endswith('.zip'):
            with zipfile.ZipFile(archive) as z:
                names = [n for n in z.namelist() if n.startswith(member) and not n.endswith('/')]
                if not names:
                    raise SystemExit('%s holds nothing under %s' % (archive, member))
                for n in names:
                    z.extract(n, tmp)
        elif archive.lower().endswith('.7z'):
            r = subprocess.run([seven_zip(), 'x', archive, '-o' + tmp, '-y', member.replace('/', '\\') + '*'],
                               capture_output=True, text=True, errors='replace')
            if r.returncode != 0:
                raise SystemExit('7-Zip failed on %s :\n%s' % (archive, r.stdout + r.stderr))
        else:
            raise SystemExit('unknown archive type : %s' % archive)
        src = os.path.join(tmp, *member.strip('/').split('/'))
        if not os.path.isdir(src):
            raise SystemExit('%s holds no folder %s' % (archive, member))
        if os.path.isdir(target):
            shutil.rmtree(target)
        os.replace(src, target)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def fetch_row(row, force, pending):
    target = os.path.join(paths.RAW, *row['target'].split('/'))
    if not row['archive']:
        if os.path.isfile(target):
            checked(target, row['sha256'])
            print('  ok      %s' % row['target'])
            return
        os.makedirs(os.path.dirname(target), exist_ok=True)
        if row['access'] == 'direct':
            download(row['source'], target)
        else:
            dropped = os.path.join(paths.ZIPS, os.path.basename(target))
            if not os.path.isfile(dropped):
                pending.append('%s : download it from %s and put it into %s' % (os.path.basename(target), row['source'], paths.ZIPS))
                return
            shutil.copyfile(dropped, target)
        checked(target, row['sha256'])
        print('  fetched %s' % row['target'])
        return
    archive = os.path.join(paths.ZIPS, row['archive'])
    if not os.path.isfile(archive):
        if row['access'] == 'manual':
            pending.append('%s : download it from %s and put it into %s' % (row['archive'], row['source'], paths.ZIPS))
            return
        download(row['source'], archive)
    checked(archive, row['sha256'])
    if os.path.isdir(target) and not force:
        print('  ok      %s (archive checked, folder kept ; --force extracts it again)' % row['target'])
        return
    extract(archive, row['member'], target)
    print('  extracted %s -> %s' % (row['archive'], row['target']))


def main():
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument('--dataset', action='append', help='a dataset of sources.tsv ; repeatable')
    ap.add_argument('--force', action='store_true', help='extract the archives again')
    args = ap.parse_args()
    rows = read_manifest()
    if args.dataset:
        unknown = set(args.dataset) - {r['dataset'] for r in rows}
        if unknown:
            raise SystemExit('unknown datasets %s' % sorted(unknown))
        rows = [r for r in rows if r['dataset'] in args.dataset]
    for d in (paths.ZIPS, paths.RAW, paths.PREP):
        os.makedirs(d, exist_ok=True)
    print('geodata root : %s' % paths.GEODATA)
    pending = []
    for row in rows:
        fetch_row(row, args.force, pending)
    if pending:
        print('\nTo do by hand, then run fetch.py again :')
        for p in pending:
            print('  - ' + p)
        raise SystemExit(1)
    print('\n%d rows checked' % len(rows))


if __name__ == '__main__':
    main()
