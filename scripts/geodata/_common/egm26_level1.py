# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Builds a level-1 administrative map source of Austria or Switzerland out of EuroGlobalMap 2026 : the logic shared
by the chains egm26_aut (S_EGM26_BL_AUT_LAEA) and egm26_che (S_EGM26_KT_CHE_LAEA), each of which calls run().

Both map sources carry one-character codes, which exercise the padded-ID model :
  Austria, Bundeslaender : 9 units, codes 1..9, all of one character. The width derived from the data falls
                           to 1, so the map source tests the floor in SetPaddedIDLength.
  Switzerland, cantons   : 26 units, codes 1..26, one or two characters (the mixed case).

Codes : EGM gives each unit a Standard Hierarchical Number (SHN0..SHN4) whose slicing differs by country
('AT10000000' : one significant digit ; 'CH01000000' : two). The extracted codes are checked against the
code length that Maps_CodeSpaces declares for the space (AT-STATAT-BL 1-1, CH-BFS-KT 1-2) ; the script stops
before writing anything when they disagree.

Labels :
  CH : the Swiss NUTS 3 units are the cantons, and EGM's NUTS_LABEL is taken as is.
  AT : the Bundeslaender are NUTS 2, a level EGM does not label. The label comes from the reference library
       (code space EU-NUTS-2024-L2), and each Bundesland is matched to its NUTS 2 code by spatial join.

Inputs  : EGM PolbndA and NUTS3 (EuroGeographics Open Data Licence), MapeXlsm_References.xlsx.
Outputs, in the chain folder : <chain>_sectors.geojson (GeoJson of the arg row), <chain>_apercu.svg (a visual
check, not a product), <chain>.lineage.txt ; intermediate files in its _work folder.
"""
import io
import json
import os
import struct
import sys
import time

import openpyxl

import codelists
import paths
import mapshaper as mapshaper_cli

sys.stdout.reconfigure(encoding='utf-8')

EGM = paths.EGM
REFLIB = paths.references()
CHAIN = {'AT': 'egm26_aut', 'CH': 'egm26_che'}
OUT = WORK = None                   # the chain folder and its _work folder, set by run()

# One entry per map source. mapshaper runs the JS expression ; the Python one recomputes the same code for the
# length check, so a divergence between the two is caught too.
COUNTRIES = {
    'AT': dict(
        space='AT-STATAT-BL',
        title='Autriche - Bundeslaender',
        shn_js='SHN1.substr(2,1)',
        shn_py=lambda shn: shn[2],
        nuts_len=4,                 # NUTS 2 : the Bundeslaender
        label_source='REFLIB',      # EGM labels no NUTS 2
        reflib_space='EU-NUTS-2024-L2',
    ),
    'CH': dict(
        space='CH-BFS-KT',
        title='Suisse - cantons',
        shn_js='String(parseInt(SHN1.substr(2,2), 10))',
        shn_py=lambda shn: str(int(shn[2:4])),
        nuts_len=5,                 # NUTS 3 : the cantons
        label_source='EGM',
        reflib_space=None,
    ),
}

LOG = []


def say(line=''):
    print(line)
    LOG.append(line)


def mapshaper(args, tag):
    t0 = time.time()
    out = mapshaper_cli.run(args)
    for l in out.splitlines():
        s = l.strip()
        if s.startswith('[') and ('dissolve' in s or 'join' in s or 'filter' in s):
            say('      ' + s)
    say('      %s : %.1f s' % (tag, time.time() - t0))
    return out


# ---------------------------------------------------------------- dbf reader
def read_dbf(path, where=None):
    f = open(path, 'rb')
    head = f.read(32)
    nrec = struct.unpack('<I', head[4:8])[0]
    hlen = struct.unpack('<H', head[8:10])[0]
    rlen = struct.unpack('<H', head[10:12])[0]
    fields = []
    while True:
        d = f.read(32)
        if d[0:1] in (b'\r', b''):
            break
        fields.append((d[0:11].rstrip(b'\x00').decode('latin1'), d[16]))
    f.seek(hlen)
    rows = []
    for _ in range(nrec):
        rec = f.read(rlen)
        if not rec or rec[0:1] == b'*':
            continue
        pos, row = 1, {}
        for name, size in fields:
            row[name] = rec[pos:pos + size].decode('latin1').strip()
            pos += size
        if where is None or where(row):
            rows.append(row)
    f.close()
    return rows


# ---------------------------------------------------------------- the reference library
def declared_bounds(space):
    """Returns the (min, max) code length Maps_CodeSpaces declares for a space."""
    wb = openpyxl.load_workbook(REFLIB, read_only=True, data_only=True)
    ws = wb['Maps_CodeSpaces']
    for r in ws.iter_rows(min_row=2, max_col=7, values_only=True):
        if r[0] and str(r[0]).strip() == space:
            wb.close()
            return int(r[4]), int(r[5])
    wb.close()
    raise SystemExit('space %s missing from Maps_CodeSpaces' % space)


def reflib_labels(space):
    # a space is found through the B6 declaration of its sheet, never by a sheet name (codelists.read)
    return codelists.labels(REFLIB, space)


# ---------------------------------------------------------------- one map source
def build(icc):
    spec = COUNTRIES[icc]
    os.makedirs(WORK, exist_ok=True)
    say('=' * 78)
    say('%s  -  %s  (%s)' % (icc, spec['title'], spec['space']))
    say('=' * 78)

    # ---- 1. the codes, checked against the declared code lengths
    rows = read_dbf(os.path.join(EGM, 'PolbndA.dbf'),
                    lambda r: r.get('ICC') == icc and r.get('SHN1'))
    codes = sorted({spec['shn_py'](r['SHN1']) for r in rows}, key=lambda c: int(c))
    lo, hi = declared_bounds(spec['space'])
    lens = sorted({len(c) for c in codes})
    say('   PolbndA : %d pieces, %d units' % (len(rows), len(codes)))
    say('   codes   : %s' % (', '.join(codes[:14]) + (' ...' if len(codes) > 14 else '')))
    say('   lengths found %s | declared in Maps_CodeSpaces %d-%d' % (lens, lo, hi))
    if min(lens) < lo or max(lens) > hi:
        raise SystemExit('REFUSED : the codes read from the SHN break the declared '
                         'bounds. The SHN is read wrong for %s.' % icc)
    say('   -> the two sources agree : the reading of the SHN is confirmed')
    say('   of which %d code(s) of ONE character' % len([c for c in codes if len(c) == 1]))

    # ---- 2. the NUTS reference, reduced to one point per unit
    pts = os.path.join(WORK, 'nuts_pts_%s.geojson' % icc)
    mapshaper([
        '-i', os.path.join(EGM, 'NUTS3.shp'), 'encoding=utf8',
        '-filter', 'ICC == "%s"' % icc,
        '-each', 'nuts_key = NUTS_CODE.substr(0,%d)' % spec['nuts_len'],
        '-dissolve', 'nuts_key', 'copy-fields=NUTS_LABEL',
        '-points', 'inner',
        '-o', pts,
    ], 'NUTS points %s' % icc)

    # ---- 3. the map source : dissolve by the national code, then join the NUTS points by point-in-polygon
    raw = os.path.join(WORK, 'fond_%s.geojson' % icc)
    mapshaper([
        '-i', os.path.join(EGM, 'PolbndA.shp'), 'encoding=utf8',
        # "!!SHN1", not "SHN1" : mapshaper requires a boolean, and a bare field returns the string itself
        '-filter', 'ICC == "%s" && !!SHN1' % icc,
        '-each', 'mx_id = %s' % spec['shn_js'],
        '-dissolve', 'mx_id',
        '-join', pts, 'fields=nuts_key,NUTS_LABEL',
        '-o', raw,
    ], 'map source %s' % icc)

    # ---- 4. the labels, and the register
    gj = json.load(io.open(raw, encoding='utf-8'))
    labels = reflib_labels(spec['reflib_space']) if spec['label_source'] == 'REFLIB' else None

    say()
    say('   %-5s %-8s %s' % ('code', 'NUTS', 'label'))
    register = []
    for feat in sorted(gj['features'], key=lambda f: int(f['properties']['mx_id'])):
        p = feat['properties']
        nuts = (p.get('nuts_key') or '').strip()
        if labels is not None:
            label = labels.get(nuts, '')
            if not label:
                raise SystemExit('REFUSED : no label for %s in %s'
                                 % (nuts, spec['reflib_space']))
        else:
            label = (p.get('NUTS_LABEL') or '').strip()
            if not label:
                raise SystemExit('REFUSED : EGM gives no NUTS_LABEL for %s' % p['mx_id'])
        p['NAME'] = label
        p['SOURCE_NUTS'] = nuts
        for k in ('nuts_key', 'NUTS_LABEL'):
            p.pop(k, None)
        say('   %-5s %-8s %s' % (p['mx_id'], nuts, label))
        register.append((p['mx_id'], label, nuts))

    # each NUTS unit lands in exactly one polygon : the inner point of a unit may fall into its
    # neighbour (the point placement varies between mapshaper versions), which would give one code
    # to two polygons and none to a third without any other error
    used = [r[2] for r in register]
    shared = sorted({n for n in used if used.count(n) > 1})
    if shared:
        raise SystemExit('REFUSED : NUTS code(s) given to several polygons : %s' % ', '.join(shared))
    n_points = len(json.load(io.open(pts, encoding='utf-8'))['features'])
    if n_points != len(register):
        raise SystemExit('REFUSED : %d NUTS point(s) for %d polygon(s) : a point fell outside the map source'
                         % (n_points, len(register)))

    fond = os.path.join(OUT, '%s_sectors.geojson' % CHAIN[icc])
    io.open(fond, 'w', encoding='utf-8', newline='').write(json.dumps(gj, ensure_ascii=False))
    say()
    say('   GeoJSON : %s  (%.2f MB)' % (os.path.basename(fond), os.path.getsize(fond) / 1e6))

    # ---- 5. an SVG preview, for a visual check before import
    svg = os.path.join(OUT, '%s_apercu.svg' % CHAIN[icc])
    mapshaper([
        '-i', fond,
        '-proj', 'EPSG:3035', 'densify',
        '-o', 'format=svg', 'id-field=mx_id', svg,
    ], 'preview %s' % icc)
    say('   preview : %s' % os.path.basename(svg))

    return fond, svg


def run(icc):
    """Builds the map source of one country into its chain folder."""
    global OUT, WORK
    if icc not in COUNTRIES:
        raise SystemExit('unknown country : %s (AT or CH)' % icc)
    OUT = paths.chain(CHAIN[icc])
    WORK = os.path.join(OUT, '_work')
    say('== SOURCES')
    for p in (os.path.join(EGM, 'PolbndA.shp'), os.path.join(EGM, 'NUTS3.shp'), REFLIB):
        st = os.stat(p)
        say('   %-28s %8.1f MB   %s' % (os.path.basename(p), st.st_size / 1e6,
                                        time.strftime('%Y-%m-%d', time.localtime(st.st_mtime))))
    say('   mapshaper %s' % mapshaper_cli.version())
    say()

    build(icc)
    say()

    lineage = os.path.join(OUT, '%s.lineage.txt' % CHAIN[icc])
    io.open(lineage, 'w', encoding='utf-8', newline='').write(
        '\n'.join(['Produced by prep_%s.py on ' % CHAIN[icc]
                   + time.strftime('%Y-%m-%d %H:%M'), ''] + LOG) + '\n')
    print('lineage : %s' % lineage)
