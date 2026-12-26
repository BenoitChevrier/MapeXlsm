# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
# Licensed under the MapeXlsm License 1.0
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Writes LINEAGE.md and MapeXlsm_SourcesBuild.tsv : where each map source of the product library comes from.

Reads the product library MapeXlsm_Sources.xlsx (its S_ sheets, by codename), MapeXlsm_SourcesBuild.xlsx
(sheet arg), sources.tsv and run_all.py (DEPENDS, RAW_INPUTS). Writes both files beside this script : they
are generated, never edited by hand. MapeXlsm_SourcesBuild.tsv is the arg sheet as text, to read and diff ;
the workbook stays the source.

Raises when a library source has no arg row and FROZEN does not declare it, when an arg row names a codename
the library does not hold or another sheet name, when an input path is under no chain or no raw folder of
sources.tsv. An arg row with no codename is a source not imported yet : it is listed apart, and its inputs are
checked like the others.

Status of a source :
  automatic  every raw input is downloaded by fetch.py
  manual     at least one raw input needs a manual download (a page, a licence form)
  frozen     no chain : the geometry exists only in the library
A source of RETOUCHED was corrected by hand after its import : its status is followed by "retouched", and the
note below the table says what a rebuild from its chain would bring back.
"""
import csv
import datetime
import os
import sys

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, '_common'))
import paths
import run_all

BUILD = os.path.join(HERE, 'MapeXlsm_SourcesBuild.xlsx')
BUILD_TSV = os.path.join(HERE, 'MapeXlsm_SourcesBuild.tsv')
SOURCES = os.path.join(HERE, 'sources.tsv')
LINEAGE = os.path.join(HERE, 'LINEAGE.md')
LIBRARY_NAME = 'MapeXlsm_Sources.xlsx'

# Library sources with no chain, by codename : their outlines were converted by hand from an SVG
FROZEN = {
    'MapS0001': 'Wikimedia Commons BlankMap-World.svg (public domain), outlines converted by hand',
    'MapS0003': 'Wikimedia Commons France_(orthographic_projection).svg (public domain), outlines converted by hand',
}

# Library sources corrected by hand after their import, by codename : what was changed, and what a rebuild from
# the chain would bring back until the chain itself makes the correction
_SEAM = ("the antimeridian seam of Natural Earth's Antarctica - a line drawn from the coast at 180 degrees to the "
         "South Pole and back - removed by hand from the ATA path ; a rebuild from the chain draws it again")
RETOUCHED = {
    'MapS0004': _SEAM,
    'MapS0002': _SEAM,
    'MapS0016': _SEAM,
}

# Rows of the settings block of a source sheet (column C)
ROW_SOURCE, ROW_LICENCE, ROW_LABEL = 1, 2, 5

COL_SHEET, COL_CODENAME, COL_LABEL = 'Feuille cible', 'Codename', 'Libellé'
COL_GEOJSON, COL_OVERLAYS = 'GeoJson (chemin depuis la racine des données)', 'Overlays (TYPE;chemin[;filtre]|...)'


def text(value):
    if isinstance(value, datetime.datetime):
        return value.strftime('%Y-%m-%d')
    return '' if value is None else str(value)


def read_build():
    """Returns the header and the rows of the arg sheet, and writes them as text to BUILD_TSV."""
    ws = openpyxl.load_workbook(BUILD, read_only=True, data_only=True)['arg']
    rows = [[text(v) for v in r] for r in ws.iter_rows(values_only=True)]
    header, body = rows[0], [r for r in rows[1:] if any(r)]
    for col in (COL_SHEET, COL_CODENAME, COL_LABEL, COL_GEOJSON, COL_OVERLAYS):
        if col not in header:
            raise SystemExit('%s : no column "%s"' % (BUILD, col))
    with open(BUILD_TSV, 'w', encoding='utf-8', newline='\n') as f:
        for r in [header] + body:
            f.write('\t'.join(c.replace('\t', ' ').replace('\n', ' ') for c in r) + '\n')
    return header, body


def read_library():
    """Returns the S_ sheets of the product library : codename -> (sheet name, label, provider, licence)."""
    wb = openpyxl.load_workbook(paths.library(LIBRARY_NAME), read_only=False, data_only=True)
    out = {}
    for ws in wb.worksheets:
        if ws.title.startswith('S_'):
            provider = text(ws.cell(ROW_SOURCE, 3).value).split('|')[0]
            out[ws.sheet_properties.codeName] = (ws.title, text(ws.cell(ROW_LABEL, 3).value), provider,
                                                 text(ws.cell(ROW_LICENCE, 3).value))
    return out


def inputs_of(row, header):
    """Returns the chains and the raw folders a row reads, from its GeoJson and Overlays paths."""
    paths_read = [row[header.index(COL_GEOJSON)]]
    for frag in row[header.index(COL_OVERLAYS)].split('|'):
        if frag.strip():
            paths_read.append(frag.split(';')[1])
    chains, raws = set(), set()
    for p in paths_read:
        parts = p.replace('\\', '/').split('/')
        if parts[0] == paths.PREP_NAME:
            chains.add(parts[1])
        elif parts[0] == paths.RAW_NAME:
            raws.add(parts[1])
        else:
            raise SystemExit('%s : path under no data folder : %s' % (row[header.index(COL_SHEET)], p))
    return chains, raws


def main():
    header, rows = read_build()
    library = read_library()
    with open(SOURCES, encoding='utf-8', newline='') as f:
        manifest = list(csv.DictReader(f, delimiter='\t'))
    by_raw = {}
    for m in manifest:
        by_raw.setdefault(m['target'].split('/')[0], []).append(m)

    by_code = {}
    pending = []
    for r in rows:
        code = r[header.index(COL_CODENAME)]
        if not code:
            inputs_of(r, header)
            pending.append(r)
            continue
        if code not in library:
            raise SystemExit('arg row %s : codename %s is not in the library' % (r[header.index(COL_SHEET)], code))
        if r[header.index(COL_SHEET)] != library[code][0]:
            raise SystemExit('arg row of %s names the sheet %s, the library calls it %s'
                             % (code, r[header.index(COL_SHEET)], library[code][0]))
        by_code[code] = r
    missing = sorted(c for c in library if c not in by_code and c not in FROZEN)
    if missing:
        raise SystemExit('library sources with no arg row and not frozen : %s'
                         % ', '.join('%s (%s)' % (c, library[c][0]) for c in missing))

    lines = ['# Lineage of the map sources', '',
             'Generated by `lineage.py` from the product library, `MapeXlsm_SourcesBuild.xlsx`, `sources.tsv` and',
             '`run_all.py` : do not edit by hand. A source is rebuilt by `fetch.py`, `run_all.py`, then its row of',
             '`MapeXlsm_SourcesBuild.xlsx` imported by `xdevMapshaper>BuildSourcesFromArgSheet`.', '',
             '| Sheet | Codename | Label | Provider | Licence | Chains | Raw datasets | Status |',
             '|---|---|---|---|---|---|---|---|']
    counts = {}
    for code in sorted(library, key=lambda c: library[c][0]):
        sheet, label, provider, licence = library[code]
        if code in FROZEN:
            chains_txt, raw_txt, status = '-', FROZEN[code], 'frozen'
        else:
            chains, raws = inputs_of(by_code[code], header)
            unknown = chains - set(run_all.DEPENDS)
            if unknown:
                raise SystemExit('%s reads chains run_all.py does not declare : %s' % (sheet, sorted(unknown)))
            closure = run_all.order(sorted(chains))
            for c in closure:
                raws |= set(run_all.RAW_INPUTS[c])
            datasets = {}
            for d in sorted(raws):
                if d not in by_raw:
                    raise SystemExit('%s reads the raw folder %s, which sources.tsv does not list' % (sheet, d))
                for m in by_raw[d]:
                    datasets.setdefault(m['dataset'], set()).add(m['access'])
            chains_txt = ', '.join('`%s`' % c for c in closure) or '- (raw files only)'
            raw_txt = ', '.join('%s%s' % (d, ' (manual)' if 'manual' in a else '') for d, a in sorted(datasets.items()))
            status = 'manual' if any('manual' in a for a in datasets.values()) else 'automatic'
        counts[status] = counts.get(status, 0) + 1
        if code in RETOUCHED:
            status += ', retouched'
        lines.append('| %s | %s | %s | %s | %s | %s | %s | %s |'
                     % (sheet, code, label, provider, licence, chains_txt, raw_txt, status))
    lines += ['', '%d sources : %s.' % (len(library), ', '.join('%d %s' % (n, s) for s, n in sorted(counts.items()))), '']
    retouched = [c for c in sorted(library, key=lambda c: library[c][0]) if c in RETOUCHED]
    if retouched:
        lines += ['Corrected by hand after the import :', '']
        lines += ['- `%s` (%s) : %s.' % (library[c][0], c, RETOUCHED[c]) for c in retouched]
        lines += ['']
    unknown_retouched = sorted(set(RETOUCHED) - set(library))
    if unknown_retouched:
        raise SystemExit('RETOUCHED names codenames the library does not hold : %s' % unknown_retouched)
    if pending:
        lines += ['Arg rows not imported yet (no codename) : %s.'
                  % ', '.join('`%s`' % r[header.index(COL_SHEET)] for r in pending), '']
    with open(LINEAGE, 'w', encoding='utf-8', newline='\n') as f:
        f.write('\n'.join(lines))
    print('%s : %d sources, %s' % (LINEAGE, len(library), counts))
    print('%s : %d rows' % (BUILD_TSV, len(rows)))


if __name__ == '__main__':
    main()
