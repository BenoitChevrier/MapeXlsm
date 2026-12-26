# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
# Licensed under the MapeXlsm License 1.0
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Chain egm26_eur : builds the NUTS 2024 European map sources S_EGM26_N0N2_EUR_LAEA and S_EGM26_N0N1N2N3_EUR_LAEA
out of EuroGlobalMap 2026. The chain egm26_fra reads its outputs too.

Outputs, in the chain folder :
    egm26_eur_sectors.geojson     the sectors : every unit with a code in EU-NUTS-2024-Lx, levels 0 to 3
    egm26_eur_decor.geojson       the decor : enclosed territories with no such code, for a LAND overlay
    egm26_eur_apercu_carte*.svg   one SVG per map source, a visual check, not a product
    egm26_eur.lineage.txt         what was read, what was run, what came out
  and, in _work : labels_nuts2024.csv, the labels joined to the sectors.

A map source is this script, its sources and its arg row : anything that cannot be rebuilt from them does not
belong in the product.

Inputs :
  EuroGlobalMap 2026, Shapefile delivery (Open Maps For Europe), 1:1 000 000, ETRS89 degrees, data of
    January 2024. Licence : EuroGeographics Open Data Licence, commercial use included, attribution
    "(C) EuroGeographics 2026." at every use, passed on in sub-licences without restrictive condition.
    The licensor may stop distributing under these terms : archive the downloaded vintage beside the map source.
  Eurostat NUTS2021-NUTS2024.xlsx : the transliterated labels. Licence : Eurostat re-use policy, commercial
    use included, source cited. The GISCO geometries are non-commercial : only Eurostat codes and labels
    are read.
  MapeXlsm_References.xlsx (the reference library) : the code lists of EU-NUTS-2024-L1..L3.
  Eurostat NUTS_RG_03M_2021_4326_LEVL_<n>.geojson : the country names (the classification starts at level 1)
    and the British units (the UK keeps its 2021 codes). Only codes and Latin names are read, never geometries.

Scope :
  The 27 Member States (NUTS) and 12 other countries (Statistical Regions), plus the United Kingdom with its
  2021 codes, which the 2024 edition does not reuse. Bosnia has no level 3 and Kosovo none drawn by EGM : both
  enter at level 2, which is why the levels are dissolved upward from level 2.
  Turkey, Ukraine, Moldova and Georgia stay out of the map : the decor fills holes, it never extends the frame.
  Eastern Thrace is the exception, kept as decor beside Greek Thrace and inside the frame.
  Mount Athos is ELZZZ, extra-regio : a code meaning "no region" cannot be a sector, so it is decor.
"""
import io
import json
import os
import sys
import time

import openpyxl

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '_common'))
import paths
import mapshaper as mapshaper_cli
import codelists

sys.stdout.reconfigure(encoding='utf-8')

EGM = paths.EGM
CODELISTS = paths.raw(os.path.join(paths.NUTS, 'NUTS2021-NUTS2024.xlsx'))
REFLIB = paths.references()
OUT = paths.chain('egm26_eur')
WORK = os.path.join(OUT, '_work')

SECTORS = os.path.join(OUT, 'egm26_eur_sectors.geojson')
DECOR = os.path.join(OUT, 'egm26_eur_decor.geojson')
LINEAGE = os.path.join(OUT, 'egm26_eur.lineage.txt')
LABELS = os.path.join(WORK, 'labels_nuts2024.csv')
THRACE = os.path.join(WORK, 'clip_thrace.geojson')
NUTS2021 = [paths.raw(os.path.join(paths.NUTS, 'NUTS_RG_03M_2021_4326_LEVL_%d.geojson' % lvl)) for lvl in range(4)]

# territories excluded from the sectors
ICC_OUT = ['GP', 'MQ', 'GF', 'RE', 'YT', 'MF']   # French outermost regions : one source, one connected territory
ICC_OUT += ['SJ']                                # Svalbard and Jan Mayen : 78 deg N stretches the frame
NUTS_OUT = ['ES70', 'PT20', 'PT30']              # Canaries, Azores, Madeira : same rule
KOSOVO_AS_SERBIA = 'RS23'                        # the Kosovo districts of the Serbian reading, replaced by XK00

# European Turkey : the straits already separate Thrace from Anatolia, so the Turkish land is exploded and
# pieces are selected, nothing is clipped. Kept : Thrace and Gokceada, west of the Dardanelles. Dropped :
# Anatolia, Bozcaada (south of the mouth) and the Marmara islands (between the straits).
THRACE_KEEP = ('this.innerY > 40.0 && this.innerX < 29.2'
               ' && (this.area > 1e9 || this.innerX < 26.5)')

# Kaliningrad : land enclosed by sectors is a hole and becomes decor ; land touching the edge of the frame
# stays out. Of the Russian pieces, only the oblast and the Vistula Spit are enclosed.
KALININGRAD_KEEP = 'this.innerX < 23 && this.innerY > 54 && this.innerY < 56'

# the micro-states, enclosed by sectors and with no NUTS nor SR code of their own : they would be holes in
# Italy, Spain and France on a zoomed map
MICRO_STATES = ['AD', 'SM', 'VA', 'MC', 'GI']

LOG = []


def say(line=''):
    print(line)
    LOG.append(line)


def mapshaper(args, tag):
    t0 = time.time()
    out = mapshaper_cli.run(args)
    for l in out.splitlines():
        if l.startswith('[') and ('dissolve' in l or 'join' in l or 'clip' in l or 'filter' in l):
            say('      ' + l.strip())
    say('      %s : %.1f s' % (tag, time.time() - t0))
    return out


# ---------------------------------------------------------------- 0. the sources : size and date
def inventory():
    say('== SOURCES')
    for p in (os.path.join(EGM, 'NUTS3.shp'), os.path.join(EGM, 'NUTS3_optionRS.shp'),
              os.path.join(EGM, 'PolbndA.shp'), os.path.join(EGM, 'PolbndA_optionKS.shp'),
              CODELISTS, REFLIB) + tuple(NUTS2021):
        st = os.stat(p)
        say('   %-28s %10.1f MB   %s' % (os.path.basename(p), st.st_size / 1e6,
                                         time.strftime('%Y-%m-%d', time.localtime(st.st_mtime))))
    say('   mapshaper %s' % mapshaper_cli.version())
    say()


# ---------------------------------------------------------------- 1. the labels
def build_labels():
    say('== LABELS')
    labels = {}
    # a space is found through the B6 declaration of its sheet, never by a sheet name (codelists.read)
    for lvl in (1, 2, 3):
        d = codelists.labels(REFLIB, 'EU-NUTS-2024-L%d' % lvl)
        labels.update(d)
        say('   level %d, lists of the REFERENCE library     : %4d' % (lvl, len(d)))

    wb = openpyxl.load_workbook(CODELISTS, read_only=True, data_only=True)
    n = 0
    for r in wb['Cyrillic & Greek to Latin'].iter_rows(min_row=2, max_col=3, values_only=True):
        if r[0] and r[2] and str(r[0]).strip() in labels:
            labels[str(r[0]).strip()] = str(r[2]).strip()
            n += 1
    wb.close()
    say('   Eurostat transliterations applied          : %4d' % n)

    n0 = nuk = 0
    for f in [f for path in NUTS2021 for f in json.load(io.open(path, encoding='utf-8'))['features']]:
        p = f['properties']
        code, name = str(p['NUTS_ID']).strip(), str(p['NAME_LATN'] or '').strip()
        if not name:
            continue
        if p['LEVL_CODE'] == 0:
            labels[code] = name
            n0 += 1
        elif code.startswith('UK'):
            labels[code] = name
            nuk += 1
    say('   country names, taken from the 2021 map     : %4d' % n0)
    say('   British units, taken from the 2021 map     : %4d' % nuk)

    n = 0
    for code in sorted(set(k[:2] for k in labels)):
        if code not in labels and (code + '0') in labels:
            labels[code] = labels[code + '0']
            n += 1
    say('   countries named by their only level 1 unit : %4d' % n)

    os.makedirs(WORK, exist_ok=True)
    with io.open(LABELS, 'w', encoding='utf-8', newline='') as f:
        f.write('NUTS_ID,NAME_LATN\n')
        for k in sorted(labels):
            f.write('%s,"%s"\n' % (k, labels[k].replace('"', '""')))
    say('   TOTAL                                      : %4d' % len(labels))
    say()
    return labels


# ---------------------------------------------------------------- 2. the sectors
def build_sectors():
    say('== SECTORS')
    mapshaper([
        '-i', os.path.join(EGM, 'NUTS3.shp'), 'encoding=utf8', 'name=main',
        '-filter', '%s.indexOf(ICC) == -1' % json.dumps(ICC_OUT),
        '-filter', '%s.indexOf(NUTS_CODE.substr(0,4)) == -1' % json.dumps(NUTS_OUT),
        '-filter', 'NUTS_CODE.charAt(2) != "Z"',
        '-i', os.path.join(EGM, 'NUTS3_optionRS.shp'), 'encoding=utf8', 'name=rs',
        '-filter', 'NUTS_CODE.substr(0,4) != "%s"' % KOSOVO_AS_SERBIA, 'target=rs',
        '-i', os.path.join(EGM, 'PolbndA.shp'), 'encoding=utf8', 'name=me',
        '-filter', 'ICC == "ME" && TAA == 2', 'target=me',
        '-each', 'NUTS_CODE="ME000"', 'target=me',
        '-merge-layers', 'target=main,rs,me', 'force', 'name=lvl3',
        '-dissolve', 'NUTS_CODE', 'name=lvl3',
        '-each', 'c2=NUTS_CODE.substr(0,4)',
        '-dissolve', 'c2', '+', 'name=lvl2', '-each', 'NUTS_CODE=c2',
        '-i', os.path.join(EGM, 'PolbndA.shp'), 'encoding=utf8', 'name=ba',
        '-filter', 'ICC == "BA" && TAA == 2', 'target=ba',
        '-each', 'NUTS_CODE="BA0"+SHN1.charAt(2)', 'target=ba',
        '-dissolve', 'NUTS_CODE', 'target=ba', 'name=ba',
        '-i', os.path.join(EGM, 'PolbndA_optionKS.shp'), 'encoding=utf8', 'name=xk',
        '-filter', 'ICC == "KS"', 'target=xk',
        '-each', 'NUTS_CODE="XK00"', 'target=xk',
        '-dissolve', 'NUTS_CODE', 'target=xk', 'name=xk',
        '-merge-layers', 'target=lvl2,ba,xk', 'force', 'name=lvl2',
        '-each', 'c1=NUTS_CODE.substr(0,3), c0=NUTS_CODE.substr(0,2)', 'target=lvl2',
        '-dissolve', 'c1', '+', 'name=lvl1', '-each', 'NUTS_CODE=c1',
        '-target', 'lvl2', '-dissolve', 'c0', '+', 'name=lvl0', '-each', 'NUTS_CODE=c0',
        '-merge-layers', 'target=lvl0,lvl1,lvl2,lvl3', 'force', 'name=nuts_2024_L0_L3_eur',
        '-each', 'NUTS_ID=NUTS_CODE, LEVL_CODE=NUTS_CODE.length-2, CNTR_CODE=NUTS_CODE.substr(0,2),'
                 ' mx_id=[NUTS_CODE.substr(0,2),NUTS_CODE.substr(0,3),NUTS_CODE.substr(0,4),NUTS_CODE]'
                 '.slice(0,NUTS_CODE.length-1).join("_")',
        # a second id for the L0+L2 map source, which skips level 1 : the importer reads a sector's level from
        # the depth of its id, so "FR_FRJ_FRJ2" would land at level 3. mx_id2 is the two-block path
        # "FR_FRJ2", empty at levels 1 and 3, which that map source drops
        '-each', 'mx_id2 = (NUTS_CODE.length === 2 ? NUTS_CODE :'
                 ' (NUTS_CODE.length === 4 ? NUTS_CODE.substr(0,2) + "_" + NUTS_CODE : ""))',
        '-join', LABELS, 'keys=NUTS_ID,NUTS_ID', 'fields=NAME_LATN',
        '-filter-fields', 'mx_id,mx_id2,NUTS_ID,LEVL_CODE,CNTR_CODE,NAME_LATN',
        '-o', SECTORS,
    ], 'sectors')
    say()


# ---------------------------------------------------------------- 3. the decor
def build_decor():
    say('== DECOR')
    os.makedirs(WORK, exist_ok=True)
    mapshaper([
        '-i', os.path.join(EGM, 'PolbndA.shp'), 'encoding=utf8', 'name=thrace',
        '-filter', 'ICC == "TR" && TAA == 2', 'target=thrace',
        '-explode', 'target=thrace',
        '-filter', THRACE_KEEP, 'target=thrace',
        '-each', 'mx_decor="TR-THRACE"', 'target=thrace',
        '-dissolve', 'mx_decor', 'target=thrace', 'name=thrace',
        '-i', os.path.join(EGM, 'PolbndA.shp'), 'encoding=utf8', 'name=kalin',
        '-filter', 'ICC == "RU" && TAA == 2', 'target=kalin',
        '-explode', 'target=kalin',
        '-filter', KALININGRAD_KEEP, 'target=kalin',
        '-each', 'mx_decor="RU-KALININGRAD"', 'target=kalin',
        '-dissolve', 'mx_decor', 'target=kalin', 'name=kalin',
        '-i', os.path.join(EGM, 'PolbndA.shp'), 'encoding=utf8', 'name=micro',
        '-filter', 'TAA == 2 && %s.indexOf(ICC) > -1' % json.dumps(MICRO_STATES), 'target=micro',
        '-each', 'mx_decor=ICC', 'target=micro',
        '-dissolve', 'mx_decor', 'target=micro', 'name=micro',
        '-i', os.path.join(EGM, 'NUTS3.shp'), 'encoding=utf8', 'name=athos',
        '-filter', 'NUTS_CODE == "ELZZZ"', 'target=athos',
        '-each', 'mx_decor="EL-ATHOS"', 'target=athos',
        '-dissolve', 'mx_decor', 'target=athos', 'name=athos',
        '-merge-layers', 'target=thrace,kalin,micro,athos', 'force', 'name=nuts_2024_decor_eur',
        '-filter-fields', 'mx_decor',
        '-o', DECOR,
    ], 'decor')
    say()


# ---------------------------------------------------------------- 4. what came out
def check():
    say('== RESULT')
    for path, key in ((SECTORS, 'NUTS_ID'), (DECOR, 'mx_decor')):
        gj = json.load(io.open(path, encoding='utf-8'))
        feats = gj['features']
        say('   %-30s %6d features   %8.1f MB' % (os.path.basename(path), len(feats),
                                                     os.path.getsize(path) / 1e6))
        if key == 'NUTS_ID':
            per = {}
            for f in feats:
                per[f['properties']['LEVL_CODE']] = per.get(f['properties']['LEVL_CODE'], 0) + 1
            say('      per level : %s' % ' '.join('L%d %d' % (k, per[k]) for k in sorted(per)))
            miss = [f['properties']['NUTS_ID'] for f in feats
                    if not (f['properties'].get('NAME_LATN') or '').strip()]
            say('      without a label : %s' % (', '.join(miss) if miss else 'none'))
            pays = sorted(set(f['properties']['CNTR_CODE'] for f in feats))
            say('      %d countries : %s' % (len(pays), ' '.join(pays)))
        else:
            say('      pieces : %s' % ', '.join(sorted(f['properties']['mx_decor'] for f in feats)))
        xs, ys = [], []

        def walk(c):
            if isinstance(c[0], (int, float)):
                xs.append(c[0])
                ys.append(c[1])
            else:
                for x in c:
                    walk(x)
        for f in feats:
            walk(f['geometry']['coordinates'])
        say('      extent : W %.2f  S %.2f  E %.2f  N %.2f' % (min(xs), min(ys), max(xs), max(ys)))
    say()


# the 27 Member States : the perimeter of the preview of map source B (level 3)
EU27 = ['AT', 'BE', 'BG', 'CY', 'CZ', 'DE', 'DK', 'EE', 'EL', 'ES', 'FI', 'FR', 'HR', 'HU', 'IE',
        'IT', 'LT', 'LU', 'LV', 'MT', 'NL', 'PL', 'PT', 'RO', 'SE', 'SI', 'SK']


# ---------------------------------------------------------------- 5. what each map source looks like
def build_apercus():
    """Writes one SVG per map source, sectors and decor styled apart : a visual check, not a product.
    The add-in builds the map source itself from the arg row."""
    say('== PREVIEWS')
    for tag, sector_filter, level in (
            ('carteA', 'LEVL_CODE == 2', 'level 2, 38 countries'),
            ('carteB', 'LEVL_CODE == 3 && %s.indexOf(CNTR_CODE) > -1' % json.dumps(EU27), 'level 3, EU-27')):
        svg = os.path.join(OUT, 'egm26_eur_apercu_%s.svg' % tag)
        args = [
            '-i', SECTORS, 'name=sect',
            '-filter', sector_filter, 'target=sect',
            '-each', 'mx_role="sector"', 'target=sect',
        ]
        if tag == 'carteB':
            # map source B draws the EU alone : the non-EU countries inside the frame become decor,
            # or the map would read as a set of islands
            args += [
                '-i', SECTORS, 'name=out',
                '-filter', 'LEVL_CODE == 0 && %s.indexOf(CNTR_CODE) == -1' % json.dumps(EU27), 'target=out',
                '-each', 'mx_role="decor"', 'target=out',
            ]
        args += [
            '-i', DECOR, 'name=dec', '-each', 'mx_role="decor"', 'target=dec',
            '-merge-layers', 'target=*', 'force', 'name=all',
            '-proj', 'EPSG:3035', '-simplify', '2%', 'keep-shapes',
            '-split', 'mx_role',
            '-style', 'fill=#cfe0ee', 'stroke=#3b6ea5', 'stroke-width=0.5', 'target=sector',
            # the decor is contrasted on purpose : grey on white would hide the small pieces the
            # preview has to show (Kaliningrad, Andorra, San Marino, Gibraltar)
            '-style', 'fill=#e8b08a', 'stroke=#b5733f', 'stroke-width=0.6', 'target=decor',
            '-o', 'format=svg', svg, 'target=*',
        ]
        mapshaper(args, 'preview %s (%s)' % (tag, level))
        say('      %-34s %8.1f MB' % (os.path.basename(svg), os.path.getsize(svg) / 1e6))
    say()


if __name__ == '__main__':
    t0 = time.time()
    say('prep_egm26_eur.py   %s' % time.strftime('%Y-%m-%d %H:%M:%S'))
    say()
    inventory()
    build_labels()
    build_sectors()
    build_decor()
    check()
    build_apercus()
    say('total %.1f s' % (time.time() - t0))
    io.open(LINEAGE, 'w', encoding='utf-8', newline='').write('\n'.join(LOG) + '\n')
    print('\nlineage written : %s' % LINEAGE)
