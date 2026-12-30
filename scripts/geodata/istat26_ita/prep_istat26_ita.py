# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Chain istat26_ita : builds the map source S_ISTAT26_UTS_ITA_LAEA, the 110 Italian provinces (unita territoriali
sovracomunali) of 1 January 2026, and the two groups lists that gather them by region and by geographical area.

Inputs :
  ISTAT_Limiti01012026_g/ProvCM01012026_g/ProvCM01012026_g_WGS84.shp   ISTAT, boundaries of 1 January 2026,
                              generalised version, UTM 32N ; CC BY 4.0
  Natural Earth_10m/ne_10m_admin_0_countries.shp    Natural Earth 5.1.1, public domain : the neighbouring countries
  MapeXlsm_References.xlsx    the code lists IT-ISTAT-RIP, -REG and -UTS (sheet Codes_Istat) : the codes the map source
                              must hold, their parents, and the labels of the groups
Outputs, in this folder :
  istat26_ita_sectors.geojson     one level : the 110 provinces, mx_id = the 3-digit UTS code, DEN_UTS = the name,
                                  code space 1=IT-ISTAT-UTS
  istat26_ita_decor.geojson       the neighbouring countries, cut away where they overlap Italy, and the two
                                  foreign enclaves, San Marino and the Vatican : LAND overlay of the arg row
  istat26_ita_ocean.geojson       the sea, OCEAN overlay of the arg row : one feature, the projected box of the frame
  istat26_ita_groups_reg.tsv      the provinces by region (IT-ISTAT-REG), for xdevImportSVG>SeedGroupsMatrixFromTsv
  istat26_ita_groups_rip.tsv      the provinces by geographical area (IT-ISTAT-RIP), same use ; in both, the long
                                  label is the list's, the short one the Italian part of a bilingual label

Codes. The shapefile writes COD_UTS, COD_REG and COD_RIP as numbers : 2 is province 002, 1 is region 01. The
script pads them to the lengths of their code spaces and fails unless the 110 codes are exactly those of the
list, and unless each province's region and area are its parents in the lists.

Levels. A province code does not start with its region code, so the map source has one level ; the region and the
area are groups lists (the rule : the finest level, plus groups lists).

Geometry. The provinces are simplified here, in EPSG:3035, as egm26_fra does : the import simplifies nothing
(the Simplify column of the arg row stays empty). The neighbouring countries come from another source, so
their borders cannot share arcs with Italy's : they are clipped on the frame and Italy is erased from them, so
that the decor never covers a province. Where Natural Earth's border falls short of ISTAT's, a sliver of sea
shows, under a tenth of a millimetre on the page. San Marino and the Vatican are taken from the holes of
the dissolved provinces, taken before the simplification, which drops the Vatican : Natural Earth's own
outlines are left out, and the LAND overlay is drawn over the provinces. The other holes
are lakes, inside the province that surrounds them : the drawing fills them, as it does every lake ISTAT
counts as land.

Requires node on the PATH and mapshaper installed by npm (global).
"""
import io, json, os, re, shutil, sys, tempfile
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '_common'))
import paths
import codelists
from mapshaper import run

sys.stdout.reconfigure(encoding='utf-8', errors='replace')

PROVINCES = paths.raw(os.path.join(paths.ISTAT, 'ProvCM01012026_g', 'ProvCM01012026_g_WGS84.shp'))
ADMIN0 = paths.raw(os.path.join(paths.NE10, 'ne_10m_admin_0_countries.shp'))
REFLIB = paths.references()
PROJ = 'EPSG:3035'
FRAME = (6.0, 35.0, 19.2, 47.5)     # W, S, E, N : the map source's frame
SIMPLIFY = 'interval=500'           # metres : a tenth of a millimetre on an A4 page
OCEAN_STEP = 10000                  # metres between two vertices of the ocean's edges, before the inverse
ENCLAVES = {'SMR': 'San Marino', 'VAT': 'Città del Vaticano'}   # Natural Earth ADM0_A3 -> name
SPACE_UTS, SPACE_REG, SPACE_RIP = 'IT-ISTAT-UTS', 'IT-ISTAT-REG', 'IT-ISTAT-RIP'

OUT = paths.chain('istat26_ita')
OUT_SECTORS = os.path.join(OUT, 'istat26_ita_sectors.geojson')
OUT_DECOR = os.path.join(OUT, 'istat26_ita_decor.geojson')
OUT_OCEAN = os.path.join(OUT, 'istat26_ita_ocean.geojson')
OUT_GROUPS = {SPACE_REG: os.path.join(OUT, 'istat26_ita_groups_reg.tsv'),
              SPACE_RIP: os.path.join(OUT, 'istat26_ita_groups_rip.tsv')}


def bounds(info):
    return tuple(map(float, re.search(r'Bounds:\s+([-\d.e]+),([-\d.e]+),([-\d.e]+),([-\d.e]+)', info).groups()))


def features(path):
    return json.load(open(path, encoding='utf-8'))['features']


def polygons_of(geometry):
    return geometry['coordinates'] if geometry['type'] == 'MultiPolygon' else [geometry['coordinates']]


def points(fs):
    return sum(len(r) for f in fs for p in polygons_of(f['geometry']) for r in p)


def inside(point, ring):
    x, y = point
    hit = False
    for (x1, y1), (x2, y2) in zip(ring, ring[1:]):
        if (y1 > y) != (y2 > y) and x < (x2 - x1) * (y - y1) / (y2 - y1) + x1:
            hit = not hit
    return hit


def centre(ring):
    return (sum(p[0] for p in ring[:-1]) / (len(ring) - 1), sum(p[1] for p in ring[:-1]) / (len(ring) - 1))


def box_ring(x1, y1, x2, y2, step):
    """Closed ring of a box, counter-clockwise, one vertex every `step` along each edge : straight in the
    projection, its edges must be densified before they are brought back to degrees."""
    def edge(ax, ay, bx, by):
        n = max(1, int(round(max(abs(bx - ax), abs(by - ay)) / step)))
        return [[ax + (bx - ax) * i / n, ay + (by - ay) * i / n] for i in range(n)]
    ring = edge(x1, y1, x2, y1) + edge(x2, y1, x2, y2) + edge(x2, y2, x1, y2) + edge(x1, y2, x1, y1)
    return ring + [ring[0]]


def short(label):
    """The short label of a group : the Italian part of an official bilingual label ("Valle d'Aosta/Vallee
    d'Aoste"), the label itself otherwise. The long label keeps the official form."""
    return label.split('/')[0]


def write_tsv(path, rows):
    with io.open(path, 'w', encoding='utf-8', newline='') as f:
        f.write('SourceID\tGroup long label\tGroup ID\tGroup short label\r\n')
        for row in rows:
            f.write('\t'.join(row) + '\r\n')


tmp = tempfile.mkdtemp(prefix='mx_ita_')
try:
    # ---- the code lists : what the map source must hold
    uts = {code: (label, parent) for code, label, parent, _f, _t in codelists.read(REFLIB, SPACE_UTS)}
    reg = {code: (label, parent) for code, label, parent, _f, _t in codelists.read(REFLIB, SPACE_REG)}
    rip = {code: (label, parent) for code, label, parent, _f, _t in codelists.read(REFLIB, SPACE_RIP)}

    # ---- the frame, projected : its box clips the decor, and is the ocean
    info = run(['-rectangle', 'bbox=%s,%s,%s,%s' % FRAME, '-proj', PROJ, 'densify', '-info'])
    pbox = tuple(round(v) for v in bounds(info))
    box = '%d,%d,%d,%d' % pbox

    # ---- the provinces : codes padded, simplified in the map source's projection, brought back to degrees ;
    #      the same run dissolves them into the country, which is erased from the decor
    country = os.path.join(tmp, 'country.geojson')
    run([PROVINCES,
         '-each', "mx_id=String(COD_UTS).padStart(3,'0'), mx_reg=String(COD_REG).padStart(2,'0'), "
                  "mx_rip=String(COD_RIP)",
         '-filter-fields', 'mx_id,DEN_UTS,mx_reg,mx_rip',
         '-proj', PROJ,
         '-simplify', SIMPLIFY, 'keep-shapes',
         '-proj', 'wgs84', 'densify',
         '-o', 'format=geojson', OUT_SECTORS,
         '-each', "mx_country='IT'", '-dissolve', 'mx_country', '-o', 'format=geojson', country])
    data = json.load(open(OUT_SECTORS, encoding='utf-8'))
    found = sorted(f['properties']['mx_id'] for f in data['features'])
    if found != sorted(uts):
        raise RuntimeError('provinces differ from the code list %s : missing %s, unknown %s' % (
            SPACE_UTS, sorted(set(uts) - set(found)), sorted(set(found) - set(uts))))
    for f in data['features']:
        p = f['properties']
        if p['mx_reg'] != uts[p['mx_id']][1]:
            raise RuntimeError('province %s : region %s, the list says %s' % (p['mx_id'], p['mx_reg'], uts[p['mx_id']][1]))
        if p['mx_rip'] != reg[p['mx_reg']][1]:
            raise RuntimeError('province %s : area %s, the list says %s' % (p['mx_id'], p['mx_rip'], reg[p['mx_reg']][1]))
    groups = {SPACE_REG: sorted((p['mx_id'], reg[p['mx_reg']][0], p['mx_reg'], short(reg[p['mx_reg']][0]))
                                for p in (f['properties'] for f in data['features'])),
              SPACE_RIP: sorted((p['mx_id'], rip[p['mx_rip']][0], p['mx_rip'], short(rip[p['mx_rip']][0]))
                                for p in (f['properties'] for f in data['features']))}
    for f in data['features']:
        f['properties'] = {'mx_id': f['properties']['mx_id'], 'DEN_UTS': f['properties']['DEN_UTS']}
    json.dump(data, open(OUT_SECTORS, 'w', encoding='utf-8'), ensure_ascii=False)
    for space, rows in groups.items():
        write_tsv(OUT_GROUPS[space], rows)
    sx1, sy1, sx2, sy2 = bounds(run([OUT_SECTORS, '-proj', PROJ, '-info']))
    if not (pbox[0] < sx1 and pbox[1] < sy1 and sx2 < pbox[2] and sy2 < pbox[3]):
        raise RuntimeError('the provinces leave the frame : %s vs %s' % ((sx1, sy1, sx2, sy2), pbox))

    # ---- the enclaves : the holes of the country, before simplification (which drops the Vatican), that
    #      hold the centre of a foreign country of Natural Earth, whose own outline is coarser than ISTAT's
    country_raw = os.path.join(tmp, 'country_raw.geojson')
    run([PROVINCES, '-proj', 'wgs84', '-each', "mx_country='IT'", '-dissolve', 'mx_country',
         '-o', 'format=geojson', country_raw])
    foreign = os.path.join(tmp, 'foreign.geojson')
    run([ADMIN0, '-filter', ' || '.join("ADM0_A3 === '%s'" % c for c in ENCLAVES),
         '-filter-fields', 'ADM0_A3', '-o', 'format=geojson', foreign])
    holes = [hole for f in features(country_raw) for polygon in polygons_of(f['geometry']) for hole in polygon[1:]]
    enclaves, taken = [], set()
    for f in features(foreign):
        code = f['properties']['ADM0_A3']
        mid = centre(polygons_of(f['geometry'])[0][0])
        hits = [i for i, hole in enumerate(holes) if inside(mid, hole)]
        if len(hits) != 1:
            raise RuntimeError('%s : its centre lies in %d holes of the country, one expected' % (code, len(hits)))
        taken.add(hits[0])
        enclaves.append({'type': 'Feature', 'properties': {'ADM0_A3': code, 'NAME': ENCLAVES[code]},
                         'geometry': {'type': 'Polygon', 'coordinates': [holes[hits[0]][::-1]]}})
    got = sorted(e['properties']['ADM0_A3'] for e in enclaves)
    if got != sorted(ENCLAVES):
        raise RuntimeError('enclaves found %s, expected %s' % (got, sorted(ENCLAVES)))
    lakes = len(holes) - len(taken)

    # ---- the neighbouring countries : clipped on the box, Italy erased from them
    country_proj = os.path.join(tmp, 'country_3035.geojson')
    run([country, '-proj', PROJ, '-o', 'format=geojson', country_proj])
    neighbours = os.path.join(tmp, 'neighbours.geojson')
    run([ADMIN0, '-filter', ' && '.join("ADM0_A3 !== '%s'" % c for c in ['ITA'] + sorted(ENCLAVES)),
         '-filter-fields', 'ADM0_A3,NAME_IT', '-each', 'NAME=NAME_IT', '-filter-fields', 'ADM0_A3,NAME',
         '-proj', PROJ, '-clip', 'bbox=' + box, '-filter', '!this.isNull',
         '-erase', country_proj, '-filter', '!this.isNull',
         '-proj', 'wgs84', 'densify', '-o', 'format=geojson', neighbours])
    decor = {'type': 'FeatureCollection', 'features': features(neighbours) + enclaves}
    json.dump(decor, open(OUT_DECOR, 'w', encoding='utf-8'), ensure_ascii=False)

    # ---- the ocean : the box itself, written in EPSG:3035 metres, then brought back to degrees
    ocean_proj = os.path.join(tmp, 'ocean_3035.geojson')
    json.dump({'type': 'FeatureCollection', 'features': [{'type': 'Feature', 'properties': {'name': 'Mare'},
               'geometry': {'type': 'Polygon', 'coordinates': [box_ring(*pbox, OCEAN_STEP)]}}]},
              open(ocean_proj, 'w', encoding='utf-8'))
    run([ocean_proj, '-proj', 'wgs84', 'init=' + PROJ, '-o', 'format=geojson', OUT_OCEAN])

    # ---- check : the ocean, projected again, gives back the box within a metre
    back = bounds(run([OUT_OCEAN, '-proj', PROJ, '-info']))
    gap = max(abs(a - b) for a, b in zip(back, pbox))
    if gap > 1:
        raise RuntimeError('ocean round trip off by %.3f m : %s vs %s' % (gap, back, pbox))

    print('%s : %d provinces, %d points' % (OUT_SECTORS, len(found), points(data['features'])))
    print('%s : %d units, %d points - %s ; %d lake holes left to their province' % (
        OUT_DECOR, len(decor['features']), points(decor['features']),
        ' '.join(sorted(f['properties']['ADM0_A3'] for f in decor['features'])), lakes))
    for space, path in OUT_GROUPS.items():
        print('%s : %d provinces in %d groups (%s)' % (path, len(groups[space]),
                                                         len({r[2] for r in groups[space]}), space))
    print('%s : 1 feature, round trip within %.4f m' % (OUT_OCEAN, gap))
    print('frame %s, projected box %s (%s), simplified %s' % (FRAME, box, PROJ, SIMPLIFY))
finally:
    shutil.rmtree(tmp)
