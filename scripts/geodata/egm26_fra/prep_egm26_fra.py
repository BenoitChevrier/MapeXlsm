# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Chain egm26_fra : builds the map source S_EGM26_N0N1_FRA_L93, metropolitan France and
its 13 regions from NUTS 2024.

Inputs :
  egm26_eur/egm26_eur_sectors.geojson   (chain egm26_eur) NUTS 2024 levels 0 to 3 of Europe from EuroGlobalMap
                                2026, EuroGeographics Open Data Licence ; mx_id coded as in
                                the NUTS map sources : FR, FR_FR1 ...
  egm26_eur/egm26_eur_decor.geojson     (chain egm26_eur) the units no NUTS level covers : Andorra, Monaco ...
  Natural Earth_10m/ne_10m_admin_0_countries.shp    Natural Earth 5.1.1, public domain : Jersey and
                                Guernsey, which no NUTS level covers either
  Natural Earth_10m/ne_10m_lakes.shp                Natural Earth 5.0.0, public domain : the lakes
Outputs, in this folder :
  egm26_fra_sectors.geojson  two levels in one file : the country (FR) and its 13 regions (FR_<NUTS 1>),
                             code spaces 1=EU-NUTS-2024-L0|2=EU-NUTS-2024-L1
  egm26_fra_decor.geojson    every other country of the NUTS file, the decor units and the Channel Islands,
                             LAND overlay of the arg row
  egm26_fra_lakes.geojson    Lake Geneva, Lake Constance and its Untersee, LAKE overlay of the arg row : NUTS draws
                             its borders across the lakes, which it counts as land
  egm26_fra_ocean.geojson    the sea, OCEAN overlay of the arg row : one feature, the projected box of the frame

The map source's frame is W -5.8, S 41, E 10, N 51.5. That rectangle is projected (EPSG:2154, Lambert-93, as the
IGN map sources) ; its projected box clips the decor and the lakes and is the ocean itself. Everything is then
brought back to longitudes and latitudes, and the import projects it again. The sectors are not clipped :
the script fails if the country leaves the box.

The geometry is simplified here, not at import : the import simplifies the sectors only, and EuroGlobalMap is
a 1:1 million source. The sectors and the neighbouring countries come out of one mapshaper run on the raw
NUTS file, so that both layers share their arcs and a border stays one line once simplified ; simplified
apart, or after a round trip through another projection, they no longer meet. The arg row therefore leaves
its Simplify column empty.

Requires node on the PATH and mapshaper installed by npm (global).
"""
import json, os, re, shutil, sys, tempfile
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '_common'))
import paths
from mapshaper import run

sys.stdout.reconfigure(encoding='utf-8', errors='replace')

NUTS = paths.raw(os.path.join(paths.chain('egm26_eur'), 'egm26_eur_sectors.geojson'))
DECOR_UNITS = paths.raw(os.path.join(paths.chain('egm26_eur'), 'egm26_eur_decor.geojson'))
NE10 = paths.NE10
ADMIN0 = paths.raw(os.path.join(NE10, 'ne_10m_admin_0_countries.shp'))
LAKES = paths.raw(os.path.join(NE10, 'ne_10m_lakes.shp'))
PROJ = 'EPSG:2154'
FRAME = (-5.8, 41.0, 10.0, 51.5)    # W, S, E, N : the map source's frame
SIMPLIFY = 'interval=500'           # metres : a tenth of a millimetre on an A4 page
OCEAN_STEP = 10000                  # metres between two vertices of the ocean's edges, before the inverse
CHANNEL_ISLANDS = {'GGY': 'GG', 'JEY': 'JE'}     # Natural Earth ADM0_A3 -> the decor code
KEEP_LAKES = ('Lake Geneva', 'Bodensee')
UNTERSEE_BOX = (8.8, 47.6, 9.2, 47.8)   # W, S, E, N : the unnamed feature inside it is the Untersee

OUT_SECTORS = os.path.join(paths.chain('egm26_fra'), 'egm26_fra_sectors.geojson')
OUT_DECOR = os.path.join(paths.chain('egm26_fra'), 'egm26_fra_decor.geojson')
OUT_LAKES = os.path.join(paths.chain('egm26_fra'), 'egm26_fra_lakes.geojson')
OUT_OCEAN = os.path.join(paths.chain('egm26_fra'), 'egm26_fra_ocean.geojson')

REGIONS = ['FR_FR1', 'FR_FRB', 'FR_FRC', 'FR_FRD', 'FR_FRE', 'FR_FRF', 'FR_FRG', 'FR_FRH', 'FR_FRI',
           'FR_FRJ', 'FR_FRK', 'FR_FRL', 'FR_FRM']



def bounds(info):
    return tuple(map(float, re.search(r'Bounds:\s+([-\d.e]+),([-\d.e]+),([-\d.e]+),([-\d.e]+)', info).groups()))


def features(path):
    return json.load(open(path, encoding='utf-8'))['features']


def ring_bounds(geometry):
    polygons = geometry['coordinates'] if geometry['type'] == 'MultiPolygon' else [geometry['coordinates']]
    xs = [p[0] for poly in polygons for p in poly[0]]
    ys = [p[1] for poly in polygons for p in poly[0]]
    return min(xs), min(ys), max(xs), max(ys)


def is_untersee(feature):
    if feature['properties'].get('name'):
        return False
    x1, y1, x2, y2 = ring_bounds(feature['geometry'])
    w, s, e, n = UNTERSEE_BOX
    return w <= x1 and x2 <= e and s <= y1 and y2 <= n


def box_ring(x1, y1, x2, y2, step):
    """Returns the closed ring of a box, counter-clockwise, one vertex every `step` along each edge : straight
    in the projection, its edges must be densified before they are brought back to degrees."""
    def edge(ax, ay, bx, by):
        n = max(1, int(round(max(abs(bx - ax), abs(by - ay)) / step)))
        return [[ax + (bx - ax) * i / n, ay + (by - ay) * i / n] for i in range(n)]
    ring = edge(x1, y1, x2, y1) + edge(x2, y1, x2, y2) + edge(x2, y2, x1, y2) + edge(x1, y2, x1, y1)
    return ring + [ring[0]]


tmp = tempfile.mkdtemp(prefix='mx_fra_')
try:
    # ---- the map source's frame, projected : its box clips the decor and the lakes, and is the ocean
    info = run(['-rectangle', 'bbox=%s,%s,%s,%s' % FRAME, '-proj', PROJ, 'densify', '-info'])
    pbox = tuple(round(v) for v in bounds(info))
    box = '%d,%d,%d,%d' % pbox

    # ---- sectors and neighbouring countries : one run, two layers of one dataset, shared arcs
    countries = os.path.join(tmp, 'countries.geojson')
    run(['-i', NUTS, 'name=nuts',
         '-filter', "CNTR_CODE === 'FR' && LEVL_CODE <= 1", '+', 'name=sectors', 'target=nuts',
         '-filter', "CNTR_CODE !== 'FR' && LEVL_CODE === 0", '+', 'name=countries', 'target=nuts',
         '-drop', 'target=nuts',
         '-filter-fields', 'mx_id,NUTS_ID,LEVL_CODE,NAME_LATN', 'target=sectors',
         '-each', 'mx_decor=CNTR_CODE', 'target=countries',
         '-filter-fields', 'mx_decor', 'target=countries',
         '-proj', PROJ, 'target=*',
         '-clip', 'bbox=' + box, 'target=countries',
         '-filter', '!this.isNull', 'target=countries',
         '-simplify', SIMPLIFY, 'keep-shapes', 'target=*',
         '-proj', 'wgs84', 'densify', 'target=*',
         '-o', 'format=geojson', OUT_SECTORS, 'target=sectors',
         '-o', 'format=geojson', countries, 'target=countries'])
    found = sorted(f['properties']['mx_id'] for f in features(OUT_SECTORS))
    if found != sorted(['FR'] + REGIONS):
        raise RuntimeError('sectors differ from FR and its 13 regions : found %s' % found)
    sx1, sy1, sx2, sy2 = bounds(run([OUT_SECTORS, '-proj', PROJ, '-info']))
    if not (pbox[0] < sx1 and pbox[1] < sy1 and sx2 < pbox[2] and sy2 < pbox[3]):
        raise RuntimeError('the sectors leave the frame : %s vs %s' % ((sx1, sy1, sx2, sy2), pbox))

    # ---- the small units : the decor units and the Channel Islands, clipped, not simplified
    units = os.path.join(tmp, 'units.geojson')
    run([DECOR_UNITS, '-proj', PROJ, '-clip', 'bbox=' + box, '-filter', '!this.isNull',
         '-proj', 'wgs84', 'densify', '-o', 'format=geojson', units])
    islands = os.path.join(tmp, 'islands.geojson')
    run([ADMIN0, '-filter', ' || '.join("ADM0_A3 === '%s'" % c for c in CHANNEL_ISLANDS),
         '-each', 'mx_decor=%s[ADM0_A3]' % json.dumps(CHANNEL_ISLANDS), '-filter-fields', 'mx_decor',
         '-o', 'format=geojson', islands])
    decor = {'type': 'FeatureCollection', 'features': features(countries) + features(units) + features(islands)}
    json.dump(decor, open(OUT_DECOR, 'w', encoding='utf-8'), ensure_ascii=False)

    # ---- the lakes : Lake Geneva, Lake Constance and its unnamed Untersee
    run([LAKES, '-filter-fields', 'name,name_fr', '-proj', PROJ, '-clip', 'bbox=' + box,
         '-proj', 'wgs84', 'densify', '-o', 'format=geojson', OUT_LAKES])
    data = json.load(open(OUT_LAKES, encoding='utf-8'))
    kept = []
    for f in data['features']:
        if f['properties'].get('name') in KEEP_LAKES:
            kept.append(f)
        elif is_untersee(f):
            f['properties'] = {'name': 'Untersee', 'name_fr': 'Untersee'}
            kept.append(f)
    names = sorted(f['properties']['name'] for f in kept)
    if names != sorted(KEEP_LAKES + ('Untersee',)):
        raise RuntimeError('lakes kept differ from %s and the Untersee : %s' % (KEEP_LAKES, names))
    if any(len(p) > 1 for f in kept for p in (f['geometry']['coordinates'] if f['geometry']['type'] == 'MultiPolygon'
                                              else [f['geometry']['coordinates']])):
        raise RuntimeError('a lake has an island : the drawing would fill it (see prep_ne10_deu.split_holes)')
    data['features'] = kept
    json.dump(data, open(OUT_LAKES, 'w', encoding='utf-8'), ensure_ascii=False)

    # ---- the ocean : the box itself, written in EPSG:2154 metres, then brought back to degrees
    ocean_proj = os.path.join(tmp, 'ocean_2154.geojson')
    json.dump({'type': 'FeatureCollection', 'features': [{'type': 'Feature', 'properties': {'name': 'Mer'},
               'geometry': {'type': 'Polygon', 'coordinates': [box_ring(*pbox, OCEAN_STEP)]}}]},
              open(ocean_proj, 'w', encoding='utf-8'))
    run([ocean_proj, '-proj', 'wgs84', 'init=' + PROJ, '-o', 'format=geojson', OUT_OCEAN])

    # ---- check : the ocean, projected again, gives back the box within a metre
    back = bounds(run([OUT_OCEAN, '-proj', PROJ, '-info']))
    gap = max(abs(a - b) for a, b in zip(back, pbox))
    if gap > 1:
        raise RuntimeError('ocean round trip off by %.3f m : %s vs %s' % (gap, back, pbox))

    def points(fs):
        return sum(len(r) for f in fs for p in (f['geometry']['coordinates'] if f['geometry']['type'] == 'MultiPolygon'
                                                else [f['geometry']['coordinates']]) for r in p)

    print('%s : %d features (FR + %d regions), %d points' % (OUT_SECTORS, len(found), len(found) - 1,
                                                            points(features(OUT_SECTORS))))
    print('%s : %d units, %d points - %s' % (OUT_DECOR, len(decor['features']), points(decor['features']),
                                             ' '.join(sorted(f['properties']['mx_decor'] for f in decor['features']))))
    print('%s : %s' % (OUT_LAKES, ', '.join(names)))
    print('%s : 1 feature, round trip within %.4f m' % (OUT_OCEAN, gap))
    print('frame %s, projected box %s (%s), simplified %s' % (FRAME, box, PROJ, SIMPLIFY))
finally:
    shutil.rmtree(tmp)
