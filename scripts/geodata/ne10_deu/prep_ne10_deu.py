# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
# Licensed under the MapeXlsm License 1.0
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Chain ne10_deu : Germany and its 16 Laender from Natural Earth, map source S_NE10_N0N1_DEU_LAEA.

Inputs (Natural Earth, public domain) :
  Natural Earth_10m/ne_10m_admin_1_states_provinces.shp    the 16 Laender, 1:10m (5.1.1)
  Natural Earth_10m/ne_10m_admin_0_countries.shp           the neighbouring countries, 1:10m (5.1.1)
  Natural Earth_10m/ne_10m_lakes.shp                       the lakes, 1:10m (5.0.0)
Outputs, in this folder :
  ne10_deu_sectors.geojson   two levels in one file, as the NUTS map sources : the country (mx_id DE) and its
                             16 Laender (mx_id DE_<NUTS 1 code>), code spaces 1=EU-NUTS-2024-L0|2=EU-NUTS-2024-L1
  ne10_deu_decor.geojson     the neighbouring countries, LAND overlay of the arg row
  ne10_deu_lakes.geojson     the lakes, LAKE overlay of the arg row : Lake Constance (with its unnamed Untersee,
                             kept by its position) and the IJsselmeer only. Natural Earth does not cut the
                             lakes out of its countries, so a lake is drawn over the land. A lake with an
                             island is cut in two through it (split_holes) : the drawing drops a ring lying
                             inside a larger one (mxMapsSvgPaths.DropContainedSubPaths), so a hole would come
                             out filled.
  ne10_deu_ocean.geojson     the sea, OCEAN overlay of the arg row : one feature, the projected box of the
                             frame. Drawn under everything else, it shows wherever no land covers it.

The frame W 5.5, S 47.2, E 15.5, N 55.1 is projected in EPSG:3035 ; its projected box clips the decor and
the lakes and is the ocean itself. All three are then brought back to longitudes and latitudes, and the
import projects them again with the sectors. The frame crosses no antimeridian, so mapshaper's own inverse
projection is safe (see _common/ne50_continents.py for the case where it is not).

The script simplifies nothing : the level of detail is Natural Earth's own 1:10m generalisation.

Natural Earth codes the Laender in ISO 3166-2 and the map source codes them in NUTS 1 : the table NUTS1 maps one
onto the other, and the script fails if a Land is missing or one is left over.

Requires node on the PATH and mapshaper installed by npm (global).
"""
import json, os, re, shutil, sys, tempfile
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '_common'))
import paths
from mapshaper import run

sys.stdout.reconfigure(encoding='utf-8', errors='replace')

NE10 = paths.NE10
ADMIN1 = paths.raw(os.path.join(NE10, 'ne_10m_admin_1_states_provinces.shp'))
ADMIN0 = paths.raw(os.path.join(NE10, 'ne_10m_admin_0_countries.shp'))
LAKES = paths.raw(os.path.join(NE10, 'ne_10m_lakes.shp'))
PROJ = 'EPSG:3035'
FRAME = (5.5, 47.2, 15.5, 55.1)     # W, S, E, N of the map source's frame
OCEAN_STEP = 10000                  # metres between two vertices of the ocean's edges, before the inverse
KEEP_LAKES = ('Bodensee', 'IJsselmeer')
UNTERSEE_BOX = (8.8, 47.6, 9.2, 47.8)   # W, S, E, N : the unnamed feature inside it is the Untersee
SPLIT_OVERLAP = 0.001               # degrees the two halves of a cut lake overlap : no hairline between them

OUT_SECTORS = os.path.join(paths.chain('ne10_deu'), 'ne10_deu_sectors.geojson')
OUT_DECOR = os.path.join(paths.chain('ne10_deu'), 'ne10_deu_decor.geojson')
OUT_LAKES = os.path.join(paths.chain('ne10_deu'), 'ne10_deu_lakes.geojson')
OUT_OCEAN = os.path.join(paths.chain('ne10_deu'), 'ne10_deu_ocean.geojson')

# ISO 3166-2 (Natural Earth) -> NUTS 1 (the map source's level 2 code space, EU-NUTS-2024-L1)
NUTS1 = {
    'DE-BW': 'DE1', 'DE-BY': 'DE2', 'DE-BE': 'DE3', 'DE-BB': 'DE4', 'DE-HB': 'DE5', 'DE-HH': 'DE6',
    'DE-HE': 'DE7', 'DE-MV': 'DE8', 'DE-NI': 'DE9', 'DE-NW': 'DEA', 'DE-RP': 'DEB', 'DE-SL': 'DEC',
    'DE-SN': 'DED', 'DE-ST': 'DEE', 'DE-SH': 'DEF', 'DE-TH': 'DEG',
}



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


def polygons_of(geometry):
    return geometry['coordinates'] if geometry['type'] == 'MultiPolygon' else [geometry['coordinates']]


def split_holes(feature, tmp):
    """The feature's polygons with no hole : a polygon with one hole is cut along the meridian through the
    hole's middle, both halves overlapping by SPLIT_OVERLAP ; more than one hole raises."""
    pieces = []
    for k, polygon in enumerate(polygons_of(feature['geometry'])):
        if len(polygon) == 1:
            pieces.append(polygon)
            continue
        if len(polygon) > 2:
            raise RuntimeError('%s : %d holes in one polygon, one at most is handled'
                               % (feature['properties']['name'], len(polygon) - 1))
        xs = [p[0] for p in polygon[1]]
        cut = (min(xs) + max(xs)) / 2
        x1, y1, x2, y2 = ring_bounds({'type': 'Polygon', 'coordinates': polygon})
        whole = os.path.join(tmp, 'split_%d.geojson' % k)
        json.dump({'type': 'FeatureCollection', 'features': [{'type': 'Feature', 'properties': {'part': k},
                   'geometry': {'type': 'Polygon', 'coordinates': polygon}}]}, open(whole, 'w', encoding='utf-8'))
        for side, box in (('w', (x1 - 1, y1 - 1, cut + SPLIT_OVERLAP, y2 + 1)),
                          ('e', (cut - SPLIT_OVERLAP, y1 - 1, x2 + 1, y2 + 1))):
            half = os.path.join(tmp, 'split_%d_%s.geojson' % (k, side))
            run([whole, '-clip', 'bbox=%r,%r,%r,%r' % box, '-o', 'format=geojson', half])
            for f in features(half):
                for p in polygons_of(f['geometry']):
                    if len(p) > 1:
                        raise RuntimeError('%s : a half still has a hole' % feature['properties']['name'])
                    pieces.append(p)
    return {'type': 'Feature', 'properties': feature['properties'],
            'geometry': {'type': 'MultiPolygon', 'coordinates': pieces}}


def box_ring(x1, y1, x2, y2, step):
    """Closed ring of a box, counter-clockwise, one vertex every `step` along each edge : straight in the
    projection, its edges must be densified before they are brought back to degrees."""
    def edge(ax, ay, bx, by):
        n = max(1, int(round(max(abs(bx - ax), abs(by - ay)) / step)))
        return [[ax + (bx - ax) * i / n, ay + (by - ay) * i / n] for i in range(n)]
    ring = edge(x1, y1, x2, y1) + edge(x2, y1, x2, y2) + edge(x2, y2, x1, y2) + edge(x1, y2, x1, y1)
    return ring + [ring[0]]


tmp = tempfile.mkdtemp(prefix='mx_deu_')
try:
    # ---- the sectors : the 16 Laender, recoded NUTS 1, plus the country dissolved from them
    lands = os.path.join(tmp, 'lands.geojson')
    run([ADMIN1, '-filter', "adm0_a3 === 'DEU'", '-filter-fields', 'iso_3166_2,name_de,name_en',
         '-o', 'format=geojson', lands])
    found = sorted(f['properties']['iso_3166_2'] for f in features(lands))
    if found != sorted(NUTS1):
        raise RuntimeError('Laender differ from the NUTS 1 table : found %s' % found)
    data = json.load(open(lands, encoding='utf-8'))
    for f in data['features']:
        f['properties'] = {'mx_id': 'DE_' + NUTS1[f['properties']['iso_3166_2']],
                           'name_de': f['properties']['name_de'], 'name_en': f['properties']['name_en']}
    with open(lands, 'w', encoding='utf-8') as fh:
        json.dump(data, fh, ensure_ascii=False)

    country = os.path.join(tmp, 'country.geojson')
    run([lands, '-dissolve', '-each', "mx_id='DE', name_de='Deutschland', name_en='Germany'",
         '-o', 'format=geojson', country])
    sectors = {'type': 'FeatureCollection', 'features': features(country) + features(lands)}
    with open(OUT_SECTORS, 'w', encoding='utf-8') as fh:
        json.dump(sectors, fh, ensure_ascii=False)

    # ---- the frame, projected : its box clips the decor and the lakes
    info = run(['-rectangle', 'bbox=%s,%s,%s,%s' % FRAME, '-proj', PROJ, 'densify', '-info'])
    pbox = tuple(round(v) for v in bounds(info))
    box = '%d,%d,%d,%d' % pbox

    # ---- the decor : every other country ; the lakes : all of them, both clipped on that box
    run([ADMIN0, '-filter', "ADM0_A3 !== 'DEU'", '-filter-fields', 'ADM0_A3,NAME_DE',
         '-proj', PROJ, '-clip', 'bbox=' + box, '-proj', 'wgs84', 'densify', '-o', 'format=geojson', OUT_DECOR])
    run([LAKES, '-filter-fields', 'name,name_de', '-proj', PROJ, '-clip', 'bbox=' + box,
         '-proj', 'wgs84', 'densify', '-o', 'format=geojson', OUT_LAKES])
    data = json.load(open(OUT_LAKES, encoding='utf-8'))
    kept = []
    for f in data['features']:
        if f['properties'].get('name') in KEEP_LAKES:
            kept.append(f)
        elif is_untersee(f):
            f['properties'] = {'name': 'Untersee', 'name_de': 'Untersee'}
            kept.append(f)
    names = sorted(f['properties']['name'] for f in kept)
    if names != sorted(KEEP_LAKES + ('Untersee',)):
        raise RuntimeError('lakes kept differ from Bodensee, Untersee, IJsselmeer : %s' % names)
    data['features'] = [split_holes(f, tmp) for f in kept]
    with open(OUT_LAKES, 'w', encoding='utf-8') as fh:
        json.dump(data, fh, ensure_ascii=False)

    # ---- the ocean : the box itself, written in EPSG:3035 metres, then brought back to degrees
    ocean_proj = os.path.join(tmp, 'ocean_3035.geojson')
    json.dump({'type': 'FeatureCollection', 'features': [{'type': 'Feature', 'properties': {'name': 'Meer'},
               'geometry': {'type': 'Polygon', 'coordinates': [box_ring(*pbox, OCEAN_STEP)]}}]},
              open(ocean_proj, 'w', encoding='utf-8'))
    run([ocean_proj, '-proj', 'wgs84', 'init=' + PROJ, '-o', 'format=geojson', OUT_OCEAN])

    # ---- check : the ocean, projected again, gives back the box within a metre
    back = bounds(run([OUT_OCEAN, '-proj', PROJ, '-info']))
    gap = max(abs(a - b) for a, b in zip(back, pbox))
    if gap > 1:
        raise RuntimeError('ocean round trip off by %.3f m : %s vs %s' % (gap, back, pbox))

    decor = sorted(f['properties']['ADM0_A3'] for f in features(OUT_DECOR))
    lakes = sorted(f['properties'].get('name_de') or f['properties'].get('name') or '?' for f in features(OUT_LAKES))
    print('%s : %d features (DE + %d Laender)' % (OUT_SECTORS, len(sectors['features']), len(found)))
    print('%s : %d countries - %s' % (OUT_DECOR, len(decor), ' '.join(decor)))
    print('%s : %d lakes - %s' % (OUT_LAKES, len(lakes), ', '.join(lakes)))
    print('%s : 1 feature, round trip within %.4f m' % (OUT_OCEAN, gap))
    print('frame %s, projected box %s (%s)' % (FRAME, box, PROJ))
finally:
    shutil.rmtree(tmp)
