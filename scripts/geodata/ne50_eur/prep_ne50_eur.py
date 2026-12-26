# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
# Licensed under the MapeXlsm License 1.0
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Chain ne50_eur : the countries of Europe and its rim in orthographic projection, map source S_NE50_A0_EUR_ORTHO.

Input :
  ne50_wld/ne50_wld_sectors.geojson   Natural Earth 5.1.1 at 1:50m, public domain, coded in ISO 3166-1
                                      alpha-3 (mx_iso3) - chain ne50_wld, to run first
Outputs, in this folder :
  ne50_eur_sectors.geojson   every country inside the frame, clipped to it, the Maghreb and the Near East
                             included
  ne50_eur_ocean.geojson     the sea, OCEAN overlay of the arg row : one feature, the frame itself

The projection is +proj=ortho +lat_0=52.56 +lon_0=10 on the sphere R = 6378137, and the frame (BOX) is given
in projected metres. The sectors are clipped there and brought back to longitudes and latitudes, and the
import projects them again. The frame spans longitudes -56 to 89 and crosses no antimeridian, so mapshaper's
own inverse projection is safe.

The script fails if one of the map source's 63 codes (WIKI_CODES) is missing ; it prints the codes it adds.

Requires node on the PATH and mapshaper installed by npm (global).
"""
import json, os, re, shutil, sys, tempfile
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '_common'))
import paths
from mapshaper import run

sys.stdout.reconfigure(encoding='utf-8', errors='replace')

SRC = paths.raw(os.path.join(paths.chain('ne50_wld'), 'ne50_wld_sectors.geojson'))
PROJ = '+proj=ortho +lat_0=52.56 +lon_0=10 +R=6378137'
BOX = (-2675777, -1901562, 3383595, 2752968)     # the map source's frame, projected metres
OCEAN_STEP = 10000                  # metres between two vertices of the ocean's edges, before the inverse

OUT_SECTORS = os.path.join(paths.chain('ne50_eur'), 'ne50_eur_sectors.geojson')
OUT_OCEAN = os.path.join(paths.chain('ne50_eur'), 'ne50_eur_ocean.geojson')

WIKI_CODES = set('''ALB AND ARM AUT AZE BEL BGR BIH BLR CHE CYP CZE DEU DNK DZA ESP EST FIN FRA GBR GEO GRC GRL
HRV HUN IRL IRN IRQ ISL ISR ITA JOR KAZ LBN LIE LTU LUX LVA MAR MCO MDA MKD MLT MNE NLD NOR POL PRT PSE ROU
RUS SAU SMR SRB SVK SVN SWE SYR TKM TUN TUR UKR VAT'''.split())



def bounds(info):
    return tuple(map(float, re.search(r'Bounds:\s+([-\d.e]+),([-\d.e]+),([-\d.e]+),([-\d.e]+)', info).groups()))


def features(path):
    return json.load(open(path, encoding='utf-8'))['features']


def box_ring(x1, y1, x2, y2, step):
    """Closed ring of a box, counter-clockwise, one vertex every `step` along each edge : straight in the
    projection, its edges must be densified before they are brought back to degrees."""
    def edge(ax, ay, bx, by):
        n = max(1, int(round(max(abs(bx - ax), abs(by - ay)) / step)))
        return [[ax + (bx - ax) * i / n, ay + (by - ay) * i / n] for i in range(n)]
    ring = edge(x1, y1, x2, y1) + edge(x2, y1, x2, y2) + edge(x2, y2, x1, y2) + edge(x1, y2, x1, y1)
    return ring + [ring[0]]


tmp = tempfile.mkdtemp(prefix='mx_eur_')
try:
    box = '%d,%d,%d,%d' % BOX

    # ---- the sectors : every country, clipped to the frame
    run([SRC, '-filter-fields', 'mx_iso3,NAME_FR,NAME_EN', '-proj', PROJ, '-clip', 'bbox=' + box,
         '-filter', '!this.isNull', '-proj', 'wgs84', 'densify', '-o', 'format=geojson', OUT_SECTORS])
    codes = [f['properties']['mx_iso3'] for f in features(OUT_SECTORS)]
    if len(codes) != len(set(codes)):
        raise RuntimeError('duplicate codes : %s' % sorted(c for c in set(codes) if codes.count(c) > 1))
    missing = WIKI_CODES - set(codes)
    if missing:
        raise RuntimeError('codes of the wiki map not found : %s' % sorted(missing))

    # ---- check : the sectors, projected again, stay inside the frame
    sx1, sy1, sx2, sy2 = bounds(run([OUT_SECTORS, '-proj', PROJ, '-info']))
    if not (BOX[0] - 1 <= sx1 and BOX[1] - 1 <= sy1 and sx2 <= BOX[2] + 1 and sy2 <= BOX[3] + 1):
        raise RuntimeError('the sectors leave the frame : %s vs %s' % ((sx1, sy1, sx2, sy2), BOX))

    # ---- the ocean : the frame itself, written in projected metres, then brought back to degrees
    ocean_proj = os.path.join(tmp, 'ocean_ortho.geojson')
    json.dump({'type': 'FeatureCollection', 'features': [{'type': 'Feature', 'properties': {'name': 'Mer'},
               'geometry': {'type': 'Polygon', 'coordinates': [box_ring(*BOX, OCEAN_STEP)]}}]},
              open(ocean_proj, 'w', encoding='utf-8'))
    run([ocean_proj, '-proj', 'wgs84', 'init=' + PROJ, '-o', 'format=geojson', OUT_OCEAN])

    # ---- check : the ocean, projected again, gives back the frame within a metre
    back = bounds(run([OUT_OCEAN, '-proj', PROJ, '-info']))
    gap = max(abs(a - b) for a, b in zip(back, BOX))
    if gap > 1:
        raise RuntimeError('ocean round trip off by %.3f m : %s vs %s' % (gap, back, BOX))

    points = sum(len(r) for f in features(OUT_SECTORS)
                 for p in (f['geometry']['coordinates'] if f['geometry']['type'] == 'MultiPolygon'
                           else [f['geometry']['coordinates']]) for r in p)
    print('%s : %d sectors, %d points ; added to the wiki map : %s'
          % (OUT_SECTORS, len(codes), points, ' '.join(sorted(set(codes) - WIKI_CODES))))
    print('%s : 1 feature, round trip within %.4f m' % (OUT_OCEAN, gap))
    print('sectors box %s, frame %s (%s)' % ((round(sx1), round(sy1), round(sx2), round(sy2)), box, PROJ))
finally:
    shutil.rmtree(tmp)
