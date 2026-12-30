# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Builds the sectors and the neighbour-land decor of the five continental map sources : the logic shared by the
chains ne50_afr, ne50_amn, ne50_ams, ne50_asi and ne50_ocn, each of which calls build().

Input  : ne50_wld/ne50_wld_sectors.geojson (chain ne50_wld ; Natural Earth, public domain).
Output : ne50_<code>/ne50_<code>_sectors.geojson : the continent's countries, clipped on a longitude /
         latitude box where a far-off piece would stretch the map (the Prince Edward Islands of South
         Africa, 47 S). It is the GeoJson of the arg row, which then needs no Filter.
         ne50_<code>/ne50_<code>_decor.geojson : every other country, clipped to the box of the sectors plus a
         margin. It feeds the LAND overlay of the arg row.

The decor is clipped in the projected plane : the box of the sectors is measured in the map source's projection,
widened by the margin, the decor clipped on it, then brought back to longitudes and latitudes (the import
projects it again). A longitude / latitude box would let the decor overflow the sectors and shrink the map.

The inverse projection is computed here, not by mapshaper, whose inverse drops every polygon that crosses
the antimeridian. It is the exact ellipsoidal LAEA (Snyder, Map Projections, 1987, p. 188-189) and keeps the
longitudes continuous around the central meridian. mapshaper reads a GeoJSON as longitudes / latitudes only
within -181..181, so the decor is then cut at the antimeridian and the far pieces shifted back by 360.
Clip edges are densified before the inversion, so that the import's projection does not bend them into arcs.
Each decor file is projected forward again and compared with the clip : vertex by vertex for a country left
whole (a gap above MAXGAP metres raises), by area for a country cut at the antimeridian.

The projections below repeat the Epsg / proj4 column of the arg rows (MapeXlsm_SourcesBuild.xlsx) and must
stay identical to it. A country is either a sector or decor, never both ; a piece cut off a sector by its
clip box is dropped, not moved to the decor.

Requires node on the PATH and mapshaper installed by npm (global).
"""
import json, math, os, re, shutil, sys, tempfile
import paths
from mapshaper import run

sys.stdout.reconfigure(encoding='utf-8', errors='replace')
MARGIN = 0.05                   # decor margin around the sectors' box, as a share of its width / height
MARGINS = {'amn': 0.15}         # wider for North America, to show enough of Siberia and Brazil
DENSIFY = 10000.0               # longest segment kept before the inversion, in projected metres
DENSIFY_DEG = 0.1               # longest segment kept along a cut at the antimeridian, in degrees
MAXGAP = 1.0                    # round-trip tolerance, in projected metres
AREATOL = 1e-3              # relative area tolerance of a country cut at the antimeridian

# WGS84 : mapshaper's ellipsoid for a +proj=laea that names none (the import's -info says +ellps=WGS84)
A = 6378137.0
E2 = 0.00669437999014

# code : (sector filter, projection, sector clip box lon_min,lat_min,lon_max,lat_max or None)
CONTINENTS = {
    'afr': ("REGION_UN === 'Africa' && SUBREGION !== 'Seven seas (open ocean)'",
            '+proj=laea +lat_0=5 +lon_0=20', '-30,-40,70,40'),
    'amn': ("REGION_UN === 'Americas' && (SUBREGION === 'Northern America' || SUBREGION === 'Central America' || SUBREGION === 'Caribbean')",
            '+proj=laea +lat_0=40 +lon_0=-100', None),
    'ams': ("SUBREGION === 'South America'",
            '+proj=laea +lat_0=-20 +lon_0=-60', None),
    'asi': ("REGION_UN === 'Asia'",
            '+proj=laea +lat_0=30 +lon_0=90', None),
    'ocn': ("REGION_UN === 'Oceania'",
            '+proj=laea +lat_0=-15 +lon_0=170', None),
}



def proj_param(proj, key):
    m = re.search(r'\+%s=([-\d.]+)' % key, proj)
    if not m:
        raise ValueError('no +%s in %s' % (key, proj))
    return float(m.group(1))


def laea_inverse(proj):
    """Returns f(x, y) -> (lon, lat) in degrees, lon continuous around lon_0 (no wrap into -180..180)."""
    if '+proj=laea' not in proj or '+x_0' in proj or '+y_0' in proj or '+ellps' in proj or '+datum' in proj:
        raise ValueError('only a plain WGS84 +proj=laea with lat_0 / lon_0 is handled : ' + proj)
    lat0, lon0 = math.radians(proj_param(proj, 'lat_0')), proj_param(proj, 'lon_0')
    e = math.sqrt(E2)

    def q(phi):
        s = math.sin(phi)
        return (1 - E2) * (s / (1 - E2 * s * s) - math.log((1 - e * s) / (1 + e * s)) / (2 * e))

    qp = q(math.pi / 2)
    rq = A * math.sqrt(qp / 2)
    beta1 = math.asin(q(lat0) / qp)
    m1 = math.cos(lat0) / math.sqrt(1 - E2 * math.sin(lat0) ** 2)
    d = A * m1 / (rq * math.cos(beta1))
    # authalic -> geodetic latitude, series in e^2
    c2 = E2 / 3 + 31 * E2 ** 2 / 180 + 517 * E2 ** 3 / 5040
    c4 = 23 * E2 ** 2 / 360 + 251 * E2 ** 3 / 3780
    c6 = 761 * E2 ** 3 / 45360

    def f(x, y):
        rho = math.hypot(x / d, d * y)
        if rho < 1e-9:
            return lon0, math.degrees(lat0)
        ce = 2 * math.asin(min(1.0, rho / (2 * rq)))
        sin_ce, cos_ce = math.sin(ce), math.cos(ce)
        beta = math.asin(cos_ce * math.sin(beta1) + d * y * sin_ce * math.cos(beta1) / rho)
        lat = beta + c2 * math.sin(2 * beta) + c4 * math.sin(4 * beta) + c6 * math.sin(6 * beta)
        lam = math.atan2(x * sin_ce, d * rho * math.cos(beta1) * cos_ce - d * d * y * math.sin(beta1) * sin_ce)
        return lon0 + math.degrees(lam), math.degrees(lat)

    return f


def densify_ring(ring):
    out = []
    for (x1, y1), (x2, y2) in zip(ring, ring[1:]):
        n = max(1, int(math.ceil(math.hypot(x2 - x1, y2 - y1) / DENSIFY)))
        out.extend((x1 + (x2 - x1) * k / n, y1 + (y2 - y1) * k / n) for k in range(n))
    out.append(tuple(ring[-1][:2]))
    return out


def polygons(geom):
    return geom['coordinates'] if geom['type'] == 'MultiPolygon' else [geom['coordinates']]


def unproject(projected, inverse):
    """Densifies every ring of a projected GeoJSON, inverts it ; returns (lon/lat GeoJSON, densified GeoJSON)."""
    dense = json.loads(json.dumps(projected))
    for feat in dense['features']:
        geom = feat['geometry']
        if geom['type'] not in ('Polygon', 'MultiPolygon'):
            raise ValueError('unexpected geometry %s for %s' % (geom['type'], feat['properties'].get('mx_iso3')))
        rings = [[densify_ring(r) for r in p] for p in polygons(geom)]
        geom['coordinates'] = rings if geom['type'] == 'MultiPolygon' else rings[0]
    back = json.loads(json.dumps(dense))
    for feat in back['features']:
        geom = feat['geometry']
        rings = [[unwrapped_ring([inverse(x, y) for x, y in r], feat) for r in p] for p in polygons(geom)]
        geom['coordinates'] = rings if geom['type'] == 'MultiPolygon' else rings[0]
    return back, dense


def unwrapped_ring(points, feat):
    """Makes the longitudes of a ring continuous along the ring : the inverse is continuous around the central
    meridian only, and a ring crossing the opposite meridian would jump by 360 there. A ring that does not
    close after unwrapping winds around a pole, which is not handled and raises."""
    out = [list(points[0])]
    for lon, lat in points[1:]:
        prev = out[-1][0]
        lon += 360 * round((prev - lon) / 360)
        out.append([lon, lat])
    if abs(out[-1][0] - out[0][0]) > 1e-6:
        raise RuntimeError('%s : a ring winds around a pole' % feat['properties'].get('mx_iso3'))
    return out


def ring_gap(ra, rb):
    """Returns the largest vertex gap between two closed rings, whatever vertex mapshaper starts them on."""
    ra, rb = ra[:-1], [tuple(p[:2]) for p in rb[:-1]]
    if len(ra) != len(rb):
        return float('inf')
    x0, y0 = ra[0]
    start = min(range(len(rb)), key=lambda k: math.hypot(rb[k][0] - x0, rb[k][1] - y0))
    rb = rb[start:] + rb[:start]
    return max(math.hypot(xa - xb, ya - yb) for (xa, ya), (xb, yb) in zip(ra, rb))


def cut_at_antimeridian(back, tmp, code):
    """Cuts the continuous-longitude decor into pieces within -180..180, shifted back by 360 where needed.
    mapshaper reads a GeoJSON as longitudes / latitudes only when its bounds stay within -181..181. Returns
    the features, a cut country split into several : the import tags every decor feature with the same id,
    so they need no merging."""
    cont = os.path.join(tmp, 'continuous_%s.geojson' % code)
    with open(cont, 'w', encoding='utf-8') as fh:
        json.dump(back, fh, ensure_ascii=False)
    features = []
    for k, (box, shift) in enumerate((('-180,-90,180,90', 0), ('180,-90,540,90', -360), ('-540,-90,-180,90', 360))):
        piece = os.path.join(tmp, 'piece_%s_%d.geojson' % (code, k))
        run([cont, '-clip', 'bbox=' + box] + (['-affine', 'shift=%d,0' % shift] if shift else []) +
            ['-o', 'format=geojson', piece])
        data = json.load(open(piece, encoding='utf-8'))
        if data.get('type') == 'FeatureCollection':
            features += [f for f in data['features'] if f.get('geometry')]
        elif data.get('geometries'):            # an empty clip comes out as an empty GeometryCollection
            raise RuntimeError('%s : unexpected mapshaper output %s' % (piece, data.get('type')))
    # a cut edge runs along the 180 meridian with its two ends only, yet is a curve in the projection
    for feat in features:
        geom = feat['geometry']
        rings = [[densify_lonlat_ring(r) for r in p] for p in polygons(geom)]
        geom['coordinates'] = rings if geom['type'] == 'MultiPolygon' else rings[0]
    return {'type': 'FeatureCollection', 'features': features}


def densify_lonlat_ring(ring):
    """Densifies only the segments lying on the antimeridian ; every other vertex is left as inverted."""
    out = []
    for (x1, y1), (x2, y2) in zip([p[:2] for p in ring], [p[:2] for p in ring[1:]]):
        on_cut = abs(abs(x1) - 180) < 1e-9 and abs(abs(x2) - 180) < 1e-9
        n = max(1, int(math.ceil(abs(y2 - y1) / DENSIFY_DEG))) if on_cut else 1
        out.extend([x1 + (x2 - x1) * k / n, y1 + (y2 - y1) * k / n] for k in range(n))
    out.append(list(ring[-1][:2]))
    return out


def shoelace(ring):
    return 0.5 * sum(x1 * y2 - x2 * y1 for (x1, y1), (x2, y2) in zip([p[:2] for p in ring], [p[:2] for p in ring[1:]]))


def check_round_trip(out, dense, proj, tmp):
    """Projects the decor forward with mapshaper and compares it with the densified clip : vertex by vertex
    for a country left whole, by area for a country cut at the antimeridian (the cut adds vertices).
    mapshaper may start a ring on another vertex and reorder a feature's polygons, so each ring is matched
    with its closest counterpart among the country's rings."""
    def forward(name, extra):
        path = os.path.join(tmp, name)
        run([out, '-proj', proj] + extra + ['-o', 'format=geojson', path])
        rings = {}
        for f in json.load(open(path, encoding='utf-8'))['features']:
            rings.setdefault(f['properties']['mx_iso3'], []).extend(r for p in polygons(f['geometry']) for r in p)
        return rings
    got = forward('roundtrip.geojson', [])
    worst, cut = 0.0, []
    for feat in dense['features']:
        code = feat['properties']['mx_iso3']
        rings_a = [r for p in polygons(feat['geometry']) for r in p]
        rings_b = got.get(code, [])
        if sorted(map(len, rings_a)) == sorted(map(len, rings_b)):
            for ra in rings_a:
                worst = max(worst, min(ring_gap(ra, rb) for rb in rings_b))
        else:
            # outer rings and holes wind in opposite senses : the signed sum is the net area
            area_a = abs(sum(shoelace(r) for r in rings_a))
            area_b = abs(sum(shoelace(r) for r in rings_b))
            if abs(area_b - area_a) > AREATOL * area_a:
                raise RuntimeError('%s : %s area off after the cut (%.0f -> %.0f km2)'
                                   % (out, code, area_a / 1e6, area_b / 1e6))
            cut.append(code)
    if worst > MAXGAP:
        raise RuntimeError('%s : round trip off by %.3f m (tolerance %.1f m)' % (out, worst, MAXGAP))
    return worst, cut


def build(code):
    """Writes the sectors and the decor of one continent into its chain folder ne50_<code>."""
    sector_filter, proj, clip = CONTINENTS[code]
    src = paths.raw(os.path.join(paths.chain('ne50_wld'), 'ne50_wld_sectors.geojson'))
    folder = paths.chain('ne50_' + code)
    tmp = tempfile.mkdtemp(prefix='mx_prep_')
    try:
        _build(code, sector_filter, proj, clip, src, folder, tmp)
    finally:
        shutil.rmtree(tmp)


def _build(code, sector_filter, proj, clip, src, folder, tmp):
    sectors = os.path.join(folder, 'ne50_%s_sectors.geojson' % code)
    out = os.path.join(folder, 'ne50_%s_decor.geojson' % code)
    margin = MARGINS.get(code, MARGIN)

    # the sectors, clipped where asked
    run([src, '-filter', sector_filter] + (['-clip', 'bbox=' + clip] if clip else []) +
        ['-o', 'format=geojson', sectors])

    # the sectors' box, in the map source's projection
    info = run([sectors, '-proj', proj, '-info'])
    x1, y1, x2, y2 = map(float, re.search(r'Bounds:\s+([-\d.e]+),([-\d.e]+),([-\d.e]+),([-\d.e]+)', info).groups())
    dx, dy = (x2 - x1) * margin, (y2 - y1) * margin
    box = '%.0f,%.0f,%.0f,%.0f' % (x1 - dx, y1 - dy, x2 + dx, y2 + dy)

    # the decor : every other country, projected and clipped on that box by mapshaper, then brought back to
    # longitudes / latitudes here (see the module docstring)
    clipped = os.path.join(tmp, 'clipped_%s.geojson' % code)
    run([src, '-filter', '!(%s)' % sector_filter, '-proj', proj, '-clip', 'bbox=' + box,
         '-o', 'format=geojson', clipped])
    back, dense = unproject(json.load(open(clipped, encoding='utf-8')), laea_inverse(proj))
    with open(out, 'w', encoding='utf-8') as fh:
        json.dump(cut_at_antimeridian(back, tmp, code), fh, ensure_ascii=False)
    gap, cut = check_round_trip(out, dense, proj, tmp)

    n = len(json.load(open(sectors, encoding='utf-8'))['features'])
    names = sorted(f['properties']['mx_iso3'] for f in back['features'])
    print('%s : %d sectors ; %s : %d decor countries (margin %d %%, round trip %.3f m%s) - %s'
          % (sectors, n, out, len(names), margin * 100, gap,
             ', cut at 180 : ' + ' '.join(cut) if cut else '', ' '.join(names)))
