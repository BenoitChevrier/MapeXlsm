# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Chain ne10_wld : the world's countries and their subdivisions, map source S_NE10_A0A1_WLD_EQC, the country level
coded in ISO 3166-1 alpha-3 (ne_iso_recode.py).

Input  : Natural Earth_10m/ne_10m_admin_1_states_provinces.shp (Natural Earth 5.1.1, public domain).
Output : ne10_wld_sectors.geojson ; the intermediate files live in a temporary folder.

Level 1 (countries, ISO-3166-1-A3) : each Natural Earth country is dissolved from its own subdivisions, then
the countries sharing an ISO code are grouped into one multi-polygon. A unit that ISO does not code thus
becomes one more part of its ISO country and is never dissolved into it.
Level 2 (subdivisions, MX-NE-ISO-3166-2, a house space) : the iso_3166_2 field of Natural Earth as it is,
placeholders included (XX-X01~, -99-X02~), prefixed with the recoded country ; subdivisions are dissolved on
that mx_id.

CodeSpaces of the arg row : 1=ISO-3166-1-A3|2=MX-NE-ISO-3166-2. Both levels come from the same layer ; the
script fails if an mx_id is duplicated or a subdivision has no country.
Requires node on the PATH and mapshaper installed by npm (global).
"""
import atexit, io, json, os, shutil, sys, tempfile, collections
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '_common'))
import paths
from mapshaper import run
from ne_iso_recode import iso3, REMOVED

sys.stdout.reconfigure(encoding='utf-8', errors='replace')
SHP = paths.raw(os.path.join(paths.NE10, 'ne_10m_admin_1_states_provinces.shp'))
WORK = tempfile.mkdtemp(prefix='mx_prep_')
atexit.register(shutil.rmtree, WORK, True)      # removed on success and on every exit
TMP = os.path.join(WORK, 'ne10_admin1_iso_tmp.geojson')
PROV = os.path.join(WORK, 'ne10_admin1_prov_iso.geojson')
PAYS = os.path.join(WORK, 'ne10_admin1_pays_iso.geojson')
OUT = os.path.join(paths.chain('ne10_wld'), 'ne10_wld_sectors.geojson')
SEP = '_'



def polygons(geom):
    if geom['type'] == 'Polygon':
        return [geom['coordinates']]
    if geom['type'] == 'MultiPolygon':
        return list(geom['coordinates'])
    raise ValueError('unexpected geometry ' + geom['type'])


# ---- the layer as GeoJSON, the removed units dropped, the recoded ids added
run(['-i', SHP, '-o', 'format=geojson', TMP])
g = json.load(io.open(TMP, encoding='utf-8'))
feats = [f for f in g['features'] if f.get('geometry') and f['properties']['adm0_a3'] not in REMOVED]
for f in feats:
    p = f['properties']
    p['mx_a3'] = iso3(p['adm0_a3'])
    p['mx_id'] = p['mx_a3'] + SEP + p['iso_3166_2']
io.open(TMP, 'w', encoding='utf-8').write(json.dumps({'type': 'FeatureCollection', 'features': feats}, ensure_ascii=False))

# ---- subdivisions dissolved on the recoded id ; countries dissolved on the Natural Earth code
run(['-i', TMP, '-dissolve', 'mx_id', 'copy-fields=mx_a3,iso_3166_2,name,name_en,admin', '-o', 'format=geojson', PROV])
run(['-i', TMP, '-dissolve', 'adm0_a3', 'copy-fields=adm0_a3,mx_a3,admin', '-o', 'format=geojson', PAYS])

prov = [x for x in json.load(io.open(PROV, encoding='utf-8'))['features'] if x.get('geometry')]
pays = [x for x in json.load(io.open(PAYS, encoding='utf-8'))['features'] if x.get('geometry')]

# ---- countries : the parts sharing an ISO code grouped, the host's name kept
groups = collections.OrderedDict()
for f in pays:
    groups.setdefault(f['properties']['mx_a3'], []).append(f)
out, attached = [], {}
for code, fs in groups.items():
    host = next((f for f in fs if f['properties']['adm0_a3'] == code), fs[0])
    parts = [poly for f in fs for poly in polygons(f['geometry'])]
    geom = {'type': 'Polygon', 'coordinates': parts[0]} if len(parts) == 1 else {'type': 'MultiPolygon', 'coordinates': parts}
    out.append({'type': 'Feature', 'geometry': geom, 'properties': {
        'mx_id': code, 'level': 0, 'name': host['properties'].get('admin'), 'name_en': host['properties'].get('admin')}})
    if len(fs) > 1:
        attached[code] = [f['properties']['adm0_a3'] for f in fs]
for f in prov:
    p = f['properties']
    out.append({'type': 'Feature', 'geometry': f['geometry'], 'properties': {
        'mx_id': p['mx_a3'] + SEP + p['iso_3166_2'], 'level': 1,
        'name': p.get('name'), 'name_en': p.get('name_en') or p.get('name')}})

ids = [f['properties']['mx_id'] for f in out]
dup = [k for k, v in collections.Counter(ids).items() if v > 1]
if dup:
    print('FAILED : duplicated mx_id ->', dup[:10]); sys.exit(1)
l0 = {f['properties']['mx_id'] for f in out if f['properties']['level'] == 0}
orph = sorted({f['properties']['mx_id'].split(SEP)[0] for f in out if f['properties']['level'] == 1} - l0)
if orph:
    print('FAILED : subdivision(s) without a country ->', orph[:10]); sys.exit(1)

io.open(OUT, 'w', encoding='utf-8').write(json.dumps({'type': 'FeatureCollection', 'features': out}, ensure_ascii=False))
print('%s : %d features, %.1f MB' % (OUT, len(out), os.path.getsize(OUT) / 1048576))
print('   level 1 (countries)      : %d' % len(l0))
print('   level 2 (subdivisions)   : %d' % (len(out) - len(l0)))
print('   units attached to a host country :', attached)
print('   NE codes gone from level 1 :', sorted(x for x in ('SAH', 'PSX', 'SDS', 'ALD', 'CYN', 'SOL', 'KAB', 'IOA', 'CSI', 'ATC', 'CLP', 'ESB', 'WSB', 'USG', 'KAS', 'KOS', 'PGA') if x in l0) or 'all')
