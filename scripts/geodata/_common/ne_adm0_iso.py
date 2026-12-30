# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Codes the Natural Earth admin-0 countries in ISO 3166-1 alpha-3 (field mx_iso3) : the step shared by the
chains ne110_wld (the world map sources) and ne50_wld (the input of the continents and Europe).

Multi-part, never dissolved : a unit that ISO does not code (Northern Cyprus, Somaliland) is attached to its
ISO country as one more part of that country's multi-polygon. The Natural Earth geometry is untouched, both
outlines stay drawn ; the sector takes the host's code and names, so that it receives the host's data and
passes the code-list control. The mapping lives in ne_iso_recode.py.
"""
import io, json, sys, collections
from ne_iso_recode import iso3, REMOVED

sys.stdout.reconfigure(encoding='utf-8', errors='replace')


def polygons(geom):
    if geom['type'] == 'Polygon':
        return [geom['coordinates']]
    if geom['type'] == 'MultiPolygon':
        return list(geom['coordinates'])
    raise ValueError('unexpected geometry ' + geom['type'])


def recode(src, out_path):
    """Reads a Natural Earth admin-0 GeoJSON, writes it coded in ISO 3166-1 alpha-3."""
    g = json.load(io.open(src, encoding='utf-8'))
    groups = collections.OrderedDict()
    for f in g['features']:
        p = f['properties']
        if p['ADM0_A3'] in REMOVED or not f.get('geometry'):
            continue
        groups.setdefault(iso3(p['ADM0_A3']), []).append(f)

    out, attached = [], {}
    for code, feats in groups.items():
        host = next((f for f in feats if f['properties']['ADM0_A3'] == code), feats[0])
        props = dict(host['properties'])
        props['mx_iso3'] = code
        parts = [poly for f in feats for poly in polygons(f['geometry'])]
        geom = {'type': 'Polygon', 'coordinates': parts[0]} if len(parts) == 1 else {'type': 'MultiPolygon', 'coordinates': parts}
        out.append({'type': 'Feature', 'geometry': geom, 'properties': props})
        if len(feats) > 1:
            attached[code] = [f['properties']['ADM0_A3'] for f in feats]

    io.open(out_path, 'w', encoding='utf-8').write(json.dumps({'type': 'FeatureCollection', 'features': out}, ensure_ascii=False))
    ids = [f['properties']['mx_iso3'] for f in out]
    assert len(ids) == len(set(ids))
    print('%s : %d sectors (source : %d features)' % (out_path, len(out), len(g['features'])))
    print('units attached to a host country :', attached)
    print('recoded :', sorted((f['properties']['ADM0_A3'], f['properties']['mx_iso3']) for f in out if f['properties']['ADM0_A3'] != f['properties']['mx_iso3']))
    print('names :', [(c, next(f['properties']['NAME_FR'] for f in out if f['properties']['mx_iso3'] == c)) for c in attached])
