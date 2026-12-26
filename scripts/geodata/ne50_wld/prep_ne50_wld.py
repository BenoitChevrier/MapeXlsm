# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
# Licensed under the MapeXlsm License 1.0
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Chain ne50_wld : the Natural Earth 1:50m countries coded in ISO 3166-1 alpha-3. It has no map source of its
own : it feeds the chains ne50_afr, ne50_amn, ne50_ams, ne50_asi, ne50_ocn and ne50_eur.

Input  : Natural Earth_50m/ne_50m_admin_0_countries.shp (Natural Earth 5.1.1, public domain), converted to
         GeoJSON by mapshaper with no option.
Output : ne50_wld_sectors.geojson (IdField mx_iso3).
Requires node on the PATH and mapshaper installed by npm (global).
"""
import os, shutil, sys, tempfile
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '_common'))
import paths
import mapshaper
import ne_adm0_iso

tmp = tempfile.mkdtemp(prefix='mx_prep_')
try:
    converted = os.path.join(tmp, 'ne_50m_admin_0_countries.geojson')
    mapshaper.run(['-i', paths.raw(os.path.join(paths.NE50, 'ne_50m_admin_0_countries.shp')),
                   '-o', 'format=geojson', converted])
    ne_adm0_iso.recode(converted, os.path.join(paths.chain('ne50_wld'), 'ne50_wld_sectors.geojson'))
finally:
    shutil.rmtree(tmp)
