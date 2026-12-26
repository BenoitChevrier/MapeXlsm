# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
# Licensed under the MapeXlsm License 1.0
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Chain ne110_wld : the Natural Earth 1:110m countries coded in ISO 3166-1 alpha-3.

Input  : Natural Earth_110m/ne_110m_admin_0_countries.geojson (Natural Earth 5.1.1, public domain).
Output : ne110_wld_sectors.geojson, read by the ten world map sources S_NE110_A0_WLD_* (IdField mx_iso3).
"""
import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '_common'))
import paths
import ne_adm0_iso

ne_adm0_iso.recode(paths.raw(os.path.join(paths.NE110, 'ne_110m_admin_0_countries.geojson')),
                   os.path.join(paths.chain('ne110_wld'), 'ne110_wld_sectors.geojson'))
