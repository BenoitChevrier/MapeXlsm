# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Chain ne50_amn : the sectors and the neighbour-land decor of North and Central America,
map source S_NE50_A0_AMN_LAEA.

Input  : ne50_wld/ne50_wld_sectors.geojson (chain ne50_wld, to run first).
Output : ne50_amn_sectors.geojson (GeoJson of the arg row), ne50_amn_decor.geojson (its LAND overlay).
The logic is shared by the five continents : _common/ne50_continents.py.
"""
import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '_common'))
import ne50_continents

ne50_continents.build('amn')
