# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Chain egm26_che : builds the map source S_EGM26_KT_CHE_LAEA, the Swiss cantons, out of EuroGlobalMap 2026.

Input  : Euro global map_SHP/DATA/FullEurope (PolbndA, NUTS3 ; EuroGeographics Open Data Licence),
         MapeXlsm_References.xlsx (code lengths, labels).
Output : egm26_che_sectors.geojson, egm26_che_apercu.svg, egm26_che.lineage.txt.
The logic is shared with the other level-1 map source : _common/egm26_level1.py.
"""
import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '_common'))
import egm26_level1

egm26_level1.run('CH')
