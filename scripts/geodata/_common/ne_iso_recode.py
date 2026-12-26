# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
# Licensed under the MapeXlsm License 1.0
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Maps Natural Earth ADM0_A3 to ISO 3166-1 alpha-3 : the recode shared by the world preparations.

Natural Earth codes some units with its own codes (SAH, PSX, SDS...) ; a map source declaring ISO-3166-1-A3 must
carry ISO codes, or those countries match no groups list and fail the code-list control.

Sources of the mapping :
  - ISO_A3 / ADM0_ISO of Natural Earth 5.1.1 (its ISO worldview), read in ne_10m_admin_0_countries.dbf ;
  - project decisions for what that worldview leaves unattributed (ADM0_ISO = -99) : sovereign attachment
    (ESB, WSB -> GBR ; USG -> CUB ; KAS -> IND, de facto control and NE's French worldview), Spratly
    Islands removed, Kosovo kept apart as XKX (user-assigned code, outside ISO 3166).
"""

RECODE = {
    # Natural Earth ISO_A3 : a plain recode
    'SAH': 'ESH', 'PSX': 'PSE', 'SDS': 'SSD', 'ALD': 'ALA',
    # Natural Earth ADM0_ISO : merged into the ISO country
    'CYN': 'CYP', 'SOL': 'SOM', 'KAB': 'KAZ', 'IOA': 'AUS', 'CSI': 'AUS', 'ATC': 'AUS', 'CLP': 'FRA',
    # unattributed by the ISO worldview : project decisions
    'ESB': 'GBR', 'WSB': 'GBR', 'USG': 'CUB', 'KAS': 'IND',
    'KOS': 'XKX',
}
REMOVED = {'PGA'}


def iso3(adm0_a3):
    return RECODE.get(adm0_a3, adm0_a3)
