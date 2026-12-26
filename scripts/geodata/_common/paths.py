# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
# Licensed under the MapeXlsm License 1.0
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Declares the data folders of the preparation chains, and locates them.

The data live outside the repository, under a geodata root : the MAPEXLSM_GEODATA environment variable when
it is set (the folder must exist), otherwise the first folder holding RAW_NAME, or a "_geodata" folder
holding it, walking up from this file. On a disk where no root exists yet, the root is the "_geodata"
folder beside the repository, which fetch.py creates ; the chains then stop on their first missing input.

Inside the root :
  ZIPS_NAME   the downloaded archives
  RAW_NAME    the raw files, one folder per dataset (the *_DIR constants)
  PREP_NAME   one folder per chain, named after the chain's folder in dist/scripts/geodata

These names are a contract. They are declared here and nowhere else in Python ; fetch.py creates them, the
chains read them, and the VBA importer (xdevMapshaper>GeodataRoot) mirrors ENV_VAR and RAW_NAME. A rename is
made in both places.
"""
import os

ENV_VAR = 'MAPEXLSM_GEODATA'
GEODATA_DIRNAME = '_geodata'
ZIPS_NAME = '1. Geodata Zips'
RAW_NAME = '2. Raw geodata sources'
PREP_NAME = '3. Prepared geojsons'

# raw datasets, relative to the raw folder
NE10_DIR = 'Natural Earth_10m'
NE50_DIR = 'Natural Earth_50m'
NE110_DIR = 'Natural Earth_110m'
EGM_DIR = os.path.join('Euro global map_SHP', 'DATA', 'FullEurope')
NUTS_DIR = 'Eurostat_NUTS'
ADMIN_EXPRESS_DIR = 'INSEE_ADECOG_3-2_SHP_WGS84G_FRA-ED2024-02-22'
ISTAT_DIR = 'ISTAT_Limiti01012026_g'

REFERENCES_NAME = 'MapeXlsm_References.xlsx'

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.dirname(HERE)         # dist/scripts/geodata : one folder per chain
REPO = os.path.dirname(os.path.dirname(SCRIPTS))


def _find_geodata():
    env = os.environ.get(ENV_VAR)
    if env:
        if not os.path.isdir(env):
            raise RuntimeError('%s = %s is not a folder' % (ENV_VAR, env))
        return os.path.abspath(env)
    p = HERE
    while True:
        for cand in (p, os.path.join(p, GEODATA_DIRNAME)):
            if os.path.isdir(os.path.join(cand, RAW_NAME)):
                return os.path.abspath(cand)
        parent = os.path.dirname(p)
        if parent == p:
            return os.path.join(os.path.dirname(REPO), GEODATA_DIRNAME)
        p = parent


GEODATA = _find_geodata()
ZIPS = os.path.join(GEODATA, ZIPS_NAME)
RAW = os.path.join(GEODATA, RAW_NAME)
PREP = os.path.join(GEODATA, PREP_NAME)

NE10 = os.path.join(RAW, NE10_DIR)
NE50 = os.path.join(RAW, NE50_DIR)
NE110 = os.path.join(RAW, NE110_DIR)
EGM = os.path.join(RAW, EGM_DIR)
NUTS = os.path.join(RAW, NUTS_DIR)
ADMIN_EXPRESS = os.path.join(RAW, ADMIN_EXPRESS_DIR)
ISTAT = os.path.join(RAW, ISTAT_DIR)


def chain(name):
    """Returns the output folder of a chain, created when missing. The name must be a chain of the repository
    (a folder of dist/scripts/geodata) : a mistyped name raises instead of writing elsewhere."""
    if name.startswith('_') or not os.path.isdir(os.path.join(SCRIPTS, name)):
        raise RuntimeError('no chain %s in %s' % (name, SCRIPTS))
    d = os.path.join(PREP, name)
    os.makedirs(d, exist_ok=True)
    return d


def raw(path):
    """Returns the path of an input file, which must exist."""
    if not os.path.exists(path):
        raise RuntimeError('input file missing : %s' % path)
    return path


def library(name):
    """Returns the path of a library of dist/libraries/ ; raises when it is not there. No other copy is
    looked for : a missing file is reported, never replaced by a stale one found elsewhere."""
    shipped = os.path.join(REPO, 'libraries', name)
    if not os.path.isfile(shipped):
        raise RuntimeError('library missing : %s' % shipped)
    return shipped


def references():
    """Returns the path of the reference library."""
    return library(REFERENCES_NAME)
