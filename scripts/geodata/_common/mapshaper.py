# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Runs mapshaper : the only way the chains call it.

mapshaper is run by node itself, never through the npm .cmd wrapper : cmd.exe would split the filter
expressions on their spaces, quotes and operators. Its version is checked once against VERSION : another
version may simplify or clip differently, and the outputs would no longer be reproduced byte for byte.
The VBA import checks the same version : xdevImportSVG.csMAPSHAPER_VERSION is its twin.
The mapshaper script is the MAPSHAPER_JS environment variable when it is set, otherwise the global npm
install (npm install -g mapshaper@VERSION).
"""
import os
import shutil
import subprocess

VERSION = '0.7.51'
JS_VAR = 'MAPSHAPER_JS'

_checked = False


def command():
    """Returns the command that starts mapshaper : node and the mapshaper script."""
    node = shutil.which('node')
    if not node:
        raise RuntimeError('node is not on the PATH')
    js = os.environ.get(JS_VAR) or os.path.join(os.environ.get('APPDATA', ''), 'npm', 'node_modules',
                                                'mapshaper', 'bin', 'mapshaper')
    if not os.path.isfile(js):
        raise RuntimeError('mapshaper not found at %s : npm install -g mapshaper@%s, or set %s'
                           % (js, VERSION, JS_VAR))
    return [node, js]


def version():
    """Returns the version of the installed mapshaper."""
    r = subprocess.run(command() + ['-v'], capture_output=True, text=True, encoding='utf-8', errors='replace')
    return (r.stdout or r.stderr).strip()


def run(args):
    """Runs mapshaper with args. Raises on failure ; returns stdout and stderr together, since -info writes
    to stderr."""
    global _checked
    if not _checked:
        found = version()
        if found != VERSION:
            raise RuntimeError('mapshaper %s found, %s expected : the outputs would not be reproduced'
                               % (found, VERSION))
        _checked = True
    r = subprocess.run(command() + list(args), capture_output=True, text=True, encoding='utf-8', errors='replace')
    if r.returncode != 0:
        raise RuntimeError('mapshaper failed : %s\n%s' % (' '.join(args), r.stderr))
    return r.stdout + r.stderr
