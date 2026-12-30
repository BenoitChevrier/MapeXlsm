# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Runs the preparation chains in the order of their dependencies.

Usage :
  python run_all.py                  every chain
  python run_all.py egm26_fra ...    the chains named, each preceded by the chains it reads

DEPENDS declares, for each chain, the chains whose outputs it reads ; RAW_INPUTS, the raw folders it reads
directly (lineage.py builds LINEAGE.md from both). Every chain folder of this directory must be declared in
both, and every declared chain must have its folder : a chain added without its declarations raises instead
of running out of order. Each chain runs as its own process ; the first failure stops the run.
"""
import os
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, '_common'))
import paths

DEPENDS = {
    'ne110_wld': [],
    'ne50_wld': [],
    'ne50_afr': ['ne50_wld'],
    'ne50_amn': ['ne50_wld'],
    'ne50_ams': ['ne50_wld'],
    'ne50_asi': ['ne50_wld'],
    'ne50_ocn': ['ne50_wld'],
    'ne50_eur': ['ne50_wld'],
    'ne10_wld': [],
    'ne10_deu': [],
    'egm26_eur': [],
    'egm26_fra': ['egm26_eur'],
    'egm26_aut': [],
    'egm26_che': [],
    'istat26_ita': [],
}

RAW_INPUTS = {
    'ne110_wld': [paths.NE110_DIR],
    'ne50_wld': [paths.NE50_DIR],
    'ne50_afr': [],
    'ne50_amn': [],
    'ne50_ams': [],
    'ne50_asi': [],
    'ne50_ocn': [],
    'ne50_eur': [],
    'ne10_wld': [paths.NE10_DIR],
    'ne10_deu': [paths.NE10_DIR],
    'egm26_eur': [paths.EGM_DIR.replace('\\', '/').split('/')[0], paths.NUTS_DIR],
    'egm26_fra': [paths.NE10_DIR],
    'egm26_aut': [paths.EGM_DIR.replace('\\', '/').split('/')[0]],
    'egm26_che': [paths.EGM_DIR.replace('\\', '/').split('/')[0]],
    'istat26_ita': [paths.ISTAT_DIR, paths.NE10_DIR],
}


def check_declared():
    """Raises when the chain folders and DEPENDS disagree."""
    folders = {d for d in os.listdir(HERE)
               if os.path.isdir(os.path.join(HERE, d)) and not d.startswith(('_', '.'))}
    undeclared = sorted(folders - set(DEPENDS))
    missing = sorted(set(DEPENDS) - folders)
    unknown = sorted({dep for deps in DEPENDS.values() for dep in deps} - set(DEPENDS))
    if set(RAW_INPUTS) != set(DEPENDS):
        raise SystemExit('RAW_INPUTS and DEPENDS do not declare the same chains')
    if undeclared or missing or unknown:
        raise SystemExit('DEPENDS out of date - undeclared chains %s, declared without a folder %s, '
                         'unknown dependencies %s' % (undeclared, missing, unknown))


def order(targets):
    """Returns the targets and their dependencies, each dependency before the chains that read it."""
    done, out = set(), []

    def visit(chain, path):
        if chain in path:
            raise SystemExit('dependency cycle : %s' % ' -> '.join(path + [chain]))
        if chain in done:
            return
        for dep in DEPENDS[chain]:
            visit(dep, path + [chain])
        done.add(chain)
        out.append(chain)

    for chain in targets:
        if chain not in DEPENDS:
            raise SystemExit('unknown chain %s : %s' % (chain, ', '.join(sorted(DEPENDS))))
        visit(chain, [])
    return out


def main():
    check_declared()
    chains = order(sys.argv[1:] or list(DEPENDS))
    t0 = time.time()
    for chain in chains:
        script = os.path.join(HERE, chain, 'prep_%s.py' % chain)
        if not os.path.isfile(script):
            raise SystemExit('chain %s has no script %s' % (chain, script))
        t = time.time()
        print('=== %s' % chain, flush=True)
        r = subprocess.run([sys.executable, '-X', 'utf8', script])
        if r.returncode != 0:
            raise SystemExit('chain %s failed (exit %d) : the run stops' % (chain, r.returncode))
        print('=== %s done in %.0f s' % (chain, time.time() - t), flush=True)
    print('%d chains done in %.0f s' % (len(chains), time.time() - t0))


if __name__ == '__main__':
    main()
