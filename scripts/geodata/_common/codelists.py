# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Reads one code list of the reference library (MapeXlsm_References.xlsx), whatever sheet holds it.

The code lists are grouped by issuer : one `Codes_*` sheet holds several code spaces, each row names
its own in column D, and the sheet declares in B6 the spaces it holds. A space is therefore found
through that declaration, never by a sheet name.

Twin of mxMapsCodeListsSheet (BuildIndex / ReadSheet) : the two are kept in step.
"""
import io
import os

from openpyxl import load_workbook

COL_META = 2
COL_CODESPACE, COL_CODE, COL_LABEL = 4, 5, 6
COL_PARENT, COL_VALIDFROM, COL_VALIDTO = 7, 8, 9
ROW_SPACES, ROW_FIRSTDATA = 6, 2

# What read() returns, and the header a TSV meant for a code-list sheet must carry
FIELDS = ('code space', 'code', 'label', 'parent code', 'valid from', 'valid to')


def _declared(ws):
    """Returns the spaces a sheet declares in B6, upper case."""
    for i, row in enumerate(ws.iter_rows(min_row=1, max_row=ROW_SPACES, max_col=COL_META,
                                         values_only=True), start=1):
        if i == ROW_SPACES:
            raw = '' if len(row) < COL_META or row[COL_META - 1] is None else str(row[COL_META - 1])
            return [s.strip().upper() for s in raw.split('|') if s.strip()]
    return []


def read(path, space):
    """Returns the rows of one code space : [(code, label, parent, valid_from, valid_to)], in sheet order.

    Raises unless exactly one sheet declares the space, the invariant the add-in enforces.
    """
    space = space.strip().upper()
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        holders = [ws for ws in wb.worksheets
                   if ws.title.startswith('Codes_') and space in _declared(ws)]
        if len(holders) != 1:
            raise SystemExit('%s : %d sheets of %s declare it, exactly one must' % (
                space, len(holders), os.path.basename(path)))
        out = []
        for i, r in enumerate(holders[0].iter_rows(values_only=True), start=1):
            if i < ROW_FIRSTDATA or len(r) < COL_CODE:
                continue

            def cell(col):
                v = r[col - 1] if len(r) >= col else None
                return '' if v is None else str(v).strip()

            if cell(COL_CODESPACE).upper() != space or not cell(COL_CODE):
                continue
            out.append((cell(COL_CODE), cell(COL_LABEL), cell(COL_PARENT),
                        cell(COL_VALIDFROM), cell(COL_VALIDTO)))
        return out
    finally:
        wb.close()


def labels(path, space):
    """Returns code -> label for the codes of one space that carry a label."""
    return {code: label for code, label, _p, _f, _t in read(path, space) if label}


def write_tsv(target, space, rows):
    """Writes a TSV in the shape of a code-list sheet, code space column included : it pastes as is
    into columns D: of the issuer's sheet."""
    with io.open(target, 'w', encoding='utf-8-sig', newline='') as f:
        f.write('\t'.join(FIELDS) + '\r\n')
        for row in rows:
            code, label = row[0], row[1]
            parent = row[2] if len(row) > 2 else ''
            vfrom = row[3] if len(row) > 3 else ''
            vto = row[4] if len(row) > 4 else ''
            f.write('%s\t%s\t%s\t%s\t%s\t%s\r\n' % (space, code, label, parent, vfrom, vto))
    return target
