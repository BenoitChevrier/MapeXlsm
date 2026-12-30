# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Audit of the translation debt of the map content (the interface is out of scope).

Twin of check_i18n_keys.py, which covers the interface keys (Localized_Strings). This script
covers sector labels, group labels, list titles and map metadata, plus the territory names of
the code lists. It reads only, and writes an xlsx report into _archives_dev/_lint_reports/.

It also checks that every language met has a name in mxMapsLocalizer>GetLanguageLabel
("Language names" tab): an unknown code is displayed as is, without any error.

Two debts
  Territory names live in the code lists, not in the map matrices, so a gap has a different
  fix depending on its nature:
    territory name                        the issuer's code list, once for all maps
    group label, list title, metadata,
    short-label override                  the matrix of the map or list, once per map
  The report keeps these two debts apart; that separation is its purpose.

It flags mechanical defects only (empty native column, text identical to the native text or to
the code, end punctuation, case) and leaves translation quality to a human.

Inputs, all read by header or by codename, never by position or sheet name
  PRODUCT library     map sheets (metadata B:C + sectors), group lists (metadata A:B + table
                      from column D), MapT/GrpT matrices (Map Item Key / Text Type / Source
                      Language / one column per LCID); default dist/libraries/MapeXlsm_Sources.xlsx
  CODESPACES library  the Maps_CodeSpaces registry and the Codes_* sheets;
                      default dist/libraries/MapeXlsm_References.xlsx
  Codenames are not in xl/workbook.xml: they live in <sheetPr> of each sheet part, where this
  script reads them to resolve "Map tranlation sheet" (sic: the typo is in the data), as the
  VBA does.

Usage
    .venv-mx\\Scripts\\python.exe dist\\scripts\\dev\\audit_i18n_content.py
    .venv-mx\\Scripts\\python.exe dist\\scripts\\dev\\audit_i18n_content.py --sources X.xlsx --spaces Y.xlsx [--out DIR]
"""

import argparse
import datetime
import io
import os
import re
import sys
import zipfile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))
DEFAULT_SOURCES = os.path.join(ROOT, 'dist', 'libraries', 'MapeXlsm_Sources.xlsx')
DEFAULT_SPACES = os.path.join(ROOT, 'dist', 'libraries', 'MapeXlsm_References.xlsx')
DEFAULT_OUT = os.path.join(ROOT, '_archives_dev', '_lint_reports')

# Headers of a MapT / GrpT matrix
HDR_KEYS = ('Map Item Key', 'Group Key')
HDR_TYPE = 'Text Type'
HDR_NATIVE = 'Source Language'

# Text types of a matrix
T_LONG = 'LongLabel'
T_LEVEL = 'LevelLabel'          # obsolete: any row left with this type is flagged for purging
T_META = 'MetadataText'
T_GLONG = 'LongGroupLabel'
T_GSHORT = 'ShortGroupLabel'

# Metadata that is not translated: a licence code or a projection name is a designation, not
# prose, and comparing it with the native text only produces noise
META_NOT_TRANSLATED = ('LICENCE', 'PROJECTIONTYPE', 'ATTRIBUTION', 'SOURCE')

# Derived columns, never translated: British English (2057) follows 1033 by the
# spelling rules of CONVENTIONS_REDACTION.md, section 4. Mechanical flags would repeat those of
# 1033, so the audit only checks that the derived column follows its source, cell by cell
DERIVED = {'2057': '1033'}

MAX_ROWS = 60000                # cap per tab, so that the report stays openable

# ════════════════════════════════════════════════════════════════════════════════════════
# Translation scope: a cartographic decision, not a technical rule
# ════════════════════════════════════════════════════════════════════════════════════════
# Without it, the debt is dominated by the names of French municipalities, which nobody translates.
#
#   True  = translation expected: gaps are a debt
#   False = out of scope: the endonym stands, gaps are not counted
#   None  = to be decided: the report lists the item at its top until a decision is made
#
# Some regions have official exonyms (Genève / Genf / Ginevra, Toscana / Toscane), others
# have none.
SPACE_POLICY = {
    'ISO-3166-1-A3':   True,    # country names: exonyms in every language
    'EU-NUTS-2024-L0': True,    # countries too
    'FR-INSEE-COG':    False,   # French municipalities (Insee codes): no exonyms
    'FR-INSEE-DEP':    False,   # French departments: same
    'FR-INSEE-REG':    False,   # French regions: same
    # False forbids nothing: a cell filled by hand ("Genève / Genf") works, since the
    # localizer reads the column when it is filled and falls back on the native text when it
    # is empty. False only says that a gap is not a debt: most of these units have a single
    # official name. Where an exonym exists the issuer gives it concatenated, but a slash is
    # not a reliable separator (Natural Earth aggregations such as "Bogota / Cundinamarca",
    # NUTS-L3 names such as "Wiener Umland/Nordteil"), so labels are never split mechanically
    'CH-BFS-KT':       False,
    'AT-STATAT-BL':    False,
    'EU-NUTS-2024-L1': False,
    'EU-NUTS-2024-L2': False,
    'EU-NUTS-2024-L3': False,
    'ISO-3166-2':      False,
    'IT-ISTAT-COM':    False,   # Italian toponyms : the official bilingual forms only, in Codes_Istat
    'IT-ISTAT-UTS':    False,
    'IT-ISTAT-REG':    False,
    'IT-ISTAT-RIP':    True,    # the geographical areas are common nouns : translated
}
SPACE_DEFAULT = None            # an unknown code space is to be decided, never presumed

# Group lists only. A map needs no per-object flag: each sector has a level and each level a
# declared code space, so SPACE_POLICY decides sector by sector, even in a map that mixes
# in-scope countries with out-of-scope subdivisions. A group has no code space, hence this table.
# The metadata of a map (label, description, licence) is prose read in the wizard and the
# title block: it is always in scope.
# Indexed by codename, not by visible name: a sheet rename must not silently disable the table.
OBJECT_POLICY = {
    'Grps0001': True,    # World_Int-orgs: an international organisation is translated
    'Grps0003': True,    # World_Continents(UN-M49)
    'Grps0004': True,    # World_Subregions(UN-M49)
    'Grps0002': True,    # Europe_Regions(UN-M49)
    'Grps0005': False,   # France_Dep-Reg(INSEE)
    'Grps0006': False,   # France_Com-EPCI(INSEE): the name of a French EPCI (intermunicipal body) is not translated
    'Grps0007': False,   # France_Com-dep(INSEE)
    'Grps0008': False,   # France_Com-reg(INSEE)
    'Grps0009': False,   # G_ISTAT26_UTS-REG_ITA : Italian regions, toponyms
    'Grps0010': True,    # G_ISTAT26_UTS-RIP_ITA : the geographical areas are translated
}
OBJECT_DEFAULT = None           # an unknown group list is to be decided
# Scope of a sector whose level declares no code space: the matrix alone holds its text, so a
# translation is expected (wiki maps with pseudo-codes)
NO_SPACE_IN_SCOPE = True


# ════════════════════════════════════════════════════════════════════════════════════════
# Readers
# ════════════════════════════════════════════════════════════════════════════════════════

def codenames(path):
    """{visible name: codename}. The codename lives in <sheetPr> of the sheet part, never in
    workbook.xml; openpyxl in read-only mode does not expose it."""
    out = {}
    with zipfile.ZipFile(path) as z:
        book = z.read('xl/workbook.xml').decode('utf-8')
        rels = z.read('xl/_rels/workbook.xml.rels').decode('utf-8')
        # attribute order is not guaranteed (this file writes Target before Id): each
        # attribute is read on its own, never by a pattern that chains them
        target = {}
        for rel in re.finditer(r'<Relationship\b[^>]*>', rels):
            tag = rel.group(0)
            rid = re.search(r'\bId="([^"]*)"', tag)
            tgt = re.search(r'\bTarget="([^"]*)"', tag)
            if rid and tgt:
                target[rid.group(1)] = tgt.group(1)
        for m in re.finditer(r'<sheet\b[^>]*>', book):
            tag = m.group(0)
            name = re.search(r'\bname="([^"]*)"', tag)
            rid = re.search(r'r:id="([^"]*)"', tag)
            if not name or not rid:
                continue
            part = target.get(rid.group(1), '')
            part = 'xl/' + part.lstrip('/').replace('xl/', '', 1) if part else ''
            try:
                xml = z.read(part).decode('utf-8', 'replace')
            except KeyError:
                continue
            cn = re.search(r'<sheetPr[^>]*\bcodeName="([^"]*)"', xml)
            out[name.group(1)] = cn.group(1) if cn else ''
    return out


def norm_header(v):
    """Map a sector-sheet header to one short name. Several spellings coexist for the same
    column ('SourceID', 'Sector SourceID', 'Sector Short ID' in IGN sources)."""
    s = str(v).split('\n')[0].strip()
    if s.startswith('Sector '):
        s = s[len('Sector '):]
    s = s.replace(' ', '')
    return {'SourceID': 'ID', 'ShortID': 'ID',
            'ParentedID': 'PARID', 'LongID': 'PARID',
            'ParentID': 'PID', 'ParentSourceID': 'PID',
            'LongLabel': 'LONG', 'Longlabel': 'LONG',
            'ShortLabel': 'SHORT', 'Shortlabel': 'SHORT',
            'GroupedID': 'GRPID'}.get(s, s)


def read_source(ws):
    """Metadata (columns B:C) and sectors of a map sheet. Both live on the same rows: the
    metadata is a block on the left, not a header."""
    meta, hdr, rows = {}, None, []
    for r in ws.iter_rows(values_only=True):
        if len(r) > 2 and isinstance(r[1], str) and r[1].strip() and r[2] is not None:
            meta.setdefault(r[1].strip(), str(r[2]))
        if hdr is None:
            if any(isinstance(v, str) and norm_header(v) == 'ID' for v in r):
                hdr = {norm_header(v): i for i, v in enumerate(r)
                       if isinstance(v, str) and v.strip()}
            continue
        i = hdr.get('ID')
        if i is not None and i < len(r) and r[i] not in (None, ''):
            def g(k):
                j = hdr.get(k)
                if j is None or j >= len(r) or r[j] is None:
                    return ''
                return str(r[j])
            rows.append({'id': str(r[i]), 'pid': g('PID'), 'parid': g('PARID'),
                         'long': g('LONG'), 'short': g('SHORT')})
    return meta, rows


# Groups-list sheet layout, twin of mxMapsGroupsListSheet.ceRNG_GLISTS_COL / _ROW : read by position.
# The add-in writes the labels of a list in the interface language (WriteSheetLabels) : a list generated
# under a French interface says "ID du groupe" and "Feuille de traduction", and reading by label skipped it
GL_PREFIX = 'Grps'                  # codename prefix of a groups list, mxMapsSheets.csPREFIX_CODENAME_GRPSSHEET
GL_ROW_FIRSTDATA = 2
GL_META_ROWS = {'Title': 2, 'Language': 3, 'Translation sheet': 4, 'Code spaces': 5, 'Mode': 6}
GL_COL_META, GL_COL_GROUPID, GL_COL_SHORTID, GL_COL_SHORT, GL_COL_LONG = 2, 4, 5, 6, 7


def read_groups_list(ws):
    """Metadata (column B) and groups (columns D to G) of a groups-list sheet, read by position."""
    table = list(ws.iter_rows(values_only=True))

    def cell(r, col):
        if r > len(table) or col > len(table[r - 1]) or table[r - 1][col - 1] is None:
            return ''
        return str(table[r - 1][col - 1]).strip()

    meta = {k: cell(r, GL_COL_META) for k, r in GL_META_ROWS.items() if cell(r, GL_COL_META)}
    rows = []
    for r in range(GL_ROW_FIRSTDATA, len(table) + 1):
        gid = cell(r, GL_COL_GROUPID)
        if gid:
            # the matrix is keyed by GroupShortID, never by GroupID: at run time
            # mxSectorsGroup.GroupID is the 3-character prefix cut from the GroupedID, not
            # the authoring column; reading GroupID reports false gaps
            rows.append({'id': cell(r, GL_COL_SHORTID) or gid, 'authoring_id': gid,
                         'short': cell(r, GL_COL_SHORT), 'long': cell(r, GL_COL_LONG)})
    return meta, rows


def read_matrix(ws):
    """(languages, {(key, text type): {language: text}}). Columns are found by header: a
    language column has a numeric LCID header. 'Source Language' is returned under the key
    'SRC'."""
    rows = ws.iter_rows(values_only=True)
    try:
        header = next(rows)
    except StopIteration:
        return [], {}
    ikey = ityp = None
    cols = {}
    for i, v in enumerate(header):
        if v is None:
            continue
        s = str(v).strip()
        if s in HDR_KEYS:
            ikey = i
        elif s == HDR_TYPE:
            ityp = i
        elif s.lower() == HDR_NATIVE.lower():
            # case-blind, as the add-in reads it (mxMapsTranslationAuthoring>MatrixEntries) : the
            # add-in writes "Source language", older matrices were retyped "Source Language"
            cols['SRC'] = i
        elif s.isdigit():
            cols[s] = i
    if ikey is None or ityp is None:
        return [], {}
    langs = sorted(k for k in cols if k != 'SRC')
    out = {}
    for r in rows:
        if ikey >= len(r) or r[ikey] in (None, ''):
            continue
        key = str(r[ikey]).strip()
        typ = '' if ityp >= len(r) or r[ityp] is None else str(r[ityp]).strip()
        cell = {}
        for lang, i in cols.items():
            cell[lang] = '' if i >= len(r) or r[i] is None else str(r[i]).strip()
        out[(key, typ)] = cell
    return langs, out


def read_registry(wb):
    """code space -> issuer, from Maps_CodeSpaces."""
    if 'Maps_CodeSpaces' not in wb.sheetnames:
        return {}
    rows = list(wb['Maps_CodeSpaces'].iter_rows(values_only=True))
    if not rows:
        return {}
    hdr = [('' if v is None else str(v).strip()) for v in rows[0]]
    try:
        ic, ii = hdr.index('Code Space'), hdr.index('Issuer')
    except ValueError:
        return {}
    return {str(r[ic]).strip().upper(): ('' if r[ii] is None else str(r[ii]).strip())
            for r in rows[1:] if len(r) > max(ic, ii) and r[ic]}


def read_code_lists(wb):
    """{(code space, code): {language: label}} and the set of languages met. A Codes_* sheet
    holds its table from the 'Code space' header; a language column has a numeric LCID header."""
    labels, langs = {}, set()
    for ws in wb.worksheets:
        if not ws.title.startswith('Codes_'):
            continue
        hdr = None
        for r in ws.iter_rows(values_only=True):
            if hdr is None:
                if any(isinstance(v, str) and str(v).strip() == 'Code space' for v in r):
                    hdr = {}
                    for i, v in enumerate(r):
                        if isinstance(v, str) and v.strip():
                            hdr[v.strip()] = i
                continue
            isp, ico = hdr.get('Code space'), hdr.get('Code')
            if isp is None or ico is None:
                break
            if isp >= len(r) or ico >= len(r) or r[isp] in (None, '') or r[ico] in (None, ''):
                continue
            space = str(r[isp]).strip().upper()
            code = str(r[ico]).strip()
            cell = labels.setdefault((space, code), {})
            for name, i in hdr.items():
                if name.isdigit():
                    langs.add(name)
                    if i < len(r) and r[i] not in (None, ''):
                        cell[name] = str(r[i]).strip()
    return labels, langs


# ════════════════════════════════════════════════════════════════════════════════════════
# Analysis
# ════════════════════════════════════════════════════════════════════════════════════════

def spaces_of(meta):
    """'1=ISO-3166-1-A3|2=EU-NUTS-2024-L1' -> {1: 'ISO-3166-1-A3', 2: 'EU-NUTS-2024-L1'}"""
    out = {}
    for pair in str(meta.get('Code space', '')).split('|'):
        if '=' in pair:
            lvl, space = pair.split('=', 1)
            lvl = lvl.strip()
            if lvl.isdigit():
                out[int(lvl)] = space.strip().upper()
    return out


def levels_of(rows):
    """Level of each sector, found by walking up the parent chain: 1 when it has no parent."""
    parent = {}
    for row in rows:
        parent.setdefault(row['id'], row['pid'])
    out = {}
    for code in parent:
        depth, seen, cur = 1, set(), code
        while parent.get(cur, '') and cur not in seen:
            seen.add(cur)
            cur = parent[cur]
            depth += 1
            if depth > 8:
                break
        out[code] = depth
    return out


def tidy(text):
    return ' '.join(str(text).split())


def ends_in_abbreviation(text):
    """True when the final period ends an abbreviation ("Is.", "St.", "Mt."), i.e. when the
    last word is 4 characters or shorter. A translation that expands "Spratly Is." into
    "Spratly Islands" has not lost its end punctuation.
    """
    text = str(text).strip()
    if not text.endswith('.'):
        return False
    last = text.split()[-1] if text.split() else ''
    return len(last) <= 4


def flags_of(key, typ, native, lang, text, code, native_lang=''):
    """Mechanical flags of a present text; editorial review is out of scope.

    The column of the native language equals 'Source Language' by construction, so it alone
    is not compared with the native text."""
    out = []
    if not text:
        return out
    if typ == T_META and key.upper() in META_NOT_TRANSLATED:
        return out
    if native and lang != native_lang and tidy(text) == tidy(native):
        out.append('identical to the native text')
    if code and tidy(text) == tidy(code):
        out.append('identical to the code')
    if native and text.strip()[-1:] in '.:;!?' and native.strip()[-1:] not in '.:;!?':
        out.append('end punctuation added')
    if (native and native.strip()[-1:] in '.:;!?'
            and text.strip()[-1:] not in '.:;!?'
            and not ends_in_abbreviation(native)):
        out.append('end punctuation lost')
    if len(text) > 3 and text == text.upper() and native and native != native.upper():
        out.append('capitals')
    return out


WORD = re.compile(r"[^\W\d_]{3,}", re.UNICODE)


def french_flags(texts):
    """Flags on the native prose: double blank, edge blank, a word spelled with and without
    an accent.

    Only MetadataText is checked: labels are proper names (sectors, groups), whose case and
    accent variants are legitimate. Spelling mistakes are left to a spell checker.
    """
    import unicodedata

    def fold(w):
        return ''.join(c for c in unicodedata.normalize('NFD', w.lower())
                       if unicodedata.category(c) != 'Mn')

    # one spelling dictionary per native language: "regions" (English) and "régions"
    # (French) coexist legitimately
    prose = [t for t in texts if t[3] == T_META]
    spell = {}
    for t in prose:
        lang = t[5] if len(t) > 5 else ''
        for w in WORD.findall(str(t[4])):
            spell.setdefault((lang, fold(w)), set()).add(w.lower())

    out = []
    for t in prose:
        obj, kind, key, typ, text = t[0], t[1], t[2], t[3], t[4]
        lang = t[5] if len(t) > 5 else ''
        t = str(text)
        if '  ' in t:
            out.append([obj, kind, key, typ, t, 'double blank'])
        if t != t.strip():
            out.append([obj, kind, key, typ, t, 'leading or trailing blank'])
        seen = set()
        for w in WORD.findall(t):
            # compared in lowercase: a case variant alone is correct French ("Monde" /
            # "monde"); an accent variant ("Equirectangulaire" / "équirectangulaire") is a
            # typing defect
            variants = spell.get((lang, fold(w)), set())
            if len(variants) > 1 and w.lower() not in seen:
                seen.add(w.lower())
                out.append([obj, kind, key, typ, t,
                            "accent : '%s' also spelled %s"
                            % (w, ' / '.join(sorted(variants - {w.lower()})))])
    return out


SRC_LOCALIZER = os.path.join(ROOT, 'dist', 'addin', 'vba', 'mxMapsLocalizer.cls')


def endonym_coverage(langs, path=SRC_LOCALIZER):
    """[[LCID, primary language, verdict]] for each LCID met.

    GetLanguageLabel names a language by its full LCID (``CLng(sLangCode) = 1050``) or by its
    primary identifier (``Case &H5&``, the low 10 bits). Read from ``dist/addin/vba``, so rerun
    after an export. Exits when the procedure is missing or has no case, so that a rename cannot
    silence the check."""
    with io.open(path, encoding='cp1252') as f:
        src = f.read()
    m = re.search(r'Public Function GetLanguageLabel\b(.*?)\nEnd Function', src, re.S)
    if not m:
        raise SystemExit('GetLanguageLabel not found in %s' % path)
    body = m.group(1)
    full = {int(x) for x in re.findall(r'CLng\(sLangCode\)\s*=\s*(\d+)', body)}
    primary = {int(x, 16) for x in re.findall(r'Case\s+&H([0-9A-Fa-f]+)&', body)}
    if not full and not primary:
        raise SystemExit('GetLanguageLabel : no case read in %s' % path)
    rows = []
    for lang in sorted({str(l) for l in langs if str(l).isdigit()}, key=int):
        lcid = int(lang)
        if lcid in full:
            verdict = 'named (full LCID)'
        elif (lcid & 0x3FF) in primary:
            verdict = 'named (primary language)'
        else:
            verdict = 'NO NAME'
        rows.append([lcid, '0x%X' % (lcid & 0x3FF), verdict])
    return rows


def audit(sources_path, spaces_path):
    """Return (coverage, matrix debt, code-list debt, flags, French flags, summary, languages,
    registry, debt per code space)."""
    wbs = load_workbook(sources_path, read_only=True, data_only=True)
    wbc = load_workbook(spaces_path, read_only=True, data_only=True)
    cn = codenames(sources_path)
    by_codename = {v: k for k, v in cn.items() if v}

    registry = read_registry(wbc)
    code_labels, code_langs = read_code_lists(wbc)

    objects = []        # maps and group lists
    all_langs = set(code_langs)

    # ---- maps: the sheets whose metadata declares a matrix
    # Detected by metadata, never by name prefix, so that a sheet rename cannot hide them. A
    # map sheet declares "Map tranlation sheet" in column B, a group list declares
    # "Translation sheet" in column A: neither can be taken for the other
    for ws in wbs.worksheets:
        if ws.title.startswith('Codes_') or ws.title == 'MxLibTech':
            continue
        meta, rows = read_source(ws)
        if 'Map tranlation sheet' not in meta:      # sic: the typo is in the data
            continue
        mx = by_codename.get(str(meta['Map tranlation sheet']).strip(), '')
        langs, cells = ([], {})
        if mx and mx in wbs.sheetnames:
            langs, cells = read_matrix(wbs[mx])
        all_langs.update(langs)
        objects.append({'kind': 'maps', 'name': ws.title, 'meta': meta, 'rows': rows,
                        'matrix': mx, 'codename': str(meta['Map tranlation sheet']).strip(),
                        'langs': langs, 'cells': cells,
                        'native': str(meta.get('Language', '')).strip(),
                        'spaces': spaces_of(meta), 'levels': levels_of(rows)})

    # ---- group lists
    for ws in wbs.worksheets:
        if not cn.get(ws.title, '').startswith(GL_PREFIX):
            continue
        meta, rows = read_groups_list(ws)
        if 'Translation sheet' not in meta or not rows:
            continue
        mx = by_codename.get(str(meta['Translation sheet']).strip(), '')
        langs, cells = ([], {})
        if mx and mx in wbs.sheetnames:
            langs, cells = read_matrix(wbs[mx])
        all_langs.update(langs)
        objects.append({'kind': 'group list', 'name': ws.title, 'meta': meta,
                        'rows': rows, 'matrix': mx,
                        'codename': str(meta['Translation sheet']).strip(),
                        'langs': langs, 'cells': cells,
                        'native': str(meta.get('Language', '')).strip(),
                        'spaces': {}, 'levels': {}})

    langs = sorted(all_langs, key=lambda s: (len(s), s))

    coverage, debt_mx, debt_cd, flags, french = [], [], [], [], []
    code_need = {}      # (code space, code) -> number of maps using it
    summary = {'maps': 0, 'lists': 0, 'expected': 0, 'present': 0,
               'matrix_debt': 0, 'code_debt': 0, 'flags': 0,
               'LevelLabel_left': 0, 'native_empty': 0, 'out_of_scope': 0,
               'undecided_spaces': set(), 'undecided_objects': set()}

    for obj in objects:
        summary['maps' if obj['kind'] == 'maps' else 'lists'] += 1
        cells, native = obj['cells'], obj['native']

        # ---- what the matrix must hold, and what the code lists hold
        # (key, text type, native text, reference code, in scope)
        expected = []
        own = None
        if obj['kind'] != 'maps':
            own = OBJECT_POLICY.get(cn.get(obj['name'], ''), OBJECT_DEFAULT)
            if own is None:
                summary['undecided_objects'].add(obj['name'])
        if obj['kind'] == 'maps':
            # a map sheet holds one row per outline, not per sector: rows are deduplicated
            # on the sector ID, otherwise the expected texts and the code debt are inflated
            seen_ids = set()
            for row in obj['rows']:
                if row['id'] in seen_ids:
                    continue
                seen_ids.add(row['id'])
                lvl = obj['levels'].get(row['id'], 1)
                space = obj['spaces'].get(lvl, '')
                held = bool(space) and (space, row['id']) in code_labels
                if held:
                    code_need[(space, row['id'])] = code_need.get((space, row['id']), 0) + 1
                else:
                    # scope comes from the code space of the level, never from the object
                    if space:
                        pol = SPACE_POLICY.get(space, SPACE_DEFAULT)
                        if pol is None:
                            summary['undecided_spaces'].add(space)
                    else:
                        pol = NO_SPACE_IN_SCOPE
                    key = row['parid'] or row['id']
                    expected.append((key, T_LONG, row['long'], row['id'], pol is True))
        else:
            for row in obj['rows']:
                expected.append((row['id'], T_GLONG, row['long'], row['id'], own is True))
                expected.append((row['id'], T_GSHORT, row['short'], row['id'], own is True))

        # metadata: whatever the matrix holds as MetadataText is due in every language
        for (key, typ), cell in cells.items():
            if typ == T_META:
                # map prose is always in scope: it is read in the wizard and the title
                # block, whatever the code-space policy
                expected.append((key, T_META, cell.get('SRC', ''), '', True))
            if typ == T_LEVEL:
                summary['LevelLabel_left'] += 1
                flags.append([obj['name'], obj['matrix'], key, typ, '',
                              'LevelLabel row left over (to purge)', ''])

        # ---- coverage, language by language
        in_scope = [e for e in expected if e[4]]
        out_scope = len(expected) - len(in_scope)
        row_cov = {'object': obj['name'], 'type': obj['kind'], 'matrix': obj['matrix'],
                   'codename': obj['codename'], 'native': native,
                   'scope': ('per space' if obj['kind'] == 'maps'
                                 else {True: 'yes', False: 'no', None: 'TO DECIDE'}[own]),
                   'expected': len(in_scope), 'out': out_scope}
        for lang in langs:
            # the native language of the object is not expected in its own language column:
            # the text lives in "Source Language" and GetLocalizedMapItemText falls back on
            # it when the column is empty (mxMapLabels writes a column only when it differs
            # from the native text)
            if lang == native:
                continue
            present = 0
            for key, typ, nat, code, scoped in expected:
                cell = cells.get((key, typ), {})
                text = cell.get(lang, '')
                if lang in DERIVED:
                    source = cell.get(DERIVED[lang], '')
                    if source and not text:
                        flags.append([obj['name'], obj['matrix'], key, typ, lang,
                                      'derived cell empty : to deduce from %s' % DERIVED[lang], source])
                    elif text and not source:
                        flags.append([obj['name'], obj['matrix'], key, typ, lang,
                                      'derived cell without its source %s' % DERIVED[lang], text])
                    if text and scoped:
                        present += 1
                    if text or not scoped:
                        continue
                if text:
                    if scoped:
                        present += 1
                    for f in flags_of(key, typ, cell.get('SRC', '') or nat, lang, text,
                                      code, native):
                        flags.append([obj['name'], obj['matrix'], key, typ, lang, f, text])
                elif scoped and (lang in obj['langs'] or lang in code_langs):
                    debt_mx.append([obj['name'], obj['kind'], obj['matrix'], key, typ,
                                    lang, nat])
            row_cov[lang] = (present, len(in_scope))
            summary['expected'] += len(in_scope)
            summary['present'] += present
            summary['out_of_scope'] += out_scope
        coverage.append(row_cov)

        # ---- the native column, and the input of the French prose check
        for key, typ, nat, code, _scoped in expected:
            cell = cells.get((key, typ), {})
            src = cell.get('SRC', '')
            if not src and not nat:
                summary['native_empty'] += 1
                flags.append([obj['name'], obj['matrix'], key, typ, 'SRC',
                              'native column empty', ''])
            if typ in (T_META, T_GLONG, T_GSHORT):
                french.append([obj['name'], obj['kind'], key, typ, src or nat, native])

    # ---- code-list debt: a used code, a language, no label. Aggregated per code space,
    #      because the scope is decided per code space (SPACE_POLICY) and the raw total is
    #      not a work queue; the "Debt per space" tab supports that decision
    per_space = {}
    for (space, code), used in sorted(code_need.items()):
        cell = code_labels.get((space, code), {})
        pol = SPACE_POLICY.get(space, SPACE_DEFAULT)
        if pol is None:
            summary['undecided_spaces'].add(space)
        agg = per_space.setdefault(space, {'codes': 0, 'gaps': 0, 'per_language': {},
                                           'policy': pol})
        agg['codes'] += 1
        if pol is not True:
            continue
        for lang in langs:
            if lang not in code_langs:
                continue
            if not cell.get(lang, ''):
                agg['gaps'] += 1
                agg['per_language'][lang] = agg['per_language'].get(lang, 0) + 1
                debt_cd.append([space, registry.get(space, ''), code, lang, used,
                                cell.get('SRC', '')])

    summary['matrix_debt'] = len(debt_mx)
    summary['code_debt'] = len(debt_cd)
    summary['flags'] = len(flags)
    french = french_flags(french)          # the native prose becomes its flags
    return (coverage, debt_mx, debt_cd, flags, french, summary, langs, registry,
            per_space)


# ════════════════════════════════════════════════════════════════════════════════════════
# Report
# ════════════════════════════════════════════════════════════════════════════════════════

BOLD = Font(bold=True)
HEAD = PatternFill('solid', fgColor='DDDDDD')
BAD = PatternFill('solid', fgColor='F8CBAD')
MID = PatternFill('solid', fgColor='FFE699')
OK = PatternFill('solid', fgColor='C6E0B4')


def put(ws, header, rows, widths=None):
    ws.append(header)
    for c in range(1, len(header) + 1):
        ws.cell(1, c).font = BOLD
        ws.cell(1, c).fill = HEAD
    for row in rows[:MAX_ROWS]:
        ws.append(row)
    if len(rows) > MAX_ROWS:
        ws.append(['... %d more rows, cut off' % (len(rows) - MAX_ROWS)])
    ws.freeze_panes = 'A2'
    for i, w in enumerate(widths or [], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def report(path, coverage, debt_mx, debt_cd, flags, french, summary, langs, registry,
           per_space, sources_path, spaces_path, endonyms):
    wb = Workbook()

    ws = wb.active
    ws.title = 'Summary'
    pct = (100.0 * summary['present'] / summary['expected']) if summary['expected'] else 0
    put(ws, ['Indicator', 'Value'], [
        ['Date', datetime.datetime.now().strftime('%Y-%m-%d %H:%M')],
        ['PRODUCT library', os.path.basename(sources_path)],
        ['CODESPACES library', os.path.basename(spaces_path)],
        ['Languages met', len(langs)],
        ['Languages WITHOUT A NAME (GetLanguageLabel)',
         ', '.join(str(e[0]) for e in endonyms if e[2] == 'NO NAME') or '(none)'],
        ['', ''],
        ['Maps audited', summary['maps']],
        ['Group lists audited', summary['lists']],
        ['', ''],
        ['Texts EXPECTED (in scope, all languages)', summary['expected']],
        ['Texts PRESENT', summary['present']],
        ['Overall coverage %', round(pct, 1)],
        ['', ''],
        ['MATRIX DEBT (missing texts)', summary['matrix_debt']],
        ['CODE LIST DEBT (missing names)', summary['code_debt']],
        ['', ''],
        ['Out of scope (not counted)', summary['out_of_scope']],
        ['CODE SPACES TO DECIDE',
         ', '.join(sorted(summary['undecided_spaces'])) or '(none)'],
        ['OBJECTS TO DECIDE',
         ', '.join(sorted(summary['undecided_objects'])) or '(none)'],
        ['', ''],
        ['Mechanical flags', summary['flags']],
        ['Flags on the native prose', len(french)],
        ['of which native column empty', summary['native_empty']],
        ['LevelLabel rows left over (to purge)', summary['LevelLabel_left']],
    ], widths=[48, 46])

    ws = wb.create_sheet('Coverage')
    header = (['Object', 'Type', 'Matrix', 'Codename', 'Native', 'Scope',
               'Expected', 'Out of scope'] + langs)
    rows = []
    for c in coverage:
        row = [c['object'], c['type'], c['matrix'], c['codename'], c['native'],
               c['scope'], c['expected'], c['out']]
        for lang in langs:
            present, total = c.get(lang, (0, 0))
            row.append(round(100.0 * present / total, 1) if total else '')
        rows.append(row)
    put(ws, header, rows, widths=[34, 17, 30, 11, 8, 11, 10, 14] + [7] * len(langs))
    for r in range(2, min(len(rows) + 2, MAX_ROWS + 2)):
        for c in range(9, 9 + len(langs)):
            v = ws.cell(r, c).value
            if isinstance(v, (int, float)):
                ws.cell(r, c).fill = OK if v >= 99 else (MID if v >= 50 else BAD)

    put(wb.create_sheet('Matrix debt'),
        ['Object', 'Type', 'Matrix', 'Key', 'Text type', 'Language', 'Native text'],
        debt_mx, widths=[34, 17, 30, 22, 16, 8, 46])

    ws = wb.create_sheet('Debt per space')
    header = ['Code space', 'Issuer', 'Codes used', 'Total gaps',
              'To translate ?'] + langs
    rows = []
    for space in sorted(per_space, key=lambda s: -per_space[s]['gaps']):
        agg = per_space[space]
        pol = {True: 'yes', False: 'no', None: 'TO DECIDE'}[agg.get('policy')]
        rows.append([space, registry.get(space, ''), agg['codes'], agg['gaps'], pol]
                    + [agg['per_language'].get(l, '') for l in langs])
    put(ws, header, rows, widths=[26, 28, 14, 14, 13] + [7] * len(langs))

    put(wb.create_sheet('Code list debt'),
        ['Code space', 'Issuer', 'Code', 'Language', 'Maps using it',
         'Issuer label'],
        debt_cd, widths=[24, 26, 12, 8, 18, 40])

    put(wb.create_sheet('Flags'),
        ['Object', 'Matrix', 'Key', 'Text type', 'Language', 'Flag', 'Text'],
        flags, widths=[34, 30, 22, 16, 8, 32, 46])

    put(wb.create_sheet('Native prose'),
        ['Object', 'Type', 'Key', 'Text type', 'Native text', 'Flag'],
        french, widths=[34, 17, 22, 16, 66, 44])

    ws = wb.create_sheet('Language names')
    put(ws, ['LCID', 'Primary language', 'GetLanguageLabel'], endonyms, widths=[8, 16, 26])
    for r in range(2, len(endonyms) + 2):
        ws.cell(r, 3).fill = BAD if ws.cell(r, 3).value == 'NO NAME' else OK

    ws = wb.create_sheet('Read me')
    for line in __doc__.strip().split('\n'):
        ws.append([line])
    ws.column_dimensions['A'].width = 100
    for r in range(1, ws.max_row + 1):
        ws.cell(r, 1).alignment = Alignment(wrap_text=False)

    wb.save(path)


def main():
    ap = argparse.ArgumentParser(description=__doc__.split('\n')[0])
    ap.add_argument('--sources', default=DEFAULT_SOURCES)
    ap.add_argument('--spaces', default=DEFAULT_SPACES)
    ap.add_argument('--out', default=DEFAULT_OUT)
    args = ap.parse_args()

    for p in (args.sources, args.spaces):
        if not os.path.exists(p):
            sys.stderr.write('not found : %s\n' % p)
            return 2

    data = audit(args.sources, args.spaces)
    (coverage, debt_mx, debt_cd, flags, french, summary, langs, registry,
     per_space) = data
    natives = {str(c['native']) for c in coverage if str(c['native']).isdigit()}
    endonyms = endonym_coverage(set(langs) | natives)

    if not os.path.isdir(args.out):
        os.makedirs(args.out)
    stamp = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
    path = os.path.join(args.out, 'i18n_content_%s.xlsx' % stamp)
    report(path, coverage, debt_mx, debt_cd, flags, french, summary, langs, registry,
           per_space, args.sources, args.spaces, endonyms)

    pct = (100.0 * summary['present'] / summary['expected']) if summary['expected'] else 0
    out = sys.stdout
    out.write('%d maps, %d group lists, %d languages\n'
              % (summary['maps'], summary['lists'], len(langs)))
    out.write('expected %d, present %d  ->  coverage %.1f %%\n'
              % (summary['expected'], summary['present'], pct))
    out.write('matrix DEBT %d   code list DEBT %d\n'
              % (summary['matrix_debt'], summary['code_debt']))
    out.write('flags %d (of which native empty %d), LevelLabel left over %d\n'
              % (summary['flags'], summary['native_empty'],
                 summary['LevelLabel_left']))
    nameless = [str(e[0]) for e in endonyms if e[2] == 'NO NAME']
    out.write('languages without a name : %s\n' % (', '.join(nameless) or 'none'))
    out.write('%s\n' % path)
    return 0


if __name__ == '__main__':
    sys.exit(main())
