# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
# Licensed under the MapeXlsm License 1.0
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Static check of the interface strings (Localized_Strings) against the VBA code.

Run it before any mass translation: translating a dead key is wasted work, and a missing key
raises at run time.

Usage
  .venv-mx\\Scripts\\python.exe dist\\scripts\\dev\\check_i18n_keys.py [--xlam PATH]
  Without --xlam, the most recent MapeXlsm*.xlam of _workbench/ is checked.

Reads
  the add-in (.xlam)   its Localized_Strings sheet, columns found by header: CT / CSN / OT / TT /
                       TID / String ID / 1036 / 1033 (+ any later LCID column)
  dist/addin/vba       every .bas / .cls / .frm (cp1252), comments stripped; the .frx of each form
Writes
  _archives_dev/_lint_reports/i18n_keys_<date>.xlsx, a report only: the tool changes nothing.

How a key is reached (every way is tried before a key is called an orphan)
  1. literal      a string literal in the code equal to the key (GetText, arrays, Select Case...)
  2. prefix       a literal key prefix followed by '&': the key is built at run time
                  ("PJT_PROJTYPS_OBJ_LBEL_" & sType), so every table key under it is reachable
  3. form title   UFM_<form>_FRM_TITL_TITLE, composed by mxMapsLocalizer>LocalizeForm for each form
                  that exposes UfI18nID
  4. control      UFM_<form>_CTL_<CPTN|TTIP>_<TYPE>_<FUNCTION>, composed by LocalizeControls from
                  the control name: type = its first 6 characters, function = the next 7 after
                  the separator (mxMapIDsHandler>GetControlTypeAndFunction). Names come from the
                  form's .frx, from the form's own code, and from the (type, function) enum pairs
                  passed to SetControl / SetControlPrefix / HasControlPrefix. Form keys are
                  derived: never purge one on a grep.
  5. enum (weak)  a control key whose type and function enums are both used in the code outside
                  their mapping tables. It covers controls built at run time from arrays of enums
                  (ufReloadShapesAttributes: avCats = Array(peCatFont, ...)). A dead key sharing a
                  live function also passes here, so these keys get their own tab.

Checks
  missing     a literal key used in the code and absent from the table (GetText raises on it)
  orphans     a table key reached by none of the ways above: a candidate for a human to review
  forms       a control whose type requires a caption key (LocalizeControls raises) and has none;
              static, to be confirmed with xdevI18nFunctions>xdevAuditFormI18nKeys
  content     every language column against the native one: empty cell; leading / trailing blank
              differing (the code concatenates "Licensed to" & " " & name); end punctuation
              differing; double blanks; placeholders {1}, {2} and line breaks differing; text
              identical to French or to English; length ratio far off; a French capital stripped
              of its accent ("Etiquettes", "A droite"). A derived column (DERIVED) is only
              checked for empty cells: its texts follow the column it comes from
  structure   duplicated String ID; String ID differing from CT_CSN_OT_TT_TID; a dimension
              outside the enums of mxMapsLocalizer
  twins       keys sharing the same native text, and whether a target language stays uniform
              across them; reported, never blocked, since a divergence can be deliberate
"""
import argparse
import collections
import datetime
import glob
import io
import os
import re
import sys
import unicodedata
import zipfile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

sys.stdout.reconfigure(encoding='utf-8')

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', '..', '..'))
SRC = os.path.join(ROOT, 'dist', 'addin', 'vba')
def _newest_xlam():
    """Return the most recent MapeXlsm*.xlam of _workbench/, by modification time.

    A hard-coded version number would silently check an old build. Falls back to a literal name
    when _workbench/ holds no .xlam, so the argument parser still has a default to show.
    """
    cand = [p for p in glob.glob(os.path.join(ROOT, '_workbench', 'MapeXlsm*.xlam'))
            if not os.path.basename(p).startswith('~$')]
    return max(cand, key=os.path.getmtime) if cand else os.path.join(ROOT, '_workbench', 'MapeXlsm_dev.xlam')


DEFAULT_XLAM = _newest_xlam()
OUT_DIR = os.path.join(ROOT, '_archives_dev', '_lint_reports')

CT = ('ERR', 'MBX', 'MNU', 'PJT', 'RBN', 'UFM', 'WKS')
OT = ('CLL', 'CTL', 'FRM', 'MSG', 'OBJ')
TT = ('CPTN', 'LBEL', 'SCTP', 'SPTP', 'TEXT', 'TITL', 'TTIP', 'VLUE')
NATIVE_LANG = '1036'            # the language the texts are authored in; every other one derives from it
PIVOT_LANG = '1033'             # read beside the native one by every translator: a text left in it is suspect
DERIVED = ('2057',)             # columns derived from 1033 by spelling rules, never translated
PLACEHOLDER = re.compile(r'\{\d+\}')
KEY = re.compile(r'^(%s)_[A-Z0-9]{8}_(%s)_(%s)_[A-Z0-9_]+$' % ('|'.join(CT), '|'.join(OT), '|'.join(TT)))
PREFIX = re.compile(r'^(%s)_[A-Z0-9]{8}_' % '|'.join(CT))
#     control types whose caption key is mandatory in LocalizeControls (it raises on a miss)
BLOCKING = {'ChkBox': 'CheckBox', 'CmdBtn': 'CommandButton', 'COptBt': 'OptionButton',
            'CTgBtn': 'ToggleButton', 'LabelC': 'Label'}


def read_vba(path):
    return io.open(path, encoding='cp1252', errors='replace').read()


def code_part(line):
    """The line without its comment : a quote outside a string starts one."""
    out, in_str = [], False
    i = 0
    while i < len(line):
        c = line[i]
        if c == '"':
            in_str = not in_str
        elif c == "'" and not in_str:
            break
        out.append(c)
        i += 1
    return ''.join(out)


LITERAL = re.compile(r'"((?:[^"]|"")*)"(\s*&)?')


def load_table(xlam):
    """Localized_Strings of the add-in : the .xlam is re-typed in memory so openpyxl opens it."""
    buf = io.BytesIO()
    zi = zipfile.ZipFile(xlam)
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as zo:
        for it in zi.infolist():
            d = zi.read(it.filename)
            if it.filename == '[Content_Types].xml':
                d = d.replace(b'application/vnd.ms-excel.addin.macroEnabled.main+xml',
                              b'application/vnd.ms-excel.sheet.macroEnabled.main+xml')
            zo.writestr(it, d)
    buf.seek(0)
    ws = load_workbook(buf, read_only=True, data_only=True)['Localized_Strings']
    rows = list(ws.iter_rows(values_only=True))
    hdr = [str(h).strip() if h is not None else '' for h in rows[0]]
    col = {h: i for i, h in enumerate(hdr) if h}
    langs = [h for h in hdr if h.isdigit()]
    table = []
    for n, r in enumerate(rows[1:], 2):
        if not any(v not in (None, '') for v in r):
            continue
        def get(h):
            v = r[col[h]] if h in col and col[h] < len(r) else None
            return '' if v is None else str(v)
        table.append(dict(row=n, ct=get('Container Type'), csn=get('Container Short Name'),
                          ot=get('Object Type'), tt=get('Text Type'), tid=get('Text ID'),
                          key=get('String ID').strip(), text={l: get(l) for l in langs}))
    return table, langs


def enum_tables():
    """Container short names of the forms, and the control type / function strings."""
    loc = read_vba(os.path.join(SRC, 'mxMapsLocalizer.cls'))
    csn = dict(re.findall(r'Case (peI18N_CONTAINER_NAME_\w+):\s*SetI18nContainerName = "(\w+)"', loc))
    ids = read_vba(os.path.join(SRC, 'mxMapIDsHandler.cls'))
    types = dict(re.findall(r'eCtlType = (pe\w+): sType = "(\w+)"', ids))
    funcs = dict(re.findall(r'Case e\w*Function = (pe\w+): sFunction = "(\w+)"', ids))
    return csn, types, funcs


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--xlam', default=DEFAULT_XLAM)
    args = ap.parse_args()

    table, langs = load_table(args.xlam)
    csn_of, type_of, func_of = enum_tables()
    keys = collections.Counter(t['key'] for t in table)

    # ---------------------------------------------------------------- the code : literals, prefixes, pairs
    literal_uses = collections.defaultdict(set)
    prefixes = collections.defaultdict(set)
    pairs = set()
    used_types, used_funcs = set(), set()
    form_csn = {}
    for path in sorted(glob.glob(os.path.join(SRC, '*.bas')) + glob.glob(os.path.join(SRC, '*.cls')) +
                       glob.glob(os.path.join(SRC, '*.frm'))):
        mod = os.path.basename(path)[:-4]
        if mod == 'Documentation':
            continue
        text = read_vba(path)
        for line in text.splitlines():
            code = code_part(line)
            for m in LITERAL.finditer(code):
                lit = m.group(1).replace('""', '"')
                if KEY.match(lit):
                    literal_uses[lit].add(mod)
                elif m.group(2) and PREFIX.match(lit):
                    prefixes[lit].add(mod)
            for a, b in re.findall(r'(?:SetControl|SetControlPrefix|HasControlPrefix)\s*\([^,()]*?(pe\w+)\s*,\s*(pe\w+)', code):
                if a in type_of and b in func_of:
                    pairs.add((type_of[a], func_of[b]))
            if mod != 'mxMapIDsHandler':
                for tok in re.findall(r'\bpe\w+', code):
                    if tok in type_of:
                        used_types.add(type_of[tok])
                    elif tok in func_of:
                        used_funcs.add(func_of[tok])
        m = re.search(r'UfI18nID\s*=\s*(peI18N_CONTAINER_NAME_\w+)', text)
        if m and m.group(1) in csn_of:
            form_csn[mod] = csn_of[m.group(1)]

    # ---------------------------------------------------------------- the forms : control names from the .frx
    name_re = re.compile(r'(%s)_([A-Za-z0-9]{7})' % '|'.join(sorted(type_of.values(), key=len, reverse=True)))
    form_controls, form_raw = {}, {}
    for mod, csn in form_csn.items():
        frx = os.path.join(SRC, mod + '.frx')
        if not os.path.exists(frx):
            raise SystemExit('no .frx for the form %s : %s' % (mod, frx))
        raw = open(frx, 'rb').read().decode('cp1252', errors='replace')
        found = {(m.group(1), m.group(2)) for m in name_re.finditer(raw)}
        #     the .frx does not always hold a name in one piece ("n_DrawMap"): the form's own code
        #     names its controls too (Me.CmdBtn_..., CmdBtn_..._Click), comments stripped
        code = chr(10).join(code_part(l) for l in read_vba(os.path.join(SRC, mod + '.frm')).splitlines())
        found |= {(m.group(1), m.group(2)) for m in name_re.finditer(code)}
        form_controls[mod] = found
        #     the .frx truncates some names ("FrameC_SvgFil", "LabelC_Explai"): the raw text is
        #     kept so that a key can be matched on a prefix of its control name (see below)
        form_raw[mod] = (raw + chr(10) + code).lower()

    derived = {}
    for mod, csn in form_csn.items():
        derived['UFM_%s_FRM_TITL_TITLE' % csn] = 'title of ' + mod
        for t, f in form_controls[mod] | pairs:
            taf = (t + '_' + f).upper()
            for tt in ('CPTN', 'TTIP'):
                derived.setdefault('UFM_%s_CTL_%s_%s' % (csn, tt, taf), 'control of ' + mod)

    # ---------------------------------------------------------------- classification of the table keys
    reach = {}
    for k in keys:
        if k in literal_uses:
            reach[k] = 'literal : ' + ', '.join(sorted(literal_uses[k]))
        elif k in derived:
            reach[k] = derived[k]
        else:
            p = [x for x in prefixes if k.startswith(x)]
            if p:
                reach[k] = 'prefix %s (%s)' % (p[0], ', '.join(sorted(prefixes[p[0]])))
            else:
                m = re.match(r'^UFM_([A-Z0-9]{8})_CTL_(?:CPTN|TTIP)_([A-Z]{6})_([A-Z0-9]{7})$', k)
                if m:
                    mods = [x for x, c in form_csn.items() if c == m.group(1)]
                    #     the .frx truncates a name at an unpredictable length ("LabelC_Sr" for
                    #     LabelC_SrcSlct): the longest prefix found wins, and the report says how
                    #     many characters of the function matched
                    hit = 0
                    for n in range(len(m.group(3)), 1, -1):
                        if mods and (m.group(2) + '_' + m.group(3)[:n]).lower() in form_raw.get(mods[0], ''):
                            hit = n
                            break
                    if hit:
                        reach[k] = 'control of %s (%d/%d characters of the name in the .frx)' % (mods[0], hit, len(m.group(3)))
                    elif m.group(2) in {t.upper() for t in used_types} and m.group(3) in {f.upper() for f in used_funcs}:
                        reach[k] = 'WEAK : type and function enums both used in the code'
    missing = sorted(k for k in literal_uses if k not in keys)
    orphans = [t for t in table if t['key'] and t['key'] not in reach]

    # ---------------------------------------------------------------- forms : mandatory captions without a key
    form_gaps = []
    for mod, csn in sorted(form_csn.items()):
        for t, f in sorted(form_controls[mod]):
            if t in BLOCKING:
                k = 'UFM_%s_CTL_CPTN_%s' % (csn, (t + '_' + f).upper())
                if k not in keys:
                    raw = open(os.path.join(SRC, mod + '.frx'), 'rb').read().decode('cp1252', errors='replace')
                    i = raw.find('%s_%s' % (t, f))
                    near = 'NoLoc' in raw[max(0, i - 400):i + 400] if i >= 0 else False
                    form_gaps.append((mod, '%s_%s' % (t, f), BLOCKING[t], k, 'yes' if near else 'no'))

    # ---------------------------------------------------------------- French capitals stripped of their accent
    #     Two rules:
    #     1. the same capitalised word spelled both with and without its accent somewhere in the
    #        table: one of the two is wrong. Lowercase words are left out, because their pairs
    #        are mostly different words ("ajoute" / "ajouté").
    #     2. a lone "A" followed by a blank, which in French is "À" ("A droite"); it has no
    #        correctly spelled twin, so rule 1 cannot see it.
    #     CAPS_WORDS backs rule 1 up for the words whose correct spelling is absent from the table.
    CAPS_WORDS = ('Etape', 'Etat', 'Ecran', 'Element', 'Echelle', 'Editer', 'Edition', 'Etiquette',
                  'Etendue', 'Epaisseur', 'Ecart', 'Egal', 'Enumer', 'Evolution', 'Eteindre')
    WORDS_IN = re.compile(r'[^\W\d_]{3,}', re.UNICODE)
    LONE_A = re.compile(r'(^|[\s(])A(?=\s)')

    def unaccented(text):
        return ''.join(c for c in unicodedata.normalize('NFD', text)
                       if unicodedata.category(c) != 'Mn')

    spellings = collections.defaultdict(set)
    for t in table:
        for w in WORDS_IN.findall(t['text'].get(NATIVE_LANG, '')):
            spellings[unaccented(w)].add(w)
    two_ways = {b for b, s in spellings.items() if len(s) > 1}

    # ---------------------------------------------------------------- content and structure
    content, structure = [], []
    for k, n in keys.items():
        if n > 1:
            structure.append(('', k, 'duplicated String ID (%d)' % n))
    endp = re.compile(r'([:?!.…]+|\s+)$')
    for t in table:
        k = t['key']
        expect = '_'.join([t['ct'], t['csn'], t['ot'], t['tt'], t['tid']]).upper()
        if k != expect:
            structure.append((t['row'], k, 'String ID differs from CT_CSN_OT_TT_TID (%s)' % expect))
        if t['ct'] not in CT or t['ot'] not in OT or t['tt'] not in TT or len(t['csn']) != 8:
            structure.append((t['row'], k, 'dimension outside the enums (%s/%s/%s/%s)' % (t['ct'], t['csn'], t['ot'], t['tt'])))
        fr = t['text'].get(NATIVE_LANG, '')

        def flag(lang, what, native=fr, said=None):
            content.append((t['row'], k, lang, what, native, t['text'].get(lang, '') if said is None else said))

        for l, v in t['text'].items():
            if not v.strip():
                flag(l, 'empty')
            elif '  ' in v and l not in DERIVED:
                flag(l, 'double blank')
        if fr:
            for w in WORDS_IN.findall(fr):
                if w[0].isupper() and w == unaccented(w) and (w in CAPS_WORDS or w in two_ways):
                    flag(NATIVE_LANG, 'French capital without its accent : %s' % w)
                    break
            if LONE_A.search(fr):
                flag(NATIVE_LANG, '"A" alone : "À" expected')
        for l, v in t['text'].items():
            if l == NATIVE_LANG or l in DERIVED or not fr or not v.strip():
                continue
            if (fr != fr.lstrip()) != (v != v.lstrip()) or (fr != fr.rstrip()) != (v != v.rstrip()):
                flag(l, 'edge blank differs from French', repr(fr), repr(v))
            if sorted(PLACEHOLDER.findall(fr)) != sorted(PLACEHOLDER.findall(v)):
                flag(l, 'placeholders differ (%s / %s)' % (' '.join(PLACEHOLDER.findall(fr)) or '-',
                                                         ' '.join(PLACEHOLDER.findall(v)) or '-'))
            if fr.replace('\r', '').count('\n') != v.replace('\r', '').count('\n'):
                flag(l, 'line breaks differ (%d / %d)' % (fr.count('\n'), v.count('\n')))
            pf, pv = endp.search(fr.rstrip()), endp.search(v.rstrip())
            pf = pf.group(1).replace(' ', '').replace('…', '...') if pf else ''
            pv = pv.group(1).replace(' ', '').replace('…', '...') if pv else ''
            if pf != pv:
                flag(l, 'end punctuation differs (%r / %r)' % (pf, pv))
            wordy = len(v) > 3 and not re.fullmatch(r'[A-Z0-9 ._/-]+', v)
            if wordy and v == fr:
                flag(l, 'identical to French')
            elif wordy and l != PIVOT_LANG and v == t['text'].get(PIVOT_LANG, ''):
                flag(l, 'identical to English')
            if min(len(fr), len(v)) >= 12 and not 0.45 <= len(v) / len(fr) <= 2.2:
                flag(l, 'lengths far apart (%d / %d)' % (len(fr), len(v)))

    # ---------------------------------------------------------------- twins : one native text, several keys
    #     Grouped on the exact native text, trailing blanks included: a trailing blank is
    #     functional (the code concatenates "Licensed to" & " " & name).
    #     The tab lists every group, uniform or not: a divergence can be deliberate (English may
    #     need "Fill color" where French says "Couleur"), and the list doubles as a translation
    #     worksheet where one text translated once applies to n keys.
    twin_groups = collections.defaultdict(list)
    for t in table:
        if t['key'] and t['text'].get(NATIVE_LANG, '').strip():
            twin_groups[t['text'][NATIVE_LANG]].append(t)
    twins, twins_split, twin_keys = [], 0, 0
    for native, ts in sorted(twin_groups.items()):
        if len(ts) < 2:
            continue
        twin_keys += len(ts)
        split = []
        for lang in [l for l in langs if l != NATIVE_LANG and l not in DERIVED]:
            said = sorted({x['text'].get(lang, '') for x in ts if x['text'].get(lang, '').strip()})
            if len(said) > 1:
                split.append('%s : %s' % (lang, ' / '.join(said)))
        if split:
            twins_split += 1
        twins.append((native, len(ts), chr(10).join(split),
                      ', '.join(sorted(x['key'] for x in ts))))
    twins.sort(key=lambda r: (not r[2], -r[1], r[0]))     # the diverging groups first

    # ---------------------------------------------------------------- report
    os.makedirs(OUT_DIR, exist_ok=True)
    out = os.path.join(OUT_DIR, 'i18n_keys_%s.xlsx' % datetime.datetime.now().strftime('%Y%m%d_%H%M'))
    wb = Workbook()
    ws = wb.active
    ws.title = 'Summary'
    summary = [('Keys in the table', len(keys)), ('Languages', ', '.join(langs)),
               ('Literal keys in the code', len(literal_uses)), ('Dynamic prefixes', len(prefixes)),
               ('Localized forms', len(form_csn)), ('Keys derived from the forms', len(derived)),
               ('MISSING (the code raises)', len(missing)), ('Orphan candidates', len(orphans)),
               ('Reached by the weak way only', sum(1 for v in reach.values() if v.startswith('WEAK'))),
               ('Mandatory captions without a key (static)', len(form_gaps)),
               ('Content flags', len(content)),
               ('  per language', ', '.join('%s %d' % x for x in sorted(collections.Counter(c[2] for c in content).items()))),
               ('Structure flags', len(structure)),
               ('Groups of keys sharing a native text', len(twins)),
               ('  keys concerned', twin_keys),
               ('  of which a target language diverges', twins_split)]
    for r in summary:
        ws.append(r)
    sheets = [
        ('Missing', ['Key', 'Modules'], [(k, ', '.join(sorted(literal_uses[k]))) for k in missing]),
        ('Orphans', ['Row', 'Key', '1036', '1033'],
         [(t['row'], t['key'], t['text'].get('1036', ''), t['text'].get('1033', '')) for t in orphans]),
        ('Forms', ['Module', 'Control', 'Type', 'Expected key', 'NoLoc nearby in the .frx'], form_gaps),
        ('Weakly reached', ['Key', '1036', '1033'],
         [(t['key'], t['text'].get('1036', ''), t['text'].get('1033', '')) for t in table if reach.get(t['key'], '').startswith('WEAK')]),
        ('Content', ['Row', 'Key', 'Language', 'Flag', '1036', 'Text'], content),
        ('Twin texts', ['Native text', 'Keys', 'Target language not uniform', 'The keys'], twins),
        ('Structure', ['Row', 'Key', 'Flag'], structure),
        ('Prefixes', ['Prefix', 'Modules', 'Keys covered'],
         [(p, ', '.join(sorted(m)), sum(1 for k in keys if k.startswith(p))) for p, m in sorted(prefixes.items())]),
        ('Reached', ['Key', 'How'], sorted(reach.items())),
    ]
    for title, head, data in sheets:
        w = wb.create_sheet(title)
        w.append(head)
        for c in w[1]:
            c.font = Font(bold=True)
        for d in data:
            w.append(list(d))
    wb.save(out)
    for s in summary:
        print('%-45s %s' % s)
    print('report : %s' % out)


if __name__ == '__main__':
    main()
