# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
"""Transliterates Greek to Latin (ELOT 743 / ISO 843) and Bulgarian to Latin (the official Bulgarian
system of 2009, used for passports and road signs).

The library writes Bulgarian and Greek in the Latin alphabet, and this module is the table that produced
those values : any Bulgarian or Greek text added to the library must go through it, and its table must not
drift. The transliteration is mechanical rather than based on usual exonyms, so that it stays reproducible.

Only the runs written in the source alphabet are converted ; Latin text quoted inside (Graubünden, NUTS,
LAEA) passes through untouched, diacritics included.

Usage : python translit.py replays eight values read in the delivered library, plus three built cases,
and writes the result to translit_check.txt in the current folder.
"""
import re
import unicodedata

_WORD = re.compile(r'[^\W\d_]+')

GR_DIGRAPHS = [
    ('ου', 'ou'), ('αυ', 'av'), ('ευ', 'ev'),
    ('μπ', 'b'), ('ντ', 'nt'), ('γκ', 'gk'),
    ('τσ', 'ts'), ('τζ', 'tz'), ('γγ', 'ng'),
]
GR = {
    'α': 'a', 'β': 'v', 'γ': 'g', 'δ': 'd', 'ε': 'e', 'ζ': 'z',
    'η': 'i', 'θ': 'th', 'ι': 'i', 'κ': 'k', 'λ': 'l', 'μ': 'm',
    'ν': 'n', 'ξ': 'x', 'ο': 'o', 'π': 'p', 'ρ': 'r', 'ς': 's',
    'σ': 's', 'τ': 't', 'υ': 'y', 'φ': 'f', 'χ': 'ch', 'ψ': 'ps',
    'ω': 'o',
}
BG = {
    'а': 'a', 'б': 'b', 'в': 'v', 'г': 'g', 'д': 'd', 'е': 'e',
    'ж': 'zh', 'з': 'z', 'и': 'i', 'й': 'y', 'к': 'k', 'л': 'l',
    'м': 'm', 'н': 'n', 'о': 'o', 'п': 'p', 'р': 'r', 'с': 's',
    'т': 't', 'у': 'u', 'ф': 'f', 'х': 'h', 'ц': 'ts', 'ч': 'ch',
    'ш': 'sh', 'щ': 'sht', 'ъ': 'a', 'ь': 'y', 'ю': 'yu', 'я': 'ya',
}


def has_greek(s):
    return any('Ͱ' <= c <= 'Ͽ' for c in s or '')


def has_cyrillic(s):
    return any('Ѐ' <= c <= 'ӿ' for c in s or '')


def _strip_accents(s):
    """Removes every combining mark after NFD decomposition : Greek accents and diaeresis are not
    transliterated (ELOT 743). Called on a Greek run only, never on the whole string."""
    return unicodedata.normalize(
        'NFC', ''.join(ch for ch in unicodedata.normalize('NFD', s)
                       if unicodedata.category(ch) != 'Mn'))


def _apply(s, table, digraphs=()):
    low = s.lower()
    for a, b in digraphs:
        low = low.replace(a, b)
    out = []
    for ch in low:
        out.append(table.get(ch, ch))
    res = ''.join(out)
    # restore the capital of each source word. A word is a run of letters : it may follow a quote, a
    # bracket, a hyphen or a line break as well as a space
    capitals = [w[0].isupper() for w in _WORD.findall(s)]
    if len(capitals) != len(_WORD.findall(res)):
        raise ValueError('the words of the source and of the result do not match : %r' % s)
    capital = iter(capitals)
    return _WORD.sub(lambda m: m.group()[0].upper() + m.group()[1:] if next(capital) else m.group(), res)


def _by_runs(s, belongs, convert):
    """Splits the string into runs by whether the letters belong to the source alphabet, and converts
    those runs only. Spaces and punctuation join the current run, so that the word-by-word case
    restoration stays aligned."""
    if not s:
        return s
    out, buf, in_src = [], [], None
    for ch in s:
        this = belongs(ch) if ch.isalpha() else in_src
        if in_src is None:
            in_src = this if this is not None else False
        if this is not None and this != in_src:
            out.append(convert(''.join(buf)) if in_src else ''.join(buf))
            buf, in_src = [], this
        buf.append(ch)
    out.append(convert(''.join(buf)) if in_src else ''.join(buf))
    return ''.join(out)


def greek(s):
    """Transliterates Greek to Latin ; Latin runs pass through untouched, diacritics included."""
    return _by_runs(s, lambda c: 'Ͱ' <= c <= 'Ͽ',
                    lambda seg: _apply(_strip_accents(seg), GR, GR_DIGRAPHS))


def bulgarian(s):
    """Transliterates Bulgarian to Latin ; Latin runs pass through untouched."""
    return _by_runs(s, lambda c: 'Ѐ' <= c <= 'ӿ', lambda seg: _apply(seg, BG))


#: LCID -> transliterator : the entry point a generator uses.
BY_LCID = {'1026': bulgarian, '1032': greek}


if __name__ == '__main__':
    # The eight values are read in the delivered library : a mismatch means the table has drifted
    # and new text would no longer match the delivered data.
    CASES = [
        (bulgarian, 'Организация на обединените нации', 'Organizatsiya na obedinenite natsii'),
        (bulgarian, 'Световна търговска организация', 'Svetovna targovska organizatsiya'),
        (bulgarian, 'Международна агенция за атомна енергия',
         'Mezhdunarodna agentsiya za atomna energiya'),
        (greek, 'Οργανισμός Ηνωμένων Εθνών', 'Organismos Inomenon Ethnon'),
        (greek, 'Παγκόσμιος Οργανισμός Εμπορίου', 'Pagkosmios Organismos Eboriou'),
        (greek, 'Διεθνής Οργανισμός Ατομικής Ενέργειας',
         'Diethnis Organismos Atomikis Energeias'),
        (greek, 'Αφρική', 'Afriki'),
        (greek, 'Αυστραλία και Νέα Ζηλανδία', 'Avstralia kai Nea Zilandia'),
        # a Latin proper name quoted in a Greek text keeps its diacritics
        (greek, 'Κόσμος (« Graubünden / Grigioni »)', 'Kosmos (« Graubünden / Grigioni »)'),
        # a capital that follows a quote, a bracket or a line break
        (greek, 'κλικ στο «Αποθήκευση»\n(Ναι)', 'klik sto «Apothikevsi»\n(Nai)'),
        (bulgarian, 'бутон „Запис“ (Да)', 'buton „Zapis“ (Da)'),
    ]
    lines, ok = [], 0
    for fn, src, expect in CASES:
        got = fn(src)
        good = got == expect
        ok += good
        lines.append('%-7s %s' % ('OK' if good else 'ECART', expect))
        if not good:
            lines.append('        obtenu  ' + got)
    print('\n'.join(lines))
    print('%d/%d' % (ok, len(CASES)))
    if ok != len(CASES):
        raise SystemExit('the transliteration table has drifted')
