#!/usr/bin/env python
# -*- coding: utf-8 -*-
# ******************************************************************************
# MapeXlsm project - (c) B. Chevrier
# SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
# Licensed under the MapeXlsm License 1.1
# https://mapexlsm.fr/licence
# Third-party notices : see the NOTICE file
# ******************************************************************************
# lint_vba.py - static analysis of dist/addin/vba with pyVBAanalysis 2.x ; writes an xlsx report.
#
# Usage :  python lint_vba.py [src_dir] [report.xlsx]
#          defaults : dist/addin/vba ; a timestamped report in _archives_dev/_lint_reports/ at the project root,
#          outside the repository.
#
# Report tabs :
#   Structural      real parse defects (truncated file, unterminated string). Normally empty, since
#                   the project compiles in the VBE.
#   Signal          reliable linter rules (arguments, read-only members, Set, missing function
#                   return). Every line deserves a look.
#   To review       undeclared / member-not-found with no known cause attached.
#   Linter noise    known gaps of pyvbaanalysis 2.0.0 on this project :
#                   - a Public Enum declared in a class is not lifted to the project namespace, so
#                     every pe* member is "undeclared" ; the Note column names the owning module ;
#                   - a comment ending with " _" continues on the next line in the VBE, but the
#                     linter reads that line as code -> false statement-outside-procedure /
#                     option-after-declaration / unbalanced-parens / unknown-call, sometimes at
#                     offset lines ;
#                   - the single-line "If x Then y" is missegmented -> false set-required /
#                     readonly-member-assignment ("'If ..." message), false "Is Nothing" guards,
#                     unseen return assignments ;
#                   - Dim/Private ... As New is not modelled -> false object-variable-not-set ;
#                   - F(key) on a 0-argument function calls the default member of the return
#                     value (legal VBA) -> false argument-count "expected 0 got 1" ;
#                   - the typed default member Item(key) (Attribute X.VB_UserMemId = 0) is not
#                     followed -> Collection(key).Member raises a false member-not-found ;
#                   - a constant passed ByRef is legal (temporary copy) -> false
#                     byref-argument-type-mismatch on the c* constants ;
#                   - a declaring ReDim is legal under Option Explicit ;
#                   - the Load / Unload / Line Input statements are read as variables.
#   Context noise   names defined outside dist/addin/vba : ThisWorkbook (the Maps property lives in
#                   the document module), form controls (defined in the binary .frx), MSForms/Office
#                   constants (fm*/xl*/mso*/vb*), Application.* late binding, dynamic Excel objects
#                   (Selection / Active*), and the third-party module gpcDictionary.
# Summary : counts per rule and per module. After fixing a Structural line, rerun : an unreadable
# module breaks its indexing and produces noise in every module that uses it.
import sys, os, glob, time, datetime, collections, re

import pyvbaanalysis as p
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# defaults are relative to this script's folder (dist/scripts/dev/) : the source tree is dist/addin/vba,
# reports land in _archives_dev/_lint_reports/ at the project root, outside the repository
_HOME = os.path.dirname(os.path.abspath(__file__))
SRC_DEFAULT = os.path.normpath(os.path.join(_HOME, "..", "..", "addin", "vba"))
OUT_DIR_DEFAULT = os.path.normpath(os.path.join(_HOME, "..", "..", "..", "_archives_dev", "_lint_reports"))
THIRD_PARTY = {"gpcdictionary"}
SIGNAL_CODES = {"argument-count", "argument-type-mismatch", "byref-argument-type-mismatch",
                "readonly-member-assignment", "missing-return-assignment", "unknown-call",
                "object-variable-not-set", "set-required"}
HOST_NAME_PREFIXES = ("fm", "mso", "xl", "vb")
HOST_MEMBER_HINTS = ("excel.workbook.", "excel.application.", "msforms", ".controls")
CTRL_PREFIXES = ("chkbox", "cmbbox", "coptbt", "cmdbtn", "framec", "labl", "lstbox",
                 "listbox", "mltpg", "spnbtn", "txtbox", "tggl", "img", "txt", "spin",
                 "lbl", "lst", "fra", "labelc", "ctxbox", "opt", "cmb", "chk", "cmd",
                 "mpg", "btn")

QUOTED = re.compile(r"'([^']+)'")
ASNEW = re.compile(r"(?:Dim|Private|Public|Static)\s+(\w+)\s+As\s+New", re.IGNORECASE)
CONSTNAME = re.compile(r"^c[a-z][A-Z0-9_]")
ENUM_OPEN = re.compile(r"^\s*(Public\s+)?Enum\s+(\w+)", re.IGNORECASE)
ENUM_PRIVATE = re.compile(r"^\s*Private\s+Enum\s+", re.IGNORECASE)
ENUM_CLOSE = re.compile(r"^\s*End\s+Enum", re.IGNORECASE)
ENUM_MEMBER = re.compile(r"^\s*(\w+)\s*(=|'|$)")

def build_enum_index(sources):
    """member (lower) -> 'Module.EnumName' for every non-Private Enum of the project."""
    idx = {}
    for modlow, (base, txt, lines) in sources.items():
        in_enum = None
        for line in lines:
            if in_enum is None:
                if ENUM_PRIVATE.match(line):
                    in_enum = "!private"
                else:
                    m = ENUM_OPEN.match(line)
                    if m: in_enum = m.group(2)
            else:
                if ENUM_CLOSE.match(line):
                    in_enum = None
                elif in_enum != "!private":
                    m = ENUM_MEMBER.match(line)
                    if m and m.group(1).lower() not in ("rem",):
                        idx.setdefault(m.group(1).lower(),
                                       "%s.%s" % (base.rsplit(".", 1)[0], in_enum))
    return idx

def main():
    src = sys.argv[1] if len(sys.argv) > 1 else SRC_DEFAULT
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M")
    if len(sys.argv) > 2:
        out = sys.argv[2]
    else:
        os.makedirs(OUT_DIR_DEFAULT, exist_ok=True)
        out = os.path.join(OUT_DIR_DEFAULT, "lint_vba_%s.xlsx" % stamp)

    files = sorted(glob.glob(os.path.join(src, "*.cls")) +
                   glob.glob(os.path.join(src, "*.bas")) +
                   glob.glob(os.path.join(src, "*.frm")))
    if not files:
        print("No VBA file in", src); sys.exit(1)
    print("%d files in %s" % (len(files), src))

    # strict cp1252 : a file that does not decode is an encoding defect to report
    sources = {}
    encoding_rows = []
    frm_modules = set()
    for f in files:
        base = os.path.basename(f)
        mod = os.path.splitext(base)[0]
        if base.lower().endswith(".frm"): frm_modules.add(mod.lower())
        raw = open(f, "rb").read()
        try:
            txt = raw.decode("cp1252")
        except UnicodeDecodeError as e:
            encoding_rows.append((mod, base, str(e)))
            txt = raw.decode("cp1252", errors="replace")
        sources[mod.lower()] = (base, txt, txt.splitlines())

    enum_index = build_enum_index(sources)
    asnew_index = {ml: {m.group(1).lower() for m in ASNEW.finditer(txt)}
                   for ml, (b, txt, ls) in sources.items()}
    # classes with a typed default member Item (Attribute X.VB_UserMemId = 0) : the
    # linter types Collection(key) as the collection, so every Collection(key).Member
    # raises a false member-not-found on these classes
    dm_classes = {ml for ml, (b, txt, ls) in sources.items()
                  if re.search(r"Attribute\s+\w+\.VB_UserMemId\s*=\s*0", txt)}

    t0 = time.time()
    res = p.analyze_loose_files(files, whole_project=True)
    dt = time.time() - t0
    print("analysis in %.1f s" % dt)

    def classify(module, code, message, excerpt):
        modlow = module.lower()
        if modlow in THIRD_PARTY:
            return "Context noise", "third-party module (gpcDictionary)"
        if code in ("statement-outside-procedure", "unbalanced-parens",
                    "option-after-declaration"):
            return "Linter noise", "comment line-continuation not handled (linter gap)"
        if code == "unterminated-string":
            return "Structural", ""
        if code == "unknown-call" and excerpt.lstrip().startswith("'"):
            return "Linter noise", "comment line-continuation not handled (linter gap)"
        if code in ("set-required", "readonly-member-assignment") and "'if " in message.lower():
            return "Linter noise", "single-line If misparsed (linter gap)"
        if code == "object-variable-not-set":
            m = QUOTED.search(message)
            vn = (m.group(1).lower() if m else "")
            if vn in asnew_index.get(modlow, ()):
                return "Linter noise", "Dim As New auto-instantiation (not modelled)"
            if "is nothing then" in excerpt.lower():
                return "Linter noise", "single-line guard 'If Not X Is Nothing Then X...' not followed"
        if code == "missing-return-assignment":
            m = QUOTED.search(message)
            pn = (m.group(1) if m else "")
            if pn and sources.get(modlow) and re.search(
                    r"Then\s+%s\s*=" % re.escape(pn), sources[modlow][1], re.IGNORECASE):
                return "Linter noise", "return assigned inside a single-line If (not seen)"
        if code == "argument-count" and "expected 0 arguments, but got 1" in message:
            return "Linter noise", "F(key) = default-member call on the return value (legal VBA)"
        if code == "byref-argument-type-mismatch":
            m2 = re.search(r"but '(\w+)", message)
            if m2 and CONSTNAME.match(m2.group(1)):
                return "Linter noise", "constant passed ByRef : temporary copy, legal"
        if code in SIGNAL_CODES:
            return "Signal", ""
        if code == "undeclared-variable":
            m = QUOTED.search(message)
            name = (m.group(1) if m else "")
            nl = name.lower()
            if nl in enum_index:
                return "Linter noise", "CLASS-Enum member : " + enum_index[nl]
            if nl in ("unload", "load", "line"):
                return "Linter noise", "VBA statement read as a variable (Load / Unload / Line Input)"
            if nl.startswith(HOST_NAME_PREFIXES):
                return "Context noise", "host constant (" + name + ")"
            if modlow in frm_modules and nl.startswith(CTRL_PREFIXES):
                return "Context noise", "form control (binary .frx)"
            if sources.get(modlow) and re.search(
                    r"ReDim\s+(?:Preserve\s+)?%s\s*\(" % re.escape(name), sources[modlow][1], re.IGNORECASE):
                return "Linter noise", "declaring ReDim (legal under Option Explicit)"
            return "To review", ""
        if code == "member-not-found":
            ml = message.lower()
            if "excel.workbook." in ml:
                return "Context noise", "ThisWorkbook lives outside src/"
            if "'excel.shape.group'" in ml:
                return "Linter noise", "Shapes.Range(...).Group returns a ShapeRange (inference)"
            if "'excel.range.shaperange'" in ml:
                return "Linter noise", "Selection / dynamic object typed as Range (inference)"
            m3 = re.search(r"'(\w+)\.", message)
            if m3 and m3.group(1).lower() in dm_classes:
                return "Linter noise", "typed default member Item(key) not followed (" + m3.group(1) + ")"
            if ml.startswith("method or data member not found: 'excel.") and \
               re.search(r"(Selection|ActiveChart|ActiveSheet|ActiveWorkbook|ActiveCell)", excerpt):
                return "Context noise", "dynamic Excel object (Selection / Active*) misinferred"
            if any(h in ml for h in HOST_MEMBER_HINTS):
                return "Context noise", "host member / late binding"
            return "To review", ""
        return "To review", ""

    tabs = collections.OrderedDict((t, []) for t in
        ("Structural", "Signal", "To review", "Linter noise", "Context noise"))
    bycode = collections.Counter()
    bymodtab = collections.defaultdict(collections.Counter)

    for module, diags in res.items():
        srcinfo = sources.get(module.lower())
        for d in diags:
            if srcinfo:
                base, txt, lines = srcinfo
                ln, col = p.line_col(txt, d.span.start)
                excerpt = lines[ln - 1].strip()[:120] if 0 < ln <= len(lines) else ""
            else:
                base, ln, col, excerpt = "?", 0, 0, ""
            tab, note = classify(module, d.code, d.message, excerpt)
            tabs[tab].append((module, base, ln, col, d.code,
                              str(d.severity).split(".")[-1], d.message, excerpt, note))
            bycode[d.code] += 1
            bymodtab[module][tab] += 1

    for t in tabs:
        tabs[t].sort(key=lambda r: (r[0].lower(), r[2]))

    meta = p.rule_metadata_by_code()
    wb = openpyxl.Workbook()
    bold = Font(bold=True)
    fills = {"Structural": PatternFill("solid", start_color="F4CCCC"),
             "Signal": PatternFill("solid", start_color="FCE5CD"),
             "To review": PatternFill("solid", start_color="FFF2CC"),
             "Linter noise": PatternFill("solid", start_color="D9E2F3"),
             "Context noise": PatternFill("solid", start_color="EFEFEF")}

    ws = wb.active
    ws.title = "Summary"
    ws.append(["VBA lint - pyVBAanalysis %s" % getattr(p, "__version__", "?")])
    ws.append(["Source", src])
    ws.append(["Date", datetime.datetime.now().strftime("%Y-%m-%d %H:%M")])
    ws.append(["Files", len(files), "duration (s)", round(dt, 1)])
    ws.append(["Diagnostics", sum(len(v) for v in tabs.values())]
              + ["%s: %d" % (t, len(v)) for t, v in tabs.items()])
    ws.append([])
    ws.append(["ORDER : 1) Structural (normally empty - the project compiles) ; 2) Signal"])
    ws.append(["line by line ; 3) To review (human eye). The noise tabs are explained and"])
    ws.append(["normally ignorable. NB : the line numbers of diagnostics born from a parser"])
    ws.append(["derailment (comment continuation, single-line If) may be OFFSET."])
    ws.append([])
    hdr = ["Code", "Total", "Title", "Category", "VBE compile", "Confidence"]
    ws.append(hdr)
    for c in range(1, len(hdr) + 1): ws.cell(row=ws.max_row, column=c).font = bold
    for code, cnt in bycode.most_common():
        m = meta.get(code)
        ws.append([code, cnt,
                   getattr(m, "title", "") if m else "",
                   str(getattr(m, "category", "")).split(".")[-1] if m else "",
                   "yes" if m and getattr(m, "vbe_compile_equivalent", False) else "",
                   getattr(m, "confidence", "") if m else ""])
    ws.append([])
    ws.append(["Module", "Structural", "Signal", "To review", "Linter noise", "Context noise"])
    for c in range(1, 7): ws.cell(row=ws.max_row, column=c).font = bold
    for module in sorted(bymodtab, key=lambda m: (-bymodtab[m].get("Structural", 0),
                                                  -bymodtab[m].get("Signal", 0),
                                                  -sum(bymodtab[m].values()))):
        cn = bymodtab[module]
        ws.append([module] + [cn.get(t, 0) for t in tabs])
    if encoding_rows:
        ws.append([])
        ws.append(["NON-cp1252 FILES (encoding defect to fix) :"])
        for r in encoding_rows: ws.append(list(r))
    for col, w in enumerate((30, 10, 46, 14, 12, 10), start=1):
        ws.column_dimensions[get_column_letter(col)].width = w

    header = ["Module", "File", "Line", "Col", "Code", "Severity", "Message",
              "Source line", "Note"]
    widths = (24, 26, 7, 5, 26, 9, 70, 70, 40)
    for tabname, rows in tabs.items():
        w2 = wb.create_sheet(tabname)
        w2.append(header)
        for c in range(1, len(header) + 1):
            cell = w2.cell(row=1, column=c)
            cell.font = bold
            cell.fill = fills[tabname]
        for r in rows: w2.append(list(r))
        for col, wd in enumerate(widths, start=1):
            w2.column_dimensions[get_column_letter(col)].width = wd
        w2.freeze_panes = "A2"
        w2.auto_filter.ref = "A1:%s%d" % (get_column_letter(len(header)),
                                          max(len(rows) + 1, 2))

    wb.save(out)
    print("Report :", out)
    for t, v in tabs.items(): print("  %-15s %d" % (t, len(v)))

if __name__ == "__main__":
    main()
