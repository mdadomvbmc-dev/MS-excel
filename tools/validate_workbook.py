# -*- coding: utf-8 -*-
"""Post-build validation: reopen workbooks, scan formulas for banned
functions and undefined defined-name references, check olevba extraction."""

import os
import re
import sys
import glob
import zipfile
import subprocess

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DIST = os.path.join(ROOT, "dist")
DEMO = os.path.join(ROOT, "demo")

from openpyxl import load_workbook

BANNED = ["XLOOKUP", "FILTER", "UNIQUE", "SORTBY", "SORT", "LET", "LAMBDA",
          "TEXTJOIN", "IFS", "SWITCH", "SEQUENCE", "RANDARRAY", "BYROW",
          "BYCOL", "MAP", "REDUCE", "SCAN", "THUNK", "POWERQUERY", "TEXTSPLIT",
          "VSTACK", "HSTACK", "TAKE", "DROP", "TOCOL", "TOROW", "WRAPROWS",
          "CONCAT", "MAXIFS", "MINIFS"]

# Excel 2007 SheetJS-safe: functions allowed (substring guards below)
ALLOWED_SUBSTR = set()


def iter_formula_cells(wb):
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("="):
                    yield ws.title, c.coordinate, v


def defined_name_set(wb):
    try:
        return set(wb.defined_names.keys())
    except AttributeError:
        return set(dn.name for dn in wb.defined_names.definedName)


def check_workbook(path):
    print("=" * 70)
    print("FILE:", path, "(%.1f KB)" % (os.path.getsize(path) / 1024))
    wb = load_workbook(path)
    names = defined_name_set(wb)
    print("Sheets: %d | Defined names: %d" % (len(wb.sheetnames), len(names)))
    hidden = [s.title for s in wb.worksheets if s.sheet_state != "visible"]
    print("Hidden sheets:", ", ".join(hidden) or "(none)")

    banned_hits = []
    fn_re = re.compile(r"([A-Z][A-Z0-9\.]{2,})\s*\(")
    name_re = re.compile(r"\b([A-Z][A-Z_0-9]{2,})\b")
    cellref_re = re.compile(r"^\$?[A-Z]{1,3}\$?[0-9]+$")
    sheet_titles = set(wb.sheetnames)
    funcs_used = set()
    unknown_names = {}

    for sheet, coord, fx in iter_formula_cells(wb):
        for m in fn_re.findall(fx):
            funcs_used.add(m)
        for b in BANNED:
            if re.search(r"\b%s\s*\(" % b, fx):
                banned_hits.append((sheet, coord, b))
        # names referenced (uppercase identifiers not followed by "(")
        stripped = fn_re.sub(" ", fx)
        stripped = re.sub(r'"[^"]*"', " ", stripped)
        for m in name_re.findall(stripped):
            if m in ("TRUE", "FALSE", "N", "Y") or cellref_re.match(m):
                continue
            if m in names or m in sheet_titles:
                continue
            unknown_names.setdefault(m, []).append("%s!%s" % (sheet, coord))

    print("Functions used (%d):" % len(funcs_used), ", ".join(sorted(funcs_used)))
    if banned_hits:
        print("!! BANNED FUNCTION HITS (%d):" % len(banned_hits))
        for s, c, b in banned_hits[:20]:
            print("   %s!%s -> %s" % (s, c, b))
    else:
        print("OK: no banned functions found.")
    if unknown_names:
        print("!! POSSIBLE UNDEFINED NAMES (%d distinct):" % len(unknown_names))
        for k in sorted(unknown_names):
            print("   %-20s x%-3d  e.g. %s" % (k, len(unknown_names[k]), unknown_names[k][0]))
    else:
        print("OK: all uppercase identifiers resolve to defined names or sheets.")
    return len(banned_hits) == 0 and not unknown_names


def check_vba(path):
    print("-" * 70)
    print("VBA check:", path)
    with zipfile.ZipFile(path) as z:
        has = "xl/vbaProject.bin" in z.namelist()
    print("vbaProject.bin present:", has)
    r = subprocess.run([sys.executable, "-m", "oletools.olevba", path],
                       capture_output=True, text=True)
    out = r.stdout
    mods = re.findall(r"VBA MACRO (.+)", out)
    errs = len(re.findall(r"(?i)^\s*(error|an unexpected exception)", out, re.M))
    print("Modules extracted: %d" % len(mods))
    for m in mods:
        print("   ", m.strip())
    roundtrip = vba_roundtrip(path)
    print("Source round-trip:", "PASS" if roundtrip else "FAIL")
    return has and len(mods) == 13 and errs == 0 and roundtrip


def _expected_source(name, kind, src):
    lines = []
    if kind == "std":
        lines.append('Attribute VB_Name = "%s"' % name)
    else:
        lines.extend([
            'Attribute VB_Name = "%s"' % name,
            'Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"',
            'Attribute VB_GlobalNameSpace = False',
            'Attribute VB_Creatable = False',
            'Attribute VB_PredeclaredId = True',
            'Attribute VB_Exposed = True',
            'Attribute VB_TemplateDerived = False',
            'Attribute VB_Customizable = True',
        ])
    lines.append(src.replace("\r\n", "\n").rstrip("\n"))
    return "\r\n".join(lines) + "\r\n"


def vba_roundtrip(path):
    from oletools.olevba import VBA_Parser
    vp = VBA_Parser(path)
    mods = {}
    for (_f, _s, vname, code) in vp.extract_all_macros():
        mods[vname] = code
    ok = True
    for p in sorted(glob.glob(os.path.join(ROOT, "vba", "*.bas"))):
        base = os.path.splitext(os.path.basename(p))[0]
        src = open(p, encoding="ascii").read()
        if mods.get(base + ".bas", "") != _expected_source(base, "std", src):
            ok = False
            print("   round-trip DIFF:", base)
    p = os.path.join(ROOT, "vba", "ThisWorkbook.cls")
    src = open(p, encoding="ascii").read()
    if mods.get("ThisWorkbook.cls", "") != _expected_source("ThisWorkbook", "doc", src):
        ok = False
        print("   round-trip DIFF: ThisWorkbook")
    return ok and len(mods) == 13


def main():
    ok = True
    for f in ("Bengali_Excel_Management_Suite.xlsm",
              "Bengali_Excel_Management_Suite.xlsx"):
        p = os.path.join(DIST, f)
        if os.path.exists(p):
            ok = check_workbook(p) and ok
        else:
            print("MISSING:", p)
            ok = False
    xlsm = os.path.join(DIST, "Bengali_Excel_Management_Suite.xlsm")
    ok = check_vba(xlsm) and ok
    demo_xlsm = os.path.join(DEMO, "Bengali_Excel_Management_Suite_DEMO.xlsm")
    if os.path.exists(demo_xlsm):
        ok = check_workbook(demo_xlsm) and ok
        ok = check_vba(demo_xlsm) and ok
    print("=" * 70)
    print("VALIDATION:", "PASS" if ok else "FAIL")
    sys.exit(0 if ok else 1)


if __name__ == "__main__":
    main()
