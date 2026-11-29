# Bengali Excel Management Suite (BEMS)

One Excel workbook — two complete systems (Personal Finance + Student Management),
built for **Microsoft Excel 2007 on Windows 7**. Bengali UI, English technical
labels, no modern-Excel dependencies.

## Files

```
dist/Bengali_Excel_Management_Suite.xlsm        ← authoritative application (VBA)
dist/Bengali_Excel_Management_Suite.xlsx        ← macro-free copy (all formulas)
demo/Bengali_Excel_Management_Suite_DEMO.xlsm   ← fictional demo data
demo/Bengali_Excel_Management_Suite_DEMO.xlsx
vba/*.bas, vba/ThisWorkbook.cls                 ← VBA source (13 modules)
docs/ARCHITECTURE.md                            ← architecture report
docs/USER_MANUAL_BN.md                          ← Bengali step-by-step manual
docs/QA_REPORT.md                               ← honest QA report + test checklist
tools/                                          ← reproducible build pipeline
```

## Rebuild from source

```bash
pip install openpyxl oletools
python3 tools/build_workbook.py --demo
python3 tools/validate_workbook.py
```

The build compiles the 13 VBA sources into a genuine MS-OVBA `vbaProject.bin`
(`tools/make_vba_bin.py`, no Windows required) and injects it into the workbook
zip. The validator re-opens both files, scans every formula for banned/modern
functions and unresolved names, extracts all VBA with olevba and verifies a
byte-perfect round-trip against the sources.

## First open (end user)

1. Open the `.xlsm` → click **Enable Content** so the buttons work.
2. Start at HOME → APP_SETTINGS → fill institution info, session, policies.
3. Read `docs/USER_MANUAL_BN.md` (also mirrored in the USER_GUIDE sheet).
4. Take a backup (HOME → MAKE BACKUP) before large data-entry sessions.

## Honesty note

The build sandbox has no copy of Excel, so formulas and VBA were verified
statically (openpyxl re-open, function whitelist scan, name resolution, olevba
extraction, byte round-trip) — not recalculated in live Excel 2007. See
`docs/QA_REPORT.md` §6 for the 19-step user-side smoke test checklist.
