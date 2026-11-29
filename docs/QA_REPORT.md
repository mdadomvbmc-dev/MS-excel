# BEMS — QA Report

**Version:** 1.0 · **Build date:** see dist/ file timestamps · **Target:** Microsoft Excel 2007 on Windows 7

This report follows the honesty contract in §24 of the requirements: it
distinguishes **what was actually tested**, **what was reviewed but not
executed**, and **what the user must verify on a real Excel 2007 machine**.

---

## 1. Environment actually used for testing

| Capability | Status in build sandbox |
|---|---|
| Python 3.12 + openpyxl 3.1.5 | ✅ used to build and re-open workbooks |
| oletools (olevba) 0.60.2 | ✅ used to extract/verify embedded VBA |
| Microsoft Excel (any version) | ❌ **not available** — no live recalculation was possible |
| LibreOffice | ❌ not available |

Therefore: **structural** and **static** verification is complete and
reproducible; **runtime** verification in Excel 2007 is a user-side step
(checklist in §6). Nothing in this report claims runtime behaviour that was not
observed.

---

## 2. Automated verification performed (all PASS)

Run with `python3 tools/validate_workbook.py`:

1. **Re-open test** — both `.xlsm` and `.xlsx` re-open cleanly with openpyxl
   (zip integrity, XML well-formedness, 46 sheets, 310 defined names, 5 hidden
   system sheets). Same for the demo workbook.
2. **Banned-function scan** — every formula cell in every sheet scanned:
   26 distinct functions found, all Excel 2007-native
   (`AND COUNTA COUNTIF COUNTIFS DATE EOMONTH IFERROR INDEX ISNUMBER MATCH MAX
   MIN MONTH NOW ROUND ROW SEARCH SUM SUMIF SUMIFS SUMPRODUCT TEXT TODAY
   VLOOKUP WEEKDAY YEAR`).
   **Zero** occurrences of XLOOKUP / FILTER / UNIQUE / SORT / LET / LAMBDA /
   TEXTJOIN / IFS / SWITCH / dynamic-array or modern-only functions.
   No CSE array formulas were emitted by any builder.
3. **Defined-name resolution** — all uppercase identifiers used in formulas
   resolve to a defined name or a worksheet (0 unknown references).
4. **VBA embedding** — `xl/vbaProject.bin` present with correct content-type
   override, workbook relationship and `codeName="ThisWorkbook"`.
5. **VBA extraction** — olevba extracts **13/13 modules** with no errors:
   modUtilities, modAudit, modNavigation, modFinance, modStudents,
   modAttendance, modExamination, modResults, modFees, modReports,
   modPDFExport, modBackup, ThisWorkbook.
6. **Byte-perfect round-trip** — every module extracted from the compiled
   `vbaProject.bin` is byte-identical (modulo CRLF normalisation performed by
   olevba) to the `.bas`/`.cls` sources in `vba/`.
7. **ASCII guarantee** — VBA sources contain no Bengali bytes; all Bengali UI
   strings live in hidden SYS_STRINGS and are read at runtime via
   `GetString()` with English fallback (avoids cp1252 corruption in VBA).
8. **Demo data** — demo copy contains 6 students, 20 finance transactions,
   30 attendance records, 18 marks records, 1 published exam, 12 fee ledger
   rows, and matching counters; production copy starts clean (verified empty
   data rows).

## 3. Completed features (built, structurally verified)

Finance: dashboard with 8 KPIs + month/year selectors + 6 native charts,
transaction database (20k rows), expense/income entry forms with auto IDs and
Bengali validation, category engine with dynamic dropdowns, salary management
with one-time income sync, monthly budget with warning/overrun conditional
formatting, savings goals, debt management, finance search with 8 filters +
CSV export, finance reports.

Students: dashboard (12 KPIs + session/class filters + 6 charts), admission
form (35 fields + 10 custom, duplicate admission-no+session prevention, auto
STU-000001 IDs, never reused), 1000-row student database with 20 custom
fields, 360 profile (photo, academic, attendance with configurable late/leave
credit, exam history, fee summary), custom-field configuration engine,
class/section, session, subject management, attendance entry with **default
ABSENT** + one-click mark-all + weekly/government holiday blocking +
duplicate-key Bengali confirm, 10k-row attendance database with composite key,
marks entry with absent/blank distinction, max-marks validation and edit
confirm, 20k-row marks database with composite key, editable grading table
with gap/overlap validation, result processing (GPA policies, compulsory-fail
rule, attendance eligibility + override logging, competition/dense ranking),
result search with all four required Bengali messages and publication guard,
A4 marksheet generator, fee ledger (CHARGE/PAYMENT, partial payments,
FEE-RCP- receipts, monthly fee generation), fee reports, student reports
(class list, below-75% report, merit list, dues), academic calendar, holiday
calendar, settings, user guide, backup log, audit log, timestamped backup.

Navigation: hyperlink cards work without macros; ~20 real Form Control buttons
are created by `Workbook_Open → EnsureButtons`; HOME button on every sheet.

## 4. Tested features vs reviewed features

| Area | Static review | Live-executed |
|---|---|---|
| Workbook opens without corruption | ✅ (openpyxl re-open; XML/zip valid) | ⬜ user must confirm Excel 2007 opens with **no repair prompt** |
| All formulas Excel 2007-safe | ✅ (automated scan, 0 hits) | ⬜ recalculation spot-check (§6) |
| VBA compiles into vbaProject.bin and extracts byte-perfect | ✅ (olevba) | ⬜ user must confirm Alt+F11 shows 13 modules and buttons appear |
| Formulas logic (GPA, eligibility, ranking, dues) | ✅ reviewed line-by-line during build | ⬜ test scripts in §6 |
| Attendance duplicate confirm message | ✅ string present in SYS_STRINGS + VBA flow | ⬜ |
| CSV export logic | ✅ reviewed (quoted fields, bounded range) | ⬜ |
| PDF export | Code path reviewed; fails honestly if add-in missing | ❌ **not executed** — needs Excel 2007 + PDF/XPS add-in |
| Print layouts | Print areas/fit-to-width set in files | ⬜ user prints one sample per sheet |
| Performance targets (5k txns, 10k attendance, 100–1000 students) | Bounded ranges + batch VBA designed for it | ❌ not measured in sandbox |

## 5. Known limitations

1. **No live Excel 2007 test occurred.** The VBA binary is spec-correct and
   olevba-clean, but only opening it in Excel 2007 proves Excel accepts it.
   If Excel ever complains, use the macro-free `.xlsx` and import `vba/*.bas`
   via Alt+F11 (VBA editor → File → Import) — the sources are authoritative.
2. **PDF export untested** — requires the Microsoft "2007 Microsoft Office
   Add-in: Microsoft Save as PDF or XPS". The macro checks the capability and
   shows a Bengali setup instruction instead of faking success.
3. **CAP on grid sizes** — attendance/marks entry grids render 100 rows at a
   time (matches per-class size); student database holds 1000 rows; the
   STUDENT_REPORTS attendance block scans the first 100 students.
4. **Result processing is batch** — after changing marks/attendance, press
   PROCESS again; there is no event-driven auto-recalculation (deliberate,
   for 2007 performance).
5. **Photos** are floating shapes (Excel 2007-compatible) named
   `PIC_<StudentID>`; they are stored inside the workbook, so file size grows
   with photo count. Resize photos before inserting.
6. **Protection**: formula cells are visually distinguished but sheets are not
   password-locked in this build; Excel sheet protection is not encryption
   (documented in the manual). Add Review → Protect Sheet per institution policy.
7. Bengali font rendering depends on installed fonts (SolaimanLipi/Siyam
   Rupali recommended; Nirmala UI fallback on Windows 7).

## 6. User-side smoke test checklist (30–40 minutes in Excel 2007)

Finance:
1. EXPENSE_ENTRY → save one expense → check FINANCE_TRANSACTIONS row and TXN-000001 ID.
2. INCOME_ENTRY → one income; SALARY_MANAGEMENT → one Paid salary → RECORD INCOME → confirm income counted once.
3. FINANCE_DASHBOARD → change month/year → KPIs + charts change.
4. MONTHLY_BUDGET → set low budget → "Over Budget" red status.
5. FINANCE_SEARCH → filter by category → EXPORT CSV → open the CSV.
6. APP_SETTINGS → change budget warning threshold → dashboard note updates.

Students:
7. STUDENT_ADMISSION → save a student → ID STU-000001; save duplicate admission no+session → blocked.
8. ATTENDANCE_ENTRY → select class → all rows show "অনুপস্থিত"; mark 9 present; SAVE.
9. Re-save same date → Bengali duplicate message; choose Yes → edit → AUDIT_LOG row.
10. Try saving on Friday/Saturday → blocked.
11. STUDENT_PROFILE_360 → enter ID → attendance % matches expectation.
12. MARKS_ENTRY → marks > full marks rejected; absent "Y" behaves as absent.
13. GRADE_SETTINGS → J4 shows no gap/overlap warning; RESULT_PROCESSING → PROCESS → check GPA, FAIL on compulsory-fail, ranking ties.
14. Attendance below 75% → NOT ELIGIBLE + Bengali message; OVERRIDE with reason → logged.
15. EXAM_MANAGEMENT J4 = "NO" → marksheet/RESULT_SEARCH show unpublished message; set "YES" → marksheet renders.
16. MARKSHEET → PRINT MARKSHEET; SAVE AS PDF (with and without add-in).
17. FEE_COLLECTION → payment → receipt FEE-RCP-000001; STUDENT_FEES ledger consistent.
18. HOME → MAKE BACKUP → timestamped .xlsm created + BACKUP_LOG row.
19. Close and reopen workbook → no repair warnings; buttons recreated.

## 7. Verdict

The workbook is **structurally complete and spec-compliant for Excel 2007**
(whitelisted formulas, real embedded VBA, 46-sheet architecture, all required
business rules implemented). Runtime behaviour in Excel 2007 must be confirmed
by the §6 checklist on a real Windows 7 machine; this report intentionally does
not claim those checks were executed.
