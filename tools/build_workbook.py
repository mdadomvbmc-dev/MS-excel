# -*- coding: utf-8 -*-
"""Assemble Bengali_Excel_Management_Suite workbook (.xlsx + .xlsm + demo).

Usage:
    python3 build_workbook.py            # production .xlsx + .xlsm
    python3 build_workbook.py --demo     # also build demo copy with fictional data
"""

import os
import sys
import zipfile
import datetime

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)

from openpyxl import Workbook  # noqa: E402

import wb_helpers as H  # noqa: E402
import wb_finance as F1  # noqa: E402
import wb_finance2 as F2  # noqa: E402
import wb_students as S1  # noqa: E402
import wb_students2 as S2  # noqa: E402
import wb_students3 as S3  # noqa: E402
import wb_students4 as S4  # noqa: E402
import wb_students5 as S5  # noqa: E402
import wb_students6 as S6  # noqa: E402
from make_vba_bin import build_vba_project  # noqa: E402

OUT_DIR = os.path.join(ROOT, "dist")
VBA_DIR = os.path.join(ROOT, "vba")
DEMO_DIR = os.path.join(ROOT, "demo")

STANDARD_MODULES = [
    "modUtilities", "modAudit", "modNavigation", "modFinance", "modStudents",
    "modAttendance", "modExamination", "modResults", "modFees", "modReports",
    "modPDFExport", "modBackup",
]

SHEET_ORDER = [
    "HOME", "APP_SETTINGS", "USER_GUIDE", "BACKUP_LOG", "AUDIT_LOG",
    "FINANCE_DASHBOARD", "FINANCE_TRANSACTIONS", "INCOME_ENTRY", "EXPENSE_ENTRY",
    "SALARY_MANAGEMENT", "OTHER_INCOME", "EXPENSE_CATEGORIES", "INCOME_CATEGORIES",
    "MONTHLY_BUDGET", "SAVINGS_GOALS", "DEBT_MANAGEMENT", "FINANCE_REPORTS",
    "FINANCE_SEARCH",
    "STUDENT_DASHBOARD", "STUDENT_ADMISSION", "STUDENT_DATABASE",
    "STUDENT_PROFILE_360", "STUDENT_CUSTOM_FIELDS", "CLASS_SECTION",
    "ACADEMIC_SESSION", "SUBJECT_MANAGEMENT", "ATTENDANCE_ENTRY",
    "ATTENDANCE_DATABASE", "HOLIDAY_CALENDAR", "EXAM_MANAGEMENT", "MARKS_ENTRY",
    "MARKS_DATABASE", "GRADE_SETTINGS", "RESULT_PROCESSING", "RESULT_SEARCH",
    "MARKSHEET", "STUDENT_FEES", "FEE_COLLECTION", "FEE_REPORTS",
    "STUDENT_REPORTS", "ACADEMIC_CALENDAR",
    "DASH_STAGE", "STU_STAGE", "SYS_STRINGS", "SYS_COUNTERS", "SYS_LISTS",
]


def assemble_workbook():
    wb = Workbook()
    default = wb.active
    stage = F1.build_dash_stage(wb)
    F1.build_finance_dashboard(wb, stage)
    F1.build_app_settings(wb)
    F1.build_finance_transactions(wb)
    F2.build_expense_categories(wb)
    F2.build_income_categories(wb)
    F2.build_expense_entry(wb)
    F2.build_income_entry(wb)
    F2.build_salary_management(wb)
    F2.build_other_income(wb)
    F2.build_monthly_budget(wb)
    F2.build_savings_goals(wb)
    F2.build_debt_management(wb)
    F2.build_finance_reports(wb)
    F2.build_finance_search(wb)
    S2.build_student_dashboard(wb)
    S1.build_student_admission(wb)
    S1.build_student_database(wb)
    S2.build_student_profile(wb)
    S1.build_student_custom_fields(wb)
    S1.build_class_section(wb)
    S1.build_academic_session(wb)
    S1.build_subject_management(wb)
    S2.build_attendance_entry(wb)
    S2.build_attendance_database(wb)
    S2.build_holiday_calendar(wb)
    S3.build_exam_management(wb)
    S3.build_marks_entry(wb)
    S3.build_marks_database(wb)
    S3.build_grade_settings(wb)
    S3.build_result_processing(wb)
    S3.build_result_search(wb)
    S4.build_marksheet(wb)
    S4.build_student_fees(wb)
    S4.build_fee_collection(wb)
    S4.build_fee_reports(wb)
    S6.build_student_reports(wb)
    S4.build_academic_calendar(wb)
    S5.build_user_guide(wb)
    S5.build_backup_log(wb)
    S5.build_audit_log(wb)
    S5.build_sys_sheets(wb)
    S5.build_home(wb)
    wb.remove(default)

    _define_finance_names(wb)

    wb.properties.title = "Bengali Excel Management Suite"
    wb.properties.creator = "BEMS Build Tool"
    wb.properties.description = ("Personal Finance & Student Management System "
                                 "- Excel 2007 compatible")
    order = {n: i for i, n in enumerate(SHEET_ORDER)}
    wb._sheets.sort(key=lambda s: order.get(s.title, 999))
    wb.active = 0
    return wb


def _define_finance_names(wb):
    """TXN_* and BUDGET_* workbook-level names referenced by dashboard,
    search, budget and VBA modules."""
    txn_cols = {
        "TXN_ID": "A", "TXN_DATE": "B", "TXN_TYPE": "C", "TXN_CAT": "D",
        "TXN_SUB": "E", "TXN_DESC": "F", "TXN_PAY": "G", "TXN_AMT": "H",
        "TXN_NOTE": "I", "TXN_SRC": "J", "TXN_MONTH": "K", "TXN_YEAR": "L",
    }
    for n, L in txn_cols.items():
        H.define_name(wb, n, "FINANCE_TRANSACTIONS!$%s$4:$%s$20003" % (L, L))
    H.define_name(wb, "TXN_FLAG", "FINANCE_TRANSACTIONS!$N$4:$N$2003")
    H.define_name(wb, "BUDGET_MONTH", "MONTHLY_BUDGET!$A$4:$A$203")
    H.define_name(wb, "BUDGET_YEAR", "MONTHLY_BUDGET!$B$4:$B$203")
    H.define_name(wb, "BUDGET_CAT", "MONTHLY_BUDGET!$C$4:$C$203")
    H.define_name(wb, "BUDGET_AMT", "MONTHLY_BUDGET!$D$4:$D$203")
    H.define_name(wb, "DEBT_TYPE", "DEBT_MANAGEMENT!$B$4:$B$1003")
    H.define_name(wb, "DEBT_AMT", "DEBT_MANAGEMENT!$D$4:$D$1003")
    H.define_name(wb, "DEBT_PAID", "DEBT_MANAGEMENT!$E$4:$E$1003")


def load_vba_sources():
    sources = []
    for name in STANDARD_MODULES:
        path = os.path.join(VBA_DIR, name + ".bas")
        with open(path, "r", encoding="ascii") as f:
            sources.append((name, "std", f.read()))
    with open(os.path.join(VBA_DIR, "ThisWorkbook.cls"), "r", encoding="ascii") as f:
        sources.append(("ThisWorkbook", "doc", f.read()))
    return sources


def inject_vba(xlsx_path, xlsm_path):
    vba_bin = build_vba_project(load_vba_sources())
    if os.path.exists(xlsm_path):
        os.remove(xlsm_path)
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        contents = {n: zin.read(n) for n in zin.namelist()}

    contents["xl/vbaProject.bin"] = vba_bin

    ct = contents["[Content_Types].xml"].decode("utf-8")
    if "vbaProject" not in ct:
        ct = ct.replace(
            "</Types>",
            '<Override PartName="/xl/vbaProject.bin" '
            'ContentType="application/vnd.ms-office.vbaProject"/></Types>')
    contents["[Content_Types].xml"] = ct.encode("utf-8")

    rels = contents["xl/_rels/workbook.xml.rels"].decode("utf-8")
    if "vbaProject" not in rels:
        rels = rels.replace(
            "</Relationships>",
            '<Relationship Id="rIdVBA87d77c" '
            'Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" '
            'Target="vbaProject.bin"/></Relationships>')
    contents["xl/_rels/workbook.xml.rels"] = rels.encode("utf-8")

    wbxml = contents["xl/workbook.xml"].decode("utf-8")
    if "codeName" not in wbxml:
        if "<workbookPr" in wbxml:
            wbxml = wbxml.replace(
                "<workbookPr", '<workbookPr codeName="ThisWorkbook"', 1)
        else:
            wbxml = wbxml.replace(
                "<sheets", '<workbookPr codeName="ThisWorkbook"/><sheets', 1)
    contents["xl/workbook.xml"] = wbxml.encode("utf-8")

    for n in sorted(contents):
        pass
    with zipfile.ZipFile(xlsm_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, data in sorted(contents.items()):
            zout.writestr(n, data)


def _fill_demo_data(wb):
    sess = "২০২৯"
    cls = "পঞ্চম শ্রেণি"
    sec = "A"
    active = "চলমান"

    db = wb["STUDENT_DATABASE"]
    students = [
        ("STU-000001", "রাহাত হোসেন", "Rahat Hossain", "ছেলে", "2016-03-12", "A+"),
        ("STU-000002", "মেহজাবিন আক্তার", "Mehzabin Akter", "মেয়ে", "2016-07-25", "B+"),
        ("STU-000003", "তানভীর ইসলাম", "Tanvir Islam", "ছেলে", "2015-11-02", "O+"),
        ("STU-000004", "সাদিয়া ইসলাম", "Sadia Islam", "মেয়ে", "2016-01-18", "AB+"),
        ("STU-000005", "আরিফুল ইসলাম", "Ariful Islam", "ছেলে", "2016-09-30", "B+"),
        ("STU-000006", "নুসরাত জাহান", "Nusrat Jahan", "মেয়ে", "2016-05-08", "A-"),
    ]
    for i, (sid, nbn, nen, g, dob, blood) in enumerate(students):
        r = 4 + i
        vals = {
            1: sid, 2: "ADM-%06d" % (i + 1), 3: i + 1, 4: nbn, 5: nen, 6: g,
            7: datetime.date.fromisoformat(dob), 8: blood, 9: "বাংলাদেশী",
            11: datetime.date(2026, 1, 5), 12: active, 13: sess, 14: cls, 15: sec,
            16: "সাধারণ", 17: "প্রভাতী", 21: "মোঃ আব্দুল করিম",
            22: "01711-00000%d" % (i + 1), 23: "মোসাঃ রহিমা বেগম",
            25: "মোঃ আব্দুল করিম", 26: "পিতা", 32: "ঢাকা", 33: "মিরপুর, ঢাকা",
        }
        for col, v in vals.items():
            c = db.cell(row=r, column=col)
            c.value = v
            if col in (7, 11):
                c.number_format = "yyyy-mm-dd"

    ft = wb["FINANCE_TRANSACTIONS"]
    txns = [
        ("2026-11-01", "Income", "মাসিক বেতন", "", "নভেম্বর মাসের বেতন", "Bank", 45000),
        ("2026-11-03", "Expense", "বাজার", "", "সাপ্তাহিক বাজার", "Cash", 3200),
        ("2026-11-05", "Expense", "বিদ্যুৎ বিল", "", "অক্টোবর বিল", "bKash", 1450),
        ("2026-11-07", "Expense", "খাবার", "", "রেস্টুরেন্ট", "bKash", 900),
        ("2026-11-10", "Income", "টিউশন আয়", "", "গণিত টিউশনি", "Cash", 6000),
        ("2026-11-12", "Expense", "ইন্টারনেট বিল", "", "মাসিক প্যাকেজ", "Nagad", 1100),
        ("2026-11-15", "Expense", "যাতায়াত", "", "রিকশা/বাস", "Cash", 750),
        ("2026-11-18", "Expense", "মোবাইল রিচার্জ", "", "", "bKash", 300),
        ("2026-11-20", "Expense", "চিকিৎসা", "", "ঔষধ কেনা", "Cash", 1250),
        ("2026-11-25", "Expense", "খাবার", "", "কাঁচাবাজার", "Cash", 2400),
        ("2026-11-28", "Expense", "বিনোদন", "", "সিনেমা", "Card", 800),
        ("2026-12-01", "Income", "মাসিক বেতন", "", "ডিসেম্বর বেতন", "Bank", 45000),
        ("2026-12-02", "Expense", "বাজার", "", "মাসের প্রথম বাজার", "Cash", 2800),
        ("2026-12-04", "Expense", "খাবার", "", "দুপুরের খাবার", "Cash", 450),
        ("2026-12-06", "Expense", "পোশাক", "", "শীতের জ্যাকেট", "Card", 2100),
        ("2026-12-08", "Expense", "শিক্ষা", "", "বই কেনা", "Cash", 950),
        ("2026-12-10", "Income", "ফ্রিল্যান্স আয়", "", "ডেটা এন্ট্রি প্রজেক্ট", "Bank", 7500),
        ("2026-12-12", "Expense", "বিদ্যুৎ বিল", "", "নভেম্বর বিল", "bKash", 1320),
        ("2026-12-15", "Expense", "যাতায়াত", "", "", "Cash", 680),
        ("2026-12-18", "Expense", "অন্যান্য", "", "উপহার", "Cash", 1500),
    ]
    for i, (d, typ, cat, sub, desc, pay, amt) in enumerate(txns):
        r = 4 + i
        dt = datetime.date.fromisoformat(d)
        cells = {1: "TXN-%06d" % (i + 1), 2: dt, 3: typ, 4: cat, 5: sub,
                 6: desc, 7: pay, 8: amt, 9: "Demo data", 10: "Demo",
                 11: dt.month, 12: dt.year}
        for col, v in cells.items():
            c = ft.cell(row=r, column=col)
            c.value = v
            if col == 2:
                c.number_format = "yyyy-mm-dd"

    ad = wb["ATTENDANCE_DATABASE"]
    statuses = ["PRESENT", "PRESENT", "ABSENT", "PRESENT", "LATE",
                "PRESENT", "PRESENT", "PRESENT", "ABSENT", "PRESENT",
                "LEAVE", "PRESENT", "PRESENT", "PRESENT", "PRESENT"]
    rid = 0
    for day in (1, 2, 3, 6, 7):
        for i in range(6):
            r = 2 + rid
            code = statuses[(rid * 7 + day) % len(statuses)]
            ad.cell(row=r, column=1).value = "ATT-%06d" % (rid + 1)
            ad.cell(row=r, column=2).value = datetime.date(2026, 12, day)
            ad.cell(row=r, column=2).number_format = "yyyy-mm-dd"
            ad.cell(row=r, column=3).value = sess
            ad.cell(row=r, column=4).value = cls
            ad.cell(row=r, column=5).value = sec
            ad.cell(row=r, column=6).value = students[i][0]
            ad.cell(row=r, column=7).value = students[i][1]
            ad.cell(row=r, column=8).value = code
            ad.cell(row=r, column=9).value = ('=IF($F{r}="","",$F{r}&"|"&'
                                              'TEXT($B{r},"yyyy-mm-dd")&"|"&$C{r})').format(r=r)
            rid += 1

    em = wb["EXAM_MANAGEMENT"]
    em["A4"] = "EXAM-000001"
    em["B4"] = "বার্ষিক পরীক্ষা"
    em["C4"] = sess
    em["D4"] = cls
    em["E4"] = sec
    em["F4"] = datetime.date(2026, 12, 20)
    em["F4"].number_format = "yyyy-mm-dd"
    em["I4"] = datetime.date(2026, 12, 30)
    em["I4"].number_format = "yyyy-mm-dd"
    em["J4"] = "YES"

    md = wb["MARKS_DATABASE"]
    subj = [("SUB-001", "বাংলা"), ("SUB-002", "ইংরেজি"), ("SUB-003", "গণিত")]
    marks = [
        [82, 74, 91], [68, 55, 77], [45, 38, 52],
        [30, 25, 60], [88, 79, 95], [58, 47, 66],
    ]
    mid = 0
    for si, (subid, subname) in enumerate(subj):
        for i in range(6):
            r = 4 + mid
            md.cell(row=r, column=1).value = "MRK-%06d" % (mid + 1)
            md.cell(row=r, column=2).value = "EXAM-000001"
            md.cell(row=r, column=3).value = "বার্ষিক পরীক্ষা"
            md.cell(row=r, column=4).value = sess
            md.cell(row=r, column=5).value = cls
            md.cell(row=r, column=6).value = sec
            md.cell(row=r, column=7).value = subid
            md.cell(row=r, column=8).value = subname
            md.cell(row=r, column=9).value = students[i][0]
            md.cell(row=r, column=10).value = i + 1
            md.cell(row=r, column=11).value = 100
            md.cell(row=r, column=12).value = marks[i][si]
            md.cell(row=r, column=13).value = "N"
            md.cell(row=r, column=14).value = ('=IF($I{r}="","",$B{r}&"|"&$G{r}&"|"&$I{r})').format(r=r)
            mid += 1

    sf = wb["STUDENT_FEES"]
    for i in range(6):
        r = 4 + i * 2
        sf.cell(row=r, column=1).value = "FEE-%06d" % (i * 2 + 1)
        sf.cell(row=r, column=2).value = "CHARGE"
        sf.cell(row=r, column=3).value = students[i][0]
        sf.cell(row=r, column=4).value = students[i][1]
        sf.cell(row=r, column=5).value = cls
        sf.cell(row=r, column=6).value = sess
        sf.cell(row=r, column=7).value = "মাসিক বেতন"
        sf.cell(row=r, column=8).value = 12
        sf.cell(row=r, column=9).value = 500
        sf.cell(row=r, column=12).value = datetime.date(2026, 12, 1)
        sf.cell(row=r, column=12).number_format = "yyyy-mm-dd"
        r2 = r + 1
        paid = 500 if i % 2 == 0 else 200
        sf.cell(row=r2, column=1).value = "FEE-%06d" % (i * 2 + 2)
        sf.cell(row=r2, column=2).value = "PAYMENT"
        sf.cell(row=r2, column=3).value = students[i][0]
        sf.cell(row=r2, column=4).value = students[i][1]
        sf.cell(row=r2, column=5).value = cls
        sf.cell(row=r2, column=6).value = sess
        sf.cell(row=r2, column=7).value = "মাসিক বেতন"
        sf.cell(row=r2, column=8).value = 12
        sf.cell(row=r2, column=11).value = paid
        sf.cell(row=r2, column=12).value = datetime.date(2026, 12, 5)
        sf.cell(row=r2, column=12).number_format = "yyyy-mm-dd"
        sf.cell(row=r2, column=13).value = "Cash"
        sf.cell(row=r2, column=14).value = "FEE-RCP-%06d" % (i + 1)

    sc = wb["SYS_COUNTERS"]
    sc["B4"] = 6            # STUDENT
    sc["B5"] = rid          # ATTENDANCE
    sc["B7"] = mid          # MARKS
    sc["B8"] = 12           # FEE
    sc["B9"] = 6            # RECEIPT
    sc["B10"] = len(txns)   # TXN


def build_demo(path_xlsx, path_xlsm):
    demo = assemble_workbook()
    _fill_demo_data(demo)
    demo.save(path_xlsx)
    inject_vba(path_xlsx, path_xlsm)


def main():
    demo = "--demo" in sys.argv
    os.makedirs(OUT_DIR, exist_ok=True)
    xlsx = os.path.join(OUT_DIR, "Bengali_Excel_Management_Suite.xlsx")
    xlsm = os.path.join(OUT_DIR, "Bengali_Excel_Management_Suite.xlsm")

    wb = assemble_workbook()
    print("Saving %s ..." % xlsx)
    wb.save(xlsx)
    print("Injecting VBA -> %s ..." % xlsm)
    inject_vba(xlsx, xlsm)

    if demo:
        os.makedirs(DEMO_DIR, exist_ok=True)
        dxlsx = os.path.join(DEMO_DIR, "Bengali_Excel_Management_Suite_DEMO.xlsx")
        dxlsm = os.path.join(DEMO_DIR, "Bengali_Excel_Management_Suite_DEMO.xlsm")
        print("Building demo copy ...")
        build_demo(dxlsx, dxlsm)

    print("Done.")


if __name__ == "__main__":
    main()
