# -*- coding: utf-8 -*-
"""Student module sheets (part 5): HOME, guide, logs, hidden system sheets."""

from wb_helpers import *
from openpyxl.styles import Font, PatternFill


def build_home(wb):
    ws = wb.create_sheet("HOME", 0)
    sheet_setup(ws, tab_color=NAVY)
    set_widths(ws, [4, 18, 18, 18, 4, 18, 18, 18, 4, 18, 18, 18])
    ws.merge_cells("B2:L3")
    c = ws["B2"]
    c.value = "বাংলা এক্সেল ম্যানেজমেন্ট স্যুট"
    c.font = Font(name=FONT_BN, size=24, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = AL_C
    for row in (2, 3):
        for col in range(2, 13):
            ws.cell(row=row, column=col).fill = PatternFill("solid", fgColor=NAVY)
    ws.row_dimensions[2].height = 30
    ws.row_dimensions[3].height = 26
    ws.merge_cells("B4:L4")
    cell(ws, "B4", '=SET_INST_NAME_BN & "  |  " & SET_SESSION & "  |  অর্থবছর: " & SET_FIN_YEAR',
         f_bn(12, True, WHITE), PatternFill("solid", fgColor=PROF_BLUE), AL_C)
    ws.merge_cells("B5:L5")
    cell(ws, "B5", "Personal Finance & Student Management System — Excel 2007 Compatible",
         f_en(10, color="FFFFFF", italic=True), PatternFill("solid", fgColor=PROF_BLUE), AL_C)
    cell(ws, "B6", '="আজকের তারিখ: "&TEXT(TODAY(),"dd-mm-yyyy")&"   |   সময়: "&TEXT(NOW(),"hh:mm")',
         f_bn(10, color="333333"))
    ws.merge_cells("B6:L6")
    ws.merge_cells("B8:D8")
    cell(ws, "B8", "💰 পার্সোনাল ফাইন্যান্স", f_bn(13, True, WHITE), PatternFill("solid", fgColor=TEAL), AL_C)
    ws.merge_cells("F8:H8")
    cell(ws, "F8", "🎓 শিক্ষার্থী ব্যবস্থাপনা", f_bn(13, True, WHITE), PatternFill("solid", fgColor=PROF_BLUE), AL_C)
    ws.merge_cells("J8:L8")
    cell(ws, "J8", "📊 রিপোর্ট ও ইউটিলিটি", f_bn(13, True, WHITE), PatternFill("solid", fgColor=GOLD), AL_C)
    fin_btns = [("খরচ এন্ট্রি", "EXPENSE_ENTRY"), ("আয় এন্ট্রি", "INCOME_ENTRY"),
                ("বেতন ব্যবস্থাপনা", "SALARY_MANAGEMENT"), ("মাসিক বাজেট", "MONTHLY_BUDGET"),
                ("সঞ্চয় ও ঋণ", "SAVINGS_GOALS"), ("ফাইন্যান্স রিপোর্ট", "FINANCE_REPORTS")]
    stu_btns = [("নতুন ভর্তি", "STUDENT_ADMISSION"), ("শিক্ষার্থী ডাটাবেজ", "STUDENT_DATABASE"),
                ("প্রোফাইল ৩৬০", "STUDENT_PROFILE_360"), ("উপস্থিতি", "ATTENDANCE_ENTRY"),
                ("পরীক্ষা ও নম্বর", "EXAM_MANAGEMENT"), ("ফলাফল ও মার্কশিট", "RESULT_SEARCH"),
                ("ফি আদায়", "FEE_COLLECTION")]
    util_btns = [("ফাইন্যান্স ড্যাশবোর্ড", "FINANCE_DASHBOARD"), ("শিক্ষার্থী ড্যাশবোর্ড", "STUDENT_DASHBOARD"),
                 ("সেটিংস", "APP_SETTINGS"), ("ইউজার গাইড (বাংলা)", "USER_GUIDE"),
                 ("ব্যাকআপ", "BACKUP_LOG"), ("অডিট লগ", "AUDIT_LOG"),
                 ("শিক্ষার্থী রিপোর্ট", "STUDENT_REPORTS")]
    colors = {0: TEAL, 1: PROF_BLUE, 2: GOLD}
    for gi, group in enumerate((fin_btns, stu_btns, util_btns)):
        col0 = 2 + gi * 4
        for bi, (label, target) in enumerate(group):
            r = 10 + bi
            ref = "%s%d" % (get_column_letter(col0), r)
            nav_button(ws, ref, label, target, colors[gi], 11)
            ws.merge_cells("%s%d:%s%d" % (get_column_letter(col0), r,
                                          get_column_letter(col0 + 2), r))
    cell(ws, "B19", '="ড্যাশবোর্ড সারসংক্ষেপ — এই মাসে আয়: "&TEXT(FIN_SEL_MONTH,"0")&" / "&FIN_SEL_YEAR&'
                    '" — FINANCE_DASHBOARD ও STUDENT_DASHBOARD শিটে বিস্তারিত দেখুন।"',
         f_bn(9, color="777777"))
    ws.merge_cells("B19:L19")
    cell(ws, "B21", "সতর্কতা: ম্যাক্রো সক্রিয় (Enable Content) করুন — সব বাটন ও স্বয়ংক্রিয়করণ VBA-নির্ভর। "
                    "ম্যাক্রো ছাড়াও হাইপারলিংক নেভিগেশন ও সূত্র-নির্ভর হিসাব কাজ করবে।",
         f_bn(10, True, ORANGE))
    ws.merge_cells("B21:L21")
    return ws


def build_user_guide(wb):
    ws = wb.create_sheet("USER_GUIDE")
    sheet_setup(ws, tab_color=GOLD, freeze="A3")
    home_button(ws, "A1")
    set_widths(ws, [8, 110])
    cell(ws, "A2", "ব্যবহার নির্দেশিকা (User Guide) — বিস্তারিত ম্যানুয়াল docs/USER_MANUAL_BN.md ফাইলেও আছে।",
         f_bn(11, True, NAVY))
    guide = [
        ("১. শুরু করা", "ফাইল খুলে \"Enable Content\" চাপুন (ম্যাক্রো সক্রিয়)। Excel 2007 / Windows 7-এর জন্য তৈরি।"),
        ("২. সেটিংস", "APP_SETTINGS শিটে প্রতিষ্ঠানের নাম, ঠিকানা, শিক্ষাবর্ষ, উপস্থিতির ন্যূনতম হার (ডিফল্ট ৭৫%) ইত্যাদি লিখুন।"),
        ("৩. খরচ যোগ", "EXPENSE_ENTRY শিটে তারিখ, খাত, বিবরণ, পরিমাণ লিখে SUBMIT বাটন চাপুন। ড্রপডাউনের খাত EXPENSE_CATEGORIES থেকে আসে।"),
        ("৪. আয় যোগ", "INCOME_ENTRY শিটে আয়ের তথ্য দিন। বেতন SALARY_MANAGEMENT-এ রেকর্ড করে \"RECORD INCOME\" চাপলে একবারই লেনদেনে যুক্ত হয়।"),
        ("৫. বাজেট", "MONTHLY_BUDGET-এ মাস, বছর, খাত ও পরিকল্পিত বাজেট লিখুন — প্রকৃত খরচ ও অবস্থা স্বয়ংক্রিয়।"),
        ("৬. ভর্তি", "STUDENT_ADMISSION ফরম পূরণ করে SAVE STUDENT চাপুন। Student ID (STU-000001) স্বয়ংক্রিয়; কখনো পুনরায় ব্যবহার হয় না।"),
        ("৭. শিক্ষার্থী খোঁজা", "STUDENT_PROFILE_360-এ Student ID/রোল লিখুন — সম্পূর্ণ প্রোফাইল দেখা যাবে।"),
        ("৮. উপস্থিতি", "ATTENDANCE_ENTRY-তে সেশন-তারিখ-শ্রেণি দিন; সবাই ডিফল্টে \"অনুপস্থিত\" থাকে। উপস্থিতদের বদলে SAVE ATTENDANCE চাপুন। "
                       "একই তারিখে দ্বিতীয়বার সেভ করলে সম্পাদনার অনুমতি চাওয়া হবে।"),
        ("৯. পরীক্ষা", "EXAM_MANAGEMENT-এ পরীক্ষা তৈরি করুন; ফলাফল প্রকাশের আগে \"প্রকাশিত?\" NO রাখুন।"),
        ("১০. নম্বর দেওয়া", "MARKS_ENTRY-তে সেশন-পরীক্ষা-শ্রেণি-বিষয় নির্বাচন করে নম্বর লিখুন। অনুপস্থিত হলে \"অনুপস্থিত?\" কলামে Y।"),
        ("১১. ফলাফল", "RESULT_PROCESSING-এ পরীক্ষা নির্বাচন করে PROCESS RESULTS চাপুন — GPA, গ্রেড, পাস/ফেল, মেরিট তৈরি হবে।"),
        ("১২. মার্কশিট", "MARKSHEET-এ শিক্ষাবর্ষ, পরীক্ষা ও রোল/ID দিন — প্রকাশিত ফলাফল হলে A4 মার্কশিট তৈরি হবে; PRINT বাটনে প্রিন্ট।"),
        ("১৩. ফি আদায়", "FEE_COLLECTION-এ Student ID ও পরিমাণ দিয়ে SAVE PAYMENT চাপুন — রিসিট নং (FEE-RCP-000001) স্বয়ংক্রিয়।"),
        ("১৪. PDF", "PRINT/PDF বাটনের কাজ Excel-এর Export As Fixed Format ব্যবহার করে। Office 2007-এ PDF/XPS অ্যাড-ইন না থাকলে "
                    "নির্দেশনা সহ বার্তা দেখাবে; তখন File > Print থেকে প্রিন্ট করুন।"),
        ("১৫. ব্যাকআপ", "HOME-এর ব্যাকআপ বাটন (বা BACKUP_LOG) ব্যবহার করুন — তারিখ-সময়সহ কপি তৈরি হবে, যেমন: BEMS_BACKUP_2026-11-29_130000.xlsm।"),
        ("১৬. নিরাপত্তা", "শিট সুরক্ষা ভুল সম্পাদনা রোধে মাত্র; এটি গোপনীয়তার এনক্রিপশন নয়। গুরুত্বপূর্ণ তথ্য ফাইল নিজেই সুরক্ষিত রাখুন।"),
    ]
    r = 4
    for title, body in guide:
        cell(ws, "A%d" % r, title, f_bn(11, True, PROF_BLUE), BAND_FILL, AL_L, BORDER_ALL)
        cell(ws, "B%d" % r, body, f_bn(10), None, AL_L, BORDER_ALL)
        ws.row_dimensions[r].height = 30
        r += 1
    return ws


def build_backup_log(wb):
    ws = wb.create_sheet("BACKUP_LOG")
    sheet_setup(ws, tab_color=NAVY, freeze="A4", landscape=True)
    home_button(ws, "A1")
    set_widths(ws, [18, 42, 34, 14, 30])
    cell(ws, "A2", "ব্যাকআপ ইতিহাস — প্রতিটি ব্যাকআপের রেকর্ড। পুরোনো ব্যাকআপ স্বয়ংক্রিয়ভাবে মুছে যায় না।",
         f_bn(10, color="666666"))
    col_fill_headers(ws, 3, ["সময়", "ফাইলের নাম", "অবস্থান", "ইউজার", "নোট"])
    make_table(ws, "tblBackup", 3, 5)
    for r in (4, 5):
        for col in range(1, 6):
            c = ws.cell(row=r, column=col)
            c.fill = INPUT_FILL
            c.border = BORDER_ALL
            c.font = f_bn(10)
    return ws


def build_audit_log(wb):
    ws = wb.create_sheet("AUDIT_LOG")
    sheet_setup(ws, tab_color=NAVY, freeze="A4", landscape=True)
    home_button(ws, "A1")
    set_widths(ws, [18, 14, 24, 22, 16, 40])
    cell(ws, "A2", "অডিট লগ — গুরুত্বপূর্ণ কাজ (সংরক্ষণ, সম্পাদনা, override) এখানে রেকর্ড হয়। "
                   "এই শিট সম্পাদনা করবেন না।", f_bn(10, color="666666"))
    col_fill_headers(ws, 3, ["সময়", "ইউজার", "কাজ", "শিট", "Ref ID", "বিবরণ"])
    make_table(ws, "tblAudit", 3, 6)
    return ws


STRINGS = [
    ("MSG_ADM_OK", "অভিনন্দন! শিক্ষার্থীর তথ্য সফলভাবে সংরক্ষণ করা হয়েছে।",
     "Congratulations! Student saved successfully."),
    ("MSG_ATT_OK", "আজকের উপস্থিতি সফলভাবে সংরক্ষণ করা হয়েছে।",
     "Attendance saved successfully."),
    ("MSG_ATT_DUP", "এই তারিখের উপস্থিতি ইতোমধ্যে সংরক্ষণ করা হয়েছে। আপনি কি পূর্বের তথ্য সম্পাদনা করতে চান?",
     "Attendance for this date already exists. Do you want to edit it?"),
    ("MSG_DUP_STUDENT", "এই শিক্ষার্থীর তথ্য ইতোমধ্যে রয়েছে। অনুগ্রহ করে যাচাই করুন।",
     "This student already exists. Please verify."),
    ("MSG_MISSING", "অনুগ্রহ করে প্রয়োজনীয় তথ্য পূরণ করুন।",
     "Please fill in the required information."),
    ("MSG_INVALID_MARKS", "প্রাপ্ত নম্বর পূর্ণ নম্বরের বেশি হতে পারবে না।",
     "Obtained marks cannot exceed full marks."),
    ("MSG_ATT_WARN", "সতর্কতা! শিক্ষার্থীর উপস্থিতির হার নির্ধারিত ৭৫% এর নিচে।",
     "Warning! Student attendance is below the configured minimum."),
    ("MSG_PAY_OK", "পেমেন্ট সফলভাবে সংরক্ষণ করা হয়েছে।",
     "Payment saved successfully."),
    ("MSG_BACKUP_OK", "ব্যাকআপ সফলভাবে তৈরি হয়েছে।",
     "Backup created successfully."),
    ("MSG_TXN_OK", "লেনদেন সফলভাবে সংরক্ষণ করা হয়েছে।",
     "Transaction saved successfully."),
    ("MSG_MARKS_OK", "নম্বর সফলভাবে সংরক্ষণ করা হয়েছে।",
     "Marks saved successfully."),
    ("MSG_RESULT_OK", "ফলাফল সফলভাবে প্রক্রিয়াকরণ সম্পন্ন হয়েছে।",
     "Results processed successfully."),
    ("MSG_NOT_FOUND", "দুঃখিত! এই তথ্যের কোনো শিক্ষার্থী পাওয়া যায়নি।",
     "Sorry! No student found for this information."),
    ("MSG_NOT_PUBLISHED", "এই পরীক্ষার ফলাফল এখনো প্রকাশ করা হয়নি।",
     "This exam's result has not been published yet."),
    ("MSG_NOT_ELIGIBLE", "এই শিক্ষার্থী পরীক্ষায় অংশগ্রহণের জন্য যোগ্য নয়।",
     "This student is not eligible for the examination."),
    ("MSG_NOT_ELIGIBLE_LONG", "দুঃখিত! আপনার উপস্থিতির হার ৭৫% এর কম। আপনি পরীক্ষায় অংশগ্রহণের জন্য যোগ্য নন।",
     "Sorry! Attendance below the minimum. NOT ELIGIBLE FOR EXAM."),
    ("MSG_PDF_ADDIN", "PDF তৈরি করা যায়নি — Microsoft Office 2007-এর \"Save as PDF/XPS\" অ্যাড-ইন ইনস্টল করা নেই। "
                      "www.microsoft.com থেকে অ্যাড-ইন নামিয়ে ইনস্টল করুন, অথবা File > Print দিয়ে প্রিন্ট করুন।",
     "PDF export failed - the Office 2007 Save as PDF/XPS add-in is not installed."),
    ("MSG_PDF_OK", "ফাইল সফলভাবে সংরক্ষিত হয়েছে।",
     "File saved successfully."),
    ("MSG_WELCOME", "স্বাগতম! বাংলা এক্সেল ম্যানেজমেন্ট স্যুট সফলভাবে খোলা হয়েছে।",
     "Welcome! Bengali Excel Management Suite loaded."),
    ("MSG_OVERRIDE_OK", "যোগ্যতা override সংরক্ষিত ও অডিট লগে রেকর্ড হয়েছে।",
     "Eligibility override saved and logged."),
    ("MSG_EDIT_MARKS", "এই বিষয়ের নম্বর ইতোমধ্যে আছে। আপনি কি সম্পাদনা করতে চান?",
     "Marks already exist for this subject. Edit?"),
    ("MSG_ATT_SAVED_COUNT", "টি শিক্ষার্থীর উপস্থিতি সংরক্ষিত হয়েছে।",
     "attendance records saved."),
    ("MSG_CONFIRM_EDIT", "রেকর্ডটি আপডেট করা হবে। আপনি কি নিশ্চিত?",
     "The record will be updated. Continue?"),
    ("MSG_ROW_UPDATED", "তথ্য সফলভাবে আপডেট হয়েছে।",
     "Record updated successfully."),
    ("MSG_GRADE_INVALID", "গ্রেড টেবিলে ফাঁক বা ওভারল্যাপ আছে — GRADE_SETTINGS ঠিক করুন।",
     "Grade table has gaps or overlaps - fix GRADE_SETTINGS."),
    ("MSG_NO_DATA", "কোনো ডাটা পাওয়া যায়নি।",
     "No data found."),
    ("MSG_CANCELLED", "কাজ বাতিল করা হয়েছে।",
     "Operation cancelled."),
]


def build_sys_sheets(wb):
    ws = wb.create_sheet("SYS_STRINGS")
    sheet_setup(ws, tab_color=NAVY)
    ws.sheet_state = "hidden"
    col_fill_headers(ws, 1, ["Key", "Bengali", "English"])
    for i, (k, bn, en) in enumerate(STRINGS):
        r = 2 + i
        cell(ws, "A%d" % r, k, f_en(9))
        cell(ws, "B%d" % r, bn, f_bn(10))
        cell(ws, "C%d" % r, en, f_en(9))
    define_name(wb, "STR_KEY", "SYS_STRINGS!$A$2:$A$200")
    define_name(wb, "STR_BN", "SYS_STRINGS!$B$2:$B$200")
    define_name(wb, "STR_EN", "SYS_STRINGS!$C$2:$C$200")

    ws = wb.create_sheet("SYS_COUNTERS")
    sheet_setup(ws, tab_color=NAVY)
    ws.sheet_state = "hidden"
    col_fill_headers(ws, 1, ["Counter", "Value"])
    counters = [("STUDENT", 0), ("ATTENDANCE", 0), ("EXAM", 5), ("MARKS", 0),
                ("FEE", 0), ("RECEIPT", 0), ("TXN", 0), ("RESULT", 0)]
    for i, (k, v) in enumerate(counters):
        r = 4 + i
        cell(ws, "A%d" % r, k, f_en(10))
        cell(ws, "B%d" % r, v, f_en(10))
        define_name(wb, "CNT_%s" % k, "SYS_COUNTERS!$B$%d" % r)
    cell(ws, "D1", "ID কাউন্টার — VBA NextID এগুলো বাড়ায়; মান কখনো কমাবেন না (ID পুনরায় ব্যবহার হয় না)।",
         f_bn(9, color="888888"))

    ws = wb.create_sheet("SYS_LISTS")
    sheet_setup(ws, tab_color=NAVY)
    ws.sheet_state = "hidden"
    lists = [
        ("GENDER_LIST", ["ছেলে", "মেয়ে", "অন্যান্য"]),
        ("BLOOD_LIST", ["A+", "A-", "B+", "B-", "O+", "O-", "AB+", "AB-"]),
        ("STU_STATUS_LIST", ["চলমান", "নিষ্ক্রিয়", "স্থানান্তরিত"]),
        ("ATT_STATUS_LIST", ["উপস্থিত", "অনুপস্থিত", "বিলম্বে উপস্থিত", "ছুটি অনুমোদিত"]),
        ("YES_NO", ["Y", "N"]),
        ("PAY_METHODS", ["Cash", "bKash", "Nagad", "Bank", "Card", "Other"]),
        ("TXN_TYPE_LIST", ["Income", "Expense", "Loan"]),
        ("PAY_STATUS", ["Paid", "Partial", "Due"]),
        ("FEE_TYPE_LIST", ["ভর্তি ফি", "মাসিক বেতন", "পরীক্ষা ফি", "রেজিস্ট্রেশন ফি",
                           "লাইব্রেরি ফি", "অন্যান্য ফি"]),
        ("HOLIDAY_TYPE_LIST", ["সাপ্তাহিক", "সরকারি", "প্রতিষ্ঠান", "বিশেষ", "জরুরি"]),
        ("SUBJECT_TYPE_LIST", ["আবশ্যিক", "ঐচ্ছিক"]),
        ("FEE_TXN_LIST", ["CHARGE", "PAYMENT"]),
        ("EXAM_TYPE_LIST", ["শ্রেণি পরীক্ষা", "মাসিক পরীক্ষা", "অর্ধবার্ষিক পরীক্ষা",
                            "বার্ষিক পরীক্ষা", "মডেল টেস্ট", "ফাইনাল পরীক্ষা",
                            "প্র্যাকটিক্যাল পরীক্ষা"]),
    ]
    col = 1
    for name, values in lists:
        cell(ws, "%s3" % get_column_letter(col), name, f_en(9, True))
        for i, v in enumerate(values):
            cell(ws, "%s%d" % (get_column_letter(col), 4 + i), v,
                 f_bn(10) if any(ord(ch) > 127 for ch in v) else f_en(10))
        L = get_column_letter(col)
        define_name(wb, name, "SYS_LISTS!$%s$4:$%s$%d" % (L, L, 3 + len(values)))
        col += 1
    for i in range(12):
        cell(ws, "%s4" % get_column_letter(col + i), i + 1, f_en(10))
    define_name(wb, "MONTH_LIST", "SYS_LISTS!$%s$4:$%s$15" % (get_column_letter(col),
                                                              get_column_letter(col)))
    col += 1
    for i in range(31):
        cell(ws, "%s%d" % (get_column_letter(col), 4 + i), 2015 + i, f_en(10))
    L = get_column_letter(col)
    define_name(wb, "YEAR_LIST", "SYS_LISTS!$%s$4:$%s$34" % (L, L))
    col += 1
    gpa_tbl = [(0, "F"), (1, "D"), (2, "C"), (3, "B"), (3.5, "A-"), (4, "A"), (4.5, "A+")]
    for i, (g, lg) in enumerate(gpa_tbl):
        cell(ws, "%s%d" % (get_column_letter(col), 4 + i), g, f_en(10))
        cell(ws, "%s%d" % (get_column_letter(col + 1), 4 + i), lg, f_en(10))
    L = get_column_letter(col)
    define_name(wb, "GPA_LUT", "SYS_LISTS!$%s$4:$%s$10" % (L, L))
    col += 2
    cell(ws, "%s3" % get_column_letter(col), "EXAM_NAME_LIST (dynamic)", f_en(9, True))
    define_name(wb, "EXAM_NAME_LIST",
                'OFFSET(EXAM_MANAGEMENT!$B$4,0,0,MAX(1,COUNTIF(EXAM_MANAGEMENT!$B$4:$B$1003,"?*")),1)')
    return wb
