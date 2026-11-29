# -*- coding: utf-8 -*-
"""Student module sheets (part 3): exams, marks, grades, results."""

from wb_helpers import *
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import CellIsRule

EXAM_MAX_ROW = 1003
MRK_MAX_ROW = 20003
RES_MAX_ROW = 5003


def build_exam_management(wb):
    ws = wb.create_sheet("EXAM_MANAGEMENT")
    sheet_setup(ws, tab_color=ORANGE, freeze="A4", landscape=True)
    home_button(ws, "A1")
    set_widths(ws, [12, 24, 12, 14, 9, 12, 12, 12, 14, 12, 22])
    cell(ws, "A2", "পরীক্ষা ব্যবস্থাপনা — নতুন পরীক্ষা তৈরি করুন। \"প্রকাশিত?\" YES না হওয়া পর্যন্ত ফলাফল কোথাও দেখানো হবে না।",
         f_bn(10, color="666666"))
    col_fill_headers(ws, 3, ["Exam ID", "পরীক্ষার নাম", "শিক্ষাবর্ষ", "শ্রেণি", "শাখা",
                             "তারিখ", "শুরু", "শেষ", "ফলাফল প্রকাশ", "প্রকাশিত? (YES/NO)", "নোট"])
    exams = ["শ্রেণি পরীক্ষা", "মাসিক পরীক্ষা", "অর্ধবার্ষিক পরীক্ষা", "বার্ষিক পরীক্ষা", "মডেল টেস্ট"]
    for i, en in enumerate(exams):
        r = 4 + i
        cell(ws, "A%d" % r, "EXM-%03d" % (i + 1), f_en(10), None, AL_C, BORDER_ALL)
        cell(ws, "B%d" % r, en, f_bn(11), INPUT_FILL, AL_L, BORDER_ALL)
        cell(ws, "C%d" % r, "২০২৫", f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "D%d" % r, "পঞ্চম শ্রেণি", f_bn(10), INPUT_FILL, AL_L, BORDER_ALL)
        cell(ws, "E%d" % r, "A", f_en(10), INPUT_FILL, AL_C, BORDER_ALL)
        for col in ("F", "G", "H", "I"):
            cell(ws, "%s%d" % (col, r), None, f_en(10), INPUT_FILL, AL_C, BORDER_ALL)
            ws["%s%d" % (col, r)].number_format = "yyyy-mm-dd"
        cell(ws, "J%d" % r, "NO", f_en(10), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "K%d" % r, "", f_bn(10), INPUT_FILL, AL_L, BORDER_ALL)
    make_table(ws, "tblExams", 3, 11, nrows=len(exams))
    dv_list(ws, "SESSION_LIST", ["C%d" % (4 + i) for i in range(len(exams))])
    dv_list(ws, "CLASS_LIST", ["D%d" % (4 + i) for i in range(len(exams))])
    dv_list(ws, "YES_NO", ["J%d" % (4 + i) for i in range(len(exams))])
    dv_date(ws, ["%s%d" % (c, 4 + i) for i in range(len(exams)) for c in ("F", "G", "H", "I")])
    names = {"EXAM_ID": "A", "EXAM_NAME": "B", "EXAM_SES": "C", "EXAM_CLS": "D",
             "EXAM_SEC": "E", "EXAM_RESDATE": "I", "EXAM_PUB": "J"}
    for n, L in names.items():
        define_name(wb, n, "EXAM_MANAGEMENT!$%s$4:$%s$%d" % (L, L, EXAM_MAX_ROW))
    return ws


def build_marks_database(wb):
    ws = wb.create_sheet("MARKS_DATABASE")
    sheet_setup(ws, tab_color=ORANGE, freeze="C4", landscape=True)
    home_button(ws, "O1")
    set_widths(ws, [13, 12, 18, 12, 14, 8, 11, 18, 13, 7, 9, 11, 12, 30])
    col_fill_headers(ws, 3, ["Mark ID", "Exam ID", "পরীক্ষা", "শিক্ষাবর্ষ", "শ্রেণি", "শাখা",
                             "Subject ID", "বিষয়", "Student ID", "রোল", "পূর্ণমান",
                             "প্রাপ্ত নম্বর", "অনুপস্থিত (Y/N)", "Key (Exam|Subject|Student)"])
    make_table(ws, "tblMarks", 3, 14, nrows=100)
    for r in (4, 5):
        ws["N%d" % r] = '=IF($I{r}="","",$B{r}&"|"&$G{r}&"|"&$I{r})'.format(r=r)
    names = {"MRK_ID": "A", "MRK_EXAMID": "B", "MRK_EXAM": "C", "MRK_SES": "D",
             "MRK_CLS": "E", "MRK_SEC": "F", "MRK_SUBJID": "G", "MRK_SUBJ": "H",
             "MRK_SID": "I", "MRK_ROLL": "J", "MRK_FULL": "K", "MRK_OBT": "L",
             "MRK_ABS": "M", "MRK_KEY": "N"}
    for n, L in names.items():
        define_name(wb, n, "MARKS_DATABASE!$%s$4:$%s$%d" % (L, L, MRK_MAX_ROW))
    return ws


def build_marks_entry(wb):
    ws = wb.create_sheet("MARKS_ENTRY")
    sheet_setup(ws, tab_color=ORANGE, freeze="A7")
    home_button(ws, "A1")
    set_widths(ws, [7, 13, 24, 10, 12, 12, 12, 3, 6, 6])
    ws.merge_cells("A2:J2")
    cell(ws, "A2", "নম্বর এন্ট্রি — অনুপস্থিত শিক্ষার্থীর জন্য \"অনুপস্থিত?\" কলামে Y দিন; ফাঁকা নম্বর = এখনো দেওয়া হয়নি (শূন্য নয়)।",
         f_bn(11, True, WHITE), PatternFill("solid", fgColor=ORANGE), AL_L)
    ws.row_dimensions[2].height = 24
    cell(ws, "A3", "শিক্ষাবর্ষ:", f_bn(10, True))
    cell(ws, "B3", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "SESSION_LIST", ["B3"])
    define_name(wb, "ME_SES", "MARKS_ENTRY!$B$3")
    cell(ws, "C3", "পরীক্ষা:", f_bn(10, True))
    cell(ws, "D3", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "EXAM_NAME_LIST", ["D3"])
    define_name(wb, "ME_EXAM", "MARKS_ENTRY!$D$3")
    cell(ws, "E3", "শ্রেণি:", f_bn(10, True))
    cell(ws, "F3", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "CLASS_LIST", ["F3"])
    define_name(wb, "ME_CLASS", "MARKS_ENTRY!$F$3")
    cell(ws, "G3", "শাখা:", f_bn(10, True))
    cell(ws, "H3", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    define_name(wb, "ME_SEC", "MARKS_ENTRY!$H$3")
    cell(ws, "A4", "বিষয়:", f_bn(10, True))
    cell(ws, "B4", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "SUBJ_LIST", ["B4"])
    define_name(wb, "ME_SUBJ", "MARKS_ENTRY!$B$4")
    cell(ws, "D4", '=IF(OR($B3="",$D3="",$F3="",$B4=""),"শিক্ষাবর্ষ, পরীক্ষা, শ্রেণি ও বিষয় নির্বাচন করুন",'
                   '"পূর্ণমান: " & IFERROR(INDEX(SUBJ_FULL,MATCH($F3&"|"&$B4,SUBJ_KEY,0)),"?") & '
                   '" | পাস মার্কস: " & IFERROR(INDEX(SUBJ_PASS,MATCH($F3&"|"&$B4,SUBJ_KEY,0)),"?"))',
         f_bn(10, True, NAVY))
    ws.merge_cells("D4:H4")
    nav_button(ws, "A5", "💾 SAVE MARKS", "MARKS_ENTRY", GREEN, 10)
    nav_button(ws, "B5", "✖ CLEAR ENTRY", "MARKS_ENTRY", RED, 10)
    nav_button(ws, "C5", "📊 SUBJECT REPORT", "MARKS_DATABASE", NAVY, 10)
    nav_button(ws, "F5", "🖨 PRINT REGISTER", "MARKS_ENTRY", GOLD, 10)
    col_fill_headers(ws, 6, ["রোল", "Student ID", "শিক্ষার্থীর নাম", "পূর্ণমান",
                             "প্রাপ্ত নম্বর", "অনুপস্থিত?", "অবস্থা"])
    for i in range(100):
        r = 7 + i
        cell(ws, "A%d" % r, '=IF($B{r}="","",IFERROR(INDEX(STU_ROLL,MATCH($B{r},STU_ID,0)),""))'.format(r=r),
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        cell(ws, "B%d" % r, '=IFERROR(INDEX(STU_ID,MATCH(ROW()-6,$T$7:$T$1006,0)-3),"")',
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        cell(ws, "C%d" % r, '=IF($B{r}="","",IFERROR(INDEX(STU_NAMEBN,MATCH($B{r},STU_ID,0)),""))'.format(r=r),
             f_bn(10), CALC_FILL, AL_L, BORDER_ALL)
        cell(ws, "D%d" % r, '=IF($B{r}="","",IFERROR(INDEX(SUBJ_FULL,MATCH($ME_CLASS&"|"&$ME_SUBJ,SUBJ_KEY,0)),""))'.format(r=r),
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        cell(ws, "E%d" % r, None, f_en(11), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "F%d" % r, "N", f_en(10), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "G%d" % r, '=IF($B{r}="","",IF($F{r}="Y","Absent",IF($E{r}="","Not Entered",'
                            'IF($E{r}>=IFERROR(INDEX(SUBJ_PASS,MATCH($ME_CLASS&"|"&$ME_SUBJ,SUBJ_KEY,0)),0),'
                            '"Pass","Fail"))))'.format(r=r),
             f_bn(10), CALC_FILL, AL_C, BORDER_ALL)
        ws.row_dimensions[r].height = 16
    dv_decimal(ws, ["E%d" % (7 + i) for i in range(100)], 0, 200)
    dv_list(ws, "YES_NO", ["F%d" % (7 + i) for i in range(100)])
    for i in range(1000):
        r = 7 + i
        d = 4 + i
        ws["S%d" % r] = ('=IF(AND(STUDENT_DATABASE!$L{d}="চলমান",STUDENT_DATABASE!$M{d}=$ME_SES,'
                         'STUDENT_DATABASE!$N{d}=$ME_CLASS,'
                         'OR($ME_SEC="",STUDENT_DATABASE!$O{d}=$ME_SEC)),1,0)').format(d=d)
        if i == 0:
            ws["T%d" % r] = "=$S%d" % r
        else:
            ws["T%d" % r] = "=$T%d+$S%d" % (r - 1, r)
    return ws


def build_grade_settings(wb):
    ws = wb.create_sheet("GRADE_SETTINGS")
    sheet_setup(ws, tab_color=ORANGE, freeze="A4")
    home_button(ws, "A1")
    set_widths(ws, [12, 12, 12, 12, 3, 12, 12, 12, 12, 34])
    cell(ws, "A2", "গ্রেড সেটিংস (বাংলাদেশ) — মান পরিবর্তন করা যায়, তবে রেঞ্জ অবতরণ ক্রমে ও ব্যবধানহীন রাখতে হবে। "
                   "ডান পাশের কলাম VLOOKUP-এর জন্য স্বয়ংক্রিয় ঊর্ধ্বক্রম মিরর।", f_bn(10, color="666666"))
    col_fill_headers(ws, 3, ["সর্বনিম্ন মার্কস", "সর্বোচ্চ মার্কস", "লেটার গ্রেড", "গ্রেড পয়েন্ট",
                             "", "সর্বনিম্ন (ঊর্ধ্বক্রম)", "সর্বোচ্চ", "লেটার", "পয়েন্ট", "যাচাই"])
    bands = [(80, 100, "A+", 5.00), (70, 79, "A", 4.00), (60, 69, "A-", 3.50),
             (50, 59, "B", 3.00), (40, 49, "C", 2.00), (33, 39, "D", 1.00),
             (0, 32, "F", 0.00)]
    for i, (mn, mx, lg, pt) in enumerate(bands):
        r = 4 + i
        cell(ws, "A%d" % r, mn, f_en(11), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "B%d" % r, mx, f_en(11), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "C%d" % r, lg, f_en(11), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "D%d" % r, pt, f_en(11), INPUT_FILL, AL_C, BORDER_ALL)
        mr = 10 - i
        for src, dst in (("A", "F"), ("B", "G"), ("C", "H"), ("D", "I")):
            cell(ws, "%s%d" % (dst, r), "=%s%d" % (src, mr), f_en(10), CALC_FILL, AL_C, BORDER_ALL)
    make_table(ws, "tblGrade", 3, 4, nrows=len(bands))
    define_name(wb, "GRADE_MIN", "GRADE_SETTINGS!$A$4:$A$10")
    define_name(wb, "GRADE_MAX", "GRADE_SETTINGS!$B$4:$B$10")
    define_name(wb, "GRADE_LETTER", "GRADE_SETTINGS!$C$4:$C$10")
    define_name(wb, "GRADE_POINT", "GRADE_SETTINGS!$D$4:$D$10")
    define_name(wb, "GRADE_LUT", "GRADE_SETTINGS!$F$4:$I$10")
    c = cell(ws, "J4", '=IF(SUMPRODUCT(--($A$4:$A$9<>$B$5:$B$10+1))=0,'
                       '"✔ গ্রেড টেবিল সঠিক (কোনো ফাঁক/ওভারল্যাপ নেই)",'
                       '"⚠ সতর্কতা: গ্রেড টেবিলে ফাঁক বা ওভারল্যাপ আছে — ফলাফল প্রক্রিয়াকরণের আগে ঠিক করুন")',
             f_bn(10, True, NAVY), None, AL_L, BORDER_ALL)
    ws.merge_cells("J4:J10")
    dv_decimal(ws, ["A%d" % (4 + i) for i in range(7)] + ["B%d" % (4 + i) for i in range(7)], 0, 100)
    return ws


def build_result_processing(wb):
    ws = wb.create_sheet("RESULT_PROCESSING")
    sheet_setup(ws, tab_color=RED, freeze="A4", landscape=True)
    home_button(ws, "A1")
    set_widths(ws, [12, 12, 22, 14, 8, 13, 22, 7, 11, 11, 10, 8, 8, 10, 14, 9, 20])
    cell(ws, "A2", "ফলাফল প্রক্রিয়াকরণ — \"PROCESS RESULTS\" বাটন (VBA) চাপলে নির্বাচিত পরীক্ষার সব শিক্ষার্থীর "
                   "GPA, গ্রেড, পাস/ফেল ও মেরিট র‍্যাঙ্ক এই টেবিলে লেখা হবে। ম্যাক্রো ছাড়া এই টেবিল হাতে পূরণ করা যায়।",
         f_bn(10, color="666666"))
    ws.merge_cells("A2:Q2")
    cell(ws, "B3", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    cell(ws, "A3", "পরীক্ষা:", f_bn(10, True))
    dv_list(ws, "EXAM_NAME_LIST", ["B3"])
    define_name(wb, "RP_EXAM", "RESULT_PROCESSING!$B$3")
    nav_button(ws, "D3", "⚙ PROCESS RESULTS", "RESULT_PROCESSING", RED, 10)
    nav_button(ws, "F3", "🔓 OVERRIDE ELIGIBILITY", "RESULT_PROCESSING", GOLD, 10)
    col_fill_headers(ws, 3, ["Res ID", "শিক্ষাবর্ষ", "পরীক্ষা", "শ্রেণি", "শাখা", "Student ID",
                             "শিক্ষার্থীর নাম", "রোল", "প্রাপ্ত নম্বর", "পূর্ণমান", "শতকরা",
                             "GPA", "গ্রেড", "ফেল সংখ্যা", "ফলাফল", "মেরিট", "নোট"])
    names = {"RES_ID": "A", "RES_SES": "B", "RES_EXAM": "C", "RES_CLS": "D",
             "RES_SEC": "E", "RES_STU": "F", "RES_NAME": "G", "RES_ROLL": "H",
             "RES_TOTAL": "I", "RES_FULL": "J", "RES_PCT": "K", "RES_GPA": "L",
             "RES_GRADE": "M", "RES_FAILN": "N", "RES_RESULT": "O",
             "RES_RANK": "P", "RES_NOTE": "Q"}
    for n, L in names.items():
        define_name(wb, n, "RESULT_PROCESSING!$%s$4:$%s$%d" % (L, L, RES_MAX_ROW))
    ws.conditional_formatting.add("O4:O%d" % RES_MAX_ROW,
        CellIsRule(operator="equal", formula=['"PASS"'], font=Font(color=GREEN, bold=True)))
    ws.conditional_formatting.add("O4:O%d" % RES_MAX_ROW,
        CellIsRule(operator="equal", formula=['"FAIL"'], font=Font(color=RED, bold=True)))
    return ws


def build_result_search(wb):
    ws = wb.create_sheet("RESULT_SEARCH")
    sheet_setup(ws, tab_color=ORANGE)
    home_button(ws, "A1")
    set_widths(ws, [20, 22, 3, 16, 20, 3, 18, 20])
    ws.merge_cells("B2:G2")
    cell(ws, "B2", "ফলাফল অনুসন্ধান", Font(name=FONT_BN, size=15, bold=True, color=WHITE),
         PatternFill("solid", fgColor=NAVY), AL_C)
    ws.row_dimensions[2].height = 30
    cell(ws, "B3", "শিক্ষাবর্ষ:", f_bn(10, True))
    cell(ws, "C3", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "SESSION_LIST", ["C3"])
    define_name(wb, "RS_SES", "RESULT_SEARCH!$C$3")
    cell(ws, "E3", "পরীক্ষা:", f_bn(10, True))
    cell(ws, "F3", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "EXAM_NAME_LIST", ["F3"])
    define_name(wb, "RS_EXAM", "RESULT_SEARCH!$F$3")
    cell(ws, "B4", "শ্রেণি:", f_bn(10, True))
    cell(ws, "C4", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "CLASS_LIST", ["C4"])
    define_name(wb, "RS_CLASS", "RESULT_SEARCH!$C$4")
    cell(ws, "E4", "শাখা:", f_bn(10, True))
    cell(ws, "F4", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    define_name(wb, "RS_SEC", "RESULT_SEARCH!$F$4")
    cell(ws, "B5", "রোল বা Student ID:", f_bn(10, True))
    cell(ws, "C5", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    define_name(wb, "RS_STU", "RESULT_SEARCH!$C$5")
    nav_button(ws, "E5", "🔍 SEARCH RESULT", "RESULT_SEARCH", TEAL, 11)
    nav_button(ws, "G5", "📄 MARKSHEET", "MARKSHEET", PROF_BLUE, 11)
    ws["H1"] = '=IFERROR(MATCH(RS_STU,STU_ID,0),IFERROR(MATCH(RS_STU,STU_ROLL,0),0))'
    define_name(wb, "RS_STUIDX", "RESULT_SEARCH!$H$1")
    ws["H2"] = ('=IF($H$1=0,0,SUMPRODUCT((RES_STU=IF($H$1=0,"",INDEX(STU_ID,$H$1)))*'
                '(RES_EXAM=RS_EXAM)*(RES_SES=RS_SES)*ROW(RES_STU)))')
    define_name(wb, "RS_ROW", "RESULT_SEARCH!$H$2")
    cell(ws, "B7", '=IF(RS_STU="","রোল বা Student ID লিখুন",IF($H$1=0,'
                   '"দুঃখিত! এই তথ্যের কোনো শিক্ষার্থী পাওয়া যায়নি।",'
                   'IF(RS_EXAM="","পরীক্ষা নির্বাচন করুন",IF($H$2=0,"এই পরীক্ষায় শিক্ষার্থীর ফলাফল পাওয়া যায়নি।",'
                   'IF(IFERROR(INDEX(EXAM_PUB,MATCH(RS_EXAM,EXAM_NAME,0)),"NO")<>"YES",'
                   '"এই পরীক্ষার ফলাফল এখনো প্রকাশ করা হয়নি।","✔ ফলাফল নিচে দেখানো হলো")))))',
         f_bn(11, True, RED), BAND_FILL, AL_C, BORDER_ALL)
    ws.merge_cells("B7:H7")
    summary = [
        ("শিক্ষার্থীর নাম", '=IF($H$2=0,"",INDEX(RES_NAME,$H$2))'),
        ("Student ID", '=IF($H$2=0,"",INDEX(RES_STU,$H$2))'),
        ("শ্রেণি / শাখা", '=IF($H$2=0,"",INDEX(RES_CLS,$H$2)&" / "&INDEX(RES_SEC,$H$2))'),
        ("প্রাপ্ত নম্বর", '=IF($H$2=0,"",INDEX(RES_TOTAL,$H$2))'),
        ("শতকরা", '=IF($H$2=0,"",INDEX(RES_PCT,$H$2))'),
        ("GPA", '=IF($H$2=0,"",INDEX(RES_GPA,$H$2))'),
        ("গ্রেড", '=IF($H$2=0,"",INDEX(RES_GRADE,$H$2))'),
        ("ফলাফল", '=IF($H$2=0,"",INDEX(RES_RESULT,$H$2))'),
        ("মেরিট র‍্যাঙ্ক", '=IF($H$2=0,"",INDEX(RES_RANK,$H$2))'),
    ]
    r = 9
    for label, formula in summary:
        cell(ws, "B%d" % r, label, f_bn(10, True), BAND_FILL, AL_L, BORDER_ALL)
        cell(ws, "C%d" % r, formula, f_bn(10, True, NAVY), CALC_FILL, AL_C, BORDER_ALL)
        ws.merge_cells("C%d:D%d" % (r, r))
        r += 1
    ws["C13"].number_format = "0.00"
    ws["C14"].number_format = "0.00"
    cell(ws, "B19", '=IF($H$2=0,"",IF(INDEX(RES_RESULT,$H$2)="NOT ELIGIBLE",'
                    '"এই শিক্ষার্থী পরীক্ষায় অংশগ্রহণের জন্য যোগ্য নয়।",""))',
         f_bn(10, True, RED))
    ws.merge_cells("B19:H19")
    cell(ws, "B21", '=IF($H$2=0,"",IF(AND(INDEX(RES_GPA,$H$2)=0,INDEX(RES_RESULT,$H$2)="PASS"),'
                    '"সতর্কতা: GPA 0 কিন্তু PASS — ফলাফল পুনরায় প্রক্রিয়া করুন।",""))',
         f_bn(9, color="C00000"))
    ws.merge_cells("B21:H21")
    return ws
