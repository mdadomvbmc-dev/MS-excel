# -*- coding: utf-8 -*-
"""Student module sheets (part 2): dashboard, profile 360, attendance,
holidays."""

from wb_helpers import *
from openpyxl.styles import Font, PatternFill
from openpyxl.chart import BarChart, PieChart, LineChart, Reference

BN_PRESENT = "উপস্থিত"
BN_ABSENT = "অনুপস্থিত"
BN_LATE = "বিলম্বে উপস্থিত"
BN_LEAVE = "ছুটি অনুমোদিত"
ATT_MAX_ROW = 10005     # 10,000 attendance records (rows 2..10005)


def build_student_dashboard(wb):
    st = wb.create_sheet("STU_STAGE")
    sheet_setup(st, tab_color=NAVY)
    st.sheet_state = "hidden"
    set_widths(st, [20, 12, 3, 12, 12, 3, 14, 12, 3, 12, 12, 3, 12, 14])
    for i in range(30):
        r = 4 + i
        st["A%d" % r] = '=IF(CLASS_SECTION!$I%d="","",CLASS_SECTION!$I%d)' % (r, r)
        st["B%d" % r] = ('=IF($A{r}="","",SUMPRODUCT((STU_CLS=$A{r})*(STU_SES=STU_SEL_SESSION)*'
                         '(STU_STATUS="চলমান")))').format(r=r)
    for m in range(12):
        r = 4 + m
        st["D%d" % r] = m + 1
        st["E%d" % r] = ('=SUMPRODUCT((STU_SES=STU_SEL_SESSION)*(MONTH(STU_ADM_DATE)={m})*'
                         '(STU_ADM_DATE<>""))').format(m=m + 1)
    att = [(BN_PRESENT, "PRESENT"), (BN_ABSENT, "ABSENT"), (BN_LATE, "LATE"), (BN_LEAVE, "LEAVE")]
    for i, (lbl, code) in enumerate(att):
        r = 4 + i
        st["G%d" % r] = lbl
        st["H%d" % r] = '=COUNTIFS(ATT_STATUS,"%s",ATT_DATE,TODAY())' % code
    st["G8"] = "উপস্থিতি %"
    st["H8"] = ('=IFERROR((COUNTIF(ATT_STATUS,"PRESENT")+COUNTIF(ATT_STATUS,"LATE"))/'
                'MAX(1,COUNTIF(ATT_STATUS,"PRESENT")+COUNTIF(ATT_STATUS,"LATE")+'
                'COUNTIF(ATT_STATUS,"ABSENT"))*100,"")')
    st["J4"] = "পাস"
    st["K4"] = '=COUNTIFS(RES_RESULT,"PASS",RES_SES,STU_SEL_SESSION)'
    st["J5"] = "ফেল"
    st["K5"] = '=COUNTIFS(RES_RESULT,"FAIL",RES_SES,STU_SEL_SESSION)'
    st["J6"] = "অযোগ্য"
    st["K6"] = '=COUNTIFS(RES_RESULT,"NOT ELIGIBLE",RES_SES,STU_SEL_SESSION)'
    for m in range(12):
        r = 4 + m
        st["M%d" % r] = m + 1
        st["N%d" % r] = '=SUMIFS(FEE_PAID,FEE_TXNTYPE,"PAYMENT",FEE_MONTH,%d,FEE_SES,STU_SEL_SESSION)' % (m + 1)

    ws = wb.create_sheet("STUDENT_DASHBOARD")
    sheet_setup(ws, tab_color=TEAL)
    home_button(ws, "A1")
    set_widths(ws, [12, 10, 10, 10, 3, 10, 10, 10, 3, 10, 10, 10, 3, 10, 10, 10])
    ws.merge_cells("B2:P2")
    cell(ws, "B2", "শিক্ষার্থী ড্যাশবোর্ড", Font(name=FONT_BN, size=15, bold=True, color=WHITE),
         PatternFill("solid", fgColor=NAVY), AL_C)
    ws.row_dimensions[2].height = 30
    cell(ws, "B3", "শিক্ষাবর্ষ:", f_bn(10, True))
    cell(ws, "C3", None, f_bn(11), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "SESSION_LIST", ["C3"])
    define_name(wb, "STU_SEL_SESSION", "STUDENT_DASHBOARD!$C$3")
    cell(ws, "E3", "শ্রেণি:", f_bn(10, True))
    cell(ws, "F3", None, f_bn(11), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "CLASS_LIST", ["F3"])
    define_name(wb, "STU_SEL_CLASS", "STUDENT_DASHBOARD!$F$3")
    kpis = [
        ("B5", "মোট শিক্ষার্থী", '=COUNTIFS(STU_SES,STU_SEL_SESSION)', NAVY, None),
        ("F5", "চলমান", '=COUNTIFS(STU_SES,STU_SEL_SESSION,STU_STATUS,"চলমান")', GREEN, None),
        ("J5", "নিষ্ক্রিয়/স্থানান্তরিত", '=B6-F6', ORANGE, None),
        ("N5", "নতুন ভর্তি (এই সেশন)", '=COUNTIFS(STU_SES,STU_SEL_SESSION)', TEAL, None),
        ("B8", "আজ উপস্থিত", '=COUNTIFS(ATT_STATUS,"PRESENT",ATT_DATE,TODAY())', GREEN, None),
        ("F8", "আজ অনুপস্থিত", '=COUNTIFS(ATT_STATUS,"ABSENT",ATT_DATE,TODAY())', RED, None),
        ("J8", "আজ বিলম্বিত", '=COUNTIFS(ATT_STATUS,"LATE",ATT_DATE,TODAY())', GOLD, None),
        ("N8", "সার্বিক উপস্থিতি %", '=STU_STAGE!$H$8', PROF_BLUE, "0.0"),
        ("B11", "পাস", '=STU_STAGE!$K$4', GREEN, None),
        ("F11", "ফেল", '=STU_STAGE!$K$5', RED, None),
        ("J11", "মোট ফি আদায়", '=SUMIFS(FEE_PAID,FEE_TXNTYPE,"PAYMENT",FEE_SES,STU_SEL_SESSION)',
         PROF_BLUE, "#,##0"),
        ("N11", "মোট বকেয়া", '=SUMIFS(FEE_TOTAL,FEE_TXNTYPE,"CHARGE",FEE_SES,STU_SEL_SESSION)'
                             '-SUMIFS(FEE_DISC,FEE_TXNTYPE,"CHARGE",FEE_SES,STU_SEL_SESSION)'
                             '-SUMIFS(FEE_PAID,FEE_TXNTYPE,"PAYMENT",FEE_SES,STU_SEL_SESSION)',
         ORANGE, "#,##0"),
    ]
    for ref, label, formula, color, fmt in kpis:
        col = ref[0]
        row = int(ref[1:])
        ws.merge_cells("%s%d:%s%d" % (col, row, chr(ord(col) + 2), row))
        lc = ws["%s%d" % (col, row)]
        lc.value = label
        lc.font = Font(name=FONT_BN, size=10, bold=True, color=WHITE)
        lc.alignment = AL_C
        for cc in range(ord(col), ord(col) + 3):
            ws.cell(row=row, column=cc).fill = PatternFill("solid", fgColor=color)
        ws.merge_cells("%s%d:%s%d" % (col, row + 1, chr(ord(col) + 2), row + 1))
        vc = ws["%s%d" % (col, row + 1)]
        vc.value = formula
        vc.font = Font(name=FONT_EN, size=14, bold=True, color=color)
        vc.alignment = AL_C
        if fmt:
            vc.number_format = fmt
    nav_button(ws, "B14", "➕ নতুন ভর্তি", "STUDENT_ADMISSION", TEAL, 11)
    nav_button(ws, "F14", "📋 ডাটাবেজ", "STUDENT_DATABASE", NAVY, 11)
    nav_button(ws, "J14", "🗓 উপস্থিতি", "ATTENDANCE_ENTRY", GREEN, 11)
    nav_button(ws, "N14", "📝 ফলাফল", "RESULT_SEARCH", ORANGE, 11)

    def add_chart(kind, anchor, title, col_v, col_c, nrows, pie=False):
        ch = kind()
        ch.title = title
        data = Reference(st, min_col=col_v, min_row=4, max_row=3 + nrows)
        cats = Reference(st, min_col=col_c, min_row=4, max_row=3 + nrows)
        ch.add_data(data, titles_from_data=False)
        ch.set_categories(cats)
        ch.height = 7.5
        ch.width = 13
        if not pie:
            ch.legend = None
        ws.add_chart(ch, anchor)

    add_chart(BarChart, "B16", "শ্রেণিভিত্তিক শিক্ষার্থী", 2, 1, 30)
    add_chart(LineChart, "I16", "মাসিক ভর্তির প্রবণতা", 5, 4, 12)
    add_chart(PieChart, "P16", "আজকের উপস্থিতি", 8, 7, 4, pie=True)
    add_chart(BarChart, "B32", "পরীক্ষার ফলাফল (পাস/ফেল/অযোগ্য)", 11, 10, 3)
    add_chart(LineChart, "I32", "ফি আদায়ের প্রবণতা", 14, 13, 12)
    cell(ws, "B48", "নোট: ড্যাশবোর্ড নির্বাচিত শিক্ষাবর্ষ অনুযায়ী আপডেট হয়। "
                    "ফলাফল পরিসংখ্যান RESULT_PROCESSING টেবিল, ফি পরিসংখ্যান STUDENT_FEES ডাটার উপর ভিত্তি করে।",
         f_bn(9, color="777777"))
    return ws


def build_student_profile(wb):
    ws = wb.create_sheet("STUDENT_PROFILE_360")
    sheet_setup(ws, tab_color=TEAL, freeze="A6")
    home_button(ws, "A1")
    set_widths(ws, [20, 24, 3, 20, 24, 3, 18, 24, 3, 6, 6])
    ws.merge_cells("B2:H2")
    cell(ws, "B2", "শিক্ষার্থী প্রোফাইল ৩৬০", Font(name=FONT_BN, size=15, bold=True, color=WHITE),
         PatternFill("solid", fgColor=NAVY), AL_C)
    ws.row_dimensions[2].height = 30
    cell(ws, "B3", "Student ID / রোল:", f_bn(11, True))
    cell(ws, "C3", None, f_bn(11), INPUT_FILL, AL_L, BORDER_ALL)
    define_name(wb, "P360_STU", "STUDENT_PROFILE_360!$C$3")
    ws["J1"] = '=IFERROR(MATCH(P360_STU,STU_ID,0),IFERROR(MATCH(P360_STU,STU_ROLL,0),0))'
    define_name(wb, "P360_IDX", "STUDENT_PROFILE_360!$J$1")
    cell(ws, "E3", '=IF(P360_STU="","Student ID লিখুন",IF($J$1=0,'
                   '"দুঃখিত! এই তথ্যের কোনো শিক্ষার্থী পাওয়া যায়নি।","প্রোফাইল প্রস্তুত ✔"))',
         f_bn(10, True, RED))
    ws.merge_cells("E3:H3")
    fields = [
        ("নাম (বাংলা)", "STU_NAMEBN", 7), ("Name (English)", "STU_NAMEEN", 8),
        ("Student ID", "STU_ID", 9), ("ভর্তি নং", "STU_ADMNO", 10),
        ("রোল", "STU_ROLL", 11), ("শ্রেণি", "STU_CLS", 12),
        ("শাখা", "STU_SEC", 13), ("শিক্ষাবর্ষ", "STU_SES", 14),
        ("অবস্থা", "STU_STATUS", 15), ("লিঙ্গ", "STU_GENDER", 16),
        ("জন্ম তারিখ", "STU_DOB", 17), ("রক্তের গ্রুপ", "STU_BLOOD", 18),
        ("পিতার নাম", "STU_FNAME", 19), ("পিতার মোবাইল", "STU_FMOB", 20),
        ("মাতার নাম", "STU_MNAME", 21), ("অভিভাবকের নাম", "STU_GUARDIAN", 22),
        ("অভিভাবকের মোবাইল", "STU_GMOB", 23), ("জেলা", "STU_DIST", 24),
        ("ঠিকানা", "STU_ADDR", 25), ("নোট", "STU_NOTE", 26),
    ]
    for label, nm, r in fields:
        cell(ws, "A%d" % r, label, f_bn(10, True), BAND_FILL, AL_L, BORDER_ALL)
        cell(ws, "B%d" % r, '=IF($J$1=0,"",IFERROR(INDEX(%s,$J$1),"—"))' % nm,
             f_bn(10), CALC_FILL, AL_L, BORDER_ALL)
    for i in range(1, 11):
        r = 6 + i - 1
        cell(ws, "F%d" % r, '=IF(INDEX(CF_LABEL,%d)="","Custom %02d",INDEX(CF_LABEL,%d))' % (i, i, i),
             f_bn(10, True), BAND_FILL, AL_L, BORDER_ALL)
        cell(ws, "G%d" % r, '=IF($J$1=0,"",IFERROR(INDEX(STU_C%02d,$J$1),"—"))' % i,
             f_bn(10), CALC_FILL, AL_L, BORDER_ALL)
    for i in range(11, 21):
        r = 6 + i - 11
        cell(ws, "H%d" % r, '=IF(INDEX(CF_LABEL,%d)="","Custom %02d",INDEX(CF_LABEL,%d))' % (i, i, i),
             f_bn(10, True), BAND_FILL, AL_L, BORDER_ALL)
    cell(ws, "F17", "উপস্থিতি সারসংক্ষেপ", f_bn(12, True, WHITE), SUBHEAD_FILL, AL_C, BORDER_ALL)
    ws.merge_cells("F17:I17")
    att_rows = [
        ("মোট রেকর্ড (দিন)", '=COUNTIFS(ATT_SID,P360_STU)'),
        ("উপস্থিত", '=COUNTIFS(ATT_SID,P360_STU,ATT_STATUS,"PRESENT")'),
        ("অনুপস্থিত", '=COUNTIFS(ATT_SID,P360_STU,ATT_STATUS,"ABSENT")'),
        ("বিলম্বিত", '=COUNTIFS(ATT_SID,P360_STU,ATT_STATUS,"LATE")'),
        ("ছুটি", '=COUNTIFS(ATT_SID,P360_STU,ATT_STATUS,"LEAVE")'),
        ("উপস্থিতি %", '=IF(COUNTIFS(ATT_SID,P360_STU)=0,"—",ROUND('
                       '(COUNTIFS(ATT_SID,P360_STU,ATT_STATUS,"PRESENT")'
                       '+IF(SET_LATE_AS_PRESENT="YES",COUNTIFS(ATT_SID,P360_STU,ATT_STATUS,"LATE"),0)'
                       '+IF(SET_LEAVE_POLICY="COUNT_PRESENT",COUNTIFS(ATT_SID,P360_STU,ATT_STATUS,"LEAVE"),0))'
                       '/COUNTIFS(ATT_SID,P360_STU)*100,2))'),
        ("পরীক্ষার যোগ্যতা", '=IF(COUNTIFS(ATT_SID,P360_STU)=0,"তথ্য অসম্পূর্ণ — সতর্কতা!",'
                            'IF(G23>=SET_MIN_ATT,"ELIGIBLE FOR EXAM","NOT ELIGIBLE FOR EXAM"))'),
    ]
    r = 18
    for label, formula in att_rows:
        cell(ws, "F%d" % r, label, f_bn(10, True), BAND_FILL, AL_L, BORDER_ALL)
        cell(ws, "G%d" % r, formula, f_bn(10, True, NAVY), CALC_FILL, AL_C, BORDER_ALL)
        ws.merge_cells("G%d:I%d" % (r, r))
        r += 1
    ws["G23"].number_format = "0.00"
    cell(ws, "A29", "পরীক্ষার ইতিহাস (সর্বশেষ ৫)", f_bn(12, True, WHITE), SUBHEAD_FILL, AL_C, BORDER_ALL)
    ws.merge_cells("A29:E29")
    col_fill_headers(ws, 30, ["শিক্ষাবর্ষ", "পরীক্ষা", "প্রাপ্ত নম্বর", "GPA", "ফলাফল"])
    for i in range(5):
        r = 31 + i
        n = 5 - i
        for col, nm in (("A", "RES_SES"), ("B", "RES_EXAM"), ("C", "RES_TOTAL"),
                        ("D", "RES_GPA"), ("E", "RES_RESULT")):
            cell(ws, "%s%d" % (col, r),
                 '=IFERROR(INDEX(%s,MATCH(%d,$K$41:$K$1040,0)),"")' % (nm, n),
                 f_bn(10), CALC_FILL, AL_C, BORDER_ALL)
        ws["D%d" % r].number_format = "0.00"
    cell(ws, "A38", "ফি সারসংক্ষেপ", f_bn(12, True, WHITE), SUBHEAD_FILL, AL_C, BORDER_ALL)
    ws.merge_cells("A38:E38")
    fee_rows = [
        ("মোট ফি (চার্জ)", '=SUMIFS(FEE_TOTAL,FEE_SID,P360_STU,FEE_TXNTYPE,"CHARGE")'),
        ("মোট ছাড়", '=SUMIFS(FEE_DISC,FEE_SID,P360_STU,FEE_TXNTYPE,"CHARGE")'),
        ("মোট পরিশোধিত", '=SUMIFS(FEE_PAID,FEE_SID,P360_STU,FEE_TXNTYPE,"PAYMENT")'),
        ("বকেয়া", '=B39-B40-B41'),
    ]
    r = 39
    for label, formula in fee_rows:
        cell(ws, "A%d" % r, label, f_bn(10, True), BAND_FILL, AL_L, BORDER_ALL)
        cell(ws, "B%d" % r, formula, f_bn(10, True, NAVY), CALC_FILL, AL_C, BORDER_ALL)
        ws["B%d" % r].number_format = "#,##0"
        r += 1
    nav_button(ws, "A44", "🖨 PRINT PROFILE", "STUDENT_PROFILE_360", GREEN, 11)
    nav_button(ws, "C44", "📄 EXPORT PDF", "STUDENT_PROFILE_360", PROF_BLUE, 11)
    nav_button(ws, "F44", "🗓 VIEW ATTENDANCE", "ATTENDANCE_DATABASE", NAVY, 11)
    nav_button(ws, "H44", "📝 VIEW RESULTS", "RESULT_SEARCH", ORANGE, 11)
    nav_button(ws, "A46", "💰 FEE HISTORY", "STUDENT_FEES", TEAL, 11)
    nav_button(ws, "C46", "✎ UPDATE INFO", "STUDENT_DATABASE", GOLD, 11)
    cell(ws, "A47", "নোট: ছবি যোগ করতে VBA \"Insert Student Photo\" ব্যবহার করুন — ছবি Student ID দিয়ে চিহ্নিত থাকে।",
         f_bn(9, color="777777"), None, AL_L)
    ws.merge_cells("A47:I47")
    for i in range(1000):
        r = 41 + i
        d = 4 + i
        ws["J%d" % r] = '=IF(RESULT_PROCESSING!$F{d}=P360_STU,1,0)'.format(d=d)
        if i == 0:
            ws["K%d" % r] = "=$J%d" % r
        else:
            ws["K%d" % r] = "=$K%d+$J%d" % (r - 1, r)
    return ws


def build_attendance_database(wb):
    ws = wb.create_sheet("ATTENDANCE_DATABASE")
    sheet_setup(ws, tab_color=GREEN, freeze="C2", landscape=True)
    home_button(ws, "K1")
    set_widths(ws, [13, 11, 12, 14, 8, 13, 22, 10, 30])
    col_fill_headers(ws, 1, ["Att ID", "তারিখ", "শিক্ষাবর্ষ", "শ্রেণি", "শাখা",
                             "Student ID", "শিক্ষার্থীর নাম", "Status", "Key (ID|তারিখ|সেশন)"])
    make_table(ws, "tblAttendance", 1, 9, nrows=200)
    for r in (2, 3):
        ws.cell(row=r, column=9).value = '=IF($F%d="","",$F%d&"|"&TEXT($B%d,"yyyy-mm-dd")&"|"&$C%d)' % (r, r, r, r)
        ws.cell(row=r, column=2).number_format = "yyyy-mm-dd"
    names = {"ATT_ID": "A", "ATT_DATE": "B", "ATT_SES": "C", "ATT_CLS": "D",
             "ATT_SEC": "E", "ATT_SID": "F", "ATT_NAME": "G", "ATT_STATUS": "H",
             "ATT_KEY": "I"}
    for n, L in names.items():
        define_name(wb, n, "ATTENDANCE_DATABASE!$%s$2:$%s$%d" % (L, L, ATT_MAX_ROW))
    return ws


def build_attendance_entry(wb):
    ws = wb.create_sheet("ATTENDANCE_ENTRY")
    sheet_setup(ws, tab_color=GREEN, freeze="A8")
    home_button(ws, "A1")
    set_widths(ws, [7, 13, 26, 18, 3, 16, 16, 3, 6, 6])
    ws.merge_cells("A2:J2")
    cell(ws, "A2", "দৈনিক উপস্থিতি এন্ট্রি — নতুন সেশনে সব শিক্ষার্থী স্বয়ংক্রিয়ভাবে \"অনুপস্থিত\" থাকবে; "
                   "যারা উপস্থিত তাদের বদলান।", f_bn(11, True, WHITE), PatternFill("solid", fgColor=GREEN), AL_L)
    ws.row_dimensions[2].height = 24
    cell(ws, "A3", "শিক্ষাবর্ষ:", f_bn(10, True))
    cell(ws, "B3", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "SESSION_LIST", ["B3"])
    define_name(wb, "AE_SES", "ATTENDANCE_ENTRY!$B$3")
    cell(ws, "C3", "তারিখ:", f_bn(10, True))
    cell(ws, "D3", "=TODAY()", f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    ws["D3"].number_format = "yyyy-mm-dd"
    dv_date(ws, ["D3"])
    define_name(wb, "AE_DATE", "ATTENDANCE_ENTRY!$D$3")
    cell(ws, "E3", "শ্রেণি:", f_bn(10, True))
    cell(ws, "F3", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "CLASS_LIST", ["F3"])
    define_name(wb, "AE_CLASS", "ATTENDANCE_ENTRY!$F$3")
    cell(ws, "G3", "শাখা:", f_bn(10, True))
    cell(ws, "H3", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    define_name(wb, "AE_SEC", "ATTENDANCE_ENTRY!$H$3")
    cell(ws, "A5", '=IF($F3="","শ্রেণি নির্বাচন করুন",'
                   'IF(OR(ISNUMBER(SEARCH("|"&WEEKDAY($D3,1)&"|","|"&SET_WEEKLY_HOLIDAYS&"|")),'
                   'COUNTIF(HOL_DATE,$D3)>0),'
                   '"⚠ নির্বাচিত দিন ছুটি — উপস্থিতি সংরক্ষণ করা যাবে না।",'
                   '"✔ শিক্ষার দিন — উপস্থিতি সংরক্ষণ করা যাবে।"))', f_bn(10, True, ORANGE))
    ws.merge_cells("A5:H5")
    nav_button(ws, "A6", "✔ সবাইকে উপস্থিত", "ATTENDANCE_ENTRY", GREEN, 10)
    nav_button(ws, "B6", "✖ সবাইকে অনুপস্থিত", "ATTENDANCE_ENTRY", RED, 10)
    nav_button(ws, "C6", "💾 SAVE ATTENDANCE", "ATTENDANCE_ENTRY", PROF_BLUE, 10)
    nav_button(ws, "E6", "✎ EDIT / VIEW", "ATTENDANCE_DATABASE", NAVY, 10)
    nav_button(ws, "F6", "🖨 PRINT REGISTER", "ATTENDANCE_ENTRY", GOLD, 10)
    col_fill_headers(ws, 7, ["রোল", "Student ID", "শিক্ষার্থীর নাম", "উপস্থিতি"])
    for i in range(100):
        r = 8 + i
        cell(ws, "A%d" % r, '=IF($B{r}="","",IFERROR(INDEX(STU_ROLL,MATCH($B{r},STU_ID,0)),""))'.format(r=r),
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        cell(ws, "B%d" % r, '=IFERROR(INDEX(STU_ID,MATCH(ROW()-7,$T$8:$T$1007,0)-4),"")',
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        cell(ws, "C%d" % r, '=IF($B{r}="","",IFERROR(INDEX(STU_NAMEBN,MATCH($B{r},STU_ID,0)),""))'.format(r=r),
             f_bn(10), CALC_FILL, AL_L, BORDER_ALL)
        cell(ws, "D%d" % r, '=IF($B{r}="","",IFERROR(INDEX(ATT_STATUS_LIST,'
                            'MATCH(INDEX(ATT_STATUS,MATCH($B{r}&"|"&'
                            'TEXT($AE_DATE,"yyyy-mm-dd")&"|"&$AE_SES,ATT_KEY,0)),'
                            '{{"PRESENT","ABSENT","LATE","LEAVE"}},0)),"{abs}"))'.format(r=r, abs=BN_ABSENT),
             f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
        ws.row_dimensions[r].height = 16
    dv_list(ws, "ATT_STATUS_LIST", ["D%d" % (8 + i) for i in range(100)])
    for i in range(1000):
        r = 8 + i
        d = 4 + i
        ws["S%d" % r] = ('=IF(AND(STUDENT_DATABASE!$L{d}="চলমান",STUDENT_DATABASE!$M{d}=$AE_SES,'
                         'OR($AE_CLASS="",STUDENT_DATABASE!$N{d}=$AE_CLASS),'
                         'OR($AE_SEC="",STUDENT_DATABASE!$O{d}=$AE_SEC)),1,0)').format(d=d)
        if i == 0:
            ws["T%d" % r] = "=$S%d" % r
        else:
            ws["T%d" % r] = "=$T%d+$S%d" % (r - 1, r)
    return ws


def build_holiday_calendar(wb):
    ws = wb.create_sheet("HOLIDAY_CALENDAR")
    sheet_setup(ws, tab_color=GOLD, freeze="A4")
    home_button(ws, "A1")
    set_widths(ws, [12, 18, 34, 30])
    cell(ws, "A2", "ছুটির ক্যালেন্ডার — সাপ্তাহিক ছুটি APP_SETTINGS-এ (SET_WEEKLY_HOLIDAYS) নির্ধারিত হয় "
                   "(ডিফল্ট শুক্র-শনি: 6,7)। এখানে সরকারি/প্রতিষ্ঠান/বিশেষ ছুটি যোগ করুন; ছুটির দিন অনুপস্থিত গণ্য হয় না।",
         f_bn(10, color="666666"))
    col_fill_headers(ws, 3, ["তারিখ", "ধরন", "বিবরণ", ""])
    make_table(ws, "tblHoliday", 3, 3)
    for r in (4, 5):
        cell(ws, "A%d" % r, None, f_en(10), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "B%d" % r, None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "C%d" % r, None, f_bn(10), INPUT_FILL, AL_L, BORDER_ALL)
        ws["A%d" % r].number_format = "yyyy-mm-dd"
    dv_list(ws, "HOLIDAY_TYPE_LIST", ["B4", "B5"])
    dv_date(ws, ["A4", "A5"])
    define_name(wb, "HOL_DATE", "HOLIDAY_CALENDAR!$A$4:$A$503")
    define_name(wb, "HOL_TYPE", "HOLIDAY_CALENDAR!$B$4:$B$503")
    define_name(wb, "HOL_DESC", "HOLIDAY_CALENDAR!$C$4:$C$503")
    return ws
