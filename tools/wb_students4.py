# -*- coding: utf-8 -*-
"""Student module sheets (part 4): marksheet, fees, collection, fee reports."""

from wb_helpers import *
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import CellIsRule

FEE_MAX_ROW = 10003
SUBJ_COUNT = 12


def build_marksheet(wb):
    ws = wb.create_sheet("MARKSHEET")
    sheet_setup(ws, tab_color=NAVY, print_area="A1:F48")
    home_button(ws, "A1")
    set_widths(ws, [26, 12, 12, 12, 12, 14])
    cell(ws, "A2", "=SET_INST_NAME_BN", f_bn(16, True, NAVY), None, AL_C)
    ws.merge_cells("A2:F2")
    cell(ws, "A3", "=SET_INST_ADDRESS", f_bn(10, color="555555"), None, AL_C)
    ws.merge_cells("A3:F3")
    cell(ws, "A4", '="যোগাযোগ: "&SET_INST_PHONE', f_bn(10, color="555555"), None, AL_C)
    ws.merge_cells("A4:F4")
    cell(ws, "A5", "একাডেমিক ট্রান্সক্রিপ্ট / MARKSHEET", f_bn(13, True, WHITE), SUBHEAD_FILL, AL_C)
    ws.merge_cells("A5:F5")
    ws.row_dimensions[5].height = 24
    cell(ws, "B7", "শিক্ষাবর্ষ:", f_bn(10, True), None, AL_R)
    cell(ws, "C7", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "SESSION_LIST", ["C7"])
    define_name(wb, "MS_SES", "MARKSHEET!$C$7")
    cell(ws, "E7", "পরীক্ষা:", f_bn(10, True), None, AL_R)
    cell(ws, "F7", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "EXAM_NAME_LIST", ["F7"])
    define_name(wb, "MS_EXAM", "MARKSHEET!$F$7")
    cell(ws, "B8", "রোল বা Student ID:", f_bn(10, True), None, AL_R)
    cell(ws, "C8", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    define_name(wb, "MS_STU", "MARKSHEET!$C$8")
    nav_button(ws, "E8", "🔍 SEARCH", "MARKSHEET", TEAL, 10)
    nav_button(ws, "F8", "🖨 PRINT", "MARKSHEET", GREEN, 10)
    ws["H1"] = '=IFERROR(MATCH(MS_STU,STU_ID,0),IFERROR(MATCH(MS_STU,STU_ROLL,0),0))'
    define_name(wb, "MS_IDX", "MARKSHEET!$H$1")
    ws["H2"] = ('=IF($H$1=0,0,IFERROR(SUMPRODUCT((RES_STU=INDEX(STU_ID,$H$1))*(RES_EXAM=MS_EXAM)*'
                '(RES_SES=MS_SES)*ROW(RES_STU)),0))')
    define_name(wb, "MS_RESROW", "MARKSHEET!$H$2")
    ws["H3"] = '=IF(MS_EXAM="",0,IF(IFERROR(INDEX(EXAM_PUB,MATCH(MS_EXAM,EXAM_NAME,0)),"NO")="YES",1,0))'
    define_name(wb, "MS_PUB", "MARKSHEET!$H$3")
    ws["H4"] = '=IF($H$1=0,"",INDEX(STU_CLS,$H$1))'
    cell(ws, "A9", '=IF(MS_STU="","রোল বা Student ID লিখুন",IF($H$1=0,'
                   '"দুঃখিত! এই তথ্যের কোনো শিক্ষার্থী পাওয়া যায়নি।",'
                   'IF($H$3=0,"এই পরীক্ষার ফলাফল এখনো প্রকাশ করা হয়নি।",'
                   'IF($H$2=0,"ফলাফল প্রক্রিয়াকরণ হয়নি — RESULT_PROCESSING শিটে PROCESS RESULTS চালান।",""))))',
         f_bn(11, True, RED))
    ws.merge_cells("A9:F9")
    info = [("শিক্ষার্থীর নাম", '=IF(OR($H$1=0,$H$3=0),"",INDEX(STU_NAMEBN,$H$1))', "B"),
            ("Student ID", '=IF(OR($H$1=0,$H$3=0),"",INDEX(STU_ID,$H$1))', "B"),
            ("পিতার নাম", '=IF(OR($H$1=0,$H$3=0),"",INDEX(STU_FNAME,$H$1))', "B")]
    r = 10
    for label, formula, vcol in info:
        cell(ws, "A%d" % r, label, f_bn(10, True), BAND_FILL, AL_L, BORDER_ALL)
        cell(ws, "%s%d" % (vcol, r), formula, f_bn(10), CALC_FILL, AL_L, BORDER_ALL)
        ws.merge_cells("B%d:D%d" % (r, r))
        r += 1
    info2 = [("রোল", '=IF(OR($H$1=0,$H$3=0),"",INDEX(STU_ROLL,$H$1))'),
             ("শ্রেণি / শাখা", '=IF(OR($H$1=0,$H$3=0),"",INDEX(STU_CLS,$H$1)&" / "&INDEX(STU_SEC,$H$1))'),
             ("শিক্ষাবর্ষ", '=IF(OR($H$1=0,$H$3=0),"",INDEX(STU_SES,$H$1))')]
    r = 10
    for label, formula in info2:
        cell(ws, "E%d" % r, label, f_bn(10, True), BAND_FILL, AL_L, BORDER_ALL)
        cell(ws, "F%d" % r, formula, f_bn(10), CALC_FILL, AL_C, BORDER_ALL)
        r += 1
    hdrs = ["বিষয়", "পূর্ণমান", "প্রাপ্ত", "গ্রেড", "পয়েন্ট", "ধরন"]
    for i, h in enumerate(hdrs):
        cell(ws, "%s14" % get_column_letter(1 + i), h, f_bn(10, True, WHITE), HEAD_FILL, AL_C, BORDER_ALL)
    top = 15
    for i in range(SUBJ_COUNT):
        r = top + i
        pos = 'IFERROR(MATCH(%d,$J$33:$J$332,0),0)' % (i + 1)
        cell(ws, "A%d" % r, '=IF($H$3=0,"",IFERROR(INDEX(SUBJ_NAME,%s),""))' % pos,
             f_bn(10), CALC_FILL, AL_L, BORDER_ALL)
        cell(ws, "B%d" % r, '=IF($A{r}="","",IFERROR(INDEX(SUBJ_FULL,%s),""))'.format(r=r) % pos,
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        key = ('IFERROR(INDEX(EXAM_ID,MATCH(MS_EXAM,EXAM_NAME,0)),"")&"|"&'
               'IFERROR(INDEX(SUBJ_ID,%s),"")&"|"&IFERROR(INDEX(STU_ID,$H$1),"")') % pos
        cell(ws, "C%d" % r, '=IF($A{r}="","",IF(IFERROR(INDEX(MRK_ABS,MATCH({key},MRK_KEY,0)),"N")="Y",'
                            '"—",IFERROR(INDEX(MRK_OBT,MATCH({key},MRK_KEY,0)),"")))'.format(r=r, key=key),
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        cell(ws, "D%d" % r, '=IF(OR($A{r}="",$C{r}="—",$C{r}=""),"—",IFERROR(VLOOKUP($C{r},GRADE_LUT,3,TRUE),"—"))'.format(r=r),
             f_bn(10), CALC_FILL, AL_C, BORDER_ALL)
        cell(ws, "E%d" % r, '=IF(OR($A{r}="",$C{r}="—",$C{r}=""),"",IFERROR(VLOOKUP($C{r},GRADE_LUT,4,TRUE),""))'.format(r=r),
             f_bn(10), CALC_FILL, AL_C, BORDER_ALL)
        cell(ws, "F%d" % r, '=IF($A{r}="","",IFERROR(INDEX(SUBJ_TYPE,%s),""))'.format(r=r) % pos,
             f_bn(9), CALC_FILL, AL_C, BORDER_ALL)
        cell(ws, "G%d" % r, '=IF(ISNUMBER($E{r}),$E{r},0)'.format(r=r), f_en(9), None, AL_C)
        cell(ws, "H%d" % r, '=IF($F{r}="ঐচ্ছিক",N($E{r}),0)'.format(r=r), f_en(9), None, AL_C)
        cell(ws, "I%d" % r, '=IF(IFERROR(INDEX(MRK_ABS,MATCH({key},MRK_KEY,0)),"N")="Y",1,0)'.format(key=key),
             f_en(9), None, AL_C)
    top_i = top
    bot_i = top + SUBJ_COUNT - 1
    srow = bot_i + 2
    summary = [
        ("মোট পূর্ণমান", '=SUM(B%d:B%d)' % (top_i, bot_i), "#,##0"),
        ("মোট প্রাপ্ত নম্বর", '=SUM(C%d:C%d)' % (top_i, bot_i), "#,##0"),
        ("শতকরা %", '=IF(B%d=0,"",ROUND(C%d/B%d*100,2))' % (srow, srow + 1, srow), "0.00"),
        ("GPA", '=IF(COUNTIF(F{t}:F{b},"আবশ্যিক")=0,"",ROUND('
                'IF(SET_OPT_POLICY="EXCLUDE",SUMIF(F{t}:F{b},"আবশ্যিক",G{t}:G{b})/COUNTIF(F{t}:F{b},"আবশ্যিক"),'
                'IF(SET_OPT_POLICY="BONUS_ABOVE_2",SUMIF(F{t}:F{b},"আবশ্যিক",G{t}:G{b})/COUNTIF(F{t}:F{b},"আবশ্যিক")'
                '+MIN(2,MAX(0,MAX(H{t}:H{b})-2)),'
                '(SUMIF(F{t}:F{b},"আবশ্যিক",G{t}:G{b})+SUMIF(F{t}:F{b},"ঐচ্ছিক",G{t}:G{b}))/'
                '(COUNTIF(F{t}:F{b},"আবশ্যিক")+COUNTIF(F{t}:F{b},"ঐচ্ছিক")))),2))'.format(t=top_i, b=bot_i), "0.00"),
        ("ফাইনাল গ্রেড", '=IF(E{g}="","",IFERROR(VLOOKUP(E{g},GPA_LUT,2,TRUE),"—"))'.format(g=srow + 3), None),
        ("ব্যর্থ আবশ্যিক বিষয়", '=SUMPRODUCT((F{t}:F{b}="আবশ্যিক")*(E{t}:E{b}=0))'.format(t=top_i, b=bot_i), None),
        ("ফলাফল", '=IF($H$2=0,"",IF(IFERROR(INDEX(RES_RESULT,$H$2),"")="NOT ELIGIBLE","NOT ELIGIBLE",'
                  'IF(F{s}>0,"FAIL",IF(SUMPRODUCT(($A{t}:$A{b}<>"")*($E{t}:$E{b}="")*($I{t}:$I{b}=0))>0,'
                  '"অসম্পূর্ণ","PASS")))'.format(s=srow + 5, t=top_i, b=bot_i), None),
    ]
    r = srow
    for label, formula, fmt in summary:
        cell(ws, "A%d" % r, label, f_bn(10, True), BAND_FILL, AL_L, BORDER_ALL)
        c = cell(ws, "C%d" % r, formula, f_bn(10, True, NAVY), CALC_FILL, AL_C, BORDER_ALL)
        if fmt:
            c.number_format = fmt
        r += 1
    ar = srow + len(summary) + 1
    cell(ws, "A%d" % ar, "উপস্থিতি %", f_bn(10, True), BAND_FILL, AL_L, BORDER_ALL)
    cell(ws, "C%d" % ar, '=IF(COUNTIFS(ATT_SID,$B$11)=0,"—",ROUND('
                         '(COUNTIFS(ATT_SID,$B$11,ATT_STATUS,"PRESENT")'
                         '+IF(SET_LATE_AS_PRESENT="YES",COUNTIFS(ATT_SID,$B$11,ATT_STATUS,"LATE"),0)'
                         '+IF(SET_LEAVE_POLICY="COUNT_PRESENT",COUNTIFS(ATT_SID,$B$11,ATT_STATUS,"LEAVE"),0))'
                         '/COUNTIFS(ATT_SID,$B$11)*100,2))', f_bn(10, True, NAVY), CALC_FILL, AL_C, BORDER_ALL)
    cell(ws, "A%d" % (ar + 1), "পরীক্ষার যোগ্যতা", f_bn(10, True), BAND_FILL, AL_L, BORDER_ALL)
    cell(ws, "C%d" % (ar + 1), '=IF(COUNTIFS(ATT_SID,$B$11)=0,"তথ্য অসম্পূর্ণ",'
                               'IF(C{a}>=SET_MIN_ATT,"ELIGIBLE","NOT ELIGIBLE"))'.format(a=ar),
         f_bn(10, True, NAVY), CALC_FILL, AL_C, BORDER_ALL)
    fr = ar + 3
    cell(ws, "A%d" % fr, '="ফলাফল প্রকাশ: "&IFERROR(TEXT(INDEX(EXAM_RESDATE,MATCH(MS_EXAM,EXAM_NAME,0)),"yyyy-mm-dd"),"—")',
         f_bn(10, color="333333"))
    ws.merge_cells("A%d:B%d" % (fr, fr))
    cell(ws, "A%d" % (fr + 2), "শ্রেণি শিক্ষকের স্বাক্ষর", f_bn(10), None, AL_C)
    ws.merge_cells("A%d:B%d" % (fr + 2, fr + 2))
    cell(ws, "D%d" % (fr + 2), "প্রধান শিক্ষকের স্বাক্ষর ও সিল", f_bn(10), None, AL_C)
    ws.merge_cells("D%d:E%d" % (fr + 2, fr + 2))
    for i in range(300):
        r = 33 + i
        d = 4 + i
        ws["I%d" % r] = ('=IF(AND(SUBJECT_MANAGEMENT!$J{d}="Y",SUBJECT_MANAGEMENT!$D{d}=$H$4),1,0)').format(d=d)
        if i == 0:
            ws["J%d" % r] = "=$I%d" % r
        else:
            ws["J%d" % r] = "=$J%d+$I%d" % (r - 1, r)
    return ws


def build_student_fees(wb):
    ws = wb.create_sheet("STUDENT_FEES")
    sheet_setup(ws, tab_color=GOLD, freeze="D4", landscape=True)
    home_button(ws, "A1")
    set_widths(ws, [14, 11, 13, 22, 14, 12, 18, 9, 12, 10, 12, 11, 12, 16, 20])
    cell(ws, "A2", "ফি লেজার — প্রতিটি সারি হয় CHARGE (ফি বসানো) নয়তো PAYMENT (আদায়)। পেমেন্ট এন্ট্রির জন্য "
                   "FEE_COLLECTION শিট ব্যবহার করুন; পুরোনো পেমেন্ট রেকর্ড কখনো মুছবেন না।", f_bn(10, color="666666"))
    col_fill_headers(ws, 3, ["Fee ID", "Type", "Student ID", "শিক্ষার্থীর নাম", "শ্রেণি",
                             "শিক্ষাবর্ষ", "ফি-র ধরন", "মাস", "মোট (চার্জ)", "ছাড়",
                             "পরিশোধিত", "তারিখ", "মাধ্যম", "রিসিট নং", "নোট"])
    make_table(ws, "tblFees", 3, 15, nrows=100)
    for r in (4, 5):
        for col in range(1, 16):
            c = ws.cell(row=r, column=col)
            c.fill = INPUT_FILL
            c.border = BORDER_ALL
            c.font = f_bn(10) if col in (4, 7) else f_en(10)
        ws["L%d" % r].number_format = "yyyy-mm-dd"
    names = {"FEE_ID": "A", "FEE_TXNTYPE": "B", "FEE_SID": "C", "FEE_SNAME": "D",
             "FEE_CLS": "E", "FEE_SES": "F", "FEE_TYPE": "G", "FEE_MONTH": "H",
             "FEE_TOTAL": "I", "FEE_DISC": "J", "FEE_PAID": "K", "FEE_DATE": "L",
             "FEE_METHOD": "M", "FEE_RCPT": "N", "FEE_NOTE": "O"}
    for n, L in names.items():
        define_name(wb, n, "STUDENT_FEES!$%s$4:$%s$%d" % (L, L, FEE_MAX_ROW))
    dv_list(ws, "FEE_TYPE_LIST", ["G4", "G5"])
    dv_list(ws, "SESSION_LIST", ["F4", "F5"])
    dv_list(ws, "PAY_METHODS", ["M4", "M5"])
    dv_list(ws, "FEE_TXN_LIST", ["B4", "B5"])
    return ws


def build_fee_collection(wb):
    ws = wb.create_sheet("FEE_COLLECTION")
    sheet_setup(ws, tab_color=GOLD)
    home_button(ws, "A1")
    set_widths(ws, [22, 24, 3, 22, 24, 3, 22, 24])
    ws.merge_cells("B2:H2")
    cell(ws, "B2", "ফি আদায় (Payment Collection)", Font(name=FONT_BN, size=15, bold=True, color=WHITE),
         PatternFill("solid", fgColor=GOLD), AL_C)
    ws.row_dimensions[2].height = 30
    cell(ws, "B3", "Student ID:", f_bn(10, True))
    cell(ws, "C3", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    define_name(wb, "FC_SID", "FEE_COLLECTION!$C$3")
    cell(ws, "B4", "নাম:", f_bn(10, True))
    cell(ws, "C4", '=IF($C$3="","",IFERROR(INDEX(STU_NAMEBN,MATCH($C$3,STU_ID,0)),"শিক্ষার্থী পাওয়া যায়নি"))',
         f_bn(10), CALC_FILL, AL_L, BORDER_ALL)
    ws.merge_cells("C4:D4")
    cell(ws, "B5", "শ্রেণি:", f_bn(10, True))
    cell(ws, "C5", '=IF($C$3="","",IFERROR(INDEX(STU_CLS,MATCH($C$3,STU_ID,0)),""))',
         f_bn(10), CALC_FILL, AL_C, BORDER_ALL)
    cell(ws, "B6", "মোট বকেয়া:", f_bn(10, True))
    cell(ws, "C6", '=IF($C$3="","",ROUND(SUMIFS(FEE_TOTAL,FEE_SID,$C$3,FEE_TXNTYPE,"CHARGE")'
                   '-SUMIFS(FEE_DISC,FEE_SID,$C$3,FEE_TXNTYPE,"CHARGE")'
                   '-SUMIFS(FEE_PAID,FEE_SID,$C$3,FEE_TXNTYPE,"PAYMENT"),2))',
         f_bn(10, True, RED), CALC_FILL, AL_C, BORDER_ALL)
    ws["C6"].number_format = "#,##0"
    cell(ws, "E3", "ফি-র ধরন:", f_bn(10, True))
    cell(ws, "F3", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "FEE_TYPE_LIST", ["F3"])
    define_name(wb, "FC_TYPE", "FEE_COLLECTION!$F$3")
    cell(ws, "E4", "মাস (1-12):", f_bn(10, True))
    cell(ws, "F4", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_decimal(ws, ["F4"], 1, 12)
    define_name(wb, "FC_MONTH", "FEE_COLLECTION!$F$4")
    cell(ws, "E5", "পরিমাণ:", f_bn(10, True))
    cell(ws, "F5", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_decimal(ws, ["F5"], 0, 100000000)
    define_name(wb, "FC_AMT", "FEE_COLLECTION!$F$5")
    cell(ws, "E6", "পেমেন্ট মাধ্যম:", f_bn(10, True))
    cell(ws, "F6", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "PAY_METHODS", ["F6"])
    define_name(wb, "FC_METHOD", "FEE_COLLECTION!$F$6")
    cell(ws, "E7", "তারিখ:", f_bn(10, True))
    cell(ws, "F7", "=TODAY()", f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    ws["F7"].number_format = "yyyy-mm-dd"
    dv_date(ws, ["F7"])
    define_name(wb, "FC_DATE", "FEE_COLLECTION!$F$7")
    nav_button(ws, "B8", "💾 SAVE PAYMENT", "FEE_COLLECTION", GREEN, 11)
    nav_button(ws, "D8", "🧾 রিসিট প্রিন্ট", "FEE_COLLECTION", PROF_BLUE, 11)
    cell(ws, "B10", "রিসিট (প্রিন্ট এলাকা)", f_bn(11, True, WHITE), SUBHEAD_FILL, AL_C, BORDER_ALL)
    ws.merge_cells("B10:H10")
    receipt = [
        ("রিসিট নং", '=IF(COUNTA(FEE_RCPT)=0,"—",INDEX(FEE_RCPT,COUNTA(FEE_RCPT)))'),
        ("তারিখ", '=IF(COUNTA(FEE_RCPT)=0,"—",TEXT(INDEX(FEE_DATE,COUNTA(FEE_RCPT)),"yyyy-mm-dd"))'),
        ("শিক্ষার্থী", '=IF(COUNTA(FEE_RCPT)=0,"—",INDEX(FEE_SNAME,COUNTA(FEE_RCPT))&" ("&INDEX(FEE_SID,COUNTA(FEE_RCPT))&")")'),
        ("ফি-র ধরন / মাস", '=IF(COUNTA(FEE_RCPT)=0,"—",INDEX(FEE_TYPE,COUNTA(FEE_RCPT))&" / "&INDEX(FEE_MONTH,COUNTA(FEE_RCPT)))'),
        ("পরিমাণ", '=IF(COUNTA(FEE_RCPT)=0,"—",INDEX(FEE_PAID,COUNTA(FEE_RCPT)))'),
        ("মাধ্যম", '=IF(COUNTA(FEE_RCPT)=0,"—",INDEX(FEE_METHOD,COUNTA(FEE_RCPT)))'),
    ]
    r = 12
    for label, formula in receipt:
        cell(ws, "B%d" % r, label, f_bn(10, True), BAND_FILL, AL_L, BORDER_ALL)
        cell(ws, "C%d" % r, formula, f_bn(10), CALC_FILL, AL_L, BORDER_ALL)
        ws.merge_cells("C%d:E%d" % (r, r))
        r += 1
    cell(ws, "B19", '="প্রাপকের স্বাক্ষর — "&SET_INST_NAME_BN', f_bn(10, color="555555"))
    ws.merge_cells("B19:E19")
    return ws


def build_fee_reports(wb):
    ws = wb.create_sheet("FEE_REPORTS")
    sheet_setup(ws, tab_color=GOLD, freeze="A5", landscape=True)
    home_button(ws, "A1")
    set_widths(ws, [20, 14, 14, 14, 3, 14, 14, 14, 3, 16, 14, 14])
    cell(ws, "A2", "ফি রিপোর্ট — শিক্ষাবর্ষ নির্বাচন করুন; শ্রেণিভিত্তিক বকেয়া, মাসিক আদায় ও ফি-র ধরন অনুযায়ী সারসংক্ষেপ।",
         f_bn(10, color="666666"))
    cell(ws, "A4", "শিক্ষাবর্ষ:", f_bn(10, True))
    cell(ws, "B4", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "SESSION_LIST", ["B4"])
    define_name(wb, "FR_SES", "FEE_REPORTS!$B$4")
    col_fill_headers(ws, 5, ["শ্রেণি", "মোট চার্জ", "মোট আদায়", "বকেয়া"], start_col=1)
    for i in range(30):
        r = 6 + i
        cell(ws, "A%d" % r, '=IF(CLASS_SECTION!$I%d="","",CLASS_SECTION!$I%d)' % (r, r), f_bn(10), CALC_FILL, AL_L, BORDER_ALL)
        cell(ws, "B%d" % r, '=IF($A{r}="","",SUMIFS(FEE_TOTAL,FEE_CLS,$A{r},FEE_SES,$B$4,FEE_TXNTYPE,"CHARGE"))'.format(r=r),
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        cell(ws, "C%d" % r, '=IF($A{r}="","",SUMIFS(FEE_PAID,FEE_CLS,$A{r},FEE_SES,$B$4,FEE_TXNTYPE,"PAYMENT"))'.format(r=r),
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        cell(ws, "D%d" % r, '=IF($A{r}="","",B{r}-C{r}-SUMIFS(FEE_DISC,FEE_CLS,$A{r},FEE_SES,$B$4,FEE_TXNTYPE,"CHARGE"))'.format(r=r),
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        ws["D%d" % r].number_format = "#,##0"
    ws["B6"].number_format = "#,##0"
    ws["C6"].number_format = "#,##0"
    col_fill_headers(ws, 5, ["মাস", "আদায়"], start_col=6)
    months = ["জানুয়ারি", "ফেব্রুয়ারি", "মার্চ", "এপ্রিল", "মে", "জুন",
              "জুলাই", "আগস্ট", "সেপ্টেম্বর", "অক্টোবর", "নভেম্বর", "ডিসেম্বর"]
    for m in range(12):
        r = 6 + m
        cell(ws, "F%d" % r, months[m], f_bn(10), None, AL_L, BORDER_ALL)
        cell(ws, "G%d" % r, '=SUMIFS(FEE_PAID,FEE_TXNTYPE,"PAYMENT",FEE_MONTH,%d,FEE_SES,$B$4)' % (m + 1),
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        ws["G%d" % r].number_format = "#,##0"
    col_fill_headers(ws, 5, ["ফি-র ধরন", "চার্জ", "আদায়"], start_col=9)
    fee_types = ["ভর্তি ফি", "মাসিক বেতন", "পরীক্ষা ফি", "রেজিস্ট্রেশন ফি", "লাইব্রেরি ফি", "অন্যান্য ফি"]
    for i, ft in enumerate(fee_types):
        r = 6 + i
        cell(ws, "I%d" % r, ft, f_bn(10), None, AL_L, BORDER_ALL)
        cell(ws, "J%d" % r, '=SUMIFS(FEE_TOTAL,FEE_TYPE,$I{r},FEE_SES,$B$4,FEE_TXNTYPE,"CHARGE")'.format(r=r),
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        cell(ws, "K%d" % r, '=SUMIFS(FEE_PAID,FEE_TYPE,$I{r},FEE_SES,$B$4,FEE_TXNTYPE,"PAYMENT")'.format(r=r),
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        ws["J%d" % r].number_format = "#,##0"
        ws["K%d" % r].number_format = "#,##0"
    return ws


def build_academic_calendar(wb):
    ws = wb.create_sheet("ACADEMIC_CALENDAR")
    sheet_setup(ws, tab_color=TEAL, freeze="A5", landscape=True)
    home_button(ws, "A1")
    set_widths(ws, [16, 12, 14, 14, 3, 14, 30, 16])
    cell(ws, "A2", "একাডেমিক ক্যালেন্ডার — মাসভিত্তিক ছুটির সংখ্যা ও গুরুত্বপূর্ণ ঘটনার তালিকা।", f_bn(10, color="666666"))
    cell(ws, "A4", "শিক্ষাবর্ষ:", f_bn(10, True))
    cell(ws, "B4", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "SESSION_LIST", ["B4"])
    define_name(wb, "AC_SES", "ACADEMIC_CALENDAR!$B$4")
    col_fill_headers(ws, 4, ["মাস", "ছুটির দিন", "পরীক্ষা", "ঘটনা"], start_col=1)
    months = ["জানুয়ারি", "ফেব্রুয়ারি", "মার্চ", "এপ্রিল", "মে", "জুন",
              "জুলাই", "আগস্ট", "সেপ্টেম্বর", "অক্টোবর", "নভেম্বর", "ডিসেম্বর"]
    for m in range(12):
        r = 5 + m
        cell(ws, "A%d" % r, months[m], f_bn(10), None, AL_L, BORDER_ALL)
        cell(ws, "B%d" % r, '=SUMPRODUCT((MONTH(HOL_DATE)=%d)*(HOL_DATE<>""))' % (m + 1),
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        cell(ws, "C%d" % r, '=COUNTIFS(EXAM_SES,$B$4,EXAM_NAME,"?*",EXAM_ID,"<>")', f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        if m == 0:
            ws["C%d" % r] = ""
    col_fill_headers(ws, 4, ["তারিখ", "ঘটনা", "ধরন"], start_col=6)
    for i in range(30):
        r = 5 + i
        cell(ws, "F%d" % r, None, f_en(10), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "G%d" % r, None, f_bn(10), INPUT_FILL, AL_L, BORDER_ALL)
        cell(ws, "H%d" % r, None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
        ws["F%d" % r].number_format = "yyyy-mm-dd"
    dv_date(ws, ["F%d" % (5 + i) for i in range(30)])
    return ws
