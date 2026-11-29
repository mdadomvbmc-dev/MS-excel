# -*- coding: utf-8 -*-
"""STUDENT_REPORTS sheet: class-wise list, below-threshold attendance,
exam merit list, outstanding dues."""

from wb_helpers import *
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill


def build_student_reports(wb):
    ws = wb.create_sheet("STUDENT_REPORTS")
    sheet_setup(ws, tab_color=GOLD, freeze="A7", landscape=True)
    home_button(ws, "A1")
    set_widths(ws, [20, 12, 12, 3, 14, 20, 10, 10, 3, 8, 22, 8, 10, 3, 18, 14, 14, 5, 12])
    cell(ws, "A2", "শিক্ষার্থী রিপোর্ট সেন্টার — শ্রেণিভিত্তিক তালিকা, ৭৫% নিচের উপস্থিতি, মেধা তালিকা ও বকেয়া।",
         f_bn(10, color="666666"))
    cell(ws, "A4", "শিক্ষাবর্ষ:", f_bn(10, True))
    cell(ws, "B4", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "SESSION_LIST", ["B4"])
    define_name(wb, "SR_SES", "STUDENT_REPORTS!$B$4")
    cell(ws, "D4", "শ্রেণি:", f_bn(10, True))
    cell(ws, "E4", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "CLASS_LIST", ["E4"])
    define_name(wb, "SR_CLS", "STUDENT_REPORTS!$E$4")
    cell(ws, "G4", "পরীক্ষা:", f_bn(10, True))
    cell(ws, "H4", None, f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
    dv_list(ws, "EXAM_NAME_LIST", ["H4"])
    define_name(wb, "SR_EXAM", "STUDENT_REPORTS!$H$4")

    # Block 1: class-wise student counts (A6:C36)
    col_fill_headers(ws, 6, ["শ্রেণি", "চলমান", "নিষ্ক্রিয়"], start_col=1)
    for i in range(30):
        r = 7 + i
        cell(ws, "A%d" % r, '=IF(CLASS_SECTION!$I%d="","",CLASS_SECTION!$I%d)' % (r, r),
             f_bn(10), CALC_FILL, AL_L, BORDER_ALL)
        cell(ws, "B%d" % r, '=IF($A{r}="","",COUNTIFS(STU_CLS,$A{r},STU_SES,$B$4,STU_STATUS,INDEX(STU_STATUS_LIST,1)))'.format(r=r),
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        cell(ws, "C%d" % r, '=IF($A{r}="","",COUNTIFS(STU_CLS,$A{r},STU_SES,$B$4,STU_STATUS,INDEX(STU_STATUS_LIST,2)))'.format(r=r),
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)

    # Block 2: attendance report per student (E6:H106) — STUDENT_DATABASE rows 4..103
    col_fill_headers(ws, 6, ["Student ID", "শিক্ষার্থীর নাম", "উপস্থিতি %", "যোগ্যতা"], start_col=5)
    for i in range(100):
        r = 7 + i
        db = 4 + i
        cell(ws, "E%d" % r, '=IF(STUDENT_DATABASE!$A%d="","",STUDENT_DATABASE!$A%d)' % (db, db),
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        cell(ws, "F%d" % r, '=IF($E{r}="","",IFERROR(INDEX(STU_NAMEBN,MATCH($E{r},STU_ID,0)),""))'.format(r=r),
             f_bn(10), CALC_FILL, AL_L, BORDER_ALL)
        cell(ws, "G%d" % r,
             '=IF($E{r}="","",IF(COUNTIFS(ATT_SID,$E{r})=0,"",'
             '(COUNTIFS(ATT_SID,$E{r},ATT_STATUS,"PRESENT")'
             '+IF(SET_LATE_AS_PRESENT="YES",COUNTIFS(ATT_SID,$E{r},ATT_STATUS,"LATE"),0)'
             '+IF(SET_LEAVE_POLICY="COUNT_PRESENT",COUNTIFS(ATT_SID,$E{r},ATT_STATUS,"LEAVE"),0))'
             '/COUNTIFS(ATT_SID,$E{r},ATT_STATUS,"<>")))'.format(r=r),
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        ws["G%d" % r].number_format = "0.0%"
        cell(ws, "H%d" % r,
             '=IF($E{r}="","",IF($G{r}="","কোনো উপস্থিতির তথ্য নেই",IF($G{r}>=SET_MIN_ATT/100,"ELIGIBLE","NOT ELIGIBLE")))'.format(r=r),
             f_bn(10), CALC_FILL, AL_C, BORDER_ALL)
    ws.conditional_formatting.add("H7:H106",
        CellIsRule(operator="equal", formula=['"NOT ELIGIBLE"'], font=Font(color=RED, bold=True)))
    ws.conditional_formatting.add("H7:H106",
        CellIsRule(operator="equal", formula=['"ELIGIBLE"'], font=Font(color=GREEN, bold=True)))

    # Block 3: merit list for selected exam (J6:N56) — staging col S rows 7..506 over RES rows 4..503
    col_fill_headers(ws, 6, ["মেধাক্রম", "শিক্ষার্থীর নাম", "GPA", "প্রাপ্ত নম্বর", "ফলাফল"], start_col=10)
    for k in range(500):
        r = 7 + k
        res = 4 + k
        ws["S%d" % r] = ('=IF(RESULT_PROCESSING!$C{res}=$H$4,'
                         'IF(RESULT_PROCESSING!$P{res}="",999999,RESULT_PROCESSING!$P{res}),"")'.format(res=res))
    for i in range(50):
        r = 7 + i
        m = 'MATCH(%d,$S$7:$S$506,0)' % (i + 1)
        cell(ws, "J%d" % r, i + 1, f_en(10), None, AL_C, BORDER_ALL)
        cell(ws, "K%d" % r, '=IFERROR(INDEX(RESULT_PROCESSING!$G$4:$G$503,%s),"")' % m,
             f_bn(10), CALC_FILL, AL_L, BORDER_ALL)
        cell(ws, "L%d" % r, '=IFERROR(INDEX(RESULT_PROCESSING!$L$4:$L$503,%s),"")' % m,
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        cell(ws, "M%d" % r, '=IFERROR(INDEX(RESULT_PROCESSING!$I$4:$I$503,%s),"")' % m,
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        cell(ws, "N%d" % r, '=IFERROR(INDEX(RESULT_PROCESSING!$O$4:$O$503,%s),"")' % m,
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
    ws.conditional_formatting.add("N7:N56",
        CellIsRule(operator="equal", formula=['"FAIL"'], font=Font(color=RED, bold=True)))

    # Block 4: exam summary + outstanding dues (P6:R36)
    col_fill_headers(ws, 6, ["ফলাফল সারসংক্ষেপ", "মান", ""], start_col=16)
    summary = [
        ("মোট ফলাফল", '=COUNTIFS(RES_EXAM,$H$4)'),
        ("PASS", '=COUNTIFS(RES_EXAM,$H$4,RES_RESULT,"PASS")'),
        ("FAIL", '=COUNTIFS(RES_EXAM,$H$4,RES_RESULT,"FAIL")'),
        ("অসম্পূর্ণ", '=COUNTIFS(RES_EXAM,$H$4,RES_RESULT,"INCOMPLETE")'),
        ("অযোগ্য", '=COUNTIFS(RES_EXAM,$H$4,RES_RESULT,"NOT ELIGIBLE")'),
    ]
    for i, (lbl, fx) in enumerate(summary):
        r = 7 + i
        cell(ws, "P%d" % r, lbl, f_bn(10), None, AL_L, BORDER_ALL)
        cell(ws, "Q%d" % r, fx, f_en(10), CALC_FILL, AL_C, BORDER_ALL)
    col_fill_headers(ws, 6, ["শ্রেণি", "মোট বকেয়া"], start_col=16)
    ws["P13"] = "শ্রেণিভিত্তিক বকেয়া"
    ws["P13"].font = f_bn(10, True)
    for i in range(12):
        r = 14 + i
        cell(ws, "P%d" % r, '=IF(CLASS_SECTION!$I%d="","",CLASS_SECTION!$I%d)' % (r, r),
             f_bn(10), CALC_FILL, AL_L, BORDER_ALL)
        cell(ws, "Q%d" % r,
             '=IF($P{r}="","",SUMIFS(FEE_TOTAL,FEE_CLS,$P{r},FEE_SES,$B$4,FEE_TXNTYPE,"CHARGE")'
             '-SUMIFS(FEE_DISC,FEE_CLS,$P{r},FEE_SES,$B$4,FEE_TXNTYPE,"CHARGE")'
             '-SUMIFS(FEE_PAID,FEE_CLS,$P{r},FEE_SES,$B$4,FEE_TXNTYPE,"PAYMENT"))'.format(r=r),
             f_en(10), CALC_FILL, AL_C, BORDER_ALL)
        ws["Q%d" % r].number_format = "#,##0"
    return ws
