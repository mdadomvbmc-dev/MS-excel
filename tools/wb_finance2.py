# -*- coding: utf-8 -*-
"""Finance module sheets (part 2): entry forms, categories, budget, savings,
debt, search, reports."""

from wb_helpers import *
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule


def build_expense_categories(wb):
    ws = wb.create_sheet("EXPENSE_CATEGORIES")
    sheet_setup(ws, tab_color=GOLD, freeze="A4")
    home_button(ws, "A1")
    set_widths(ws, [22, 12, 8, 4, 8, 22, 24, 24])
    cell(ws, "A2", "ব্যয়ের খাত ব্যবস্থাপনা — নতুন খাত যোগ করলে ড্রপডাউন স্বয়ংক্রিয়ভাবে আপডেট হবে।", f_bn(10, color="666666"))
    col_fill_headers(ws, 3, ["খাতের নাম (Category)", "সক্রিয়? (Y/N)", "ক্রম"])
    cats = ["খাবার", "যাতায়াত", "বাসা ভাড়া", "বিদ্যুৎ বিল", "ইন্টারনেট বিল",
            "মোবাইল রিচার্জ", "চিকিৎসা", "শিক্ষা", "পোশাক", "বাজার",
            "বিনোদন", "ব্যক্তিগত খরচ", "অন্যান্য"]
    for i, cname in enumerate(cats):
        r = 4 + i
        cell(ws, "A%d" % r, cname, f_bn(11), INPUT_FILL, AL_L, BORDER_ALL)
        cell(ws, "B%d" % r, "Y", f_en(11), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "C%d" % r, i + 1, f_en(10), None, AL_C, BORDER_ALL)
    make_table(ws, "tblExpCat", 3, 3, nrows=len(cats))
    dv_list(ws, "YES_NO", ["B4", "B5", "B6", "B7", "B8", "B9", "B10", "B11", "B12", "B13",
                           "B14", "B15", "B16", "B17", "B18", "B19", "B20"])
    cell(ws, "F3", "সক্রিয় তালিকা (স্বয়ংক্রিয়)", f_bn(9, True, WHITE), HEAD_FILL, AL_C, BORDER_ALL)
    for i in range(40):
        r = 4 + i
        ws["G%d" % r] = '=IF(AND($A{r}<>"",$B{r}="Y"),COUNTIF($B$4:$B{r},"Y"),"")'.format(r=r)
        ws["F%d" % r] = '=IFERROR(INDEX($A$4:$A$43,MATCH(ROW()-3,$G$4:$G$43,0)),"")'
    define_name(wb, "EXP_CAT_LIST",
                'OFFSET(EXPENSE_CATEGORIES!$F$4,0,0,MAX(1,COUNTIF(EXPENSE_CATEGORIES!$F$4:$F$43,"?*")),1)')
    cell(ws, "H3", "উপখাত নোট", f_bn(9, True, WHITE), HEAD_FILL, AL_C, BORDER_ALL)
    cell(ws, "H4", "উপখাত সরাসরি লেনদেনে লিখুন; প্রয়োজনে এখানে তালিকা রাখুন।", f_bn(9, color="888888"))
    return ws


def build_income_categories(wb):
    ws = wb.create_sheet("INCOME_CATEGORIES")
    sheet_setup(ws, tab_color=GOLD, freeze="A4")
    home_button(ws, "A1")
    set_widths(ws, [24, 12, 8, 4, 8, 24])
    cell(ws, "A2", "আয়ের খাত ব্যবস্থাপনা — মাসিক বেতন ছাড়াও কাস্টম আয়ের খাত যোগ করুন।", f_bn(10, color="666666"))
    col_fill_headers(ws, 3, ["আয়ের খাত", "সক্রিয়? (Y/N)", "ক্রম"])
    cats = ["মাসিক বেতন", "বোনাস", "ভাতা", "টিউশন আয়", "ব্যবসায় আয়",
            "ফ্রিল্যান্স আয়", "অন্যান্য আয়"]
    for i, cname in enumerate(cats):
        r = 4 + i
        cell(ws, "A%d" % r, cname, f_bn(11), INPUT_FILL, AL_L, BORDER_ALL)
        cell(ws, "B%d" % r, "Y", f_en(11), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "C%d" % r, i + 1, f_en(10), None, AL_C, BORDER_ALL)
    make_table(ws, "tblIncCat", 3, 3, nrows=len(cats))
    dv_list(ws, "YES_NO", ["B4", "B5", "B6", "B7", "B8", "B9", "B10", "B11", "B12", "B13"])
    cell(ws, "F3", "সক্রিয় তালিকা (স্বয়ংক্রিয়)", f_bn(9, True, WHITE), HEAD_FILL, AL_C, BORDER_ALL)
    for i in range(40):
        r = 4 + i
        ws["G%d" % r] = '=IF(AND($A{r}<>"",$B{r}="Y"),COUNTIF($B$4:$B{r},"Y"),"")'.format(r=r)
        ws["F%d" % r] = '=IFERROR(INDEX($A$4:$A$43,MATCH(ROW()-3,$G$4:$G$43,0)),"")'
    define_name(wb, "INC_CAT_LIST",
                'OFFSET(INCOME_CATEGORIES!$F$4,0,0,MAX(1,COUNTIF(INCOME_CATEGORIES!$F$4:$F$43,"?*")),1)')
    return ws


def _entry_form(ws, title, rows, submit_label="✔ সংরক্ষণ করুন (SUBMIT)"):
    ws.merge_cells("A2:D2")
    cell(ws, "A2", title, Font(name=FONT_BN, size=14, bold=True, color=WHITE),
         PatternFill("solid", fgColor=TEAL), AL_C)
    ws.row_dimensions[2].height = 28
    r = 4
    dvlist_cells = {}
    for label, default, kind, arg in rows:
        cell(ws, "A%d" % r, label, f_bn(11, True), BAND_FILL, AL_L, BORDER_ALL)
        c = cell(ws, "B%d" % r, default, f_bn(11), INPUT_FILL, AL_L, BORDER_ALL)
        if kind == "num":
            c.number_format = "#,##0.00"
            dv_decimal(ws, ["B%d" % r])
        elif kind == "date":
            c.number_format = "yyyy-mm-dd"
            dv_date(ws, ["B%d" % r])
        elif kind == "dropdown":
            dvlist_cells.setdefault(arg, []).append("B%d" % r)
        ws.row_dimensions[r].height = 22
        r += 1
    for lr, cells_ in dvlist_cells.items():
        dv_list(ws, lr, cells_)
    btn_row = r + 1
    ws.merge_cells("A%d:B%d" % (btn_row, btn_row))
    cell(ws, "A%d" % btn_row, submit_label, Font(name=FONT_BN, size=12, bold=True, color=WHITE),
         PatternFill("solid", fgColor=GREEN), AL_C, BORDER_ALL)
    note_row = btn_row + 2
    ws.merge_cells("A%d:D%d" % (note_row, note_row))
    cell(ws, "A%d" % note_row,
         "দ্রষ্টব্য: SUBMIT বাটন কাজ করার জন্য ম্যাক্রো চালু থাকতে হবে। ম্যাক্রো বন্ধ থাকলে "
         "সরাসরি FINANCE_TRANSACTIONS শিটে তথ্য লিখুন।", f_bn(9, color=RED), None, AL_L)
    return btn_row


def build_expense_entry(wb):
    ws = wb.create_sheet("EXPENSE_ENTRY")
    sheet_setup(ws, tab_color=RED, freeze="A4")
    home_button(ws, "A1")
    set_widths(ws, [26, 30, 4, 26, 30])
    rows = [
        ("তারিখ (Date)", "=TODAY()", "date", None),
        ("ব্যয়ের খাত (Category)", None, "dropdown", "EXP_CAT_LIST"),
        ("উপখাত (Subcategory)", None, "text", None),
        ("বিবরণ (Description)", None, "text", None),
        ("পরিমাণ (Amount ৳)", None, "num", None),
        ("পেমেন্ট মাধ্যম", None, "dropdown", "PAY_METHODS"),
        ("নোট (Notes)", None, "text", None),
    ]
    _entry_form(ws, "🧾 দৈনিক ব্যয় এন্ট্রি — EXPENSE ENTRY", rows)
    for n, ref in [("EXP_DATE", "$B$4"), ("EXP_CAT", "$B$5"), ("EXP_SUB", "$B$6"),
                   ("EXP_DESC", "$B$7"), ("EXP_AMT", "$B$8"), ("EXP_PAY", "$B$9"),
                   ("EXP_NOTE", "$B$10")]:
        define_name(wb, n, "EXPENSE_ENTRY!%s" % ref)
    return ws


def build_income_entry(wb):
    ws = wb.create_sheet("INCOME_ENTRY")
    sheet_setup(ws, tab_color=GREEN, freeze="A4")
    home_button(ws, "A1")
    set_widths(ws, [26, 30, 4, 26, 30])
    rows = [
        ("তারিখ (Date)", "=TODAY()", "date", None),
        ("আয়ের খাত (Income Type)", None, "dropdown", "INC_CAT_LIST"),
        ("উৎস (Source)", None, "text", None),
        ("বিবরণ (Description)", None, "text", None),
        ("পরিমাণ (Amount ৳)", None, "num", None),
        ("পেমেন্ট মাধ্যম", None, "dropdown", "PAY_METHODS"),
        ("নোট (Notes)", None, "text", None),
    ]
    _entry_form(ws, "💵 আয় এন্ট্রি — INCOME ENTRY", rows)
    for n, ref in [("INC_DATE", "$B$4"), ("INC_CAT", "$B$5"), ("INC_SRC", "$B$6"),
                   ("INC_DESC", "$B$7"), ("INC_AMT", "$B$8"), ("INC_PAY", "$B$9"),
                   ("INC_NOTE", "$B$10")]:
        define_name(wb, n, "INCOME_ENTRY!%s" % ref)
    return ws


def build_salary_management(wb):
    ws = wb.create_sheet("SALARY_MANAGEMENT")
    sheet_setup(ws, tab_color=GREEN, freeze="A4", landscape=True)
    home_button(ws, "A1")
    set_widths(ws, [12, 20, 12, 13, 12, 11, 12, 11, 13, 12, 11, 24])
    ws.merge_cells("A2:L2")
    cell(ws, "A2", "বেতন ব্যবস্থাপনা — Net Salary = Basic + Allowances + Bonus − Deductions − Advance। "
         "Status = Paid হলে 'RECORD INCOME' বাটন (VBA) দিয়ে আয়ের ডাটাবেসে অন্তর্ভুক্ত করুন; "
         "অপরিশোধিত বেতন আয় হিসেবে গণনা হবে না।", f_bn(10, color="666666"))
    headers = ["Salary ID", "নাম (Employee)", "মাস (YYYY-MM)", "Basic", "Allowances", "Bonus",
               "Deductions", "Advance", "Net Salary", "Payment Date", "Status", "নোট"]
    col_fill_headers(ws, 3, headers)
    make_table(ws, "tblSalary", 3, 12)
    ws["I4"] = '=IF($B4="","",D4+E4+F4-G4-H4)'
    for col in "DEFGH":
        dv_decimal(ws, ["%s4" % col])
    dv_list(ws, "PAY_STATUS", ["K4", "K5", "K6", "K7", "K8", "K9", "K10"])
    return ws


def build_other_income(wb):
    ws = wb.create_sheet("OTHER_INCOME")
    sheet_setup(ws, tab_color=GREEN, freeze="A4")
    home_button(ws, "A1")
    set_widths(ws, [24, 16, 16, 16, 16])
    cell(ws, "A2", "মাসিক বেতন ব্যতীত অন্যান্য আয়ের সারসংক্ষেপ (নির্বাচিত মাস ও বছর অনুযায়ী)।",
         f_bn(10, color="666666"))
    header_bar(ws, 3, 5, "অন্যান্য আয়ের সারসংক্ষেপ")
    col_fill_headers(ws, 4, ["আয়ের খাত", "এই মাসে", "এই বছরে", "সর্বমোট"])
    for i in range(12):
        r = 5 + i
        ws["A%d" % r] = '=IFERROR(INCOME_CATEGORIES!$F$%d,"")' % (5 + i)
        ws["B%d" % r] = ('=IF($A{r}="","",IF($A{r}="মাসিক বেতন","—",'
                         'SUMIFS(TXN_AMT,TXN_TYPE,"Income",TXN_CAT,$A{r},TXN_MONTH,FIN_SEL_MONTH,TXN_YEAR,FIN_SEL_YEAR)))').format(r=r)
        ws["C%d" % r] = ('=IF($A{r}="","",IF($A{r}="মাসিক বেতন","—",'
                         'SUMIFS(TXN_AMT,TXN_TYPE,"Income",TXN_CAT,$A{r},TXN_YEAR,FIN_SEL_YEAR)))').format(r=r)
        ws["D%d" % r] = ('=IF($A{r}="","",IF($A{r}="মাসিক বেতন","—",'
                         'SUMIFS(TXN_AMT,TXN_TYPE,"Income",TXN_CAT,$A{r})))').format(r=r)
        for c in "ABCD":
            cell(ws, "%s%d" % (c, r), None, f_bn(10), None, AL_L, BORDER_ALL)
    cell(ws, "A18", "💡 নতুন আয় যোগ করতে INCOME_ENTRY ব্যবহার করুন। মাসিক বেতন SALARY_MANAGEMENT থেকে সিঙ্ক হয়।",
         f_bn(10, color=TEAL))
    return ws


def build_monthly_budget(wb):
    ws = wb.create_sheet("MONTHLY_BUDGET")
    sheet_setup(ws, tab_color=ORANGE, freeze="A4", landscape=True)
    home_button(ws, "A1")
    set_widths(ws, [10, 10, 22, 14, 14, 14, 14, 16])
    cell(ws, "A2", "মাসিক বাজেট — পরিকল্পিত বাজেট লিখুন; প্রকৃত ব্যয় স্বয়ংক্রিয়ভাবে গণনা হবে।", f_bn(10, color="666666"))
    headers = ["মাস (1-12)", "বছর", "খাত", "পরিকল্পিত বাজেট", "প্রকৃত ব্যয়", "অবশিষ্ট", "ব্যবহার %", "অবস্থা"]
    col_fill_headers(ws, 3, headers)
    make_table(ws, "tblBudget", 3, 8)
    ws["E4"] = ('=IF($C4="","",SUMIFS(TXN_AMT,TXN_TYPE,"Expense",TXN_CAT,$C4,'
                'TXN_MONTH,$A4,TXN_YEAR,$B4))')
    ws["F4"] = '=IF($C4="","",MAX(0,D4-E4))'
    ws["G4"] = '=IF(OR($C4="",$D4=0),"",E4/D4)'
    ws["H4"] = '=IF($C4="","",IF(E4>D4,"Over Budget",IF(E4>=D4*SET_BUDGET_WARN/100,"Warning","Within Budget")))'
    dv_decimal(ws, ["A4", "D4"])
    ws["G4"].number_format = "0.0%"
    ws.conditional_formatting.add("H4:H200",
        CellIsRule(operator="equal", formula=['"Over Budget"'],
                   fill=PatternFill("solid", fgColor=RED), font=Font(color=WHITE, bold=True)))
    ws.conditional_formatting.add("H4:H200",
        CellIsRule(operator="equal", formula=['"Warning"'],
                   fill=PatternFill("solid", fgColor=ORANGE), font=Font(color=WHITE, bold=True)))
    ws.conditional_formatting.add("H4:H200",
        CellIsRule(operator="equal", formula=['"Within Budget"'],
                   fill=PatternFill("solid", fgColor=GREEN), font=Font(color=WHITE, bold=True)))
    return ws


def build_savings_goals(wb):
    ws = wb.create_sheet("SAVINGS_GOALS")
    sheet_setup(ws, tab_color=GOLD, freeze="A4", landscape=True)
    home_button(ws, "A1")
    set_widths(ws, [22, 14, 14, 14, 12, 12, 16])
    cell(ws, "A2", "সঞ্চয়ের লক্ষ্য — বর্তমান সঞ্চয় হাতে লিখুন; অগ্রগতি স্বয়ংক্রিয়ভাবে দেখাবে।", f_bn(10, color="666666"))
    headers = ["লক্ষ্যের নাম", "লক্ষ্য পরিমাণ", "বর্তমান সঞ্চয়", "অবশিষ্ট", "লক্ষ্য তারিখ", "অগ্রগতি %", "অবস্থা"]
    col_fill_headers(ws, 3, headers)
    make_table(ws, "tblSavings", 3, 7)
    ws["D4"] = '=IF($A4="","",MAX(0,B4-C4))'
    ws["F4"] = '=IF(OR($A4="",$B4=0),"",C4/B4)'
    ws["F4"].number_format = "0.0%"
    ws["G4"] = '=IF($A4="","",IF(C4>=B4,"সম্পন্ন ✔",IF(N(F4)>=0.5,"ভালো অগ্রগতি","চলমান...")))'
    dv_decimal(ws, ["B4", "C4"])
    dv_date(ws, ["E4"])
    ws.conditional_formatting.add("F4:F100",
        ColorScaleRule(start_type="num", start_value=0, start_color="F8696B",
                       mid_type="num", mid_value=0.5, mid_color="FFEB84",
                       end_type="num", end_value=1, end_color="63BE7B"))
    return ws


def build_debt_management(wb):
    ws = wb.create_sheet("DEBT_MANAGEMENT")
    sheet_setup(ws, tab_color=RED, freeze="A4", landscape=True)
    home_button(ws, "A1")
    set_widths(ws, [12, 14, 20, 14, 14, 14, 14, 12, 24])
    ws.merge_cells("A2:I2")
    cell(ws, "A2", "ঋণ ও কিস্তি ব্যবস্থাপনা — ধরন: Loan Received (ধার নেওয়া) বা Loan Given (ধার দেওয়া)। "
         "দ্রষ্টব্য: ধার সাধারণ আয়/ব্যয় নয় — লেনদেনে Type \"Loan\" হিসেবে আলাদা রাখুন।", f_bn(10, color="666666"))
    headers = ["Debt ID", "ধরন", "ব্যক্তির নাম", "মোট পরিমাণ", "পরিশোধিত", "অবশিষ্ট",
               "কিস্তি", "শেষ তারিখ", "নোট"]
    col_fill_headers(ws, 3, headers)
    make_table(ws, "tblDebt", 3, 9)
    ws["F4"] = '=IF($B4="","",D4-E4)'
    dv_decimal(ws, ["D4", "E4", "G4"])
    dv_date(ws, ["H4"])
    ws.conditional_formatting.add("F4:F200",
        CellIsRule(operator="greaterThan", formula=["0"], font=Font(color=RED, bold=True)))
    return ws


def build_finance_search(wb):
    ws = wb.create_sheet("FINANCE_SEARCH")
    sheet_setup(ws, tab_color=PROF_BLUE, freeze="A17", landscape=True)
    home_button(ws, "A1")
    set_widths(ws, [16, 16, 10, 18, 16, 28, 12, 12])
    cell(ws, "A2", "লেনদেন অনুসন্ধান — শর্ত খালি রাখলে সেই শর্ত প্রযোজ্য হবে না।", f_bn(10, color="666666"))
    filters = ["ধরন (Income/Expense/Loan)", "খাত", "তারিখ থেকে", "তারিখ পর্যন্ত",
               "মাস (1-12)", "বছর", "ন্যূনতম Amount", "সর্বোচ্চ Amount",
               "বিবরণে শব্দ (Search)", "Txn ID"]
    r = 4
    for label in filters:
        cell(ws, "A%d" % r, label, f_bn(10, True), BAND_FILL, AL_L, BORDER_ALL)
        cell(ws, "B%d" % r, None, f_bn(10), INPUT_FILL, AL_L, BORDER_ALL)
        r += 1
    dv_list(ws, "TXN_TYPE_LIST", ["B4"])
    dv_list(ws, "EXP_CAT_LIST", ["B5"])
    dv_date(ws, ["B6", "B7"])
    names = {"FS_TYPE": "$B$4", "FS_CAT": "$B$5", "FS_D1": "$B$6", "FS_D2": "$B$7",
             "FS_MONTH": "$B$8", "FS_YEAR": "$B$9", "FS_MIN": "$B$10",
             "FS_MAX": "$B$11", "FS_TEXT": "$B$12", "FS_ID": "$B$13"}
    for n, ref in names.items():
        define_name(wb, n, "FINANCE_SEARCH!%s" % ref)
    t = wb["FINANCE_TRANSACTIONS"]
    flag = (
        '=IF($A{r}="","",IF(AND('
        'IF(FS_TYPE="",1,IF($C{r}=FS_TYPE,1,0)),'
        'IF(FS_CAT="",1,IF($D{r}=FS_CAT,1,0)),'
        'IF(FS_D1="",1,IF($B{r}>=FS_D1,1,0)),'
        'IF(FS_D2="",1,IF($B{r}<=FS_D2,1,0)),'
        'IF(FS_MONTH="",1,IF(K{r}=FS_MONTH+0,1,0)),'
        'IF(FS_YEAR="",1,IF(L{r}=FS_YEAR+0,1,0)),'
        'IF(FS_MIN="",1,IF($H{r}>=FS_MIN,1,0)),'
        'IF(FS_MAX="",1,IF($H{r}<=FS_MAX,1,0)),'
        'IF(FS_ID="",1,IF($A{r}=FS_ID,1,0)),'
        'IF(FS_TEXT="",1,IF(ISNUMBER(SEARCH(FS_TEXT,$F{r})),1,0))'
        '),1,0))')
    for r in range(4, 2004):
        t["N%d" % r] = flag.format(r=r)
    header_bar(ws, 15, 8, "অনুসন্ধানের ফলাফল (প্রথম ২০০টি)")
    col_fill_headers(ws, 16, ["Txn ID", "তারিখ", "ধরন", "খাত", "বিবরণ", "পেমেন্ট", "Amount", "নোট"])
    for k in range(1, 201):
        r = 16 + k
        ws["A%d" % r] = '=IFERROR(INDEX(TXN_ID,MATCH({k},TXN_FLAG,0)),"")'.format(k=k)
        ws["B%d" % r] = '=IF($A{r}="","",IFERROR(TEXT(INDEX(TXN_DATE,MATCH({k},TXN_FLAG,0)),"yyyy-mm-dd"),""))'.format(r=r, k=k)
        for cl, rng in [("C", "TXN_TYPE"), ("D", "TXN_CAT"), ("E", "TXN_DESC"),
                        ("F", "TXN_PAY"), ("G", "TXN_AMT"), ("H", "TXN_NOTE")]:
            ws["%s%d" % (cl, r)] = '=IF($A{r}="","",IFERROR(INDEX({rng},MATCH({k},TXN_FLAG,0)),""))'.format(r=r, k=k, rng=rng)
    return ws


def build_finance_reports(wb):
    ws = wb.create_sheet("FINANCE_REPORTS")
    sheet_setup(ws, tab_color=PROF_BLUE, freeze="A4", landscape=True, print_area="A1:H120")
    home_button(ws, "A1")
    set_widths(ws, [24, 14, 14, 14, 14, 14, 14, 14])
    cell(ws, "A2", "আর্থিক প্রতিবেদন — FINANCE_DASHBOARD এ নির্বাচিত মাস ও বছর অনুযায়ী।", f_bn(10, color="666666"))

    header_bar(ws, 4, 8, "১) দৈনিক ব্যয় প্রতিবেদন (নির্বাচিত মাস)")
    col_fill_headers(ws, 5, ["দিন", "ব্যয়", "লেনদেন সংখ্যা"])
    for d in range(1, 32):
        r = 5 + d
        ws["A%d" % r] = d
        ws["B%d" % r] = '=SUMIFS(TXN_AMT,TXN_TYPE,"Expense",TXN_DATE,DATE(FIN_SEL_YEAR,FIN_SEL_MONTH,$A{r}))'.format(r=r)
        ws["C%d" % r] = '=COUNTIFS(TXN_TYPE,"Expense",TXN_DATE,DATE(FIN_SEL_YEAR,FIN_SEL_MONTH,$A{r}))'.format(r=r)
        for c in "ABC":
            cell(ws, "%s%d" % (c, r), None, f_bn(10), None, AL_C, BORDER_ALL)

    header_bar(ws, 39, 8, "২) খাতভিত্তিক মাসিক ব্যয় বনাম বাজেট")
    col_fill_headers(ws, 40, ["খাত", "মাসিক ব্যয়", "বাজেট", "পার্থক্য"])
    for i in range(13):
        r = 41 + i
        ws["A%d" % r] = '=IFERROR(EXPENSE_CATEGORIES!$F$%d,"")' % (5 + i)
        ws["B%d" % r] = '=IF($A{r}="","",SUMIFS(TXN_AMT,TXN_TYPE,"Expense",TXN_CAT,$A{r},TXN_MONTH,FIN_SEL_MONTH,TXN_YEAR,FIN_SEL_YEAR))'.format(r=r)
        ws["C%d" % r] = '=IF($A{r}="","",SUMIFS(BUDGET_AMT,BUDGET_MONTH,FIN_SEL_MONTH,BUDGET_YEAR,FIN_SEL_YEAR,BUDGET_CAT,$A{r}))'.format(r=r)
        ws["D%d" % r] = '=IF($A{r}="","",C{r}-B{r})'.format(r=r)
        for c in "ABCD":
            cell(ws, "%s%d" % (c, r), None, f_bn(10), None, AL_L, BORDER_ALL)

    header_bar(ws, 56, 8, "৩) বার্ষিক আর্থিক সারসংক্ষেপ (নির্বাচিত বছর)")
    col_fill_headers(ws, 57, ["মাস", "মোট আয়", "মোট ব্যয়", "সঞ্চয়"])
    for m in range(1, 13):
        r = 57 + m
        ws["A%d" % r] = m
        ws["B%d" % r] = '=SUMIFS(TXN_AMT,TXN_TYPE,"Income",TXN_MONTH,$A{r},TXN_YEAR,FIN_SEL_YEAR)'.format(r=r)
        ws["C%d" % r] = '=SUMIFS(TXN_AMT,TXN_TYPE,"Expense",TXN_MONTH,$A{r},TXN_YEAR,FIN_SEL_YEAR)'.format(r=r)
        ws["D%d" % r] = "=B{r}-C{r}".format(r=r)
        for c in "ABCD":
            cell(ws, "%s%d" % (c, r), None, f_bn(10), None, AL_C, BORDER_ALL)

    header_bar(ws, 71, 8, "৪) বেতন ও ঋণ সারসংক্ষেপ")
    rows4 = [
        ("চলতি মাসের বেতন (Paid)", '=SUMIFS(TXN_AMT,TXN_TYPE,"Income",TXN_CAT,"মাসিক বেতন",TXN_MONTH,FIN_SEL_MONTH,TXN_YEAR,FIN_SEL_YEAR)'),
        ("ধার নেওয়া (Loan Received, মোট)", '=SUMIFS(DEBT_AMT,DEBT_TYPE,"Loan Received")'),
        ("ধার পরিশোধ (মোট)", '=SUMIFS(DEBT_PAID,DEBT_TYPE,"Loan Received")'),
        ("ধার দেওয়া (মোট)", '=SUMIFS(DEBT_AMT,DEBT_TYPE,"Loan Given")'),
        ("ধার ফেরত পাওয়া (মোট)", '=SUMIFS(DEBT_PAID,DEBT_TYPE,"Loan Given")'),
    ]
    r = 72
    for label, f in rows4:
        cell(ws, "A%d" % r, label, f_bn(10, True), BAND_FILL, AL_L, BORDER_ALL)
        cell(ws, "B%d" % r, f, f_en(10, True), CALC_FILL, AL_R, BORDER_ALL, "#,##0.00")
        r += 1
    return ws
