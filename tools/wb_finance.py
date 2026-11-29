# -*- coding: utf-8 -*-
"""Finance module sheets (part 1): settings, transactions, dashboard."""

from wb_helpers import *
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import BarChart, PieChart, LineChart, Reference


def build_app_settings(wb):
    ws = wb.create_sheet("APP_SETTINGS")
    sheet_setup(ws, tab_color=NAVY, freeze="A4")
    home_button(ws, "A1")
    set_widths(ws, [26, 34, 40, 3, 26, 34, 40])
    header_bar(ws, 2, 7, "অ্যাপ্লিকেশন সেটিংস — Application Settings",
               "এখানে প্রতিষ্ঠানের তথ্য, উপস্থিতি নীতিমালা, পরীক্ষা ও আর্থিক সেটিংস পরিবর্তন করুন।")

    def setting(row, label, value, note="", fmt=None):
        cell(ws, "A%d" % row, label, f_bn(11, True), BAND_FILL, AL_L, BORDER_ALL)
        c = cell(ws, "B%d" % row, value, f_bn(11), INPUT_FILL, AL_L, BORDER_ALL, fmt)
        cell(ws, "C%d" % row, note, f_en(9, color="666666"), None, AL_L)
        return c

    r = 4
    setting(r, "প্রতিষ্ঠানের নাম (বাংলা)", "আমার প্রতিষ্ঠান"); r += 1
    setting(r, "Institution Name (English)", "My Institution"); r += 1
    setting(r, "ঠিকানা", "গ্রাম, ডাকঘর, উপজেলা, জেলা"); r += 1
    setting(r, "মোবাইল নম্বর", "01XXXXXXXXX"); r += 1
    setting(r, "ইমেইল", "info@institution.edu.bd"); r += 1
    setting(r, "ওয়েবসাইট", "www.institution.edu.bd"); r += 1
    setting(r, "প্রধান শিক্ষকের নাম", "জনাব আ. করিম"); r += 1
    setting(r, "শিক্ষা প্রতিষ্ঠানের ধরন", "স্কুল ও কোচিং সেন্টার"); r += 1
    r += 1
    header_bar(ws, r, 7, "শিক্ষাবর্ষ ও অর্থ বছর", color=TEAL); r += 1
    setting(r, "বর্তমান শিক্ষাবর্ষ (Academic Session)", "2026"); r += 1
    setting(r, "আর্থিক বছর (Financial Year)", "2026-27"); r += 1
    r += 1
    header_bar(ws, r, 7, "উপস্থিতি সেটিংস (Attendance)", color=ORANGE); r += 1
    setting(r, "ন্যূনতম উপস্থিতির হার (%)", 75, fmt="0.00"); r += 1
    setting(r, "সাপ্তাহিক ছুটির দিন (WEEKDAY নম্বর)", "6,7",
            "১=রবি ২=সোম ৩=মঙ্গল ৪=বুধ ৫=বৃহঃ ৬=শুক্র ৭=শনি; কমা দিয়ে একাধিক"); r += 1
    setting(r, "বিলম্বে উপস্থিতি কি উপস্থিতি হিসেবে গণ্য হবে?", "YES", "YES হলে LATE = Present ক্রেডিট"); r += 1
    setting(r, "ছুটি (LEAVE) নীতিমালা", "COUNT_PRESENT", "COUNT_PRESENT বা COUNT_ABSENT"); r += 1
    r += 1
    header_bar(ws, r, 7, "পরীক্ষা সেটিংস (Examination)", color=GREEN); r += 1
    setting(r, "গ্রেডিং প্রোফাইল", "BANGLADESH_DEFAULT"); r += 1
    setting(r, "ঐচ্ছিক বিষয়ের নীতিমালা", "BONUS_ABOVE_2",
            "ঐচ্ছিক বিষয়ে ২.০০ এর উপরের পয়েন্ট বোনাস, F হলেও ফেল হবে না"); r += 1
    setting(r, "র‍্যাংকিং পদ্ধতি", "COMPETITION", "COMPETITION (1,1,3) বা DENSE (1,1,2)"); r += 1
    r += 1
    header_bar(ws, r, 7, "আর্থিক সেটিংস (Finance)", color=GOLD); r += 1
    setting(r, "মুদ্রা প্রতীক", "৳"); r += 1
    setting(r, "বাজেট সতর্কতা সীমা (%)", 80, fmt="0"); r += 1
    setting(r, "স্বাগতম বার্তা দেখাবে?", "YES"); r += 1
    setting(r, "ছবি সংরক্ষণ ফোল্ডার (ঐচ্ছিক)", "", "খালি রাখলে ছবি ওয়ার্কবুকের ভিতরেই থাকবে"); r += 1

    names = {
        "SET_INST_NAME_BN": "$B$4", "SET_INST_NAME_EN": "$B$5", "SET_INST_ADDRESS": "$B$6",
        "SET_INST_PHONE": "$B$7", "SET_INST_EMAIL": "$B$8", "SET_INST_WEB": "$B$9",
        "SET_HEAD_TEACHER": "$B$10", "SET_INST_TYPE": "$B$11",
        "SET_SESSION": "$B$14", "SET_FIN_YEAR": "$B$15",
        "SET_MIN_ATT": "$B$18", "SET_WEEKLY_HOLIDAYS": "$B$19",
        "SET_LATE_AS_PRESENT": "$B$20", "SET_LEAVE_POLICY": "$B$21",
        "SET_GRADE_PROFILE": "$B$24", "SET_OPT_POLICY": "$B$25", "SET_RANK_MODE": "$B$26",
        "SET_CURRENCY": "$B$29", "SET_BUDGET_WARN": "$B$30",
        "SET_WELCOME": "$B$31", "SET_PHOTO_FOLDER": "$B$32",
    }
    for n, ref in names.items():
        define_name(wb, n, "APP_SETTINGS!%s" % ref)
    return ws


def build_finance_transactions(wb):
    ws = wb.create_sheet("FINANCE_TRANSACTIONS")
    sheet_setup(ws, tab_color=GREEN, freeze="A4", landscape=True)
    home_button(ws, "A1")
    set_widths(ws, [13, 12, 10, 18, 16, 30, 12, 12, 24, 10, 8, 8])
    cell(ws, "A2", "আর্থিক লেনদেন ডাটাবেস — সব আয় ও ব্যয় এখানে এক জায়গায় জমা হয় (single source of truth)", f_bn(10, color="666666"))
    headers = ["Transaction ID", "তারিখ", "ধরন", "খাত", "উপখাত", "বিবরণ",
               "পেমেন্ট মাধ্যম", "Amount", "নোট", "উৎস", "মাস", "বছর"]
    col_fill_headers(ws, 3, headers)
    make_table(ws, "tblTxns", 3, 12)
    ws["K4"] = '=IF($B4="","",MONTH($B4))'
    ws["L4"] = '=IF($B4="","",YEAR($B4))'
    dv_date(ws, ["B4"])
    return ws


def build_dash_stage(wb):
    ws = wb.create_sheet("DASH_STAGE")
    ws.sheet_state = "hidden"
    set_widths(ws, [12] * 14)
    ws["A1"] = "মাস"; ws["B1"] = "আয়"; ws["C1"] = "ব্যয়"; ws["D1"] = "সঞ্চয়"
    ws["E1"] = "খাত"; ws["F1"] = "খাত ব্যয়"
    ws["G1"] = "দিন"; ws["H1"] = "দৈনিক ব্যয়"
    ws["J1"] = "বেতন"; ws["K1"] = "অন্যান্য আয়"
    ws["L1"] = "খাত"; ws["M1"] = "বাজেট"; ws["N1"] = "প্রকৃত"
    for m in range(1, 13):
        r = m + 1
        ws["A%d" % r] = m
        ws["A%d" % r].number_format = '"মাস "0'
        ws["B%d" % r] = '=SUMIFS(TXN_AMT,TXN_TYPE,"Income",TXN_MONTH,$A{r},TXN_YEAR,FIN_SEL_YEAR)'.format(r=r)
        ws["C%d" % r] = '=SUMIFS(TXN_AMT,TXN_TYPE,"Expense",TXN_MONTH,$A{r},TXN_YEAR,FIN_SEL_YEAR)'.format(r=r)
        ws["D%d" % r] = "=B{r}-C{r}".format(r=r)
        ws["J%d" % r] = '=SUMIFS(TXN_AMT,TXN_TYPE,"Income",TXN_CAT,"মাসিক বেতন",TXN_MONTH,$A{r},TXN_YEAR,FIN_SEL_YEAR)'.format(r=r)
        ws["K%d" % r] = '=SUMIFS(TXN_AMT,TXN_TYPE,"Income",TXN_CAT,"<>মাসিক বেতন",TXN_MONTH,$A{r},TXN_YEAR,FIN_SEL_YEAR)'.format(r=r)
    for i in range(13):
        r = i + 2
        ws["E%d" % r] = '=IFERROR(INDEX(EXPENSE_CATEGORIES!$B$4:$B$16,%d),"—")' % (i + 1)
        ws["F%d" % r] = ('=IF($E{r}="—",0,SUMIFS(TXN_AMT,TXN_TYPE,"Expense",TXN_CAT,$E{r},'
                         'TXN_MONTH,FIN_SEL_MONTH,TXN_YEAR,FIN_SEL_YEAR))').format(r=r)
    for d in range(1, 32):
        r = d + 1
        ws["G%d" % r] = d
        ws["H%d" % r] = '=SUMIFS(TXN_AMT,TXN_TYPE,"Expense",TXN_DATE,DATE(FIN_SEL_YEAR,FIN_SEL_MONTH,$G{r}))'.format(r=r)
    for i in range(13):
        r = i + 2
        ws["L%d" % r] = '=IFERROR(INDEX(EXPENSE_CATEGORIES!$B$4:$B$16,%d),"—")' % (i + 1)
        ws["M%d" % r] = ('=IF($L{r}="—",0,SUMIFS(BUDGET_AMT,BUDGET_MONTH,FIN_SEL_MONTH,BUDGET_YEAR,FIN_SEL_YEAR,BUDGET_CAT,$L{r}))').format(r=r)
        ws["N%d" % r] = ('=IF($L{r}="—",0,SUMIFS(TXN_AMT,TXN_TYPE,"Expense",TXN_CAT,$L{r},TXN_MONTH,FIN_SEL_MONTH,TXN_YEAR,FIN_SEL_YEAR))').format(r=r)
    return ws


def build_finance_dashboard(wb, stage_ws):
    ws = wb.create_sheet("FINANCE_DASHBOARD")
    sheet_setup(ws, tab_color=TEAL, freeze="A6")
    home_button(ws, "A1")
    set_widths(ws, [16, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14])
    ws.merge_cells("A2:N2")
    cell(ws, "A2", "💰 আর্থিক ড্যাশবোর্ড — FINANCE DASHBOARD", Font(name=FONT_BN, size=16, bold=True, color=WHITE),
         PatternFill("solid", fgColor=NAVY), AL_C)
    ws.row_dimensions[2].height = 30
    cell(ws, "A3", "মাস:", f_bn(11, True), None, AL_R)
    cell(ws, "B3", 1, f_en(11, True), INPUT_FILL, AL_C, BORDER_ALL, "0")
    dv_list(ws, "MONTH_LIST", ["B3"])
    cell(ws, "C3", "বছর:", f_bn(11, True), None, AL_R)
    cell(ws, "D3", "=YEAR(TODAY())", f_en(11, True), INPUT_FILL, AL_C, BORDER_ALL, "0")
    dv_list(ws, "YEAR_LIST", ["D3"])
    define_name(wb, "FIN_SEL_MONTH", "FINANCE_DASHBOARD!$B$3")
    define_name(wb, "FIN_SEL_YEAR", "FINANCE_DASHBOARD!$D$3")

    kpis = [
        ("মাসিক বেতন", '=SUMIFS(TXN_AMT,TXN_TYPE,"Income",TXN_CAT,"মাসিক বেতন",TXN_MONTH,FIN_SEL_MONTH,TXN_YEAR,FIN_SEL_YEAR)', GREEN),
        ("অন্যান্য আয়", '=SUMIFS(TXN_AMT,TXN_TYPE,"Income",TXN_CAT,"<>মাসিক বেতন",TXN_MONTH,FIN_SEL_MONTH,TXN_YEAR,FIN_SEL_YEAR)', TEAL),
        ("মোট আয়", '=SUMIFS(TXN_AMT,TXN_TYPE,"Income",TXN_MONTH,FIN_SEL_MONTH,TXN_YEAR,FIN_SEL_YEAR)', PROF_BLUE),
        ("মোট ব্যয়", '=SUMIFS(TXN_AMT,TXN_TYPE,"Expense",TXN_MONTH,FIN_SEL_MONTH,TXN_YEAR,FIN_SEL_YEAR)', RED),
        ("অবশিষ্ট ব্যালেন্স", "=E5-F5", NAVY),
        ("মোট সঞ্চয় (মাস শেষ পর্যন্ত)", '=SUMIFS(TXN_AMT,TXN_TYPE,"Income",TXN_DATE,"<="&EOMONTH(DATE(FIN_SEL_YEAR,FIN_SEL_MONTH,1),0))-SUMIFS(TXN_AMT,TXN_TYPE,"Expense",TXN_DATE,"<="&EOMONTH(DATE(FIN_SEL_YEAR,FIN_SEL_MONTH,1),0))', GOLD),
        ("বাজেট ব্যবহার", '=IFERROR(F5/SUMIFS(BUDGET_AMT,BUDGET_MONTH,FIN_SEL_MONTH,BUDGET_YEAR,FIN_SEL_YEAR),0)', ORANGE),
        ("মোট লেনদেন (মাস)", '=COUNTIFS(TXN_MONTH,FIN_SEL_MONTH,TXN_YEAR,FIN_SEL_YEAR)', PROF_BLUE),
    ]
    spots = [(1, 5), (4, 5), (7, 5), (10, 5), (1, 8), (4, 8), (7, 8), (10, 8)]
    for (col, row), (title, formula, color) in zip(spots, kpis):
        c0 = get_column_letter(col)
        c1 = get_column_letter(col + 2)
        ws.merge_cells("%s%d:%s%d" % (c0, row, c1, row))
        t = ws["%s%d" % (c0, row)]
        t.value = title
        t.font = f_bn(11, True, WHITE)
        t.fill = PatternFill("solid", fgColor=color)
        t.alignment = AL_C
        ws.merge_cells("%s%d:%s%d" % (c0, row + 1, c1, row + 1))
        v = ws["%s%d" % (c0, row + 1)]
        v.value = formula
        v.font = Font(name=FONT_EN, size=15, bold=True, color=color)
        v.fill = PatternFill("solid", fgColor=WHITE)
        v.alignment = AL_C
        v.number_format = "#,##0.00"
        for rr in (row, row + 1):
            for cc in range(col, col + 3):
                ws.cell(row=rr, column=cc).border = BORDER_ALL
    ws["G9"].number_format = "0.0%"

    ws.merge_cells("A11:N11")
    cell(ws, "A11", '=IF(G9>1,"⚠ সতর্কতা! এই মাসে বাজেটের চেয়ে বেশি খরচ হয়েছে।","")',
         f_bn(11, True, RED), None, AL_C)
    ws.merge_cells("A12:N12")
    cell(ws, "A12", '=IF(F5>E5,"⚠ এই মাসে আয়ের চেয়ে ব্যয় বেশি হয়েছে।","")',
         f_bn(11, True, ORANGE), None, AL_C)

    bar = BarChart(); bar.title = "মাসিক আয় বনাম ব্যয়"; bar.height = 7.2; bar.width = 13
    data = Reference(stage_ws, min_col=2, max_col=3, min_row=1, max_row=13)
    cats = Reference(stage_ws, min_col=1, min_row=2, max_row=13)
    bar.add_data(data, titles_from_data=True); bar.set_categories(cats)
    ws.add_chart(bar, "A14")

    pie = PieChart(); pie.title = "খাত অনুযায়ী ব্যয়"; pie.height = 7.2; pie.width = 11
    data = Reference(stage_ws, min_col=6, max_col=6, min_row=1, max_row=14)
    cats = Reference(stage_ws, min_col=5, min_row=2, max_row=14)
    pie.add_data(data, titles_from_data=True); pie.set_categories(cats)
    ws.add_chart(pie, "G14")

    line = LineChart(); line.title = "মাসিক সঞ্চয়ের প্রবণতা"; line.height = 7.2; line.width = 13
    data = Reference(stage_ws, min_col=4, max_col=4, min_row=1, max_row=13)
    line.add_data(data, titles_from_data=True); line.set_categories(cats)
    ws.add_chart(line, "A29")

    line2 = LineChart(); line2.title = "দৈনিক ব্যয়ের প্রবণতা"; line2.height = 7.2; line2.width = 13
    data = Reference(stage_ws, min_col=8, max_col=8, min_row=1, max_row=32)
    cats2 = Reference(stage_ws, min_col=7, min_row=2, max_row=32)
    line2.add_data(data, titles_from_data=True); line2.set_categories(cats2)
    ws.add_chart(line2, "G29")

    bar2 = BarChart(); bar2.title = "বেতন বনাম অন্যান্য আয়"; bar2.height = 7.2; bar2.width = 13
    data = Reference(stage_ws, min_col=10, max_col=11, min_row=1, max_row=13)
    bar2.add_data(data, titles_from_data=True); bar2.set_categories(cats)
    ws.add_chart(bar2, "A44")

    bar3 = BarChart(); bar3.title = "বাজেট বনাম প্রকৃত ব্যয়"; bar3.height = 7.2; bar3.width = 13
    data = Reference(stage_ws, min_col=13, max_col=14, min_row=1, max_row=14)
    cats3 = Reference(stage_ws, min_col=12, min_row=2, max_row=14)
    bar3.add_data(data, titles_from_data=True); bar3.set_categories(cats3)
    ws.add_chart(bar3, "G44")

    header_bar(ws, 59, 14, "সাম্প্রতিক লেনদেন", color=PROF_BLUE)
    for i, h in enumerate(["Txn ID", "তারিখ", "ধরন", "খাত", "বিবরণ", "Amount"]):
        ws.merge_cells(start_row=60, start_column=1 + i * 2, end_row=60, end_column=2 + i * 2)
        cell(ws, "%s60" % get_column_letter(1 + i * 2), h, f_bn(10, True, WHITE), HEAD_FILL, AL_C, BORDER_ALL)
    for r in range(61, 71):
        k = 20 - (r - 60)
        for i, f in enumerate([
            '=IFERROR(INDEX(TXN_ID,{k}),"")'.format(k=k),
            '=IF($A{r}="","",IFERROR(TEXT(INDEX(TXN_DATE,{k}),"yyyy-mm-dd"),""))'.format(r=r, k=k),
            '=IF($A{r}="","",IFERROR(INDEX(TXN_TYPE,{k}),""))'.format(r=r, k=k),
            '=IF($A{r}="","",IFERROR(INDEX(TXN_CAT,{k}),""))'.format(r=r, k=k),
            '=IF($A{r}="","",IFERROR(INDEX(TXN_DESC,{k}),""))'.format(r=r, k=k),
            '=IF($A{r}="","",IFERROR(INDEX(TXN_AMT,{k}),""))'.format(r=r, k=k),
        ]):
            ws.merge_cells(start_row=r, start_column=1 + i * 2, end_row=r, end_column=2 + i * 2)
            cell(ws, "%s%d" % (get_column_letter(1 + i * 2), r), f, f_bn(10), None, AL_L, BORDER_ALL)
    return ws
