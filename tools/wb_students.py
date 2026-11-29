# -*- coding: utf-8 -*-
"""Student module sheets (part 1): database, admission, custom fields,
class/section, academic session, subjects."""

from wb_helpers import *
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule

STU_MAX_ROW = 1003      # 1000 students (rows 4..1003)
SUBJ_MAX_ROW = 303      # 300 subject rows


def build_student_database(wb):
    ws = wb.create_sheet("STUDENT_DATABASE")
    sheet_setup(ws, tab_color=TEAL, freeze="D4", landscape=True)
    home_button(ws, "A1")
    headers = ["Student ID", "ভর্তি নং", "রোল", "নাম (বাংলা)", "Name (English)",
               "লিঙ্গ", "জন্ম তারিখ", "রক্তের গ্রুপ", "জাতীয়তা", "ধর্ম",
               "ভর্তির তারিখ", "অবস্থা", "শিক্ষাবর্ষ", "শ্রেণি", "শাখা",
               "গ্রুপ", "শিফট", "পূর্ববর্তী প্রতিষ্ঠান", "পূর্ববর্তী শ্রেণি",
               "ভর্তির ধরন", "পিতার নাম", "পিতার মোবাইল", "মাতার নাম",
               "মাতার মোবাইল", "অভিভাবকের নাম", "সম্পর্ক", "অভিভাবকের মোবাইল",
               "গ্রাম", "ডাকঘর", "ইউনিয়ন", "উপজেলা", "জেলা",
               "বর্তমান ঠিকানা", "স্থায়ী ঠিকানা", "ছবির ফাইল", "নোট"]
    headers += ["Custom %02d" % i for i in range(1, 21)]
    headers += ["MATCHHELPER"]
    set_widths(ws, [13, 10, 7, 22, 20, 9, 11, 9, 10, 9, 11, 10, 11, 10, 8, 9,
                    8, 18, 11, 11, 20, 12, 20, 12, 18, 10, 12, 14, 12, 12, 12,
                    10, 20, 20, 24, 18] + [12] * 20 + [5])
    cell(ws, "A2", "শিক্ষার্থী ডাটাবেজ — এই শিটই মূল তথ্যভান্ডার। ID কখনো পুনরায় ব্যবহার হয় না; "
                   "অপসারণের বদলে অবস্থা \"নিষ্ক্রিয়\" করুন।", f_bn(10, color="666666"))
    col_fill_headers(ws, 3, headers)
    ncols = len(headers)
    make_table(ws, "tblStudents", 3, ncols, nrows=100)
    for r in (4, 5):
        for col in range(1, ncols + 1):
            c = ws.cell(row=r, column=col)
            c.fill = INPUT_FILL
            c.border = BORDER_ALL
            c.font = f_bn(10) if col in (4, 21, 23, 25, 33, 34, 36) else f_en(10)
    ws.cell(row=4, column=7).number_format = "yyyy-mm-dd"
    ws.cell(row=4, column=11).number_format = "yyyy-mm-dd"
    ws.cell(row=5, column=7).number_format = "yyyy-mm-dd"
    ws.cell(row=5, column=11).number_format = "yyyy-mm-dd"
    names = {
        "STU_ID": 1, "STU_ADMNO": 2, "STU_ROLL": 3, "STU_NAMEBN": 4,
        "STU_NAMEEN": 5, "STU_GENDER": 6, "STU_DOB": 7, "STU_BLOOD": 8,
        "STU_ADM_DATE": 11, "STU_STATUS": 12, "STU_SES": 13, "STU_CLS": 14,
        "STU_SEC": 15, "STU_GRP": 16, "STU_SHIFT": 17, "STU_FNAME": 21,
        "STU_FMOB": 22, "STU_MNAME": 23, "STU_MMOB": 24, "STU_GUARDIAN": 25,
        "STU_GREL": 26, "STU_GMOB": 27, "STU_DIST": 32, "STU_ADDR": 33,
        "STU_PHOTO": 35, "STU_NOTE": 36,
    }
    for n, col in names.items():
        L = get_column_letter(col)
        define_name(wb, n, "STUDENT_DATABASE!$%s$4:$%s$%d" % (L, L, STU_MAX_ROW))
    for i in range(1, 21):
        L = get_column_letter(36 + i)
        define_name(wb, "STU_C%02d" % i,
                    "STUDENT_DATABASE!$%s$4:$%s$%d" % (L, L, STU_MAX_ROW))
    dv_list(ws, "SES_LIST", ["M4", "M5"])
    dv_list(ws, "CLASS_LIST", ["N4", "N5"])
    dv_list(ws, "GENDER_LIST", ["F4", "F5"])
    dv_list(ws, "BLOOD_LIST", ["H4", "H5"])
    dv_list(ws, "STU_STATUS_LIST", ["L4", "L5"])
    dv_date(ws, ["G4", "G5", "K4", "K5"])
    return ws


def _form_row(ws, r, label, name, kind="text", width_label=18):
    cell(ws, "A%d" % r, label, f_bn(11, True), None, AL_L, BORDER_ALL)
    c = cell(ws, "B%d" % r, None, f_bn(11), INPUT_FILL, AL_L, BORDER_ALL)
    if kind == "date":
        c.number_format = "yyyy-mm-dd"
        dv_date(ws, ["B%d" % r])
    return c


def build_student_admission(wb):
    ws = wb.create_sheet("STUDENT_ADMISSION")
    sheet_setup(ws, tab_color=TEAL, freeze="A4")
    home_button(ws, "A1")
    set_widths(ws, [20, 24, 3, 20, 24, 3, 20, 24])
    cell(ws, "A2", "নতুন শিক্ষার্থী ভর্তি ফরম — Student ID স্বয়ংক্রিয়ভাবে তৈরি হবে (SAVE STUDENT বাটন)",
         f_bn(10, color="666666"))
    ws.merge_cells("A2:H2")
    rows = [
        ("শিক্ষাবর্ষ (Session)", "ADM_SES", "list:SES_LIST"),
        ("শ্রেণি (Class)", "ADM_CLS", "list:CLASS_LIST"),
        ("শাখা (Section)", "ADM_SEC", None),
        ("গ্রুপ", "ADM_GRP", None),
        ("শিফট", "ADM_SHIFT", None),
        ("ভর্তি নং (Admission No)", "ADM_ADMNO", None),
        ("রোল (Roll)", "ADM_ROLL", None),
        ("শিক্ষার্থীর নাম (বাংলা)", "ADM_NAMEBN", None),
        ("Student Name (English)", "ADM_NAMEEN", None),
        ("লিঙ্গ", "ADM_GENDER", "list:GENDER_LIST"),
        ("জন্ম তারিখ", "ADM_DOB", "date"),
        ("রক্তের গ্রুপ", "ADM_BLOOD", "list:BLOOD_LIST"),
        ("জাতীয়তা", "ADM_NATION", None),
        ("ধর্ম", "ADM_RELIGION", None),
        ("ভর্তির তারিখ", "ADM_DATE", "date"),
    ]
    r = 4
    for label, name, kind in rows:
        _form_row(ws, r, label, name)
        if kind and kind.startswith("list:"):
            dv_list(ws, kind.split(":")[1], ["B%d" % r])
        define_name(wb, name, "STUDENT_ADMISSION!$B$%d" % r)
        r += 1
    rows2 = [
        ("পিতার নাম", "ADM_FNAME"), ("পিতার মোবাইল", "ADM_FMOB"),
        ("মাতার নাম", "ADM_MNAME"), ("মাতার মোবাইল", "ADM_MMOB"),
        ("অভিভাবকের নাম", "ADM_GNAME"), ("সম্পর্ক", "ADM_GREL"),
        ("অভিভাবকের মোবাইল", "ADM_GMOB"), ("গ্রাম", "ADM_VILLAGE"),
        ("ডাকঘর", "ADM_PO"), ("ইউনিয়ন", "ADM_UNION"),
        ("উপজেলা", "ADM_UPAZILA"), ("জেলা", "ADM_DIST"),
        ("বর্তমান ঠিকানা", "ADM_PRESENT"), ("স্থায়ী ঠিকানা", "ADM_PERMANENT"),
        ("পূর্ববর্তী প্রতিষ্ঠান", "ADM_PREVINST"),
        ("পূর্ববর্তী শ্রেণি", "ADM_PREVCLS"),
        ("ভর্তির ধরন", "ADM_TYPE"), ("ছবির ফাইল (পাথ/নাম)", "ADM_PHOTO"),
        ("নোট", "ADM_NOTE"),
    ]
    r = 4
    for label, name in rows2:
        cell(ws, "D%d" % r, label, f_bn(11, True), None, AL_L, BORDER_ALL)
        cell(ws, "E%d" % r, None, f_bn(11), INPUT_FILL, AL_L, BORDER_ALL)
        define_name(wb, name, "STUDENT_ADMISSION!$E$%d" % r)
        r += 1
    cell(ws, "G3", "কাস্টম ফিল্ড ০১–১০ (STUDENT_CUSTOM_FIELDS-এ সক্রিয় ফিল্ড)",
         f_bn(9, True, WHITE), HEAD_FILL, AL_C, BORDER_ALL)
    ws.merge_cells("G3:H3")
    for i in range(10):
        rr = 4 + i
        cell(ws, "G%d" % rr, '=IFERROR(INDEX(CF_LABEL,MATCH(%d,CF_NO,0)),"Custom %02d")' % (i + 1, i + 1),
             f_bn(10, True), BAND_FILL, AL_L, BORDER_ALL)
        cell(ws, "H%d" % rr, None, f_bn(11), INPUT_FILL, AL_L, BORDER_ALL)
        define_name(wb, "ADM_C%02d" % (i + 1), "STUDENT_ADMISSION!$H$%d" % rr)
    nav_button(ws, "B22", "✔ SAVE STUDENT", "STUDENT_ADMISSION", GREEN, 12)
    nav_button(ws, "D22", "✎ UPDATE STUDENT", "STUDENT_ADMISSION", PROF_BLUE, 12)
    nav_button(ws, "G22", "✖ CLEAR FORM", "STUDENT_ADMISSION", RED, 12)
    nav_button(ws, "B24", "🔍 SEARCH STUDENT", "STUDENT_DATABASE", NAVY, 11)
    nav_button(ws, "D24", "🖨 PRINT PROFILE", "STUDENT_PROFILE_360", GOLD, 11)
    nav_button(ws, "G24", "👤 PROFILE 360", "STUDENT_PROFILE_360", TEAL, 11)
    cell(ws, "A26", '=IF(ADM_NAMEBN="","নতুন শিক্ষার্থীর ID হবে: " & "STU-" & TEXT(CNT_STUDENT+1,"000000"),'
                    '"পরবর্তী ID: STU-" & TEXT(CNT_STUDENT+1,"000000") & " — SAVE STUDENT চাপুন")',
         f_bn(10, True, NAVY))
    ws.merge_cells("A26:H26")
    return ws


def build_student_custom_fields(wb):
    ws = wb.create_sheet("STUDENT_CUSTOM_FIELDS")
    sheet_setup(ws, tab_color=GOLD, freeze="A4")
    home_button(ws, "A1")
    set_widths(ws, [10, 30, 12, 30])
    cell(ws, "A2", "কাস্টম ফিল্ড কনফিগারেশন — লেবেল বাংলায় লিখুন এবং প্রয়োজনীয় ফিল্ড \"Y\" করুন। "
                   "ডাটাবেজে Custom 01–20 কলাম সংরক্ষিত আছে; লেবেল বদলালেও পুরোনো তথ্য হারায় না।",
         f_bn(10, color="666666"))
    col_fill_headers(ws, 3, ["Field No", "লেবেল (বাংলা)", "সক্রিয়? (Y/N)", "উদাহরণ"])
    examples = ["বৃত্তি", "বিশেষ নোট", "অভিভাবকের পেশা", "পূর্ববর্তী ফলাফল",
                "শিক্ষার্থী ক্যাটাগরি", "কাস্টম আইডেন্টিফিকেশন"]
    for i in range(20):
        r = 4 + i
        cell(ws, "A%d" % r, i + 1, f_en(10), None, AL_C, BORDER_ALL)
        cell(ws, "B%d" % r, examples[i] if i < len(examples) else "", f_bn(11), INPUT_FILL, AL_L, BORDER_ALL)
        cell(ws, "C%d" % r, "Y" if i < len(examples) else "N", f_en(11), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "D%d" % r, '=IF($C%d="Y","ডাটাবেজ: Custom %02d","নিষ্ক্রিয়")' % (r, i + 1),
             f_bn(9, color="888888"), None, AL_L, BORDER_ALL)
    make_table(ws, "tblCustomFields", 3, 3, nrows=20)
    dv_list(ws, "YES_NO", ["C%d" % (4 + i) for i in range(20)])
    define_name(wb, "CF_NO", "STUDENT_CUSTOM_FIELDS!$A$4:$A$23")
    define_name(wb, "CF_LABEL", "STUDENT_CUSTOM_FIELDS!$B$4:$B$23")
    define_name(wb, "CF_ACTIVE", "STUDENT_CUSTOM_FIELDS!$C$4:$C$23")
    return ws


def build_class_section(wb):
    ws = wb.create_sheet("CLASS_SECTION")
    sheet_setup(ws, tab_color=TEAL, freeze="A4")
    home_button(ws, "A1")
    set_widths(ws, [10, 22, 20, 22, 12, 8, 10, 8, 22])
    cell(ws, "A2", "শ্রেণি ও শাখা ব্যবস্থাপনা — নতুন শ্রেণি যোগ করলে ড্রপডাউন স্বয়ংক্রিয়ভাবে আপডেট হবে।",
         f_bn(10, color="666666"))
    col_fill_headers(ws, 3, ["Class ID", "শ্রেণির নাম", "English Name", "শাখাসমূহ",
                             "শিফট", "ক্রম", "সক্রিয়? (Y/N)", "", "সক্রিয় তালিকা (স্বয়ংক্রিয়)"])
    classes = ["প্লে", "নার্সারি", "কেজি", "প্রথম শ্রেণি", "দ্বিতীয় শ্রেণি", "তৃতীয় শ্রেণি",
               "চতুর্থ শ্রেণি", "পঞ্চম শ্রেণি", "ষষ্ঠ শ্রেণি", "সপ্তম শ্রেণি",
               "অষ্টম শ্রেণি", "নবম শ্রেণি", "দশম শ্রেণি"]
    for i, cn in enumerate(classes):
        r = 4 + i
        cell(ws, "A%d" % r, "CLS-%03d" % (i + 1), f_en(10), None, AL_C, BORDER_ALL)
        cell(ws, "B%d" % r, cn, f_bn(11), INPUT_FILL, AL_L, BORDER_ALL)
        cell(ws, "C%d" % r, "", f_en(10), INPUT_FILL, AL_L, BORDER_ALL)
        cell(ws, "D%d" % r, "A", f_en(10), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "E%d" % r, "প্রভাতী", f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "F%d" % r, i + 1, f_en(10), None, AL_C, BORDER_ALL)
        cell(ws, "G%d" % r, "Y", f_en(10), INPUT_FILL, AL_C, BORDER_ALL)
    make_table(ws, "tblClass", 3, 7, nrows=len(classes))
    dv_list(ws, "YES_NO", ["G%d" % (4 + i) for i in range(len(classes))])
    for i in range(30):
        r = 4 + i
        ws["J%d" % r] = '=IF(AND($B{r}<>"",$G{r}="Y"),COUNTIF($G$4:$G{r},"Y"),"")'.format(r=r)
        ws["I%d" % r] = '=IFERROR(INDEX($B$4:$B$33,MATCH(ROW()-3,$J$4:$J$33,0)),"")'
    define_name(wb, "CLASS_LIST",
                'OFFSET(CLASS_SECTION!$I$4,0,0,MAX(1,COUNTIF(CLASS_SECTION!$I$4:$I$33,"?*")),1)')
    define_name(wb, "CLS_NAME", "CLASS_SECTION!$B$4:$B$33")
    return ws


def build_academic_session(wb):
    ws = wb.create_sheet("ACADEMIC_SESSION")
    sheet_setup(ws, tab_color=TEAL, freeze="A4")
    home_button(ws, "A1")
    set_widths(ws, [10, 18, 12, 12, 10, 24, 24])
    cell(ws, "A2", "শিক্ষাবর্ষ ব্যবস্থাপনা — যেমন: ২০২৫, ২০২৫-২৬। সক্রিয় সেশনগুলো সব ড্রপডাউনে পাওয়া যাবে।",
         f_bn(10, color="666666"))
    col_fill_headers(ws, 3, ["Session ID", "শিক্ষাবর্ষ", "শুরু", "শেষ", "সক্রিয়? (Y/N)",
                             "", "", "সক্রিয় তালিকা (স্বয়ংক্রিয়)"])
    sessions = ["২০২৪", "২০২৫", "২০২৬"]
    for i, s in enumerate(sessions):
        r = 4 + i
        cell(ws, "A%d" % r, "SES-%03d" % (i + 1), f_en(10), None, AL_C, BORDER_ALL)
        cell(ws, "B%d" % r, s, f_bn(11), INPUT_FILL, AL_L, BORDER_ALL)
        cell(ws, "C%d" % r, None, f_en(10), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "D%d" % r, None, f_en(10), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "E%d" % r, "Y" if i == 1 else "N", f_en(10), INPUT_FILL, AL_C, BORDER_ALL)
        ws["C%d" % r].number_format = "yyyy-mm-dd"
        ws["D%d" % r].number_format = "yyyy-mm-dd"
    make_table(ws, "tblSession", 3, 5, nrows=len(sessions))
    dv_list(ws, "YES_NO", ["E%d" % (4 + i) for i in range(len(sessions))])
    dv_date(ws, ["C4", "D4", "C5", "D5", "C6", "D6"])
    for i in range(30):
        r = 4 + i
        ws["J%d" % r] = '=IF(AND($B{r}<>"",$E{r}="Y"),COUNTIF($E$4:$E{r},"Y"),"")'.format(r=r)
        ws["H%d" % r] = '=IFERROR(INDEX($B$4:$B$33,MATCH(ROW()-3,$J$4:$J$33,0)),"")'
    define_name(wb, "SESSION_LIST",
                'OFFSET(ACADEMIC_SESSION!$H$4,0,0,MAX(1,COUNTIF(ACADEMIC_SESSION!$H$4:$H$33,"?*")),1)')
    define_name(wb, "SES_NAME", "ACADEMIC_SESSION!$B$4:$B$33")
    return ws


def build_subject_management(wb):
    ws = wb.create_sheet("SUBJECT_MANAGEMENT")
    sheet_setup(ws, tab_color=TEAL, freeze="A4", landscape=True)
    home_button(ws, "A1")
    set_widths(ws, [11, 22, 10, 14, 10, 10, 10, 12, 13, 10, 26])
    cell(ws, "A2", "বিষয় ব্যবস্থাপনা — প্রতিটি বিষয় নির্দিষ্ট শ্রেণির জন্য যুক্ত করুন। "
                   "ধরন: আবশ্যিক (Compulsory) বা ঐচ্ছিক (Optional)।", f_bn(10, color="666666"))
    col_fill_headers(ws, 3, ["Subject ID", "বিষয়ের নাম", "কোড", "শ্রেণি", "পূর্ণমান",
                             "পাস মার্কস", "তত্ত্বীয়", "ব্যবহারিক", "ধরন",
                             "সক্রিয়? (Y/N)", "Key (শ্রেণি|বিষয়) — স্বয়ংক্রিয়"])
    subjects = [("বাংলা", "101"), ("ইংরেজি", "102"), ("গণিত", "109"),
                ("বিজ্ঞান", "127"), ("বাংলাদেশ ও বিশ্বপরিচয়", "150"),
                ("ধর্ম ও নৈতিক শিক্ষা", "111"), ("তথ্য ও যোগাযোগ প্রযুক্তি", "154")]
    for i, (sn, code) in enumerate(subjects):
        r = 4 + i
        cell(ws, "A%d" % r, "SUB-%03d" % (i + 1), f_en(10), None, AL_C, BORDER_ALL)
        cell(ws, "B%d" % r, sn, f_bn(11), INPUT_FILL, AL_L, BORDER_ALL)
        cell(ws, "C%d" % r, code, f_en(10), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "D%d" % r, "পঞ্চম শ্রেণি", f_bn(10), INPUT_FILL, AL_L, BORDER_ALL)
        cell(ws, "E%d" % r, 100, f_en(10), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "F%d" % r, 33, f_en(10), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "G%d" % r, 100, f_en(10), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "H%d" % r, 0, f_en(10), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "I%d" % r, "আবশ্যিক", f_bn(10), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "J%d" % r, "Y", f_en(10), INPUT_FILL, AL_C, BORDER_ALL)
        cell(ws, "K%d" % r, '=IF($B%d="","",$D%d&"|"&$B%d)' % (r, r, r),
             f_en(9), None, AL_L, BORDER_ALL)
    make_table(ws, "tblSubjects", 3, 11, nrows=len(subjects))
    dv_list(ws, "CLASS_LIST", ["D%d" % (4 + i) for i in range(len(subjects))])
    dv_list(ws, "SUBJECT_TYPE_LIST", ["I%d" % (4 + i) for i in range(len(subjects))])
    dv_list(ws, "YES_NO", ["J%d" % (4 + i) for i in range(len(subjects))])
    dv_decimal(ws, ["E4", "F4"], 0, 200)
    names = {"SUBJ_ID": "A", "SUBJ_NAME": "B", "SUBJ_CLS": "D", "SUBJ_FULL": "E",
             "SUBJ_PASS": "F", "SUBJ_TYPE": "I", "SUBJ_KEY": "K"}
    for n, L in names.items():
        define_name(wb, n, "SUBJECT_MANAGEMENT!$%s$4:$%s$%d" % (L, L, SUBJ_MAX_ROW))
    for i in range(60):
        r = 4 + i
        ws["N%d" % r] = '=IF(AND($B{r}<>"",$J{r}="Y"),COUNTIF($J$4:$J{r},"Y"),"")'.format(r=r)
        ws["M%d" % r] = '=IFERROR(INDEX($B$4:$B$63,MATCH(ROW()-3,$N$4:$N$63,0)),"")'
    define_name(wb, "SUBJ_LIST",
                'OFFSET(SUBJECT_MANAGEMENT!$M$4,0,0,MAX(1,COUNTIF(SUBJECT_MANAGEMENT!$M$4:$M$63,"?*")),1)')
    return ws
