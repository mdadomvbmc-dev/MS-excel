# -*- coding: utf-8 -*-
"""Shared styling/layout helpers for the Bengali Excel Management Suite builder."""

from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table, TableStyleInfo

# ---- Design system -------------------------------------------------------
NAVY = "17365D"
PROF_BLUE = "1F4E78"
TEAL = "0F766E"
GREEN = "548235"
ORANGE = "ED7D31"
RED = "C00000"
BG = "F3F6FA"
WHITE = "FFFFFF"
LGREY = "E7E6E6"
GOLD = "BF8F00"

FONT_BN = "SolaimanLipi"
FONT_EN = "Calibri"

thin = Side(style="thin", color="B4C6E7")
BORDER_ALL = Border(left=thin, right=thin, top=thin, bottom=thin)
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")     # editable cells
CALC_FILL = PatternFill("solid", fgColor="E2EFDA")      # calculated cells
HEAD_FILL = PatternFill("solid", fgColor=PROF_BLUE)
SUBHEAD_FILL = PatternFill("solid", fgColor=NAVY)
CARD_FILL = PatternFill("solid", fgColor=NAVY)
BAND_FILL = PatternFill("solid", fgColor="D9E2F3")


def f_bn(size=11, bold=False, color="1A1A1A"):
    return Font(name=FONT_BN, size=size, bold=bold, color=color)


def f_en(size=11, bold=False, color="1A1A1A", italic=False):
    return Font(name=FONT_EN, size=size, bold=bold, color=color, italic=italic)


def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def cell(ws, ref, value=None, font=None, fill=None, align=None, border=None,
         fmt=None):
    c = ws[ref]
    if value is not None:
        c.value = value
    if font:
        c.font = font
    if fill:
        c.fill = fill
    if align:
        c.alignment = align
    if border:
        c.border = border
    if fmt:
        c.number_format = fmt
    return c


AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_L = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_R = Alignment(horizontal="right", vertical="center")


def header_bar(ws, row, ncols, title_bn, subtitle=None, color=PROF_BLUE):
    """Section header bar across ncols columns."""
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=title_bn)
    c.font = Font(name=FONT_BN, size=13, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=color)
    c.alignment = AL_L
    ws.row_dimensions[row].height = 26
    for col in range(1, ncols + 1):
        ws.cell(row=row, column=col).fill = PatternFill("solid", fgColor=color)
    if subtitle:
        ws.merge_cells(start_row=row + 1, start_column=1, end_row=row + 1,
                       end_column=ncols)
        c2 = ws.cell(row=row + 1, column=1, value=subtitle)
        c2.font = f_bn(9, color="555555")
        c2.alignment = AL_L


def nav_button(ws, ref, label_bn, target_sheet, color=TEAL, size=11):
    """A hyperlink 'button' made of styled merged-free cells (no VBA needed)."""
    c = ws[ref]
    c.value = label_bn
    c.font = Font(name=FONT_BN, size=size, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=color)
    c.alignment = AL_C
    c.border = BORDER_ALL
    c.hyperlink = "#'%s'!A1" % target_sheet
    ws.row_dimensions[c.row].height = max(ws.row_dimensions[c.row].height or 0, 24)
    return c


def home_button(ws, ref="A1"):
    c = ws[ref]
    c.value = "⌂ হোম"
    c.font = Font(name=FONT_BN, size=10, bold=True, color=WHITE)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = AL_C
    c.hyperlink = "#'HOME'!A1"
    return c


def make_table(ws, name, first_row, ncols, nrows=1, style="TableStyleMedium2"):
    """Create a ListObject over the header row + n data rows."""
    last_col = get_column_letter(ncols)
    ref = "A%d:%s%d" % (first_row, last_col, first_row + nrows)
    t = Table(displayName=name, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True)
    ws.add_table(t)
    return t


def col_fill_headers(ws, row, headers, start_col=1, fill=HEAD_FILL):
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=start_col + i, value=h)
        c.font = Font(name=FONT_BN, size=10, bold=True, color=WHITE)
        c.fill = fill
        c.alignment = AL_C
        c.border = BORDER_ALL
    ws.row_dimensions[row].height = 22


def dv_list(ws, named_range, cells, allow_blank=True):
    dv = DataValidation(type="list", formula1="=%s" % named_range,
                        allow_blank=allow_blank, showErrorMessage=True)
    dv.error = "অনুগ্রহ করে তালিকা থেকে একটি মান নির্বাচন করুন।"
    dv.errorTitle = "ভুল নির্বাচন"
    ws.add_data_validation(dv)
    for c in cells:
        dv.add(c)
    return dv


def dv_date(ws, cells):
    dv = DataValidation(type="date", operator="between",
                        formula1="DATE(2000,1,1)", formula2="DATE(2060,12,31)",
                        allow_blank=True, showErrorMessage=True)
    dv.error = "অনুগ্রহ করে সঠিক তারিখ লিখুন (যেমন ২০২৬-০১-১৫)।"
    dv.errorTitle = "ভুল তারিখ"
    ws.add_data_validation(dv)
    for c in cells:
        dv.add(c)
    return dv


def dv_decimal(ws, cells, minv=0, maxv=9999999999):
    dv = DataValidation(type="decimal", operator="between",
                        formula1=str(minv), formula2=str(maxv),
                        allow_blank=True, showErrorMessage=True)
    dv.error = "অনুগ্রহ করে সঠিক সংখ্যা লিখুন।"
    dv.errorTitle = "ভুল সংখ্যা"
    ws.add_data_validation(dv)
    for c in cells:
        dv.add(c)
    return dv


def define_name(wb, name, ref):
    dn = DefinedName(name, attr_text=ref)
    try:
        wb.defined_names.add(dn)
    except AttributeError:
        wb.defined_names[name] = dn


def sheet_setup(ws, tab_color=PROF_BLUE, hide_grid=True, freeze=None,
                landscape=False, print_area=None, fit_width=1):
    ws.sheet_properties.tabColor = tab_color
    if hide_grid:
        ws.sheet_view.showGridLines = False
    if freeze:
        ws.freeze_panes = freeze
    ws.page_setup.paperSize = 9  # A4
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    if print_area:
        ws.print_area = print_area
    ws.page_setup.fitToWidth = fit_width
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
