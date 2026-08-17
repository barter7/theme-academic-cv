"""Shared styling + helpers for the Loss Summary Workbook builder."""
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, NamedStyle
from openpyxl.utils import get_column_letter

# ---- palette -------------------------------------------------------------
NAVY      = "1F3864"
NAVY_MID  = "2E5496"
SLATE     = "44546A"
GREY_BG   = "F2F2F2"
GREY_LN   = "BFBFBF"
INPUT_BG  = "FFF2CC"
INPUT_BD  = "BF8F00"
CALC_BG   = "EDF3FA"
WHITE     = "FFFFFF"
GOOD      = "C6EFCE"
WARN      = "FFEB9C"
BAD       = "FFC7CE"

FMT_MONEY  = '$#,##0;[Red]($#,##0);"-"'
FMT_MONEY2 = '$#,##0.00;[Red]($#,##0.00);"-"'
FMT_NUM    = '#,##0;[Red](#,##0);"-"'
FMT_DATE   = 'mm/dd/yyyy'
FMT_PCT    = '0.0%;[Red](0.0%);"-"'
FMT_RATIO  = '0.00;[Red](0.00);"-"'

thin = Side(style="thin", color=GREY_LN)
BORDER_ALL = Border(left=thin, right=thin, top=thin, bottom=thin)
BORDER_BOX = Border(left=Side(style="medium", color=INPUT_BD),
                    right=Side(style="medium", color=INPUT_BD),
                    top=Side(style="medium", color=INPUT_BD),
                    bottom=Side(style="medium", color=INPUT_BD))


def register_styles(wb):
    def add(st):
        if st.name not in wb.named_styles:
            wb.add_named_style(st)

    s = NamedStyle("lsw_title")
    s.font = Font(name="Calibri", size=18, bold=True, color=NAVY)
    add(s)

    s = NamedStyle("lsw_subtitle")
    s.font = Font(name="Calibri", size=11, italic=True, color=SLATE)
    add(s)

    s = NamedStyle("lsw_sectionhdr")
    s.font = Font(name="Calibri", size=11, bold=True, color=WHITE)
    s.fill = PatternFill("solid", fgColor=NAVY)
    s.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    add(s)

    s = NamedStyle("lsw_colhdr")
    s.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
    s.fill = PatternFill("solid", fgColor=NAVY_MID)
    s.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    s.border = BORDER_ALL
    add(s)

    s = NamedStyle("lsw_label")
    s.font = Font(name="Calibri", size=10, bold=True, color=SLATE)
    s.alignment = Alignment(horizontal="left", vertical="center")
    add(s)

    s = NamedStyle("lsw_input")
    s.font = Font(name="Calibri", size=10, color="000000")
    s.fill = PatternFill("solid", fgColor=INPUT_BG)
    s.border = BORDER_BOX
    s.alignment = Alignment(horizontal="left", vertical="center")
    add(s)

    s = NamedStyle("lsw_note")
    s.font = Font(name="Calibri", size=9, italic=True, color=SLATE)
    s.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    add(s)

    s = NamedStyle("lsw_cell")
    s.font = Font(name="Calibri", size=10)
    s.border = BORDER_ALL
    s.alignment = Alignment(horizontal="right", vertical="center")
    add(s)

    s = NamedStyle("lsw_cell_l")
    s.font = Font(name="Calibri", size=10)
    s.border = BORDER_ALL
    s.alignment = Alignment(horizontal="left", vertical="center")
    add(s)

    s = NamedStyle("lsw_total")
    s.font = Font(name="Calibri", size=10, bold=True, color=WHITE)
    s.fill = PatternFill("solid", fgColor=SLATE)
    s.border = BORDER_ALL
    s.alignment = Alignment(horizontal="right", vertical="center")
    add(s)


def set_widths(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def band(ws, row, col_from, col_to, text, style="lsw_sectionhdr"):
    for c in range(col_from, col_to + 1):
        ws.cell(row, c).style = style
    ws.cell(row, col_from).value = text
    ws.row_dimensions[row].height = 20


def header_row(ws, row, col_start, headers, height=32):
    for i, h in enumerate(headers):
        c = ws.cell(row, col_start + i)
        c.value = h
        c.style = "lsw_colhdr"
    ws.row_dimensions[row].height = height


def sheet_chrome(ws, title, subtitle=None, last_col="R"):
    ws.sheet_view.showGridLines = False
    ws["A1"] = title
    ws["A1"].style = "lsw_title"
    ws.row_dimensions[1].height = 26
    if subtitle:
        ws["A2"] = subtitle
        ws["A2"].style = "lsw_subtitle"
