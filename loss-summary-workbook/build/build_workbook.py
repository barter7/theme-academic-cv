#!/usr/bin/env python3
"""
Build "Loss Summary Workbook 2.0.xlsx".

A macro-free, self-contained replacement for the Excel-template + Power BI pair.
Every exhibit that previously lived in the .pbix is reproduced with native Excel
formulas and native charts, so the workbook updates the moment loss-run data is
pasted -- no refresh, no external data source, no custom visuals.

Run:  python3 build/build_workbook.py
"""
import os
import sys
from datetime import date

from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo, TableColumn, TableFormula
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, LineChart, Reference, Series
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter, quote_sheetname

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import (register_styles, set_widths, band, header_row, sheet_chrome,
                    FMT_MONEY, FMT_NUM, FMT_DATE, FMT_PCT, FMT_RATIO,
                    NAVY, NAVY_MID, SLATE, GREY_BG, CALC_BG, WHITE,
                    GOOD, WARN, BAD, BORDER_ALL)

OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   "Loss Summary Workbook 2.0.xlsx")

MAX_TERMS = 15          # policy terms shown per line of coverage on the exhibits
POLICY_ROWS = 40        # capacity of the policy-term schedule
LIST_ROWS = 30          # capacity of each lookup list
MAP_ROWS = 60           # capacity of the coverage map
STATUS_ROWS = 40
LIST_N = 30             # rows in each claim-detail exhibit


def L(i):
    return get_column_letter(i)


# =====================================================================
#  column definitions for the two loss-run tables
# =====================================================================
RAW_COLS = [
    ("Claim ID",         18, None,      "General"),
    ("Line of Coverage", 22, None,      "General"),
    ("Date of Loss",     13, None,      FMT_DATE),
    ("Status",           14, None,      "General"),
    ("State",            8,  None,      "General"),
    ("Claimant",         22, None,      "General"),
    ("Description",      40, None,      "General"),
    ("Net Paid",         14, None,      FMT_MONEY),
    ("O/S Reserves",     14, None,      FMT_MONEY),
    ("Total Incurred",   15, None,      FMT_MONEY),
]

CUR_DERIVED = [
    ("Row Active", 9, 'IF(AND([@[Claim ID]]="",[@[Date of Loss]]=""),0,1)', FMT_NUM),
    ("LOC", 9,
     'IF([@[Row Active]]=0,"",IFERROR(VLOOKUP(TRIM(UPPER([@[Line of Coverage]]&"")),LOCMap,2,FALSE),"UNMAPPED"))',
     "General"),
    ("Term Matches", 11,
     'IF(OR([@[Row Active]]=0,[@LOC]="",[@LOC]="UNMAPPED",NOT(ISNUMBER([@[Date of Loss]]))),0,'
     'SUMPRODUCT((PolicyTerms[LOC]=[@LOC])*(PolicyTerms[Effective]<=[@[Date of Loss]])'
     '*(PolicyTerms[Expiration]>[@[Date of Loss]])))',
     FMT_NUM),
    ("Term Row", 10,
     'IF([@[Term Matches]]<>1,"",'
     'SUMPRODUCT((PolicyTerms[LOC]=[@LOC])*(PolicyTerms[Effective]<=[@[Date of Loss]])'
     '*(PolicyTerms[Expiration]>[@[Date of Loss]])*ROW(PolicyTerms[LOC]))'
     '-ROW(INDEX(PolicyTerms[LOC],1))+1)',
     FMT_NUM),
    ("Policy Year", 12, 'IF([@[Term Row]]="","",INDEX(PolicyTerms[Effective],[@[Term Row]]))', FMT_DATE),
    ("Policy Period", 22,
     'IF([@[Row Active]]=0,"",IF([@[Term Row]]="","Unmatched",INDEX(PolicyTerms[Term Label],[@[Term Row]])))',
     "General"),
    ("Status Std", 11,
     'IF([@[Row Active]]=0,"",IFERROR(VLOOKUP(TRIM(UPPER([@Status]&"")),StatusMap,2,FALSE),'
     'IF(LEFT(TRIM(UPPER([@Status]&"")),1)="C","Closed","Open")))',
     "General"),
    ("Incurred", 14,
     'IF([@[Row Active]]=0,0,IF([@[Total Incurred]]="",N([@[Net Paid]])+N([@[O/S Reserves]]),'
     'N([@[Total Incurred]])))',
     FMT_MONEY),
    ("Recon Diff", 12,
     'IF(OR([@[Row Active]]=0,[@[Total Incurred]]=""),0,'
     'N([@[Total Incurred]])-(N([@[Net Paid]])+N([@[O/S Reserves]])))',
     FMT_MONEY),
    ("Open", 8,  'IF([@[Status Std]]="Open",1,0)', FMT_NUM),
    ("Closed", 8, 'IF([@[Status Std]]="Closed",1,0)', FMT_NUM),
    ("Closed w Pay", 12,
     'IF(AND([@[Status Std]]="Closed",N([@[Net Paid]])>0),1,0)', FMT_NUM),
    ("Zero Pay Closed", 13,
     'IF(AND([@[Status Std]]="Closed",N([@[Net Paid]])<=0),1,0)', FMT_NUM),
    ("Retention", 13, 'IF([@[Term Row]]="","",INDEX(PolicyTerms[Retention],[@[Term Row]]))', FMT_MONEY),
    ("Retained Loss", 14,
     'IF([@[Row Active]]=0,0,IF(ISNUMBER([@Retention]),MIN([@Incurred],[@Retention]),[@Incurred]))',
     FMT_MONEY),
    ("Excess Loss", 13,
     'IF([@[Row Active]]=0,0,IF(ISNUMBER([@Retention]),MAX(0,[@Incurred]-[@Retention]),0))', FMT_MONEY),
    ("Over Retention", 13,
     'IF(AND([@[Row Active]]=1,ISNUMBER([@Retention]),[@Incurred]>[@Retention]),1,0)', FMT_NUM),
    ("Large Loss", 11,
     'IF(AND([@[Row Active]]=1,ISNUMBER(LargeLossThreshold),[@Incurred]>=LargeLossThreshold),1,0)', FMT_NUM),
    ("Claim Key", 20, 'IF([@[Row Active]]=0,"",TRIM([@[Claim ID]]&"")&"|"&[@LOC])', "General"),
    ("In Prior", 9,
     'IF([@[Claim Key]]="",0,COUNTIFS(PriorYear[Claim Key],[@[Claim Key]]))', FMT_NUM),
    ("Prior Incurred", 14,
     'IF([@[Claim Key]]="",0,SUMIFS(PriorYear[Incurred],PriorYear[Claim Key],[@[Claim Key]]))', FMT_MONEY),
    ("New Claim", 10,
     'IF(AND([@[Row Active]]=1,HasPrior=1,[@[In Prior]]=0),1,0)', FMT_NUM),
    ("Change in Incurred", 15,
     'IF(OR([@[Row Active]]=0,HasPrior=0),0,[@Incurred]-[@[Prior Incurred]])', FMT_MONEY),
    ("Data Issues", 34,
     'IF([@[Row Active]]=0,"",TRIM('
     'IF([@LOC]="UNMAPPED","Coverage not mapped. ","")'
     '&IF(NOT(ISNUMBER([@[Date of Loss]])),"Date of loss missing or text. ","")'
     '&IF(AND(ISNUMBER([@[Date of Loss]]),[@LOC]<>"UNMAPPED",[@[Term Matches]]=0),"No policy term covers this date of loss. ","")'
     '&IF([@[Term Matches]]>1,"Date of loss falls inside more than one policy term. ","")'
     '&IF(ABS([@[Recon Diff]])>1,"Total incurred <> paid + O/S. ","")'
     '&IF([@Incurred]<0,"Negative incurred. ","")'
     '&IF([@[Claim ID]]="","Claim ID missing. ","")'
     '&IF(AND(ISNUMBER([@[Date of Loss]]),ISNUMBER(ValDate),[@[Date of Loss]]>ValDate),'
     '"Date of loss is after the valuation date. ","")'
     '&IF(COUNTIFS(CurrentYear[Claim Key],[@[Claim Key]])>1,"Duplicate claim ID. ","")))',
     "General"),
    ("In Scope", 9,
     'IF(AND([@[Row Active]]=1,[@LOC]=SelLOC,OR(SelStatus="All",[@[Status Std]]=SelStatus),'
     'OR(SelYear="All",[@[Policy Period]]=SelYear)),1,0)', FMT_NUM),
    ("Sort Incurred", 12,
     'IF([@[In Scope]]=0,"",[@Incurred]-ROW()/1000000)', FMT_NUM),
    ("Sort New", 12,
     'IF(OR([@[In Scope]]=0,[@[New Claim]]=0),"",[@Incurred]-ROW()/1000000)', FMT_NUM),
    ("Sort Change", 12,
     'IF(OR([@[In Scope]]=0,HasPrior=0),"",[@[Change in Incurred]]-ROW()/1000000)', FMT_NUM),
    ("Sort Excess", 12,
     'IF(OR([@[In Scope]]=0,[@[Over Retention]]=0),"",[@Incurred]-ROW()/1000000)', FMT_NUM),
    ("Rank Incurred", 11,
     'IF([@[Sort Incurred]]="","",RANK([@[Sort Incurred]],CurrentYear[Sort Incurred]))', FMT_NUM),
    ("Rank New", 10,
     'IF([@[Sort New]]="","",RANK([@[Sort New]],CurrentYear[Sort New]))', FMT_NUM),
    ("Rank Change", 11,
     'IF([@[Sort Change]]="","",RANK([@[Sort Change]],CurrentYear[Sort Change]))', FMT_NUM),
    ("Rank Excess", 11,
     'IF([@[Sort Excess]]="","",RANK([@[Sort Excess]],CurrentYear[Sort Excess]))', FMT_NUM),
]

PRI_DERIVED = [
    ("Row Active", 9, 'IF(AND([@[Claim ID]]="",[@[Date of Loss]]=""),0,1)', FMT_NUM),
    ("LOC", 9,
     'IF([@[Row Active]]=0,"",IFERROR(VLOOKUP(TRIM(UPPER([@[Line of Coverage]]&"")),LOCMap,2,FALSE),"UNMAPPED"))',
     "General"),
    ("Term Matches", 11,
     'IF(OR([@[Row Active]]=0,[@LOC]="",[@LOC]="UNMAPPED",NOT(ISNUMBER([@[Date of Loss]]))),0,'
     'SUMPRODUCT((PolicyTerms[LOC]=[@LOC])*(PolicyTerms[Effective]<=[@[Date of Loss]])'
     '*(PolicyTerms[Expiration]>[@[Date of Loss]])))',
     FMT_NUM),
    ("Term Row", 10,
     'IF([@[Term Matches]]<>1,"",'
     'SUMPRODUCT((PolicyTerms[LOC]=[@LOC])*(PolicyTerms[Effective]<=[@[Date of Loss]])'
     '*(PolicyTerms[Expiration]>[@[Date of Loss]])*ROW(PolicyTerms[LOC]))'
     '-ROW(INDEX(PolicyTerms[LOC],1))+1)',
     FMT_NUM),
    ("Policy Year", 12, 'IF([@[Term Row]]="","",INDEX(PolicyTerms[Effective],[@[Term Row]]))', FMT_DATE),
    ("Policy Period", 22,
     'IF([@[Row Active]]=0,"",IF([@[Term Row]]="","Unmatched",INDEX(PolicyTerms[Term Label],[@[Term Row]])))',
     "General"),
    ("Status Std", 11,
     'IF([@[Row Active]]=0,"",IFERROR(VLOOKUP(TRIM(UPPER([@Status]&"")),StatusMap,2,FALSE),'
     'IF(LEFT(TRIM(UPPER([@Status]&"")),1)="C","Closed","Open")))',
     "General"),
    ("Incurred", 14,
     'IF([@[Row Active]]=0,0,IF([@[Total Incurred]]="",N([@[Net Paid]])+N([@[O/S Reserves]]),'
     'N([@[Total Incurred]])))',
     FMT_MONEY),
    ("Open", 8,  'IF([@[Status Std]]="Open",1,0)', FMT_NUM),
    ("Closed", 8, 'IF([@[Status Std]]="Closed",1,0)', FMT_NUM),
    ("Claim Key", 20, 'IF([@[Row Active]]=0,"",TRIM([@[Claim ID]]&"")&"|"&[@LOC])', "General"),
    ("In Current", 10,
     'IF([@[Claim Key]]="",0,COUNTIFS(CurrentYear[Claim Key],[@[Claim Key]]))', FMT_NUM),
    ("Dropped From Run", 13,
     'IF(AND([@[Row Active]]=1,[@[In Current]]=0),1,0)', FMT_NUM),
]


# =====================================================================
#  reference lists
# =====================================================================
LOC_CODES = [
    ("WC",    "Workers Compensation"),
    ("GL",    "General Liability"),
    ("AL",    "Automobile Liability"),
    ("APD",   "Automobile Physical Damage"),
    ("PROP",  "Property"),
    ("UMB",   "Umbrella / Excess"),
    ("EPL",   "Employment Practices Liability"),
    ("PROF",  "Professional Liability"),
    ("CYBER", "Cyber Liability"),
    ("CRIME", "Crime / Fidelity"),
]

# raw loss-run coverage text -> LOC code.  Stored UPPER-case; the lookup
# upper-cases and trims the incoming value before matching.
LOC_MAP = [
    ("WC", "WC"), ("WORKERS COMP", "WC"), ("WORKERS COMPENSATION", "WC"),
    ("WORKERS' COMPENSATION", "WC"), ("WORKER'S COMPENSATION", "WC"),
    ("WORK COMP", "WC"), ("COMP", "WC"), ("WORKERS COMPENSATION - INDEMNITY", "WC"),
    ("GL", "GL"), ("GENERAL LIABILITY", "GL"), ("CGL", "GL"),
    ("COMMERCIAL GENERAL LIABILITY", "GL"), ("PRODUCTS LIABILITY", "GL"),
    ("PREMISES LIABILITY", "GL"), ("GENERAL LIABILITY - BI", "GL"),
    ("AL", "AL"), ("AUTO LIABILITY", "AL"), ("AUTOMOBILE LIABILITY", "AL"),
    ("COMMERCIAL AUTO", "AL"), ("AUTO", "AL"), ("BUSINESS AUTO", "AL"),
    ("APD", "APD"), ("AUTO PHYSICAL DAMAGE", "APD"),
    ("AUTOMOBILE PHYSICAL DAMAGE", "APD"), ("PHYSICAL DAMAGE", "APD"),
    ("COLLISION", "APD"), ("COMPREHENSIVE", "APD"),
    ("PROPERTY", "PROP"), ("COMMERCIAL PROPERTY", "PROP"), ("PROP", "PROP"),
    ("UMBRELLA", "UMB"), ("EXCESS", "UMB"), ("UMB", "UMB"),
    ("EPL", "EPL"), ("EPLI", "EPL"), ("EMPLOYMENT PRACTICES LIABILITY", "EPL"),
    ("PROFESSIONAL LIABILITY", "PROF"), ("E&O", "PROF"), ("ERRORS & OMISSIONS", "PROF"),
    ("CYBER", "CYBER"), ("CYBER LIABILITY", "CYBER"),
    ("CRIME", "CRIME"), ("FIDELITY", "CRIME"),
]

STATUS_MAP = [
    ("OPEN", "Open"), ("O", "Open"), ("OPN", "Open"), ("REOPEN", "Open"),
    ("RE-OPEN", "Open"), ("REOPENED", "Open"), ("RE-OPENED", "Open"),
    ("PENDING", "Open"), ("ACTIVE", "Open"), ("LITIGATION", "Open"),
    ("IN SUIT", "Open"), ("SUBROGATION", "Open"), ("SUBRO", "Open"),
    ("CLOSED", "Closed"), ("C", "Closed"), ("CLSD", "Closed"),
    ("CLOSED - PAID", "Closed"), ("CLOSED WITH PAYMENT", "Closed"),
    ("CLOSED W/PAY", "Closed"), ("CLOSED NO PAY", "Closed"),
    ("DENIED", "Closed"), ("DISMISSED", "Closed"), ("SETTLED", "Closed"),
    ("FINAL", "Closed"), ("RECORD ONLY", "Closed"), ("INCIDENT ONLY", "Closed"),
]

STATES = ["AL","AK","AZ","AR","CA","CO","CT","DE","DC","FL","GA","HI","ID","IL",
          "IN","IA","KS","KY","LA","ME","MD","MA","MI","MN","MS","MO","MT","NE",
          "NV","NH","NJ","NM","NY","NC","ND","OH","OK","OR","PA","RI","SC","SD",
          "TN","TX","UT","VT","VA","WA","WV","WI","WY"]


# =====================================================================
#  sheet: Lists
# =====================================================================
def build_lists(wb):
    ws = wb.create_sheet("Lists")
    sheet_chrome(ws, "Reference Lists",
                 "Everything the workbook uses to normalise a loss run. Add rows here rather than "
                 "editing formulas -- new carrier spellings, new lines of coverage and new claim "
                 "statuses are all handled from this sheet.")
    set_widths(ws, {"A": 12, "B": 34, "C": 3, "D": 38, "E": 12, "F": 3,
                    "G": 28, "H": 14, "I": 3, "J": 14, "K": 3, "L": 10})

    band(ws, 4, 1, 2, "Lines of coverage")
    header_row(ws, 5, 1, ["LOC Code", "Description"], height=18)
    for i, (code, desc) in enumerate(LOC_CODES):
        ws.cell(6 + i, 1, code).style = "lsw_cell_l"
        ws.cell(6 + i, 2, desc).style = "lsw_cell_l"
    for i in range(len(LOC_CODES), LIST_ROWS):
        ws.cell(6 + i, 1).style = "lsw_cell_l"
        ws.cell(6 + i, 2).style = "lsw_cell_l"

    band(ws, 4, 4, 5, "Coverage text on the loss run  ->  LOC code")
    header_row(ws, 5, 4, ["Loss run text (UPPER CASE)", "LOC Code"], height=18)
    for i, (raw, code) in enumerate(LOC_MAP):
        ws.cell(6 + i, 4, raw).style = "lsw_cell_l"
        ws.cell(6 + i, 5, code).style = "lsw_cell_l"
    for i in range(len(LOC_MAP), MAP_ROWS):
        ws.cell(6 + i, 4).style = "lsw_cell_l"
        ws.cell(6 + i, 5).style = "lsw_cell_l"

    band(ws, 4, 7, 8, "Claim status  ->  Open / Closed")
    header_row(ws, 5, 7, ["Loss run status (UPPER CASE)", "Standard"], height=18)
    for i, (raw, std) in enumerate(STATUS_MAP):
        ws.cell(6 + i, 7, raw).style = "lsw_cell_l"
        ws.cell(6 + i, 8, std).style = "lsw_cell_l"
    for i in range(len(STATUS_MAP), STATUS_ROWS):
        ws.cell(6 + i, 7).style = "lsw_cell_l"
        ws.cell(6 + i, 8).style = "lsw_cell_l"

    band(ws, 4, 10, 10, "Status filter")
    header_row(ws, 5, 10, ["Option"], height=18)
    for i, opt in enumerate(["All", "Open", "Closed"]):
        ws.cell(6 + i, 10, opt).style = "lsw_cell_l"

    band(ws, 4, 12, 12, "States")
    header_row(ws, 5, 12, ["Code"], height=18)
    for i, st in enumerate(STATES):
        ws.cell(6 + i, 12, st).style = "lsw_cell_l"

    ws.cell(3, 1, "Anything not found in these lists is reported on the Data Checks sheet -- it is "
                  "never silently dropped.").style = "lsw_note"
    return ws


# =====================================================================
#  sheet: Data Entry
# =====================================================================
def build_data_entry(wb):
    ws = wb.create_sheet("Data Entry")
    sheet_chrome(ws, "Data Entry")
    ws["A2"] = ("Fill in the yellow cells only. Everything else on this sheet, and every exhibit in "
                "the workbook, calculates automatically.")
    ws["A2"].style = "lsw_subtitle"
    set_widths(ws, {"A": 26, "B": 22, "C": 22, "D": 14, "E": 26, "F": 14,
                    "G": 16, "H": 16, "I": 22, "J": 16, "K": 26, "L": 12})

    band(ws, 4, 1, 5, "Engagement details")
    fields = [
        ("Client name",                  "B5", "text",  ""),
        ("Prepared by",                  "B6", "text",  ""),
        ("Current valuation date",       "B7", "date",  date(2026, 6, 30)),
        ("Prior valuation date",         "B8", "date",  date(2025, 6, 30)),
        ("Large loss threshold",         "B9", "money", 50000),
    ]
    for label, ref, kind, default in fields:
        r = int(ref[1:])
        ws.cell(r, 1, label).style = "lsw_label"
        c = ws[ref]
        c.style = "lsw_input"
        c.value = default
        if kind == "date":
            c.number_format = FMT_DATE
        elif kind == "money":
            c.number_format = FMT_MONEY
    ws["C7"] = "As shown on the current loss run."
    ws["C8"] = "The valuation the current run is compared against."
    ws["C9"] = "Claims at or above this incurred amount are treated as large losses."
    for r in (7, 8, 9):
        ws.cell(r, 3).style = "lsw_note"

    # derived helper cells
    ws["A11"] = "Prior loss run supplied?"
    ws["A11"].style = "lsw_label"
    ws["B11"] = "=IF(SUM(PriorYear[Row Active])>0,1,0)"
    ws["B11"].style = "lsw_cell"
    ws["C11"] = ('1 = a prior-valuation loss run has been pasted, so year-over-year development and '
                 '"new claim" flags are live. 0 = current valuation only.')
    ws["C11"].style = "lsw_note"

    band(ws, 13, 1, 12, "Policy term schedule")
    ws["A14"] = ("One row per policy term, per line of coverage. Add or delete rows freely -- the "
                 "exhibits read this table, not fixed cell addresses. Enter terms in any order; "
                 "they are sorted by effective date on the exhibits.")
    ws["A14"].style = "lsw_note"
    ws.row_dimensions[14].height = 28

    hdr = 16
    cols = [
        ("LOC",            None),
        ("Effective",      None),
        ("Expiration",     'IF([@Effective]="","",EDATE([@Effective],12))'),
        ("Valued As Of",   'IF([@Effective]="","",ValDate)'),
        ("Carrier",        None),
        ("Retention",      None),
        ("Premium",        None),
        ("Exposure",       None),
        ("Exposure Basis", None),
        ("Term Seq",       'IF([@Effective]="","",COUNTIFS(PolicyTerms[LOC],[@LOC],'
                           'PolicyTerms[Effective],"<="&[@Effective]))'),
        ("Term Key",       'IF([@Effective]="","",[@LOC]&"|"&[@[Term Seq]])'),
        ("Term Label",     'IF([@Effective]="","",TEXT([@Effective],"mm/dd/yy")&" - "'
                           '&TEXT([@Expiration],"mm/dd/yy"))'),
    ]
    header_row(ws, hdr, 1, [c[0] for c in cols], height=30)

    fmts = {"Effective": FMT_DATE, "Expiration": FMT_DATE, "Valued As Of": FMT_DATE,
            "Retention": FMT_MONEY, "Premium": FMT_MONEY, "Exposure": '#,##0',
            "Term Seq": FMT_NUM}
    tcols = []
    for i, (name, formula) in enumerate(cols, start=1):
        tc = TableColumn(id=i, name=name)
        if formula:
            tc.calculatedColumnFormula = TableFormula(attr_text=formula)
        tcols.append(tc)
        for r in range(hdr + 1, hdr + 1 + POLICY_ROWS):
            cell = ws.cell(r, i)
            cell.style = "lsw_input" if formula is None else "lsw_cell"
            if formula:
                cell.value = "=" + formula
            if name in fmts:
                cell.number_format = fmts[name]

    ref = f"A{hdr}:{L(len(cols))}{hdr + POLICY_ROWS}"
    t = Table(displayName="PolicyTerms", ref=ref, tableColumns=tcols)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(t)
    ws.freeze_panes = f"A{hdr + 1}"

    dv = DataValidation(type="list", formula1="LOCCodes", allow_blank=True,
                        showDropDown=False, errorTitle="Unknown line of coverage",
                        error="Pick a code from the list, or add the new code on the Lists sheet.")
    ws.add_data_validation(dv)
    dv.add(f"A{hdr+1}:A{hdr+POLICY_ROWS}")
    return ws


# =====================================================================
#  sheets: Loss Input / Prior Year Losses
# =====================================================================
def build_loss_sheet(wb, sheet_name, table_name, derived, blurb):
    ws = wb.create_sheet(sheet_name)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90

    all_cols = [(n, w, None, f) for (n, w, _, f) in RAW_COLS] + \
               [(n, w, fo, f) for (n, w, fo, f) in derived]

    tcols = []
    for i, (name, width, formula, fmt) in enumerate(all_cols, start=1):
        ws.column_dimensions[L(i)].width = width
        h = ws.cell(1, i, name)
        h.style = "lsw_colhdr"
        cell = ws.cell(2, i)
        if formula:
            cell.value = "=" + formula
            cell.style = "lsw_cell"
        else:
            cell.style = "lsw_input"
        if fmt and fmt != "General":
            cell.number_format = fmt
        tc = TableColumn(id=i, name=name)
        if formula:
            tc.calculatedColumnFormula = TableFormula(attr_text=formula)
        tcols.append(tc)

    ws.row_dimensions[1].height = 34
    ref = f"A1:{L(len(all_cols))}2"
    t = Table(displayName=table_name, ref=ref, tableColumns=tcols)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(t)
    ws.freeze_panes = "K2"

    # instruction block parked to the right of the table so it can never be pasted over
    c0 = len(all_cols) + 2
    ws.column_dimensions[L(c0)].width = 3
    ws.column_dimensions[L(c0 + 1)].width = 90
    ws.cell(1, c0 + 1, blurb).style = "lsw_note"
    ws.cell(1, c0 + 1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[1].height = 34
    return ws


CUR_BLURB = (
    "PASTE THE CURRENT-VALUATION LOSS RUN INTO COLUMNS A-J, STARTING IN CELL A2.\n"
    "\n"
    "1.  Paste as VALUES (Home > Paste > Paste Values) so carrier formatting does not travel with the data.\n"
    "2.  Paste over row 2 -- the table grows to fit and columns K onwards fill themselves in.\n"
    "3.  Columns K onwards are calculated. Do not type in them.\n"
    "4.  If your loss run has no 'Total Incurred' column, leave column J empty; the workbook uses "
    "Net Paid + O/S Reserves instead.\n"
    "5.  Check the Data Checks sheet before you circulate anything.\n"
    "\n"
    "To clear the sheet for a new client: select rows 3 to the bottom of the table, right-click > "
    "Delete Table Rows, then clear A2:J2."
)

PRI_BLURB = (
    "PASTE THE PRIOR-VALUATION LOSS RUN INTO COLUMNS A-J, STARTING IN CELL A2.\n"
    "\n"
    "This is the same claim population at an earlier valuation date. It drives the development "
    "exhibits, the 'new claim' flag and the adverse-development list.\n"
    "\n"
    "Claims are matched to the current run on Claim ID + line of coverage, so use the same claim "
    "numbering from the same carrier system. If you have no prior run, leave this sheet empty -- "
    "the development exhibits will simply report nothing rather than showing every claim as new."
)


# =====================================================================
#  sheet: Summary
# =====================================================================
GRID_HDR = 8
GRID_TOP = 9
GRID_BOT = GRID_TOP + MAX_TERMS - 1      # 23
GRID_TOT = GRID_BOT + 1                  # 24

SUM_HDRS = ["Policy Period", "Carrier", "Retention", "Premium", "Exposure",
            "Total Claims", "Open", "Closed", "Closed w/ Pay", "Zero-Pay Closed",
            "Net Paid", "O/S Reserves", "Total Incurred", "Avg Incurred per Claim",
            "Loss Ratio (Incurred / Premium)", "Incurred per Exposure Unit",
            "Retained Loss", "Excess Loss"]
SUM_WIDTHS = [23, 18, 13, 13, 13, 10, 9, 9, 11, 12, 14, 14, 15, 14, 12, 13, 14, 13]
SUM_FMT = {3: FMT_MONEY, 4: FMT_MONEY, 5: '#,##0', 6: FMT_NUM, 7: FMT_NUM, 8: FMT_NUM,
           9: FMT_NUM, 10: FMT_NUM, 11: FMT_MONEY, 12: FMT_MONEY, 13: FMT_MONEY,
           14: FMT_MONEY, 15: FMT_PCT, 16: FMT_RATIO, 17: FMT_MONEY, 18: FMT_MONEY}


def filter_bar(ws, first_sheet=False):
    """Rows 4-6: the slicer equivalent. Only the Summary sheet owns the inputs."""
    band(ws, 4, 1, 18, "Selection")
    pairs = [(1, "Line of coverage", 2), (4, "Claim status", 5), (7, "Policy year (claim detail)", 8)]
    for lc, label, ic in pairs:
        ws.cell(5, lc, label + ":").style = "lsw_label"
    ws.cell(6, 1, "Valued as of:").style = "lsw_label"
    ws.cell(6, 4, "Prior valuation:").style = "lsw_label"
    ws.cell(6, 7, "Large loss threshold:").style = "lsw_label"
    if first_sheet:
        for _, _, ic in pairs:
            ws.cell(5, ic).style = "lsw_input"
        ws.cell(5, 2).value = "WC"
        ws.cell(5, 5).value = "All"
        ws.cell(5, 8).value = "All"
    else:
        ws.cell(5, 2).value = "=SelLOC"
        ws.cell(5, 5).value = "=SelStatus"
        ws.cell(5, 8).value = "=SelYear"
        for _, _, ic in pairs:
            ws.cell(5, ic).style = "lsw_cell_l"
        ws.cell(9, 1)  # touch
    ws.cell(6, 2).value = "=ValDate"
    ws.cell(6, 5).value = "=PriorValDate"
    ws.cell(6, 8).value = "=LargeLossThreshold"
    ws.cell(6, 2).number_format = FMT_DATE
    ws.cell(6, 5).number_format = FMT_DATE
    ws.cell(6, 8).number_format = FMT_MONEY
    for c in (2, 5, 8):
        ws.cell(6, c).style = "lsw_cell_l"
        ws.cell(6, c).number_format = {2: FMT_DATE, 5: FMT_DATE, 8: FMT_MONEY}[c]
    if not first_sheet:
        ws.cell(3, 1, "Selections are made on the Summary sheet and apply to every exhibit.").style = "lsw_note"


def term_helpers(ws, hcol=20):
    """Columns T/U/V: term key, matched row in PolicyTerms, effective date."""
    for i in range(MAX_TERMS):
        r = GRID_TOP + i
        ws.cell(r, hcol).value = f'=SelLOC&"|"&{i+1}'
        ws.cell(r, hcol + 1).value = f'=IFERROR(MATCH(${L(hcol)}{r},PolicyTerms[Term Key],0),"")'
        ws.cell(r, hcol + 2).value = (f'=IF(${L(hcol+1)}{r}="","",'
                                      f'INDEX(PolicyTerms[Effective],${L(hcol+1)}{r}))')
        ws.cell(r, hcol + 2).number_format = FMT_DATE
    for c in range(hcol, hcol + 3):
        ws.column_dimensions[L(c)].hidden = True


def build_summary(wb):
    ws = wb.create_sheet("Summary")
    sheet_chrome(ws, "Loss Summary")
    ws["A2"] = '=IF(ClientName="","(enter the client name on the Data Entry sheet)",ClientName)'
    ws["A2"].style = "lsw_subtitle"
    for i, w in enumerate(SUM_WIDTHS, start=1):
        ws.column_dimensions[L(i)].width = w
    filter_bar(ws, first_sheet=True)

    ws.cell(1, 24).value = '=IF(SelStatus="All","<>",SelStatus)'   # X1 = StatusCrit
    ws.column_dimensions["X"].hidden = True
    ws.cell(2, 26).value = "All"                                    # Z2..Z17 = year picker
    for i in range(MAX_TERMS):
        ws.cell(3 + i, 26).value = f'=IF(A{GRID_TOP+i}="","",A{GRID_TOP+i})'
    ws.column_dimensions["Z"].hidden = True

    header_row(ws, GRID_HDR, 1, SUM_HDRS, height=44)
    term_helpers(ws)

    for i in range(MAX_TERMS):
        r = GRID_TOP + i
        u = f"$U{r}"        # matched PolicyTerms row
        v = f"$V{r}"        # effective date
        guard = f'IF({u}="","",'
        crit = ('CurrentYear[Policy Year],' + v + ',CurrentYear[LOC],SelLOC,'
                'CurrentYear[Status Std],StatusCrit')
        f = {
            1:  f'={guard}INDEX(PolicyTerms[Term Label],{u}))',
            2:  f'={guard}INDEX(PolicyTerms[Carrier],{u}))',
            3:  f'={guard}INDEX(PolicyTerms[Retention],{u}))',
            4:  f'={guard}INDEX(PolicyTerms[Premium],{u}))',
            5:  f'={guard}INDEX(PolicyTerms[Exposure],{u}))',
            6:  f'={guard}COUNTIFS({crit}))',
            7:  f'={guard}SUMIFS(CurrentYear[Open],{crit}))',
            8:  f'={guard}SUMIFS(CurrentYear[Closed],{crit}))',
            9:  f'={guard}SUMIFS(CurrentYear[Closed w Pay],{crit}))',
            10: f'={guard}SUMIFS(CurrentYear[Zero Pay Closed],{crit}))',
            11: f'={guard}SUMIFS(CurrentYear[Net Paid],{crit}))',
            12: f'={guard}SUMIFS(CurrentYear[O/S Reserves],{crit}))',
            13: f'={guard}SUMIFS(CurrentYear[Incurred],{crit}))',
            14: f'={guard}IF($F{r}-$J{r}<=0,"",$M{r}/($F{r}-$J{r})))',
            15: f'=IF(OR({u}="",NOT(ISNUMBER($D{r})),$D{r}=0),"",$M{r}/$D{r})',
            16: f'=IF(OR({u}="",NOT(ISNUMBER($E{r})),$E{r}=0),"",$M{r}/$E{r})',
            17: f'={guard}SUMIFS(CurrentYear[Retained Loss],{crit}))',
            18: f'={guard}SUMIFS(CurrentYear[Excess Loss],{crit}))',
        }
        for c in range(1, 19):
            cell = ws.cell(r, c, f[c])
            cell.style = "lsw_cell_l" if c in (1, 2) else "lsw_cell"
            if c in SUM_FMT:
                cell.number_format = SUM_FMT[c]

    # total row
    ws.cell(GRID_TOT, 1, "Total / All years").style = "lsw_total"
    ws.cell(GRID_TOT, 2, "").style = "lsw_total"
    for c in range(3, 19):
        cell = ws.cell(GRID_TOT, c)
        cell.style = "lsw_total"
        if c in SUM_FMT:
            cell.number_format = SUM_FMT[c]
    rng = lambda col: f"{col}{GRID_TOP}:{col}{GRID_BOT}"
    for c in (4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 17, 18):
        ws.cell(GRID_TOT, c).value = f"=SUM({rng(L(c))})"
    ws.cell(GRID_TOT, 3).value = ""
    ws.cell(GRID_TOT, 14).value = (f'=IF($F{GRID_TOT}-$J{GRID_TOT}<=0,"",'
                                   f'$M{GRID_TOT}/($F{GRID_TOT}-$J{GRID_TOT}))')
    ws.cell(GRID_TOT, 15).value = f'=IF($D{GRID_TOT}=0,"",$M{GRID_TOT}/$D{GRID_TOT})'
    ws.cell(GRID_TOT, 16).value = f'=IF($E{GRID_TOT}=0,"",$M{GRID_TOT}/$E{GRID_TOT})'

    # tie-back: does the grid agree with the raw data?
    r = GRID_TOT + 2
    ws.cell(r, 1, "Tie-back to the loss run").style = "lsw_label"
    ws.cell(r, 6).value = ('=SUMIFS(CurrentYear[Incurred],CurrentYear[LOC],SelLOC,'
                           'CurrentYear[Status Std],StatusCrit)')
    ws.cell(r, 6).number_format = FMT_MONEY
    ws.cell(r, 6).style = "lsw_cell"
    ws.cell(r, 6).number_format = FMT_MONEY
    ws.cell(r, 7).value = (f'=IF(ROUND($M{GRID_TOT},2)=ROUND($F{r},2),'
                           f'"Agrees with the raw loss run.",'
                           f'"DIFFERENCE of "&TEXT($F{r}-$M{GRID_TOT},"$#,##0")&'
                           f'" -- claims fall outside the policy terms entered. See Data Checks.")')
    ws.cell(r, 7).style = "lsw_note"
    ws.cell(r, 1).font = Font(bold=True, size=10, color=SLATE)

    ws.freeze_panes = f"A{GRID_TOP}"
    ws.sheet_properties.tabColor = NAVY
    return ws


# =====================================================================
#  sheet: Development
# =====================================================================
DEV_HDRS = ["Policy Period",
            "Incurred - Current", "Incurred - Prior", "Change $", "Change %",
            "Net Paid - Current", "Net Paid - Prior", "Change $",
            "O/S - Current", "O/S - Prior", "Change $",
            "Claims - Current", "Claims - Prior", "Change",
            "Open - Current", "Open - Prior", "Change"]
DEV_WIDTHS = [23, 15, 15, 14, 10, 15, 15, 14, 14, 14, 14, 11, 11, 10, 11, 11, 10]


def build_development(wb):
    ws = wb.create_sheet("Development")
    sheet_chrome(ws, "Year-over-Year Development")
    ws["A2"] = ('Current valuation against the prior valuation, by policy period. '
                'Populated only when a prior loss run has been pasted.')
    ws["A2"].style = "lsw_subtitle"
    for i, w in enumerate(DEV_WIDTHS, start=1):
        ws.column_dimensions[L(i)].width = w
    filter_bar(ws)
    header_row(ws, GRID_HDR, 1, DEV_HDRS, height=44)
    term_helpers(ws)

    cur = ('CurrentYear[Policy Year],$V{r},CurrentYear[LOC],SelLOC,'
           'CurrentYear[Status Std],StatusCrit')
    pri = ('PriorYear[Policy Year],$V{r},PriorYear[LOC],SelLOC,'
           'PriorYear[Status Std],StatusCrit')
    money_cols = [2, 3, 4, 6, 7, 8, 9, 10, 11]
    for i in range(MAX_TERMS):
        r = GRID_TOP + i
        u = f"$U{r}"
        g = f'IF({u}="","",'
        c_, p_ = cur.format(r=r), pri.format(r=r)
        f = {
            1:  f'={g}INDEX(PolicyTerms[Term Label],{u}))',
            2:  f'={g}SUMIFS(CurrentYear[Incurred],{c_}))',
            3:  f'={g}SUMIFS(PriorYear[Incurred],{p_}))',
            4:  f'={g}$B{r}-$C{r})',
            5:  f'=IF(OR({u}="",N($C{r})=0),"",$D{r}/$C{r})',
            6:  f'={g}SUMIFS(CurrentYear[Net Paid],{c_}))',
            7:  f'={g}SUMIFS(PriorYear[Net Paid],{p_}))',
            8:  f'={g}$F{r}-$G{r})',
            9:  f'={g}SUMIFS(CurrentYear[O/S Reserves],{c_}))',
            10: f'={g}SUMIFS(PriorYear[O/S Reserves],{p_}))',
            11: f'={g}$I{r}-$J{r})',
            12: f'={g}COUNTIFS({c_}))',
            13: f'={g}COUNTIFS({p_}))',
            14: f'={g}$L{r}-$M{r})',
            15: f'={g}SUMIFS(CurrentYear[Open],{c_}))',
            16: f'={g}SUMIFS(PriorYear[Open],{p_}))',
            17: f'={g}$O{r}-$P{r})',
        }
        for c in range(1, 18):
            cell = ws.cell(r, c, f[c])
            cell.style = "lsw_cell_l" if c == 1 else "lsw_cell"
            if c in money_cols:
                cell.number_format = FMT_MONEY
            elif c == 5:
                cell.number_format = FMT_PCT
            elif c > 11:
                cell.number_format = FMT_NUM

    ws.cell(GRID_TOT, 1, "Total / All years").style = "lsw_total"
    for c in range(2, 18):
        cell = ws.cell(GRID_TOT, c)
        cell.style = "lsw_total"
        if c == 5:
            cell.value = f'=IF(N($C{GRID_TOT})=0,"",$D{GRID_TOT}/$C{GRID_TOT})'
            cell.number_format = FMT_PCT
        else:
            cell.value = f"=SUM({L(c)}{GRID_TOP}:{L(c)}{GRID_BOT})"
            cell.number_format = FMT_MONEY if c in money_cols else FMT_NUM

    for c in (4, 8, 11, 14, 17):
        rngtxt = f"{L(c)}{GRID_TOP}:{L(c)}{GRID_TOT}"
        ws.conditional_formatting.add(rngtxt, CellIsRule(
            operator="greaterThan", formula=["0"], font=Font(color="9C0006")))
        ws.conditional_formatting.add(rngtxt, CellIsRule(
            operator="lessThan", formula=["0"], font=Font(color="006100")))

    ws.cell(GRID_TOT + 2, 1,
            "Increases are shown in red: an increase in incurred between valuations is adverse "
            "development.").style = "lsw_note"
    ws.freeze_panes = f"A{GRID_TOP}"
    return ws


# =====================================================================
#  claim-detail exhibits
# =====================================================================
DET_HDRS = ["Rank", "Claim ID", "Policy Period", "Date of Loss", "Status", "State",
            "Claimant", "Description", "Net Paid", "O/S Reserves", "Total Incurred",
            "Prior Incurred", "Change $", "Over Retention?"]
DET_SRC = [None, "Claim ID", "Policy Period", "Date of Loss", "Status Std", "State",
           "Claimant", "Description", "Net Paid", "O/S Reserves", "Incurred",
           "Prior Incurred", "Change in Incurred", "Over Retention"]
DET_WIDTHS = [7, 18, 22, 12, 10, 8, 24, 48, 14, 14, 15, 14, 14, 13]
DET_FMT = {4: FMT_DATE, 9: FMT_MONEY, 10: FMT_MONEY, 11: FMT_MONEY,
           12: FMT_MONEY, 13: FMT_MONEY}


def build_detail(wb, sheet_name, title, subtitle, rank_col, tab_color=None):
    ws = wb.create_sheet(sheet_name)
    sheet_chrome(ws, title)
    ws["A2"] = subtitle
    ws["A2"].style = "lsw_subtitle"
    for i, w in enumerate(DET_WIDTHS, start=1):
        ws.column_dimensions[L(i)].width = w
    filter_bar(ws)
    header_row(ws, GRID_HDR, 1, DET_HDRS, height=34)

    hcol = 16  # column P holds the matched row of CurrentYear
    ws.column_dimensions[L(hcol)].hidden = True
    last = GRID_TOP + LIST_N - 1
    for i in range(LIST_N):
        r = GRID_TOP + i
        ws.cell(r, hcol).value = f'=IFERROR(MATCH($A{r},CurrentYear[{rank_col}],0),"")'
        ws.cell(r, 1, i + 1).style = "lsw_cell"
        for c in range(2, 15):
            src = DET_SRC[c - 1]
            cell = ws.cell(r, c)
            if c == 14:
                cell.value = (f'=IF(${L(hcol)}{r}="","",'
                              f'IF(INDEX(CurrentYear[Over Retention],${L(hcol)}{r})=1,"Yes","No"))')
            else:
                cell.value = (f'=IF(${L(hcol)}{r}="","",'
                              f'INDEX(CurrentYear[{src}],${L(hcol)}{r}))')
            cell.style = "lsw_cell" if c in DET_FMT or c == 14 else "lsw_cell_l"
            if c in DET_FMT:
                cell.number_format = DET_FMT[c]
        ws.cell(r, 8).alignment = Alignment(wrap_text=False, vertical="center")

    ws.cell(last + 1, 1, "Shown").style = "lsw_total"
    for c in range(2, 15):
        ws.cell(last + 1, c).style = "lsw_total"
    ws.cell(last + 1, 2).value = f'=COUNTIF($A{GRID_TOP}:$A{last},"<>")-COUNTBLANK($P{GRID_TOP}:$P{last})'
    ws.cell(last + 1, 2).value = f'={LIST_N}-COUNTIF($P{GRID_TOP}:$P{last},"")'
    for c in (9, 10, 11, 12, 13):
        ws.cell(last + 1, c).value = f"=SUM({L(c)}{GRID_TOP}:{L(c)}{last})"
        ws.cell(last + 1, c).number_format = FMT_MONEY

    ws.cell(last + 3, 1,
            f"Top {LIST_N} claims for the current selection. Change the line of coverage, status or "
            f"policy year on the Summary sheet and this list re-ranks itself.").style = "lsw_note"
    ws.conditional_formatting.add(
        f"M{GRID_TOP}:M{last}",
        CellIsRule(operator="greaterThan", formula=["0"], font=Font(color="9C0006")))
    ws.freeze_panes = f"A{GRID_TOP}"
    if tab_color:
        ws.sheet_properties.tabColor = tab_color
    return ws


# =====================================================================
#  sheet: State
# =====================================================================
def build_state(wb):
    ws = wb.create_sheet("State")
    sheet_chrome(ws, "Losses by State")
    ws["A2"] = "Current selection only. States absent from the loss run show zero."
    ws["A2"].style = "lsw_subtitle"
    set_widths(ws, {"A": 10, "B": 12, "C": 16, "D": 13, "E": 16, "F": 8, "G": 3,
                    "H": 10, "I": 4, "J": 8, "K": 12, "L": 16, "M": 13})
    filter_bar(ws)
    header_row(ws, GRID_HDR, 1, ["State", "Claims", "Total Incurred", "% of Incurred",
                                 "Avg per Claim", "Rank"], height=34)

    top = GRID_TOP
    bot = top + len(STATES) - 1
    other = bot + 1
    tot = other + 1
    ws.column_dimensions["H"].hidden = True

    for i, st in enumerate(STATES):
        r = top + i
        ws.cell(r, 1, st).style = "lsw_cell_l"
        ws.cell(r, 2).value = f'=COUNTIFS(CurrentYear[State],$A{r},CurrentYear[In Scope],1)'
        ws.cell(r, 3).value = f'=SUMIFS(CurrentYear[Incurred],CurrentYear[State],$A{r},CurrentYear[In Scope],1)'
        ws.cell(r, 4).value = f'=IF($C${tot}=0,"",$C{r}/$C${tot})'
        ws.cell(r, 5).value = f'=IF($B{r}=0,"",$C{r}/$B{r})'
        ws.cell(r, 8).value = f'=IF($B{r}=0,"",$C{r}-ROW()/1000000)'
        ws.cell(r, 6).value = f'=IF($H{r}="","",RANK($H{r},$H${top}:$H${bot}))'
        for c in (2, 3, 4, 5, 6):
            ws.cell(r, c).style = "lsw_cell"
        ws.cell(r, 2).number_format = FMT_NUM
        ws.cell(r, 3).number_format = FMT_MONEY
        ws.cell(r, 4).number_format = FMT_PCT
        ws.cell(r, 5).number_format = FMT_MONEY
        ws.cell(r, 6).number_format = FMT_NUM

    ws.cell(other, 1, "Other").style = "lsw_cell_l"
    ws.cell(other, 2).value = f'=SUM(CurrentYear[In Scope])-SUM($B${top}:$B${bot})'
    ws.cell(other, 3).value = (f'=SUMIFS(CurrentYear[Incurred],CurrentYear[In Scope],1)'
                               f'-SUM($C${top}:$C${bot})')
    ws.cell(other, 4).value = f'=IF($C${tot}=0,"",$C{other}/$C${tot})'
    ws.cell(other, 5).value = f'=IF($B{other}=0,"",$C{other}/$B{other})'
    for c in (2, 3, 4, 5, 6):
        ws.cell(other, c).style = "lsw_cell"
    ws.cell(other, 2).number_format = FMT_NUM
    ws.cell(other, 3).number_format = FMT_MONEY
    ws.cell(other, 4).number_format = FMT_PCT
    ws.cell(other, 5).number_format = FMT_MONEY

    ws.cell(tot, 1, "Total").style = "lsw_total"
    for c in range(2, 7):
        ws.cell(tot, c).style = "lsw_total"
    ws.cell(tot, 2).value = f"=SUM($B${top}:$B${other})"
    ws.cell(tot, 2).number_format = FMT_NUM
    ws.cell(tot, 3).value = f"=SUM($C${top}:$C${other})"
    ws.cell(tot, 3).number_format = FMT_MONEY
    ws.cell(tot, 5).value = f'=IF($B${tot}=0,"",$C${tot}/$B${tot})'
    ws.cell(tot, 5).number_format = FMT_MONEY

    # top-10 block that feeds the chart
    band(ws, GRID_HDR - 2, 10, 13, "Top 10 states by incurred")
    header_row(ws, GRID_HDR, 10, ["Rank", "State", "Total Incurred", "Claims"], height=34)
    for i in range(10):
        r = top + i
        ws.cell(r, 10, i + 1).style = "lsw_cell"
        ws.cell(r, 11).value = f'=IFERROR(INDEX($A${top}:$A${bot},MATCH($J{r},$F${top}:$F${bot},0)),NA())'
        ws.cell(r, 12).value = f'=IFERROR(INDEX($C${top}:$C${bot},MATCH($J{r},$F${top}:$F${bot},0)),NA())'
        ws.cell(r, 13).value = f'=IFERROR(INDEX($B${top}:$B${bot},MATCH($J{r},$F${top}:$F${bot},0)),NA())'
        ws.cell(r, 11).style = "lsw_cell_l"
        ws.cell(r, 12).style = "lsw_cell"
        ws.cell(r, 12).number_format = FMT_MONEY
        ws.cell(r, 13).style = "lsw_cell"
        ws.cell(r, 13).number_format = FMT_NUM

    chart = BarChart()
    chart.type = "bar"
    chart.title = "Top 10 states by total incurred"
    chart.height, chart.width = 9.5, 15
    data = Reference(ws, min_col=12, min_row=GRID_HDR, max_row=top + 9)
    cats = Reference(ws, min_col=11, min_row=top, max_row=top + 9)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.legend = None
    chart.y_axis.numFmt = '$#,##0'
    ws.add_chart(chart, "J22")

    ws.freeze_panes = f"A{GRID_TOP}"
    return ws


# =====================================================================
#  sheet: Charts
# =====================================================================
CHART_BLOCK_HDR = 62
CB_TOP = CHART_BLOCK_HDR + 1
CB_BOT = CB_TOP + MAX_TERMS - 1


def build_charts(wb):
    ws = wb.create_sheet("Charts")
    sheet_chrome(ws, "Exhibits")
    ws["A2"] = ("Every chart is driven by the Summary and Development sheets, so they redraw as soon "
                "as the loss run is pasted or the selection changes.")
    ws["A2"].style = "lsw_subtitle"
    set_widths(ws, {"A": 22, "B": 14, "C": 14, "D": 12, "E": 14, "F": 15, "G": 15,
                    "H": 14, "I": 14})
    filter_bar(ws)

    band(ws, CHART_BLOCK_HDR - 2, 1, 9, "Chart source data (unused policy terms return #N/A so the "
                                        "charts stay tight)")
    header_row(ws, CHART_BLOCK_HDR, 1,
               ["Policy Period", "Net Paid", "O/S Reserves", "Total Claims",
                "Avg Incurred per Claim", "Incurred - Prior", "Incurred - Current",
                "Retained Loss", "Excess Loss"], height=34)

    src = {1: ("Summary", "A"), 2: ("Summary", "K"), 3: ("Summary", "L"),
           4: ("Summary", "F"), 5: ("Summary", "N"), 6: ("Development", "C"),
           7: ("Summary", "M"), 8: ("Summary", "Q"), 9: ("Summary", "R")}
    for i in range(MAX_TERMS):
        r = CB_TOP + i
        sr = GRID_TOP + i
        for c, (sheet, col) in src.items():
            ws.cell(r, c).value = (f"=IF(Summary!$A${sr}=\"\",NA(),"
                                   f"{quote_sheetname(sheet)}!${col}${sr})")
            ws.cell(r, c).style = "lsw_cell_l" if c == 1 else "lsw_cell"
            if c in (2, 3, 5, 6, 7, 8, 9):
                ws.cell(r, c).number_format = FMT_MONEY
            elif c == 4:
                ws.cell(r, c).number_format = FMT_NUM

    cats = Reference(ws, min_col=1, min_row=CB_TOP, max_row=CB_BOT)

    # 1. paid / outstanding split with claim count on a secondary axis
    bar = BarChart()
    bar.type, bar.grouping, bar.overlap = "col", "stacked", 100
    bar.title = "Paid and outstanding by policy period"
    bar.height, bar.width = 9.5, 16.5
    bar.add_data(Reference(ws, min_col=2, max_col=3, min_row=CHART_BLOCK_HDR, max_row=CB_BOT),
                 titles_from_data=True)
    bar.set_categories(cats)
    bar.y_axis.numFmt = '$#,##0'
    bar.y_axis.title = "Incurred"
    line = LineChart()
    line.add_data(Reference(ws, min_col=4, min_row=CHART_BLOCK_HDR, max_row=CB_BOT),
                  titles_from_data=True)
    line.y_axis.axId = 200
    line.y_axis.title = "Claim count"
    line.y_axis.majorGridlines = None
    bar.y_axis.crosses = "autoZero"
    bar += line
    ws.add_chart(bar, "A4")

    # 2. severity trend
    sev = LineChart()
    sev.title = "Average incurred per claim (excludes zero-pay closed claims)"
    sev.height, sev.width = 9.5, 16.5
    sev.add_data(Reference(ws, min_col=5, min_row=CHART_BLOCK_HDR, max_row=CB_BOT),
                 titles_from_data=True)
    sev.set_categories(cats)
    sev.y_axis.numFmt = '$#,##0'
    sev.legend = None
    ws.add_chart(sev, "K4")

    # 3. development between valuations
    dev = BarChart()
    dev.type, dev.grouping = "col", "clustered"
    dev.title = "Total incurred: prior valuation vs current valuation"
    dev.height, dev.width = 9.5, 16.5
    dev.add_data(Reference(ws, min_col=6, max_col=7, min_row=CHART_BLOCK_HDR, max_row=CB_BOT),
                 titles_from_data=True)
    dev.set_categories(cats)
    dev.y_axis.numFmt = '$#,##0'
    ws.add_chart(dev, "A25")

    # 4. retained vs excess
    ret = BarChart()
    ret.type, ret.grouping, ret.overlap = "col", "stacked", 100
    ret.title = "Retained vs excess loss by policy period"
    ret.height, ret.width = 9.5, 16.5
    ret.add_data(Reference(ws, min_col=8, max_col=9, min_row=CHART_BLOCK_HDR, max_row=CB_BOT),
                 titles_from_data=True)
    ret.set_categories(cats)
    ret.y_axis.numFmt = '$#,##0'
    ws.add_chart(ret, "K25")

    ws.sheet_properties.tabColor = NAVY_MID
    return ws


# =====================================================================
#  sheet: Data Checks
# =====================================================================
CHECKS = [
    ("Claims in the current loss run", "=SUM(CurrentYear[Row Active])", "info",
     "Compare with the row count on the carrier's loss run."),
    ("Claims in the prior loss run", "=SUM(PriorYear[Row Active])", "info",
     "Zero means no development exhibits."),
    ("Total incurred in the current run (all lines)", "=SUM(CurrentYear[Incurred])", "info",
     "Should tie to the control total on the loss run."),
    ("Coverage description could not be mapped to a line",
     '=COUNTIF(CurrentYear[Data Issues],"*Coverage not mapped*")', "error",
     "Add the carrier's wording to the coverage map on the Lists sheet."),
    ("Claims with a missing or non-date date of loss",
     '=COUNTIF(CurrentYear[Data Issues],"*Date of loss missing*")', "error",
     "Usually a text date. Select column C and use Data > Text to Columns > Finish."),
    ("Claims that fall outside every policy term entered",
     '=COUNTIF(CurrentYear[Data Issues],"*No policy term*")', "error",
     "Add the missing policy term on Data Entry, or correct the date of loss. "
     "These claims are excluded from every exhibit until they match a term."),
    ("Claims whose date of loss falls inside more than one policy term",
     '=COUNTIF(CurrentYear[Data Issues],"*more than one policy term*")', "error",
     "Overlapping policy terms on Data Entry. Those claims are excluded from every exhibit "
     "until the overlap is resolved."),
    ("Claims where total incurred does not equal paid + O/S",
     '=COUNTIF(CurrentYear[Data Issues],"*paid + O/S*")', "warn",
     "Common where the carrier reports expense or recoveries separately. Confirm which "
     "basis the client wants before circulating."),
    ("Claims with negative total incurred",
     '=COUNTIF(CurrentYear[Data Issues],"*Negative incurred*")', "warn",
     "Usually a recovery or subrogation credit. Confirm it is intentional."),
    ("Claims with a missing claim ID",
     '=COUNTIF(CurrentYear[Data Issues],"*Claim ID missing*")', "error",
     "Claims without an ID cannot be matched to the prior valuation."),
    ("Claims dated after the valuation date",
     '=COUNTIF(CurrentYear[Data Issues],"*after the valuation date*")', "error",
     "Either the valuation date on Data Entry is wrong or the run contains stale rows."),
    ("Duplicate claim IDs within the current run",
     '=COUNTIF(CurrentYear[Data Issues],"*Duplicate claim ID*")', "error",
     "Duplicates double-count and corrupt the match to the prior valuation. De-duplicate "
     "before circulating."),
    ("Claims with a blank status on the loss run",
     '=SUMPRODUCT((CurrentYear[Row Active]=1)*(TRIM(CurrentYear[Status]&"")="")*1)', "warn",
     "Blank statuses are treated as Open. Confirm with the carrier."),
    ("Prior-valuation claims missing from the current run",
     "=SUM(PriorYear[Dropped From Run])", "warn",
     "Claims should not disappear between valuations. Usually a claim-ID change or a "
     "partial loss run."),
    ("Policy terms with no retention entered",
     '=SUMPRODUCT((PolicyTerms[Effective]<>"")*(NOT(ISNUMBER(PolicyTerms[Retention])))*1)', "warn",
     "The retained / excess split and the retention exhibit are blank for those terms."),
    ("Policy terms with no premium entered",
     '=SUMPRODUCT((PolicyTerms[Effective]<>"")*(NOT(ISNUMBER(PolicyTerms[Premium])))*1)', "warn",
     "Loss ratio cannot be calculated for those terms."),
    ("Policy terms with no exposure entered",
     '=SUMPRODUCT((PolicyTerms[Effective]<>"")*(NOT(ISNUMBER(PolicyTerms[Exposure])))*1)', "warn",
     "Loss rate per exposure unit cannot be calculated for those terms."),
    ("Duplicate policy terms (same line, same effective date)",
     '=SUMPRODUCT((PolicyTerms[Effective]<>"")*(COUNTIF(PolicyTerms[Term Key],'
     'PolicyTerms[Term Key])>1)*1)', "error",
     "Two terms with the same key collide on the exhibits. Remove the duplicate."),
    ("Policy terms entered for the selected line of coverage",
     '=COUNTIFS(PolicyTerms[LOC],SelLOC)', "info",
     f"Only the first {MAX_TERMS} terms per line appear on the exhibits."),
    ("Selected line: incurred on the exhibits vs incurred in the loss run",
     '=SUMIFS(CurrentYear[Incurred],CurrentYear[LOC],SelLOC,CurrentYear[Status Std],StatusCrit)'
     f'-Summary!$M${GRID_TOT}', "error",
     "Anything other than zero means claims for this line do not match a policy term."),
]


def build_checks(wb):
    ws = wb.create_sheet("Data Checks")
    sheet_chrome(ws, "Data Checks")
    ws["A2"] = ("Run through this sheet before circulating anything. Nothing here is cosmetic -- "
                "each line is a way the summary can be quietly wrong.")
    ws["A2"].style = "lsw_subtitle"
    set_widths(ws, {"A": 5, "B": 58, "C": 16, "D": 12, "E": 78})
    header_row(ws, 4, 1, ["#", "Check", "Result", "Status", "If it is not clean"], height=30)

    money_rows = {3, 20}
    for i, (label, formula, kind, advice) in enumerate(CHECKS):
        r = 5 + i
        ws.cell(r, 1, i + 1).style = "lsw_cell"
        ws.cell(r, 2, label).style = "lsw_cell_l"
        c = ws.cell(r, 3, formula)
        c.style = "lsw_cell"
        c.number_format = FMT_MONEY if (i + 1) in money_rows else FMT_NUM
        v = ws.cell(r, 4)
        v.style = "lsw_cell"
        if kind == "info":
            v.value = '="--"'
        elif kind == "error":
            v.value = f'=IF(ROUND($C{r},2)=0,"OK","FIX")'
        else:
            v.value = f'=IF(ROUND($C{r},2)=0,"OK","REVIEW")'
        a = ws.cell(r, 5, advice)
        a.style = "lsw_cell_l"
        a.alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 30

    last = 4 + len(CHECKS)
    rng = f"D5:D{last}"
    ws.conditional_formatting.add(rng, CellIsRule(
        operator="equal", formula=['"OK"'],
        fill=PatternFill("solid", fgColor=GOOD), font=Font(color="006100", bold=True)))
    ws.conditional_formatting.add(rng, CellIsRule(
        operator="equal", formula=['"FIX"'],
        fill=PatternFill("solid", fgColor=BAD), font=Font(color="9C0006", bold=True)))
    ws.conditional_formatting.add(rng, CellIsRule(
        operator="equal", formula=['"REVIEW"'],
        fill=PatternFill("solid", fgColor=WARN), font=Font(color="9C6500", bold=True)))

    ws.cell(last + 2, 2,
            "Every claim that fails a check is also flagged in the 'Data Issues' column at the far "
            "right of the Loss Input sheet, so you can filter that column to see the individual "
            "claims.").style = "lsw_note"
    ws.freeze_panes = "A5"
    return ws


# =====================================================================
#  sheet: Read Me
# =====================================================================
README = [
    ("h", "Loss Summary Workbook 2.0"),
    ("s", "One file. No macros, no Power BI, no external data source, nothing to refresh."),
    ("b", "How to use it"),
    ("n", "1.  Data Entry - fill in the client name, the current and prior valuation dates and the "
          "large loss threshold, then enter one row per policy term in the schedule (line of "
          "coverage, effective date, carrier, retention, premium, exposure)."),
    ("n", "2.  Loss Input - paste the current-valuation loss run into columns A to J starting at A2. "
          "Paste as values."),
    ("n", "3.  Prior Year Losses - paste the prior-valuation loss run the same way. Skip this sheet "
          "if you only have one valuation; the development exhibits will simply stay empty."),
    ("n", "4.  Data Checks - work through it. It tells you which claims did not map to a line of "
          "coverage, which fall outside every policy term, and which do not reconcile."),
    ("n", "5.  Summary - choose the line of coverage, the claim status and (for the claim lists) the "
          "policy year at the top. Every other sheet follows that selection."),
    ("b", "What is on each sheet"),
    ("n", "Summary               Claim counts, paid, outstanding, incurred, severity, loss ratio and "
          "loss rate by policy period, plus the retained / excess split."),
    ("n", "Development           Current valuation against the prior valuation for incurred, paid, "
          "outstanding, claim counts and open counts."),
    ("n", "Large Losses          The largest claims for the current selection."),
    ("n", "New Claims            Claims that appear in the current run but not in the prior run."),
    ("n", "Adverse Development   Claims whose incurred moved the most since the prior valuation."),
    ("n", "Over Retention        Claims that have pierced the retention for their policy term."),
    ("n", "State                 Claim counts and incurred by state, plus a top-10 chart."),
    ("n", "Charts                The four trend exhibits: paid vs outstanding, severity, "
          "development and retained vs excess."),
    ("n", "Data Checks           Nineteen integrity checks that run against the pasted data."),
    ("n", "Lists                 The coverage and status lookup tables. Extend these instead of "
          "editing formulas."),
    ("b", "Rules that keep it working"),
    ("n", "-  Yellow cells are inputs. Everything else is calculated - do not type over it."),
    ("n", "-  On the two loss-run sheets, columns A to J are yours and everything from column K "
          "onwards is calculated. Paste only into A:J."),
    ("n", "-  Paste as values. Pasting with formatting drags carrier styles and stray objects into "
          "the file."),
    ("n", "-  Add new carrier wording for coverages and statuses on the Lists sheet. Nothing is "
          "silently dropped: anything unmapped is counted on Data Checks."),
    ("n", "-  A claim only reaches the exhibits if its date of loss falls inside a policy term you "
          "entered on Data Entry. The tie-back line under the Summary total tells you if any "
          "incurred has fallen out."),
    ("b", "Definitions used on the exhibits"),
    ("n", "Total Incurred        Uses the carrier's total incurred where supplied; otherwise "
          "net paid + outstanding reserves."),
    ("n", "Closed w/ Pay         Status is closed and net paid is greater than zero."),
    ("n", "Zero-Pay Closed       Status is closed and net paid is zero or less."),
    ("n", "Avg Incurred / Claim  Total incurred divided by claim count excluding zero-pay closed "
          "claims."),
    ("n", "Loss Ratio            Total incurred divided by premium for that policy term."),
    ("n", "Retained / Excess     Incurred capped at the retention, and the amount above it, claim "
          "by claim - not the year total against the retention."),
    ("n", "New Claim             Claim ID + line of coverage not present in the prior run."),
    ("b", "Capacity"),
    ("n", "Comfortable to about 5,000 claims per loss-run sheet and 15 policy terms per line of "
          "coverage on the exhibits. Beyond that, switch calculation to manual while you paste "
          "(Formulas > Calculation Options > Manual, then F9)."),
]


def build_readme(wb):
    ws = wb.create_sheet("Read Me")
    ws.sheet_view.showGridLines = False
    set_widths(ws, {"A": 3, "B": 120})
    r = 2
    for kind, text in README:
        c = ws.cell(r, 2, text)
        if kind == "h":
            c.style = "lsw_title"
            ws.row_dimensions[r].height = 28
        elif kind == "s":
            c.style = "lsw_subtitle"
            r += 1
        elif kind == "b":
            r += 1
            band(ws, r, 2, 2, text)
        else:
            c.style = "lsw_note"
            c.font = Font(name="Calibri", size=10, color="000000")
            c.alignment = Alignment(wrap_text=True, vertical="top")
            ws.row_dimensions[r].height = 15 * (1 + len(text) // 110)
        r += 1
    ws.sheet_properties.tabColor = NAVY
    return ws


# =====================================================================
#  assembly
# =====================================================================
def main():
    wb = Workbook()
    wb.remove(wb.active)
    register_styles(wb)

    build_readme(wb)
    build_data_entry(wb)
    build_loss_sheet(wb, "Loss Input", "CurrentYear", CUR_DERIVED, CUR_BLURB)
    build_loss_sheet(wb, "Prior Year Losses", "PriorYear", PRI_DERIVED, PRI_BLURB)
    summary = build_summary(wb)
    build_development(wb)
    build_detail(wb, "Large Losses", "Large Losses",
                 "The largest claims for the current selection, ranked by total incurred.",
                 "Rank Incurred")
    build_detail(wb, "New Claims", "New Claims",
                 "Claims in the current loss run that were not in the prior loss run.",
                 "Rank New")
    build_detail(wb, "Adverse Development", "Adverse Development",
                 "Claims whose incurred moved the most since the prior valuation, worst first.",
                 "Rank Change")
    build_detail(wb, "Over Retention", "Claims Over Retention",
                 "Claims whose incurred has pierced the retention for their policy term.",
                 "Rank Excess")
    build_state(wb)
    build_charts(wb)
    build_checks(wb)
    build_lists(wb)

    names = {
        "ClientName":         "'Data Entry'!$B$5",
        "PreparedBy":         "'Data Entry'!$B$6",
        "ValDate":            "'Data Entry'!$B$7",
        "PriorValDate":       "'Data Entry'!$B$8",
        "LargeLossThreshold": "'Data Entry'!$B$9",
        "HasPrior":           "'Data Entry'!$B$11",
        "LOCCodes":           f"Lists!$A$6:$A${5 + LIST_ROWS}",
        "LOCMap":             f"Lists!$D$6:$E${5 + MAP_ROWS}",
        "StatusMap":          f"Lists!$G$6:$H${5 + STATUS_ROWS}",
        "StatusOptions":      "Lists!$J$6:$J$8",
        "StateList":          f"Lists!$L$6:$L${5 + len(STATES)}",
        "SelLOC":             "Summary!$B$5",
        "SelStatus":          "Summary!$E$5",
        "SelYear":            "Summary!$H$5",
        "StatusCrit":         "Summary!$X$1",
        "YearOptions":        f"Summary!$Z$2:$Z${1 + MAX_TERMS + 1}",
    }
    for n, ref in names.items():
        wb.defined_names[n] = DefinedName(name=n, attr_text=ref)

    for cell, source, title, msg in [
        ("B5", "LOCCodes", "Unknown line of coverage",
         "Pick a code from the list, or add it on the Lists sheet."),
        ("E5", "StatusOptions", "Unknown status filter", "Pick All, Open or Closed."),
        ("H5", "YearOptions", "Unknown policy year",
         "Pick All or one of the policy periods for the selected line."),
    ]:
        dv = DataValidation(type="list", formula1=source, allow_blank=False,
                            showDropDown=False, errorTitle=title, error=msg)
        summary.add_data_validation(dv)
        dv.add(cell)

    wb.properties.title = "Loss Summary Workbook 2.0"
    wb.properties.creator = "Loss Summary Workbook build script"
    wb.calculation.fullCalcOnLoad = True

    wb.save(OUT)
    print("wrote", OUT)


if __name__ == "__main__":
    main()
