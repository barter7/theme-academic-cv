#!/usr/bin/env python3
"""
Build "Loss Summary Workbook 2.0.xlsx".

A macro-free, single-file replacement for the loss-run summarizer.  v2 folds in
everything the 2025 .xlsm added on top of the original template + Power BI pair:
the exact lookup tables, claim-level roll-up of multi-row claims, loss
stratification layers, annualization, exposure-adjusted projections, and the
LDF table (which the 2025 file carried but never actually wired up).

Everything is native Excel formulas and charts -- no macros, no Power Query,
no pivot caches, nothing to refresh.

Run:  python3 build/build_workbook.py
"""
import json
import os
import re
import sys
from datetime import date

from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo, TableColumn, TableFormula
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter, quote_sheetname

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import (register_styles, set_widths, band, header_row, sheet_chrome,
                    FMT_MONEY, FMT_NUM, FMT_DATE, FMT_PCT, FMT_RATIO,
                    NAVY, NAVY_MID, SLATE, GREY_BG, CALC_BG, WHITE,
                    GOOD, WARN, BAD, BORDER_ALL)

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(os.path.dirname(HERE), "Loss Summary Workbook 2.0.xlsx")
D2025 = json.load(open(os.path.join(HERE, "data_2025.json")))

MAX_TERMS = 15          # policy terms shown per line of coverage on the exhibits
POLICY_ROWS = 40        # capacity of the policy-term schedule
SETTINGS_ROWS = 12      # capacity of the per-LOC settings table
LIST_ROWS = 30
MAP_ROWS = 80
STATUS_ROWS = 50
STATE_ROWS = 60
LIST_N = 30             # rows in each claim-detail exhibit
LDF_CAP = 360           # months covered by the LDF table


def L(i):
    return get_column_letter(i)


# =====================================================================
#  columns of the two loss-run tables
# =====================================================================
# Raw paste zone A:L -- matches the 2025 Upload sheet layout exactly, so data
# copied out of existing workbooks (including Filter 1/2 tags) lands correctly.
RAW_COLS = [
    ("Claim ID",         18, FMT_DATE and "General"),
    ("Line of Coverage", 22, "General"),
    ("Date of Loss",     13, FMT_DATE),
    ("Status",           14, "General"),
    ("State",            12, "General"),
    ("Claimant",         22, "General"),
    ("Description",      40, "General"),
    ("Net Paid",         14, FMT_MONEY),
    ("O/S Reserves",     14, FMT_MONEY),
    ("Total Incurred",   15, FMT_MONEY),
    ("Filter 1",         10, "General"),
    ("Filter 2",         10, "General"),
]
RAW_N = len(RAW_COLS)

F_ROW_ACTIVE = 'IF(AND([@[Claim ID]]="",[@[Date of Loss]]=""),0,1)'
F_LOC = ('IF([@[Row Active]]=0,"",IFERROR(VLOOKUP(TRIM(UPPER([@[Line of Coverage]]&"")),'
         'LOCMap,2,FALSE),"UNMAPPED"))')
F_TERM_MATCHES = ('IF(OR([@[Row Active]]=0,[@LOC]="",[@LOC]="UNMAPPED",'
                  'NOT(ISNUMBER([@[Date of Loss]]))),0,'
                  'SUMPRODUCT((PolicyTerms[LOC]=[@LOC])*(PolicyTerms[Effective]<=[@[Date of Loss]])'
                  '*(PolicyTerms[Expiration]>[@[Date of Loss]])))')
F_TERM_ROW = ('IF([@[Term Matches]]<>1,"",'
              'SUMPRODUCT((PolicyTerms[LOC]=[@LOC])*(PolicyTerms[Effective]<=[@[Date of Loss]])'
              '*(PolicyTerms[Expiration]>[@[Date of Loss]])*ROW(PolicyTerms[LOC]))'
              '-ROW(INDEX(PolicyTerms[LOC],1))+1)')
F_POLICY_YEAR = 'IF([@[Term Row]]="","",INDEX(PolicyTerms[Effective],[@[Term Row]]))'
F_POLICY_PERIOD = ('IF([@[Row Active]]=0,"",IF([@[Term Row]]="","Unmatched",'
                   'INDEX(PolicyTerms[Term Label],[@[Term Row]])))')
# status: explicit lookup first; unknown wording falls back on the reserve
# position (positive O/S -> Open), the convention the 2025 query used.
F_STATUS = ('IF([@[Row Active]]=0,"",IFERROR(VLOOKUP(TRIM(UPPER([@Status]&"")),StatusMap,2,FALSE),'
            'IF(N([@[O/S Reserves]])>0,"Open","Closed")))')
F_INCURRED = ('IF([@[Row Active]]=0,0,IF([@[Total Incurred]]="",'
              'N([@[Net Paid]])+N([@[O/S Reserves]]),N([@[Total Incurred]])))')
F_KEY = 'IF([@[Row Active]]=0,"",TRIM([@[Claim ID]]&"")&"|"&[@LOC])'
F_FIRST = ('IF([@[Claim Key]]="",0,IF(MATCH([@[Claim Key]],[Claim Key],0)'
           '=ROW()-ROW(INDEX([Claim Key],1))+1,1,0))')


def qualify(formula, table):
    """Rewrite structured-reference shorthand into the canonical stored form
    Excel writes to disk: [@Col] / [@[Col]] -> Table[[#This Row],[Col]] and a
    bare in-table [Col] -> Table[Col].  Excel's file parser repairs (removes)
    formulas stored with the shorthand, so never ship it."""
    s = formula
    s = re.sub(r"\[@\[([^\]]+)\]\]", lambda m: "\x00" + m.group(1) + "\x01", s)
    s = re.sub(r"\[@([^\[\]]+)\]", lambda m: "\x00" + m.group(1) + "\x01", s)
    s = re.sub(r"(?<![\w\]])\[([A-Za-z][^\[\]]*)\]", lambda m: f"{table}[{m.group(1)}]", s)
    s = s.replace("\x00", table + "[[#This Row],[").replace("\x01", "]]")
    return s


def cur_derived():
    cols = [
        ("Row Active", 9, F_ROW_ACTIVE, FMT_NUM),
        ("LOC", 9, F_LOC, "General"),
        ("State Code", 9,
         'IF([@[Row Active]]=0,"",IFERROR(IF(LEN(TRIM([@State]&""))=2,UPPER(TRIM([@State]&"")),'
         'VLOOKUP(TRIM(UPPER([@State]&"")),StateMap,2,FALSE)),"OTH"))',
         "General"),
        ("Term Matches", 11, F_TERM_MATCHES, FMT_NUM),
        ("Term Row", 10, F_TERM_ROW, FMT_NUM),
        ("Policy Year", 12, F_POLICY_YEAR, FMT_DATE),
        ("Policy Period", 22, F_POLICY_PERIOD, "General"),
        ("Status Std", 11, F_STATUS, "General"),
        ("Incurred", 14, F_INCURRED, FMT_MONEY),
        ("Recon Diff", 12,
         'IF(OR([@[Row Active]]=0,[@[Total Incurred]]=""),0,'
         'N([@[Total Incurred]])-(N([@[Net Paid]])+N([@[O/S Reserves]])))', FMT_MONEY),
        ("Open", 8, 'IF([@[Status Std]]="Open",1,0)', FMT_NUM),
        ("Claim Key", 20, F_KEY, "General"),
        # ---- claim-level roll-up: carriers often split one claim across rows
        # (medical / indemnity / expense).  Money is summed per claim; the
        # first row of each claim carries the claim-level flags and counts.
        ("First Row", 9, F_FIRST, FMT_NUM),
        ("Claim Rows", 10,
         'IF([@[Claim Key]]="","",COUNTIFS([Claim Key],[@[Claim Key]]))', FMT_NUM),
        ("Claim Paid", 13,
         'IF([@[Claim Key]]="",0,SUMIFS([Net Paid],[Claim Key],[@[Claim Key]]))', FMT_MONEY),
        ("Claim OS", 13,
         'IF([@[Claim Key]]="",0,SUMIFS([O/S Reserves],[Claim Key],[@[Claim Key]]))', FMT_MONEY),
        ("Claim Incurred", 14,
         'IF([@[Claim Key]]="",0,SUMIFS([Incurred],[Claim Key],[@[Claim Key]]))', FMT_MONEY),
        ("Claim Open", 10,
         'IF([@[Claim Key]]="",0,IF(SUMIFS([Open],[Claim Key],[@[Claim Key]])>0,1,0))', FMT_NUM),
        ("Claim Status", 11,
         'IF([@[Row Active]]=0,"",IF([@[Claim Open]]=1,"Open","Closed"))', "General"),
        ("Cnt Open", 8, '[@[First Row]]*[@[Claim Open]]', FMT_NUM),
        ("Cnt Closed", 9, '[@[First Row]]*(1-[@[Claim Open]])', FMT_NUM),
        ("Cnt Closed w Pay", 12,
         '[@[First Row]]*(1-[@[Claim Open]])*IF([@[Claim Paid]]>0,1,0)', FMT_NUM),
        ("Cnt Zero Pay Closed", 13,
         '[@[First Row]]*(1-[@[Claim Open]])*IF([@[Claim Paid]]<=0,1,0)', FMT_NUM),
        ("Retention", 13, 'IF([@[Term Row]]="","",INDEX(PolicyTerms[Retention],[@[Term Row]]))',
         FMT_MONEY),
        ("Retained Loss", 14,
         'IF([@[First Row]]=0,0,IF(ISNUMBER([@Retention]),MIN([@[Claim Incurred]],[@Retention]),'
         '[@[Claim Incurred]]))', FMT_MONEY),
        ("Excess Loss", 13,
         'IF([@[First Row]]=0,0,IF(ISNUMBER([@Retention]),'
         'MAX(0,[@[Claim Incurred]]-[@Retention]),0))', FMT_MONEY),
        ("Over Retention", 13,
         'IF(AND([@[First Row]]=1,ISNUMBER([@Retention]),[@[Claim Incurred]]>[@Retention]),1,0)',
         FMT_NUM),
        ("Large Loss", 11,
         'IF(AND([@[First Row]]=1,ISNUMBER(LargeLossThreshold),'
         '[@[Claim Incurred]]>=LargeLossThreshold),1,0)', FMT_NUM),
        # ---- loss stratification: cumulative band tops per LOC from the
        # settings table; a LOC with no bands puts the whole claim in Layer 1.
        ("Cfg Row", 8, 'IFERROR(MATCH([@LOC],LOCSettings[LOC],0),"")', FMT_NUM),
        ("Top 1", 11,
         'IF([@[First Row]]=0,0,IF([@[Cfg Row]]="",1E+15,'
         'IF(N(INDEX(LOCSettings[Band 1],[@[Cfg Row]]))>0,'
         'N(INDEX(LOCSettings[Band 1],[@[Cfg Row]])),1E+15)))', FMT_NUM),
    ]
    for k in range(2, 8):
        cols.append((f"Top {k}", 11,
                     f'IF([@[First Row]]=0,0,IF([@[Cfg Row]]="",[@[Top {k-1}]],'
                     f'IF(N(INDEX(LOCSettings[Band {k}],[@[Cfg Row]]))>[@[Top {k-1}]],'
                     f'N(INDEX(LOCSettings[Band {k}],[@[Cfg Row]])),[@[Top {k-1}]])))', FMT_NUM))
    cols.append(("Layer 1", 12,
                 'IF([@[First Row]]=0,0,MIN([@[Claim Incurred]],[@[Top 1]]))', FMT_MONEY))
    for k in range(2, 8):
        cols.append((f"Layer {k}", 12,
                     f'IF([@[First Row]]=0,0,MIN([@[Claim Incurred]],[@[Top {k}]])'
                     f'-MIN([@[Claim Incurred]],[@[Top {k-1}]]))', FMT_MONEY))
    cols.append(("Layer 8", 12,
                 'IF([@[First Row]]=0,0,[@[Claim Incurred]]'
                 '-MIN([@[Claim Incurred]],[@[Top 7]]))', FMT_MONEY))
    cols += [
        ("In Prior", 9,
         'IF([@[Claim Key]]="",0,COUNTIFS(PriorYear[Claim Key],[@[Claim Key]]))', FMT_NUM),
        ("Prior Incurred", 14,
         'IF([@[Claim Key]]="",0,SUMIFS(PriorYear[Incurred],PriorYear[Claim Key],[@[Claim Key]]))',
         FMT_MONEY),
        ("New Claim", 10,
         'IF(AND([@[First Row]]=1,HasPrior=1,[@[In Prior]]=0),1,0)', FMT_NUM),
        ("Change in Incurred", 15,
         'IF(OR([@[First Row]]=0,HasPrior=0),0,[@[Claim Incurred]]-[@[Prior Incurred]])',
         FMT_MONEY),
        ("Data Issues", 34,
         'IF([@[Row Active]]=0,"",TRIM('
         'IF([@LOC]="UNMAPPED","Coverage not mapped. ","")'
         '&IF(NOT(ISNUMBER([@[Date of Loss]])),"Date of loss missing or text. ","")'
         '&IF(AND(ISNUMBER([@[Date of Loss]]),[@LOC]<>"UNMAPPED",[@[Term Matches]]=0),'
         '"No policy term covers this date of loss. ","")'
         '&IF([@[Term Matches]]>1,"Date of loss falls inside more than one policy term. ","")'
         '&IF(ABS([@[Recon Diff]])>1,"Total incurred <> paid + O/S. ","")'
         '&IF([@Incurred]<0,"Negative incurred. ","")'
         '&IF([@[Claim ID]]="","Claim ID missing. ","")'
         '&IF(AND(ISNUMBER([@[Date of Loss]]),ISNUMBER(ValDate),[@[Date of Loss]]>ValDate),'
         '"Date of loss is after the valuation date. ","")'
         '&IF([@[State Code]]="OTH","State not recognized. ","")))',
         "General"),
        ("In Scope", 9,
         'IF(AND([@[Row Active]]=1,[@LOC]=SelLOC,OR(SelStatus="All",[@[Claim Status]]=SelStatus),'
         'OR(SelYear="All",[@[Policy Period]]=SelYear)),1,0)', FMT_NUM),
        ("Sort Incurred", 12,
         'IF(OR([@[In Scope]]=0,[@[First Row]]=0),"",[@[Claim Incurred]]-ROW()/1000000)', FMT_NUM),
        ("Sort New", 12,
         'IF(OR([@[In Scope]]=0,[@[First Row]]=0,[@[New Claim]]=0),"",'
         '[@[Claim Incurred]]-ROW()/1000000)', FMT_NUM),
        ("Sort Change", 12,
         'IF(OR([@[In Scope]]=0,[@[First Row]]=0,HasPrior=0),"",'
         '[@[Change in Incurred]]-ROW()/1000000)', FMT_NUM),
        ("Sort Excess", 12,
         'IF(OR([@[In Scope]]=0,[@[First Row]]=0,[@[Over Retention]]=0),"",'
         '[@[Claim Incurred]]-ROW()/1000000)', FMT_NUM),
        ("Rank Incurred", 11,
         'IF([@[Sort Incurred]]="","",RANK([@[Sort Incurred]],CurrentYear[Sort Incurred]))', FMT_NUM),
        ("Rank New", 10,
         'IF([@[Sort New]]="","",RANK([@[Sort New]],CurrentYear[Sort New]))', FMT_NUM),
        ("Rank Change", 11,
         'IF([@[Sort Change]]="","",RANK([@[Sort Change]],CurrentYear[Sort Change]))', FMT_NUM),
        ("Rank Excess", 11,
         'IF([@[Sort Excess]]="","",RANK([@[Sort Excess]],CurrentYear[Sort Excess]))', FMT_NUM),
    ]
    return cols


def pri_derived():
    return [
        ("Row Active", 9, F_ROW_ACTIVE, FMT_NUM),
        ("LOC", 9, F_LOC, "General"),
        ("Term Matches", 11, F_TERM_MATCHES, FMT_NUM),
        ("Term Row", 10, F_TERM_ROW, FMT_NUM),
        ("Policy Year", 12, F_POLICY_YEAR, FMT_DATE),
        ("Policy Period", 22, F_POLICY_PERIOD, "General"),
        ("Status Std", 11, F_STATUS, "General"),
        ("Incurred", 14, F_INCURRED, FMT_MONEY),
        ("Open", 8, 'IF([@[Status Std]]="Open",1,0)', FMT_NUM),
        ("Claim Key", 20, F_KEY, "General"),
        ("First Row", 9, F_FIRST, FMT_NUM),
        ("Claim Open", 10,
         'IF([@[Claim Key]]="",0,IF(SUMIFS([Open],[Claim Key],[@[Claim Key]])>0,1,0))', FMT_NUM),
        ("Claim Status", 11,
         'IF([@[Row Active]]=0,"",IF([@[Claim Open]]=1,"Open","Closed"))', "General"),
        ("Cnt Open", 8, '[@[First Row]]*[@[Claim Open]]', FMT_NUM),
        ("Cnt Closed", 9, '[@[First Row]]*(1-[@[Claim Open]])', FMT_NUM),
        ("In Current", 10,
         'IF([@[Claim Key]]="",0,COUNTIFS(CurrentYear[Claim Key],[@[Claim Key]]))', FMT_NUM),
        ("Dropped From Run", 13,
         'IF(AND([@[First Row]]=1,[@[In Current]]=0),1,0)', FMT_NUM),
    ]


# =====================================================================
#  reference lists -- seeded with the 2025 workbook's lookup tables, merged
#  with the broader defaults from v2.0
# =====================================================================
LOC_CODES = [
    ("WC",    "Workers Compensation"),
    ("XS WC", "Excess Workers Compensation"),
    ("GL",    "General Liability"),
    ("AL",    "Automobile Liability"),
    ("APD",   "Automobile Physical Damage"),
    ("PROP",  "Property"),
    ("IM",    "Inland Marine"),
    ("PKG",   "Package"),
    ("BOP",   "Business Owners"),
    ("UMB",   "Umbrella / Excess"),
    ("EPL",   "Employment Practices Liability"),
    ("PROF",  "Professional Liability"),
    ("CYBER", "Cyber Liability"),
    ("CRIME", "Crime / Fidelity"),
]

_EXTRA_LOC_MAP = [
    ("PROP", "PROP"), ("UMBRELLA", "UMB"), ("EXCESS", "UMB"), ("UMB", "UMB"),
    ("EPL", "EPL"), ("EPLI", "EPL"), ("EMPLOYMENT PRACTICES LIABILITY", "EPL"),
    ("PROFESSIONAL LIABILITY", "PROF"), ("E&O", "PROF"), ("ERRORS & OMISSIONS", "PROF"),
    ("CYBER", "CYBER"), ("CYBER LIABILITY", "CYBER"),
    ("CRIME", "CRIME"), ("FIDELITY", "CRIME"),
    ("COLLISION", "APD"), ("COMPREHENSIVE", "APD"),
    ("PREMISES LIABILITY", "GL"), ("CGL", "GL"),
]
_seen = set()
LOC_MAP = []
for raw, code in [(str(a).upper(), b) for a, b in D2025["lob_map"]] + _EXTRA_LOC_MAP:
    if raw not in _seen:
        _seen.add(raw)
        LOC_MAP.append((raw, code))

_EXTRA_STATUS = [
    ("PENDING", "Open"), ("ACTIVE", "Open"), ("LITIGATION", "Open"),
    ("IN SUIT", "Open"), ("SUBROGATION", "Open"), ("SUBRO", "Open"),
    ("CLOSED - PAID", "Closed"), ("CLOSED WITH PAYMENT", "Closed"),
    ("CLOSED W/PAY", "Closed"), ("CLOSED NO PAY", "Closed"),
    ("DENIED", "Closed"), ("DISMISSED", "Closed"), ("SETTLED", "Closed"),
    ("FINAL", "Closed"), ("INCIDENT ONLY", "Closed"),
]
_seen = set()
STATUS_MAP = []
for raw, std in [(str(a).upper(), b) for a, b in D2025["status_map"]] + _EXTRA_STATUS:
    if raw not in _seen:
        _seen.add(raw)
        STATUS_MAP.append((raw, std))

STATE_MAP = [(str(a).upper(), b) for a, b in D2025["state_map"]]

STATES = ["AL","AK","AZ","AR","CA","CO","CT","DE","DC","FL","GA","HI","ID","IL",
          "IN","IA","KS","KY","LA","ME","MD","MA","MI","MN","MS","MO","MT","NE",
          "NV","NH","NJ","NM","NY","NC","ND","OH","OK","OR","PA","RI","SC","SD",
          "TN","TX","UT","VT","VA","WA","WV","WI","WY"]

LDF_ROWS = [tuple(r) for r in D2025["ldf"]]     # (LOC, months, paid ldf, incurred ldf)


# =====================================================================
#  sheet: Lists
# =====================================================================
def build_lists(wb):
    ws = wb.create_sheet("Lists")
    sheet_chrome(ws, "Reference Lists",
                 "Everything the workbook uses to normalise a loss run. Add rows here rather than "
                 "editing formulas -- new carrier spellings, lines of coverage, statuses and state "
                 "names are all handled from this sheet. Seeded with the lookup tables from the "
                 "2025 workbook.")
    set_widths(ws, {"A": 12, "B": 34, "C": 3, "D": 38, "E": 12, "F": 3,
                    "G": 28, "H": 14, "I": 3, "J": 22, "K": 10, "L": 3,
                    "M": 14, "N": 3, "O": 10})

    band(ws, 4, 1, 2, "Lines of coverage")
    header_row(ws, 5, 1, ["LOC Code", "Description"], height=18)
    for i in range(LIST_ROWS):
        code, desc = LOC_CODES[i] if i < len(LOC_CODES) else ("", "")
        ws.cell(6 + i, 1, code or None).style = "lsw_cell_l"
        ws.cell(6 + i, 2, desc or None).style = "lsw_cell_l"

    band(ws, 4, 4, 5, "Coverage text on the loss run  ->  LOC code")
    header_row(ws, 5, 4, ["Loss run text (UPPER CASE)", "LOC Code"], height=18)
    for i in range(MAP_ROWS):
        raw, code = LOC_MAP[i] if i < len(LOC_MAP) else ("", "")
        ws.cell(6 + i, 4, raw or None).style = "lsw_cell_l"
        ws.cell(6 + i, 5, code or None).style = "lsw_cell_l"

    band(ws, 4, 7, 8, "Claim status  ->  Open / Closed")
    header_row(ws, 5, 7, ["Loss run status (UPPER CASE)", "Standard"], height=18)
    for i in range(STATUS_ROWS):
        raw, std = STATUS_MAP[i] if i < len(STATUS_MAP) else ("", "")
        ws.cell(6 + i, 7, raw or None).style = "lsw_cell_l"
        ws.cell(6 + i, 8, std or None).style = "lsw_cell_l"

    band(ws, 4, 10, 11, "State name  ->  code")
    header_row(ws, 5, 10, ["State name (UPPER CASE)", "Code"], height=18)
    for i in range(STATE_ROWS):
        raw, code = STATE_MAP[i] if i < len(STATE_MAP) else ("", "")
        ws.cell(6 + i, 10, raw or None).style = "lsw_cell_l"
        ws.cell(6 + i, 11, code or None).style = "lsw_cell_l"

    band(ws, 4, 13, 13, "Status filter")
    header_row(ws, 5, 13, ["Option"], height=18)
    for i, opt in enumerate(["All", "Open", "Closed"]):
        ws.cell(6 + i, 13, opt).style = "lsw_cell_l"

    band(ws, 4, 15, 15, "States")
    header_row(ws, 5, 15, ["Code"], height=18)
    for i, st in enumerate(STATES):
        ws.cell(6 + i, 15, st).style = "lsw_cell_l"

    ws.cell(3, 1, "Anything not found in these lists is reported on the Data Checks sheet -- it is "
                  "never silently dropped. A status the lists do not recognise falls back on the "
                  "reserve position: positive O/S reserves means Open, otherwise Closed.").style = "lsw_note"
    return ws


# =====================================================================
#  sheet: LDF  (loss development factors -- carried over from the 2025 file,
#  where the table existed but nothing referenced it; here it drives the
#  Projection sheet)
# =====================================================================
def build_ldf(wb):
    ws = wb.create_sheet("LDF")
    sheet_chrome(ws, "Loss Development Factors",
                 "Cumulative development factors to ultimate, by line of coverage and age of the "
                 "policy period in months. Applied on the Projection sheet. Replace or extend with "
                 "your own factor selections -- one row per LOC per month of age.")
    set_widths(ws, {"A": 10, "B": 10, "C": 12, "D": 13})
    header_row(ws, 5, 1, ["LOC", "Months", "Paid LDF", "Incurred LDF"], height=28)
    thin_font = Font(name="Calibri", size=10)
    for i, (loc, months, paid, inc) in enumerate(LDF_ROWS):
        r = 6 + i
        ws.cell(r, 1, loc).font = thin_font
        ws.cell(r, 2, months).font = thin_font
        c = ws.cell(r, 3, round(paid, 4)); c.font = thin_font; c.number_format = "0.0000"
        c = ws.cell(r, 4, round(inc, 4)); c.font = thin_font; c.number_format = "0.0000"
    tcols = [TableColumn(id=i + 1, name=n) for i, n in
             enumerate(["LOC", "Months", "Paid LDF", "Incurred LDF"])]
    t = Table(displayName="LDFTable", ref=f"A5:D{5 + len(LDF_ROWS)}", tableColumns=tcols)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(t)
    ws.cell(3, 1, "Source: factor set carried over from Loss_Summary_Workbook_2025_.xlsm (hidden "
                  "LDF sheet; WC / AL / GL, ages 1-360 months). A line of coverage with no factors "
                  "here shows factors of 1.0000 on the Projection sheet and is flagged on Data "
                  "Checks.").style = "lsw_note"
    ws.freeze_panes = "A6"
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
                    "G": 16, "H": 16, "I": 22, "J": 16, "K": 26, "L": 16, "M": 3,
                    "N": 10, "O": 15, "P": 12, "Q": 12, "R": 12, "S": 12,
                    "T": 12, "U": 12, "V": 12})

    band(ws, 4, 1, 5, "Engagement details")
    fields = [
        ("Client name",             "B5", "text",  ""),
        ("Prepared by",             "B6", "text",  ""),
        ("Current valuation date",  "B7", "date",  date(2026, 6, 30)),
        ("Prior valuation date",    "B8", "date",  date(2025, 6, 30)),
        ("Large loss threshold",    "B9", "money", 50000),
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

    ws["A11"] = "Prior loss run supplied?"
    ws["A11"].style = "lsw_label"
    ws["B11"] = "=IF(SUM(PriorYear[Row Active])>0,1,0)"
    ws["B11"].style = "lsw_cell"
    ws["C11"] = ('1 = a prior-valuation loss run has been pasted, so year-over-year development and '
                 '"new claim" flags are live. 0 = current valuation only.')
    ws["C11"].style = "lsw_note"

    # ---- per-LOC settings: go-forward exposure + stratification bands ----
    band(ws, 13, 14, 22, "Line-of-coverage settings")
    ws.cell(14, 14, "Go-forward exposure feeds the exposure-adjusted projections. Bands are "
                    "cumulative loss-stratification tops, entered low to high; leave unused bands "
                    "blank. Everything above Band 7 falls in Layer 8.").style = "lsw_note"
    ws.row_dimensions[14].height = 40
    hdr = 16
    settings_names = ["LOC", "Go-Forward Exposure"] + [f"Band {k}" for k in range(1, 8)]
    header_row(ws, hdr, 14, settings_names, height=30)
    for r in range(hdr + 1, hdr + 1 + SETTINGS_ROWS):
        for c in range(14, 23):
            cell = ws.cell(r, c)
            cell.style = "lsw_input"
            if c == 15:
                cell.number_format = '#,##0'
            elif c > 15:
                cell.number_format = FMT_MONEY
    tcols = [TableColumn(id=i + 1, name=n) for i, n in enumerate(settings_names)]
    t = Table(displayName="LOCSettings", ref=f"N{hdr}:V{hdr + SETTINGS_ROWS}", tableColumns=tcols)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(t)

    # ---- policy term schedule ----
    band(ws, 13, 1, 12, "Policy term schedule")
    ws["A14"] = ("One row per policy term, per line of coverage. Add or delete rows freely -- the "
                 "exhibits read this table, not fixed cell addresses. Enter terms in any order; "
                 "they are sorted by effective date on the exhibits.")
    ws["A14"].style = "lsw_note"
    ws.row_dimensions[14].height = 40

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
        if formula:
            formula = qualify(formula, "PolicyTerms")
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
    t = Table(displayName="PolicyTerms", ref=f"A{hdr}:{L(len(cols))}{hdr + POLICY_ROWS}",
              tableColumns=tcols)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(t)
    ws.freeze_panes = f"A{hdr + 1}"

    dv = DataValidation(type="list", formula1="LOCCodes", allow_blank=True,
                        showDropDown=False, errorTitle="Unknown line of coverage",
                        error="Pick a code from the list, or add the new code on the Lists sheet.")
    ws.add_data_validation(dv)
    dv.add(f"A{hdr+1}:A{hdr+POLICY_ROWS}")
    dv2 = DataValidation(type="list", formula1="LOCCodes", allow_blank=True,
                         showDropDown=False, errorTitle="Unknown line of coverage",
                         error="Pick a code from the list, or add the new code on the Lists sheet.")
    ws.add_data_validation(dv2)
    dv2.add(f"N{hdr+1}:N{hdr+SETTINGS_ROWS}")
    return ws


# =====================================================================
#  sheets: Loss Input / Prior Year Losses
# =====================================================================
def build_loss_sheet(wb, sheet_name, table_name, derived, blurb):
    ws = wb.create_sheet(sheet_name)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90

    all_cols = [(n, w, None, f) for (n, w, f) in RAW_COLS] + \
               [(n, w, qualify(fo, table_name), f) for (n, w, fo, f) in derived]

    tcols = []
    for i, (name, width, formula, fmt) in enumerate(all_cols, start=1):
        ws.column_dimensions[L(i)].width = width
        ws.cell(1, i, name).style = "lsw_colhdr"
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
    t = Table(displayName=table_name, ref=f"A1:{L(len(all_cols))}2", tableColumns=tcols)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(t)
    ws.freeze_panes = "M2"

    # control totals + instructions parked right of the table (can't be pasted over)
    c0 = len(all_cols) + 2
    ws.column_dimensions[L(c0)].width = 3
    ws.column_dimensions[L(c0 + 1)].width = 26
    ws.column_dimensions[L(c0 + 2)].width = 16
    ws.column_dimensions[L(c0 + 3)].width = 90
    band(ws, 1, c0 + 1, c0 + 2, "Control totals")
    ctl = [
        ("Rows pasted", f"=SUM({table_name}[Row Active])", FMT_NUM),
        ("Distinct claims", f"=SUM({table_name}[First Row])", FMT_NUM),
        ("Earliest date of loss",
         f'=IF(SUM({table_name}[Row Active])=0,"",MIN({table_name}[Date of Loss]))', FMT_DATE),
        ("Latest date of loss",
         f'=IF(SUM({table_name}[Row Active])=0,"",MAX({table_name}[Date of Loss]))', FMT_DATE),
        ("Total net paid", f"=SUM({table_name}[Net Paid])", FMT_MONEY),
        ("Total O/S reserves", f"=SUM({table_name}[O/S Reserves])", FMT_MONEY),
        ("Total incurred", f"=SUM({table_name}[Incurred])", FMT_MONEY),
    ]
    for i, (label, formula, fmt) in enumerate(ctl):
        r = 2 + i
        ws.cell(r, c0 + 1, label).style = "lsw_label"
        c = ws.cell(r, c0 + 2, formula)
        c.style = "lsw_cell"
        c.number_format = fmt
    ws.cell(10, c0 + 1, "Check these against the carrier's own control totals "
                        "before going further.").style = "lsw_note"

    ws.cell(1, c0 + 3, blurb).style = "lsw_note"
    ws.cell(1, c0 + 3).alignment = Alignment(wrap_text=True, vertical="top")
    return ws


CUR_BLURB = (
    "PASTE THE CURRENT-VALUATION LOSS RUN INTO COLUMNS A-L, STARTING IN CELL A2.\n"
    "\n"
    "1.  Paste as VALUES (Home > Paste > Paste Values) so carrier formatting does not travel "
    "with the data. Columns K and L (Filter 1 / Filter 2) are optional free tag columns.\n"
    "2.  Paste over row 2 -- the table grows to fit and the columns after Filter 2 fill "
    "themselves in.\n"
    "3.  Everything after Filter 2 is calculated. Do not type in those columns.\n"
    "4.  A claim split across several rows (medical / indemnity / expense) is fine: rows sharing "
    "a Claim ID are rolled up into one claim automatically.\n"
    "5.  If your loss run has no 'Total Incurred' column, leave column J empty; the workbook uses "
    "Net Paid + O/S Reserves instead.\n"
    "6.  Check the Data Checks sheet before you circulate anything.\n"
    "\n"
    "To clear the sheet for a new client: select rows 3 to the bottom of the table, right-click > "
    "Delete Table Rows, then clear A2:L2."
)

PRI_BLURB = (
    "PASTE THE PRIOR-VALUATION LOSS RUN INTO COLUMNS A-L, STARTING IN CELL A2.\n"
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
GRID_BOT = GRID_TOP + MAX_TERMS - 1
GRID_TOT = GRID_BOT + 1

SUM_HDRS = ["Policy Period", "Carrier", "Retention", "Premium", "Exposure",
            "Total Claims", "Open", "Closed", "Closed w/ Pay", "Zero-Pay Closed",
            "Net Paid", "O/S Reserves", "Total Incurred", "Avg Incurred per Claim",
            "Loss Ratio (Incurred / Premium)", "Undeveloped Loss Rate (Incurred / Exposure)",
            "Retained Loss", "Excess Loss"]
SUM_WIDTHS = [23, 18, 13, 13, 13, 10, 9, 9, 11, 12, 14, 14, 15, 14, 12, 14, 14, 13]
SUM_FMT = {3: FMT_MONEY, 4: FMT_MONEY, 5: '#,##0', 6: FMT_NUM, 7: FMT_NUM, 8: FMT_NUM,
           9: FMT_NUM, 10: FMT_NUM, 11: FMT_MONEY, 12: FMT_MONEY, 13: FMT_MONEY,
           14: FMT_MONEY, 15: FMT_PCT, 16: FMT_RATIO, 17: FMT_MONEY, 18: FMT_MONEY}


def filter_bar(ws, first_sheet=False):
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
    ws.cell(6, 2).value = "=ValDate"
    ws.cell(6, 5).value = "=PriorValDate"
    ws.cell(6, 8).value = "=LargeLossThreshold"
    for c in (2, 5, 8):
        ws.cell(6, c).style = "lsw_cell_l"
        ws.cell(6, c).number_format = {2: FMT_DATE, 5: FMT_DATE, 8: FMT_MONEY}[c]
    if not first_sheet:
        ws.cell(3, 1, "Selections are made on the Summary sheet and apply to every exhibit.").style = "lsw_note"


def term_helpers(ws, hcol=20):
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

    ws.cell(1, 24).value = '=IF(SelStatus="All","<>",SelStatus)'
    ws.column_dimensions["X"].hidden = True
    ws.cell(2, 26).value = "All"
    for i in range(MAX_TERMS):
        ws.cell(3 + i, 26).value = f'=IF(A{GRID_TOP+i}="","",A{GRID_TOP+i})'
    ws.column_dimensions["Z"].hidden = True

    header_row(ws, GRID_HDR, 1, SUM_HDRS, height=44)
    term_helpers(ws)

    for i in range(MAX_TERMS):
        r = GRID_TOP + i
        u = f"$U{r}"
        v = f"$V{r}"
        guard = f'IF({u}="","",'
        crit = ('CurrentYear[Policy Year],' + v + ',CurrentYear[LOC],SelLOC,'
                'CurrentYear[Claim Status],StatusCrit')
        f = {
            1:  f'={guard}INDEX(PolicyTerms[Term Label],{u}))',
            2:  f'={guard}INDEX(PolicyTerms[Carrier],{u}))',
            3:  f'={guard}INDEX(PolicyTerms[Retention],{u}))',
            4:  f'={guard}INDEX(PolicyTerms[Premium],{u}))',
            5:  f'={guard}INDEX(PolicyTerms[Exposure],{u}))',
            6:  f'={guard}SUMIFS(CurrentYear[First Row],{crit}))',
            7:  f'={guard}SUMIFS(CurrentYear[Cnt Open],{crit}))',
            8:  f'={guard}SUMIFS(CurrentYear[Cnt Closed],{crit}))',
            9:  f'={guard}SUMIFS(CurrentYear[Cnt Closed w Pay],{crit}))',
            10: f'={guard}SUMIFS(CurrentYear[Cnt Zero Pay Closed],{crit}))',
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

    r = GRID_TOT + 2
    ws.cell(r, 1, "Tie-back to the loss run").style = "lsw_label"
    ws.cell(r, 6).value = ('=SUMIFS(CurrentYear[Incurred],CurrentYear[LOC],SelLOC,'
                           'CurrentYear[Claim Status],StatusCrit)')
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
           'CurrentYear[Claim Status],StatusCrit')
    pri = ('PriorYear[Policy Year],$V{r},PriorYear[LOC],SelLOC,'
           'PriorYear[Claim Status],StatusCrit')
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
            12: f'={g}SUMIFS(CurrentYear[First Row],{c_}))',
            13: f'={g}SUMIFS(PriorYear[First Row],{p_}))',
            14: f'={g}$L{r}-$M{r})',
            15: f'={g}SUMIFS(CurrentYear[Cnt Open],{c_}))',
            16: f'={g}SUMIFS(PriorYear[Cnt Open],{p_}))',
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
#  sheet: Projection  (annualization, LDF development, exposure adjustment --
#  the analytics the 2025 file computed in Power Query, plus the LDF
#  application it never finished)
# =====================================================================
PROJ_HDRS = ["Policy Period", "Exposure", "Net Paid", "Total Incurred",
             "Days Elapsed", "Annualized Incurred", "Age (Months)",
             "Paid LDF", "Incurred LDF", "Ultimate (Paid Basis)",
             "Ultimate (Incurred Basis)", "Undeveloped Loss Rate", "Developed Loss Rate",
             "Go-Fwd Exposure", "Exposure-Adj Incurred", "Annualized Loss Rate",
             "Annualized Exposure-Adj Incurred"]
PROJ_WIDTHS = [23, 12, 14, 15, 11, 15, 10, 10, 11, 15, 15, 13, 13, 13, 15, 13, 15]


def build_projection(wb):
    ws = wb.create_sheet("Projection")
    sheet_chrome(ws, "Annualization, Development and Exposure Adjustment")
    ws["A2"] = ("The current policy year is annualized for its unexpired portion; ultimates apply "
                "the development factors on the LDF sheet at each period's age; exposure-adjusted "
                "figures restate each year's losses at the go-forward exposure entered on Data "
                "Entry.")
    ws["A2"].style = "lsw_subtitle"
    for i, w in enumerate(PROJ_WIDTHS, start=1):
        ws.column_dimensions[L(i)].width = w
    filter_bar(ws)
    header_row(ws, GRID_HDR, 1, PROJ_HDRS, height=44)
    term_helpers(ws)

    money = {3, 4, 6, 10, 11, 15, 17}
    for i in range(MAX_TERMS):
        r = GRID_TOP + i
        sr = GRID_TOP + i
        u, v = f"$U{r}", f"$V{r}"
        g = f'IF({u}="","",'
        exp_ = f'INDEX(PolicyTerms[Expiration],{u})'
        f = {
            1:  f'={g}INDEX(PolicyTerms[Term Label],{u}))',
            2:  f'={g}INDEX(PolicyTerms[Exposure],{u}))',
            3:  f"=IF({u}=\"\",\"\",Summary!$K${sr})",
            4:  f"=IF({u}=\"\",\"\",Summary!$M${sr})",
            5:  f'={g}IF(ValDate<={v},0,MIN(ValDate,{exp_})-{v}))',
            6:  f'=IF(OR({u}="",N($E{r})=0),"",$D{r}*365/$E{r})',
            7:  f'={g}IF(ValDate<{v},"",MIN({LDF_CAP},'
                f'(YEAR(ValDate)-YEAR({v}))*12+MONTH(ValDate)-MONTH({v}))))',
            8:  f'=IF(OR({u}="",$G{r}=""),"",IF(SUMIFS(LDFTable[Paid LDF],LDFTable[LOC],SelLOC,'
                f'LDFTable[Months],MAX(1,$G{r}))=0,1,SUMIFS(LDFTable[Paid LDF],'
                f'LDFTable[LOC],SelLOC,LDFTable[Months],MAX(1,$G{r}))))',
            9:  f'=IF(OR({u}="",$G{r}=""),"",IF(SUMIFS(LDFTable[Incurred LDF],'
                f'LDFTable[LOC],SelLOC,LDFTable[Months],MAX(1,$G{r}))=0,1,'
                f'SUMIFS(LDFTable[Incurred LDF],LDFTable[LOC],SelLOC,'
                f'LDFTable[Months],MAX(1,$G{r}))))',
            10: f'=IF(OR({u}="",$H{r}=""),"",N($C{r})*$H{r})',
            11: f'=IF(OR({u}="",$I{r}=""),"",N($D{r})*$I{r})',
            12: f'=IF(OR({u}="",NOT(ISNUMBER($B{r})),$B{r}=0),"",$D{r}/$B{r})',
            13: f'=IF(OR({u}="",NOT(ISNUMBER($B{r})),$B{r}=0,$K{r}=""),"",$K{r}/$B{r})',
            14: f'=IF({u}="","",IFERROR(N(INDEX(LOCSettings[Go-Forward Exposure],'
                f'MATCH(SelLOC,LOCSettings[LOC],0))),""))',
            15: f'=IF(OR({u}="",$L{r}="",$N{r}=""),"",$L{r}*$N{r})',
            16: f'=IF(OR({u}="",$F{r}="",NOT(ISNUMBER($B{r})),$B{r}=0),"",$F{r}/$B{r})',
            17: f'=IF(OR({u}="",$P{r}="",$N{r}=""),"",$P{r}*$N{r})',
        }
        for c in range(1, 18):
            cell = ws.cell(r, c, f[c])
            cell.style = "lsw_cell_l" if c == 1 else "lsw_cell"
            if c in money:
                cell.number_format = FMT_MONEY
            elif c in (5, 7):
                cell.number_format = FMT_NUM
            elif c in (8, 9):
                cell.number_format = "0.000"
            elif c in (12, 13, 16):
                cell.number_format = FMT_RATIO
            elif c == 2 or c == 14:
                cell.number_format = '#,##0'

    ws.cell(GRID_TOT, 1, "Total / All years").style = "lsw_total"
    for c in range(2, 18):
        cell = ws.cell(GRID_TOT, c)
        cell.style = "lsw_total"
        if c in (3, 4, 10, 11, 15, 17, 6):
            cell.value = f"=SUM({L(c)}{GRID_TOP}:{L(c)}{GRID_BOT})"
            cell.number_format = FMT_MONEY
        elif c == 2:
            cell.value = f"=SUM({L(c)}{GRID_TOP}:{L(c)}{GRID_BOT})"
            cell.number_format = '#,##0'
        elif c == 12:
            cell.value = f'=IF(N($B{GRID_TOT})=0,"",$D{GRID_TOT}/$B{GRID_TOT})'
            cell.number_format = FMT_RATIO
        elif c == 13:
            cell.value = f'=IF(N($B{GRID_TOT})=0,"",$K{GRID_TOT}/$B{GRID_TOT})'
            cell.number_format = FMT_RATIO

    ws.cell(GRID_TOT + 2, 1,
            "Age is measured from each period's effective date to the valuation date, capped at "
            "the LDF table's range. A period with no matching factors uses 1.000 and is flagged "
            "on Data Checks. Ultimates are undiscounted and exclude IBNR beyond the factor "
            "set.").style = "lsw_note"
    ws.freeze_panes = f"A{GRID_TOP}"
    return ws


# =====================================================================
#  sheet: Stratification
# =====================================================================
def build_stratification(wb):
    ws = wb.create_sheet("Stratification")
    sheet_chrome(ws, "Loss Stratification")
    ws["A2"] = ("Total incurred allocated into the layers configured on Data Entry (line-of-"
                "coverage settings), claim by claim. A line with no bands shows everything as "
                "ground-up in Layer 1.")
    ws["A2"].style = "lsw_subtitle"
    set_widths(ws, {"A": 23, "B": 13, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13,
                    "H": 13, "I": 13, "J": 15, "K": 14})
    filter_bar(ws)

    # hidden helpers: AA1:AG1 band tops for the selected LOC
    for k in range(1, 8):
        ws.cell(1, 26 + k).value = (f'=IFERROR(N(INDEX(LOCSettings[Band {k}],'
                                    f'MATCH(SelLOC,LOCSettings[LOC],0))),0)')
    ws.column_dimensions_hidden = None
    for c in range(27, 34):
        ws.column_dimensions[L(c)].hidden = True

    def fmt_money_compact(ref):
        ref = f"({ref})"
        return (f'IF(ABS{ref}<1000000,"$"&ROUND({ref}/1000,0)&"K",'
                f'"$"&ROUND({ref}/1000000,1)&"M")')

    # layer labels in the header row, built from the tops ("$250K xs $0" style)
    tops = [f"${L(26 + k)}$1" for k in range(1, 8)]      # AA1..AG1
    hdr_f = {1: '"Policy Period"'}
    hdr_f[2] = f'=IF({tops[0]}<=0,"Layer 1 (ground-up)",{fmt_money_compact(tops[0])}&" xs $0")'
    for k in range(2, 8):
        t, p = tops[k - 1], tops[k - 2]
        hdr_f[k + 1] = (f'=IF({t}<={p},"",{fmt_money_compact(f"{t}-{p}")}&" xs "&'
                        f'{fmt_money_compact(p)})')
    hdr_f[9] = f'=IF({tops[6]}<=0,"","xs "&{fmt_money_compact(tops[6])})'
    ws.cell(GRID_HDR, 1, "Policy Period").style = "lsw_colhdr"
    for c in range(2, 10):
        cell = ws.cell(GRID_HDR, c, hdr_f[c])
        cell.style = "lsw_colhdr"
    ws.cell(GRID_HDR, 10, "Total Incurred").style = "lsw_colhdr"
    ws.cell(GRID_HDR, 11, "Check vs Summary").style = "lsw_colhdr"
    ws.row_dimensions[GRID_HDR].height = 34
    term_helpers(ws)

    for i in range(MAX_TERMS):
        r = GRID_TOP + i
        u, v = f"$U{r}", f"$V{r}"
        g = f'IF({u}="","",'
        ws.cell(r, 1, f'={g}INDEX(PolicyTerms[Term Label],{u}))').style = "lsw_cell_l"
        for k in range(1, 9):
            cell = ws.cell(r, 1 + k)
            cell.value = (f'={g}SUMIFS(CurrentYear[Layer {k}],CurrentYear[Policy Year],{v},'
                          f'CurrentYear[LOC],SelLOC,CurrentYear[Claim Status],StatusCrit))')
            cell.style = "lsw_cell"
            cell.number_format = FMT_MONEY
        ws.cell(r, 10, f'={g}SUM($B{r}:$I{r}))').style = "lsw_cell"
        ws.cell(r, 10).number_format = FMT_MONEY
        ws.cell(r, 11, f'=IF({u}="","",$J{r}-Summary!$M${r})').style = "lsw_cell"
        ws.cell(r, 11).number_format = FMT_MONEY

    ws.cell(GRID_TOT, 1, "Total / All years").style = "lsw_total"
    for c in range(2, 12):
        cell = ws.cell(GRID_TOT, c)
        cell.style = "lsw_total"
        cell.value = f"=SUM({L(c)}{GRID_TOP}:{L(c)}{GRID_BOT})"
        cell.number_format = FMT_MONEY
    cr = GRID_TOT + 1
    ws.cell(cr, 1, "Claims reaching layer").style = "lsw_label"
    for k in range(1, 9):
        cell = ws.cell(cr, 1 + k)
        cell.value = (f'=COUNTIFS(CurrentYear[Layer {k}],">0",CurrentYear[LOC],SelLOC,'
                      f'CurrentYear[Claim Status],StatusCrit)')
        cell.style = "lsw_cell"
        cell.number_format = FMT_NUM

    chart = BarChart()
    chart.type, chart.grouping, chart.overlap = "col", "stacked", 100
    chart.title = "Incurred by layer and policy period"
    chart.height, chart.width = 10, 24
    data = Reference(ws, min_col=2, max_col=9, min_row=GRID_HDR, max_row=GRID_BOT)
    cats = Reference(ws, min_col=1, min_row=GRID_TOP, max_row=GRID_BOT)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.y_axis.numFmt = '$#,##0'
    ws.add_chart(chart, f"A{GRID_TOT + 4}")

    ws.cell(GRID_TOT + 2, 1,
            '"Check vs Summary" should be zero on every row -- layers are carved out of the same '
            'claim-level incurred the Summary reports.').style = "lsw_note"
    ws.freeze_panes = f"A{GRID_TOP}"
    return ws


# =====================================================================
#  claim-detail exhibits  (claim-level amounts after roll-up)
# =====================================================================
DET_HDRS = ["Rank", "Claim ID", "Policy Period", "Date of Loss", "Status", "State",
            "Claimant", "Description", "Net Paid", "O/S Reserves", "Total Incurred",
            "Prior Incurred", "Change $", "Over Retention?", "Filter 1", "Filter 2"]
DET_SRC = [None, "Claim ID", "Policy Period", "Date of Loss", "Claim Status", "State Code",
           "Claimant", "Description", "Claim Paid", "Claim OS", "Claim Incurred",
           "Prior Incurred", "Change in Incurred", "Over Retention", "Filter 1", "Filter 2"]
DET_WIDTHS = [7, 18, 22, 12, 10, 8, 24, 44, 14, 14, 15, 14, 14, 13, 10, 10]
DET_FMT = {4: FMT_DATE, 9: FMT_MONEY, 10: FMT_MONEY, 11: FMT_MONEY,
           12: FMT_MONEY, 13: FMT_MONEY}


def build_detail(wb, sheet_name, title, subtitle, rank_col):
    ws = wb.create_sheet(sheet_name)
    sheet_chrome(ws, title)
    ws["A2"] = subtitle
    ws["A2"].style = "lsw_subtitle"
    for i, w in enumerate(DET_WIDTHS, start=1):
        ws.column_dimensions[L(i)].width = w
    filter_bar(ws)
    header_row(ws, GRID_HDR, 1, DET_HDRS, height=34)

    hcol = 18  # column R holds the matched row of CurrentYear
    ws.column_dimensions[L(hcol)].hidden = True
    last = GRID_TOP + LIST_N - 1
    for i in range(LIST_N):
        r = GRID_TOP + i
        ws.cell(r, hcol).value = f'=IFERROR(MATCH($A{r},CurrentYear[{rank_col}],0),"")'
        ws.cell(r, 1, i + 1).style = "lsw_cell"
        for c in range(2, 17):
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
    for c in range(2, 17):
        ws.cell(last + 1, c).style = "lsw_total"
    ws.cell(last + 1, 2).value = f'={LIST_N}-COUNTIF(${L(hcol)}{GRID_TOP}:${L(hcol)}{last},"")'
    for c in (9, 10, 11, 12, 13):
        ws.cell(last + 1, c).value = f"=SUM({L(c)}{GRID_TOP}:{L(c)}{last})"
        ws.cell(last + 1, c).number_format = FMT_MONEY

    ws.cell(last + 3, 1,
            f"Top {LIST_N} claims for the current selection, at claim level (rows sharing a claim "
            f"ID are rolled up). Change the selection on the Summary sheet and this list re-ranks "
            f"itself.").style = "lsw_note"
    ws.conditional_formatting.add(
        f"M{GRID_TOP}:M{last}",
        CellIsRule(operator="greaterThan", formula=["0"], font=Font(color="9C0006")))
    ws.freeze_panes = f"A{GRID_TOP}"
    return ws


# =====================================================================
#  sheet: State
# =====================================================================
def build_state(wb):
    ws = wb.create_sheet("State")
    sheet_chrome(ws, "Losses by State")
    ws["A2"] = ("Current selection only. Full state names on the loss run are recognised via the "
                "Lists sheet; anything else lands in Other.")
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
        ws.cell(r, 2).value = (f'=SUMIFS(CurrentYear[First Row],CurrentYear[State Code],$A{r},'
                               f'CurrentYear[In Scope],1)')
        ws.cell(r, 3).value = (f'=SUMIFS(CurrentYear[Incurred],CurrentYear[State Code],$A{r},'
                               f'CurrentYear[In Scope],1)')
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
    ws.cell(other, 2).value = (f'=SUMIFS(CurrentYear[First Row],CurrentYear[In Scope],1)'
                               f'-SUM($B${top}:$B${bot})')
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
    ws["A2"] = ("Every chart is driven by the Summary, Development and Projection sheets, so they "
                "redraw as soon as the loss run is pasted or the selection changes.")
    ws["A2"].style = "lsw_subtitle"
    set_widths(ws, {"A": 22, "B": 14, "C": 14, "D": 12, "E": 14, "F": 15, "G": 15,
                    "H": 14, "I": 14, "J": 15})
    filter_bar(ws)

    band(ws, CHART_BLOCK_HDR - 2, 1, 10, "Chart source data (unused policy terms return #N/A so "
                                         "the charts stay tight)")
    header_row(ws, CHART_BLOCK_HDR, 1,
               ["Policy Period", "Net Paid", "O/S Reserves", "Total Claims",
                "Avg Incurred per Claim", "Incurred - Prior", "Incurred - Current",
                "Retained Loss", "Excess Loss", "Ultimate (Incurred Basis)"], height=34)

    src = {1: ("Summary", "A"), 2: ("Summary", "K"), 3: ("Summary", "L"),
           4: ("Summary", "F"), 5: ("Summary", "N"), 6: ("Development", "C"),
           7: ("Summary", "M"), 8: ("Summary", "Q"), 9: ("Summary", "R"),
           10: ("Projection", "K")}
    for i in range(MAX_TERMS):
        r = CB_TOP + i
        sr = GRID_TOP + i
        for c, (sheet, col) in src.items():
            ws.cell(r, c).value = (f"=IF(Summary!$A${sr}=\"\",NA(),"
                                   f"{quote_sheetname(sheet)}!${col}${sr})")
            ws.cell(r, c).style = "lsw_cell_l" if c == 1 else "lsw_cell"
            if c in (2, 3, 5, 6, 7, 8, 9, 10):
                ws.cell(r, c).number_format = FMT_MONEY
            elif c == 4:
                ws.cell(r, c).number_format = FMT_NUM

    cats = Reference(ws, min_col=1, min_row=CB_TOP, max_row=CB_BOT)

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

    sev = LineChart()
    sev.title = "Average incurred per claim (excludes zero-pay closed claims)"
    sev.height, sev.width = 9.5, 16.5
    sev.add_data(Reference(ws, min_col=5, min_row=CHART_BLOCK_HDR, max_row=CB_BOT),
                 titles_from_data=True)
    sev.set_categories(cats)
    sev.y_axis.numFmt = '$#,##0'
    sev.legend = None
    ws.add_chart(sev, "K4")

    dev = BarChart()
    dev.type, dev.grouping = "col", "clustered"
    dev.title = "Total incurred: prior valuation vs current valuation"
    dev.height, dev.width = 9.5, 16.5
    dev.add_data(Reference(ws, min_col=6, max_col=7, min_row=CHART_BLOCK_HDR, max_row=CB_BOT),
                 titles_from_data=True)
    dev.set_categories(cats)
    dev.y_axis.numFmt = '$#,##0'
    ws.add_chart(dev, "A25")

    ret = BarChart()
    ret.type, ret.grouping, ret.overlap = "col", "stacked", 100
    ret.title = "Retained vs excess loss by policy period"
    ret.height, ret.width = 9.5, 16.5
    ret.add_data(Reference(ws, min_col=8, max_col=9, min_row=CHART_BLOCK_HDR, max_row=CB_BOT),
                 titles_from_data=True)
    ret.set_categories(cats)
    ret.y_axis.numFmt = '$#,##0'
    ws.add_chart(ret, "K25")

    ult = BarChart()
    ult.type, ult.grouping = "col", "clustered"
    ult.title = "Reported incurred vs developed ultimate"
    ult.height, ult.width = 9.5, 16.5
    ult.add_data(Reference(ws, min_col=7, min_row=CHART_BLOCK_HDR, max_row=CB_BOT),
                 titles_from_data=True)
    ult.add_data(Reference(ws, min_col=10, min_row=CHART_BLOCK_HDR, max_row=CB_BOT),
                 titles_from_data=True)
    ult.set_categories(cats)
    ult.y_axis.numFmt = '$#,##0'
    ws.add_chart(ult, "A46")

    ws.sheet_properties.tabColor = NAVY_MID
    return ws


# =====================================================================
#  sheet: Data Checks
# =====================================================================
CHECKS = [
    ("Rows in the current loss run", "=SUM(CurrentYear[Row Active])", "info",
     "Compare with the row count on the carrier's loss run."),
    ("Distinct claims in the current run", "=SUM(CurrentYear[First Row])", "info",
     "Rows sharing a Claim ID + line are rolled up into one claim."),
    ("Claims spanning more than one pasted row",
     '=SUMPRODUCT((CurrentYear[First Row]=1)*(N(CurrentYear[Claim Rows])>1)*1)', "info",
     "Normal where carriers split medical / indemnity / expense. Amounts are summed per claim."),
    ("Distinct claims in the prior run", "=SUM(PriorYear[First Row])", "info",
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
    ("Rows where total incurred does not equal paid + O/S",
     '=COUNTIF(CurrentYear[Data Issues],"*paid + O/S*")', "warn",
     "Common where the carrier reports expense or recoveries separately. Confirm which "
     "basis the client wants before circulating."),
    ("Rows with negative total incurred",
     '=COUNTIF(CurrentYear[Data Issues],"*Negative incurred*")', "warn",
     "Usually a recovery or subrogation credit. Confirm it is intentional."),
    ("Rows with a missing claim ID",
     '=COUNTIF(CurrentYear[Data Issues],"*Claim ID missing*")', "error",
     "Claims without an ID cannot be rolled up or matched to the prior valuation."),
    ("Claims dated after the valuation date",
     '=COUNTIF(CurrentYear[Data Issues],"*after the valuation date*")', "error",
     "Either the valuation date on Data Entry is wrong or the run contains stale rows."),
    ("Rows with an unrecognised state",
     '=COUNTIF(CurrentYear[Data Issues],"*State not recognized*")', "warn",
     "Add the spelling to the state map on the Lists sheet; until then the claim reports "
     "under Other on the State sheet."),
    ("Rows with a blank status on the loss run",
     '=SUMPRODUCT((CurrentYear[Row Active]=1)*(TRIM(CurrentYear[Status]&"")="")*1)', "warn",
     "A blank status falls back on the reserve position: positive O/S means Open."),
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
     "Loss rates and the exposure-adjusted projections are blank for those terms."),
    ("Duplicate policy terms (same line, same effective date)",
     '=SUMPRODUCT((PolicyTerms[Effective]<>"")*(COUNTIF(PolicyTerms[Term Key],'
     'PolicyTerms[Term Key])>1)*1)', "error",
     "Two terms with the same key collide on the exhibits. Remove the duplicate."),
    ("Selected line has no stratification bands configured",
     '=IF(AND(SUMIFS(CurrentYear[First Row],CurrentYear[LOC],SelLOC)>0,'
     'ISNA(MATCH(SelLOC,LOCSettings[LOC],0))),1,0)', "warn",
     "Add a row for this line in the line-of-coverage settings on Data Entry; until then the "
     "Stratification sheet reports everything as ground-up Layer 1."),
    ("Selected line has no go-forward exposure configured",
     '=IF(AND(SUMIFS(CurrentYear[First Row],CurrentYear[LOC],SelLOC)>0,'
     'NOT(ISNUMBER(IFERROR(N(INDEX(LOCSettings[Go-Forward Exposure],'
     'MATCH(SelLOC,LOCSettings[LOC],0))),"")))),1,0)', "warn",
     "The exposure-adjusted columns on the Projection sheet stay blank without it."),
    ("Selected line has no LDF factors",
     '=IF(AND(SUMIFS(CurrentYear[First Row],CurrentYear[LOC],SelLOC)>0,'
     'COUNTIFS(LDFTable[LOC],SelLOC)=0),1,0)', "warn",
     "Ultimates on the Projection sheet use a factor of 1.000 (no development) for this line. "
     "Add factors on the LDF sheet."),
    ("Stratification layers tie back to total incurred",
     f'=Stratification!$J${GRID_TOT}-Summary!$M${GRID_TOT}', "error",
     "Anything other than zero is a build fault in the layer allocation -- report it."),
    ("Selected line: incurred on the exhibits vs incurred in the loss run",
     '=SUMIFS(CurrentYear[Incurred],CurrentYear[LOC],SelLOC,CurrentYear[Claim Status],StatusCrit)'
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

    money_labels = {"Total incurred in the current run (all lines)",
                    "Stratification layers tie back to total incurred",
                    "Selected line: incurred on the exhibits vs incurred in the loss run"}
    for i, (label, formula, kind, advice) in enumerate(CHECKS):
        r = 5 + i
        ws.cell(r, 1, i + 1).style = "lsw_cell"
        ws.cell(r, 2, label).style = "lsw_cell_l"
        c = ws.cell(r, 3, formula)
        c.style = "lsw_cell"
        c.number_format = FMT_MONEY if label in money_labels else FMT_NUM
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
    ("s", "One file. No macros, no Power Query, no Power BI, nothing to refresh."),
    ("b", "How to use it"),
    ("n", "1.  Data Entry - fill in the client name, valuation dates and large-loss threshold; "
          "enter one row per policy term in the schedule; and set the per-line go-forward "
          "exposure and stratification bands in the line-of-coverage settings."),
    ("n", "2.  Loss Input - paste the current-valuation loss run into columns A to L starting at "
          "A2 (paste as values). Filter 1 / Filter 2 are optional free tag columns. Rows sharing "
          "a Claim ID are rolled up into one claim automatically."),
    ("n", "3.  Prior Year Losses - paste the prior-valuation loss run the same way. Skip this "
          "sheet if you only have one valuation; the development exhibits will simply stay empty."),
    ("n", "4.  Data Checks - work through it, and eyeball the control totals beside each paste "
          "sheet against the carrier's run."),
    ("n", "5.  Summary - choose the line of coverage, the claim status and (for the claim lists) "
          "the policy year at the top. Every other sheet follows that selection."),
    ("b", "What is on each sheet"),
    ("n", "Summary               Claim counts, paid, outstanding, incurred, severity, loss ratio "
          "and undeveloped loss rate by policy period, plus the retained / excess split."),
    ("n", "Development           Current valuation against the prior valuation for incurred, "
          "paid, outstanding, claim counts and open counts."),
    ("n", "Projection            Annualization of the in-progress year, LDF-developed ultimates, "
          "and losses restated at the go-forward exposure."),
    ("n", "Stratification        Incurred carved into the per-line layers configured on Data "
          "Entry, by policy period, with a stacked chart."),
    ("n", "Large Losses          The largest claims for the current selection, claim level."),
    ("n", "New Claims            Claims that appear in the current run but not in the prior run."),
    ("n", "Adverse Development   Claims whose incurred moved the most since the prior valuation."),
    ("n", "Over Retention        Claims that have pierced the retention for their policy term."),
    ("n", "State                 Claim counts and incurred by state (full names recognised), "
          "plus a top-10 chart."),
    ("n", "Charts                Trend exhibits: paid vs outstanding, severity, development, "
          "retained vs excess, and reported vs ultimate."),
    ("n", "Data Checks           Twenty-five integrity checks that run against the pasted data."),
    ("n", "LDF                   The loss development factor table applied on Projection "
          "(seeded from the 2025 workbook's factor set)."),
    ("n", "Lists                 The coverage / status / state lookup tables. Extend these "
          "instead of editing formulas."),
    ("b", "Rules that keep it working"),
    ("n", "-  Yellow cells are inputs. Everything else is calculated - do not type over it."),
    ("n", "-  On the two loss-run sheets, columns A to L are yours and everything after Filter 2 "
          "is calculated. Paste only into A:L."),
    ("n", "-  Paste as values. Pasting with formatting drags carrier styles and stray objects "
          "into the file."),
    ("n", "-  Add new carrier wording for coverages, statuses and states on the Lists sheet. "
          "Nothing is silently dropped: anything unmapped is counted on Data Checks."),
    ("n", "-  A claim only reaches the exhibits if its date of loss falls inside a policy term "
          "you entered on Data Entry. The tie-back line under the Summary total tells you if any "
          "incurred has fallen out."),
    ("b", "Definitions used on the exhibits"),
    ("n", "Claim roll-up         Rows sharing Claim ID + line of coverage are one claim: amounts "
          "are summed, and the claim is Open if any of its rows is open."),
    ("n", "Total Incurred        Uses the carrier's total incurred where supplied; otherwise "
          "net paid + outstanding reserves."),
    ("n", "Status fallback       A status the Lists sheet does not recognise is Open when O/S "
          "reserves are positive, otherwise Closed."),
    ("n", "Avg Incurred / Claim  Total incurred divided by claim count excluding zero-pay closed "
          "claims."),
    ("n", "Undeveloped Loss Rate Total incurred divided by exposure for that policy term."),
    ("n", "Annualized Incurred   Incurred scaled to 365 days over the days elapsed from the "
          "term's effective date to the valuation date."),
    ("n", "Ultimate              Paid x paid LDF, and incurred x incurred LDF, at the period's "
          "age in months at the valuation date."),
    ("n", "Exposure-Adj Incurred Undeveloped loss rate x the go-forward exposure for the line."),
    ("n", "Retained / Excess     Claim-level incurred capped at the retention, and the amount "
          "above it."),
    ("n", "New Claim             Claim ID + line of coverage not present in the prior run."),
    ("b", "Capacity"),
    ("n", "Comfortable to about 5,000 rows per loss-run sheet and 15 policy terms per line of "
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
    build_loss_sheet(wb, "Loss Input", "CurrentYear", cur_derived(), CUR_BLURB)
    build_loss_sheet(wb, "Prior Year Losses", "PriorYear", pri_derived(), PRI_BLURB)
    summary = build_summary(wb)
    build_development(wb)
    build_projection(wb)
    build_stratification(wb)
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
    build_ldf(wb)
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
        "StateMap":           f"Lists!$J$6:$K${5 + STATE_ROWS}",
        "StatusOptions":      "Lists!$M$6:$M$8",
        "StateList":          f"Lists!$O$6:$O${5 + len(STATES)}",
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
