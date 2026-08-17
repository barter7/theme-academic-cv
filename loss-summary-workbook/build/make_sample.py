#!/usr/bin/env python3
"""Produce 'Loss Summary Workbook 2.0 (sample data).xlsx' -- the shipped workbook
with the verification harness's generated claims pasted in, structured formulas
intact, so the exhibits can be reviewed populated without waiting for a real
loss run."""
import copy
import os
import re
import sys

import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
from verify import make_sample  # noqa: E402

BOOK = os.path.join(ROOT, "Loss Summary Workbook 2.0.xlsx")
OUT = os.path.join(ROOT, "Loss Summary Workbook 2.0 (sample data).xlsx")


def fill_table(ws, tname, data, raw_width):
    t = ws.tables[tname] if hasattr(ws.tables, "__getitem__") else None
    t = ws._tables[tname]
    m = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", t.ref)
    c1 = column_index_from_string(m.group(1))
    hdr = int(m.group(2))
    c2 = column_index_from_string(m.group(3))
    first = hdr + 1
    proto = {c: ws.cell(first, c) for c in range(c1, c2 + 1)}
    for i, rowdata in enumerate(data):
        r = first + i
        for j, v in enumerate(rowdata):
            ws.cell(r, c1 + j).value = v
        for c in range(c1, c2 + 1):
            src = proto[c]
            dst = ws.cell(r, c)
            if c >= c1 + raw_width and isinstance(src.value, str) and src.value.startswith("="):
                dst.value = src.value
            dst._style = copy.copy(src._style)
    new_ref = f"{m.group(1)}{hdr}:{m.group(3)}{first + len(data) - 1}"
    t.ref = new_ref
    if t.autoFilter is not None:
        t.autoFilter.ref = new_ref


def main():
    wb = openpyxl.load_workbook(BOOK)
    terms, cur, pri = make_sample()

    ws = wb["Data Entry"]
    ws["B5"] = "Sample Manufacturing Co."
    ws["B6"] = "WTW"
    de_terms = ws._tables["PolicyTerms"]
    m = re.match(r"([A-Z]+)(\d+):", de_terms.ref)
    first = int(m.group(2)) + 1
    for i, (loc, eff, exp, carrier, ret, prem, expo) in enumerate(terms):
        r = first + i
        ws.cell(r, 1).value = loc
        ws.cell(r, 2).value = eff
        ws.cell(r, 5).value = carrier
        ws.cell(r, 6).value = ret
        ws.cell(r, 7).value = prem
        ws.cell(r, 8).value = expo
        ws.cell(r, 9).value = {"WC": "Payroll ($00s)", "GL": "Revenue ($000s)",
                               "AL": "Vehicle count"}[loc]

    fill_table(wb["Loss Input"], "CurrentYear", cur, 10)
    fill_table(wb["Prior Year Losses"], "PriorYear", pri, 10)

    wb.calculation.fullCalcOnLoad = True
    wb.save(OUT)
    print("wrote", OUT)


if __name__ == "__main__":
    main()
