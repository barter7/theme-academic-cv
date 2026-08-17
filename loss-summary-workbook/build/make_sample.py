#!/usr/bin/env python3
"""Produce 'Loss Summary Workbook 2.0 (sample data).xlsx' -- the shipped workbook
with the verification harness's generated claims pasted in (multi-row claims,
messy statuses, full state names and all), structured formulas intact."""
import copy
import os
import re
import sys

import openpyxl
from openpyxl.utils import column_index_from_string

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, HERE)
from verify import make_sample, SETTINGS, RAW_N  # noqa: E402

BOOK = os.path.join(ROOT, "Loss Summary Workbook 2.0.xlsx")
OUT = os.path.join(ROOT, "Loss Summary Workbook 2.0 (sample data).xlsx")


def fill_table(ws, tname, data, raw_width):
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
            ws.cell(r, c1 + j).value = (v if v != "" else None)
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

    pt = ws._tables["PolicyTerms"]
    first = int(re.match(r"[A-Z]+(\d+):", pt.ref).group(1)) + 1
    basis = {"WC": "Payroll ($00s)", "GL": "Revenue ($000s)", "AL": "Vehicle count"}
    for i, (loc, eff, exp, carrier, ret, prem, expo) in enumerate(terms):
        r = first + i
        ws.cell(r, 1).value = loc
        ws.cell(r, 2).value = eff
        ws.cell(r, 5).value = carrier
        ws.cell(r, 6).value = ret
        ws.cell(r, 7).value = prem
        ws.cell(r, 8).value = expo
        ws.cell(r, 9).value = basis[loc]

    st = ws._tables["LOCSettings"]
    sfirst = int(re.match(r"[A-Z]+(\d+):", st.ref).group(1)) + 1
    scol = column_index_from_string(re.match(r"([A-Z]+)", st.ref).group(1))
    for i, (loc, gofwd, bands) in enumerate(SETTINGS):
        r = sfirst + i
        ws.cell(r, scol).value = loc
        ws.cell(r, scol + 1).value = gofwd
        for k, b in enumerate(bands, start=1):
            if b is not None:
                ws.cell(r, scol + 1 + k).value = b

    fill_table(wb["Loss Input"], "CurrentYear", cur, RAW_N)
    fill_table(wb["Prior Year Losses"], "PriorYear", pri, RAW_N)

    wb.calculation.fullCalcOnLoad = True
    wb.save(OUT)
    print("wrote", OUT)


if __name__ == "__main__":
    main()
