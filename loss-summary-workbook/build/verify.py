#!/usr/bin/env python3
"""
Verification harness for "Loss Summary Workbook 2.0.xlsx".

LibreOffice -- the recalculation engine available here -- cannot evaluate Excel
structured table references, so this script:

  1. loads the built workbook,
  2. checks every structured reference against the real table definitions,
  3. checks every defined name and function generation,
  4. rewrites structured references into equivalent A1 ranges,
  5. expands the loss-run tables with generated sample claims (including
     multi-row claims, full state names and messy carrier statuses),
  6. recalculates with LibreOffice,
  7. compares every exhibit -- summary, development, projection, stratification,
     ranked lists, state, data checks -- against an independent recomputation.
"""
import json
import os
import re
import subprocess
import sys
from datetime import date, timedelta

import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string, quote_sheetname

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
BOOK = os.path.join(ROOT, "Loss Summary Workbook 2.0.xlsx")
TMP = "/tmp/lsw_verify"
TEST = os.path.join(TMP, "test.xlsx")
D2025 = json.load(open(os.path.join(HERE, "data_2025.json")))

N_CLAIMS = 120
N_TERMS = 6
RAW_N = 12
FAILURES = []
GRID_TOP = 9
GRID_TOT = GRID_TOP + 15


def fail(msg):
    FAILURES.append(msg)
    print("  FAIL  " + msg)


def ok(msg):
    print("  ok    " + msg)


# ---------------------------------------------------------------- table model
class Tbl:
    def __init__(self, sheet, name, ref, cols):
        self.sheet, self.name, self.cols = sheet, name, cols
        m = re.match(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", ref)
        self.c1 = column_index_from_string(m.group(1))
        self.hdr = int(m.group(2))
        self.c2 = column_index_from_string(m.group(3))
        self.r2 = int(m.group(4))
        self.r1 = self.hdr + 1

    def colnum(self, name):
        return self.c1 + self.cols.index(name)

    def letter(self, name):
        return get_column_letter(self.colnum(name))

    def whole(self, name):
        return (f"{quote_sheetname(self.sheet)}!${self.letter(name)}${self.r1}"
                f":${self.letter(name)}${self.r2}")


def load_tables(wb):
    out = {}
    for ws in wb.worksheets:
        for t in ws._tables.values():
            out[t.name] = Tbl(ws.title, t.name, t.ref, [c.name for c in t.tableColumns])
    return out


RE_AT_BRACKET = re.compile(r"(\w*)\[@\[([^\]\[]+)\]\]")
RE_AT_PLAIN = re.compile(r"(\w*)\[@([^\]\[]+)\]")
RE_WHOLE = re.compile(r"(\w+)\[([A-Za-z][^\]\[]*)\]")
RE_WHOLE_ANY = re.compile(r"(\w*)\[([A-Za-z][^\]\[]*)\]")
RE_THIS_ROW = re.compile(r"(\w+)\[\[#This Row\],\[([^\]\[]+)\]\]")


def check_refs(wb, tables):
    bad = seen = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                f = cell.value
                if not isinstance(f, str) or not f.startswith("="):
                    continue
                owner = None
                for t in tables.values():
                    if t.sheet == ws.title and t.r1 <= cell.row <= t.r2:
                        owner = t
                for m in RE_THIS_ROW.finditer(f):
                    seen += 1
                    tname, col = m.group(1), m.group(2)
                    t = tables.get(tname)
                    if t is None:
                        fail(f"{ws.title}!{cell.coordinate}: unknown table {tname!r}")
                        bad += 1
                    elif col not in t.cols:
                        fail(f"{ws.title}!{cell.coordinate}: unknown column {col!r} in {tname}")
                        bad += 1
                f2 = RE_THIS_ROW.sub("X", f)
                for rx in (RE_AT_BRACKET, RE_AT_PLAIN):
                    for m in rx.finditer(f2):
                        seen += 1
                        tname, col = m.group(1), m.group(2)
                        t = tables.get(tname) if tname else owner
                        if t is None:
                            fail(f"{ws.title}!{cell.coordinate}: [@...] outside any table")
                            bad += 1
                        elif col not in t.cols:
                            fail(f"{ws.title}!{cell.coordinate}: unknown column {col!r} in {t.name}")
                            bad += 1
                stripped = RE_AT_BRACKET.sub("X", RE_AT_PLAIN.sub("X", f2))
                for m in RE_WHOLE_ANY.finditer(stripped):
                    tname, col = m.group(1), m.group(2)
                    t = tables.get(tname) if tname else owner
                    if tname and tname not in tables:
                        continue
                    seen += 1
                    if t is None:
                        fail(f"{ws.title}!{cell.coordinate}: bare [{col}] outside any table")
                        bad += 1
                    elif col not in t.cols:
                        fail(f"{ws.title}!{cell.coordinate}: unknown column {col!r} in {t.name}")
                        bad += 1
    if bad == 0:
        ok(f"{seen} structured references all resolve to real table columns")
    return bad == 0


def check_tables(wb, tables):
    bad = 0
    for t in tables.values():
        ws = wb[t.sheet]
        if t.c2 - t.c1 + 1 != len(t.cols):
            fail(f"table {t.name}: ref spans {t.c2 - t.c1 + 1} columns but has {len(t.cols)} column defs")
            bad += 1
        for j, name in enumerate(t.cols):
            cellv = ws.cell(t.hdr, t.c1 + j).value
            if cellv != name:
                fail(f"table {t.name}: header cell {get_column_letter(t.c1 + j)}{t.hdr} "
                     f"says {cellv!r} but column is named {name!r} -- Excel repairs this")
                bad += 1
        seen_names = set()
        for name in t.cols:
            if name in seen_names:
                fail(f"table {t.name}: duplicate column name {name!r}")
                bad += 1
            seen_names.add(name)
    shorthand = 0
    for ws in wb.worksheets:
        for tobj in ws._tables.values():
            for c in tobj.tableColumns:
                if c.calculatedColumnFormula:
                    txt = c.calculatedColumnFormula.attr_text
                    t2 = RE_THIS_ROW.sub("X", txt)
                    if "[@" in t2 or re.search(r"(?<![\w\]])\[[A-Za-z]", t2):
                        fail(f"table {tobj.name} column {c.name!r}: stored formula uses "
                             f"structured-ref shorthand -- Excel repairs this: {txt[:80]}")
                        shorthand += 1
        for row in ws.iter_rows():
            for cell in row:
                f = cell.value
                if not isinstance(f, str) or not f.startswith("="):
                    continue
                t2 = RE_THIS_ROW.sub("X", f)
                t2 = re.sub(r'"[^"]*"', '""', t2)
                if "[@" in t2 or re.search(r"(?<![\w\]])\[[A-Za-z]", t2):
                    fail(f"{ws.title}!{cell.coordinate}: cell formula uses structured-ref "
                         f"shorthand -- Excel repairs this: {f[:80]}")
                    shorthand += 1
    if bad == 0 and shorthand == 0:
        ok(f"{len(tables)} tables structurally sound (headers match column names, "
           f"no shorthand structured refs)")
    return bad + shorthand == 0


def check_names(wb):
    defined = set(wb.defined_names)
    for ws in wb.worksheets:
        defined |= set(ws.defined_names)
    used = set()
    tables = set(load_tables(wb))
    funcs = re.compile(r"\b([A-Z][A-Z0-9_.]{1,20})\s*\(")
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                f = cell.value
                if not isinstance(f, str) or not f.startswith("="):
                    continue
                body = re.sub(r'"[^"]*"', '""', f)
                body = re.sub(r"\[[^\[\]]*\]", "", body)
                body = re.sub(r"\[[^\[\]]*\]", "", body)
                body = body.replace("@", "")
                body = re.sub(r"'[^']*'!", "SHEET!", body)
                fn = set(funcs.findall(body))
                for tok in re.findall(r"(?<![!$:\w.])([A-Za-z_][A-Za-z0-9_.]*)(?![\w(!])", body):
                    if tok in fn or tok in tables:
                        continue
                    if re.fullmatch(r"[A-Z]{1,3}\d+", tok):
                        continue
                    if tok in ("TRUE", "FALSE"):
                        continue
                    used.add(tok)
    missing = sorted(used - defined)
    if missing:
        fail(f"formulas reference undefined names: {missing}")
    else:
        ok(f"all {len(used)} referenced names are defined")
    return not missing


FUTURE = {"RANK.EQ", "RANK.AVG", "IFS", "TEXTJOIN", "CONCAT", "MAXIFS", "MINIFS",
          "XLOOKUP", "FILTER", "SORT", "UNIQUE", "SEQUENCE", "SWITCH", "XMATCH", "LET"}


def check_functions(wb):
    funcs = re.compile(r"\b([A-Z][A-Z0-9_.]{1,20})\s*\(")
    used = set()
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                f = cell.value
                if isinstance(f, str) and f.startswith("="):
                    used |= set(funcs.findall(re.sub(r'"[^"]*"', '""', f)))
    bad = sorted(used & FUTURE)
    if bad:
        fail(f"functions needing the _xlfn. prefix are written unprefixed: {bad}")
    else:
        ok(f"all {len(used)} functions used are Excel 2007-era (no _xlfn. prefix needed)")
    print("        functions used:", ", ".join(sorted(used)))
    return not bad


def check_balance(wb):
    bad = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                f = cell.value
                if not isinstance(f, str) or not f.startswith("="):
                    continue
                if f.count('"') % 2:
                    fail(f"{ws.title}!{cell.coordinate}: unbalanced quotes")
                    bad += 1
                body = re.sub(r'"[^"]*"', "", f)
                if body.count("(") != body.count(")"):
                    fail(f"{ws.title}!{cell.coordinate}: unbalanced parentheses")
                    bad += 1
                if body.count("[") != body.count("]"):
                    fail(f"{ws.title}!{cell.coordinate}: unbalanced brackets")
                    bad += 1
    if not bad:
        ok("every formula is balanced (quotes, parentheses, brackets)")
    return bad == 0


# ------------------------------------------------------------ sample data
VAL_DATE = date(2026, 6, 30)

TERMS = []   # (loc, eff, exp, carrier, retention, premium, exposure)
for loc, ret, prem, expo in [("WC", 250000, 1200000, 5200),
                             ("GL", 100000, 640000, 88000),
                             ("AL", 50000, 310000, 410)]:
    for k in range(N_TERMS):
        TERMS.append((loc, date(2020 + k, 7, 1), date(2021 + k, 7, 1),
                      f"Carrier {loc}", ret + 10000 * k, prem + 25000 * k, expo + 100 * k))

# per-LOC settings: (loc, go-forward exposure, band tops 1..7) -- AL deliberately absent
SETTINGS = [
    ("WC", 5900, [100000, 150000, 250000, 350000, 500000, 750000, 1000000]),
    ("GL", 91000, [100000, 250000, 500000, None, None, None, None]),
]


def make_sample():
    rnd_state = [987654]

    def rnd():
        rnd_state[0] = (1103515245 * rnd_state[0] + 12345) % (2 ** 31)
        return rnd_state[0] / (2 ** 31)

    state_pool = ["TX", "CA", "New York", "FLORIDA", "IL", "Georgia", "OH", "PA"]
    loc_text = {"WC": ["Workers Compensation", "WC - WORKERS COMP", "COMPENSATION COVERAGES"],
                "GL": ["General Liability", "MOD GL", "GL PRODUCTS"],
                "AL": ["BUA", "COMMERCIAL AUTO", "BUSINESS AUTO LIABILITY"]}
    status_text = ["Open", "CLOSED", "Notice Only", "PENDING", "clsd", "RE-OPENED", ""]

    cur, pri = [], []
    for i in range(N_CLAIMS):
        loc = ["WC", "GL", "AL"][int(rnd() * 3)]
        k = int(rnd() * N_TERMS)
        eff = date(2020 + k, 7, 1)
        dol = eff + timedelta(days=int(rnd() * 364))
        st = status_text[int(rnd() * len(status_text))]
        paid = round(rnd() * 180000, 0)
        osr = round(rnd() * 260000, 0)
        stu = st.strip().upper()
        if stu in ("CLOSED", "CLSD", "NOTICE ONLY"):
            osr = 0
        if st == "" and rnd() < 0.5:
            osr = 0
        cid = f"CLM-{i+1:04d}"
        rows = [[cid, loc_text[loc][int(rnd() * 3)], dol, st,
                 state_pool[int(rnd() * len(state_pool))], f"Claimant {i+1}",
                 f"Description of loss {i+1}", paid, osr, paid + osr, "", ""]]
        if rnd() < 0.25:      # split claim: a second component row, same DOL
            p2 = round(rnd() * 60000, 0)
            rows.append([cid, rows[0][1], dol, st, rows[0][4], f"Claimant {i+1}",
                         f"Description of loss {i+1} (expense)", p2, 0, p2, "", ""])
        cur.extend(rows)
        if rnd() < 0.8:
            for r0 in rows:
                p = list(r0)
                factor = 0.4 + rnd() * 0.6
                p[7] = round(r0[7] * factor, 0)
                p[8] = round(r0[8] * factor + (2000 if rnd() < 0.5 else 0), 0)
                p[9] = p[7] + p[8]
                pri.append(p)
    pri.append(["CLM-GONE-1", "Workers Compensation", date(2021, 8, 15), "Open",
                "TX", "Ghost", "dropped from current run", 500, 1500, 2000, "", ""])
    cur.append(["CLM-BAD-1", "Inland Marine Cargo", date(2010, 1, 1), "Open", "TX",
                "Bad Row", "unmapped and unmatched", 100, 200, 300, "", ""])
    return TERMS, cur, pri


# --------------------------------------------- rewrite structured refs to A1
def a1_rewrite(wb, tables):
    n = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                f = cell.value
                if not isinstance(f, str) or not f.startswith("="):
                    continue
                owner = None
                for t in tables.values():
                    if t.sheet == ws.title and t.r1 <= cell.row <= t.r2:
                        owner = t

                def this_row(m):
                    t = tables.get(m.group(1)) if m.group(1) else owner
                    return f"${t.letter(m.group(2))}{cell.row}"

                def this_row_q(m):
                    t = tables.get(m.group(1))
                    if t is None or m.group(2) not in t.cols:
                        return m.group(0)
                    return f"${t.letter(m.group(2))}{cell.row}"

                def whole(m):
                    t = tables.get(m.group(1)) if m.group(1) else owner
                    if t is None or m.group(2) not in t.cols:
                        return m.group(0)
                    return (m.group(1) and "" or "") + t.whole(m.group(2)) \
                        if not m.group(1) else t.whole(m.group(2))

                g = RE_THIS_ROW.sub(this_row_q, f)
                g = RE_AT_BRACKET.sub(this_row, g)
                g = RE_AT_PLAIN.sub(this_row, g)
                g = RE_WHOLE_ANY.sub(whole, g)
                if g != f:
                    cell.value = g
                    n += 1
    print(f"        rewrote {n} formulas to A1 style")


def expand_tables(wb, tables, terms, cur, pri):
    def grow(tbl_name, data, raw_width):
        t = tables[tbl_name]
        ws = wb[t.sheet]
        proto = {c: ws.cell(t.r1, c).value for c in range(t.c1, t.c2 + 1)}
        for i, rowdata in enumerate(data):
            r = t.r1 + i
            for j, v in enumerate(rowdata):
                ws.cell(r, t.c1 + j).value = (v if v != "" else None)
            for c in range(t.c1 + raw_width, t.c2 + 1):
                f = proto[c]
                if isinstance(f, str) and f.startswith("="):
                    ws.cell(r, c).value = re.sub(
                        r"(\$[A-Z]+)" + str(t.r1) + r"(?!\d)",
                        lambda m: m.group(1) + str(r), f)
        t.r2 = t.r1 + len(data) - 1

    t = tables["PolicyTerms"]
    ws = wb[t.sheet]
    for i, (loc, eff, exp, carrier, ret, prem, expo) in enumerate(terms):
        r = t.r1 + i
        ws.cell(r, t.colnum("LOC")).value = loc
        ws.cell(r, t.colnum("Effective")).value = eff
        ws.cell(r, t.colnum("Carrier")).value = carrier
        ws.cell(r, t.colnum("Retention")).value = ret
        ws.cell(r, t.colnum("Premium")).value = prem
        ws.cell(r, t.colnum("Exposure")).value = expo

    t = tables["LOCSettings"]
    ws = wb[t.sheet]
    for i, (loc, gofwd, bands) in enumerate(SETTINGS):
        r = t.r1 + i
        ws.cell(r, t.colnum("LOC")).value = loc
        ws.cell(r, t.colnum("Go-Forward Exposure")).value = gofwd
        for k, b in enumerate(bands, start=1):
            if b is not None:
                ws.cell(r, t.colnum(f"Band {k}")).value = b

    grow("CurrentYear", cur, RAW_N)
    grow("PriorYear", pri, RAW_N)


def recalc():
    out = os.path.join(TMP, "out")
    subprocess.run(["rm", "-rf", out])
    r = subprocess.run(
        ["soffice", "--headless", "--norestore",
         "-env:UserInstallation=file:///tmp/lsw_verify/profile",
         "--convert-to", "xlsx", "--outdir", out, TEST],
        capture_output=True, text=True, timeout=600)
    path = os.path.join(out, "test.xlsx")
    if not os.path.exists(path):
        fail("LibreOffice failed to recalculate: " + r.stderr[-400:])
        sys.exit(1)
    return openpyxl.load_workbook(path, data_only=True)


# --------------------------------------------------------- expected results
LOC_MAP_PY, STATUS_MAP_PY, STATE_MAP_PY, LDF_PY = {}, {}, {}, {}


def load_maps(wb):
    ws = wb["Lists"]
    for r in range(6, 200):
        raw, code = ws.cell(r, 4).value, ws.cell(r, 5).value
        if raw:
            LOC_MAP_PY[str(raw).strip().upper()] = code
        raw, std = ws.cell(r, 7).value, ws.cell(r, 8).value
        if raw:
            STATUS_MAP_PY[str(raw).strip().upper()] = std
        raw, code = ws.cell(r, 10).value, ws.cell(r, 11).value
        if raw:
            STATE_MAP_PY[str(raw).strip().upper()] = code
    for loc, months, paid, inc in D2025["ldf"]:
        LDF_PY[(loc, int(months))] = (round(paid, 4), round(inc, 4))


def map_loc(text):
    return LOC_MAP_PY.get(str(text).strip().upper(), "UNMAPPED")


def map_status(text, osr):
    k = str(text).strip().upper()
    if k in STATUS_MAP_PY:
        return STATUS_MAP_PY[k]
    return "Open" if (osr or 0) > 0 else "Closed"


def map_state(text):
    t = str(text).strip().upper()
    if len(t) == 2:
        return t
    return STATE_MAP_PY.get(t, "OTH")


def layer_tops(loc):
    cfg = {s[0]: s for s in SETTINGS}
    if loc not in cfg:
        return None
    bands = cfg[loc][2]
    tops, prev = [], 0
    first = bands[0] if bands[0] and bands[0] > 0 else None
    tops.append(first if first is not None else 1e15)
    prev = tops[0]
    for b in bands[1:]:
        t = b if (b is not None and b > prev) else prev
        tops.append(t)
        prev = t
    return tops


class Model:
    def __init__(self, terms, cur, pri, sel_loc="WC"):
        self.terms = terms
        self.sel = sel_loc
        self.cur_rows = [self.enrich(r) for r in cur]
        self.pri_rows = [self.enrich(r) for r in pri]
        self.cur_claims = self.group(self.cur_rows)
        self.pri_claims = self.group(self.pri_rows)
        pk = {c["key"] for c in self.pri_claims}
        ck = {c["key"] for c in self.cur_claims}
        for c in self.cur_claims:
            c["new"] = 1 if c["key"] not in pk else 0
            c["prior_inc"] = sum(p["inc"] for p in self.pri_rows if p["key"] == c["key"])
            c["chg"] = c["inc"] - c["prior_inc"]
        self.dropped = sum(1 for c in self.pri_claims if c["key"] not in ck)

    def enrich(self, r):
        cid, cov, dol, st, state, clmt, desc, paid, osr, inc_raw, f1, f2 = r
        loc = map_loc(cov)
        matches = [i for i, t in enumerate(self.terms)
                   if t[0] == loc and t[1] <= dol < t[2]]
        term = matches[0] if len(matches) == 1 else None
        std = map_status(st, osr)
        inc = inc_raw if inc_raw != "" and inc_raw is not None else paid + osr
        t = self.terms[term] if term is not None else None
        return dict(id=cid, loc=loc, dol=dol, std=std, state=map_state(state),
                    paid=paid, osr=osr, inc=inc, term=term,
                    eff=(t[1] if t else None), ret=(t[4] if t else None),
                    key=f"{cid}|{loc}")

    def group(self, rows):
        claims, order = {}, []
        for e in rows:
            if e["key"] not in claims:
                claims[e["key"]] = dict(e)
                claims[e["key"]]["open"] = 0
                claims[e["key"]]["paid"] = 0
                claims[e["key"]]["osr"] = 0
                claims[e["key"]]["inc"] = 0
                order.append(e["key"])
            c = claims[e["key"]]
            c["paid"] += e["paid"]
            c["osr"] += e["osr"]
            c["inc"] += e["inc"]
            if e["std"] == "Open":
                c["open"] = 1
        out = [claims[k] for k in order]
        for c in out:
            c["std"] = "Open" if c["open"] else "Closed"
            tops = layer_tops(c["loc"])
            if tops is None:
                c["layers"] = [c["inc"]] + [0] * 7
            else:
                lay = [min(c["inc"], tops[0])]
                for k in range(1, 7):
                    lay.append(min(c["inc"], tops[k]) - min(c["inc"], tops[k - 1]))
                lay.append(c["inc"] - min(c["inc"], tops[6]))
                c["layers"] = lay
            ret = c["ret"]
            c["retained"] = min(c["inc"], ret) if ret is not None else c["inc"]
            c["excess"] = max(0, c["inc"] - ret) if ret is not None else 0
            c["over"] = 1 if (ret is not None and c["inc"] > ret) else 0
        return out

    def scope_claims(self):
        return [c for c in self.cur_claims if c["loc"] == self.sel]

    def scope_rows(self):
        return [e for e in self.cur_rows if e["loc"] == self.sel]

    def summary_row(self, eff):
        cl = [c for c in self.scope_claims() if c["eff"] == eff]
        rows = [e for e in self.scope_rows() if e["eff"] == eff]
        return dict(
            n=len(cl),
            open=sum(c["open"] for c in cl),
            closed=sum(1 - c["open"] for c in cl),
            cwp=sum(1 for c in cl if not c["open"] and c["paid"] > 0),
            zpc=sum(1 for c in cl if not c["open"] and c["paid"] <= 0),
            paid=sum(e["paid"] for e in rows),
            osr=sum(e["osr"] for e in rows),
            inc=sum(e["inc"] for e in rows),
            retained=sum(c["retained"] for c in cl),
            excess=sum(c["excess"] for c in cl),
            layers=[sum(c["layers"][k] for c in cl) for k in range(8)],
        )

    def projection_row(self, t):
        loc, eff, exp, carrier, ret, prem, expo = t
        s = self.summary_row(eff)
        days = 0 if VAL_DATE <= eff else (min(VAL_DATE, exp) - eff).days
        ann = s["inc"] * 365 / days if days else None
        months = None if VAL_DATE < eff else min(360, (VAL_DATE.year - eff.year) * 12
                                                 + VAL_DATE.month - eff.month)
        pl, il = LDF_PY.get((loc, max(1, months)), (1, 1)) if months is not None else (None, None)
        gofwd = {x[0]: x[1] for x in SETTINGS}.get(loc)
        rate = s["inc"] / expo
        return dict(days=days, ann=ann, months=months, pldf=pl, ildf=il,
                    ult_paid=s["paid"] * pl, ult_inc=s["inc"] * il,
                    rate=rate, dev_rate=s["inc"] * il / expo,
                    gofwd=gofwd, adj=(rate * gofwd if gofwd else None))

    def top_by(self, keyfn, filt=lambda c: True, n=30):
        pool = [c for c in self.scope_claims() if filt(c)]
        pool.sort(key=keyfn, reverse=True)
        return pool[:n]


def approx(a, b, tol=0.51):
    try:
        return abs(float(a) - float(b)) <= tol
    except (TypeError, ValueError):
        return a == b


def compare(tag, got, want, tol=0.51):
    if approx(got, want, tol):
        return True
    fail(f"{tag}: workbook={got!r} expected={want!r}")
    return False


def find_check_row(res, label):
    ws = res["Data Checks"]
    for r in range(5, 60):
        if ws.cell(r, 2).value == label:
            return r
    return None


def check_results(res, model, terms):
    sm = res["Summary"]
    sel_terms = sorted([t for t in terms if t[0] == model.sel], key=lambda t: t[1])
    all_ok = True
    for i, t in enumerate(sel_terms):
        exp = model.summary_row(t[1])
        r = GRID_TOP + i
        for col, key in [("F", "n"), ("G", "open"), ("H", "closed"), ("I", "cwp"),
                         ("J", "zpc"), ("K", "paid"), ("L", "osr"), ("M", "inc"),
                         ("Q", "retained"), ("R", "excess")]:
            all_ok &= compare(f"Summary {col}{r} ({key}, {t[1]})", sm[f"{col}{r}"].value, exp[key])
    tot = {k: sum(model.summary_row(t[1])[k] for t in sel_terms)
           for k in ("n", "paid", "osr", "inc", "retained", "excess")}
    for col, key in [("F", "n"), ("K", "paid"), ("L", "osr"), ("M", "inc"),
                     ("Q", "retained"), ("R", "excess")]:
        all_ok &= compare(f"Summary total {col}{GRID_TOT}", sm[f"{col}{GRID_TOT}"].value, tot[key])
    tie = sum(e["inc"] for e in model.scope_rows())
    all_ok &= compare("Summary tie-back F26", sm["F26"].value, tie)

    dv = res["Development"]
    for i, t in enumerate(sel_terms):
        r = GRID_TOP + i
        cur_inc = model.summary_row(t[1])["inc"]
        pri_rows = [p for p in model.pri_rows if p["loc"] == model.sel and p["eff"] == t[1]]
        pri_cl = [c for c in model.pri_claims if c["loc"] == model.sel and c["eff"] == t[1]]
        pri_inc = sum(p["inc"] for p in pri_rows)
        all_ok &= compare(f"Development B{r}", dv[f"B{r}"].value, cur_inc)
        all_ok &= compare(f"Development C{r}", dv[f"C{r}"].value, pri_inc)
        all_ok &= compare(f"Development M{r} prior claims", dv[f"M{r}"].value, len(pri_cl))
        all_ok &= compare(f"Development P{r} prior open", dv[f"P{r}"].value,
                          sum(c["open"] for c in pri_cl))

    pj = res["Projection"]
    for i, t in enumerate(sel_terms):
        r = GRID_TOP + i
        e = model.projection_row(t)
        all_ok &= compare(f"Projection E{r} days", pj[f"E{r}"].value, e["days"])
        all_ok &= compare(f"Projection F{r} annualized", pj[f"F{r}"].value, e["ann"], tol=1.0)
        all_ok &= compare(f"Projection G{r} months", pj[f"G{r}"].value, e["months"])
        all_ok &= compare(f"Projection H{r} paid ldf", pj[f"H{r}"].value, e["pldf"], tol=0.001)
        all_ok &= compare(f"Projection I{r} inc ldf", pj[f"I{r}"].value, e["ildf"], tol=0.001)
        all_ok &= compare(f"Projection J{r} ult paid", pj[f"J{r}"].value, e["ult_paid"], tol=2.0)
        all_ok &= compare(f"Projection K{r} ult inc", pj[f"K{r}"].value, e["ult_inc"], tol=2.0)
        all_ok &= compare(f"Projection L{r} rate", pj[f"L{r}"].value, e["rate"], tol=0.01)
        all_ok &= compare(f"Projection N{r} gofwd", pj[f"N{r}"].value, e["gofwd"])
        all_ok &= compare(f"Projection O{r} exp-adj", pj[f"O{r}"].value, e["adj"], tol=2.0)

    st_ws = res["Stratification"]
    for i, t in enumerate(sel_terms):
        r = GRID_TOP + i
        exp = model.summary_row(t[1])
        for k in range(8):
            all_ok &= compare(f"Stratification {get_column_letter(2+k)}{r} layer {k+1}",
                              st_ws.cell(r, 2 + k).value, exp["layers"][k])
        all_ok &= compare(f"Stratification K{r} check", st_ws[f"K{r}"].value, 0)

    ll = res["Large Losses"]
    want = model.top_by(lambda c: c["inc"])
    for i, c in enumerate(want[:10]):
        r = GRID_TOP + i
        all_ok &= compare(f"Large Losses B{r} id", ll[f"B{r}"].value, c["id"], tol=0)
        all_ok &= compare(f"Large Losses K{r} inc", ll[f"K{r}"].value, c["inc"])
        all_ok &= compare(f"Large Losses E{r} status", ll[f"E{r}"].value, c["std"], tol=0)

    nc = res["New Claims"]
    want = model.top_by(lambda c: c["inc"], filt=lambda c: c["new"] == 1)
    for i, c in enumerate(want[:5]):
        r = GRID_TOP + i
        all_ok &= compare(f"New Claims B{r} id", nc[f"B{r}"].value, c["id"], tol=0)

    ad = res["Adverse Development"]
    want = model.top_by(lambda c: c["chg"])
    for i, c in enumerate(want[:5]):
        r = GRID_TOP + i
        all_ok &= compare(f"Adverse Dev B{r} id", ad[f"B{r}"].value, c["id"], tol=0)
        all_ok &= compare(f"Adverse Dev M{r} chg", ad[f"M{r}"].value, c["chg"])

    orr = res["Over Retention"]
    want = model.top_by(lambda c: c["inc"], filt=lambda c: c["over"] == 1)
    for i, c in enumerate(want[:5]):
        r = GRID_TOP + i
        all_ok &= compare(f"Over Retention B{r} id", orr[f"B{r}"].value, c["id"], tol=0)

    stt = res["State"]
    by_state = {}
    for c in model.scope_claims():
        d = by_state.setdefault(c["state"], [0, 0.0])
        d[0] += 1
    for e in model.scope_rows():
        by_state.setdefault(e["state"], [0, 0.0])[1] += e["inc"]
    for i in range(51):
        r = GRID_TOP + i
        code = stt[f"A{r}"].value
        n, inc = by_state.get(code, (0, 0.0))
        all_ok &= compare(f"State {code} B{r}", stt[f"B{r}"].value, n)
        all_ok &= compare(f"State {code} C{r}", stt[f"C{r}"].value, inc)

    checks = {
        "Rows in the current loss run": len(model.cur_rows),
        "Distinct claims in the current run": len(model.cur_claims),
        "Claims spanning more than one pasted row":
            sum(1 for c in model.cur_claims
                if sum(1 for e in model.cur_rows if e["key"] == c["key"]) > 1),
        "Coverage description could not be mapped to a line":
            sum(1 for e in model.cur_rows if e["loc"] == "UNMAPPED"),
        "Claims that fall outside every policy term entered":
            sum(1 for e in model.cur_rows if e["loc"] not in ("", "UNMAPPED")
                and e["term"] is None),
        "Prior-valuation claims missing from the current run": model.dropped,
        "Selected line has no stratification bands configured": 0,
        "Selected line has no LDF factors": 0,
        "Stratification layers tie back to total incurred": 0,
        "Selected line: incurred on the exhibits vs incurred in the loss run": 0,
    }
    for label, want_v in checks.items():
        r = find_check_row(res, label)
        if r is None:
            fail(f"Data Checks: row not found for {label!r}")
            all_ok = False
            continue
        all_ok &= compare(f"Data Checks {r} ({label[:40]})", res["Data Checks"][f"C{r}"].value, want_v)
    return all_ok


def main():
    os.makedirs(TMP, exist_ok=True)
    print("== static checks on the shipped workbook")
    wb = openpyxl.load_workbook(BOOK)
    tables = load_tables(wb)
    check_refs(wb, tables)
    check_tables(wb, tables)
    check_names(wb)
    check_functions(wb)
    check_balance(wb)

    print("== dynamic check: sample data through LibreOffice")
    terms, cur, pri = make_sample()
    load_maps(wb)
    expand_tables(wb, tables, terms, cur, pri)
    a1_rewrite(wb, tables)
    wb.save(TEST)
    res = recalc()

    errs = 0
    for ws in res.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("#") and any(
                        v.startswith(p) for p in ("#REF", "#NAME", "#VALUE", "#DIV", "#NUM", "#NULL")):
                    if errs < 15:
                        print(f"  ERR   {ws.title}!{c.coordinate} = {v}")
                    errs += 1
    if errs:
        fail(f"{errs} error cells after recalculation")
    else:
        ok("no #REF/#NAME/#VALUE/#DIV errors anywhere after recalculation")

    model = Model(terms, cur, pri, sel_loc="WC")
    if check_results(res, model, terms):
        ok("every exhibit matches the independent recomputation")

    print()
    if FAILURES:
        print(f"VERIFY FAILED: {len(FAILURES)} problem(s)")
        sys.exit(1)
    print("VERIFY PASSED")


if __name__ == "__main__":
    main()
