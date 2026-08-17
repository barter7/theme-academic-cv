#!/usr/bin/env python3
"""
Verification harness for "Loss Summary Workbook 2.0.xlsx".

LibreOffice -- the only calculation engine available here -- cannot evaluate
Excel structured table references.  So this script:

  1. loads the built workbook,
  2. checks every structured reference against the real table definitions
     (catches misspelled columns, which would be #REF! in Excel),
  3. rewrites every structured reference into an equivalent A1 range,
  4. expands the loss-run tables and fills them with generated sample claims,
  5. recalculates the result with LibreOffice,
  6. compares the exhibits against totals computed independently in Python.

Step 2 validates the shipped file. Steps 3-6 validate the formula logic.
"""
import os
import re
import subprocess
import sys
from datetime import date, timedelta

import openpyxl
from openpyxl.utils import get_column_letter, quote_sheetname

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
BOOK = os.path.join(ROOT, "Loss Summary Workbook 2.0.xlsx")
TMP = "/tmp/lsw_verify"
TEST = os.path.join(TMP, "test.xlsx")

N_CLAIMS = 140
N_TERMS = 6
FAILURES = []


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
        from openpyxl.utils import column_index_from_string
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


# ------------------------------------------------------- structured-ref regex
RE_AT_BRACKET = re.compile(r"(\w*)\[@\[([^\]\[]+)\]\]")
RE_AT_PLAIN = re.compile(r"(\w*)\[@([^\]\[]+)\]")
RE_WHOLE = re.compile(r"(\w+)\[([A-Za-z][^\]\[]*)\]")


def check_refs(wb, tables):
    """Every structured reference must name a real table and a real column."""
    bad = 0
    seen = 0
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
                for rx in (RE_AT_BRACKET, RE_AT_PLAIN):
                    for m in rx.finditer(f):
                        seen += 1
                        tname, col = m.group(1), m.group(2)
                        t = tables.get(tname) if tname else owner
                        if t is None:
                            fail(f"{ws.title}!{cell.coordinate}: [@...] outside any table -> {m.group(0)}")
                            bad += 1
                        elif col not in t.cols:
                            fail(f"{ws.title}!{cell.coordinate}: unknown column {col!r} in {t.name}")
                            bad += 1
                stripped = RE_AT_BRACKET.sub("X", RE_AT_PLAIN.sub("X", f))
                for m in RE_WHOLE.finditer(stripped):
                    seen += 1
                    tname, col = m.group(1), m.group(2)
                    if tname not in tables:
                        continue          # e.g. FUNC[...] never occurs; skip unknown
                    if col not in tables[tname].cols:
                        fail(f"{ws.title}!{cell.coordinate}: unknown column {col!r} in {tname}")
                        bad += 1
    if bad == 0:
        ok(f"{seen} structured references all resolve to real table columns")
    return bad == 0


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
          "XLOOKUP", "FILTER", "SORT", "UNIQUE", "SEQUENCE", "SWITCH", "STDEV.P",
          "STDEV.S", "VAR.P", "NORM.DIST", "PERCENTILE.INC", "IFERROR.X"}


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
def make_sample():
    """Deterministic pseudo-random claims spanning 3 LOCs and 6 terms."""
    rnd_state = [12345]

    def rnd():
        rnd_state[0] = (1103515245 * rnd_state[0] + 12345) % (2 ** 31)
        return rnd_state[0] / (2 ** 31)

    terms = []   # (loc, eff, exp, carrier, retention, premium, exposure)
    for loc, ret, prem, expo in [("WC", 250000, 1200000, 5200),
                                 ("GL", 100000, 640000, 88000),
                                 ("AL", 50000, 310000, 410)]:
        for k in range(N_TERMS):
            eff = date(2020 + k, 7, 1)
            exp = date(2021 + k, 7, 1)
            terms.append((loc, eff, exp, f"Carrier {loc}", ret + 10000 * k,
                          prem + 25000 * k, expo + 100 * k))

    states = ["TX", "CA", "NY", "FL", "IL", "GA", "OH", "PA"]
    loc_text = {"WC": ["Workers Compensation", "WC", "WORK COMP"],
                "GL": ["General Liability", "CGL", "GL"],
                "AL": ["Auto Liability", "COMMERCIAL AUTO", "AL"]}
    status_text = ["Open", "CLOSED", "Closed w/pay", "PENDING", "closed no pay", "REOPENED"]

    cur, pri = [], []
    for i in range(N_CLAIMS):
        loc = ["WC", "GL", "AL"][int(rnd() * 3)]
        k = int(rnd() * N_TERMS)
        eff = date(2020 + k, 7, 1)
        dol = eff + timedelta(days=int(rnd() * 364))
        st = status_text[int(rnd() * len(status_text))]
        paid = round(rnd() * 180000, 0)
        osr = 0 if st.upper().startswith("C") or st.upper() in ("CLOSED NO PAY",) else round(rnd() * 260000, 0)
        if "no pay" in st.lower():
            paid = 0
        inc = paid + osr
        row = [f"CLM-{i+1:04d}", loc_text[loc][int(rnd() * 3)], dol, st,
               states[int(rnd() * len(states))], f"Claimant {i+1}",
               f"Description of loss {i+1}", paid, osr, inc]
        cur.append(row)
        if rnd() < 0.8:      # 80% of claims existed at the prior valuation
            p = row.copy()
            factor = 0.4 + rnd() * 0.6
            p[7] = round(paid * factor, 0)
            p[8] = round(osr * factor + (2000 if rnd() < 0.5 else 0), 0)
            p[9] = p[7] + p[8]
            pri.append(p)
    # some prior claims later vanish from the current run
    pri.append(["CLM-GONE-1", "Workers Compensation", date(2021, 8, 15), "Open",
                "TX", "Ghost", "dropped from current run", 500, 1500, 2000])
    # one deliberately dirty current row: unmapped coverage + outside all terms
    cur.append(["CLM-BAD-1", "Inland Marine", date(2010, 1, 1), "Open", "TX",
                "Bad Row", "unmapped and unmatched", 100, 200, 300])
    return terms, cur, pri


# --------------------------------------------- rewrite structured refs to A1
def a1_rewrite(wb, tables):
    """Rewrite table references into absolute A1 ranges LibreOffice understands."""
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

                def whole(m):
                    t = tables.get(m.group(1))
                    if t is None or m.group(2) not in t.cols:
                        return m.group(0)
                    return t.whole(m.group(2))

                g = RE_AT_BRACKET.sub(this_row, f)
                g = RE_AT_PLAIN.sub(this_row, g)
                g = RE_WHOLE.sub(whole, g)
                if g != f:
                    cell.value = g
                    n += 1
    print(f"        rewrote {n} formulas to A1 style")


def expand_tables(wb, tables, terms, cur, pri):
    """Grow the loss tables, fill sample data, replicate calculated columns."""
    def grow(tbl_name, data, raw_width):
        t = tables[tbl_name]
        ws = wb[t.sheet]
        need = len(data) + 1                       # header + rows
        # capture formulas of first data row before writing anything
        proto = {c: ws.cell(t.r1, c).value for c in range(t.c1, t.c2 + 1)}
        for i, rowdata in enumerate(data):
            r = t.r1 + i
            for j, v in enumerate(rowdata):
                ws.cell(r, t.c1 + j).value = v
            for c in range(t.c1 + raw_width, t.c2 + 1):
                f = proto[c]
                if isinstance(f, str) and f.startswith("="):
                    ws.cell(r, c).value = re.sub(
                        r"(\$[A-Z]+)" + str(t.r1) + r"(?!\d)",
                        lambda m: m.group(1) + str(r), f)
        t.r2 = t.r1 + len(data) - 1

    # policy terms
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

    grow("CurrentYear", cur, 10)
    grow("PriorYear", pri, 10)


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
LOC_MAP_PY = {}
STATUS_MAP_PY = {}


def load_maps(wb):
    ws = wb["Lists"]
    for r in range(6, 200):
        raw, code = ws.cell(r, 4).value, ws.cell(r, 5).value
        if raw:
            LOC_MAP_PY[str(raw).strip().upper()] = code
        raw, std = ws.cell(r, 7).value, ws.cell(r, 8).value
        if raw:
            STATUS_MAP_PY[str(raw).strip().upper()] = std


def map_loc(text):
    return LOC_MAP_PY.get(str(text).strip().upper(), "UNMAPPED")


def map_status(text):
    k = str(text).strip().upper()
    if k in STATUS_MAP_PY:
        return STATUS_MAP_PY[k]
    return "Closed" if k.startswith("C") else "Open"


class Model:
    """Independent recomputation of every exhibit, straight from the sample data."""

    def __init__(self, terms, cur, pri, sel_loc="WC"):
        self.terms = terms
        self.sel = sel_loc
        self.cur = [self.enrich(r) for r in cur]
        pri_keys = {}
        self.pri = []
        for r in pri:
            e = self.enrich(r)
            self.pri.append(e)
            pri_keys[e["key"]] = pri_keys.get(e["key"], 0) + 1
        cur_keys = {}
        for e in self.cur:
            cur_keys[e["key"]] = cur_keys.get(e["key"], 0) + 1
        for e in self.cur:
            e["in_prior"] = pri_keys.get(e["key"], 0)
            e["prior_inc"] = sum(p["inc"] for p in self.pri if p["key"] == e["key"])
            e["new"] = 1 if e["in_prior"] == 0 else 0
            e["chg"] = e["inc"] - e["prior_inc"]
        for p in self.pri:
            p["dropped"] = 1 if cur_keys.get(p["key"], 0) == 0 else 0

    def enrich(self, r):
        cid, cov, dol, st, state, clmt, desc, paid, osr, inc_raw = r
        loc = map_loc(cov)
        matches = [i for i, t in enumerate(self.terms)
                   if t[0] == loc and t[1] <= dol < t[2]]
        term = matches[0] if len(matches) == 1 else None
        std = map_status(st)
        inc = inc_raw if inc_raw != "" else paid + osr
        t = self.terms[term] if term is not None else None
        ret = t[4] if t else None
        return dict(id=cid, loc=loc, dol=dol, std=std, state=state,
                    paid=paid, osr=osr, inc=inc,
                    term=term, eff=(t[1] if t else None), ret=ret,
                    retained=(min(inc, ret) if ret is not None else inc),
                    excess=(max(0, inc - ret) if ret is not None else 0),
                    over=(1 if (ret is not None and inc > ret) else 0),
                    key=f"{cid}|{loc}")

    def scope(self):
        return [e for e in self.cur if e["loc"] == self.sel]

    def summary_row(self, eff):
        rows = [e for e in self.scope() if e["eff"] == eff]
        return dict(
            n=len(rows),
            open=sum(1 for e in rows if e["std"] == "Open"),
            closed=sum(1 for e in rows if e["std"] == "Closed"),
            cwp=sum(1 for e in rows if e["std"] == "Closed" and e["paid"] > 0),
            zpc=sum(1 for e in rows if e["std"] == "Closed" and e["paid"] <= 0),
            paid=sum(e["paid"] for e in rows),
            osr=sum(e["osr"] for e in rows),
            inc=sum(e["inc"] for e in rows),
            retained=sum(e["retained"] for e in rows),
            excess=sum(e["excess"] for e in rows),
        )

    def top_by(self, keyfn, filt=lambda e: True, n=30):
        pool = [e for e in self.scope() if filt(e)]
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


def check_results(res, model, terms):
    sm = res["Summary"]
    sel_terms = sorted([t for t in terms if t[0] == model.sel], key=lambda t: t[1])
    grid_top = 9
    all_ok = True
    for i, t in enumerate(sel_terms):
        exp = model.summary_row(t[1])
        r = grid_top + i
        for col, key in [("F", "n"), ("G", "open"), ("H", "closed"), ("I", "cwp"),
                         ("J", "zpc"), ("K", "paid"), ("L", "osr"), ("M", "inc"),
                         ("Q", "retained"), ("R", "excess")]:
            all_ok &= compare(f"Summary {col}{r} ({key}, term {t[1]})",
                              sm[f"{col}{r}"].value, exp[key])
        all_ok &= compare(f"Summary C{r} retention", sm[f"C{r}"].value, t[4])
        all_ok &= compare(f"Summary D{r} premium", sm[f"D{r}"].value, t[5])
    tot = {k: sum(model.summary_row(t[1])[k] for t in sel_terms)
           for k in ("n", "paid", "osr", "inc", "retained", "excess")}
    r = grid_top + 15
    for col, key in [("F", "n"), ("K", "paid"), ("L", "osr"), ("M", "inc"),
                     ("Q", "retained"), ("R", "excess")]:
        all_ok &= compare(f"Summary total {col}{r}", sm[f"{col}{r}"].value, tot[key])

    # tie-back: all in-scope incurred equals the grid because every WC claim maps
    tie = sum(e["inc"] for e in model.scope())
    all_ok &= compare("Summary tie-back F26", sm["F26"].value, tie)

    dv = res["Development"]
    for i, t in enumerate(sel_terms):
        r = grid_top + i
        cur_inc = model.summary_row(t[1])["inc"]
        pri_rows = [p for p in model.pri if p["loc"] == model.sel and p["eff"] == t[1]]
        pri_inc = sum(p["inc"] for p in pri_rows)
        all_ok &= compare(f"Development B{r} cur inc", dv[f"B{r}"].value, cur_inc)
        all_ok &= compare(f"Development C{r} prior inc", dv[f"C{r}"].value, pri_inc)
        all_ok &= compare(f"Development D{r} change", dv[f"D{r}"].value, cur_inc - pri_inc)
        all_ok &= compare(f"Development M{r} prior claims", dv[f"M{r}"].value, len(pri_rows))

    ll = res["Large Losses"]
    want = model.top_by(lambda e: e["inc"])
    for i, e in enumerate(want[:10]):
        r = grid_top + i
        all_ok &= compare(f"Large Losses B{r} id", ll[f"B{r}"].value, e["id"], tol=0)
        all_ok &= compare(f"Large Losses K{r} inc", ll[f"K{r}"].value, e["inc"])

    nc = res["New Claims"]
    want = model.top_by(lambda e: e["inc"], filt=lambda e: e["new"] == 1)
    for i, e in enumerate(want[:5]):
        r = grid_top + i
        all_ok &= compare(f"New Claims B{r} id", nc[f"B{r}"].value, e["id"], tol=0)

    ad = res["Adverse Development"]
    want = model.top_by(lambda e: e["chg"])
    for i, e in enumerate(want[:5]):
        r = grid_top + i
        all_ok &= compare(f"Adverse Dev B{r} id", ad[f"B{r}"].value, e["id"], tol=0)
        all_ok &= compare(f"Adverse Dev M{r} chg", ad[f"M{r}"].value, e["chg"])

    orr = res["Over Retention"]
    want = model.top_by(lambda e: e["inc"], filt=lambda e: e["over"] == 1)
    for i, e in enumerate(want[:5]):
        r = grid_top + i
        all_ok &= compare(f"Over Retention B{r} id", orr[f"B{r}"].value, e["id"], tol=0)

    st = res["State"]
    by_state = {}
    for e in model.scope():
        d = by_state.setdefault(e["state"], [0, 0.0])
        d[0] += 1
        d[1] += e["inc"]
    states_col = [st[f"A{grid_top+i}"].value for i in range(51)]
    for i, code in enumerate(states_col):
        r = grid_top + i
        n, inc = by_state.get(code, (0, 0.0))
        all_ok &= compare(f"State {code} count B{r}", st[f"B{r}"].value, n)
        all_ok &= compare(f"State {code} incurred C{r}", st[f"C{r}"].value, inc)

    dc = res["Data Checks"]
    checks = {
        5: len([e for e in model.cur]),                      # current claims
        6: len(model.pri),                                   # prior claims
        8: sum(1 for e in model.cur if e["loc"] == "UNMAPPED"),
        10: sum(1 for e in model.cur if e["loc"] not in ("", "UNMAPPED")
                and e["term"] is None),
        18: sum(p["dropped"] for p in model.pri),
    }
    for r, want_v in checks.items():
        all_ok &= compare(f"Data Checks C{r}", dc[f"C{r}"].value, want_v)
    return all_ok


def main():
    os.makedirs(TMP, exist_ok=True)
    print("== static checks on the shipped workbook")
    wb = openpyxl.load_workbook(BOOK)
    tables = load_tables(wb)
    check_refs(wb, tables)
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

    # scan for calculation errors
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
