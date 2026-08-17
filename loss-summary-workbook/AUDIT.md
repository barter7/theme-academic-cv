# Loss Summary Workbook — process audit

**Scope:** `Loss_Summary_Workbook__1.0_Upload_Template.xlsx` (3 sheets: Data Entry, Loss Input,
Prior Year Losses) and `Loss_Summary_Workbook__1.0_003.pbix` (11 report pages, 5-table model,
built against the 2022.08 Power BI release).

**Requested outcome:** retire the Power BI leg of the process and produce the same exhibits
inside the Excel workbook itself, updating as soon as data is pasted, with no macros.
Delivered as `Loss Summary Workbook 2.0.xlsx` (plus a populated sample copy).

---

## 1. Findings in the current process

### Workflow / architecture

| # | Finding | Impact |
|---|---------|--------|
| 1 | Two files, two applications, one manual hand-off. The PBIX points at a local copy of the upload template, so every user must re-bind the source path before the first refresh, and a stale refresh silently shows the previous client's data. | The "hit or miss" outputs are structural: any mismatch between the file Power BI last saw and the file just edited produces wrong-but-plausible exhibits with no warning. |
| 2 | The PBIX uses **seven custom visuals** (Chiclet Slicer, Histogram, Sunburst, Timeline, Word Cloud, icon pack, plus one unnamed). Custom visuals are version-sensitive, can be blocked by tenant policy, and render differently between Desktop releases. | A second, independent source of "hit or miss" rendering, and a maintenance liability every time Desktop updates. |
| 3 | Outputs live in Power BI, but the consumers of this deliverable work in Excel/PowerPoint. Exporting PBI tables loses formatting; screenshots don't update. | Rework on every engagement; the exhibit formats can't be controlled from the template. |
| 4 | The model was authored in 2022 and hand-maintained since — field names such as `FIlter 2` and `DIfference Open` survive in the published layout. | Sign that measure maintenance is manual and unreviewed. |
| 5 | The upload template carries an MSIP sensitivity label; the PBIX cannot carry it forward. | Classified client loss data flows into an unlabeled artifact. |

### Data Entry sheet

| # | Finding | Impact |
|---|---------|--------|
| 6 | The policy schedule is four **hard-coded blocks of 20 rows** (WC rows 14–33, GL 35–54, AL 56–75, APD 77–96), and every downstream formula addresses those blocks absolutely (`$C$14:$C$33` etc.). | Capped at 4 lines of coverage and 20 policy years forever; adding a line means re-plumbing the template *and* the PBIX. A fifth line (Property, Umbrella, Cyber…) simply cannot be summarized. |
| 7 | Each block cell carries a cascading `IF` chain that reads the cell *below itself* and the header inputs to auto-fill carriers/retentions down the years. | Clever, but any user who types into the block destroys the chain for every row above it, with no visible sign. |
| 8 | Expiration is derived as `DATE(YEAR+1,MONTH,DAY)` — annual terms only. | Short/long terms (mid-term carrier changes, stub periods) can't be represented. |
| 9 | No input validation anywhere on the sheet. | Typos flow straight through to the exhibits. |

### Loss run mapping (the transformations that "happen in Power BI" actually start here)

| # | Finding | Impact |
|---|---------|--------|
| 10 | Line of coverage is inferred from the **first letter** of the carrier's coverage text: `W→WC, G→GL, A→AL, P→APD`, else blank. | *"Property"* is classified as **Auto Physical Damage**. *"Garage Liability"* becomes GL, *"Wind"* becomes WC. Anything else (Umbrella, Cyber, EPL…) maps to blank and vanishes from every exhibit with no trace. |
| 11 | Policy-year assignment uses `LOOKUP(2,1/((eff<=DOL)*(exp>=DOL)))` array formulas over the fixed blocks, **inclusive at both ends**. | Because each year's expiration equals the next year's effective date, a claim dated exactly on the boundary matches two terms and lands in the later one arbitrarily. Claims outside all terms return `""` and are silently excluded. |
| 12 | Status is consumed raw from the carrier (`Open`, `CLOSED`, `Closed w/pay`, `Re-opened`…). | Counts of open/closed claims split across spelling variants. |
| 13 | No reconciliation of `Total Incurred` against `Net Paid + O/S Reserves`, no duplicate-claim detection, no check that dates of loss precede the valuation date, no check that prior-run claims still exist in the current run. | Every one of these is a way the summary is quietly wrong; today they are discoverable only by eye. |

### What Power BI actually adds

Examining the 11 report pages: nine are **plain tables** (`tableEx`) plus slicers; one page is two
shape maps of the US; one page is four standard charts. The model's transformations are joins of
current-to-prior claims and derived flags (New, Greater-than-Retention, differences). None of this
requires a BI engine — it is COUNTIFS/SUMIFS territory — which is why the whole deliverable can
collapse into the workbook.

---

## 2. What was built — `Loss Summary Workbook 2.0.xlsx`

One file. **No macros, no Power Query connections, no external sources, nothing to refresh** —
every exhibit is native Excel formulas and native charts, so the moment a loss run is pasted (or a
selection changes) every sheet is current.

### Page-by-page mapping from the PBIX

| Power BI page | Workbook sheet | Notes |
|---|---|---|
| Loss Summary | **Summary** | Adds severity, loss ratio, loss rate per exposure unit, and a tie-back line proving the grid equals the pasted data. |
| YOY, $, # (3 pages) | **Development** | One sheet: incurred / paid / O/S / claim counts / open counts, current vs prior vs change, with adverse movement in red. |
| Large Losses | **Large Losses** | Top-30, re-ranks automatically with the selection. |
| New Claims | **New Claims** | Claims present now but absent at the prior valuation. |
| YOY Large Losses | **Adverse Development** | Claims ranked by movement in incurred since the prior valuation. |
| Retention | **Over Retention** + retained/excess columns on Summary | Per-claim capping at the term retention (as in the PBIX), not year-total capping. |
| State (2 shape maps + 2 tables) | **State** | All 51 jurisdictions with counts, incurred, % and rank, plus a top-10 bar chart. (A native Excel map chart can be added by hand in one click if the shape-map look is wanted; it is not scriptable.) |
| Graphs (1) & (2) | **Charts** | The four exhibits rebuilt natively: paid vs O/S with claim-count line, average incurred per claim, prior-vs-current incurred, retained vs excess. |
| Slicers on every page | Dropdowns on **Summary** | Line of coverage, claim status, policy year — validated lists, drive every sheet at once. |

### Structural fixes over 1.0

* **Policy schedule is a single table** — any line of coverage, any number of terms (40 rows out
  of the box, extend by dragging), any term length (expiration defaults to +12 months but is
  editable). Exhibits read the table, not fixed addresses.
* **First-letter coverage guessing replaced by an explicit mapping table** (Lists sheet, ~45
  common carrier wordings pre-loaded). Unmapped text is *reported*, never dropped.
* **Status normalization table** (Open/Closed synonyms incl. reopened, denied, incident-only…),
  with a conservative fallback.
* **Half-open term matching** (`effective ≤ DOL < expiration`) so boundary-date claims land in
  exactly one term, and genuine overlaps are flagged instead of resolved arbitrarily.
* **Claim matching across valuations** on Claim ID + line of coverage, driving New Claims,
  Adverse Development and a dropped-claims check.
* **Data Checks sheet: 19 checks** — unmapped coverages, unmatched dates, term overlaps,
  incurred ≠ paid + O/S, negatives, missing/duplicate claim IDs, claims dated after the
  valuation date, blank statuses, prior claims missing from the current run, terms missing
  retention/premium/exposure, duplicate terms, and an exhibits-vs-raw-data tie-back. Each also
  flags the individual claim in a `Data Issues` column on the paste sheet.
* Yellow-cell input convention, instructions parked beside (not above) the paste zones, and a
  Read Me sheet with definitions for every metric.

### Verification performed

A build-and-verify harness ships alongside the workbook (`build/`):

* every one of the 4,005 structured references resolves to a real table column;
* all defined names referenced by formulas exist;
* only Excel-2007-era functions are used (no `_xlfn.` compatibility risk, works in any Excel);
* 141 generated claims across 3 lines and 6 policy years (including deliberately dirty rows)
  were pushed through a recalculation engine, and **every exhibit — the summary grid, both
  development views, all four ranked claim lists, the state table and the data checks — matched
  an independent recomputation of the same data**, with zero error cells anywhere.

---

## 3. On Power Query

Your understanding is correct: everything the PBIX does in its query/model layer *can* be
reproduced with Power Query inside Excel. It was deliberately **not** used for the core path,
for one reason: Power Query output only updates on **Refresh All** — the same "did anyone press
refresh?" failure mode that makes the current PBI outputs hit or miss, just relocated into Excel.
Formula-based exhibits cannot be stale.

Power Query remains the right tool if volumes outgrow formulas (≳5,000 claims per run, where
recalculation gets sluggish) or if loss runs start arriving as files to be ingested rather than
pasted. The workbook is structured so that swap is non-disruptive: the paste sheets are proper
Excel tables, and a query could load into those same tables — every exhibit downstream would keep
working unchanged.

---

## 4. Suggested next steps

1. Pilot 2.0 on one live engagement next to the old process and diff the exhibits.
2. Retire the PBIX once the pilot ties out, or keep it only for the US shape-map visual.
3. Extend the Lists sheet as new carrier wordings appear — that is the only maintenance the
   mapping needs, and it is additive.
4. If a fixed corporate look is required, apply the brand theme/fonts to this template once; as
   a plain .xlsx it will hold formatting through email, SharePoint and copy-paste into decks.
