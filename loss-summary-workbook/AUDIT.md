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

---

# Addendum — review of the 2025 version (`Loss_Summary_Workbook_2025_.xlsm`)

The 2025 file is a substantial, well-directed evolution: it retired Power BI and moved the whole
pipeline into one Excel file, with the transformations in **Power Query** feeding a query table
(`LargeLosses`) and a pivot (`Loss Summary`). Several of its ideas independently confirm the 2.0
design (exact-match lookup tables replacing first-letter inference; a combined upload sheet with
control totals). Everything it added has now been folded into 2.0 — and the pieces of it that were
broken in the live file have been repaired in the process.

## What the 2025 version does

* **Power Query pipeline** (15 queries): trims/upper-cases the pasted run; maps coverage text via
  an exact-match `LOBLookup`; maps status via `StatusLookup` with a reserves-based fallback
  (positive O/S ⇒ Open); maps full state names via `StateLookup`; assigns the policy term by
  expanding every term into one row per day and joining on date of loss; **groups rows by
  LOB + Claim ID** so split claims (medical / indemnity / expense) roll up into one claim;
  appends a stub row per term so empty years still appear; then derives days-active,
  **annualized incurred**, an 8-**layer loss stratification** from per-LOB band tops,
  **go-forward-exposure-adjusted incurred**, undeveloped loss rates, and a Months age column.
* **Exhibits**: a pivot-table Loss Summary by LOB × policy year; a LargeLosses query table; a
  Loss Stratification exhibit; 5 policy blocks on Data Entry (up from 4).
* **One macro** (`SortLargeLosses`): filters the large-loss table by cell highlight color.

## Problems found in the 2025 file as uploaded

| # | Finding | Evidence |
|---|---------|----------|
| 1 | **The refresh problem moved, it didn't go away.** The Loss Summary pivot and LargeLosses query table hold whatever data was loaded at the last Refresh All; the pasted Upload sheet can be newer than every exhibit with no visible warning. | Pivot cache and query table saved with stale values. |
| 2 | **"Valued As Of" flows into the output as zero**, so the `Months` age column computes large negative numbers (−1441 … −1513 in the saved Loss Summary and LargeLosses). | The Data Entry cascading-IF chains returned blank; Power Query typed it as date zero. |
| 3 | **The LDF table is orphaned.** A hidden `LDF` sheet carries a full factor set (WC/AL/GL, ages 1–360 months, paid and incurred) — and nothing in the workbook references it. The development leg was started but never wired up. | No formula, query or pivot uses the LDF sheet. |
| 4 | **The hidden `Summary` narrative sheet is dead** — every formula shows `#REF!` (the sheet it referenced was deleted). It also uses `LET`/`FILTER`/`XMATCH`, which ties the file to Excel 365. | `#REF!` throughout. |
| 5 | **Unconfigured lines silently lose money in the stratification.** In the M code, a LOB with no band row gets nulls replaced by 0 and every layer computes 0 — the claim's incurred appears in no layer. | `Replaced Value1` step + layer logic. |
| 6 | Data Entry still uses fixed 20-row cascading-IF blocks (now 5 of them), annual-only expirations, and no input validation; the day-per-row term expansion in `LOB_All` grows to ~1,800 rows per term and joins on exact date. | Same structural issues as 1.0. |
| 7 | The color-filter macro makes the file an `.xlsm`, which some mail gateways and SharePoint policies block, for a one-line convenience. | `Module1.SortLargeLosses`. |

## What 2.0 absorbed from it (and fixed on the way in)

| 2025 feature | In 2.0 | Notes |
|---|---|---|
| Exact-match LOB / status / state lookup tables | **Lists sheet, seeded with the 2025 tables verbatim** (53 coverage spellings, 28 statuses, 53 state names) plus the broader 2.0 defaults. | Same data, but unmapped values are counted on Data Checks instead of joining to null. |
| Reserves-based status fallback | Adopted: unknown status ⇒ Open if O/S > 0, else Closed. | Replaces the old first-letter fallback. |
| Claim roll-up (group by LOB + Claim ID) | Adopted, formula-based: rows sharing a claim key are summed; the claim is Open if any row is open; counts, rankings, retention and layers all work at claim level. | The 1.0-era "duplicate ID" error check became an informational "claims spanning multiple rows" count. |
| Filter 1 / Filter 2 tag columns | Paste zone is now A:L, matching the 2025 Upload layout exactly; the tags carry through to the claim exhibits. | Replaces the color-highlight macro workflow with a filterable column — no VBA. |
| Upload control totals | Control-totals block beside each paste sheet (rows, distinct claims, date range, paid/O/S/incurred). | |
| Loss stratification | **Stratification sheet**: per-LOC band tops on Data Entry, 8 layers allocated claim-by-claim, by policy year, with dynamic "$250K xs $250K"-style layer labels, a stacked chart, a claims-reaching-layer row, and a tie-out column proving layers sum to total incurred. | A line with no bands reports ground-up in Layer 1 and is flagged — never zeroed out. |
| Annualization / days active | **Projection sheet**: days elapsed to the valuation date (not to "today", which the M code used — the data's age is the valuation date), annualized incurred and annualized loss rates. | |
| Go-forward exposure adjustment | Per-LOC go-forward exposure on Data Entry; Projection restates each year's rate at it (plain and annualized). | 2025 had this wired to a hard-coded exposure of 1. |
| LDF table | **LDF sheet carries the 2025 factor set (1,080 rows) and is actually applied**: Projection computes each period's age in months, looks up paid and incurred LDFs, and reports ultimates on both bases plus developed loss rates. Reported-vs-ultimate chart added. | Completes the work the 2025 file started; fixes the negative-months bug by guarding the valuation date. |
| Five+ lines of business | Unlimited — the policy table and LOC list already accepted any line; the LOC list now includes the 2025 codes (XS WC, IM, PKG, BOP, PROP…). | |

Data Checks grew from 19 to 25 (multi-row claim count, unrecognised states, missing bands /
go-forward exposure / LDFs for the selected line, and a stratification tie-out).

The full verification harness was extended to the new semantics: the generated sample now
includes split-row claims, full state names and messy carrier statuses, and every exhibit —
including the new Projection and Stratification sheets and the claim-level rollups — is compared
against an independent recomputation after a real recalculation pass. All checks pass.
