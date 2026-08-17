# Loss Summary Workbook 2.0

A macro-free, single-file replacement for the Excel-template + Power BI loss-run
summarizer. Paste a loss run, and every exhibit recalculates immediately — no
refresh, no second application.

| File | What it is |
|---|---|
| `Loss Summary Workbook 2.0.xlsx` | The blank template to use on engagements. |
| `Loss Summary Workbook 2.0 (sample data).xlsx` | Same workbook with ~150 generated claim rows (including split-row claims, full state names and messy carrier statuses) across WC/GL/AL and 6 policy years, for reviewing the exhibits. |
| `AUDIT.md` | Audit of the 1.0 process and the 2025 .xlsm, and what changed. |
| `build/build_workbook.py` | Regenerates the template from scratch (`python3 build/build_workbook.py`). |
| `build/verify.py` | Static + dynamic verification: validates every structured reference and name, then runs sample data through a recalculation engine and compares every exhibit against an independent recomputation. |
| `build/make_sample.py` | Regenerates the sample-data copy. |

`build/data_2025.json` carries the lookup tables and LDF factors extracted from the 2025 workbook. Requires only `openpyxl` to build; verification additionally uses LibreOffice
headless as the recalculation engine.
