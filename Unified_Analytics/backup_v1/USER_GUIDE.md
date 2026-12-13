# Unified Data Analytics - User Guide

One macro-enabled workbook (`Unified_Analytics.xlsm`) that works on **any** CSV / Excel dataset.
No column names are hard-coded: everything is driven by the **Schema** sheet created when you load a file.

## Quick start
1. Open `Unified_Analytics.xlsm`, click **Enable Content** (macros).
2. On the **Home** screen click **Load dataset** and pick a `.csv`, `.txt`, `.xlsx`, `.xls` or `.xlsm` file.
3. Click **Run full analysis** (top right) to do everything in one go, or work through the numbered cards.
   It stops at the first step that fails and shows why.

The navy menu on the left of Home and Dashboard jumps to any step. **More actions** on Home holds the pivot
dashboard, cleaning rules, raw-vs-clean comparison, search, exports, settings and the control panel form.

## Steps
| Step | Button | What you get |
|---|---|---|
| 1 | Load dataset | `Schema` (column type + role, editable yellow cells), `Preview`. Auto-detects delimiter, header, types (Integer / Decimal / Date / DateTime / Text) and roles (Measure / Category / Date / ID / Text / Ignore). |
| 2 | Profile & quality | `Profile`: completeness, validity, uniqueness, consistency, overall score, per-column missing, placeholders (`?`, `NA`, `null`...), type errors, outliers, duplicates. |
| 3a/3b | Cleaning rules / Run cleaning | `CleanRules` (editable per column: trim, case, fill value, min/max, outliers, regex pattern, duplicates) then `Clean` + `ChangeLog` + before/after quality. `Data` is never modified. |
| 4 | Analyse | `KPI`, `Category`, `Trend`, `Anomalies` (Z-score + IQR), `Correlation`. |
| 5a/5b | Dashboard / Pivot dashboard | Auto dashboard (KPI cards, insights, charts) with a **Dark mode / Light mode** button; PivotTable + PivotChart + slicers + timeline. |
| 6a/6b | Compare | `Diff` + colour-coded `Diff_View`: Data vs Clean, or any two files by key column(s) or row position (values and formulas). |
| 7 | Search & filter | Form with up to 3 criteria (contains, equals, starts with, >, between, is blank...) on any column or all columns; results in `SearchResults`; export to CSV/XLSX. |
| 8 | Report / PDF | `Report` sheet (summary, quality, metrics, categories, anomalies, charts, column dictionary) and one-click PDF. |
| 9 | Export data | Save `Clean`, `Data` or search results as CSV or XLSX. |

The **Control panel** button opens the same workflow as a form.

## Customising
* **Schema sheet**: change a column's Type or Role (drop-down), or set Use = N to exclude it. Re-run the later steps.
* **Settings** button: Scan mode and date order (DMY / MDY for dates like 03/04/2024). If the file's own dates show
  which order it uses (for example 25/12), that order is detected and used.
* **Search** works on dates too: use equals, >, <, between with a date, or contains `2024-03` for a month.
* **CleanRules**: every rule is a yellow cell.
* **If you change the VBA code**: open the editor (Alt+F11), choose **Debug > Compile VBAProject**, then save.
  Without this, Excel can close itself part-way through a run on text-heavy files. `build.ps1` does it for you.

## Large files
* CSV files above about 300,000 rows are loaded once by **Power Query into the workbook's Data Model**, and
  Profile, Analyse, Dashboard and Report are calculated from it. Counts, sums, averages, categories and trends
  use every row. Histogram, correlations and the profile quartiles use an evenly spaced sample of about 20,000 rows.
* The one-time load takes a few minutes for millions of rows; the steps after it are much faster.
* In the Data Model, values that do not match the column type are blank (counted as missing), timestamps are kept
  as dates (plus the hour of the main date column), and duplicate rows are not checked.
* Up to 1,048,575 rows can be loaded to a sheet. Cleaning, Search and Compare need the data on a sheet.
* To sample instead, set Scan mode to a number N (every N-th row) in **Settings**.

## Compare tips
* Key column(s) are comma separated, e.g. `PassengerId` or `OrderID,Line`. Leave blank to auto-detect, or type `NONE` for row-by-row.
  Press Cancel to stop. CSV files are read as text-safely as on import, and leading zeros are kept.

## Known limits
* Slicers, timelines and UserForms need desktop Excel for Windows (not Excel Online / Mac).
* Cleaning, search and Compare need the data on a sheet (<= 1,048,575 rows).
* CSV files may be UTF-8, UTF-16 or ANSI; the encoding is detected.
* Extra fields in ragged rows are dropped; only the first sheet of a multi-sheet workbook is compared.
