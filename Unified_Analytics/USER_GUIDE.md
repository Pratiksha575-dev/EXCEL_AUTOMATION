# Unified Data Analytics - User Guide

One macro-enabled workbook (`Unified_Analytics.xlsm`) that works on **any** CSV / Excel dataset.
No column names are hard-coded: everything is driven by the **Schema** sheet created when you load a file.

## Quick start
1. Open `Unified_Analytics.xlsm`, click **Enable Content** (macros).
2. On the **Home** screen click **Load dataset** and pick a `.csv`, `.txt`, `.xlsx`, `.xls` or `.xlsm` file.
3. Click **Run full analysis** (top right) to do everything in one go, or work through the numbered cards.
   It stops at the first step that fails and shows why.

Each action appears once on **Home**: six numbered cards (Load, Quality, Clean, Analyse, Dashboard, Report) and
**More actions** (compare two files, raw vs clean, search, cleaning rules, report PDF, data export, settings,
and **How to use**, a one-page guide inside the workbook).
After each action the workbook shows the sheet that holds the result.

**Start over** (top of Home) deletes the loaded data and every generated sheet after asking you to confirm, so the
workbook is empty again. Your own files and your settings are kept.

## Steps
| Step | Button | What you get |
|---|---|---|
| 1 | Load dataset | `Schema` (column type + role, editable yellow cells), `Preview`. Auto-detects delimiter, header, types (Integer / Decimal / Date / DateTime / Text) and roles (Measure / Category / Date / ID / Text / Ignore). |
| 2 | Profile & quality | `Profile`: completeness, validity, uniqueness, consistency, overall score, per-column missing, placeholders (`?`, `NA`, `null`...), type errors, outliers, duplicates. |
| 3a/3b | Cleaning rules / Run cleaning | `CleanRules` (editable per column: trim, case, fill value, min/max, outliers, regex pattern, duplicates) then `Clean` + `ChangeLog` + before/after quality. `Data` is never modified. |
| 4 | Analyse | `KPI`, `Category`, `Trend`, `Anomalies` (Z-score + IQR), `Correlation`. |
| 5 | Dashboard | One `Dashboard` sheet: KPI cards, insights, slicers and a date timeline, PivotCharts, analysis charts. See below. |
| 6a/6b | Compare | `Diff` + colour-coded `Diff_View`: Data vs Clean, or any two files by key column(s) or row position (values and formulas). |
| 7 | Search & filter | Form with up to 3 criteria (contains, equals, starts with, >, between, is blank...) on any column or all columns; results in `SearchResults`; export to CSV/XLSX. |
| 8 | Report / PDF | `Report` sheet (summary, quality, metrics, categories, anomalies, **every dashboard chart**, column dictionary) and one-click PDF. |
| 9 | Export data | Save `Clean`, `Data` or search results as CSV or XLSX. |

## Dashboard
* **Group by** picks the column the category charts are about, **Number** the figure they average and total.
* **Trend by** picks the period: Auto, Hourly, Daily, Weekly, Monthly, Quarterly or Yearly. Only periods that make
  sense for the file are listed (Hourly needs dates with times). The same list is at the top of the `Trend` sheet.
  * **Hourly** always shows 24 hours, with the records of all dates added up. Pick a **Month** to add up one month,
    or a **Day** to see that day alone.
  * **Daily** shows one point per day. Pick a **Month** to see just that month.
  * Daily shows at most one year at once. For longer data it opens on the latest month; pick any other.
  * Picking a Month or Day also selects those dates on the date timeline, so all the PivotCharts and the
    "shown" cards cover the same dates. Reset filters keeps your Month / Day choice.
* **Choose filters** (beside the Filters heading) opens a tick list of the columns with 2 to 60 different
  values. Tick up to 8 and press **Apply**; **Automatic** goes back to the application's own choice. A new
  dataset starts on Automatic.
  * Very large files (Power Query), and files with more than 100,000 timestamped rows, show the trend as an
    ordinary chart, which the slicers do not change.
* Changing any of these redraws the dashboard and the report; slicer selections start again.
* A **Working...** window shows the step, a bar and the estimated time left when a job takes more than a few seconds.
  Very large files have one long Power Query step during which the bar cannot move; it shows when it expects to finish.
* **Filters:** click items in the slicers (Ctrl+click for several) or drag the date timeline. The PivotCharts, the
  "Rows shown" card and the average card follow. **Reset filters** clears everything. The other cards, the insights
  and the "Analysis charts" describe the whole dataset (the trend charts also follow your Month or Day choice).
* **Chart type:** every chart has a small list in its top right corner (Column, Bar, Line, Area, Pie, Doughnut).
  **Chart type for all** changes all of them; **Default** restores the original mix. The choice is remembered and the
  same chart in the Report changes with it.
* **Print** opens Excel's print window; **Save as PDF** writes the dashboard to a file. Pages are one page wide and
  charts are not cut in half. Buttons and lists are left out of the printout.
* **Dark mode / Light mode** redraws the dashboard (slicer selections start again).
* The pivot tables behind the PivotCharts are on the `PivotTables` sheet.
* The Report's charts always use all rows, whatever the slicers show.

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
* For files loaded through Power Query (above about 300,000 rows) there is no "Records over time" PivotChart; the
  time trend is an ordinary chart.
* Slicers, timelines and UserForms need desktop Excel for Windows (not Excel Online / Mac).
* Cleaning, search and Compare need the data on a sheet (<= 1,048,575 rows).
* CSV files may be UTF-8, UTF-16 or ANSI; the encoding is detected.
* Extra fields in ragged rows are dropped; only the first sheet of a multi-sheet workbook is compared.
