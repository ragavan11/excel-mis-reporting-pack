# Automated MIS Reporting Pack — Iowa Spirits Distribution (WPS Spreadsheets + Python)

A monthly sales **MIS (Management Information System) report** that rebuilds itself.

Every month, four regional branches send their sales as CSV files. Each branch uses a different layout. Without automation, someone copies, cleans and checks those files by hand, then rebuilds the report. That takes hours, and mistakes slip in.

Here it is **one double-click**:

1. Save the branch files into `data/branch_exports/`.
2. Run `Refresh_MIS.bat`.
3. The script cleans and combines the files, removes duplicates, maps every store to its region and checks the totals against the source.
4. It writes the clean data into the workbook.
5. When you open the workbook, the formulas, pivot tables and charts update for the new month.
6. Export the one-page Dashboard to PDF.

![Dashboard - December 2024](docs/screenshots/01_dashboard_top.jpg)

> **New here?** Read the [Project Guide](docs/PROJECT_GUIDE.md) ([PDF](docs/PROJECT_GUIDE.pdf)): a simple explanation, the tools used, step-by-step run instructions and a detailed walk-through.

> **Data:** the sales numbers are **real** public data ("Iowa Liquor Sales, 2024", Iowa Department of Revenue, CC BY 4.0).
> **Simulated:** the "branch" file split, the messiness inside the files, and the targets. They were added on purpose so the refresh has real problems to solve. See [What is real and what is simulated](#what-is-real-and-what-is-simulated).

---

## What the report shows

| Sheet | What it is for |
|---|---|
| **Control** | Status of the last refresh: **PASS/FAIL** of all reconciliation checks, files read, rows loaded, duplicates removed, unmapped stores, latest month. Also the 4-step "how to run" guide. |
| **Dashboard** | One A4 landscape page for management: month picker, KPI cards, region tables (month and YTD), top/bottom 5 stores, alert lists and two charts. This page is exported to PDF. |
| **Monthly** | Region × month matrix: sales, target, achievement % and YTD, plus a sales-vs-target chart. |
| **Weekly** | Sales by region for each week (weeks start Monday), with week-on-week % and data bars. |
| **Daily** | Day-by-day sales for the chosen month: cumulative sales vs a straight-line target, with an "On track / Behind" flag. |
| **Pivots** | Two pivot tables (region × month, category × region) and a category slicer. Both refresh when the file opens. |
| **Lookups** | VLOOKUP, INDEX-MATCH and XLOOKUP side by side on the same store codes, plus a left lookup and a two-way lookup. |
| StoreMonth | Store × month summary with formula columns: name and region lookup, target, Ach %, previous month, MoM %, rank. |
| Data | 53,508 cleaned invoice lines from all branch files (Excel table `tbl_Sales`). |
| Exceptions / Files / Checks | What the refresh found (duplicates, unmapped store), the files it read, and every reconciliation check. |
| Stores / Targets | Store master (store → region) and monthly target per store. |

![Alerts and charts](docs/screenshots/02_dashboard_alerts_charts.jpg)

### KPIs (all formulas, recalculated by the spreadsheet)

| KPI | Definition |
|---|---|
| Sales (USD) | `SUMIFS(StoreMonth[Sales], MonthStart = selected month)` |
| Target (USD) | Sum of the store targets for the month |
| Achievement % | Sales ÷ Target. Colours: green ≥ 100%, amber 90–99.9%, red < 90% |
| MoM change | Sales ÷ previous month's sales − 1 (`EDATE(month, -1)`) |
| YTD sales / YTD achievement | Jan to the selected month; YTD sales ÷ YTD target |
| Stores below target | Count of stores with Ach % < 100%, out of stores with a target |
| Bottles sold, Litres sold, Active stores | Sums / counts for the month |
| Avg $ per bottle | Sales ÷ Bottles |

Alert lists use `FILTER`:
- stores below 90% of target
- stores whose sales fell more than 20% from last month
- store codes that are missing from the store master

Top/Bottom 5 use a helper key (`"yyyy-mm|rank"`, rank from `COUNTIFS`) with `INDEX-MATCH`.

> Numbers show with Indian digit grouping (8,59,124) because the PC's Windows region is India. On a PC with US settings the same file shows 859,124.

---

## How the automation works

```
data/branch_exports/*.csv  ──►  scripts/refresh_mis.py  ──►  workbook/Iowa_Spirits_MIS_Pack.xlsx
 (4 zones × 12 months,           clean · combine ·            Data, StoreMonth, Exceptions,
  each in its own format)        de-duplicate · map ·         Files, Checks sheets rewritten;
                                 summarise · reconcile        formulas + pivots recalc on open
```

The refresh (`scripts/refresh_mis.py`, **Python standard library only**) does what Power Query would do in Excel. The full list, with the matching Power Query step for each, is in [docs/cleaning_steps.md](docs/cleaning_steps.md):

- **Reads every file in the folder.** The file name `Sales_YYYY-MM_Zone.csv` gives the zone and month.
- **Handles four different layouts:**
  - finds the real header row, so it skips junk title lines;
  - matches columns by name, not by position;
  - drops blank rows and TOTAL footer rows;
  - reads each zone's date format: `MM/DD/YYYY`, `DD-MM-YYYY`, ISO, `DD-Mon-YYYY`;
  - converts money stored as text (`"$1,234.50"`).
- **Removes duplicate invoice lines.** This also catches a whole file that was sent twice: 886 duplicate lines removed in total.
- **Joins the store master to get each store's region.** It flags any store code that is missing from the master. One "new outlet" is planted on purpose; it shows as `UNMAPPED` and gets an alert.
- **Builds a store × month summary.**
- **Reconciles every month against the true source totals:**
  - all 4 zone files are present;
  - row counts match exactly;
  - sales match to the cent.
  - If any check fails, the Control sheet shows **FAIL** and the report should not be sent.
- **Writes only the data sheets inside the `.xlsx`.** Formulas, charts, pivots and formatting made in WPS are kept. It backs up the workbook first (keeps the last 5), refuses to run while the workbook is open, and sets pivots to refresh and formulas to recalculate when the file opens.

![Control sheet](docs/screenshots/03_control.jpg)
![Checks sheet](docs/screenshots/04_checks.jpg)

### Verified results (December 2024 run)

| Check | Result |
|---|---|
| Files read | 49 (48 monthly zone files + 1 re-sent duplicate) |
| Rows loaded | 53,508. Matches the source exactly |
| Duplicate lines removed | 886 (167 inside University files + 719 from the re-sent March East file) |
| Sales per month | match the source to the cent for all 12 months; YTD = 9,987,395.39 USD |
| Unmapped store codes | 1, flagged on the Dashboard and the Exceptions sheet, as intended |
| "New month" test | With only Jan–Nov loaded, the Dashboard showed November 2024 and the pivot total was 9,128,270.95. After adding the four December files and one refresh, everything moved to December. The pivots refreshed on open. |

---

## How to run it

**You need:** Windows, [WPS Office](https://www.wps.com/) (free) or Microsoft Excel 2021/365, and Python 3.10+.

**Monthly use** (only the standard library is needed):

1. Save the new month's branch files into `data\branch_exports\`.
2. Close the workbook.
3. Double-click **`Refresh_MIS.bat`**.
4. Open `workbook\Iowa_Spirits_MIS_Pack.xlsx`. Check that the Control sheet says **PASS**.
5. On the Dashboard, pick the month in cell C3. Then use **Tools → Export to PDF → Active sheet** and save the PDF in `output\`.

**Try the "new month arrives" demo:**

```powershell
py scripts\load_next_month.py --undo
```
That takes December out. Run `Refresh_MIS.bat`: the report shows November.

```powershell
py scripts\load_next_month.py
```
That brings December in. Run `Refresh_MIS.bat` again: the report moves to December by itself.

**Re-create everything from scratch (optional):**

```powershell
pip install -r requirements.txt
```
```powershell
py scripts\01_make_subset.py data\raw_source\iowa_liquor_sales_2024_1261_rows.zip
```
```powershell
py scripts\02_make_branch_exports.py
```
```powershell
py scripts\03_build_workbook.py --force
```
```powershell
py scripts\refresh_mis.py
```

- The raw download is 552 MB and is not in this repository: <https://data.iowa.gov/api/dataset-download?path=datasets%2F1261%2Frows.csv>.
- `03_build_workbook.py --force` rebuilds the layout and **drops the pivot tables**. Re-create them with [docs/wps_click_by_click.md](docs/wps_click_by_click.md).

A sample output is in [output/sample/MIS_Report_2024-12.pdf](output/sample/MIS_Report_2024-12.pdf).

![Pivot tables](docs/screenshots/05_pivots.jpg)

---

## Skills shown

- **Spreadsheet formulas:**
  - lookups: `XLOOKUP`, `INDEX`/`MATCH` (including two-way), `VLOOKUP`;
  - aggregation: `SUMIFS`, `COUNTIFS`, `SUMPRODUCT`;
  - dynamic arrays and helpers: `FILTER`, `EDATE`, `EOMONTH`, `TEXT`;
  - structured table references and named ranges (`ReportMonth`).
- **Report building:** pivot tables and a slicer, conditional formatting (traffic lights, data bars), a drop-down month picker, combo charts, a one-page print layout and PDF export.
- **Data cleaning and automation in Python:** messy multi-format CSVs, de-duplication, master-data mapping, reconciliation checks, safe in-place update of an `.xlsx`, and a one-click batch file.
- **MIS thinking:** daily, weekly and monthly views; target vs actual; YTD; exception reporting; a "do not send unless PASS" control.

Tools: **WPS Spreadsheets** (free edition, v12.2) and **Python 3.10** (`openpyxl` only for the one-time layout build). Power Query and VBA are not used: the free WPS edition does not have them, and the Python refresh does that job.

---

## What is real and what is simulated

| Part | Real or simulated |
|---|---|
| Invoice lines, dates, stores, categories, vendors, bottles, litres, sales $ | **Real.** Iowa Liquor Sales 2024 (2,590,975 rows), filtered to 4 counties and 41 stores. |
| Choice of stores | Seeded random sample (seed 2024): 10 stores per county among stores that ordered in all 12 months and bought at least $50k. |
| Regions | The 4 counties renamed as sales zones: Polk → Central, Linn → East, Scott → Quad Cities, Johnson → University. |
| Branch file split and the messiness in each file | **Simulated** by `scripts/02_make_branch_exports.py`. Every change is listed in [docs/messiness_log.md](docs/messiness_log.md). |
| Store missing from the master (9001) | Real store, **left out of the master on purpose** to show the exception check. |
| Monthly targets | **Simulated.** Store's median month × the subset's monthly seasonality × 1.05, rounded to 100. |
| Cost / margin | Not shown: `state_bottle_cost` and `state_bottle_retail` are empty in the 2024 export. |

**Data licence and attribution:** Data: "Iowa Liquor Sales, 2024", Iowa Department of Revenue – Alcohol Operations Bureau, via data.iowa.gov, licensed [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). Subset selected, split into files and deliberately altered for training purposes by Ragavan K.

---

## Folder structure

```
01_Excel_MIS_Pack/
├── Refresh_MIS.bat                  one-click monthly refresh
├── workbook/Iowa_Spirits_MIS_Pack.xlsx
├── scripts/
│   ├── refresh_mis.py               the monthly refresh (clean, combine, check, write)
│   ├── mis_config.py                folders, columns, sheet layout - one place
│   ├── load_next_month.py           demo: "December files arrive"
│   ├── 01_make_subset.py            one-time: real data -> 41-store subset + reference files
│   ├── 02_make_branch_exports.py    one-time: subset -> messy branch files (simulated)
│   └── 03_build_workbook.py         one-time: build the workbook layout and formulas
├── data/
│   ├── branch_exports/              monthly branch CSVs (Jan-Dec 2024 + 1 re-sent file)
│   ├── incoming_next_month/         empty after the demo (December waits here before it)
│   └── reference/                   store master, targets, source settings, expected totals
├── output/sample/MIS_Report_2024-12.pdf
└── docs/                            scripts guide, cleaning steps, data dictionary, WPS steps, messiness log, screenshots
```

More detail: [docs/PROJECT_GUIDE.md](docs/PROJECT_GUIDE.md) · [docs/scripts_guide.md](docs/scripts_guide.md) · [docs/data_dictionary.md](docs/data_dictionary.md) · [docs/cleaning_steps.md](docs/cleaning_steps.md) · [docs/wps_click_by_click.md](docs/wps_click_by_click.md) · [PROJECT_PLAN.md](PROJECT_PLAN.md)
