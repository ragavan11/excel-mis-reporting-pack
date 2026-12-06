# Project Guide: Automated MIS Reporting Pack

**Iowa Spirits Distribution — monthly sales MIS, built with WPS Spreadsheets and Python**

The guide has five parts:

- **Part A.** Easy explanation: what the project is, in simple words, and how to explain it in an interview.
- **Part B.** Tools used.
- **Part C.** How to run the whole project, step by step.
- **Part D.** Detailed explanation of every part.
- **Part E.** Glossary of words used.

---

# PART A. Easy explanation (read this first)

## A1. The project in one sentence

> Every month, four branch offices send their sales in messy files. With **one double-click**, my project cleans and combines those files, checks that no sale was lost or counted twice, and updates a one-page management report with KPIs, colours and charts.

![The Dashboard sheet, December 2024](screenshots/01_dashboard_top.jpg)

## A2. The story, with a simple example

Think of a drinks distribution company with **4 sales branches**:
- **Central**
- **East**
- **Quad Cities**
- **University**

At the end of every month, each branch sends one file with all its sales invoices. The problem is that **every branch's file looks different**:

| Branch | How its file is different |
|---|---|
| Central | Dates written as 01/31/2024 (month first) |
| East | Dates written as 31-01-2024 (day first). Money written as text, like "$1,234.50" |
| Quad Cities | Two junk title lines above the real header, and a TOTAL row at the bottom |
| University | Columns in a different order, blank rows, and some lines repeated twice |

On top of that:
- in March, the East branch **sent the same file twice**;
- one store is **new** and is not yet in the company's store list.

Without automation, someone in the MIS team spends hours each month:
1. copying the files together;
2. fixing the dates and numbers by hand;
3. removing the repeated lines;
4. checking the totals;
5. rebuilding the report.

Mistakes slip in easily, and the report is late.

**My project does all of that automatically.**

## A3. What happens when you double-click `Refresh_MIS.bat`

1. **Read.** Python opens every branch file in the `data\branch_exports` folder.
2. **Clean.** It fixes each file's dates, numbers, headers and names, and drops blank rows and TOTAL rows.
3. **Combine and remove duplicates.** All files become one table. Any invoice line that appears twice is kept only once (886 duplicate lines removed).
4. **Map.** Each store gets its correct name and region from the store master. A store that isn't there is marked **UNMAPPED** and shown as an alert.
5. **Check.** For every month, the row count and the total sales are compared with the original source. If anything is off, the report says **FAIL**: "do not send".
6. **Write.** The clean data is written into the Excel-format workbook.

When you open the workbook in WPS, all formulas, pivot tables and charts update by themselves for the new month. Then **Export to PDF**, and the one-page report is ready for management.

## A4. How to explain it in an interview

**30-second version**

> "I built an automated monthly MIS report as a portfolio project. I used real public sales data, 53,000 invoice lines from Iowa, split into four branch files with different, messy formats. A Python script cleans and combines the files, removes duplicates, maps each store to its region, and reconciles the totals against the source. It then loads the data into a spreadsheet dashboard. The dashboard has KPIs, target vs actual, month-on-month change, top and bottom stores, alerts and charts. The whole monthly refresh is one double-click, and the dashboard exports to a one-page PDF."

**2-minute version**

Say the 30-second version, then add:

1. **The business problem.** "Branches send data in different formats. Combining it by hand is slow and error-prone."
2. **Cleaning.** "Python handles four date formats, money stored as text, junk header lines, TOTAL rows, blank rows and a file that was sent twice."
3. **Data quality.** "Every month is reconciled: row count and sales must match the source exactly. The Control sheet shows PASS or FAIL, and the rule is: don't send the report unless it says PASS."
4. **The report.**
   - Daily, weekly and monthly views.
   - Formulas: SUMIFS, XLOOKUP, INDEX-MATCH and FILTER.
   - Pivot tables with a slicer.
   - Conditional formatting: green when target is met, amber at 90–99.9%, red below 90%.
   - A month drop-down that changes the whole dashboard.
5. **The result.** "For December 2024, sales were 8.59 lakh USD against a target of 8.47 lakh: 101.5% achieved. Year to date was 100.4%. 18 of 40 stores were below target, and the dashboard lists the worst ones automatically."

**Be honest in interviews**
- Say clearly that it is a **personal portfolio project** with public data, not company work.
- The sales numbers are real; the branch split, the messy formats and the targets were **simulated** to make the problem realistic.
- If you used AI tools while building it, it is fine to say so. Make sure you can explain every step yourself; that is what Part D is for.

## A5. Common interview questions, with simple answers

**Q: What is MIS?**
A: Management Information System reporting: regular reports (daily, weekly, monthly) that show managers how the business is doing against targets, so they can act.

**Q: Why did you use Python and not only Excel?**
A: The free WPS Spreadsheets has no Power Query. Python does the cleaning and combining, which is the job Power Query does in Excel. The spreadsheet does what it is best at: formulas, pivots, charts and the final report.

**Q: How do you know the numbers are correct?**
A: Reconciliation. For each month and each branch, I compare the row count and the total sales with the true totals from the source. All 12 months matched exactly, to the cent. If any check fails, the Control sheet shows FAIL.

**Q: How did you handle duplicates?**
A: Every invoice line has a unique `invoice_id`. I keep the first one and drop any repeat. That caught 167 repeated lines inside the University files and the 719 lines of the March East file that was sent twice: 886 in total.

**Q: What happens if a new store appears that isn't in the master list?**
A: Its region becomes **UNMAPPED**. It still counts in the totals, so nothing is lost. It is listed on the Exceptions sheet and in the alert on the Dashboard, so someone can add it to the master.

**Q: What is the difference between VLOOKUP, INDEX-MATCH and XLOOKUP?**
A:
- **VLOOKUP** only looks to the right, and breaks if columns are inserted.
- **INDEX-MATCH** can look left and doesn't break when columns move.
- **XLOOKUP** is the newest and simplest: it can look in any direction and has a built-in "if not found" value.

The Lookups sheet shows all three side by side.

**Q: What does the month drop-down do?**
A: Cell C3 on the Dashboard is a named cell called `ReportMonth`. Every KPI formula uses it, for example `SUMIFS(Sales, MonthStart, ReportMonth)`. Change the month and the whole dashboard changes.

**Q: What was the hardest problem?**
A: Updating the workbook without breaking it. The Python library openpyxl can't keep pivot tables when it saves a file. So my refresh script treats the .xlsx as the zip file it is and replaces only the data cells of the data sheets. The pivots, slicer, charts and formatting stay untouched, and the pivots refresh when the file opens.

---

# PART B. Tools used

| Tool | What it is used for | Why this tool |
|---|---|---|
| **WPS Spreadsheets** (WPS Office, free, v12.2) | The workbook: formulas, pivot tables, slicer, charts, conditional formatting, PDF export | Free and already on the PC. Works with `.xlsx`, so the same file also opens in Microsoft Excel 2021/365. |
| **Python 3.10** | Cleaning, combining, de-duplicating, mapping and checking the data, and writing it into the workbook | Repeatable and fast. Does the job of Power Query, which the free WPS does not have. |
| Python standard library (`csv`, `zipfile`, `re`, `datetime`, `pathlib`, `shutil`) | Reading CSVs, editing the `.xlsx` zip, dates, file handling | Nothing to install for monthly use |
| **openpyxl** (Python library) | One time only: building the workbook layout, formulas, formatting and charts | Lets the layout be rebuilt from code |
| **Windows batch file** (`Refresh_MIS.bat`) | The "one double-click" that runs the refresh | No need to open a terminal |
| **Data:** Iowa Liquor Sales 2024 (data.iowa.gov) | Real public invoice data, licensed CC BY 4.0 | Real numbers, large enough to be realistic |

**Spreadsheet skills shown:**
- **Formulas:** SUMIFS, COUNTIFS, SUMPRODUCT, XLOOKUP, INDEX-MATCH (including a two-way lookup), VLOOKUP, FILTER, EDATE, EOMONTH, TEXT, IFERROR.
- **Structure:** structured table references (`tbl_Sales[Region]`) and named cells (`ReportMonth`).
- **Report features:** pivot tables and a slicer, conditional formatting (traffic lights and data bars), a drop-down list (data validation), combo charts, and a one-page A4 print layout.

---

# PART C. How to run the whole project

## C1. One-time setup on a new PC

1. **Install WPS Office** (free) from wps.com, or use Microsoft Excel 2021/365.
2. **Install Python 3.10 or newer** from python.org. During setup, tick **"Add Python to PATH"** and keep the **"py launcher"** option.
3. **Extract** `01_Excel_MIS_Pack.zip` to any folder, for example `D:\Projects\01_Excel_MIS_Pack`.
4. Check that Python works. Open PowerShell in that folder and run:

   ```powershell
   py --version
   ```

   It should print `Python 3.10` or newer.

Monthly use needs **no extra packages**. Only rebuilding the layout from scratch (C4) needs openpyxl.

## C2. Every month: produce the report

1. **Save the new month's branch files** into `data\branch_exports\`. The file names must look like this: `Sales_2025-01_Central.csv`, `Sales_2025-01_East.csv`, `Sales_2025-01_QuadCities.csv`, `Sales_2025-01_University.csv`.
2. **Close the workbook** if it is open. The script will not run while it is open.
3. **Double-click `Refresh_MIS.bat`.** A black window shows the progress and should end with:

   ```
   [ PASS] ALL CHECKS: expected PASS, got PASS
   ```

   Press any key to close it.
4. **Open** `workbook\Iowa_Spirits_MIS_Pack.xlsx` in WPS.
5. On the **Control** sheet, *All reconciliation checks* must say **PASS**. If it says FAIL, look at the **Checks** sheet and don't send the report.
6. Go to the **Dashboard** sheet. Cell **C3** shows the latest month; pick another month from the drop-down if you need one.
7. Export the report:
   - **Tools → Export to PDF**;
   - set *Export range* to **Active sheet**;
   - click **Export to PDF**.

   The PDF is saved next to the workbook; move it to `output\`.
8. When WPS asks to save on close, click **Save**. This is normal, because the file recalculates every time it opens.

> Note: the project's data is 2024 only (Jan–Dec), and the targets file has 2024 targets. To use 2025 data, you would also add 2025 targets to `data\reference\targets.csv` and the true totals to `expected_totals.csv`.

## C3. Demo: "the new month arrives" (good to show in an interview)

1. Take December out:

   ```powershell
   py scripts\load_next_month.py --undo
   ```

   Then double-click `Refresh_MIS.bat`, open the workbook, and the Dashboard shows **November 2024**.
2. Close the workbook. Bring December in:

   ```powershell
   py scripts\load_next_month.py
   ```

   Run `Refresh_MIS.bat` again. Open the workbook: everything has moved to **December 2024** by itself, including the KPIs, charts and pivots.

## C4. Rebuild everything from zero (optional, for learning)

You only need this to see how the data and layout were made.

1. Install openpyxl:

   ```powershell
   pip install -r requirements.txt
   ```
2. Download the raw data (552 MB zip) and save it in `data\raw_source\`: <https://data.iowa.gov/api/dataset-download?path=datasets%2F1261%2Frows.csv>
3. Pick the 41 stores and make the reference files:

   ```powershell
   py scripts\01_make_subset.py data\raw_source\iowa_liquor_sales_2024_1261_rows.zip
   ```
4. Make the messy branch files:

   ```powershell
   py scripts\02_make_branch_exports.py
   ```
5. Build the workbook layout:

   ```powershell
   py scripts\03_build_workbook.py --force
   ```
6. Load the data:

   ```powershell
   py scripts\refresh_mis.py
   ```
7. Open the workbook in WPS and re-create the 2 pivot tables and the slicer by hand, following `docs\wps_click_by_click.md`. Creating a PivotTable in WPS needs you to be signed in to a free WPS account.

## C5. If something goes wrong

| What you see | Why | What to do |
|---|---|---|
| `'py' is not recognized` | Python is not installed, or not on PATH | Install Python from python.org with "Add to PATH" ticked |
| "The workbook is open in WPS/Excel. Close it, then run Refresh_MIS.bat again." | WPS/Excel has the file open | Close the workbook, run again |
| Control sheet says **FAIL** | A file is missing, or the rows/sales don't match the source | Open the **Checks** sheet; the FAIL row tells you which month and zone |
| A file is listed on the **Exceptions** sheet | Unknown file name, missing column, or a bad date or number | Fix or rename the file, then refresh again |
| Numbers look like 8,59,124 | Windows region is India (lakh grouping) | Normal. On US settings it shows 859,124 |
| Pivot tables disappeared | `03_build_workbook.py --force` was run | Re-create them with `docs\wps_click_by_click.md` |
| WPS opens a login window when you click PivotTable | WPS needs a free account for pivots | Sign in to WPS (you do it yourself), then try again |

---

# PART D. Detailed explanation

## D1. The business problem

A distributor sells to 40 retail stores in 4 regions. Management wants a **monthly MIS** that answers:

- How much did we sell this month, and is it above or below target?
- How does it compare with last month, and with the year so far?
- Which regions and stores are doing well or badly?
- Which stores need attention right now?
- Can we trust the numbers?

The data comes from 4 branches in 4 different formats, so the main work is **getting clean, trusted data automatically**. After that comes **presenting it clearly** on one page.

## D2. The data: what is real and what is simulated

| Part | Real or simulated |
|---|---|
| Invoice lines: dates, stores, categories, vendors, bottles, litres, sales $ | **Real.** Iowa Liquor Sales 2024 (2.59 million rows), Iowa Department of Revenue, CC BY 4.0 |
| Which stores | 10 stores per county, picked at random with a fixed seed (2024), among stores that ordered every month and bought at least $50k. Plus 1 store deliberately left out of the master. |
| Regions | 4 real counties, renamed as sales zones: Polk → Central, Linn → East, Scott → Quad Cities, Johnson → University |
| Branch file split and the messy formats | **Simulated** on purpose. Every change is listed in `docs/messiness_log.md` |
| Monthly targets | **Simulated**: the store's typical month × the seasonality of the month × 1.05 |

Final size: **41 stores, 12 months, 53,508 invoice lines, 49 files** (48 monthly files + 1 re-sent file).

## D3. Folder structure

```
01_Excel_MIS_Pack/
├── Refresh_MIS.bat               <- double-click this every month
├── README.md                     <- project front page (GitHub)
├── PROJECT_PLAN.md               <- original plan + what changed
├── requirements.txt              <- openpyxl (only for rebuilding the layout)
├── workbook/
│   ├── Iowa_Spirits_MIS_Pack.xlsx    <- the report
│   └── backup/                       <- last 5 copies, made automatically
├── scripts/
│   ├── refresh_mis.py            <- the monthly refresh (main script)
│   ├── mis_config.py             <- settings in one place
│   ├── load_next_month.py        <- demo: December arrives / goes back
│   ├── 01_make_subset.py         <- one time: real data -> 41-store subset
│   ├── 02_make_branch_exports.py <- one time: subset -> messy branch files
│   └── 03_build_workbook.py      <- one time: workbook layout and formulas
├── data/
│   ├── branch_exports/           <- monthly branch CSV files go here
│   ├── incoming_next_month/      <- demo waiting area
│   ├── raw_source/               <- the 552 MB download (not included)
│   └── reference/                <- store master, targets, file settings, true totals
├── output/sample/MIS_Report_2024-12.pdf   <- sample one-page report
└── docs/                         <- this guide and the other documents, screenshots
```

## D4. The flow, start to finish

```
 4 branches x 12 months          Python: refresh_mis.py                WPS Spreadsheets
 (49 messy CSV files)   ---->    1 read every file          ---->     formulas recalculate
                                 2 clean each file                     pivots refresh on open
 store_master.csv  ----------->  3 combine + remove duplicates         charts redraw
 targets.csv                     4 map store -> region                 Dashboard -> PDF
 expected_totals.csv --------->  5 store x month summary
                                 6 reconciliation checks
                                 7 write data sheets into .xlsx
```

## D5. Cleaning steps (what the Python script fixes)

| # | Problem in the files | How it is fixed |
|---|---|---|
| 1 | Many files, one per branch per month | Reads every `*.csv` in the folder; the name `Sales_YYYY-MM_Zone.csv` gives the zone and month |
| 2 | Junk title lines above the header | The real header is the first line that contains "invoice" |
| 3 | Different header styles ("Invoice ID" / "invoice_id") | All names made lower-case, with spaces turned into `_` |
| 4 | Columns in a different order | Columns are picked by **name**, not position |
| 5 | Blank rows and TOTAL rows | Skipped |
| 6 | Four date formats | Each zone's format comes from `source_config.csv` |
| 7 | Money as text "$1,234.50" | `$` and `,` removed, then converted to a number |
| 8 | Store names typed inconsistently | The official name comes from the store master |
| 9 | Repeated lines and a re-sent file | Keep the first `invoice_id`, drop repeats (886 removed) |
| 10 | Store not in the master | Region = `UNMAPPED`, listed on Exceptions, alert on Dashboard |
| 11 | Need month and week | `MonthStart` = 1st of the month; `WeekStart` = Monday of the week |
| 12 | A bad file | Goes to the Exceptions sheet; the other files still load |

## D6. Reconciliation checks: why you can trust the numbers

For every month the script checks:
1. **All 4 zone files are present.**
2. **Row count after cleaning = the true row count** from the source.
3. **Total sales after cleaning = the true total**, to 0.01 USD.

If every check passes, the **ALL CHECKS** row says **PASS**. If any check fails, the Control sheet shows **FAIL**, `Refresh_MIS.bat` shows a warning, and the rule is: **do not send the report**. The unmapped-store check shows **CHECK** (a warning, not a failure), because the planted new store is expected.

## D7. The workbook: sheet by sheet

| Sheet | What it shows |
|---|---|
| **Control** | PASS/FAIL, last refresh time, files read, rows loaded, duplicates removed, unmapped stores, latest month, and the how-to-run steps |
| **Dashboard** | The one-page report (exported to PDF), described in detail below |
| **Monthly** | Region × month table: sales, target, achievement %, YTD, with a sales-vs-target chart |
| **Weekly** | Sales by region for every week (Monday start), week-on-week %, data bars |
| **Daily** | Day-by-day sales for the chosen month: cumulative sales vs a straight-line target, and an "On track / Behind" flag |
| **Pivots** | Pivot 1: region × month. Pivot 2: category × region. A category slicer. Both refresh when the file opens. |
| **Lookups** | VLOOKUP vs INDEX-MATCH vs XLOOKUP on the same data, plus a left lookup and a two-way lookup |
| StoreMonth | One row per store per month, with formula columns: name, region, target, Ach %, previous month, MoM %, rank |
| Data | All 53,508 clean invoice lines (table `tbl_Sales`) |
| Exceptions / Files / Checks | What the refresh found, which files it read, every check result |
| Stores / Targets | Store master (store → region), monthly target per store |
| Calendar | Lists of months and weeks for the drop-down and the weekly view |

**The Dashboard, top to bottom:**
1. **Month picker** (cell C3), last refresh time, and data-check status.
2. **KPI cards:** Sales, Target, Achievement %, MoM change, YTD sales, YTD achievement, stores below target, bottles, litres, avg $ per bottle, active stores.
3. **Region tables:** the selected month and the year to date.
4. **Top 5 and bottom 5 stores** for the month.
5. **Alert lists:**
   - stores below 90% of target;
   - stores whose sales fell more than 20% from last month;
   - store codes missing from the master.
6. **Two charts:** sales vs target by region, and monthly sales vs target for all regions.

## D8. KPIs and the formulas behind them

| KPI | Meaning | Formula idea |
|---|---|---|
| Sales | Total sales for the selected month | `SUMIFS(tbl_StoreMonth[Sales], tbl_StoreMonth[MonthStart], ReportMonth)` |
| Target | Sum of store targets for the month | `SUMIFS` on the Target column |
| Achievement % | Sales ÷ Target. Green ≥ 100%, amber 90–99.9%, red < 90% | `Sales / Target` + conditional formatting |
| MoM change | Change vs last month | `Sales / SUMIFS(..., EDATE(ReportMonth,-1)) - 1` |
| YTD sales, YTD achievement | January to the selected month | `SUMIFS` with `">="&DATE(YEAR(ReportMonth),1,1)` and `"<="&ReportMonth` |
| Stores below target | Count of stores with Ach % < 100% | `SUMPRODUCT` / `COUNTIFS` |
| Avg $ per bottle | Sales ÷ Bottles | Simple division |

Other formulas used:
- **Store name:** `XLOOKUP(store_no, tbl_Stores[store_no], tbl_Stores[StoreName], "Store … (not in master)")`.
- **Region:** `IFERROR(INDEX(tbl_Stores[Region], MATCH(store_no, tbl_Stores[store_no], 0)), "UNMAPPED")`.
- **Target:** a two-way lookup, `INDEX(Targets, MATCH(store), MATCH(month))`.
- **Alert lists:** `FILTER(...)` with conditions such as `(MonthStart = ReportMonth) * (Ach% < 0.9)`.
- **Top/Bottom 5:** rank with `COUNTIFS`, then a key such as `"2024-12|1"`, found with `INDEX-MATCH`.
- **Daily target line:** `Month target × day ÷ days in month`, using `EOMONTH`.

## D9. How the workbook is updated safely (the clever part)

- **Problem:** the openpyxl library can build a workbook, but when it saves a file it **drops pivot tables and slicers**. The pivots were made by hand in WPS, so re-saving with openpyxl would destroy them every month.
- **Solution:** an `.xlsx` file is really a **zip folder of XML files**. The refresh script:
  1. makes a backup copy (keeps the last 5);
  2. copies every part of the zip unchanged, **except** the cell data of the 7 data sheets, which it replaces with the new rows;
  3. resizes each table to the new number of rows;
  4. sets the pivots to **refresh on open**, and the workbook to **recalculate all formulas on open**.
- **Result:** the formulas, pivots, slicer, charts and colours are never touched. Open the file, and everything is up to date.
- **Safety:**
  - the script stops if the workbook is open;
  - it always keeps a backup;
  - it returns an error code if a check fails.

## D10. Results (December 2024 run)

| Item | Result |
|---|---|
| Files read | 49 |
| Rows loaded | 53,508 (matches the source exactly) |
| Duplicate lines removed | 886 (167 inside University files + 719 from the re-sent March file) |
| Sales check | All 12 months match the source to the cent. YTD = 9,987,395.39 USD |
| December sales vs target | 859,124 vs 846,500 = **101.5%** |
| December MoM change | +7.3% |
| YTD achievement | **100.4%** |
| Stores below target in December | 18 of 40 |
| Unmapped store | 1 (planted on purpose), caught and shown as an alert |
| "New month" test | With Nov only: 48,477 rows, PASS. After adding December and one refresh, everything moved to December |

## D11. Problems I met and how I solved them (good interview stories)

1. **No Power Query in free WPS.** I wrote the cleaning step in Python instead. Each Python step matches a Power Query step, as listed in `docs/cleaning_steps.md`.
2. **openpyxl drops pivot tables.** I update the `.xlsx` zip directly and replace only the data, as described in D9.
3. **WPS draws empty chart values as 0.** A month not loaded yet made the line drop to zero. Fixes:
   - sales are shown as columns and the target as a line;
   - month labels are written as text, so WPS doesn't use a date axis with thin columns;
   - the Daily chart uses helper columns that stay flat after the last day.
4. **Colours did not show at first.** In a conditional-format rule, the fill colour must be set as the **background** colour. I fixed it in the builder (`cf_fill()`) and in the workbook.
5. **The PivotTable button opened a login window.** This WPS version needs a free account to create pivots.

## D12. Limits and what could come next

- Targets and the data cover **2024 only**. A new year needs new targets and true totals.
- The true totals used by the checks come from the source data. In a real company they would come from the branch's own control total (for example, the invoice register total).
- Possible next steps:
  - email the PDF automatically;
  - add a Power BI version (that is Project 2);
  - read files straight from a shared drive;
  - add a profit view if cost data becomes available (the 2024 cost columns are empty).

---

# PART E. Glossary (simple meanings)

| Word | Simple meaning |
|---|---|
| **MIS** | Management Information System: regular reports for managers |
| **KPI** | Key Performance Indicator: an important number to watch, such as sales or achievement % |
| **Target vs Actual** | What we planned to sell vs what we really sold |
| **Achievement %** | Actual ÷ Target × 100 |
| **MoM** | Month on Month: this month compared with last month |
| **WoW** | Week on Week |
| **YTD** | Year to Date: from 1 January to the selected month |
| **Reconciliation** | Checking that two totals match, here the cleaned data vs the source |
| **Duplicate** | The same record appearing more than once |
| **Master data / store master** | The official list of stores with their region |
| **Unmapped** | A code that is not found in the master list |
| **Pivot table** | A quick summary table you build by dragging fields: rows, columns, values |
| **Slicer** | Buttons that filter a pivot table |
| **Conditional formatting** | Automatic colours based on a cell's value (green / amber / red) |
| **Lookup** | Finding a value in another table using a key, such as store number → store name |
| **Named cell** | A cell with a name (`ReportMonth`) that formulas can use |
| **CSV** | A plain text file with values separated by commas |
| **.xlsx** | The Excel file format: a zip of XML files inside |
| **Batch file (.bat)** | A Windows file that runs commands when you double-click it |
| **Power Query** | Excel's tool for cleaning and combining data. Here Python does that job |
