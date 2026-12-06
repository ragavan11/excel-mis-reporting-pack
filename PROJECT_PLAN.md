# Project 1 — Automated Excel MIS Reporting Pack

**Owner:** Ragavan K  **Status:** BUILT on 5-Dec-2026 with approach **W1 (WPS Spreadsheets + Python)**. See §00 for what changed from the plan; README.md describes the finished pack
**One-line pitch:** *"Drop this month's branch sales files into a folder, double-click one file, and the WPS MIS workbook is refreshed — open it, export the one-page management report to PDF."*

---

## 00. Build status and changes from this plan (5-Dec-2026)

The pack is built and verified in WPS:
- 49 files and 53,508 rows were loaded;
- every month's rows and sales match the source;
- the December "new month" demo passes;
- the PDF is in `output/sample/`.

The rest of this document is the original plan. Where it differs from what was built, **this section wins**:

| Plan said | What was built, and why |
|---|---|
| Gross margin KPI from `state_bottle_cost` / `state_bottle_retail` | **Dropped.** Both columns are **empty** in the 2024 export. The KPI is replaced by **Avg $ per bottle** (Sales ÷ Bottles). No GrossMargin column anywhere. |
| Stores: top 10 by sales per county | A **seeded random sample** (seed 2024) of 10 stores per county, among stores active in all 12 months with ≥ $50k sales. Top-10 gave too many rows (~176k). Result: 40 stores + 1 deliberately unmapped store (9001), **53,508 rows**. |
| Download URL `idh-be.iowa.gov/...` | That link returned an empty cached file. The working link is `https://data.iowa.gov/api/dataset-download?path=datasets%2F1261%2Frows.csv`: a zip of 5 CSV parts, 551,568,920 bytes. |
| Pivots built by hand in WPS | Done (2 pivots + 1 slicer, source `tbl_Sales`). **PivotTable needs you to be signed in to a free WPS account** in this WPS version. The refresh script keeps the pivots, sets them to refresh on open and turns off their autofit. Tested by removing and re-adding December. |
| Region tables: 4 regions | An **UNMAPPED** row/column was added, so the region totals equal the KPI totals even when a store is missing from the master. |
| Monthly targets read from StoreMonth | The Monthly sheet reads targets **directly from the Targets sheet**, so months not loaded yet still show their target. |
| Charts | Sales are shown as columns with target as a line (WPS draws #N/A/blank as 0 in line charts). Month labels are text, so WPS uses a category axis. |
| Excel-only features | Not used: Power Query, VBA. The README says so plainly. |
| Conditional-format colours (green / amber / red) | At first the colours did not show in WPS: openpyxl wrote each rule's fill with only `fgColor`, and highlight rules read `bgColor`. Fixed on 6-Dec-2026: the builder sets both colours (`cf_fill()` in `03_build_workbook.py`), and the saved workbook's 10 rule fills were patched to match. The screenshots and the sample PDF were redone after the fix. |

---

## 0. Quick summary

| Item | Decision (proposed) |
|---|---|
| Business story | A spirits **distributor** gets monthly sales extracts from 4 regional sales zones; the regional manager needs a daily / weekly / monthly MIS on sales vs target |
| Data | **Iowa Liquor Sales, 2024** — real invoice-level government data, **CC BY 4.0** licence, 2,590,975 rows (we use a subset of ~40 stores) |
| Messiness | Real data, but split into 48 monthly "branch export" files and **deliberately messied** (mixed date formats, junk header rows, duplicates, text numbers, inconsistent names). Every simulated problem is listed in `docs/messiness_log.md` — we never pretend the mess is natural |
| Skills shown | **Python** automation (read a folder of files, clean, append, de-duplicate, reconcile, write into the workbook) + **WPS/Excel**: XLOOKUP, FILTER / SORT / UNIQUE, VLOOKUP, INDEX-MATCH, two-way INDEX-MATCH-MATCH, SUMIFS / COUNTIFS, Pivot Tables, conditional formatting, data validation, one-page dashboard, PDF export, reconciliation checks. **Not shown:** Power Query and VBA macros (WPS on this PC has neither — §0A) |
| Spreadsheet app | **Changed on request: WPS Spreadsheets** (WPS Office 2019 Store edition v12.2, on this PC) — tested in §0A: XLOOKUP/FILTER/SORT ✅, pivots ✅, PDF ✅, **Power Query ❌, VBA ❌**. Excel 2019 is also installed (Power Query + VBA ✅, XLOOKUP ❌) |
| Time | About 2 build sessions for the automated build; **~12–16 hours** for Ragavan to study and rebuild the key parts himself (§11) |

---

## 0A. Switch to WPS Spreadsheets (requested 5-Dec-2026) — what changes

**Installed version (found 5-Dec-2026):** **WPS Office 2019 (Microsoft Store edition), v12.2.0.21936, 32-bit**, free (not signed in; shows "Upgrade now"). The Store edition lives in the protected `C:\Program Files\WindowsApps\…` folder, which is why the first registry/folder checks missed it.

**How it was tested:** a small test workbook (`_wps_test/wps_function_test.xlsx`, formulas only, no cached values) was opened in WPS — so every result below was **calculated by WPS itself**. The ribbon tabs were inspected on screen, and the WPS program folder was searched for the Power Query and VBA engine files.

### Feature-by-feature results

| Plan feature | Excel 2019 (on this PC) | **WPS 12.2 on this PC — tested** | Plan for WPS |
|---|---|---|---|
| XLOOKUP (incl. "not found" value) | ❌ `#NAME?` | ✅ **works** (returned 20 and "none" as expected) | **Main lookup function** |
| FILTER, UNIQUE, SORT, LET (dynamic arrays) | ❌ | ✅ **all work** | Top/Bottom 5 and alert lists use `SORT`/`FILTER` — simpler than Excel-2019 workarounds |
| INDEX-MATCH, VLOOKUP, SUMIFS, EDATE | ✅ | ✅ work | Kept (Lookups comparison sheet, KPIs) |
| Pivot Table / Pivot Chart | ✅ | ✅ buttons present (Data and Insert tabs) | same design |
| Slicers | ✅ | ❓ **no Slicer button on the Insert tab**; may sit in the pivot's own context tab — check during build | fallback = pivot Report Filter + month drop-down |
| Conditional formatting, data validation (drop-down list), charts, sparklines | ✅ | ✅ present | same design |
| Export to PDF | ✅ | ✅ (*Tools → Export to PDF*) | same |
| **Power Query** (append + clean a folder of files) | ✅ works, scriptable | ❌ **not available**: no Power Query engine files in the WPS install; Data tab has a "Get Data" button but no query editor. *Merge Sheet* exists but is a **paid (premium) feature** | Replaced — see options below |
| **VBA macros** | ✅ runs (code insertion blocked by a security setting) | ❌ **not available**: no VBA runtime installed (only a type-library stub), no Macros / Developer buttons on any tab | Replaced — see options below |
| Me building it by script | ✅ late-bound COM | ❌ no COM automation registered, and Store apps can't be started from a script (`Access is denied`) | Build files with Python (openpyxl), check them in WPS on screen |

### What this means
WPS on this PC is **better than Excel 2019 for formulas** (XLOOKUP, FILTER, SORT), but it **cannot do the two skills this project was created to prove — Power Query and macros**. So "one click" has to come from somewhere else. Three options:

| Option | How "new month in → report out" works | Shows on resume | Trade-off |
|---|---|---|---|
| **W1. WPS + Python automation** *(recommended if WPS must be the main tool)* | Double-click `Refresh_MIS.bat` → a Python script reads every file in the folder, cleans/appends/de-duplicates them (the same rules Power Query would apply) and writes the clean data into the workbook. Open in WPS → *Refresh All* (pivots) → *Export to PDF* | Python data cleaning, XLOOKUP, FILTER/SORT, pivots, conditional formatting, dashboard, MIS reporting | No Power Query / VBA. Uses skills already on his resume (Python) in a new, business-facing way |
| W2. WPS for the report + small Excel add-on | Same as W1 in WPS, **plus** a short Power Query + VBA version of just the import step, built in the Excel 2019 on this PC | Everything in W1 **plus** Power Query and macros | ~2–3 h more work; two tools to explain (easy: "the company used Excel, I used WPS at home") |
| W3. Excel-built pack, WPS as viewer | Build exactly the original Excel plan (Power Query + VBA); in WPS the formulas, pivots and dashboard open fine but refresh/macro need Excel | Original plan | Doesn't really "use WPS" |

**✅ Decision (5-Dec-2026): W1 — WPS + Python only.** The rest of this plan is written for W1. Because Power Query and macros are not part of the build, Ragavan's resume should describe this project as *"Python-automated MIS reporting pack in WPS/Excel"* — **not** claim Power Query or VBA.

### Honest trade-off of W1 (accepted)
The MIS job listings Ragavan applied to name **Excel** — Pivot Tables, VLOOKUP/XLOOKUP, **Power Query, macros**. Formulas, XLOOKUP, pivots and conditional formatting are the same in WPS and Excel, so those skills transfer 1:1 and are fully shown. Power Query and macros are **not** shown by this project; the README lists the tools truthfully (*"WPS Spreadsheets + Python"*), and every WPS limitation found is written down rather than hidden.

### What I need before building
- Approve the Iowa 2024 data download (§2).
- The throwaway test file `_wps_test/wps_function_test.xlsx` is still open in a WPS tab (cell J20 has stray test text) — close it **without saving**; I'll delete the `_wps_test` folder before the build.

Background reading (WPS's own pages — they contradict each other, which is why the features were tested directly): [WPS – enable macros](https://www.wps.com/blog/how-to-enable-macros-in-wps-office) · [WPS – VBA support library](https://www.wps.com/academy/how-to-download-vba-support-library-for-wps-office-a-detailed-guide-quick-tutorials-1878140/) · [WPS – Power Query in WPS](https://www.wps.com/office-quick-solution/excel-data-problems/remove-the-first-seven-rows-with-power-query-in-wps-office/) · [WPS – FILTER in WPS](https://www.wps.com/office-quick-solution/excel-data-problems/wps-spreadsheet-use-filter-to-return-rows-from-another-column/) · [WPS for Windows download page](https://www.wps.com/office/windows)

---

## 1. The business problem (why companies need this)

### What an "MIS report" is
MIS = *Management Information System*. In Indian companies the "MIS team" (or "MIS executive / MIS analyst") is the group that turns raw operational data into the fixed set of reports managers read every day, week and month: sales vs target, collections, stock, attendance, etc. The job listings Ragavan applied to (Honhr MIS Analyst, Wipro Analyst L1) ask for exactly this: **Pivot Tables, VLOOKUP/XLOOKUP, Power Query, macros, daily/weekly/monthly MIS reports**.

### The pain without automation
A typical month-end in a distribution or retail company looks like this:
1. Each branch / zone emails its sales export (CSV or Excel) — every branch's file looks slightly different.
2. The MIS executive copy-pastes them into one sheet, fixes dates, removes blank and duplicate rows, fixes store names by hand.
3. VLOOKUPs bring in targets and store details; pivot tables are rebuilt; the summary is formatted and saved as PDF.
4. This takes **hours every cycle**, is error-prone (one missed file = wrong numbers), and is repeated next month.

### What this project delivers
A workbook where steps 1–3 are **built once** and then replayed with one double-click:
- New month's files go into `data/branch_exports/`.
- Double-click **`Refresh_MIS.bat`** → a Python script re-reads the whole folder, cleans and appends everything, runs the checks and writes the clean data into the workbook.
- Open the workbook in WPS → pivots refresh on open, lookups and the dashboard update → *Tools → Export to PDF* saves the report to `output/`.

### Who uses it in a real company
| User | What they look at |
|---|---|
| Regional / Zonal Sales Manager | Region & store achievement vs target, bottom performers, alerts |
| Branch / Area managers | Their stores' daily and weekly trend, MoM change |
| Finance / Commercial team | Monthly sales, gross margin, YTD |
| MIS executive (Ragavan's target role) | Builds and runs the pack, checks reconciliation, sends the PDF |

> In a real company this would usually be Excel with Power Query; here the same job is done with Python + WPS Spreadsheets (free), and the workbook stays a normal `.xlsx` that also opens in Excel.

---

## 2. Dataset research and choice

### Candidates compared

| | **A. Iowa Liquor Sales 2024** (recommended) | B. Contoso V2 sample data (SQLBI) | C. UCI Online Retail II | D. Kaggle Rossmann Store Sales |
|---|---|---|---|---|
| Real or synthetic | **Real** (state government transaction records) | Synthetic ("fake but realistic", generated) | Real (UK online retailer) | Real (German drugstore chain) |
| Store / branch level? | **Yes** — store number, name, address, city, county | Yes — stores by country + an online store | **No** — single online shop, only `Country` | Yes — 1,115 stores, daily |
| Date grain | Daily, 2024 Jan–Dec | Daily | Invoice timestamp, Dec 2009–Dec 2011 | Daily, 2013–2015 |
| Size | 2,590,975 rows, 23 columns (full year) | csv-10k: 5.16 MB (.7z); csv-100k: 9.33 MB | 1,067,371 rows, 8 columns | ~1M rows |
| Licence | **CC BY 4.0** (stated on the publisher's dataset page) | Repo is MIT, but the licence of the **data files is not stated** | **CC BY 4.0** (UCI page) | Kaggle competition rules — needs login to read; redistribution unclear |
| Extra value | Cost + retail price per bottle → **gross margin**; product category; vendor | Clean star schema; neutral topic | Classic, well-known | Promo / holiday flags |
| Weak points | Topic is spirits (see note); full file is large (~0.5–0.7 GB, estimate) | Not real; needs 7-Zip (not installed); licence of data unclear | No stores/branches → weak fit for a branch MIS; Ragavan already used e-commerce data (Olist) | Licence unclear; needs Kaggle account + API token; overused |
| Split into monthly branch files? | **Excellent**: month × county = natural "zone exports" | Good | Poor (only by country) | Good |

Sources: [data.iowa.gov – Iowa Liquor Sales, 2024](https://data.iowa.gov/catalog/dataset/1261) · [data.gov catalog entry](https://catalog.data.gov/dataset/iowa-liquor-sales-2024) · [SQLBI Contoso Data Generator V2](https://github.com/sql-bi/Contoso-Data-Generator-V2-Data/releases/tag/ready-to-use-data) · [UCI Online Retail II](https://archive.ics.uci.edu/dataset/502/online+retail+ii) · [Kaggle Rossmann](https://www.kaggle.com/c/rossmann-store-sales)

### Recommendation: **A — Iowa Liquor Sales, 2024**
Why:
1. **It is real.** Interviewers trust real data more than generated data, and Ragavan can say exactly where it came from.
2. **It is genuinely store-level with geography** (store → city → county), which is what a branch MIS needs.
3. **Licence is clear** (CC BY 4.0): we may share a derived subset on GitHub as long as we credit the source.
4. **It is a distribution business.** Iowa is an alcohol "control state": the state itself is the wholesaler of spirits, and each row is a sale to a licensed retailer (grocery store, liquor store, convenience store). That is exactly the "distributor selling to retail accounts" setup common in Indian FMCG / pharma / beverage distribution — and similar to how TASMAC works in Tamil Nadu, which makes it easy to explain in a Chennai interview.
5. **It has cost and retail price**, so we can show a margin KPI, not just sales.

**Note on topic:** some candidates prefer to avoid alcohol data in a portfolio. If Ragavan prefers a neutral topic, option B (Contoso) is the fallback — same build plan, but the data is synthetic and its data licence is not stated, which we would have to say in the README.

**Attribution line (goes in README):** *Data: "Iowa Liquor Sales, 2024", Iowa Department of Revenue – Alcohol Operations Bureau, via data.iowa.gov, licensed CC BY 4.0. Subset selected, split into files and deliberately altered for training purposes by Ragavan K.*

### Download (approved and done on 5-Dec-2026, see §00 for the working URL)
| | |
|---|---|
| What | Full 2024 CSV export ("Iowa Liquor Sales, 2024", dataset 1261) |
| URL | `https://idh-be.iowa.gov/api/v1/datasets/1261/rows.csv` (redirects to the publisher's own Google Cloud export bucket) |
| Size | **Not published.** Estimate ≈ 500–700 MB (2.59 M rows × 23 columns). No account or API key needed |
| Where it goes | `data/raw_source/` — **git-ignored**, never pushed to GitHub. Only the small derived subset (~5–15 MB) is committed |
| How it's read | Python streams the file row by row (standard `csv` module), keeps only the chosen stores, writes the subset. No pandas needed |

### Data dictionary (source columns — verified from the publisher's `columns.json`)

| # | Column | Type | Meaning (plain language) | Used for |
|---|---|---|---|---|
| 1 | `invoice_id` | text | Unique ID of one invoice line (publisher's unique identifier) | De-duplication key |
| 2 | `ordered_on` | date | Date the store ordered/bought | Daily / weekly / monthly views |
| 3 | `store_no` | text | Store (retailer account) number | **Key** for joining to the Store Master |
| 4 | `store_name` | text | Store name as typed in the source | Replaced by clean name from master |
| 5 | `store_address` | text | Street address | Master only |
| 6 | `store_city` | text | City | Master |
| 7 | `store_zip_code` | text | ZIP code | Master |
| 8 | `county_fips_code` | text | County code | Master |
| 9 | `county_name` | text | County | → **Region** (sales zone) |
| 10 | `category_code` | text | Product category code | — |
| 11 | `category_name` | text | Category (e.g. vodka, whiskey) | Category pivot / slicer |
| 12 | `vendor_number` | text | Supplier number | — |
| 13 | `vendor_name` | text | Supplier name | Optional vendor view |
| 14 | `item_no` | text | Product code | — |
| 15 | `im_desc` | text | Product description | Top products (optional) |
| 16 | `pack` | integer | Bottles per case | — |
| 17 | `bottle_volume_ml` | decimal | Bottle size in ml | — |
| 18 | `state_bottle_cost` | decimal | Distributor's cost per bottle (USD) | **Gross margin** |
| 19 | `state_bottle_retail` | decimal | Price charged to the store per bottle (USD) | Gross margin |
| 20 | `sales_bottles` | integer | Bottles sold on the line | Volume KPI |
| 21 | `sales_dollars` | decimal | Line value in USD | **Main sales measure** |
| 22 | `sales_liters` | decimal | Volume in litres | Volume KPI |
| 23 | `sales_gallons` | decimal | Volume in gallons | Dropped (duplicate of litres) |

Amounts stay in **USD** — we do not convert to INR (conversion would add a made-up exchange-rate assumption).

### Subset plan (what goes into the project)
- **4 regions = 4 counties** with the largest cities: Polk (Des Moines) → *Central*, Linn (Cedar Rapids) → *East*, Scott (Davenport) → *Quad Cities*, Johnson (Iowa City) → *University*. (Final pick confirmed after looking at the data.)
- **10 stores per region = 40 stores**, chosen by a written rule: top 10 by 2024 sales among stores that ordered in all 12 months. If that gives more than ~150 k rows (too heavy for 32-bit Excel), drop to 8 per region.
- **Months:** Jan–Nov 2024 are the "history"; **December 2024 is held back** in `data/incoming_next_month/` to demonstrate the "new month arrives → one click" story live.

### How the files are split and "messied" (simulated — fully disclosed)
Python writes one CSV per **region × month** (`Sales_2024-01_Central.csv` … = 48 files), then applies a **fixed, seeded, documented** set of problems so that the result is the same every time:

| Region file style | Simulated problem | How the Python refresh script fixes it |
|---|---|---|
| Central | US dates `MM/DD/YYYY` | Date parsed with culture `en-US` |
| East | Indian/UK dates `DD-MM-YYYY`; headers in Title Case with spaces (`Store Name`); amounts as text with `$` and commas | Culture `en-GB`; headers standardised; `$`/`,` removed and typed as number |
| Quad Cities | ISO dates; **2 junk title lines** above the header; a **TOTAL row** at the bottom | Skip rows until the real header; filter out the TOTAL row |
| University | `05-Jan-2024` dates; store names in CAPS with extra spaces; **blank rows**; **~1 % duplicate lines**; columns in a different order | Trim/clean; remove blanks; de-duplicate on `invoice_id`; append by column **name**, not position |
| All regions | Store names spelled inconsistently (case, spaces, "Hy-Vee" vs "HyVee") | Name is ignored — the clean name comes from the **Store Master** via lookup on `store_no` |
| One file | Re-sent copy of March East (`…_RESENT.csv`) | De-duplication on `invoice_id` prevents double counting |
| One store code | A store that is **not in the master** (e.g. new outlet) | Shows in the **Exceptions** list as "Unmapped store" — not silently dropped |

The full list with row counts goes in `docs/messiness_log.md`, and a reconciliation check proves the cleaned totals equal the original real totals (§6).

### Targets (simulated — fully disclosed)
Public data has no sales targets, so we create them with **one transparent rule**, documented in the README:
`Monthly target = store's median 2024 monthly sales × that month's seasonality index × 1.05`, rounded to the nearest 100.
This produces a realistic mix of stores above and below target. (Alternative if you prefer: also download the 2023 file and use *"last year same month + 5 %"*, which is how many companies really set targets — but that doubles the download.)

---

## 3. Folder structure

```
01_Excel_MIS_Pack/
├── README.md                     ← GitHub front page (story, screenshots, how to run)
├── PROJECT_PLAN.md               ← this file
├── Refresh_MIS.bat               ← the "one click": runs scripts/refresh_mis.py
├── .gitignore                    ← ignores data/raw_source/, ~$ lock files, output/*.pdf (except sample)
├── workbook/
│   └── Iowa_Spirits_MIS_Pack.xlsx ← the deliverable (opens in WPS and Excel)
├── data/
│   ├── raw_source/               ← full public download (NOT committed)
│   ├── branch_exports/           ← 44 messy monthly files Jan–Nov (+ the re-sent file)
│   ├── incoming_next_month/      ← 4 December files for the live demo
│   └── reference/                ← store_master.csv, targets.csv, source_config.csv, expected_totals.csv
├── scripts/
│   ├── 01_make_subset.py         ← one-time: stream the big CSV, keep the 40 stores
│   ├── 02_make_branch_exports.py ← one-time: split by region × month and apply the documented mess
│   ├── 03_build_workbook.py      ← one-time: create the workbook layout (sheets, formulas, formats, charts)
│   ├── refresh_mis.py            ← EVERY MONTH: read folder → clean → append → de-dupe → check → write into workbook
│   └── load_next_month.py        ← demo helper: moves the December files into branch_exports
├── output/
│   └── sample/MIS_Report_2024-12.pdf  ← one sample PDF committed
└── docs/
    ├── data_dictionary.md
    ├── messiness_log.md
    ├── cleaning_steps.md         ← every cleaning step of refresh_mis.py explained in plain English
    ├── wps_click_by_click.md     ← how Ragavan builds the pivots/dashboard himself in WPS
    └── screenshots/*.png
```
Python uses only the standard library + `openpyxl` (already installed) — nothing new to install.

---

## 4. Workbook design (sheet by sheet)

| Sheet | Purpose |
|---|---|
| **Control** | Cover page (written by the refresh script): last refresh time, files loaded, row counts, ✔/✖ reconciliation checks, "how to refresh" steps |
| **Dashboard** | One page (A4 landscape): month selector, KPI cards, charts, top/bottom 5, alerts. This is what gets exported to PDF |
| **Monthly** | Region × Month matrix: actual, target, achievement %, MoM % with colour rules |
| **Weekly** | Week-by-week sales per region (pivot), week starting Monday |
| **Daily** | Day-by-day for the selected month with running total vs target ("are we on track?") |
| **Pivots** | Supporting pivot tables (region/month, category, store ranking) + filters (slicers if WPS offers them) |
| **StoreMonth** | Summary table (≈ 40 stores × 12 months ≈ 480 rows) written by the script + lookup formula columns |
| **Lookups** | Teaching sheet: VLOOKUP vs INDEX-MATCH vs XLOOKUP side by side, with a "results match?" check |
| **Exceptions** | Unmapped store codes, duplicates removed, rows with missing values, files loaded vs expected |
| **Masters** | `tbl_Stores` (store master + region), `tbl_TargetMatrix` (stores × months), `tbl_SourceConfig` (region → date format) |
| **Data** | `tbl_Sales` — the cleaned, appended line-level data (written by `refresh_mis.py`) |

---

## 5. Step-by-step build plan

### Step 1 — The refresh script (`scripts/refresh_mis.py`) — replaces Power Query
Written as small, named functions (one job each) with plain-English comments, so Ragavan can read it top to bottom. Order of work:

1. **Find the files** — list every `.csv` in `data/branch_exports/`; read **region and month from the file name** (`Sales_2024-03_East.csv`). Unknown file names are reported, not guessed.
2. **`clean_file()`** — one file in → clean rows out:
   1. Read the file as plain text rows (`csv` module).
   2. Find the real header row (the first row containing "invoice") and skip junk lines above it.
   3. **Standardise column names** (lower-case, trim, spaces → `_`), so `Store Name` = `store_name`; match columns **by name**, so a different column order doesn't matter.
   4. Drop blank rows and the `TOTAL` footer.
   5. Clean text: trim spaces, upper-case codes.
   6. Numbers: remove `$` and `,`, convert to number.
   7. Dates: parse with the region's format from `source_config.csv` (`%m/%d/%Y`, `%d-%m-%Y`, ISO, `%d-%b-%Y`). A date that doesn't fit is sent to Exceptions, never guessed.
3. **Append** all files → **remove duplicates on `invoice_id`** (count how many) → add `MonthStart`, `WeekStart` (Monday), `GrossMargin = (retail − cost) × bottles`, `Region` (from the store master; `UNMAPPED` if missing).
4. **Summarise** to store × month (sales, bottles, litres, margin, lines) → `tbl_StoreMonth` rows.
5. **Exceptions** — unmapped store codes, unreadable dates/amounts, duplicates removed, files read with row counts.
6. **Reconcile** — compare totals with `expected_totals.csv` (made from the original real data); write ✔/✖ on the Control sheet. If a check fails the script says so loudly (exit code ≠ 0) — the report shouldn't be sent.
7. **Write into the workbook** (details in Step 7).

`docs/cleaning_steps.md` explains each step, and also shows the **equivalent Power Query step** for each one — useful for interviews, clearly labelled as "how this would be done in Excel Power Query", not as something built here.

### Step 2 — Lookup design (why each formula is there)
| Where | Formula pattern | Teaches |
|---|---|---|
| `tbl_StoreMonth[StoreName]` | `=XLOOKUP([@store_no], tbl_Stores[store_no], tbl_Stores[StoreName], "UNMAPPED")` | XLOOKUP with a built-in "not found" value (tested working in WPS) |
| `tbl_StoreMonth[Region]` | `=INDEX(tbl_Stores[Region], MATCH([@store_no], tbl_Stores[store_no], 0))` wrapped in `IFERROR(…,"UNMAPPED")` | INDEX-MATCH — the version-safe classic (works in every Excel/WPS) |
| `tbl_StoreMonth[Target]` | `=INDEX(TargetMatrix, MATCH([@store_no], TargetStores,0), MATCH([@MonthStart], TargetMonths,0))` | **Two-way lookup** (row + column) — targets are kept in the matrix layout managers actually send |
| `tbl_StoreMonth[Ach%]` | `=IFERROR([@Sales]/[@Target], "")` | Ratio KPI with divide-by-zero guard |
| Lookups sheet | `VLOOKUP(key, tbl_Stores, 2, FALSE)` vs INDEX-MATCH vs `XLOOKUP(key, tbl_Stores[store_no], tbl_Stores[StoreName], "Not found")` + a check column `=IF(B5=C5,"✔","✖")` | Ragavan can explain the differences (exact match, left lookup, default value, column-insert safety) |

### Step 3 — Pivot Tables (built in WPS) and filters
- **PT_RegionMonth** — Rows: Region; Columns: Month; Values: Sales (sum). Used by the Monthly sheet & trend chart.
- **PT_Weekly** — Rows: WeekStart; Columns: Region; Values: Sales.
- **PT_Daily** — Rows: ordered_on; Values: Sales, Running total (Show Values As → Running Total In).
- **PT_Category** — Rows: Category; Values: Sales, % of grand total.
- **PT_StoreRank** — Rows: StoreName; Values: Sales; sorted descending.
- **Filtering:** slicers if WPS offers them once a pivot exists (not on the Insert tab — to be checked); otherwise pivot **Report Filters** (Region, Month, Category) + the dashboard's month drop-down.
- Pivots are set to **"refresh data when opening the file"**, so after the script writes new data, opening the workbook in WPS updates them.
- Pivot charts: monthly trend (column), category mix (bar).
- **Who builds the pivots:** Python's `openpyxl` cannot create pivot tables, and WPS can't be scripted. So pivots are made **once, by hand in WPS** — by Ragavan following `docs/wps_click_by_click.md` (good practice for him), or by me clicking through WPS on screen with your approval. They then keep working every month.

### Step 4 — Dashboard layout (one A4 landscape page)
```
┌───────────────────────────────────────────────────────────────────────┐
│ Iowa Spirits Distribution — Regional MIS     Month: [Dec-2024 ▼]       │
│ Last refreshed: 05-Dec-2026 21:40   Source files: 48   Checks: ✔       │
├──────────┬──────────┬──────────┬──────────┬──────────┬────────────────┤
│ Sales    │ Target   │ Achieved │ MoM %    │ YTD Sales│ Gross margin % │
│ $1.23 M  │ $1.18 M  │ 104 % ●  │ +6.2 % ▲ │ $13.4 M  │ 33.1 %         │
├──────────┴──────────┴──────────┼──────────┴──────────┴────────────────┤
│ Region table: Sales | Target |  │ Chart: monthly Actual vs Target       │
│ Ach% (red/amber/green) | MoM    │ (12 months, line + columns)           │
├─────────────────────────────────┼──────────────────────────────────────┤
│ Top 5 stores (sales, Ach%)      │ Bottom 5 stores (sales, Ach%)        │
├─────────────────────────────────┴──────────────────────────────────────┤
│ ALERTS: stores < 90 % of target · MoM drop > 20 % · unmapped store codes│
└───────────────────────────────────────────────────────────────────────┘
```
- **Month selector** = data-validation drop-down (named cell `ReportMonth`). KPI cards use formulas, so they always match the selected month; pivot filters (or slicers) drive the pivot-based views.
- **Conditional formatting:** Achievement ≥ 100 % → **green**; 90–99.9 % → **amber**; < 90 % → **red**. MoM → ▲/▼ icon set. Store sales → data bars.
- Top/Bottom 5 use dynamic arrays (tested in WPS): `=TAKE(SORT(FILTER(SM[[StoreName]:[Ach%]], SM[MonthStart]=ReportMonth), 3, -1), 5)` — or, if `TAKE` isn't available, `INDEX(SORT(FILTER(…),3,-1), SEQUENCE(5), {1,2,3})`. Alerts list: `=FILTER(…, (SM[MonthStart]=ReportMonth)*(SM[Ach%]<0.9), "No alerts")`. The Excel-2019-safe alternative (`LARGE` + INDEX-MATCH helper column) is shown on the Lookups sheet for comparison.

### Step 5 — KPI definitions (exact formulas)
`SM` = `tbl_StoreMonth`, `RM` = `ReportMonth` (first day of the selected month)

| KPI | Meaning | Formula |
|---|---|---|
| Sales | Value sold to stores in the month (USD) | `=SUMIFS(SM[Sales], SM[MonthStart], RM)` |
| Target | Sum of store targets | `=SUMIFS(SM[Target], SM[MonthStart], RM)` |
| Achievement % | Sales ÷ Target | `=IFERROR(Sales/Target, 0)` |
| Variance | Sales − Target | `=Sales − Target` |
| MoM % | Change vs previous month | `=IFERROR(Sales / SUMIFS(SM[Sales], SM[MonthStart], EDATE(RM,-1)) − 1, "")` |
| YTD Sales | Jan 1 to end of selected month | `=SUMIFS(SM[Sales], SM[MonthStart], ">="&DATE(YEAR(RM),1,1), SM[MonthStart], "<="&RM)` |
| YTD Achievement % | YTD sales ÷ YTD target | same pattern on Target |
| Gross margin % | (retail − cost) × bottles ÷ sales | `=SUMIFS(SM[GrossMargin], SM[MonthStart], RM) / Sales` |
| Bottles / Litres | Volume sold | `SUMIFS` on bottles / litres |
| Stores below target | Count with Ach% < 100 % | `=COUNTIFS(SM[MonthStart], RM, SM[Ach%], "<1")` |
| Daily run-rate needed | For a part-month: what is needed per remaining day to hit target | `=(Target − MTD Sales) / remaining order days` |

### Step 6 — Daily / weekly / monthly views
- **Daily:** selected month, one row per date, sales, running total, straight-line target line → "on track / behind".
- **Weekly:** weeks start Monday; regions side by side; week-on-week %.
- **Monthly:** 12-month region matrix with colour rules (the classic monthly MIS).

### Step 7 — The "one click" (`Refresh_MIS.bat` + writing into the workbook) — replaces the VBA macro
`Refresh_MIS.bat` is two lines: go to the project folder and run `py scripts\refresh_mis.py`; the window stays open so the user can read the result ("48 files, 1,23,456 rows, all checks ✔").

**How the script updates the workbook without breaking it.** An `.xlsx` file is really a zip folder of XML files. If Python re-saves the whole workbook with `openpyxl`, the pivots and charts built in WPS can be lost. So the script does a **surgical update**:
1. Checks the workbook is **closed** (WPS locks it) — otherwise it stops and says "close the workbook first".
2. Makes a timestamped **backup copy** in `workbook/backup/`.
3. Replaces **only** the data sheets inside the zip (`Data`, `StoreMonth` values, `Exceptions`, `Control`), updates each table's range, and leaves formulas, pivots, charts and formatting untouched.
4. Marks pivots "refresh on open" and the workbook "recalculate on open".

This is the main technical risk of W1, so it is tested first in the build. **Fallback** if WPS doesn't accept it: the script re-creates the whole workbook each run with `openpyxl` (formulas, formatting, charts all from code), and the pivot views become formula-based (SUMIFS/FILTER) plus one pivot that is refreshed by hand. Whichever works is documented honestly.

**PDF:** WPS can't be driven by a script, so the last step is manual: *Tools → Export to PDF* (or *File → Export to PDF*), saved as `output\MIS_Report_<yyyy-mm>.pdf`. The Dashboard sheet's print area and page setup (A4 landscape, fit to 1 page) are pre-set, so it's two clicks.

**Demo helper:** `py scripts\load_next_month.py` moves the December files from `incoming_next_month` into `branch_exports`, so "new month in → one click" can be shown in 30 seconds.

### Step 8 — Verification (done by me in Phase 3, shown on the Control sheet)
- Row count after cleaning = expected count from Python (`expected_totals.csv`), per month.
- Total sales after cleaning = total of the **original real data** for those stores (proves the clean-up neither lost nor doubled anything).
- Duplicates removed = number deliberately injected.
- Number of files read = number of files in the folder.
- Workbook opens in **WPS** after a refresh with **no** repair warning; pivots and formulas show the new data; PDF export works; December demo works (Jan–Nov → add Dec → `Refresh_MIS.bat` → open in WPS → December appears).
- Bonus check: the same workbook also opens in Excel 2019 (dynamic-array cells may show `#NAME?` there — that's expected and noted in the README).

---

## 6. What the finished README / screenshots will show
1. **3 screenshots:** folder with Jan–Nov files → drop in December + double-click `Refresh_MIS.bat` (console output with ✔ checks) → updated dashboard in WPS.
2. Dashboard screenshot (with red/amber/green).
3. A short snippet of `refresh_mis.py` (e.g. the de-duplication step) — shows the cleaning logic.
4. Before / after: a raw messy file next to the cleaned table.
5. Lookups sheet (VLOOKUP vs INDEX-MATCH vs XLOOKUP).
6. Control sheet with all checks ✔.
7. Sections: business problem · how to run (3 steps) · features · KPI definitions · data source & licence & **what was simulated** · tools (WPS Spreadsheets + Python) · what I learned.

Screenshots are taken of the real WPS window (with your approval for screen access), saved as PNG files.

---

## 7. Interview talking points (Ragavan should be able to say these in his own words)
1. **"Tell me about the project."** — "MIS teams spend hours every month combining branch files. I built a pack where the monthly files go in a folder, one double-click runs a Python script that cleans and combines them, and the WPS workbook's dashboard and pivots update. I used real public sales data from the Iowa state government — 40 stores, about X lakh rows (filled in after the build) — and I deliberately made the files messy the way branch exports usually are, so the cleaning logic is tested."
2. **Why automate instead of copy-paste?** Repeatable, every step is written down in code, new files are picked up automatically, fewer manual errors, and checks run every time.
3. **Why Python and not Power Query?** "I used WPS Spreadsheets, which doesn't have Power Query, so I wrote the same steps in Python. In Excel I would do the folder-append with Power Query — the steps map one-to-one (I documented the mapping)." *(Only say he can do it in Power Query once he has actually practised it.)*
4. **How do you handle different date formats?** Each region's format is in a small config file; the script parses dates with the right format and sends anything that doesn't fit to Exceptions. Never let the spreadsheet guess.
5. **How do you stop double counting?** De-duplicate on the unique `invoice_id`; the re-sent March file proves it.
6. **VLOOKUP vs INDEX-MATCH vs XLOOKUP?** VLOOKUP can't look left and breaks if columns are inserted; INDEX-MATCH fixes both and works in all versions; XLOOKUP is simpler and has a built-in "not found" value but needs Excel 2021/365 or WPS.
7. **What if a store code isn't in the master?** It is flagged in Exceptions as "UNMAPPED" — never silently dropped — so the master can be updated.
8. **How do you know the numbers are right?** Reconciliation checks: row counts and totals match the source; the script reports a failure loudly so a wrong report isn't sent.
9. **How were targets set?** Honest answer: public data has no targets; I used a documented rule (median × seasonality × 1.05). In a company they come from the sales plan.
10. **What would you improve?** Schedule the script (Windows Task Scheduler); generate the PDF automatically; move to Power BI / a database when data grows; in an Excel company, replace the Python step with Power Query.
11. **Link to his real experience** (from his resume only): at HIG AI Automation LLP he built weekly Excel dashboards tracking 10+ KPIs — this project automates the data-preparation part that those dashboards depend on.

---

## 8. Phase 2 — Tooling inventory

| Need | Status on this PC | Action needed |
|---|---|---|
| **WPS Office (Spreadsheets)** — the main app | ✅ **WPS Office 2019 Store edition v12.2.0.21936, 32-bit, free** — XLOOKUP/FILTER/SORT, pivots, PDF export work; ❌ no Power Query, ❌ no VBA, ❌ no script automation (tested, §0A) | W1 chosen — pivots made by hand once; checks done on screen |
| Microsoft Excel desktop | ✅ Excel 2019 ProPlus, 32-bit (Power Query + VBA ✅, XLOOKUP/dynamic arrays ❌) | Optional compatibility check only — not used in the build |
| Python 3.10 (`py`) | ✅ with `openpyxl`, `Pillow`. ❌ no pandas/numpy/pywin32 | Not needed — standard `csv` module is enough; no installs required |
| 7-Zip | ❌ not installed | Only needed if we switch to Contoso (fallback) |
| `xlsx` skill (Claude) | ✅ available | Used for openpyxl conventions/checks |
| `pdf` skill (Claude) | ✅ available | Used to check the exported PDF |
| Computer-use (desktop control) | ✅ available; WPS Office access already approved once (needs approval again in a new session) | To build the pivots in WPS (if you want me to), check the refreshed workbook, export the PDF and take README screenshots. Note: WPS drop-down menus are not visible to it, so ribbon buttons and keyboard paths are used |
| Plugins / connectors | Not needed | — |
| Accounts / API keys | **None needed** for the Iowa data (open download, no key) | Kaggle account/token only if we switched to Rossmann (not recommended) |
| Microsoft account (Excel for the web) | Optional | Only to demonstrate XLOOKUP if Ragavan has no Excel 2021/365 — **he signs in himself** |
| GitHub account | Ragavan's own | **Ragavan creates the repo and pushes himself** (nothing is committed or pushed by me) |
| git | ✅ installed (`gh` CLI not installed — not needed) | — |

### Realistic build path (W1)
1. **Python** (`scripts/01`, `02`): stream the 2024 CSV → 40-store subset → masters/targets → 48 messy files + `expected_totals.csv`.
2. **Python** (`scripts/03_build_workbook.py`, openpyxl): create the `.xlsx` layout — sheets, tables, XLOOKUP/SUMIFS/FILTER formulas, conditional formatting, data validation, native charts, Dashboard print setup.
3. **Python** (`scripts/refresh_mis.py`): first run fills the data; test the surgical update (Step 7) by opening the result in WPS.
4. **Pivots in WPS** — built once by hand (Ragavan, or me on screen with your approval), set to refresh on open.
5. **Verify in WPS** (on screen): no repair warning, numbers match the Control checks, December demo works, *Export to PDF* works.
6. **Screenshots + README**, and `docs/wps_click_by_click.md` so Ragavan can rebuild the pivots and dashboard himself.

---

## 9. Decisions needed from you before I build

0. ~~WPS option~~ — **decided: W1 (WPS + Python)**. Items 2 and 3 below no longer apply (XLOOKUP works in WPS; there is no macro).
1. **Approve the dataset and the download** ← *the only open decision* — Iowa Liquor Sales 2024, `https://idh-be.iowa.gov/api/v1/datasets/1261/rows.csv`, est. 500–700 MB, no account needed. *(Or choose Contoso csv-10k, 5.16 MB, synthetic — would also need 7-Zip or a Python 7z package installed.)*
2. ~~Which Excel does Ragavan have~~ — settled: XLOOKUP works in WPS.
3. ~~How to put the macro into the workbook~~ — no macro in W1.
3a. **Who builds the pivots in WPS** (can be decided later, at that step): me on screen with your approval, or Ragavan following `docs/wps_click_by_click.md`.
4. **Targets rule** — rule-based from 2024 (default) or last-year-plus-5 % (needs the 2023 file too, another ~0.5–0.7 GB).

---

## 10. Honesty rules for this project
- Data source, licence and every simulated change (file split, messiness, targets) are stated in the README.
- No invented company, clients, or results. The README says it is a **portfolio project built on public data**.
- Only facts from Ragavan's actual resume are referenced.

---

## 11. Time estimate

| Phase | Who | Time |
|---|---|---|
| Data download + subset + messy files | Claude (scripted) | ~1 hour (download speed dependent) |
| Workbook layout + refresh script (incl. testing the surgical update in WPS) | Claude | 3–5 hours |
| Pivots in WPS, verification, December demo, screenshots, README | Claude on screen (with your approval) or Ragavan | 2–3 hours |
| **Ragavan: study + rebuild key parts himself** | Ragavan | **12–16 hours over ~4–5 days** |
| — Read and run `refresh_mis.py`, change one cleaning rule himself | | 3–4 h |
| — Lookups (XLOOKUP/FILTER), SUMIFS KPIs, conditional formatting in WPS | | 3 h |
| — Pivots, filters, dashboard layout in WPS | | 3–4 h |
| — Learn the Power Query equivalents from `cleaning_steps.md` (optional, in Excel) | | 2–3 h |
| — Practise the 2-minute interview explanation | | 1 h |
