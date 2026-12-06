# Python scripts guide

All scripts are in `scripts/`. Run them from the project folder with `py` (Python 3.10+).

| Script | When it runs | Needs | Reads | Writes |
|---|---|---|---|---|
| `refresh_mis.py` | **Every month** (via `Refresh_MIS.bat`) | Standard library only | `data/branch_exports/*.csv`, `data/reference/*` | The data sheets inside `workbook/Iowa_Spirits_MIS_Pack.xlsx` + a backup in `workbook/backup/` |
| `mis_config.py` | Imported by the other scripts | – | – | – (settings only) |
| `load_next_month.py` | Demo only | Standard library | `data/incoming_next_month/` | Moves files into `data/branch_exports/` (or back with `--undo`) |
| `01_make_subset.py` | One time | Standard library | The 552 MB public download | `data/raw_source/subset_2024.csv`, `data/reference/*` |
| `02_make_branch_exports.py` | One time | Standard library | `subset_2024.csv` | The messy branch CSVs, `docs/messiness_log.md` |
| `03_build_workbook.py` | One time | `openpyxl` | `mis_config.py` | The workbook layout, formulas, formatting and charts |

The order to build everything from nothing is `01` → `02` → `03` → `refresh_mis.py`, then add the pivots by hand ([wps_click_by_click.md](wps_click_by_click.md)). In normal monthly use, only `refresh_mis.py` runs.

---

## refresh_mis.py: the monthly refresh

This is the core of the project. It does the job that Power Query does in Excel.

**Run:** double-click `Refresh_MIS.bat`, or

```powershell
py scripts\refresh_mis.py
```

**Main functions:**

| Function | What it does |
|---|---|
| `standard_column_name()` | `"Invoice ID"` / `"invoice id"` → `invoice_id` |
| `to_number()` | `"$1,234.50"` → `1234.5`; returns None for bad values |
| `clean_file()` | Cleans one branch CSV: finds the real header row, maps columns by name, skips blank and TOTAL rows, reads the zone's date format, converts numbers. Problems go to the exceptions list instead of stopping the run. |
| `build_everything()` | Reads every file, removes duplicate `invoice_id`s, joins the store master (region, clean name; `UNMAPPED` if missing), adds MonthStart / WeekStart, builds the store × month summary and runs the reconciliation checks against `expected_totals.csv`. |
| `store_month_formulas()` | The spreadsheet formulas written into each StoreMonth row (XLOOKUP name, INDEX-MATCH region, two-way target lookup, Ach %, MoM %, rank). |
| `sheet_rows()` | Turns the results into rows for the Data, StoreMonth, Stores, Targets, Exceptions, Files and Checks sheets. |
| `write_workbook()` | Updates the `.xlsx` **in place** (see below). |
| `workbook_is_open()` | Stops the run if WPS/Excel has the file open (looks for the `~$` lock file). |

**How the workbook is updated without breaking it.** openpyxl cannot keep pivot tables or slicers. So the script does not load and re-save the workbook. It treats the `.xlsx` as the zip file it is:

1. Copies the workbook to `workbook/backup/` (keeps the last 5).
2. Copies every part of the zip unchanged, except:
   - each data sheet's `<sheetData>` (the cells) is replaced with the new rows, keeping the existing cell styles;
   - each table's range (`ref`) is resized to the new row count;
   - pivot caches are set to `refreshOnLoad="1"` and pivot tables to `useAutoFormatting="0"` (so column widths stay put);
   - the workbook is set to fully recalculate when it opens, and the old calculation chain is removed.
3. Everything made in WPS (pivots, slicer, charts, colours, drop-downs) is kept as it was.

**Exit code:** 0 when all checks pass, 1 when any check fails. `Refresh_MIS.bat` shows a warning in that case.

---

## mis_config.py: settings in one place

Folder paths, the list of regions, the columns every branch file must have, and the column list and number format of each data sheet. To add a column or move a folder, change it here only.

## load_next_month.py: "new month" demo

```powershell
py scripts\load_next_month.py --undo
```
Moves the December files out to `data/incoming_next_month/`. Refresh, and the report shows November.

```powershell
py scripts\load_next_month.py
```
Moves them back. Refresh again, and the report moves to December by itself.

## 01_make_subset.py: pick the real data (one time)

Streams the 2.6-million-row public file row by row (it never loads it all into memory). It keeps 4 counties, picks 10 regular stores per county with a fixed random seed (2024), and keeps one extra store out of the master on purpose. It then writes the subset, the store master, the simulated targets and the true totals used later for reconciliation.

```powershell
py scripts\01_make_subset.py data\raw_source\iowa_liquor_sales_2024_1261_rows.zip
```

## 02_make_branch_exports.py: make the messy branch files (one time)

Splits the subset into one CSV per zone per month and gives each zone its own "branch system" style: different date formats, header styles, column order, money as text, junk title lines, TOTAL rows, blank rows, duplicates and a re-sent file. Every change is logged in [messiness_log.md](messiness_log.md). The numbers stay real; only the layout is simulated.

```powershell
py scripts\02_make_branch_exports.py
```

## 03_build_workbook.py: build the workbook layout (one time)

Creates all 15 sheets with openpyxl:
- formulas (SUMIFS, XLOOKUP, INDEX-MATCH, FILTER, EDATE, COUNTIFS, SUMPRODUCT);
- named cells (`ReportMonth`, `MonthList`) and the month drop-down;
- conditional formatting: traffic-light colours via `ach_colours()`, MoM colours via `mom_colours()`, plus data bars;
- combo charts (`sales_target_combo()`: sales as columns, target as a line);
- the A4 landscape print setup.

```powershell
py scripts\03_build_workbook.py --force
```

`--force` is needed when the workbook already exists. Rebuilding **drops the pivot tables**, because openpyxl cannot write them; add them again in WPS with [wps_click_by_click.md](wps_click_by_click.md).

**Note on colours:** `cf_fill()` sets both the foreground and background colour of a conditional-format fill. Highlight rules use the background colour, so a fill with only `fgColor` shows no colour in WPS or Excel.
