# Cleaning steps (what `scripts/refresh_mis.py` does)

The refresh is written in Python, using the standard library only. The free WPS Spreadsheets has no Power Query, so the script does that job.

The right-hand column shows the Power Query step that would do the same thing in Excel. It is there for comparison only: **this project does not use Power Query.**

| # | Step | How it is done here | Excel Power Query equivalent |
|---|---|---|---|
| 1 | Read every CSV in `data/branch_exports/` | `glob("*.csv")` | Get Data → From Folder → Combine |
| 2 | Know the zone and month of each file | File name `Sales_YYYY-MM_Zone.csv` (regex). Zone settings (date format) come from `data/reference/source_config.csv`. A file with an unknown name goes to Exceptions. | Add column from `[Name]` + merge with a parameter table |
| 3 | Skip junk title lines (Quad Cities files) | The header is the first row that contains "invoice" | Remove Top Rows + Promote Headers |
| 4 | Same column names everywhere ("Invoice ID", "invoice_id") | Lower-case; spaces and dots become `_` | Rename Columns / Transform Column Names |
| 5 | Columns in a different order (University files) | Columns are picked **by name**, not by position | (automatic when combining by name) |
| 6 | Missing required column | The file goes to Exceptions ("Missing columns"); the other files still load | Error handling in the custom function |
| 7 | Blank rows, TOTAL footer row | Skipped | Remove Blank Rows; Filter Rows `<> "TOTAL"` |
| 8 | Four date formats | Each zone's format from `source_config.csv` (`%m/%d/%Y`, `%d-%m-%Y`, `%Y-%m-%d`, `%d-%b-%Y`). A date that cannot be read goes to Exceptions. | Change Type with Locale |
| 9 | Money stored as text `"$1,234.50"` (East files) | Remove `$` and `,`, then convert to a number. A bad number goes to Exceptions. | Replace Values + Change Type |
| 10 | Messy store names (case, extra spaces, "HyVee") | Spaces trimmed. The **official name comes from the store master**, so messy names never reach the report. | Trim / Clean + Merge Queries |
| 11 | Duplicate lines and a re-sent file | Keep the first line for each `invoice_id`; the rest are counted per file and listed on the Exceptions sheet | Remove Duplicates |
| 12 | Region for each store | Look up `store_no` in `data/reference/store_master.csv`. A store not in the master becomes Region `UNMAPPED`, gets an Exceptions row, and the Dashboard shows an alert. | Merge Queries (left outer join) |
| 13 | Month and week columns | `MonthStart` = first day of the month; `WeekStart` = the Monday of that week | Date.StartOfMonth / Date.StartOfWeek |
| 14 | Store × month summary | Sales, bottles, litres and line count per store per month (the `StoreMonth` sheet) | Group By |
| 15 | Reconciliation | For each month: 4 zone files present, row count = source, sales = source (to 0.01). The source totals are in `data/reference/expected_totals.csv`. One `ALL CHECKS` row says PASS or FAIL. | (manual checks in Excel) |
| 16 | Write into the workbook | Back up the workbook. Rewrite only the data sheets inside the `.xlsx` zip. Resize the tables. Set pivots to refresh and formulas to recalculate on open. Everything else made in WPS is kept. | Close & Load |

**Safety:**
- The script stops if the workbook is open: it checks for the `~$` lock file.
- It keeps the last 5 backups in `workbook/backup/`.
- It returns an error code when any check fails, and `Refresh_MIS.bat` then says so.
