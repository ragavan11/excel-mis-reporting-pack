# Data dictionary

## Branch export files (`data/branch_exports/Sales_YYYY-MM_Zone.csv`)

All files share the same 14 fields; only the column order, header style, date format and money format differ by zone (see `messiness_log.md`).

| Field | Meaning | Example |
|---|---|---|
| invoice_id | Invoice line number from the state system (unique per line) | INV-65842000001 |
| ordered_on | Order date | 01/02/2024 (Central), 02-01-2024 (East), 2024-01-02 (Quad Cities), 02-Jan-2024 (University) |
| store_no | Store (licensee) number. Text: one store is `010138` with a leading zero | 2622 |
| store_name | Store name as typed by the branch (messy) | `HY-VEE FOOD STORE / IOWA CITY  ` |
| store_city, county_name | Store location | Iowa City, Johnson |
| category_name | Spirits category | 100% AGAVE TEQUILA |
| vendor_name | Supplier | DIAGEO AMERICAS |
| item_no, im_desc | Product number and description | 11788, BLACK VELVET |
| bottle_volume_ml | Bottle size in ml | 750 |
| sales_bottles | Bottles sold on the line | 12 |
| sales_dollars | Sale value in USD (text with `$` in East files) | 450.00 / "$450.00" |
| sales_liters | Volume sold in litres | 9.00 |

## Reference files (`data/reference/`)

| File | Contents |
|---|---|
| store_master.csv | store_no, StoreName (clean), City, County, **Region**, Address, Zip. 40 stores. Store 9001 is left out on purpose. |
| targets.csv | store_no × 12 months (`2024-01` … `2024-12`), USD. **Simulated** (see README). |
| source_config.csv | zone, file_tag (as in the file name), date_format, notes |
| expected_totals.csv | True rows / sales / bottles per zone per month, taken from the real data. Used by the reconciliation checks. |
| selection_summary.txt | Which stores were picked and why; the seasonality used for targets |

## Workbook tables (filled by the refresh)

**tbl_Sales** (Data sheet), one row per cleaned invoice line:

| Column | Meaning |
|---|---|
| invoice_id, ordered_on | As in the source; the date is a real date value |
| MonthStart | First day of the month (for monthly grouping) |
| WeekStart | Monday of the week (for weekly grouping) |
| SourceZone | Zone of the file the line came from |
| store_no | Store number (text) |
| StoreName, Region, City | **From the store master.** `UNMAPPED` if the store is not in it |
| category_name, vendor_name, item_no, im_desc | Product fields from the source |
| bottle_volume_ml, sales_bottles, sales_dollars, sales_liters | Numbers |

**tbl_StoreMonth** (StoreMonth sheet), one row per store per month:

| Column | Written by | Meaning |
|---|---|---|
| store_no, MonthStart, Sales, Bottles, Litres, Lines | refresh script | Totals for the store and month |
| StoreName | formula | `XLOOKUP` in tbl_Stores ("Store 9001 (not in master)" if missing) |
| Region | formula | `INDEX-MATCH` in tbl_Stores (`UNMAPPED` if missing) |
| Target | formula | Two-way `INDEX` + 2 × `MATCH` on the Targets sheet |
| Ach% | formula | Sales ÷ Target |
| PrevSales, MoM% | formula | `SUMIFS` for `EDATE(month,-1)`; Sales ÷ PrevSales − 1 |
| RankDesc, RankAsc | formula | Rank within the month (`COUNTIFS`) |
| KeyDesc, KeyAsc | formula | `"yyyy-mm|rank"`, used by the Top/Bottom 5 lists |

**Other tables:**
- tbl_Stores and tbl_Targets: copies of the reference files.
- tbl_Exceptions: Type, File, Detail, Rows, Sales.
- tbl_Files: File, Zone, Month, RowsRead, RowsKept, Sales.
- tbl_Checks: Check, Expected, Actual, Status (PASS / FAIL / CHECK / INFO), Note.

**Named cells:**
- `ReportMonth` = Dashboard!C3. This is the month picker. It defaults to the latest month loaded.
- `MonthList` = the 12 months on the Calendar sheet. It feeds the drop-down.
