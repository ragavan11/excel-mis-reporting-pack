# WPS Spreadsheets: click-by-click

The steps were done in WPS Office (free, version 12.2) on Windows.

> **Note:** in this WPS version, **PivotTable needs you to be signed in to a (free) WPS account**. Without it, clicking PivotTable opens a login window. Everything else (formulas, charts, Export to PDF) works without signing in.

## 1. Re-create the pivot tables

Do this only after rebuilding the workbook with `03_build_workbook.py --force`, which removes the pivots.

**Pivot 1: Sales by region and month**
1. Open the **Data** sheet and click any cell inside the table (e.g. B2).
2. **Data → PivotTable.** The range is filled in as `tbl_Sales`. Use the table name, not `A1:Q…`, so the pivot follows the table when it grows.
3. Choose **Existing worksheet**, type `Pivots!$B$6`, then click **OK**.
4. In the field list, drag:
   - **Region** to *Rows*;
   - **MonthStart** to *Columns*;
   - **sales_dollars** to *Values* (Sum).
5. Select the numbers and press **Ctrl+Shift+1** for the thousands format.

**Pivot 2: Sales by category and region**
1. Do steps 1–2 above again.
2. Choose **Existing worksheet**, type `Pivots!$B$34`, then click **OK**.
3. Drag **category_name** to *Rows*, **Region** to *Columns* and **sales_dollars** to *Values*.

**Slicer:**
1. Click inside pivot 1.
2. **PivotTable Analyse → Insert Slicer**, tick **category_name**, then **OK**.
3. Drag the slicer to around B17.

**Refresh on open.** You don't need to do anything here: `refresh_mis.py` sets every pivot cache to "refresh when the file opens" and turns off "autofit column widths" each time it runs.

Then **Ctrl+S**, keep the `.xlsx` format, and close.

## 2. Monthly routine

1. Save the branch CSVs into `data\branch_exports\`, then close the workbook.
2. Double-click `Refresh_MIS.bat`. It should end with `ALL CHECKS ... PASS`.
3. Open the workbook. On the **Control** sheet, *All reconciliation checks* must say **PASS**.
4. **Dashboard** sheet: cell **C3** has a drop-down. It shows the latest month by default; pick another month to see that one.
5. **Tools → Export to PDF**:
   - set *Export range* to **Active sheet**;
   - set *Save Path* to the `output\` folder;
   - click **Export to PDF**.
   
   The page is already set to A4 landscape, fit to one page.

## 3. Notes found while testing WPS

- XLOOKUP, FILTER, SORT, UNIQUE, LET, SUMIFS, EDATE and structured references (`tbl_Sales[Region]`) all work.
- In charts, WPS draws `#N/A` and blank cells as 0. That is why:
  - monthly charts use columns for sales (a month not loaded yet is an empty column);
  - the Daily chart reads helper columns that stay flat after the last day of the month.
- Category labels that are real dates make WPS use a date axis, which draws thin columns. The builder therefore writes month labels as text (`TEXT(date,"mmm-yy")`).
