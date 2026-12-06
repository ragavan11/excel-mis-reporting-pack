"""
03_build_workbook.py  -  ONE-TIME: create the MIS workbook layout (run once; then use Refresh_MIS.bat)

Creates workbook/Iowa_Spirits_MIS_Pack.xlsx with:
  Control    - status of the last refresh + how to run the pack
  Dashboard  - one-page management report (month drop-down, KPI cards, region table,
               top/bottom 5 stores, alerts, charts) - this is what gets exported to PDF
  Monthly    - region x month matrix: sales, target, achievement %
  Weekly     - week-by-week sales per region
  Daily      - day-by-day sales for the selected month vs a straight-line target
  Pivots     - place for the pivot tables (built by hand in WPS, see docs)
  Lookups    - VLOOKUP vs INDEX-MATCH vs XLOOKUP side by side
  StoreMonth, Data, Exceptions, Files, Checks, Stores, Targets - data sheets the refresh fills
  Calendar   - list of months and weeks used by drop-downs and the weekly view

Formulas use the spreadsheet's own functions (SUMIFS, XLOOKUP, FILTER ...) so the report
recalculates by itself in WPS Spreadsheets / Excel after every refresh.
"""
import os
import sys
from datetime import date, timedelta

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from mis_config import DATA_SHEETS, NUMBER_FORMATS, REGIONS, WORKBOOK  # noqa: E402

NAVY = "1F3864"
LIGHT = "D9E2F3"
INPUT = "FFF2CC"
GREEN, AMBER, RED = "C6EFCE", "FFEB9C", "FFC7CE"
GREEN_T, AMBER_T, RED_T = "006100", "9C5700", "9C0006"

TITLE = Font(name="Calibri", size=16, bold=True, color=NAVY)
H2 = Font(name="Calibri", size=12, bold=True, color=NAVY)
HEAD = Font(name="Calibri", bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor=NAVY)
CARD_FILL = PatternFill("solid", fgColor=LIGHT)
INPUT_FILL = PatternFill("solid", fgColor=INPUT)
THIN = Side(style="thin", color="A6A6A6")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
SM = "tbl_StoreMonth"


def cf_fill(colour):
    """Fill for a conditional-format rule. Highlight rules read the BACKGROUND colour,
    so set both colours (fgColor alone shows nothing in WPS / Excel)."""
    return PatternFill(fill_type="solid", start_color=colour, end_color=colour)


def header_row(ws, row, col, labels, widths=None):
    for i, label in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=label)
        c.font, c.fill, c.alignment, c.border = HEAD, HEAD_FILL, CENTER, BOX
        if widths:
            ws.column_dimensions[get_column_letter(col + i)].width = widths[i]


def ach_colours(ws, rng):
    """Green >= 100%, amber 90-99.9%, red < 90% (blank cells untouched)."""
    ws.conditional_formatting.add(rng, FormulaRule(
        formula=[f'AND(ISNUMBER({rng.split(":")[0]}),{rng.split(":")[0]}>=1)'],
        fill=cf_fill(GREEN), font=Font(color=GREEN_T, bold=True)))
    ws.conditional_formatting.add(rng, FormulaRule(
        formula=[f'AND(ISNUMBER({rng.split(":")[0]}),{rng.split(":")[0]}>=0.9,{rng.split(":")[0]}<1)'],
        fill=cf_fill(AMBER), font=Font(color=AMBER_T, bold=True)))
    ws.conditional_formatting.add(rng, FormulaRule(
        formula=[f'AND(ISNUMBER({rng.split(":")[0]}),{rng.split(":")[0]}<0.9)'],
        fill=cf_fill(RED), font=Font(color=RED_T, bold=True)))


def sales_target_combo(ws_data, title, cat_row, sales_row, target_row, width, height):
    """Columns = actual sales, line = target (months not loaded show an empty column, not a drop to 0)."""
    bar = BarChart()
    bar.type = "col"
    bar.title = title
    bar.add_data(Reference(ws_data, min_col=2, max_col=14, min_row=sales_row, max_row=sales_row),
                 from_rows=True, titles_from_data=True)
    bar.set_categories(Reference(ws_data, min_col=3, max_col=14, min_row=cat_row, max_row=cat_row))
    line = LineChart()
    line.add_data(Reference(ws_data, min_col=2, max_col=14, min_row=target_row, max_row=target_row),
                  from_rows=True, titles_from_data=True)
    line.series[0].graphicalProperties.line.solidFill = "C00000"
    line.series[0].graphicalProperties.line.width = 28000
    line.series[0].smooth = False
    bar.gapWidth = 60
    bar.series[0].graphicalProperties.solidFill = "4472C4"
    bar += line
    bar.width, bar.height = width, height
    bar.legend.position = "b"
    return bar


def mom_colours(ws, rng):
    first = rng.split(":")[0]
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({first}),{first}>0)"],
                                                   font=Font(color=GREEN_T, bold=True)))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f"AND(ISNUMBER({first}),{first}<0)"],
                                                   font=Font(color=RED_T, bold=True)))


# ------------------------------------------------------------------------------------------
def build_data_sheets(wb):
    """Header + one sample row (carries the number formats); the refresh script fills the rest."""
    samples = {"text": "-", "date": date(2024, 1, 1), "month": date(2024, 1, 1), "int": 0,
               "money": 0.0, "dec": 0.0, "pct": 0.0}
    for sheet, (table, cols) in DATA_SHEETS.items():
        ws = wb.create_sheet(sheet)
        for i, (name, kind) in enumerate(cols, start=1):
            h = ws.cell(row=1, column=i, value=name)
            h.font, h.fill, h.alignment = HEAD, HEAD_FILL, CENTER
            c = ws.cell(row=2, column=i, value=samples[kind])
            c.number_format = NUMBER_FORMATS[kind]
            ws.column_dimensions[get_column_letter(i)].width = 30 if kind == "text" and name in (
                "StoreName", "im_desc", "Detail", "File", "Check", "Note", "vendor_name", "Address",
                "category_name") else 14
        ref = f"A1:{get_column_letter(len(cols))}2"
        t = Table(displayName=table, ref=ref)
        t.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
        ws.add_table(t)
        ws.freeze_panes = "A2"
    sm = wb["StoreMonth"]
    ach_colours(sm, "J2:J2000")
    mom_colours(sm, "L2:L2000")
    ck = wb["Checks"]
    ck.conditional_formatting.add("D2:D500", CellIsRule(operator="equal", formula=['"PASS"'],
                                  fill=cf_fill(GREEN)))
    ck.conditional_formatting.add("D2:D500", CellIsRule(operator="equal", formula=['"FAIL"'],
                                  fill=cf_fill(RED)))
    ck.conditional_formatting.add("D2:D500", CellIsRule(operator="equal", formula=['"CHECK"'],
                                  fill=cf_fill(AMBER)))


def build_calendar(wb):
    ws = wb.create_sheet("Calendar")
    header_row(ws, 1, 1, ["MonthStart"], [14])
    header_row(ws, 1, 3, ["WeekStart (Mon)"], [16])
    for m in range(1, 13):
        c = ws.cell(row=1 + m, column=1, value=date(2024, m, 1))
        c.number_format = "mmm-yyyy"
    d = date(2024, 1, 1)                      # 1 Jan 2024 is a Monday
    r = 2
    while d.year == 2024:
        ws.cell(row=r, column=3, value=d).number_format = "dd-mmm-yyyy"
        d += timedelta(days=7)
        r += 1
    wb.defined_names["MonthList"] = DefinedName("MonthList", attr_text="Calendar!$A$2:$A$13")
    return r - 2                              # number of weeks


def build_control(wb):
    ws = wb.create_sheet("Control", 0)
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 34
    ws.column_dimensions["C"].width = 26
    ws.column_dimensions["D"].width = 70
    ws["B2"] = "Iowa Spirits Distribution - MIS Pack: Control"
    ws["B2"].font = TITLE
    ws["B4"] = "Report status"
    ws["B4"].font = H2
    items = [
        ("All reconciliation checks", "ALL CHECKS", "Status"),
        ("Last refresh", "Last refresh", "Actual"),
        ("Files read", "Files read", "Actual"),
        ("Rows loaded", "Rows loaded", "Actual"),
        ("Duplicate lines removed", "Duplicate lines removed", "Actual"),
        ("Unmapped store codes", "Unmapped store codes", "Actual"),
        ("Latest month loaded", "Latest month loaded", "Actual"),
    ]
    for i, (label, key, col) in enumerate(items, start=5):
        ws.cell(row=i, column=2, value=label).border = BOX
        c = ws.cell(row=i, column=3, value=f'=_xlfn.XLOOKUP("{key}",tbl_Checks[Check],tbl_Checks[{col}],"-")')
        c.border, c.alignment = BOX, Alignment(horizontal="center")
    ws.conditional_formatting.add("C5", CellIsRule(operator="equal", formula=['"PASS"'],
                                  fill=cf_fill(GREEN), font=Font(bold=True, color=GREEN_T)))
    ws.conditional_formatting.add("C5", CellIsRule(operator="notEqual", formula=['"PASS"'],
                                  fill=cf_fill(RED), font=Font(bold=True, color=RED_T)))
    ws["D5"] = "Send the report only when this says PASS. Details: Checks sheet."
    ws["B14"] = "How to produce the monthly report"
    ws["B14"].font = H2
    steps = [
        "1. Save the new month's branch files into data\\branch_exports\\ (names like Sales_2024-12_East.csv).",
        "2. Close this workbook, then double-click Refresh_MIS.bat in the project folder.",
        "3. Re-open this workbook. Check that 'All reconciliation checks' above says PASS.",
        "4. Dashboard sheet: pick the month in cell C3, then Tools > Export to PDF (save in output\\).",
    ]
    for i, s in enumerate(steps, start=15):
        ws.cell(row=i, column=2, value=s)
    ws["B21"] = "Sheets in this workbook"
    ws["B21"].font = H2
    sheets = [
        ("Dashboard", "One-page management report (exported to PDF)"),
        ("Monthly / Weekly / Daily", "Sales vs target by region and period"),
        ("Pivots", "Pivot tables on the cleaned data (refresh when the file opens)"),
        ("Lookups", "VLOOKUP vs INDEX-MATCH vs XLOOKUP, explained"),
        ("StoreMonth", "Store x month summary + lookup / KPI formula columns"),
        ("Data", "Cleaned and combined invoice lines from all branch files"),
        ("Exceptions / Files / Checks", "What the refresh found, read and verified"),
        ("Stores / Targets", "Store master (region) and monthly targets per store"),
    ]
    for i, (a, b) in enumerate(sheets, start=22):
        ws.cell(row=i, column=2, value=a).font = Font(bold=True)
        ws.cell(row=i, column=3, value=b)
    ws["B31"] = ("Data: 'Iowa Liquor Sales, 2024', Iowa Department of Revenue (data.iowa.gov), CC BY 4.0. "
                 "Branch file split, file messiness and targets are simulated for training - see README.")
    ws["B31"].font = Font(italic=True, size=9, color="595959")
    ws.sheet_view.showGridLines = False


def build_dashboard(wb):
    ws = wb.create_sheet("Dashboard", 1)
    ws.sheet_view.showGridLines = False
    widths = {"A": 2, "B": 8, "C": 36, "D": 13, "E": 13, "F": 10, "G": 2, "H": 11, "I": 36,
              "J": 13, "K": 13, "L": 10, "M": 2}
    for k, v in widths.items():
        ws.column_dimensions[k].width = v

    ws["B2"] = "Iowa Spirits Distribution - Regional Sales MIS"
    ws["B2"].font = TITLE
    ws["B3"] = "Month:"
    ws["B3"].font = Font(bold=True)
    c = ws["C3"]
    c.value = f"=MAX({SM}[MonthStart])"          # default = latest month; pick another from the list
    c.number_format = "mmmm yyyy"
    c.fill, c.font, c.border = INPUT_FILL, Font(bold=True, size=12), BOX
    dv = DataValidation(type="list", formula1="=MonthList", allow_blank=False,
                        promptTitle="Report month", prompt="Pick the month to report on")
    ws.add_data_validation(dv)
    dv.add("C3")
    wb.defined_names["ReportMonth"] = DefinedName("ReportMonth", attr_text="Dashboard!$C$3")
    ws["D3"] = '="Last refresh: "&_xlfn.XLOOKUP("Last refresh",tbl_Checks[Check],tbl_Checks[Actual],"-")'
    ws["I3"] = '="Data checks: "&_xlfn.XLOOKUP("ALL CHECKS",tbl_Checks[Check],tbl_Checks[Status],"-")'
    ws["D3"].font = ws["I3"].font = Font(italic=True, color="595959")
    ws.conditional_formatting.add("I3", FormulaRule(formula=['ISNUMBER(SEARCH("PASS",I3))'],
                                  font=Font(bold=True, color=GREEN_T)))
    ws.conditional_formatting.add("I3", FormulaRule(formula=['ISNUMBER(SEARCH("FAIL",I3))'],
                                  font=Font(bold=True, color=RED_T)))

    month_crit = f"{SM}[MonthStart],ReportMonth"
    ytd_crit = (f'{SM}[MonthStart],">="&DATE(YEAR(ReportMonth),1,1),{SM}[MonthStart],"<="&ReportMonth')
    cards = [
        # (top-left cell, label, formula, number format)
        ("B5", "Sales (USD)", f"=SUMIFS({SM}[Sales],{month_crit})", "#,##0"),
        ("D5", "Target (USD)", f"=SUMIFS({SM}[Target],{month_crit})", "#,##0"),
        ("F5", "Achievement", "=IFERROR(B6/D6,0)", "0.0%"),
        ("H5", "MoM change", f'=IFERROR(B6/SUMIFS({SM}[Sales],{SM}[MonthStart],EDATE(ReportMonth,-1))-1,"")', "+0.0%;-0.0%"),
        ("I5", "YTD sales (USD)", f"=SUMIFS({SM}[Sales],{ytd_crit})", "#,##0"),
        ("J5", "YTD achievement", f"=IFERROR(I6/SUMIFS({SM}[Target],{ytd_crit}),0)", "0.0%"),
        ("K5", "Stores below target", f'=COUNTIFS({month_crit},{SM}[Ach%],"<1")&" of "&COUNTIFS({month_crit},{SM}[Target],">0")', "@"),
        ("B8", "Bottles sold", f"=SUMIFS({SM}[Bottles],{month_crit})", "#,##0"),
        ("D8", "Litres sold", f"=SUMIFS({SM}[Litres],{month_crit})", "#,##0"),
        ("F8", "Avg $ / bottle", "=IFERROR(B6/B9,0)", "0.00"),
        ("H8", "Active stores", f"=COUNTIFS({month_crit})", "0"),
    ]
    merges = {"B": "B{r}:C{r}", "D": "D{r}:E{r}", "F": "F{r}:G{r}", "H": "H{r}", "I": "I{r}",
              "J": "J{r}", "K": "K{r}:L{r}"}
    for cell, label, formula, fmt in cards:
        col, row = cell[0], int(cell[1:])
        ws.merge_cells(merges[col].format(r=row))
        ws.merge_cells(merges[col].format(r=row + 1))
        lab = ws[cell]
        lab.value, lab.font, lab.fill, lab.alignment = label, Font(size=9, bold=True, color="595959"), CARD_FILL, CENTER
        val = ws[f"{col}{row + 1}"]
        val.value, val.number_format = formula, fmt
        val.font, val.fill, val.alignment = Font(size=16, bold=True, color=NAVY), CARD_FILL, CENTER
    ws.row_dimensions[6].height = ws.row_dimensions[9].height = 28
    ach_colours(ws, "F6")
    ach_colours(ws, "J6")
    mom_colours(ws, "H6")

    # Region tables: selected month (left) and year to date (right)
    rows = REGIONS + ["UNMAPPED", "Total"]
    def region_table(left_col, title, crit):
        c0 = get_column_letter(left_col)
        cs, ct, ca = (get_column_letter(left_col + k) for k in (2, 3, 4))
        cr = get_column_letter(left_col + 1)
        ws.cell(row=11, column=left_col, value=title).font = H2
        header_row(ws, 12, left_col, ["#", "Region", "Sales", "Target", "Ach %"])
        for i, region in enumerate(rows, start=13):
            ws.cell(row=i, column=left_col, value=i - 12 if region != "Total" else "")
            ws.cell(row=i, column=left_col + 1, value=region).font = Font(bold=region == "Total")
            if region == "Total":
                ws.cell(row=i, column=left_col + 2, value=f"=SUM({cs}13:{cs}{i - 1})")
                ws.cell(row=i, column=left_col + 3, value=f"=SUM({ct}13:{ct}{i - 1})")
            else:
                ws.cell(row=i, column=left_col + 2, value=f"=SUMIFS({SM}[Sales],{SM}[Region],{cr}{i},{crit})")
                ws.cell(row=i, column=left_col + 3, value=f"=SUMIFS({SM}[Target],{SM}[Region],{cr}{i},{crit})")
            ws.cell(row=i, column=left_col + 4, value=f'=IF({ct}{i}=0,"",{cs}{i}/{ct}{i})').number_format = "0.0%"
            for k in (2, 3):
                ws.cell(row=i, column=left_col + k).number_format = "#,##0"
            for k in range(5):
                ws.cell(row=i, column=left_col + k).border = BOX
        ach_colours(ws, f"{ca}13:{ca}18")
    region_table(2, "By region (selected month)", month_crit)
    region_table(8, "By region (year to date)", ytd_crit)
    ws["B19"] = "UNMAPPED = sales of store codes missing from the store master (no target until mapped)."
    ws["B19"].font = Font(italic=True, size=8, color="595959")

    # Top / bottom 5 stores (helper keys in StoreMonth: "yyyy-mm|rank")
    def store_list(top_row, left_col, title, key_col):
        ws.cell(row=top_row, column=left_col, value=title).font = H2
        header_row(ws, top_row + 1, left_col, ["#", "Store", "Region", "Sales", "Ach %"])
        for n in range(1, 6):
            r = top_row + 1 + n
            L = get_column_letter(left_col)
            key = f'TEXT(ReportMonth,"yyyy-mm")&"|"&${L}{r}'
            ws.cell(row=r, column=left_col, value=n)
            for j, field in enumerate(["StoreName", "Region", "Sales", "Ach%"], start=1):
                ws.cell(row=r, column=left_col + j,
                        value=f'=IFERROR(INDEX({SM}[{field}],MATCH({key},{SM}[{key_col}],0)),"")')
            ws.cell(row=r, column=left_col + 3).number_format = "#,##0"
            ws.cell(row=r, column=left_col + 4).number_format = "0.0%"
            for j in range(5):
                ws.cell(row=r, column=left_col + j).border = BOX
        last = get_column_letter(left_col + 4)
        ach_colours(ws, f"{last}{top_row + 2}:{last}{top_row + 6}")
    store_list(21, 2, "Top 5 stores (selected month)", "KeyDesc")
    store_list(21, 8, "Bottom 5 stores (selected month)", "KeyAsc")

    # Alerts with FILTER (dynamic array function)
    def alert_list(top_row, left_col, title, condition, value_field, fmt):
        ws.cell(row=top_row, column=left_col,
                value=f'="{title} ("&SUMPRODUCT({condition})&" stores; first 8 shown)"').font = H2
        header_row(ws, top_row + 1, left_col, ["#", "Store", "Region", value_field.replace("%", " %"), ""])
        for n in range(1, 9):
            r = top_row + 1 + n
            L = get_column_letter(left_col)
            ws.cell(row=r, column=left_col, value=n)
            for j, field in enumerate(["StoreName", "Region", value_field], start=1):
                ws.cell(row=r, column=left_col + j,
                        value=f'=IFERROR(INDEX(_xlfn._xlws.FILTER({SM}[{field}],{condition}),${L}{r}),"")')
            ws.cell(row=r, column=left_col + 3).number_format = fmt
            for j in range(4):
                ws.cell(row=r, column=left_col + j).border = BOX
        return top_row + 2
    cond_low = f"({SM}[MonthStart]=ReportMonth)*ISNUMBER({SM}[Ach%])*({SM}[Ach%]<0.9)"
    cond_drop = f"({SM}[MonthStart]=ReportMonth)*ISNUMBER({SM}[MoM%])*({SM}[MoM%]<-0.2)"
    first = alert_list(29, 2, "ALERT: below 90% of target", cond_low, "Ach%", "0.0%")
    ach_colours(ws, f"E{first}:E{first + 7}")
    first = alert_list(29, 8, "ALERT: down >20% vs last month", cond_drop, "MoM%", "+0.0%;-0.0%")
    mom_colours(ws, f"K{first}:K{first + 7}")
    ws["B40"] = ('=IF(COUNTIF(tbl_Exceptions[Type],"Unmapped store code")>0,"ALERT: "&COUNTIF(tbl_Exceptions[Type],'
                 '"Unmapped store code")&" store code(s) in the data are missing from the store master - see Exceptions sheet",'
                 '"Store master: all store codes mapped")')
    ws.conditional_formatting.add("B40", FormulaRule(formula=['LEFT(B40,5)="ALERT"'], font=Font(bold=True, color=RED_T)))

    # Charts at the bottom, side by side
    chart = BarChart()
    chart.type = "col"
    chart.title = "Sales vs target by region"
    chart.add_data(Reference(ws, min_col=4, max_col=5, min_row=12, max_row=16), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=3, min_row=13, max_row=16))
    chart.height, chart.width = 7, 14
    chart.legend.position = "b"
    ws.add_chart(chart, "B42")
    ws.add_chart(sales_target_combo(wb["Monthly"], "Monthly sales vs target (all regions)", 29, 30, 31, 15, 7), "H42")

    ws.print_area = "A1:M56"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.3
    ws.page_margins.top = ws.page_margins.bottom = 0.4
    ws.oddFooter.left.text = "Iowa Liquor Sales 2024 (CC BY 4.0) - targets & file split simulated"
    ws.oddFooter.right.text = "Page &P of &N"


def build_monthly(wb):
    ws = wb.create_sheet("Monthly", 2)
    ws.sheet_view.showGridLines = False
    ws["B2"] = "Monthly MIS - sales, target and achievement by region"
    ws["B2"].font = TITLE
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 16
    months = [f"=Calendar!A{m + 1}" for m in range(1, 13)]
    rows = REGIONS + ["UNMAPPED", "Total"]          # 6 rows -> blocks start every 8 rows
    step = len(rows) + 2
    blocks = [("Sales (USD)", 4, "Sales"), ("Target (USD)", 4 + step, "Target"), ("Achievement %", 4 + 2 * step, None)]
    sales_total = 4 + len(rows)                      # row of the Sales "Total" line
    for title, top, field in blocks:
        ws.cell(row=top - 1, column=2, value=title).font = H2
        header_row(ws, top, 2, ["Region"] + [""] * 12 + ["YTD"])
        for j, mref in enumerate(months, start=3):
            c = ws.cell(row=top, column=j, value=mref)
            c.number_format = "mmm-yy"
            ws.column_dimensions[get_column_letter(j)].width = 11
        ws.column_dimensions["O"].width = 13
        for i, region in enumerate(rows, start=top + 1):
            ws.cell(row=i, column=2, value=region).font = Font(bold=region == "Total")
            for j in range(3, 16):
                L = get_column_letter(j)
                if field is None:                               # achievement = sales / target
                    srow, trow = i - 2 * step, i - step
                    f = f'=IF(OR({L}{trow}=0,{L}${sales_total}=0),"",{L}{srow}/{L}{trow})'
                    fmt = "0%"
                elif region == "Total":
                    f = f"=SUM({L}{top + 1}:{L}{i - 1})"
                    fmt = "#,##0"
                elif j == 15:
                    f = f"=SUM(C{i}:N{i})"
                    fmt = "#,##0"
                elif field == "Target" and region != "UNMAPPED":
                    # read the Targets sheet directly (so months not loaded yet still show their target):
                    # target column for this month, summed over the stores of this region
                    f = (f'=SUMPRODUCT(SUMIFS(INDEX(Targets!$B$2:$M$500,0,MATCH(TEXT({L}${top},"yyyy-mm"),'
                         f'Targets!$B$1:$M$1,0)),Targets!$A$2:$A$500,tbl_Stores[store_no])*(tbl_Stores[Region]=$B{i}))')
                    fmt = "#,##0"
                else:
                    f = f"=SUMIFS({SM}[{field}],{SM}[Region],$B{i},{SM}[MonthStart],{L}${top})"
                    fmt = "#,##0"
                if field is None and j == 15:                  # YTD: only months that have sales
                    f = (f'=IF(SUMIFS(C{i - step}:N{i - step},C${sales_total}:N${sales_total},">0")=0,"",'
                         f'O{i - 2 * step}/SUMIFS(C{i - step}:N{i - step},C${sales_total}:N${sales_total},">0"))')
                c = ws.cell(row=i, column=j, value=f)
                c.number_format, c.border = fmt, BOX
                if region == "Total":
                    c.font = Font(bold=True)
    ach_first = 4 + 2 * step + 1
    ach_colours(ws, f"C{ach_first}:O{ach_first + len(rows) - 1}")
    note = 4 + 3 * step - 1                                  # row 27
    ws.cell(row=note, column=2, value=(
        "YTD achievement compares sales with the targets of loaded months only. Region comes from the store "
        "master (INDEX-MATCH in StoreMonth); UNMAPPED = store codes missing from the master.")).font = Font(
        italic=True, size=9, color="595959")
    # Chart data (rows 29-31): sales as columns (a month not loaded yet is an empty column), target as a line
    ws.cell(row=29, column=2, value="Chart data").font = Font(bold=True, color="595959")
    ws.cell(row=30, column=2, value="Sales")
    ws.cell(row=31, column=2, value="Target")
    tgt_total = 4 + step + len(rows)
    for j in range(3, 15):
        L = get_column_letter(j)
        ws.cell(row=29, column=j, value=f'=TEXT({L}4,"mmm-yy")')   # text labels -> one column per month
        ws.cell(row=30, column=j, value=f"={L}{sales_total}").number_format = "#,##0"
        ws.cell(row=31, column=j, value=f"={L}{tgt_total}").number_format = "#,##0"
    for r in (29, 30, 31):
        for j in range(2, 15):
            ws.cell(row=r, column=j).font = Font(color="808080", size=9)
    ws.add_chart(sales_target_combo(ws, "Total sales vs target by month", 29, 30, 31, 26, 8), "B33")


def build_weekly(wb, n_weeks):
    ws = wb.create_sheet("Weekly", 3)
    ws.sheet_view.showGridLines = False
    ws["B2"] = "Weekly MIS - sales by region (weeks start Monday)"
    ws["B2"].font = TITLE
    ws.column_dimensions["A"].width = 2
    header_row(ws, 4, 2, ["Week starting"] + REGIONS + ["UNMAPPED", "Total", "WoW %"],
               [15, 13, 13, 13, 13, 13, 14, 10])
    for k in range(n_weeks):
        r = 5 + k
        ws.cell(row=r, column=2, value=f"=Calendar!C{2 + k}").number_format = "dd-mmm-yy"
        for j, _ in enumerate(REGIONS + ["UNMAPPED"], start=3):
            L = get_column_letter(j)
            ws.cell(row=r, column=j,
                    value=f"=SUMIFS(tbl_Sales[sales_dollars],tbl_Sales[WeekStart],$B{r},tbl_Sales[Region],{L}$4)")
        ws.cell(row=r, column=8, value=f"=SUM(C{r}:G{r})")
        ws.cell(row=r, column=9, value=f'=IF(OR(H{r}=0,H{r - 1}=0),"",H{r}/H{r - 1}-1)' if k else '=""')
        for j in range(2, 10):
            c = ws.cell(row=r, column=j)
            c.border = BOX
            if 3 <= j <= 8:
                c.number_format = "#,##0"
        ws.cell(row=r, column=9).number_format = "+0%;-0%"
    last = 4 + n_weeks
    ws.conditional_formatting.add(f"H5:H{last}", DataBarRule(start_type="min", end_type="max", color="5B9BD5"))
    mom_colours(ws, f"I5:I{last}")
    ws.freeze_panes = "A5"


def build_daily(wb):
    ws = wb.create_sheet("Daily", 4)
    ws.sheet_view.showGridLines = False
    ws["B2"] = '="Daily MIS - "&TEXT(ReportMonth,"mmmm yyyy")&" (month chosen on the Dashboard)"'
    ws["B2"].font = TITLE
    ws.column_dimensions["A"].width = 2
    header_row(ws, 4, 2, ["Day", "Date", "Sales", "Cumulative", "Target to date", "Status"],
               [6, 13, 12, 13, 14, 11])
    ws["I4"], ws["I5"] = "Month target", f"=SUMIFS({SM}[Target],{SM}[MonthStart],ReportMonth)"
    ws["I4"].font = Font(bold=True)
    ws["I5"].number_format = "#,##0"
    ws.column_dimensions["I"].width = 14
    for d in range(1, 32):
        r = 4 + d
        ws.cell(row=r, column=2, value=d)
        ws.cell(row=r, column=3, value=f'=IF(B{r}>DAY(EOMONTH(ReportMonth,0)),"",ReportMonth+B{r}-1)').number_format = "ddd dd-mmm"
        ws.cell(row=r, column=4, value=f'=IF(C{r}="","",SUMIFS(tbl_Sales[sales_dollars],tbl_Sales[ordered_on],C{r}))')
        ws.cell(row=r, column=5, value=f'=IF(C{r}="","",SUM($D$5:D{r}))')
        ws.cell(row=r, column=6, value=f'=IF(C{r}="","",$I$5*B{r}/DAY(EOMONTH(ReportMonth,0)))')
        ws.cell(row=r, column=7, value=f'=IF(C{r}="","",IF(E{r}>=F{r},"On track","Behind"))')
        for j in range(2, 8):
            c = ws.cell(row=r, column=j)
            c.border = BOX
            if 4 <= j <= 6:
                c.number_format = "#,##0"
    ws.conditional_formatting.add("G5:G35", CellIsRule(operator="equal", formula=['"On track"'],
                                  fill=cf_fill(GREEN), font=Font(color=GREEN_T)))
    ws.conditional_formatting.add("G5:G35", CellIsRule(operator="equal", formula=['"Behind"'],
                                  fill=cf_fill(RED), font=Font(color=RED_T)))
    # chart data (grey, columns S:U): after the last day of the month the values stay flat
    for j, h in enumerate(["Day", "Cumulative", "Target to date"], start=19):
        ws.cell(row=4, column=j, value=h).font = Font(bold=True, color="808080", size=9)
    for d in range(1, 32):
        r = 4 + d
        ws.cell(row=r, column=19, value=f'=IF(C{r}="","",B{r})')
        ws.cell(row=r, column=20, value=f'=IF(C{r}="",T{r - 1},E{r})' if d > 1 else f"=E{r}")
        ws.cell(row=r, column=21, value=f'=IF(C{r}="",U{r - 1},F{r})' if d > 1 else f"=F{r}")
        for j in (19, 20, 21):
            ws.cell(row=r, column=j).font = Font(color="808080", size=9)
            ws.cell(row=r, column=j).number_format = "#,##0"
    ws.cell(row=37, column=19, value="Chart data").font = Font(italic=True, color="808080", size=9)
    chart = LineChart()
    chart.title = "Cumulative sales vs straight-line target"
    chart.add_data(Reference(ws, min_col=20, max_col=21, min_row=4, max_row=35), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=19, min_row=5, max_row=35))
    for ser in chart.series:
        ser.smooth = False
    chart.legend.position = "b"
    chart.height, chart.width = 8, 18
    ws.add_chart(chart, "I8")


def build_lookups(wb):
    ws = wb.create_sheet("Lookups", 5)
    ws.sheet_view.showGridLines = False
    ws["B2"] = "Lookup functions compared (all read the Stores sheet = store master)"
    ws["B2"].font = TITLE
    ws.column_dimensions["A"].width = 2
    header_row(ws, 4, 2, ["store_no (typed)", "VLOOKUP", "INDEX-MATCH", "XLOOKUP", "All same?"], [16, 36, 36, 36, 11])
    samples = ["3420", "5092", "4487", "5029", "2622", "9001", "1234"]
    for i, s in enumerate(samples, start=5):
        ws.cell(row=i, column=2, value=s).fill = INPUT_FILL
        ws.cell(row=i, column=3, value=f'=IFERROR(VLOOKUP(B{i},tbl_Stores,2,FALSE),"not found")')
        ws.cell(row=i, column=4, value=f'=IFERROR(INDEX(tbl_Stores[StoreName],MATCH(B{i},tbl_Stores[store_no],0)),"not found")')
        ws.cell(row=i, column=5, value=f'=_xlfn.XLOOKUP(B{i},tbl_Stores[store_no],tbl_Stores[StoreName],"not found")')
        ws.cell(row=i, column=6, value=f'=IF(AND(C{i}=D{i},D{i}=E{i}),"yes","NO")')
        for j in range(2, 7):
            ws.cell(row=i, column=j).border = BOX
    notes = [
        "VLOOKUP(value, table, column number, FALSE): looks only to the RIGHT of the first column; "
        "breaks if a column is inserted (column number is fixed).",
        "INDEX(result column, MATCH(value, lookup column, 0)): can look left, safe if columns move, "
        "works in every Excel / WPS version.",
        "XLOOKUP(value, lookup column, result column, \"if not found\"): simplest; has a built-in "
        "'not found' value; needs Excel 2021 / Microsoft 365 or WPS.",
        "Row 10 (9001) is a real store code that is NOT in the store master -> all three say 'not found'. "
        "The refresh lists it on the Exceptions sheet.",
    ]
    for i, n in enumerate(notes, start=13):
        ws.cell(row=i, column=2, value=n)

    ws["B19"] = "Left lookup (find the store_no from a store name) - VLOOKUP cannot do this"
    ws["B19"].font = H2
    header_row(ws, 20, 2, ["StoreName (typed)", "INDEX-MATCH", "XLOOKUP"])
    ws["B21"] = "Keystone Liquor"
    ws["B21"].fill = INPUT_FILL
    ws["C21"] = '=IFERROR(INDEX(tbl_Stores[store_no],MATCH(B21,tbl_Stores[StoreName],0)),"not found")'
    ws["D21"] = '=_xlfn.XLOOKUP(B21,tbl_Stores[StoreName],tbl_Stores[store_no],"not found")'

    ws["B24"] = "Two-way lookup (store x month) on the Targets matrix - INDEX with two MATCHes"
    ws["B24"].font = H2
    header_row(ws, 25, 2, ["store_no (typed)", "Month (yyyy-mm)", "Target"])
    ws["B26"], ws["C26"] = "3420", "2024-06"
    ws["B26"].fill = ws["C26"].fill = INPUT_FILL
    ws["D26"] = '=IFERROR(INDEX(Targets!$B$2:$M$500,MATCH(B26,Targets!$A$2:$A$500,0),MATCH(C26,Targets!$B$1:$M$1,0)),"not found")'
    ws["D26"].number_format = "#,##0"
    ws["B28"] = ("Top / Bottom 5 on the Dashboard use a helper key in StoreMonth (\"yyyy-mm|rank\", rank from COUNTIFS) "
                 "+ INDEX-MATCH. The alert lists use FILTER (a dynamic-array function, WPS / Excel 365).")
    ws["B28"].font = Font(italic=True, size=9, color="595959")


def build_pivots_sheet(wb):
    ws = wb.create_sheet("Pivots", 5)
    ws["B2"] = "Pivot tables (built in WPS on the Data sheet's table tbl_Sales)"
    ws["B2"].font = TITLE
    ws["B3"] = ("They are set to refresh when the file is opened, so they follow every Refresh_MIS run. "
                "How they were built: docs/wps_click_by_click.md")
    ws["B3"].font = Font(italic=True, color="595959")


def main():
    WORKBOOK.parent.mkdir(parents=True, exist_ok=True)
    if WORKBOOK.exists() and "--force" not in sys.argv:
        sys.exit(f"{WORKBOOK.name} already exists. Re-run with --force to rebuild it from scratch "
                 "(pivot tables added by hand in WPS would be lost).")
    wb = Workbook()
    wb.remove(wb.active)
    build_data_sheets(wb)
    n_weeks = build_calendar(wb)
    build_control(wb)
    build_monthly(wb)            # before the dashboard: the dashboard chart reads Monthly
    build_dashboard(wb)
    build_weekly(wb, n_weeks)
    build_daily(wb)
    build_pivots_sheet(wb)
    build_lookups(wb)
    order = ["Control", "Dashboard", "Monthly", "Weekly", "Daily", "Pivots", "Lookups", "StoreMonth",
             "Data", "Exceptions", "Files", "Checks", "Stores", "Targets", "Calendar"]
    wb._sheets = [wb[n] for n in order]
    wb.active = 0
    for n in ("StoreMonth", "Data", "Exceptions", "Files", "Checks", "Stores", "Targets", "Calendar"):
        wb[n].sheet_properties.tabColor = "A6A6A6"
    for n in ("Control", "Dashboard"):
        wb[n].sheet_properties.tabColor = NAVY
    wb.calculation.fullCalcOnLoad = True
    wb.save(WORKBOOK)
    print(f"Built {WORKBOOK}. Next: run Refresh_MIS.bat (or py scripts/refresh_mis.py) to load the data.")


if __name__ == "__main__":
    main()
