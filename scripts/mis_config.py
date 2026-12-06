"""
mis_config.py - settings shared by the build and refresh scripts.
Change folder names or columns here, in ONE place.
"""
from pathlib import Path

PROJECT = Path(__file__).resolve().parent.parent
EXPORTS_DIR = PROJECT / "data" / "branch_exports"         # monthly branch files land here
NEXT_MONTH_DIR = PROJECT / "data" / "incoming_next_month"  # demo: December files wait here
REF_DIR = PROJECT / "data" / "reference"
WORKBOOK = PROJECT / "workbook" / "Iowa_Spirits_MIS_Pack.xlsx"
BACKUP_DIR = PROJECT / "workbook" / "backup"

REGIONS = ["Central", "East", "Quad Cities", "University"]

# Columns every branch file must have (after the header names are standardised)
REQUIRED_COLS = ["invoice_id", "ordered_on", "store_no", "store_name", "category_name",
                 "vendor_name", "item_no", "im_desc", "bottle_volume_ml", "sales_bottles",
                 "sales_dollars", "sales_liters"]
NUMBER_COLS = ["bottle_volume_ml", "sales_bottles", "sales_dollars", "sales_liters"]

# ---- Sheets that the refresh script rewrites (header row + data rows) ----
# Each entry: column name -> kind. Kinds decide the number format.
#   text | date | int | money | dec | pct | formula-<kind>
DATA_SHEETS = {
    "Data": ("tbl_Sales", [
        ("invoice_id", "text"), ("ordered_on", "date"), ("MonthStart", "month"),
        ("WeekStart", "date"), ("SourceZone", "text"), ("store_no", "text"),
        ("StoreName", "text"), ("Region", "text"), ("City", "text"),
        ("category_name", "text"), ("vendor_name", "text"), ("item_no", "text"),
        ("im_desc", "text"), ("bottle_volume_ml", "int"), ("sales_bottles", "int"),
        ("sales_dollars", "money"), ("sales_liters", "dec")]),
    "StoreMonth": ("tbl_StoreMonth", [
        ("store_no", "text"), ("MonthStart", "month"), ("Sales", "money"), ("Bottles", "int"),
        ("Litres", "dec"), ("Lines", "int"),
        ("StoreName", "text"), ("Region", "text"), ("Target", "money"), ("Ach%", "pct"),
        ("PrevSales", "money"), ("MoM%", "pct"), ("RankDesc", "int"), ("RankAsc", "int"),
        ("KeyDesc", "text"), ("KeyAsc", "text")]),
    "Stores": ("tbl_Stores", [
        ("store_no", "text"), ("StoreName", "text"), ("City", "text"), ("County", "text"),
        ("Region", "text"), ("Address", "text"), ("Zip", "text")]),
    "Targets": ("tbl_Targets", [("store_no", "text")] +
                [(f"2024-{m:02d}", "money") for m in range(1, 13)]),
    "Exceptions": ("tbl_Exceptions", [
        ("Type", "text"), ("File", "text"), ("Detail", "text"), ("Rows", "int"),
        ("Sales", "money")]),
    "Files": ("tbl_Files", [
        ("File", "text"), ("Zone", "text"), ("Month", "text"), ("RowsRead", "int"),
        ("RowsKept", "int"), ("Sales", "money")]),
    "Checks": ("tbl_Checks", [
        ("Check", "text"), ("Expected", "text"), ("Actual", "text"), ("Status", "text"),
        ("Note", "text")]),
}

NUMBER_FORMATS = {
    "text": "@", "date": "dd-mmm-yyyy", "month": "mmm-yyyy", "int": "#,##0",
    "money": "#,##0.00", "dec": "#,##0.00", "pct": "0.0%",
}
