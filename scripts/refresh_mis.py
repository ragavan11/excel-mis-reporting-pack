"""
refresh_mis.py  -  THE MONTHLY "ONE CLICK" (run by double-clicking Refresh_MIS.bat)

Plain-English summary of what happens:
  1. Find every branch file in data/branch_exports/ (name tells us the zone and month).
  2. Clean each file   (find the real header, standardise column names, drop blank/TOTAL rows,
                        fix dates per zone format, turn "$1,234.50" into numbers, trim text).
  3. Append all files, remove duplicate invoice lines (same invoice_id seen twice).
  4. Add the store master details (name, region) - unknown store codes are flagged UNMAPPED.
  5. Summarise to store x month, run reconciliation checks against the source totals.
  6. Write everything into the workbook WITHOUT touching its pivots, charts, formulas or
     formatting (see write_workbook() for how), after taking a backup copy.

Then: open the workbook in WPS Spreadsheets -> pivots refresh on open -> Tools > Export to PDF.

This does the job that Power Query would do in Microsoft Excel. Each step below names the
equivalent Power Query step in a comment (PQ: ...), for learning.
"""
import csv
import os
import re
import shutil
import sys
import tempfile
import zipfile
from collections import defaultdict
from datetime import date, datetime, timedelta
from xml.sax.saxutils import escape

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from mis_config import (BACKUP_DIR, DATA_SHEETS, EXPORTS_DIR, NUMBER_COLS, REF_DIR,  # noqa: E402
                        REQUIRED_COLS, WORKBOOK)

FILE_NAME_PATTERN = re.compile(r"^Sales_(\d{4})-(\d{2})_([A-Za-z]+)(_.*)?\.csv$", re.IGNORECASE)


# ----------------------------------------------------------------------------------------
# Step 1-2: read and clean one branch file
# ----------------------------------------------------------------------------------------
def standard_column_name(name):
    """'Store No.' / ' store_no ' / 'STORE NO' -> 'store_no'   (PQ: rename/transform headers)"""
    name = name.strip().lower()
    name = re.sub(r"[^a-z0-9]+", "_", name)
    return name.strip("_")


def to_number(text):
    """'$1,234.50' -> 1234.5 ; raises ValueError if it is not a number  (PQ: Replace values + Change type)"""
    cleaned = text.strip().replace("$", "").replace(",", "")
    if cleaned == "":
        raise ValueError("blank number")
    return float(cleaned)


def clean_file(path, date_format):
    """Returns (good_rows, problems, rows_read). Each good row is a dict with clean values."""
    with open(path, newline="", encoding="utf-8-sig") as f:
        raw = list(csv.reader(f))

    # Find the real header row: the first row that mentions "invoice"  (PQ: Remove Top Rows)
    header_at = next((i for i, r in enumerate(raw) if any("invoice" in c.lower() for c in r)), None)
    if header_at is None:
        return [], [("No header found", path.name, "no row contains 'invoice'", 0, 0.0)], 0
    header = [standard_column_name(c) for c in raw[header_at]]          # PQ: Promote Headers
    missing = [c for c in REQUIRED_COLS if c not in header]
    if missing:
        return [], [("Missing columns", path.name, ", ".join(missing), 0, 0.0)], 0
    pos = {c: header.index(c) for c in header}                          # match columns BY NAME

    good, problems, rows_read = [], [], 0
    for line_no, r in enumerate(raw[header_at + 1:], start=header_at + 2):
        if not any(c.strip() for c in r):                               # PQ: Remove Blank Rows
            continue
        if r[0].strip().upper().startswith("TOTAL"):                    # PQ: Filter out TOTAL row
            continue
        rows_read += 1
        rec = {c: (r[pos[c]].strip() if pos[c] < len(r) else "") for c in REQUIRED_COLS}
        try:
            rec["ordered_on"] = datetime.strptime(rec["ordered_on"], date_format).date()  # PQ: Change Type with Locale
        except ValueError:
            problems.append(("Bad date", path.name, f"line {line_no}: {rec['ordered_on']!r}", 1, 0.0))
            continue
        try:
            for c in NUMBER_COLS:
                rec[c] = to_number(rec[c])
        except ValueError:
            problems.append(("Bad number", path.name, f"line {line_no}", 1, 0.0))
            continue
        rec["store_no"] = rec["store_no"].upper()                       # PQ: Trim / Clean / Upper
        rec["store_name"] = " ".join(rec["store_name"].split())
        good.append(rec)
    return good, problems, rows_read


# ----------------------------------------------------------------------------------------
# Step 3-5: combine, de-duplicate, enrich, summarise, check
# ----------------------------------------------------------------------------------------
def read_csv_dicts(path):
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def build_everything():
    config = {r["file_tag"].lower(): r for r in read_csv_dicts(REF_DIR / "source_config.csv")}
    stores = {r["store_no"].upper(): r for r in read_csv_dicts(REF_DIR / "store_master.csv")}
    targets = read_csv_dicts(REF_DIR / "targets.csv")
    expected = read_csv_dicts(REF_DIR / "expected_totals.csv")

    files = sorted(EXPORTS_DIR.glob("*.csv"))
    if not files:
        sys.exit(f"No .csv files found in {EXPORTS_DIR}")

    sales, exceptions, file_log = [], [], []
    seen = {}                                   # invoice_id -> file it was first seen in
    dup_count = defaultdict(int)
    months_zones = defaultdict(set)
    for path in files:                                                  # PQ: Folder.Files + Combine
        m = FILE_NAME_PATTERN.match(path.name)
        if not m or m.group(3).lower() not in config:
            exceptions.append(("Unknown file name", path.name, "expected Sales_YYYY-MM_Zone.csv", 0, 0.0))
            continue
        cfg = config[m.group(3).lower()]
        zone, month = cfg["zone"], f"{m.group(1)}-{m.group(2)}"
        rows, problems, rows_read = clean_file(path, cfg["date_format"])
        exceptions.extend(problems)
        kept = 0
        kept_sales = 0.0
        for rec in rows:
            if rec["invoice_id"] in seen:                               # PQ: Remove Duplicates
                dup_count[path.name] += 1
                continue
            seen[rec["invoice_id"]] = path.name
            rec["SourceZone"] = zone
            sales.append(rec)
            kept += 1
            kept_sales += rec["sales_dollars"]
        months_zones[month].add(zone)
        file_log.append((path.name, zone, month, rows_read, kept, round(kept_sales, 2)))

    for fname, n in dup_count.items():
        exceptions.append(("Duplicate lines removed", fname, "invoice_id already loaded", n, 0.0))

    # Enrich with the store master  (PQ: Merge Queries, left outer join)
    unmapped = defaultdict(lambda: [0, 0.0, ""])
    for rec in sales:
        d = rec["ordered_on"]
        rec["MonthStart"] = d.replace(day=1)
        rec["WeekStart"] = d - timedelta(days=d.weekday())                 # Monday of that week
        master = stores.get(rec["store_no"])
        if master:
            rec["StoreName"], rec["Region"], rec["City"] = master["StoreName"], master["Region"], master["City"]
        else:
            rec["StoreName"] = rec["store_name"].title() + " (not in master)"
            rec["Region"], rec["City"] = "UNMAPPED", ""
            u = unmapped[rec["store_no"]]
            u[0] += 1
            u[1] += rec["sales_dollars"]
            u[2] = rec["store_name"]
    for sno, (n, s, name) in unmapped.items():
        exceptions.append(("Unmapped store code", "", f"store_no {sno} ({name.title()}) - add it to store_master.csv", n, round(s, 2)))

    # Store x month summary  (PQ: Group By)
    sm = defaultdict(lambda: [0.0, 0, 0.0, 0])
    for rec in sales:
        a = sm[(rec["store_no"], rec["MonthStart"])]
        a[0] += rec["sales_dollars"]
        a[1] += int(rec["sales_bottles"])
        a[2] += rec["sales_liters"]
        a[3] += 1

    # Reconciliation checks against the true source totals (made by 01_make_subset.py)
    exp_month = defaultdict(lambda: [0, 0.0])
    for e in expected:
        exp_month[e["month"]][0] += int(e["rows"])
        exp_month[e["month"]][1] += float(e["sales_dollars"])
    act_month = defaultdict(lambda: [0, 0.0])
    for rec in sales:
        k = rec["MonthStart"].strftime("%Y-%m")
        act_month[k][0] += 1
        act_month[k][1] += rec["sales_dollars"]

    now = datetime.now()
    checks = [
        ("Last refresh", "", now.strftime("%d-%b-%Y %H:%M"), "INFO", "time this script ran"),
        ("Files read", "", str(len(file_log)), "INFO", f"from {EXPORTS_DIR.name}/"),
        ("Rows loaded", "", f"{len(sales):,}", "INFO", "after cleaning and de-duplication"),
        ("Duplicate lines removed", "", f"{sum(dup_count.values()):,}", "INFO", "same invoice_id seen again"),
        ("Rows sent to Exceptions", "0", str(sum(1 for e in exceptions if e[0] in ("Bad date", "Bad number"))),
         "PASS" if not any(e[0] in ("Bad date", "Bad number") for e in exceptions) else "CHECK", "unreadable dates/amounts"),
        ("Unmapped store codes", "0", str(len(unmapped)), "PASS" if not unmapped else "CHECK",
         "store codes missing from store_master.csv"),
        ("Latest month loaded", "", max(act_month) if act_month else "-", "INFO", ""),
    ]
    for month in sorted(act_month):
        zones = months_zones.get(month, set())
        checks.append((f"{month}: zone files present", "4", str(len(zones)),
                       "PASS" if len(zones) == 4 else "FAIL", ", ".join(sorted(zones))))
        er, es = exp_month.get(month, [0, 0.0])
        ar, as_ = act_month[month]
        checks.append((f"{month}: rows match source", f"{er:,}", f"{ar:,}", "PASS" if er == ar else "FAIL", ""))
        checks.append((f"{month}: sales match source", f"{es:,.2f}", f"{as_:,.2f}",
                       "PASS" if abs(es - as_) < 0.01 else "FAIL", "USD"))
    n_fail = sum(1 for c in checks if c[3] == "FAIL")
    checks.insert(0, ("ALL CHECKS", "PASS", "PASS" if n_fail == 0 else f"{n_fail} FAILED",
                      "PASS" if n_fail == 0 else "FAIL", "the report can be sent only when this says PASS"))

    return {
        "sales": sales, "sm": sm, "stores": stores, "targets": targets,
        "exceptions": exceptions, "file_log": file_log, "checks": checks, "n_fail": n_fail,
    }


# ----------------------------------------------------------------------------------------
# Step 6: rows for each workbook sheet
# ----------------------------------------------------------------------------------------
def store_month_formulas(r):
    """Formula columns of tbl_StoreMonth for sheet row r (lookups are done IN the spreadsheet)."""
    return {
        "StoreName": f'_xlfn.XLOOKUP(A{r},tbl_Stores[store_no],tbl_Stores[StoreName],"Store "&A{r}&" (not in master)")',
        "Region": f'IFERROR(INDEX(tbl_Stores[Region],MATCH(A{r},tbl_Stores[store_no],0)),"UNMAPPED")',
        "Target": (f'IFERROR(INDEX(Targets!$B$2:$M$500,MATCH(A{r},Targets!$A$2:$A$500,0),'
                   f'MATCH(TEXT(B{r},"yyyy-mm"),Targets!$B$1:$M$1,0)),0)'),
        "Ach%": f'IF(I{r}>0,C{r}/I{r},"")',
        "PrevSales": (f'SUMIFS(tbl_StoreMonth[Sales],tbl_StoreMonth[store_no],A{r},'
                      f'tbl_StoreMonth[MonthStart],EDATE(B{r},-1))'),
        "MoM%": f'IF(K{r}>0,C{r}/K{r}-1,"")',
        "RankDesc": f'COUNTIFS(tbl_StoreMonth[MonthStart],B{r},tbl_StoreMonth[Sales],">"&C{r})+1',
        "RankAsc": f'COUNTIFS(tbl_StoreMonth[MonthStart],B{r},tbl_StoreMonth[Sales],"<"&C{r})+1',
        "KeyDesc": f'TEXT(B{r},"yyyy-mm")&"|"&M{r}',
        "KeyAsc": f'TEXT(B{r},"yyyy-mm")&"|"&N{r}',
    }


def sheet_rows(result):
    """Returns {sheet name: list of row value lists} in DATA_SHEETS column order.
    A value given as ("=", text) is written as a formula."""
    out = {}
    out["Data"] = [[
        s["invoice_id"], s["ordered_on"], s["MonthStart"], s["WeekStart"], s["SourceZone"],
        s["store_no"], s["StoreName"], s["Region"], s["City"], s["category_name"], s["vendor_name"],
        s["item_no"], s["im_desc"], s["bottle_volume_ml"], s["sales_bottles"],
        round(s["sales_dollars"], 2), round(s["sales_liters"], 2)]
        for s in sorted(result["sales"], key=lambda x: (x["ordered_on"], x["invoice_id"]))]

    sm_cols = [c for c, _ in DATA_SHEETS["StoreMonth"][1]]
    rows = []
    for i, ((sno, ms), a) in enumerate(sorted(result["sm"].items(), key=lambda kv: (kv[0][1], kv[0][0]))):
        r = i + 2
        f = store_month_formulas(r)
        values = {"store_no": sno, "MonthStart": ms, "Sales": round(a[0], 2), "Bottles": a[1],
                  "Litres": round(a[2], 2), "Lines": a[3]}
        rows.append([values[c] if c in values else ("=", f[c]) for c in sm_cols])
    out["StoreMonth"] = rows

    out["Stores"] = [[s["store_no"], s["StoreName"], s["City"], s["County"], s["Region"], s["Address"], s["Zip"]]
                     for s in result["stores"].values()]
    out["Targets"] = [[t["store_no"]] + [float(t[f"2024-{m:02d}"]) for m in range(1, 13)]
                      for t in result["targets"]]
    out["Exceptions"] = [list(e) for e in result["exceptions"]] or [["(none)", "", "", 0, 0.0]]
    out["Files"] = [list(f) for f in result["file_log"]]
    out["Checks"] = [list(c) for c in result["checks"]]
    return out


# ----------------------------------------------------------------------------------------
# Step 7: write into the workbook without breaking pivots/charts ("surgical update")
#
# An .xlsx file is a zip folder of XML files. Re-saving the whole workbook with a Python
# library can drop pivot tables and charts made in WPS. So we open the zip, replace ONLY
# the <sheetData> part of the data sheets listed in DATA_SHEETS, resize their tables, tell
# pivots to refresh when the file is opened, and copy every other file inside unchanged.
# ----------------------------------------------------------------------------------------
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def col_letter(n):
    s = ""
    while n:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def excel_serial(d):
    return (d - date(1899, 12, 30)).days


def attrs(tag):
    return dict(re.findall(r'([\w:]+)="([^"]*)"', tag))


def sheet_paths(z):
    """Map sheet name -> path of its XML inside the zip."""
    wb = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    rel_target = {}
    for tag in re.findall(r"<Relationship\b[^>]*>", rels):
        a = attrs(tag)
        t = a["Target"]
        rel_target[a["Id"]] = t.lstrip("/") if t.startswith("/") else "xl/" + t
    out = {}
    for tag in re.findall(r"<sheet\b[^>]*>", wb):
        a = attrs(tag)
        rid = next(v for k, v in a.items() if k.endswith(":id"))
        out[a["name"]] = rel_target[rid]
    return out


def existing_styles(sheet_xml):
    """Style id (s="..") used by each column in row 1 (header) and row 2 (first data row)."""
    styles = {1: {}, 2: {}}
    for tag in re.findall(r"<c\b[^>]*>", sheet_xml):
        a = attrs(tag)
        m = re.match(r"([A-Z]+)(\d+)$", a.get("r", ""))
        if m and int(m.group(2)) in styles:
            styles[int(m.group(2))][m.group(1)] = a.get("s")
    return styles


def cell_xml(ref, value, style):
    s = f' s="{style}"' if style else ""
    if value is None or value == "":
        return f'<c r="{ref}"{s}/>' if style else ""
    if isinstance(value, tuple) and value[0] == "=":
        return f'<c r="{ref}"{s}><f>{escape(value[1])}</f></c>'
    if isinstance(value, (date, datetime)):
        return f'<c r="{ref}"{s}><v>{excel_serial(value)}</v></c>'
    if isinstance(value, bool):
        return f'<c r="{ref}"{s} t="b"><v>{int(value)}</v></c>'
    if isinstance(value, (int, float)):
        return f'<c r="{ref}"{s}><v>{repr(float(value)) if isinstance(value, float) else value}</v></c>'
    text = escape(str(value))
    space = ' xml:space="preserve"' if text != text.strip() else ""
    return f'<c r="{ref}"{s} t="inlineStr"><is><t{space}>{text}</t></is></c>'


def write_sheet_data(fh, headers, rows, styles):
    letters = [col_letter(i + 1) for i in range(len(headers))]
    fh.write(b"<sheetData>")
    fh.write(('<row r="1">' + "".join(cell_xml(f"{L}1", h, styles[1].get(L)) for L, h in zip(letters, headers))
              + "</row>").encode("utf-8"))
    buf = []
    for i, row in enumerate(rows, start=2):
        buf.append(f'<row r="{i}">' + "".join(cell_xml(f"{L}{i}", v, styles[2].get(L))
                                               for L, v in zip(letters, row)) + "</row>")
        if len(buf) >= 2000:
            fh.write("".join(buf).encode("utf-8"))
            buf = []
    fh.write("".join(buf).encode("utf-8"))
    fh.write(b"</sheetData>")


def workbook_is_open(path):
    lock = path.parent / ("~$" + path.name)
    if lock.exists():
        return True
    try:
        with open(path, "r+b"):
            return False
    except PermissionError:
        return True


def write_workbook(rows_by_sheet):
    if not WORKBOOK.exists():
        sys.exit(f"Workbook not found: {WORKBOOK}  (run scripts/03_build_workbook.py first)")
    if workbook_is_open(WORKBOOK):
        sys.exit("The workbook is open in WPS/Excel. Close it, then run Refresh_MIS.bat again.")

    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    backup = BACKUP_DIR / f"{WORKBOOK.stem}_{datetime.now():%Y%m%d_%H%M%S}.xlsx"
    shutil.copy2(WORKBOOK, backup)
    for old in sorted(BACKUP_DIR.glob(f"{WORKBOOK.stem}_*.xlsx"))[:-5]:   # keep the last 5
        old.unlink()

    with zipfile.ZipFile(WORKBOOK) as zin:
        paths = sheet_paths(zin)
        missing = [s for s in rows_by_sheet if s not in paths]
        if missing:
            sys.exit(f"Workbook is missing sheets: {missing}")
        replaced = {paths[s]: s for s in rows_by_sheet}
        new_size = {}                      # sheet name -> "A1:X123"

        # find the table file of each replaced sheet
        table_of_sheet = {}
        for sheet_name, sheet_path in paths.items():
            if sheet_name not in rows_by_sheet:
                continue
            rel_path = sheet_path.replace("worksheets/", "worksheets/_rels/") + ".rels"
            if rel_path in zin.namelist():
                rels = zin.read(rel_path).decode("utf-8")
                for tag in re.findall(r"<Relationship\b[^>]*>", rels):
                    a = attrs(tag)
                    if a["Type"].endswith("/table"):
                        target = a["Target"]
                        if target.startswith("/"):
                            table_of_sheet[sheet_name] = target.lstrip("/")
                        else:
                            table_of_sheet[sheet_name] = os.path.normpath(
                                os.path.join(os.path.dirname(sheet_path), target)).replace("\\", "/")

        fd, tmp_name = tempfile.mkstemp(suffix=".xlsx", dir=str(WORKBOOK.parent))
        os.close(fd)
        with zipfile.ZipFile(tmp_name, "w", zipfile.ZIP_DEFLATED, allowZip64=True) as zout:
            tables_to_fix = {}
            for sheet_name, (table_name, cols) in DATA_SHEETS.items():
                if sheet_name not in rows_by_sheet:
                    continue
                headers = [c for c, _ in cols]
                rows = rows_by_sheet[sheet_name]
                last = f"{col_letter(len(headers))}{max(len(rows), 1) + 1}"
                new_size[sheet_name] = f"A1:{last}"
                if sheet_name in table_of_sheet:
                    tables_to_fix[table_of_sheet[sheet_name]] = new_size[sheet_name]

            for item in zin.infolist():
                name = item.filename
                if name == "xl/calcChain.xml":
                    continue                                   # Excel/WPS rebuild it
                data = zin.read(name)
                if name in replaced:
                    sheet_name = replaced[name]
                    xml = data.decode("utf-8")
                    styles = existing_styles(xml)
                    m = re.search(r"<sheetData\s*/>|<sheetData\b[^>]*>.*?</sheetData>", xml, re.S)
                    if not m:
                        sys.exit(f"Could not find the data part of sheet {sheet_name}")
                    head = re.sub(r'<dimension ref="[^"]*"\s*/>', f'<dimension ref="{new_size[sheet_name]}"/>',
                                  xml[:m.start()])
                    tail = xml[m.end():]
                    headers = [c for c, _ in DATA_SHEETS[sheet_name][1]]
                    with zout.open(item.filename, "w", force_zip64=True) as fh:
                        fh.write(head.encode("utf-8"))
                        write_sheet_data(fh, headers, rows_by_sheet[sheet_name], styles)
                        fh.write(tail.encode("utf-8"))
                    continue
                if name in tables_to_fix:
                    xml = data.decode("utf-8")
                    ref = tables_to_fix[name]
                    xml = re.sub(r'(<table\b[^>]*\bref=")[^"]*(")', rf"\g<1>{ref}\2", xml, count=1)
                    xml = re.sub(r'(<autoFilter\b[^>]*\bref=")[^"]*(")', rf"\g<1>{ref}\2", xml, count=1)
                    data = xml.encode("utf-8")
                elif name.startswith("xl/pivotCache/pivotCacheDefinition"):
                    xml = data.decode("utf-8")
                    if "refreshOnLoad=" in xml:
                        xml = re.sub(r'refreshOnLoad="[^"]*"', 'refreshOnLoad="1"', xml, count=1)
                    else:
                        xml = re.sub(r"<pivotCacheDefinition\b", '<pivotCacheDefinition refreshOnLoad="1"', xml, count=1)
                    for sheet_name, ref in new_size.items():   # range-based pivot source
                        xml = re.sub(rf'(<worksheetSource\b[^>]*\bref=")[^"]*("[^>]*\bsheet="{re.escape(sheet_name)}")',
                                     rf"\g<1>{ref}\2", xml)
                    data = xml.encode("utf-8")
                elif name.startswith("xl/pivotTables/pivotTable") and name.endswith(".xml"):
                    # keep the column widths of the Pivots sheet when the pivots refresh
                    data = data.replace(b'useAutoFormatting="1"', b'useAutoFormatting="0"')
                elif name == "xl/workbook.xml":
                    xml = data.decode("utf-8")
                    if "<calcPr" in xml:
                        if "fullCalcOnLoad=" in xml:
                            xml = re.sub(r'fullCalcOnLoad="[^"]*"', 'fullCalcOnLoad="1"', xml)
                        else:
                            xml = xml.replace("<calcPr", '<calcPr fullCalcOnLoad="1"', 1)
                    else:
                        anchor = "</definedNames>" if "</definedNames>" in xml else "</sheets>"
                        xml = xml.replace(anchor, anchor + '<calcPr calcId="191029" fullCalcOnLoad="1"/>', 1)
                    data = xml.encode("utf-8")
                elif name == "[Content_Types].xml":
                    data = re.sub(rb'<Override[^>]*PartName="/xl/calcChain.xml"[^>]*/>', b"", data)
                elif name == "xl/_rels/workbook.xml.rels":
                    data = re.sub(rb'<Relationship[^>]*Target="[^"]*calcChain.xml"[^>]*/>', b"", data)
                zout.writestr(item, data)
    os.replace(tmp_name, WORKBOOK)
    return backup


def main():
    print("Refreshing the MIS pack ...")
    result = build_everything()
    rows = sheet_rows(result)
    backup = write_workbook(rows)
    print(f"  files read          : {len(result['file_log'])}")
    print(f"  rows loaded         : {len(result['sales']):,}")
    print(f"  store-month rows    : {len(result['sm']):,}")
    print(f"  exceptions          : {len(result['exceptions'])}")
    print(f"  backup saved        : {backup.relative_to(WORKBOOK.parent.parent)}")
    for c in result["checks"]:
        if c[3] in ("FAIL", "CHECK") or c[0] == "ALL CHECKS":
            print(f"  [{c[3]:>5}] {c[0]}: expected {c[1]}, got {c[2]}")
    if result["n_fail"]:
        print("\n*** Some checks FAILED - look at the Checks sheet before sending the report. ***")
        sys.exit(1)
    print("\nDone. Open workbook\\Iowa_Spirits_MIS_Pack.xlsx in WPS, check the Control sheet,")
    print("then Tools > Export to PDF on the Dashboard sheet.")


if __name__ == "__main__":
    main()
