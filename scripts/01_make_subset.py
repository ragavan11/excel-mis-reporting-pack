"""
01_make_subset.py  -  ONE-TIME data preparation (run once, before anything else)

What it does, in plain words:
  1. Reads the big public file "Iowa Liquor Sales, 2024" row by row
     (it is ~2.6 million rows, so we never load it all into memory).
  2. Keeps only 4 counties. Each county becomes one "sales zone" (region).
  3. In each county picks 10 stores at random (fixed seed) among regular accounts
     (ordered in all 12 months, at least $50k bought in 2024).
     It also keeps 1 extra store that is deliberately LEFT OUT of the store
     master, so the MIS can show how an "unmapped store code" is caught.
  4. Writes:
       data/raw_source/subset_2024.csv        clean real rows for those stores (not committed to git)
       data/reference/store_master.csv        store list with region
       data/reference/targets.csv             monthly targets per store (simulated, rule below)
       data/reference/expected_totals.csv     true totals per zone x month (used for reconciliation)
       data/reference/selection_summary.txt   what was picked and why

Usage:
  py scripts/01_make_subset.py data/raw_source/iowa_liquor_sales_2024_1261_rows.zip
  (the publisher's download is a zip of several CSV parts; a single .csv also works)
"""
import csv
import statistics
import sys
from collections import defaultdict
from datetime import datetime
from pathlib import Path

PROJECT = Path(__file__).resolve().parent.parent
RAW_DIR = PROJECT / "data" / "raw_source"
REF_DIR = PROJECT / "data" / "reference"

# County (as written in the source, upper-cased) -> sales zone name used in the MIS
ZONES = {
    "POLK": "Central",       # Des Moines
    "LINN": "East",          # Cedar Rapids
    "SCOTT": "Quad Cities",  # Davenport
    "JOHNSON": "University", # Iowa City
}
STORES_PER_ZONE = 10
MIN_SALES = 50_000           # "regular account": bought at least $50k of spirits in 2024
SEED = 2024                  # fixed random seed -> the same stores are picked every run
MAX_ROWS = 150_000           # keep the workbook light enough for 32-bit spreadsheet apps
UNMAPPED_ZONE = "University" # zone that gets the extra "new store" missing from the master

# Columns we carry forward (the rest of the 23 source columns are not needed)
KEEP = ["invoice_id", "ordered_on", "store_no", "store_name", "store_address", "store_city",
        "store_zip_code", "county_name", "category_name", "vendor_name", "item_no", "im_desc",
        "bottle_volume_ml", "sales_bottles", "sales_dollars", "sales_liters"]
# NOTE: state_bottle_cost / state_bottle_retail exist in the schema but are EMPTY in the
# 2024 export, so they are not used (no gross-margin KPI).


def parse_date(text):
    """The source uses ISO dates; accept a few other shapes just in case."""
    text = text.strip()[:10]
    for fmt in ("%Y-%m-%d", "%m/%d/%Y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    raise ValueError(f"Unrecognised date: {text!r}")


def to_float(text):
    try:
        return float(text)
    except (TypeError, ValueError):
        return 0.0


def iter_rows(raw_path):
    """Yield every row (as a dict) from a .csv file or from all CSV parts inside a .zip."""
    import io
    import zipfile
    if str(raw_path).lower().endswith(".zip"):
        with zipfile.ZipFile(raw_path) as z:
            for name in sorted(n for n in z.namelist() if n.lower().endswith(".csv")):
                with z.open(name) as f:
                    reader = csv.DictReader(io.TextIOWrapper(f, encoding="utf-8", newline=""))
                    missing = [c for c in KEEP if c not in reader.fieldnames]
                    if missing:
                        sys.exit(f"{name} is missing columns: {missing}")
                    yield from reader
    else:
        with open(raw_path, newline="", encoding="utf-8") as f:
            reader = csv.DictReader(f)
            missing = [c for c in KEEP if c not in reader.fieldnames]
            if missing:
                sys.exit(f"Source file is missing columns: {missing}")
            yield from reader


def pass1_profile(raw_path):
    """First read: total sales, active months and row count for every store in the 4 counties."""
    stores = defaultdict(lambda: {"sales": 0.0, "rows": 0, "months": set(), "county": "",
                                   "name": "", "city": "", "address": "", "zip": ""})
    total_rows = 0
    for row in iter_rows(raw_path):
        if True:
            total_rows += 1
            county = (row["county_name"] or "").strip().upper()
            if county not in ZONES:
                continue
            s = stores[row["store_no"].strip()]
            s["sales"] += to_float(row["sales_dollars"])
            s["rows"] += 1
            s["months"].add(parse_date(row["ordered_on"]).month)
            s["county"] = county
            s["name"] = row["store_name"].strip()
            s["city"] = row["store_city"].strip()
            s["address"] = row["store_address"].strip()
            s["zip"] = row["store_zip_code"].strip()
    return stores, total_rows


def choose_stores(stores):
    """Per county: a seeded random sample of N stores among 'regular accounts'
    (ordered in all 12 months and bought at least MIN_SALES in 2024).
    Random (not 'top N') gives a realistic mix of big and small accounts and keeps the
    workbook light; the fixed seed makes the choice repeatable."""
    import random
    per_zone = STORES_PER_ZONE
    while True:
        rnd = random.Random(SEED)
        chosen, extra = {}, None
        for county, zone in ZONES.items():
            eligible = sorted(k for k, v in stores.items()
                              if v["county"] == county and len(v["months"]) == 12 and v["sales"] >= MIN_SALES)
            picked = rnd.sample(eligible, per_zone + (1 if zone == UNMAPPED_ZONE else 0))
            for k in picked[:per_zone]:
                chosen[k] = zone
            if zone == UNMAPPED_ZONE:
                extra = picked[per_zone]              # one more store = the "new outlet"
        rows = sum(stores[k]["rows"] for k in chosen) + (stores[extra]["rows"] if extra else 0)
        if rows <= MAX_ROWS or per_zone <= 5:
            return chosen, extra, per_zone, rows
        per_zone -= 1


def clean_name(name):
    """Readable store name: 'SAM'S CLUB 6344 / WINDSOR HEIGHTS' -> "Sam's Club 6344 / Windsor Heights"."""
    words = []
    for w in name.split():
        if w[0].isdigit():
            words.append(w.lower())                       # 73RD -> 73rd
        else:
            words.append("-".join(part[:1].upper() + part[1:].lower() for part in w.split("-")))
    return " ".join(words)


def main():
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    raw_path = Path(sys.argv[1])
    REF_DIR.mkdir(parents=True, exist_ok=True)

    print("Pass 1: profiling stores ...")
    stores, total_rows = pass1_profile(raw_path)
    chosen, extra, per_zone, est_rows = choose_stores(stores)
    print(f"  source rows: {total_rows:,}; stores in the 4 counties: {len(stores):,}")
    print(f"  chosen: {len(chosen)} stores ({per_zone} per zone) + 1 unmapped; ~{est_rows:,} rows")

    keep_ids = set(chosen) | ({extra} if extra else set())
    zone_of = dict(chosen)
    if extra:
        zone_of[extra] = UNMAPPED_ZONE

    print("Pass 2: writing the subset ...")
    subset_path = RAW_DIR / "subset_2024.csv"
    monthly = defaultdict(float)                       # (store, month) -> sales
    expected = defaultdict(lambda: [0, 0.0, 0])        # (zone, yyyy-mm) -> [rows, sales, bottles]
    seen_ids, dup_ids = set(), 0
    with open(subset_path, "w", newline="", encoding="utf-8") as out:
        writer = csv.writer(out)
        writer.writerow(KEEP + ["zone"])
        for row in iter_rows(raw_path):
            sno = row["store_no"].strip()
            if sno not in keep_ids:
                continue
            if row["invoice_id"] in seen_ids:          # the real data should not repeat lines
                dup_ids += 1
                continue
            seen_ids.add(row["invoice_id"])
            d = parse_date(row["ordered_on"])
            row["ordered_on"] = d.isoformat()
            writer.writerow([row[c].strip() if isinstance(row[c], str) else row[c] for c in KEEP]
                            + [zone_of[sno]])
            ym = f"{d.year}-{d.month:02d}"
            monthly[(sno, d.month)] += to_float(row["sales_dollars"])
            e = expected[(zone_of[sno], ym)]
            e[0] += 1
            e[1] += to_float(row["sales_dollars"])
            e[2] += int(to_float(row["sales_bottles"]))

    # Store master (the extra "new" store is deliberately NOT in it)
    with open(REF_DIR / "store_master.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["store_no", "StoreName", "City", "County", "Region", "Address", "Zip"])
        for sno in sorted(chosen, key=lambda k: (chosen[k], -stores[k]["sales"])):
            s = stores[sno]
            w.writerow([sno, clean_name(s["name"]), clean_name(s["city"]), clean_name(s["county"]),
                        chosen[sno], clean_name(s["address"]), s["zip"]])

    # Targets (SIMULATED): store's median monthly sales x month seasonality x 1.05, rounded to 100
    month_tot = defaultdict(float)
    for (sno, m), v in monthly.items():
        if sno in chosen:
            month_tot[m] += v
    avg_month = sum(month_tot.values()) / 12
    season = {m: month_tot[m] / avg_month for m in range(1, 13)}
    with open(REF_DIR / "targets.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["store_no"] + [f"2024-{m:02d}" for m in range(1, 13)])
        for sno in sorted(chosen, key=lambda k: (chosen[k], -stores[k]["sales"])):
            med = statistics.median(monthly[(sno, m)] for m in range(1, 13))
            w.writerow([sno] + [int(round(med * season[m] * 1.05 / 100.0) * 100) for m in range(1, 13)])

    with open(REF_DIR / "expected_totals.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["zone", "month", "rows", "sales_dollars", "sales_bottles"])
        for (zone, ym) in sorted(expected):
            r, s, b = expected[(zone, ym)]
            w.writerow([zone, ym, r, f"{s:.2f}", b])

    with open(REF_DIR / "selection_summary.txt", "w", encoding="utf-8") as f:
        f.write(f"Source rows read: {total_rows:,}\n")
        f.write(f"Stores per zone: {per_zone} (seeded random sample, seed {SEED}, of stores "
                f"active all 12 months with at least ${MIN_SALES:,} sales)\n")
        f.write(f"Subset rows written: {len(seen_ids):,} (duplicate invoice_id skipped in source: {dup_ids})\n")
        f.write(f"Unmapped 'new store' (left out of store_master on purpose): {extra} "
                f"({stores[extra]['name'] if extra else '-'}) in zone {UNMAPPED_ZONE}\n")
        f.write("Seasonality index used for targets: "
                + ", ".join(f"{m}:{season[m]:.3f}" for m in range(1, 13)) + "\n")
        for zone in ZONES.values():
            f.write(f"\n{zone}:\n")
            for sno in [k for k in chosen if chosen[k] == zone]:
                s = stores[sno]
                f.write(f"  {sno:>6}  {s['name']:<45} {s['city']:<16} sales ${s['sales']:>12,.2f}  rows {s['rows']:>6,}\n")
    print(f"Done. Subset rows: {len(seen_ids):,}. See data/reference/selection_summary.txt")


if __name__ == "__main__":
    main()
