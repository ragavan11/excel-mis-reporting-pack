"""
load_next_month.py  -  DEMO helper: "the branches have sent December".

Moves the files waiting in data/incoming_next_month/ into data/branch_exports/,
exactly like a person saving the new month's e-mail attachments into the folder.
Then run Refresh_MIS.bat and the report moves to December by itself.

  py scripts/load_next_month.py          move the waiting files in
  py scripts/load_next_month.py --undo   put December back (to repeat the demo)
"""
import re
import shutil
import sys

from mis_config import EXPORTS_DIR, NEXT_MONTH_DIR


def main():
    NEXT_MONTH_DIR.mkdir(parents=True, exist_ok=True)
    if "--undo" in sys.argv:
        moved = [f for f in EXPORTS_DIR.glob("Sales_2024-12_*.csv")]
        for f in moved:
            shutil.move(str(f), NEXT_MONTH_DIR / f.name)
        print(f"Moved {len(moved)} December file(s) back to {NEXT_MONTH_DIR.name}/")
        return
    waiting = sorted(NEXT_MONTH_DIR.glob("Sales_*.csv"))
    if not waiting:
        print(f"No files waiting in {NEXT_MONTH_DIR}")
        return
    for f in waiting:
        if not re.match(r"^Sales_\d{4}-\d{2}_[A-Za-z]+(_.*)?\.csv$", f.name):
            print(f"  skipped (name does not follow Sales_YYYY-MM_Zone.csv): {f.name}")
            continue
        shutil.move(str(f), EXPORTS_DIR / f.name)
        print(f"  moved {f.name}")
    print("Now run Refresh_MIS.bat (close the workbook first).")


if __name__ == "__main__":
    main()
