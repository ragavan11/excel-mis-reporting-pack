# Messiness log (simulated problems)

The sales numbers are **real** (Iowa Liquor Sales 2024, CC BY 4.0). The split into branch files and every problem below were **added on purpose** by `scripts/02_make_branch_exports.py` (random seed 2024, so it is repeatable).

| Zone | Date format | Simulated problems |
|---|---|---|
| Central | `%m/%d/%Y` | clean headers; store names typed inconsistently |
| East | `%d-%m-%Y` | Title Case headers, money as text; store names typed inconsistently |
| Quad Cities | `%Y-%m-%d` | 2 junk lines above header, TOTAL footer; store names typed inconsistently |
| University | `%d-%b-%Y` | column order differs, blank rows, duplicate lines; store names typed inconsistently |

| Problem | Count |
|---|---|
| Duplicated lines inside University files | 167 |
| Blank rows inside University files | 75 |
| Junk title lines above header (Quad Cities) | 24 |
| TOTAL footer rows (Quad Cities) | 12 |
| Re-sent file `Sales_2024-03_East_RESENT.csv` (whole file duplicated) | 719 lines |
| Store not in the store master ("new outlet") | 1 store - see `data/reference/selection_summary.txt` |

## Files

| File | Zone | Month | Real lines | Lines in file (incl. duplicates) |
|---|---|---|---|---|
| `data/branch_exports/Sales_2024-01_Central.csv` | Central | 01 | 1,306 | 1,306 |
| `data/branch_exports/Sales_2024-02_Central.csv` | Central | 02 | 1,238 | 1,238 |
| `data/branch_exports/Sales_2024-03_Central.csv` | Central | 03 | 1,281 | 1,281 |
| `data/branch_exports/Sales_2024-04_Central.csv` | Central | 04 | 1,216 | 1,216 |
| `data/branch_exports/Sales_2024-05_Central.csv` | Central | 05 | 1,288 | 1,288 |
| `data/branch_exports/Sales_2024-06_Central.csv` | Central | 06 | 1,293 | 1,293 |
| `data/branch_exports/Sales_2024-07_Central.csv` | Central | 07 | 1,309 | 1,309 |
| `data/branch_exports/Sales_2024-08_Central.csv` | Central | 08 | 1,339 | 1,339 |
| `data/branch_exports/Sales_2024-09_Central.csv` | Central | 09 | 1,151 | 1,151 |
| `data/branch_exports/Sales_2024-10_Central.csv` | Central | 10 | 1,302 | 1,302 |
| `data/branch_exports/Sales_2024-11_Central.csv` | Central | 11 | 1,210 | 1,210 |
| `data/incoming_next_month/Sales_2024-12_Central.csv` | Central | 12 | 1,311 | 1,311 |
| `data/branch_exports/Sales_2024-01_East.csv` | East | 01 | 692 | 692 |
| `data/branch_exports/Sales_2024-02_East.csv` | East | 02 | 660 | 660 |
| `data/branch_exports/Sales_2024-03_East.csv` | East | 03 | 719 | 719 |
| `data/branch_exports/Sales_2024-04_East.csv` | East | 04 | 805 | 805 |
| `data/branch_exports/Sales_2024-05_East.csv` | East | 05 | 807 | 807 |
| `data/branch_exports/Sales_2024-06_East.csv` | East | 06 | 725 | 725 |
| `data/branch_exports/Sales_2024-07_East.csv` | East | 07 | 849 | 849 |
| `data/branch_exports/Sales_2024-08_East.csv` | East | 08 | 697 | 697 |
| `data/branch_exports/Sales_2024-09_East.csv` | East | 09 | 793 | 793 |
| `data/branch_exports/Sales_2024-10_East.csv` | East | 10 | 840 | 840 |
| `data/branch_exports/Sales_2024-11_East.csv` | East | 11 | 791 | 791 |
| `data/incoming_next_month/Sales_2024-12_East.csv` | East | 12 | 916 | 916 |
| `data/branch_exports/Sales_2024-01_QuadCities.csv` | Quad Cities | 01 | 1,307 | 1,307 |
| `data/branch_exports/Sales_2024-02_QuadCities.csv` | Quad Cities | 02 | 966 | 966 |
| `data/branch_exports/Sales_2024-03_QuadCities.csv` | Quad Cities | 03 | 866 | 866 |
| `data/branch_exports/Sales_2024-04_QuadCities.csv` | Quad Cities | 04 | 1,082 | 1,082 |
| `data/branch_exports/Sales_2024-05_QuadCities.csv` | Quad Cities | 05 | 998 | 998 |
| `data/branch_exports/Sales_2024-06_QuadCities.csv` | Quad Cities | 06 | 921 | 921 |
| `data/branch_exports/Sales_2024-07_QuadCities.csv` | Quad Cities | 07 | 950 | 950 |
| `data/branch_exports/Sales_2024-08_QuadCities.csv` | Quad Cities | 08 | 835 | 835 |
| `data/branch_exports/Sales_2024-09_QuadCities.csv` | Quad Cities | 09 | 1,003 | 1,003 |
| `data/branch_exports/Sales_2024-10_QuadCities.csv` | Quad Cities | 10 | 879 | 879 |
| `data/branch_exports/Sales_2024-11_QuadCities.csv` | Quad Cities | 11 | 856 | 856 |
| `data/incoming_next_month/Sales_2024-12_QuadCities.csv` | Quad Cities | 12 | 1,088 | 1,088 |
| `data/branch_exports/Sales_2024-01_University.csv` | University | 01 | 1,434 | 1,448 |
| `data/branch_exports/Sales_2024-02_University.csv` | University | 02 | 1,174 | 1,185 |
| `data/branch_exports/Sales_2024-03_University.csv` | University | 03 | 1,235 | 1,247 |
| `data/branch_exports/Sales_2024-04_University.csv` | University | 04 | 1,486 | 1,500 |
| `data/branch_exports/Sales_2024-05_University.csv` | University | 05 | 1,523 | 1,538 |
| `data/branch_exports/Sales_2024-06_University.csv` | University | 06 | 1,377 | 1,390 |
| `data/branch_exports/Sales_2024-07_University.csv` | University | 07 | 1,613 | 1,629 |
| `data/branch_exports/Sales_2024-08_University.csv` | University | 08 | 1,338 | 1,351 |
| `data/branch_exports/Sales_2024-09_University.csv` | University | 09 | 1,328 | 1,341 |
| `data/branch_exports/Sales_2024-10_University.csv` | University | 10 | 1,579 | 1,594 |
| `data/branch_exports/Sales_2024-11_University.csv` | University | 11 | 1,416 | 1,430 |
| `data/incoming_next_month/Sales_2024-12_University.csv` | University | 12 | 1,716 | 1,733 |
