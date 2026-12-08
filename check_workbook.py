from collections import Counter
from pathlib import Path
from openpyxl import load_workbook

path = Path(__file__).with_name("Pivot Table & Charts (Answer Sheet).xlsx")
workbook = load_workbook(path, read_only=True, data_only=True)
try:
    raw = workbook["DATA SET"].iter_rows(values_only=True, max_col=5)
    assert next(raw) == ("Date", "Region", "Product", "Sales", "Quantity")
    rows = [row for row in raw if row[0] is not None]
    assert len(rows) == 20
    by_region = Counter()
    by_month = Counter()
    above_threshold = 0
    for when, region, product, sales, quantity in rows:
        by_region[region] += sales
        by_month[when.strftime("%Y-%m")] += sales
        above_threshold += sales > 400
    total = sum(row[3] for row in rows)
    assert sum(by_region.values()) == sum(by_month.values()) == total
    dashboard = workbook["Q8"]
    grand_totals = [row[i + 1] for row in dashboard.iter_rows(values_only=True)
                    for i, value in enumerate(row[:-1])
                    if isinstance(value, str) and value.strip() == "Grand Total"]
    assert total in grand_totals, (total, grand_totals)
    print("Sales by region:", dict(sorted(by_region.items())))
    print("Sales by month:", dict(sorted(by_month.items())))
    print(f"Grand total: {total}; sales over 400: {above_threshold}")
finally:
    workbook.close()
