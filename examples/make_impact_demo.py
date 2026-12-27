"""Generate three synthetic workbooks for the join-impact demonstration.

No customer data, network calls, or financial assumptions beyond the stated
same-currency, same-unit quantity × unit price model.
Usage: python examples/make_impact_demo.py OUTPUT_DIRECTORY
"""
from __future__ import annotations

import argparse
from pathlib import Path

from openpyxl import Workbook


def _write(path, title, headers, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = title
    ws.append(headers)
    for values, fmt in rows:
        ws.append(values)
        if fmt:
            ws.cell(ws.max_row, 1).number_format = fmt
    ws.freeze_panes = "A2"
    ws.column_dimensions["A"].width = 15
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 30
    with path.open("xb") as dst:
        wb.save(dst)
    wb.close()


def generate(directory):
    directory = Path(directory)
    directory.mkdir(parents=True, exist_ok=True)
    orders = directory / "impact-orders.xlsx"
    balanced = directory / "impact-prices-balanced.xlsx"
    unequal = directory / "impact-prices-unequal.xlsx"
    for p in (orders, balanced, unequal):
        if p.exists():
            raise FileExistsError(p)
    _write(orders, "Orders", ["sku", "quantity", "description"], [
        ((123, 5, "Display ID 00123"), "00000"),
        ((42, 2, "Display ID 00042"), "00000"),
        ((77, 1, "Display ID 77"), None),
    ])
    for path, missed_price in ((balanced, 50), (unequal, 75)):
        _write(path, "Prices", ["sku", "unit_price", "description"], [
            ((123, 20, "Different ID 123"), None),
            (("00042", missed_price, "Display ID 00042"), None),
            ((77, 10, "Display ID 77"), None),
        ])
    return orders, balanced, unequal


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("output_directory", type=Path)
    args = parser.parse_args()
    for path in generate(args.output_directory):
        print(path)


if __name__ == "__main__":
    main()
