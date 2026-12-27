"""Measure projection shares the key reader's exact source evidence and rows."""
import datetime
import json

import pytest
from openpyxl import Workbook

from keylens._reader import read_inputs


def _book(path, headers, rows=(), *, sheet="Data"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Other"
    ws = wb.create_sheet(sheet)
    ws.append(headers)
    for row in rows:
        ws.append(row)
    return wb, ws


def test_measures_preserve_cells_and_key_alignment(tmp_path):
    a, b = tmp_path / "a.xlsx", tmp_path / "b.xlsx"
    wb, ws = _book(a, ["key", "Quantity", "notes", "region"], [
        ("A", 123456789012345, "large exact int", "US"),
        (None, None, None, None),
        ("B", -12.25, "numeric raw value", "EU"),
        ("C", "001.2500", None, "EU"),
        ("D", "=1+1", None, "US"),
        ("E", "#DIV/0!", None, "US"),
        ("F", None, None, "US"),
        ("G", 1.5, None, "US"),
        ("H", None, None, "US"),
        ("I", datetime.date(2024, 1, 1), None, "US"),
        (None, 7, "missing key retained", "US"),
    ])
    ws["B4"].number_format = "#,##0.00"
    ws["B9"].number_format = "0.0"
    ws.merge_cells("B9:B10")
    wb.save(a)
    wb.close()
    wb, ws = _book(b, ["region", "UnitPrice", "key"], [
        ("US", 1, "A"),
        (None, None, None),
        ("EU", 2.5, "B"),
        ("EU", "3.00", "C"),
        ("US", 7, None),
    ], sheet="Reference")
    wb.save(b)
    wb.close()

    legacy = read_inputs(a, b, ("key", "region"), "Data", "Reference")
    cells, nleft, modes, errors = read_inputs(
        a, b, ("key", "region"), "Data", "Reference",
        left_measure="Quantity", right_measure="UnitPrice",
    )
    assert [nleft, modes, errors] == list(legacy[1:])
    assert [{k: v for k, v in c.items() if k != "_measure"} for c in cells] == legacy[0]
    assert all("_measure" not in c for c in legacy[0])
    left, right = [c["_measure"] for c in cells[:nleft]], [c["_measure"] for c in cells[nleft:]]
    assert [c["coordinate"] for c in left] == ["B2", "B4", "B5", "B6", "B7", "B8", "B9", "B10", "B11", "B12"]
    assert [c["coordinate"] for c in right] == ["B2", "B4", "B5", "B6"]
    assert left[0]["value"] == 123456789012345 and type(left[0]["value"]) is int
    assert left[1]["value"] == -12.25 and left[1]["number_format"] == "#,##0.00"
    assert left[2]["value"] == "001.2500"
    assert left[3]["data_type"] == "f" and left[3]["value"] == "=1+1"
    assert left[4]["data_type"] == "e" and left[4]["value"] == "#DIV/0!"
    assert left[5]["value"] is None and not left[5]["merged"]
    assert left[6]["merged"] and left[6]["value"] == 1.5
    assert left[7]["merged"] and left[7]["value"] is None
    assert left[8]["data_type"] == "d" and left[8]["value"].startswith("2024-01-01")
    assert left[9]["value"] == 7
    assert all((c["file"], c["sheet"], c["column"]) == ("a.xlsx", "Data", "Quantity") for c in left)
    assert all((c["file"], c["sheet"], c["column"]) == ("b.xlsx", "Reference", "UnitPrice") for c in right)
    assert [c["value"] for c in right] == [1, 2.5, "3.00", 7]
    json.dumps(cells, allow_nan=False)


def test_measure_columns_validate_source_headers(tmp_path):
    a, b = tmp_path / "a.xlsx", tmp_path / "b.xlsx"
    wb, _ = _book(a, ["key", "Quantity", "Quantity"], [("A", 1, 2)])
    wb.save(a)
    wb.close()
    wb, _ = _book(b, ["key", "Price"], [("A", 3)])
    wb.save(b)
    wb.close()
    with pytest.raises(ValueError, match="duplicated"):
        read_inputs(a, b, "key", "Data", "Data", left_measure="Quantity")
    with pytest.raises(ValueError, match="not found"):
        read_inputs(a, b, "key", "Data", "Data", right_measure="Missing")
    for value in ("", " ", 0, False, ["Price"]):
        with pytest.raises(ValueError, match="right_measure"):
            read_inputs(a, b, "key", "Data", "Data", right_measure=value)

    # Request only one side; the unrequested side keeps the legacy schema.
    cells, nleft, _, _ = read_inputs(a, b, "key", "Data", "Data", right_measure="Price")
    assert nleft == 1 and "_measure" not in cells[0]
    assert cells[1]["_measure"]["value"] == 3


def test_header_only_measure_column_has_zero_records(tmp_path):
    a, b = tmp_path / "a.xlsx", tmp_path / "b.xlsx"
    for path in (a, b):
        wb, _ = _book(path, ["key", "Measure"])
        wb.save(path)
        wb.close()
    cells, nleft, _, _ = read_inputs(
        a, b, "key", "Data", "Data", left_measure="Measure", right_measure="Measure",
    )
    assert cells == [] and nleft == 0
