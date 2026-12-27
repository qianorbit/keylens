# -*- coding: utf-8 -*-
"""Public-contract tests for composite-key merge join modes."""
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

import keylens


def book(path, rows, headers=("k1", "k2", "value")):
    wb = Workbook()
    ws = wb.active
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)
    return Path(path)


def sources(tmp_path, three=False):
    first = book(tmp_path / "first.xlsx", [("x", 1, "a"), ("x", 1, "b"), ("y", 2, "c")])
    second = book(tmp_path / "second.xlsx", [("x", 1, "d"), ("x", 1, "e"), ("z", 3, "f")])
    result = {"first": first, "second": second}
    if three:
        result["third"] = book(tmp_path / "third.xlsx", [("x", 1, "g"), ("y", 2, "h"), ("z", 3, "i")])
    return result


@pytest.mark.parametrize("three,join,keys", [
    (False, "inner", [("x", 1)] * 4),
    (False, "left", [("x", 1)] * 4 + [("y", 2)]),
    (False, "right", [("x", 1)] * 4 + [("z", 3)]),
    (False, "outer", [("x", 1)] * 4 + [("y", 2), ("z", 3)]),
    (False, "left_anti", [("y", 2)]), (False, "right_anti", [("z", 3)]),
    (True, "inner", [("x", 1)] * 4),
    (True, "left", [("x", 1)] * 4 + [("y", 2)]),
    (True, "right", [("x", 1)] * 4 + [("y", 2), ("z", 3)]),
    (True, "outer", [("x", 1)] * 4 + [("y", 2), ("z", 3)]),
    (True, "left_anti", []), (True, "right_anti", []),
])
def test_join_expected_rows_for_two_and_three_sources(tmp_path, three, join, keys):
    tables = sources(tmp_path, three)
    result = book(tmp_path / "result.xlsx", [(a, b, "out") for a, b in keys])
    report = keylens.verify_merge(tables, result, key=["k1", "k2"], join=join)
    assert report.summary["join"] == join
    assert report.summary["key"] == ["k1", "k2"] or report.summary["key"] == ("k1", "k2")
    assert report.summary["expected_rows"] == len(keys)
    assert report.summary["actual_rows"] == len(keys)
    assert report.summary["matched_rows"] == len(keys)


def test_result_key_composite_projection_and_value_change_coordinates(tmp_path):
    src = book(tmp_path / "src.xlsx", [("甲", "1", "ok"), ("乙", "2", "expected")])
    result = book(tmp_path / "result.xlsx", [("甲", "1", "ok"), ("乙", "2", "wrong")], ("r1", "r2", "value"))
    report = keylens.verify_merge({"s": src}, result, key=("k1", "k2"),
                                  result_key=["r1", "r2"], columns={"value": ("s", "value")})
    assert report.summary["expected_rows"] == 2
    assert report.summary["actual_rows"] == 2
    assert report.summary["value_changes"] == 1
    changes = [i for i in report.issues if i["code"] == "MERGE_VALUE_MISMATCH"]
    assert changes and changes[0]["result"]["coordinate"] == "A3+B3"


@pytest.mark.parametrize("kwargs", [
    {"join": "cross"}, {"join": "aggregate"}, {"key": []},
    {"key": ["k1", "k2"], "result_key": ["r1"]},
])
def test_unsupported_modes_and_invalid_key_specs_raise(tmp_path, kwargs):
    src = book(tmp_path / "src.xlsx", [("x", 1, "a")])
    result = book(tmp_path / "result.xlsx", [("x", 1, "a")], ("r1", "r2", "value"))
    options = {"key": "k1"}
    options.update(kwargs)
    with pytest.raises(ValueError):
        keylens.verify_merge({"s": src, "t": src}, result, **options)


def test_anti_join_requires_two_sources_and_empty_sources_have_zero_inner(tmp_path):
    src = book(tmp_path / "src.xlsx", [])
    result = book(tmp_path / "result.xlsx", [])
    with pytest.raises(ValueError):
        keylens.verify_merge({"s": src}, result, key="k1", join="left_anti")
    report = keylens.verify_merge({"s": src, "t": src}, result, key="k1", join="inner")
    assert report.summary["expected_rows"] == 0
    assert report.summary["actual_rows"] == 0


def test_blank_component_is_not_expected_and_unknown_component_is_risk(tmp_path):
    src = book(tmp_path / "src.xlsx", [("valid", "1", "ok"), ("blank", None, "skip"), ("bad", "placeholder", "unknown")])
    wb = load_workbook(src)
    wb.active["B4"].value = "#N/A"
    wb.active["B4"].data_type = "e"
    wb.save(src)
    result = book(tmp_path / "result.xlsx", [("valid", "1", "ok"), ("blank", None, "out"), ("bad", "#N/A", "out")])
    wb = load_workbook(result)
    wb.active["B4"].data_type = "e"
    wb.save(result)
    report = keylens.verify_merge({"s": src}, result, key=["k1", "k2"])
    assert report.summary["expected_rows"] == 1
    assert report.summary["excluded_source_rows"] >= 1
    assert report.summary["key_extra_rows"] == 1
    assert report.summary["risk_counts"]["EXCEL_ERROR"] >= 1


@pytest.mark.parametrize("join", ["inner", "left", "right", "outer", "left_anti", "right_anti"])
def test_projected_duplicates_and_absent_sides_match_explicit_oracle(tmp_path, join):
    from collections import Counter
    from itertools import product

    # Repeated source projections plus a null-filled outer side; compare to an
    # independently materialized tiny multiset, not the factorized implementation.
    rows = [
        [("shared", "a"), ("shared", "a"), ("left", "l")],
        [("shared", "b"), ("shared", "B"), ("middle", "m")],
        [("shared", "c"), ("right", "r"), ("left", "L")],
    ]
    tables = {str(i): book(tmp_path / f"{i}.xlsx", data, ("id", "v"))
              for i, data in enumerate(rows)}
    expected = []
    for key in sorted({k for table in rows for k, _ in table}):
        values = [[v for k, v in table if k == key] for table in rows]
        a, b, c = map(bool, values)
        includes = {"inner": a and b and c, "left": a, "right": c,
                    "outer": a or b or c, "left_anti": a and not b and not c,
                    "right_anti": c and not a and not b}[join]
        if includes:
            expected.extend((key, x, y, z) for x, y, z in
                            product(*(side or [None] for side in values)))
    actual = expected[1:] + [("unexpected", None, "extra", None)]
    if actual and expected:
        actual.append((expected[0][0], "wrong", "wrong", "wrong"))
    result = book(tmp_path / "output.xlsx", actual, ("id", "x", "y", "z"))
    cols = {out: (str(i), "v") for i, out in enumerate(("x", "y", "z"))}
    report = keylens.verify_merge(tables, result, key="id", columns=cols, join=join)
    exp, act = Counter(expected), Counter(actual)
    missing, extra = exp - act, act - exp
    missing_keys = Counter()
    extra_keys = Counter()
    for (k, *_), n in missing.items():
        missing_keys[k] += n
    for (k, *_), n in extra.items():
        extra_keys[k] += n
    assert report.summary["expected_rows"] == len(expected)
    assert report.summary["matched_rows"] == sum((exp & act).values())
    assert report.summary["missing_rows"] == sum(missing.values())
    assert report.summary["extra_rows"] == sum(extra.values())
    assert report.summary["value_changes"] == sum((missing_keys & extra_keys).values())
