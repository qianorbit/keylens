# -*- coding: utf-8 -*-
"""Public-contract tests for ordered composite audit keys."""
from pathlib import Path

import pytest
from openpyxl import Workbook

import keylens


def book(path, rows, headers=("k1", "k2", "value")):
    wb = Workbook()
    ws = wb.active
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)
    return Path(path)


def test_components_are_ordered_and_never_concatenated(tmp_path):
    left = book(tmp_path / "left.xlsx", [
        ("ab", "c", "one"), ("a", "bc", "two"), ("甲", "乙", "三")])
    right = book(tmp_path / "right.xlsx", [
        ("ab", "c", "one"), ("a", "bc", "different"), ("甲", "乙", "三")])
    report = keylens.audit(left, right, key=("k1", "k2"))
    assert report.summary["expected_pairs"] == 3
    assert report.summary["false_matches"] == 0
    assert report.summary["missed_matches"] == 0
    assert report.issues == []


def test_reversed_components_are_distinct(tmp_path):
    left = book(tmp_path / "left.xlsx", [("甲", "乙", "v")])
    right = book(tmp_path / "right.xlsx", [("乙", "甲", "v")])
    report = keylens.audit(left, right, key=["k1", "k2"])
    assert report.summary["expected_pairs"] == 0
    assert report.summary["false_matches"] == 0
    assert report.summary["missed_matches"] == 0


@pytest.mark.parametrize("keys", [(), [], ["k1", "k1"], ("k1", "missing"), ("", "k2"), None, 7])
def test_invalid_audit_key_specs_raise_value_error(tmp_path, keys):
    a = book(tmp_path / "a.xlsx", [("x", "y", "v")])
    b = book(tmp_path / "b.xlsx", [("x", "y", "v")])
    with pytest.raises(ValueError):
        keylens.audit(a, b, key=keys)


def test_single_string_key_behavior_is_preserved(tmp_path):
    a = book(tmp_path / "a.xlsx", [("x", "y", "same")])
    b = book(tmp_path / "b.xlsx", [("x", "z", "same")])
    report = keylens.audit(a, b, key="k1")
    assert report.summary["expected_pairs"] == 1
    assert report.summary["false_matches"] == 0
    assert report.summary["missed_matches"] == 0


def test_partial_null_groups_match_like_pandas_but_never_across_other_components(tmp_path):
    # "NA" is a pandas null in both modes; it is a valid literal Excel text key.
    a = book(tmp_path / "left.xlsx", [(None, "north", "a"), ("NA", "north", "b"),
                                      (None, "south", "c"), ("other", "east", "d")])
    b = book(tmp_path / "right.xlsx", [(None, "north", "a"), (None, "south", "b"),
                                       (None, "south", "c"), ("other", "east", "d")])
    report = keylens.audit(a, b, key=("k1", "k2"))
    for mode in ("default", "str"):
        assert report.summary["modes"][mode]["matches"] == 5
        assert report.summary["modes"][mode]["null_matches"] == 4
    nulls = [i for i in report.issues if i["code"] == "NULL_MATCH"]
    assert len(nulls) == 2
    for issue in nulls:
        mode, = issue["modes"]
        assert issue["left"]["imported"][mode] == issue["right"]["imported"][mode]
        assert issue["left"]["imported"][mode][0] is None
    example = next(i for i in report.issues if i["code"] == "FALSE_MATCH")
    assert example["left"]["imported"]["default"] in ([None, "north"], [None, "south"])
