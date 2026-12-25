# -*- coding: utf-8 -*-
"""Oracle 测试：tmp_path 用 openpyxl 建小表，对比真实 pandas inner merge 与 keylens。
业务预期：建表时同步记录的显示文本（文本不改、整数按 mask 填 0、None 不匹配）；
实际行对：pd.read_excel 与 pd.read_excel(dtype=str) 各按原始行号+sku 做真实 inner merge
（无 to_numeric/strip 等强制转换、不预先去重），按集合求多出/缺少，核对每模式 summary
与跨模式并集 issues（从 issues 还原行号对与所属 modes）。
运行：python -m pytest tests/test_against_merge.py -q
"""
from __future__ import annotations

import json

import pytest
from openpyxl import Workbook

import keylens
import pandas as pd

# 每组每侧 5-10 行；行=(sku, name, 掩码或 None)
GROUPS = [
    ("numeric_text_mask", [(123, "甲", "00000"), (42, "乙", "00000"), (7, "丙", "0000"), ("00007", "丁", None), (88, "戊", None)],
     [(123, "甲", None), ("00042", "乙", None), (7, "丙", None), ("00007", "丁", None), (88, "戊", None)]),
    ("different_order", [(10, "A", None), (20, "B", None), (30, "C", "0000"), (40, "D", None), (50, "E", None), (60, "F", None)],
     [(30, "C", None), (50, "E", None), (10, "A", None), (60, "F", None), (20, "B", None), (40, "D", None)]),
    ("duplicate_ids", [(101, "a", None), (102, "b", None), (103, "c", None), (102, "b", None), (104, "d", None)],
     [(101, "a", None), (102, "b", None), (102, "b", None), (103, "c", None), (104, "d", None)]),
    ("null_keys", [(None, "只有名称一", None), ("SKU-9", "有键一", None), (None, "只有名称二", None), ("SKU-8", "有键二", None), (None, "只有名称三", None)],
     [("SKU-9", "有键一", None), ("SKU-8", "有键二", None), ("SKU-7", "有键三", None), ("SKU-6", "有键四", None), (None, "有键五", None)]),
    ("mixed_alpha_numeric", [("A12", "x", None), (789, "数字键", None), ("B34", "y", None), (456, "数字键2", None), ("C56", "z", None)],
     [("A12", "x", None), (789, "数字键", None), ("C56", "z", None), (456, "数字键2", None), ("B34", "y", None)]),
]


def display_of(value, mask):
    """建表时同步记录的业务显示文本：文本不改、整数按 mask 填 0、None 无显示。"""
    if value is None:
        return None
    return value if isinstance(value, str) else str(int(value)).zfill(len(mask) if mask else 0)


def build(path, sheet, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(["sku", "name"])
    for sku, name, mask in rows:
        ws.append([sku, name])
        if mask:
            ws.cell(row=ws.max_row, column=1).number_format = mask
    wb.save(path)


def business_pairs(left_rows, right_rows):
    """业务预期源行对：显示文本相等（None 不匹配）；表头占第 1 行。"""
    return {(li, ri) for li, (lv, _, lm) in enumerate(left_rows, 2)
            for ri, (rv, _, rm) in enumerate(right_rows, 2)
            if (dl := display_of(lv, lm)) is not None and dl == display_of(rv, rm)}


def pandas_pairs(left_path, right_path, dtype):
    """真实 inner merge：pd.read_excel(+dtype=str) 读两表，按原始行号+sku 内连接，不转换、不去重。"""
    kw = {} if dtype is None else {"dtype": dtype}
    left = pd.read_excel(left_path, **kw).reset_index(drop=True)
    right = pd.read_excel(right_path, **kw).reset_index(drop=True)
    left["src_row"], right["src_row"] = left.index + 2, right.index + 2
    merged = left.merge(right, on="sku", how="inner", suffixes=("_L", "_R"))
    return {(int(a), int(b)) for a, b in zip(merged["src_row_L"], merged["src_row_R"])}


@pytest.mark.parametrize("name,left_rows,right_rows", GROUPS)
def test_against_real_merge(tmp_path, name, left_rows, right_rows):
    left, right = tmp_path / "left.xlsx", tmp_path / "right.xlsx"
    build(left, "左表", left_rows)
    build(right, "右表", right_rows)
    expected = business_pairs(left_rows, right_rows)
    actual = {"default": pandas_pairs(left, right, None), "str": pandas_pairs(left, right, str)}
    report = keylens.audit(left, right, key="sku", max_examples=1000)
    summary, modes = report.summary, report.summary["modes"]
    assert summary["expected_pairs"] == len(expected)
    assert summary["left_rows"] == len(left_rows) and summary["right_rows"] == len(right_rows)
    assert modes["display"]["matches"] == len(expected)
    for mode, pairs in actual.items():
        assert modes[mode]["matches"] == len(pairs)
        assert modes[mode]["false_matches"] == len(pairs - expected)
        assert modes[mode]["missed_matches"] == len(expected - pairs)
        assert modes[mode]["null_matches"] >= 0
    missed_union = expected - (actual["default"] & actual["str"])
    false_expected = {(p, frozenset(m for m, a in actual.items() if p in a)) for p in (actual["default"] | actual["str"]) - expected}
    missed_expected = {(p, frozenset(m for m, a in actual.items() if p not in a)) for p in missed_union}
    seen = {"FALSE_MATCH": set(), "MISSED_MATCH": set()}
    for issue in report.issues:
        if issue["code"] in seen:
            pair = (int("".join(c for c in issue["left"]["coordinate"] if c.isdigit())), int("".join(c for c in issue["right"]["coordinate"] if c.isdigit())))
            seen[issue["code"]].add((pair, frozenset(issue["modes"])))
    assert seen["FALSE_MATCH"] == false_expected
    assert seen["MISSED_MATCH"] == missed_expected
    assert summary["false_matches"] == len({p for p, _ in seen["FALSE_MATCH"]})
    assert summary["missed_matches"] == len(missed_union)
    assert isinstance(report.to_dict(), dict) and isinstance(json.loads(report.to_json()), dict)
