# -*- coding: utf-8 -*-
"""KeyLens 边界用例测试：结构异常、空白行坐标、空键、独有键、日期、特殊单元格。

样例一律用 openpyxl 现场生成到 pytest tmp_path（只依赖 openpyxl / pytest / keylens）；
只断言 keylens.audit 的公开行为，不依赖 examples/ 与内部模块实现。
运行：python -m pytest tests/test_edge_cases.py -q
"""

from __future__ import annotations

import datetime
import json
from pathlib import Path

import pytest
from openpyxl import Workbook

import keylens

SUMMARY_FIELDS = (
    "left_rows", "right_rows", "expected_pairs",
    "false_matches", "missed_matches", "excluded_rows", "modes",
)
MODE_FIELDS = (
    "matches", "false_matches", "missed_matches", "null_matches",
    "extra_rows", "duplicate_left", "duplicate_right",
)
SIDE_FIELDS = ("file", "sheet", "coordinate", "value", "display", "number_format", "imported")
CONFIRMED_CODES = {"FALSE_MATCH", "MISSED_MATCH"}
RISK_CODES = {
    "PRECISION_RISK", "DATE_RISK", "FORMULA", "EXCEL_ERROR", "UNSUPPORTED_FORMAT",
    "MERGED_CELL", "LEADING_ZERO", "NULL_MATCH", "DUPLICATE_KEY", "JOIN_EXPANSION",
}


def make_book(path, header, rows, sheet_name="明细"):
    """按行列表现场生成 xlsx：每行是 [(值, 数字格式或 None), ...]，按列序写入。"""
    path = Path(path)
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    for col, title in enumerate(header, start=1):
        ws.cell(row=1, column=col, value=title)
    for offset, row in enumerate(rows):
        for col, (value, fmt) in enumerate(row, start=1):
            cell = ws.cell(row=2 + offset, column=col, value=value)
            if fmt:
                cell.number_format = fmt
    wb.save(path)
    return path


def codes_of(report):
    return {issue["code"] for issue in report.issues}


def assert_summary_shape(report):
    """summary 含全部公开字段；每个模式含全部七项统计。"""
    summary = report.summary
    for field in SUMMARY_FIELDS:
        assert field in summary
    for mode in summary["modes"].values():
        for field in MODE_FIELDS:
            assert field in mode


# ---------------------------------------------------------------- 结构异常

def test_duplicate_key_column_raises(tmp_path):
    """表头重复目标键列名 -> ValueError，而不是取首个。"""
    left = make_book(tmp_path / "l.xlsx", ["sku", "name", "sku"],
                     [[("A", None), ("甲", None), ("A", None)]])
    right = make_book(tmp_path / "r.xlsx", ["sku", "name"], [[("A", None), ("甲", None)]])
    with pytest.raises(ValueError):
        keylens.audit(left, right, key="sku")


def test_missing_key_column_raises(tmp_path):
    """表头缺少目标键列 -> ValueError。"""
    left = make_book(tmp_path / "l.xlsx", ["product", "name"], [[("A", None), ("甲", None)]])
    right = make_book(tmp_path / "r.xlsx", ["sku", "name"], [[("A", None), ("甲", None)]])
    with pytest.raises(ValueError):
        keylens.audit(left, right, key="sku")


# ---------------------------------------------------------------- 空白行与原坐标

def test_blank_rows_ignored_original_coordinates(tmp_path):
    """完全空白行忽略且不计入行数；键放 B 列，错配对保留原坐标 B4 <-> B2。"""
    left = make_book(tmp_path / "l.xlsx", ["编号", "sku", "名称"], [
        [("左2", None), ("L-1", None), ("物品一", None)],
        [(None, None), (None, None), (None, None)],          # 完全空白行：忽略
        [("左4", None), (123, "00000"), ("物品四", None)],
    ])
    right = make_book(tmp_path / "r.xlsx", ["编号", "sku", "名称"], [
        [("右2", None), (123, None), ("物品二", None)],
        [(None, None), (None, None), (None, None)],          # 完全空白行：忽略
        [("右4", None), ("R-4", None), ("物品四b", None)],
    ])
    report = keylens.audit(left, right, key="sku")
    assert_summary_shape(report)
    summary = report.summary
    assert summary["left_rows"] == 2   # 空白行被忽略，不计入
    assert summary["right_rows"] == 2
    assert summary["false_matches"] == 1
    assert summary["missed_matches"] == 0  # L-1 / R-4 单侧独有键不算漏配
    false_issues = [i for i in report.issues if i["code"] == "FALSE_MATCH"]
    assert len(false_issues) == 1
    issue = false_issues[0]
    assert issue["left"]["coordinate"] == "B4"    # 键在 B 列，原坐标保留
    assert issue["right"]["coordinate"] == "B2"
    assert set(issue["modes"]) == {"default", "str"}  # 123 两种读法都配上，显示编号不同
    for side in ("left", "right"):
        for field in SIDE_FIELDS:
            assert field in issue[side]


# ---------------------------------------------------------------- 空键保留

def test_empty_key_with_other_data_kept(tmp_path):
    """键为空但带其他列内容的行保留，并计入行统计（不当作空白行）。"""
    left = make_book(tmp_path / "l.xlsx", ["sku", "name"], [
        [("A", None), ("正常行", None)],
        [(None, None), ("空键行", None)],   # 键空但名称非空：保留
    ])
    right = make_book(tmp_path / "r.xlsx", ["sku", "name"], [[("A", None), ("正常行", None)]])
    report = keylens.audit(left, right, key="sku")
    assert_summary_shape(report)
    assert report.summary["left_rows"] == 2   # 空键行被保留
    assert report.summary["right_rows"] == 1
    parsed = json.loads(report.to_json())   # JSON 有效
    assert isinstance(parsed, dict) and "summary" in parsed and "issues" in parsed


# ---------------------------------------------------------------- 独有键

def test_unique_keys_are_not_missed(tmp_path):
    """只在单侧出现的独有键不算漏配；正常配对不受影响。"""
    left = make_book(tmp_path / "l.xlsx", ["sku", "name"], [
        [("A-1", None), ("一", None)],
        [("A-2", None), ("二", None)],   # 左独有键
    ])
    right = make_book(tmp_path / "r.xlsx", ["sku", "name"], [[("A-1", None), ("一", None)]])
    report = keylens.audit(left, right, key="sku")
    assert_summary_shape(report)
    assert report.summary["missed_matches"] == 0        # 独有键不是漏配
    assert "MISSED_MATCH" not in codes_of(report)
    assert report.summary["expected_pairs"] == 1        # A-1 正常成对
    # 反方向：右独有键同样不算漏配
    left2 = make_book(tmp_path / "l2.xlsx", ["sku", "name"], [[("A-1", None), ("一", None)]])
    right2 = make_book(tmp_path / "r2.xlsx", ["sku", "name"], [
        [("A-1", None), ("一", None)],
        [("B-9", None), ("九", None)],   # 右独有键
    ])
    report2 = keylens.audit(left2, right2, key="sku")
    assert report2.summary["missed_matches"] == 0
    assert "MISSED_MATCH" not in codes_of(report2)


# ---------------------------------------------------------------- 日期与文本

def test_date_vs_text_default_fails_str_usable(tmp_path):
    """日期与文本键不兼容：default 模式合并失败记入 errors，str 模式仍可用；日期格只报风险。"""
    left = make_book(tmp_path / "l.xlsx", ["sku", "name"],
                     [[(datetime.date(2024, 1, 15), None), ("日期款", None)]])
    right = make_book(tmp_path / "r.xlsx", ["sku", "name"],
                      [[("2024-01-15", None), ("日期款", None)]])
    report = keylens.audit(left, right, key="sku")
    assert_summary_shape(report)
    codes = codes_of(report)
    assert "DATE_RISK" in codes                 # 日期格只作风险提示
    assert not (codes & CONFIRMED_CODES)        # 不兼容键不下确定错漏结论
    errors = report.summary["errors"]
    assert isinstance(errors, dict) and "default" in errors   # default 记入 errors
    assert "str" in report.summary["modes"]     # str 模式仍可用
    for field in MODE_FIELDS:
        assert field in report.summary["modes"]["str"]
    date_risks = [i for i in report.issues if i["code"] == "DATE_RISK"]
    assert date_risks
    left_side = date_risks[0]["left"]
    assert isinstance(left_side, dict)
    assert str(left_side["value"]).startswith("2024-01-15")  # 报告保留原始日期值


# ---------------------------------------------------------------- 特殊单元格

def make_special_book(path):
    """公式 / 错误值 / 布尔 / 复杂格式 / 合并键各一行；每行另留一个非空列（名称）。"""
    path = Path(path)
    wb = Workbook()
    ws = wb.active
    ws.title = "明细"
    ws.cell(row=1, column=1, value="sku")
    ws.cell(row=1, column=2, value="名称")
    specs = [
        (2, '=UPPER("sku-f")', "公式键", None, None),     # 公式键
        (3, "#DIV/0!", "错误键", "e", None),                # Excel 错误值键
        (4, True, "布尔键", None, None),                    # 布尔键
        (5, 123, "复杂格式", None, "#,##0.00"),             # 复杂数字格式键
        (6, "合并键", "合并上", None, None),                 # 合并键：左上角
        (7, None, "合并下", None, None),                    # 合并键：被覆盖格
    ]
    for row, value, name, data_type, fmt in specs:
        cell = ws.cell(row=row, column=1)
        cell.value = value
        if data_type:
            cell.data_type = data_type
        if fmt:
            cell.number_format = fmt
        ws.cell(row=row, column=2, value=name)
    ws.merge_cells("A6:A7")
    wb.save(path)
    return path


def test_special_cells_only_report_risks(tmp_path):
    """公式 / 错误 / 布尔 / 复杂格式 / 合并键只报风险，不下确定错漏；JSON 有效且原文件不变。"""
    left = make_special_book(tmp_path / "l.xlsx")
    right = make_special_book(tmp_path / "r.xlsx")
    left_before, right_before = left.read_bytes(), right.read_bytes()
    report = keylens.audit(left, right, key="sku")
    assert_summary_shape(report)
    codes = codes_of(report)
    assert {"FORMULA", "EXCEL_ERROR", "UNSUPPORTED_FORMAT", "MERGED_CELL"} <= codes
    assert not (codes & CONFIRMED_CODES)          # 只报风险，无确定错漏
    summary = report.summary
    assert summary["expected_pairs"] == 0         # 全部键不可判定
    assert summary["excluded_rows"] == 12         # 每侧 6 行全部不可判定
    for issue in report.issues:                   # 每条 issue 结构完整
        assert issue["code"] in RISK_CODES | CONFIRMED_CODES
        assert isinstance(issue["modes"], list)
        for side in ("left", "right"):
            if issue[side] is not None:
                for field in SIDE_FIELDS:
                    assert field in issue[side]
    parsed = json.loads(report.to_json())       # JSON 有效
    assert isinstance(parsed, dict) and "summary" in parsed and "issues" in parsed
    assert left.read_bytes() == left_before        # 原文件不变
    assert right.read_bytes() == right_before


# ---------------------------------------------------------------- 重复键与合并膨胀

def test_duplicate_key_expansion_regression(tmp_path):
    """回归：左两行同键、右一行时只报 DUPLICATE_KEY（无膨胀，extra_rows=0）；
    交换左右后产生 JOIN_EXPANSION（extra_rows=1）。"""
    # 左两行同键 A、右一行 A：左侧视角无多出的行对，不算膨胀
    left = make_book(tmp_path / "l.xlsx", ["sku", "name"], [
        [("A", None), ("甲", None)],
        [("A", None), ("乙", None)],
    ])
    right = make_book(tmp_path / "r.xlsx", ["sku", "name"], [[("A", None), ("甲", None)]])
    report = keylens.audit(left, right, key="sku")
    assert codes_of(report) == {"DUPLICATE_KEY"}   # 只报重复键，不报膨胀
    assert report.summary["modes"]["default"]["extra_rows"] == 0
    # 交换左右：左一行 A、右两行同键 A → 合并发生膨胀
    left2 = make_book(tmp_path / "l2.xlsx", ["sku", "name"], [[("A", None), ("甲", None)]])
    right2 = make_book(tmp_path / "r2.xlsx", ["sku", "name"], [
        [("A", None), ("甲", None)],
        [("A", None), ("乙", None)],
    ])
    report2 = keylens.audit(left2, right2, key="sku")
    assert codes_of(report2) == {"DUPLICATE_KEY", "JOIN_EXPANSION"}
    assert report2.summary["modes"]["default"]["extra_rows"] == 1


# ---------------------------------------------------------------- 报告 API

def test_report_api_shapes(tmp_path, capsys):
    """.show() 中文输出、.to_dict() 字典、.to_json() JSON 字符串、.summary / .issues 结构。"""
    left = make_book(tmp_path / "l.xlsx", ["sku", "name"], [[(123, "00000"), ("甲", None)]])
    right = make_book(tmp_path / "r.xlsx", ["sku", "name"], [[(123, None), ("甲", None)]])
    report = keylens.audit(left, right, key="sku")
    assert isinstance(report.summary, dict)
    assert isinstance(report.issues, list)
    text = report.show()
    captured = capsys.readouterr().out
    combined = (text if isinstance(text, str) else "") + captured
    assert any("一" <= ch <= "鿿" for ch in combined)   # 中文输出
    as_dict = report.to_dict()
    assert isinstance(as_dict, dict) and "summary" in as_dict and "issues" in as_dict
    payload = report.to_json()
    assert isinstance(payload, str)
    parsed = json.loads(payload)
    assert parsed["summary"]["false_matches"] == report.summary["false_matches"]
