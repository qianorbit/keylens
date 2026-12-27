# -*- coding: utf-8 -*-
"""keylens 合并校验测试：verify_merge / MergeReport。

样例一律用 openpyxl 现场生成到 pytest tmp_path；直接 import keylens，
不插 sys.path、不 skip；只断言契约结构，不断言具体中文措辞。
运行：python -m pytest tests/test_merge_verify.py -q
"""

from __future__ import annotations

import datetime
import json
from pathlib import Path

import pytest
from openpyxl import Workbook

import keylens

SUMMARY_FIELDS = (
    "workflow", "status", "join", "key", "result_key", "source_count",
    "sources", "result", "expected_rows", "actual_rows", "matched_rows",
    "key_missing_rows", "key_extra_rows", "missing_rows", "extra_rows",
    "value_changes", "key_mismatch_groups", "excluded_source_rows",
    "excluded_result_rows", "columns", "risk_counts", "errors",
)
SIDES = ("path", "file", "sheet", "rows")
ISSUE_FIELDS = ("code", "reason", "key", "count", "sources", "result",
                "expected_values", "actual_values")
EVIDENCE_FIELDS = ("file", "sheet", "coordinate", "row", "value", "data_type",
                   "number_format", "display", "kind", "risk", "values")
MERGE_CODES = {"MERGE_MISSING_ROW", "MERGE_EXTRA_ROW", "MERGE_VALUE_MISMATCH"}
RISK_CODES = {"PRECISION_RISK", "DATE_RISK", "FORMULA", "EXCEL_ERROR",
              "UNSUPPORTED_FORMAT", "MERGED_CELL"}
STATUSES = {"pass", "review", "fail"}


def make_book(path, rows, header=("sku", "name"), sheet_name="明细"):
    """按行列表现场生成 xlsx：rows 每行是 [(值, 数字格式或 None), ...]，按列序写入。"""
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


def assert_merge_shape(report):
    """MergeReport 公开属性与 summary/issues 结构契约。"""
    assert isinstance(report, keylens.MergeReport)
    summary = report.summary
    for field in SUMMARY_FIELDS:
        assert field in summary
    assert summary["workflow"] == "merge_result"
    assert summary["status"] in STATUSES
    assert report.status == summary["status"]
    assert summary["errors"] == {}
    assert isinstance(summary["risk_counts"], dict)
    for label, side in summary["sources"].items():
        assert isinstance(label, str) and label
        for field in SIDES:
            assert field in side
    result = summary["result"]
    for field in SIDES:
        assert field in result
    for issue in report.issues:
        assert isinstance(issue, dict)
        for field in ISSUE_FIELDS:
            assert field in issue
        assert issue["code"] in MERGE_CODES | RISK_CODES  # 确定问题与风险 issue 统一结构
        assert isinstance(issue["count"], int) and issue["count"] >= 1
        assert isinstance(issue["sources"], dict)
        for evidence in issue["sources"].values():
            for field in EVIDENCE_FIELDS:
                assert field in evidence
            assert evidence["risk"] is None or evidence["risk"] in RISK_CODES
            assert isinstance(evidence["values"], dict)
        if issue["result"] is not None:
            for field in EVIDENCE_FIELDS:
                assert field in issue["result"]


# ---------------------------------------------------------------- 基本乘积

def test_two_sources_duplicate_keys_2x2(tmp_path):
    """正确 2 源重复键：2×2=4 行全部匹配 → pass。"""
    left = make_book(tmp_path / "left.xlsx", [
        [("A", None), ("甲", None)],
        [("A", None), ("乙", None)],
    ])
    right = make_book(tmp_path / "right.xlsx", [
        [("A", None), ("甲", None)],
        [("A", None), ("乙", None)],
    ])
    result = make_book(tmp_path / "result.xlsx", [
        [("A", None), ("甲", None)],
        [("A", None), ("乙", None)],
        [("A", None), ("甲", None)],
        [("A", None), ("乙", None)],
    ])
    report = keylens.verify_merge({"left": left, "right": right}, result, key="sku")
    assert_merge_shape(report)
    summary = report.summary
    assert summary["join"] == "inner"
    assert summary["key"] == "sku"
    assert summary["result_key"] in (None, "sku")
    assert summary["source_count"] == 2
    assert set(summary["sources"]) == {"left", "right"}
    assert summary["sources"]["left"]["file"] == "left.xlsx"
    assert summary["sources"]["left"]["rows"] == 2
    assert summary["result"]["rows"] == 4
    assert summary["expected_rows"] == 4
    assert summary["actual_rows"] == 4
    assert summary["matched_rows"] == 4
    assert summary["missing_rows"] == 0
    assert summary["extra_rows"] == 0
    assert summary["key_missing_rows"] == 0
    assert summary["key_extra_rows"] == 0
    assert summary["value_changes"] == 0
    assert summary["key_mismatch_groups"] == 0
    assert summary["status"] == "pass"
    assert report.issues == []


def test_three_sources_product(tmp_path):
    """3 源重复键乘积：1×2×3=6 行 → pass；sources/result 混用路径与 Table。"""
    s1 = make_book(tmp_path / "s1.xlsx", [[("A", None), ("一", None)]])
    s2 = make_book(tmp_path / "s2.xlsx", [
        [("A", None), ("二", None)],
        [("A", None), ("三", None)],
    ])
    s3 = make_book(tmp_path / "s3.xlsx", [
        [("A", None), ("四", None)],
        [("A", None), ("五", None)],
        [("A", None), ("六", None)],
    ])
    result = make_book(tmp_path / "r.xlsx", [
        [("A", None), ("行%d" % i, None)] for i in range(1, 7)
    ])
    report = keylens.verify_merge(
        {"s1": s1, "s2": keylens.Table(s2), "s3": s3},
        keylens.Table(result), key="sku")
    assert_merge_shape(report)
    summary = report.summary
    assert summary["source_count"] == 3
    assert summary["expected_rows"] == 6
    assert summary["actual_rows"] == 6
    assert summary["matched_rows"] == 6
    assert summary["missing_rows"] == 0
    assert summary["extra_rows"] == 0
    assert summary["status"] == "pass"


# ---------------------------------------------------------------- 缺行与多行

def test_missing_and_extra_rows(tmp_path):
    """缺行/多行：B 缺失、C 多余 → fail；issue 键与证据结构。"""
    source = make_book(tmp_path / "s.xlsx", [
        [("A", None), ("甲", None)],
        [("B", None), ("乙", None)],
    ])
    result = make_book(tmp_path / "r.xlsx", [
        [("A", None), ("甲", None)],
        [("C", None), ("丙", None)],
    ])
    report = keylens.verify_merge({"s": source}, result, key="sku")
    assert_merge_shape(report)
    summary = report.summary
    assert summary["expected_rows"] == 2
    assert summary["actual_rows"] == 2
    assert summary["matched_rows"] == 1
    assert summary["missing_rows"] == 1
    assert summary["extra_rows"] == 1
    assert summary["key_missing_rows"] == 1
    assert summary["key_extra_rows"] == 1
    assert summary["status"] == "fail"
    by_key = {issue["key"]: issue for issue in report.issues}
    missing = by_key.get("B")
    assert missing is not None and missing["code"] == "MERGE_MISSING_ROW"
    assert missing["count"] == 1
    assert "s" in missing["sources"]
    assert missing["result"] is None
    extra = by_key.get("C")
    assert extra is not None and extra["code"] == "MERGE_EXTRA_ROW"
    assert extra["count"] == 1
    assert extra["sources"] == {}
    assert extra["result"] is not None
    assert extra["result"]["display"] == "C"
    assert extra["result"]["file"] == "r.xlsx"


# ---------------------------------------------------------------- 显示键匹配

def test_leading_zero_display_mismatch(tmp_path):
    """前导零：源显示 00123（00000 掩码），结果显示 123 → 0 匹配，123 多余。"""
    source = make_book(tmp_path / "s.xlsx", [[(123, "00000"), ("甲", None)]])
    result = make_book(tmp_path / "r.xlsx", [[(123, None), ("甲", None)]])
    report = keylens.verify_merge({"s": source}, result, key="sku")
    assert_merge_shape(report)
    summary = report.summary
    assert summary["matched_rows"] == 0
    assert summary["missing_rows"] == 1
    assert summary["extra_rows"] == 1
    assert summary["key_missing_rows"] == 1
    assert summary["key_extra_rows"] == 1
    assert summary["status"] == "fail"
    keys = {issue["key"] for issue in report.issues}
    assert "00123" in keys and "123" in keys


def test_zero_mask_matches_text(tmp_path):
    """00042（00000 掩码数值）与文本 00042 显示相同 → 正确 1 行 → pass。"""
    source = make_book(tmp_path / "s.xlsx", [[(42, "00000"), ("甲", None)]])
    result = make_book(tmp_path / "r.xlsx", [[("00042", None), ("甲", None)]])
    report = keylens.verify_merge({"s": source}, result, key="sku")
    assert_merge_shape(report)
    summary = report.summary
    assert summary["expected_rows"] == 1
    assert summary["actual_rows"] == 1
    assert summary["matched_rows"] == 1
    assert summary["missing_rows"] == 0
    assert summary["extra_rows"] == 0
    assert summary["status"] == "pass"


# ---------------------------------------------------------------- 空白键

def test_blank_result_rows_are_extra(tmp_path):
    """空白结果行算多余；源空白键不贡献期望。"""
    source = make_book(tmp_path / "s.xlsx", [
        [("A", None), ("甲", None)],
        [("B", None), ("乙", None)],
        [(None, None), ("空键行", None)],
    ])
    result = make_book(tmp_path / "r.xlsx", [
        [("A", None), ("甲", None)],
        [("B", None), ("乙", None)],
        [(None, None), ("空键行", None)],
    ])
    report = keylens.verify_merge({"s": source}, result, key="sku")
    assert_merge_shape(report)
    summary = report.summary
    assert summary["expected_rows"] == 2  # 源空白键不贡献期望
    assert summary["extra_rows"] == 1     # 结果空白行算多余
    assert summary["missing_rows"] == 0
    assert summary["status"] == "fail"
    blanks = [i for i in report.issues
              if i["code"] == "MERGE_EXTRA_ROW" and i["key"] is None]
    assert blanks


# ---------------------------------------------------------------- 未知键

def test_unknown_keys_excluded_with_risks(tmp_path):
    """日期/长数字/公式/复杂格式等未知键：不判确定，计 excluded 并报风险 → review。"""
    rows = [
        [("A", None), ("文本键", None)],
        [(datetime.date(2024, 1, 15), None), ("日期键", None)],
        [(1234567890123456, None), ("长数字", None)],
        [("=UPPER(" + chr(34) + "key-f" + chr(34) + ")", None), ("公式键", None)],
        [(123, "#,##0.00"), ("复杂格式", None)],
    ]
    source = make_book(tmp_path / "s.xlsx", rows)
    result = make_book(tmp_path / "r.xlsx", rows)
    report = keylens.verify_merge({"s": source}, result, key="sku")
    assert_merge_shape(report)
    summary = report.summary
    assert summary["status"] == "review"
    assert summary["excluded_source_rows"] >= 2
    assert summary["excluded_result_rows"] >= 2
    for code in ("DATE_RISK", "PRECISION_RISK", "FORMULA", "UNSUPPORTED_FORMAT"):
        assert code in summary["risk_counts"]
    issue_codes = {issue["code"] for issue in report.issues}
    assert {"DATE_RISK", "PRECISION_RISK"} <= issue_codes  # 风险码也作为风险 issue 出现
    assert not (issue_codes & MERGE_CODES)  # 未知键不产生确定问题


# ---------------------------------------------------------------- columns 投影

def test_columns_projection_pass_and_value_mismatch(tmp_path):
    """columns：正确投影 → pass；错值 → MERGE_VALUE_MISMATCH 与 missing/extra。"""
    source = make_book(tmp_path / "s.xlsx", [
        [("A", None), ("x1", None)],
        [("B", None), ("x2", None)],
    ])
    good = make_book(tmp_path / "good.xlsx", [
        [("A", None), ("x1", None)],
        [("B", None), ("x2", None)],
    ])
    report = keylens.verify_merge({"s": source}, good, key="sku",
                                  columns={"value": ("s", "name")})
    assert_merge_shape(report)
    summary = report.summary
    assert summary["status"] == "pass"
    assert summary["value_changes"] == 0
    assert summary["missing_rows"] == 0
    assert summary["extra_rows"] == 0
    columns = summary["columns"]
    assert "value" in columns
    assert list(columns["value"]) == ["s", "name"]
    bad = make_book(tmp_path / "bad.xlsx", [
        [("A", None), ("WRONG", None)],
        [("B", None), ("x2", None)],
    ])
    report2 = keylens.verify_merge({"s": source}, bad, key="sku",
                                   columns={"value": ("s", "name")})
    assert_merge_shape(report2)
    summary2 = report2.summary
    assert summary2["status"] == "fail"
    assert summary2["value_changes"] == 1
    assert summary2["missing_rows"] == 1
    assert summary2["extra_rows"] == 1
    assert summary2["key_missing_rows"] == 0
    assert summary2["key_extra_rows"] == 0
    mismatches = [i for i in report2.issues if i["code"] == "MERGE_VALUE_MISMATCH"]
    assert mismatches
    issue = mismatches[0]
    assert issue["key"] == "A"
    assert issue["expected_values"]["value"] == "x1"
    assert issue["actual_values"]["value"] == "WRONG"


# ---------------------------------------------------------------- result_key

def test_result_key_rename(tmp_path):
    """result_key：结果键列改名后仍按 key 校验。"""
    source = make_book(tmp_path / "s.xlsx", [[("A", None), ("甲", None)]])
    result = make_book(tmp_path / "r.xlsx", [[("A", None), ("甲", None)]],
                       header=("code", "name"))
    report = keylens.verify_merge({"s": source}, result, key="sku", result_key="code")
    assert_merge_shape(report)
    summary = report.summary
    assert summary["key"] == "sku"
    assert summary["result_key"] == "code"
    assert summary["expected_rows"] == 1
    assert summary["matched_rows"] == 1
    assert summary["status"] == "pass"


# ---------------------------------------------------------------- 非法输入

def test_invalid_merge_inputs(tmp_path):
    """非法输入 ValueError；缺文件 FileNotFoundError。"""
    source = make_book(tmp_path / "s.xlsx", [[("A", None), ("甲", None)]])
    result = make_book(tmp_path / "r.xlsx", [[("A", None), ("甲", None)]])
    with pytest.raises(ValueError):
        keylens.verify_merge({}, result, key="sku")  # 无源表
    with pytest.raises(ValueError):
        keylens.verify_merge({"": source}, result, key="sku")  # 空标签
    with pytest.raises(ValueError):
        keylens.verify_merge({"s": 123}, result, key="sku")  # 值类型非法
    with pytest.raises(ValueError):
        keylens.verify_merge({"s": source}, result, key=None)
    with pytest.raises(ValueError):
        keylens.verify_merge({"s": source}, result, key="")
    with pytest.raises(ValueError):
        keylens.verify_merge({"s": source}, result, key="sku", max_examples=-1)
    with pytest.raises(ValueError):
        keylens.verify_merge({"s": source}, result, key="sku", join="outer")
    with pytest.raises(ValueError):
        keylens.verify_merge({"s": source}, result, key="sku", join="left")
    with pytest.raises(ValueError):
        keylens.verify_merge({"s": source}, result, key="sku",
                             columns={"v": ("nosuch", "name")})  # 源标签不存在
    with pytest.raises(ValueError):
        keylens.verify_merge({"s": source}, result, key="sku",
                             columns={"v": ("s", "nope")})  # 源列不存在
    with pytest.raises(ValueError):
        keylens.verify_merge({"s": source}, result, key="sku", columns=["s"])  # 非字典
    no_key = make_book(tmp_path / "nokey.xlsx", [[("X", None)]], header=("product",))
    with pytest.raises(ValueError):
        keylens.verify_merge({"s": no_key}, result, key="sku")  # 源缺键列
    dup = make_book(tmp_path / "dup.xlsx", [[("A", None), ("A", None)]],
                    header=("sku", "sku"))
    with pytest.raises(ValueError):
        keylens.verify_merge({"s": dup}, result, key="sku")  # 重复表头
    with pytest.raises(FileNotFoundError):
        keylens.verify_merge({"s": tmp_path / "missing.xlsx"}, result, key="sku")
    with pytest.raises(FileNotFoundError):
        keylens.verify_merge({"s": source}, tmp_path / "missing.xlsx", key="sku")


# ---------------------------------------------------------------- 限量与序列化

def test_max_examples_zero_and_serialization(tmp_path, capsys):
    """max_examples=0：示例为空但总数保留；=1 每类限量；JSON/show/输入字节不变。"""
    source = make_book(tmp_path / "s.xlsx", [
        [("A", None), ("甲", None)],
        [("B", None), ("乙", None)],
    ])
    result = make_book(tmp_path / "r.xlsx", [
        [("A", None), ("甲", None)],
        [("C", None), ("丙", None)],
    ])
    source_before, result_before = source.read_bytes(), result.read_bytes()
    default = keylens.verify_merge({"s": source}, result, key="sku")
    zero = keylens.verify_merge({"s": source}, result, key="sku", max_examples=0)
    one = keylens.verify_merge({"s": source}, result, key="sku", max_examples=1)
    assert_merge_shape(zero)
    assert default.summary["status"] == "fail"
    assert zero.issues == []  # 0 → 空 issues
    for field in ("expected_rows", "actual_rows", "missing_rows", "extra_rows"):
        assert zero.summary[field] == default.summary[field]  # 总数保留
    per_code = {}
    for issue in one.issues:
        per_code[issue["code"]] = per_code.get(issue["code"], 0) + 1
        assert per_code[issue["code"]] <= 1  # 每类最多 1 条
    text = one.show()
    captured = capsys.readouterr().out
    assert len((text if isinstance(text, str) else "") + captured) > 0
    parsed = json.loads(one.to_json())
    assert {"summary", "issues"} <= set(parsed)
    assert isinstance(one.to_dict(), dict)
    assert source.read_bytes() == source_before  # 输入字节不变
    assert result.read_bytes() == result_before



@pytest.mark.parametrize("limit", [0, 2])
def test_factored_projection_counts_and_bounded_evidence(tmp_path, limit):
    # 10,648 distinct projected signatures, only two actual rows. Count the
    # virtual product arithmetically; at most 'limit' examples per issue type.
    tables = {}
    for label in ("x", "y", "z"):
        tables[label] = make_book(tmp_path / f"{label}.xlsx", [
            [("A", None), (f"{label}{i:02d}", None)] for i in range(22)
        ] + [[("A", None), (f"{label}00", None)]])
    actual = make_book(tmp_path / "result.xlsx", [
        [("A", None), ("x00", None), ("y00", None), ("z00", None)],
        [("A", None), ("wrong", None), ("y00", None), ("z00", None)],
    ], header=("sku", "x", "y", "z"))
    report = keylens.verify_merge(tables, actual, key="sku", max_examples=limit,
                                  columns={k: (k, "name") for k in tables})
    s = report.summary
    assert (s["expected_rows"], s["matched_rows"], s["missing_rows"],
            s["extra_rows"], s["value_changes"]) == (23**3, 1, 23**3-1, 1, 1)
    if not limit:
        assert not report.issues
    else:
        changes = [i for i in report.issues if i["code"] == "MERGE_VALUE_MISMATCH"]
        missing = [i for i in report.issues if i["code"] == "MERGE_MISSING_ROW"]
        assert len(changes) == 1 and len(missing) == limit
        assert changes[0]["count"] == 1
        assert sum(i["count"] for i in missing) > 1
        assert changes[0]["sources"]["x"]["row"] == 2
