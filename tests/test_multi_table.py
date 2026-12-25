# -*- coding: utf-8 -*-
"""keylens 多表审计测试：Table / audit_baseline / audit_all_pairs / MultiTableReport。

样例一律用 openpyxl 现场生成到 pytest tmp_path；直接 import keylens，
不插 sys.path、不 skip；只断言契约结构，不断言具体中文措辞。
运行：python -m pytest tests/test_multi_table.py -q
"""

from __future__ import annotations

import datetime
import json
from pathlib import Path

import pytest
from openpyxl import Workbook

import keylens

SUMMARY_FIELDS = (
    "workflow", "status", "reference", "table_count", "comparison_count",
    "tables", "false_matches", "missed_matches", "risk_counts", "errors",
    "relations",
)
RELATION_FIELDS = (
    "left", "right", "status", "false_matches", "missed_matches",
    "expected_pairs", "excluded_rows", "errors", "risk_counts",
)
TABLE_FIELDS = ("path", "file", "sheet")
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


def codes_of(report):
    return {issue["code"] for issue in report.issues}


def coord_key(issue):
    """issue 的定位键：code + 左右坐标（单侧风险时另一侧为 None）。"""
    left = issue["left"]
    right = issue["right"]
    return (issue["code"],
            left["coordinate"] if isinstance(left, dict) else None,
            right["coordinate"] if isinstance(right, dict) else None)


def assert_report_shape(report):
    """MultiTableReport 公开属性与 summary 结构契约。"""
    assert isinstance(report, keylens.MultiTableReport)
    summary = report.summary
    for field in SUMMARY_FIELDS:
        assert field in summary
    assert summary["status"] in STATUSES
    assert report.status == summary["status"]
    assert isinstance(report.workflow, str) and report.workflow
    assert isinstance(report.relations, list)
    for rel in report.relations:
        assert isinstance(rel, keylens.TableComparison)
        for attr in ("left", "right", "report", "summary", "issues", "to_dict"):
            assert hasattr(rel, attr)
        assert isinstance(rel.summary, dict)
        assert isinstance(rel.issues, list)
        as_dict = rel.to_dict()
        assert isinstance(as_dict, dict)
        assert {"left", "right", "summary", "issues"} <= set(as_dict)
    for entry in summary["relations"]:
        assert isinstance(entry, dict)
        for field in RELATION_FIELDS:
            assert field in entry
    for label, table in summary["tables"].items():
        assert isinstance(label, str) and label
        for field in TABLE_FIELDS:
            assert field in table
    pairs = {(entry["left"], entry["right"]) for entry in summary["relations"]}
    for issue in report.issues:
        assert isinstance(issue, dict)
        assert "code" in issue and "modes" in issue
        assert "left" in issue and "right" in issue and "reason" in issue
        assert "comparison" in issue
        comparison = issue["comparison"]
        assert isinstance(comparison, dict)
        assert {"left", "right"} <= set(comparison)
        assert (comparison["left"], comparison["right"]) in pairs


# ---------------------------------------------------------------- baseline

def test_baseline_compares_each_candidate_against_reference(tmp_path):
    """baseline：reference 必须在映射内；每个非 reference 按输入顺序各比一次；
    值可混用路径与 Table 对象。"""
    orders = make_book(tmp_path / "orders.xlsx", [
        [("K1", None), ("一", None)],
        [("K2", None), ("二", None)],
    ])
    products = make_book(tmp_path / "products.xlsx", [
        [("K1", None), ("一", None)],
        [("K9", None), ("九", None)],
    ])
    shipments = make_book(tmp_path / "shipments.xlsx", [
        [("K2", None), ("二", None)],
        [("K8", None), ("八", None)],
    ])
    tables = {"orders": orders, "products": keylens.Table(products), "shipments": shipments}
    report = keylens.audit_baseline(tables, reference="orders", key="sku")
    assert_report_shape(report)
    assert report.workflow == "baseline"
    assert report.reference == "orders"
    summary = report.summary
    assert summary["table_count"] == 3
    assert summary["comparison_count"] == 2
    assert [(rel.left, rel.right) for rel in report.relations] == [
        ("orders", "products"), ("orders", "shipments")]
    entries = summary["relations"]
    assert [(e["left"], e["right"]) for e in entries] == [
        ("orders", "products"), ("orders", "shipments")]
    assert summary["tables"]["orders"]["file"] == "orders.xlsx"
    assert summary["tables"]["products"]["path"] == str(products)
    assert summary["tables"]["shipments"]["sheet"] == 0


# ---------------------------------------------------------------- all_pairs

def test_all_pairs_compares_every_i_before_j(tmp_path):
    """all_pairs：所有 i<j 按输入顺序；与各自 audit 逐对行坐标一致；reference 为 None。"""
    a = make_book(tmp_path / "a.xlsx", [
        [(123, "00000"), ("甲", None)],
        [(77, None), ("乙", None)],
    ])
    b = make_book(tmp_path / "b.xlsx", [
        [(123, None), ("甲", None)],
        [(77, None), ("乙", None)],
    ])
    c = make_book(tmp_path / "c.xlsx", [
        [(123, None), ("甲", None)],
        [(42, "00000"), ("丙", None)],
    ])
    report = keylens.audit_all_pairs({"a": a, "b": b, "c": c}, key="sku")
    assert_report_shape(report)
    assert report.workflow == "all_pairs"
    assert report.reference is None
    summary = report.summary
    assert summary["table_count"] == 3
    assert summary["comparison_count"] == 3
    assert [(rel.left, rel.right) for rel in report.relations] == [
        ("a", "b"), ("a", "c"), ("b", "c")]
    paths = {"a": a, "b": b, "c": c}
    for rel in report.relations:
        expected = keylens.audit(paths[rel.left], paths[rel.right], key="sku")
        got = {coord_key(i) for i in rel.issues}
        want = {coord_key(i) for i in expected.issues}
        assert got == want
    assert "FALSE_MATCH" in codes_of(report)  # a 与 b/c 的显示差异产生错配


# ---------------------------------------------------------------- 聚合

def test_aggregation_sums_across_relations(tmp_path):
    """聚合：顶层 false/missed/risk_counts 为各比较求和；状态取最严重。"""
    ref = make_book(tmp_path / "ref.xlsx", [
        [(123, "00000"), ("甲", None)],
        [(77, None), ("乙", None)],
    ])
    same = make_book(tmp_path / "same.xlsx", [
        [(123, "00000"), ("甲", None)],
        [(77, None), ("乙", None)],
    ])
    diff = make_book(tmp_path / "diff.xlsx", [
        [(123, None), ("甲", None)],
        [(77, None), ("乙", None)],
    ])
    report = keylens.audit_baseline({"ref": ref, "same": same, "diff": diff},
                                    reference="ref", key="sku")
    assert_report_shape(report)
    summary = report.summary
    entries = summary["relations"]
    assert summary["comparison_count"] == 2
    assert summary["false_matches"] == sum(e["false_matches"] for e in entries)
    assert summary["missed_matches"] == sum(e["missed_matches"] for e in entries)
    expected_risks = {}
    for e in entries:
        for code, count in e["risk_counts"].items():
            expected_risks[code] = expected_risks.get(code, 0) + count
    assert summary["risk_counts"] == expected_risks
    assert summary["false_matches"] >= 1  # diff 与 ref 的显示差异产生错配
    assert summary["status"] == "fail"


# ---------------------------------------------------------------- 状态

def test_status_fail_over_review_over_pass(tmp_path):
    """单关系与总状态：fail>review>pass。"""
    ref = make_book(tmp_path / "ref.xlsx", [
        [("123", None), ("甲", None)],
        [("42", None), ("乙", None)],
    ])
    passing = make_book(tmp_path / "pass.xlsx", [
        [("123", None), ("甲", None)],
        [("42", None), ("乙", None)],
    ])
    dates = make_book(tmp_path / "dates.xlsx", [
        [(datetime.date(2024, 1, 15), None), ("日期甲", None)],
        [(datetime.date(2024, 2, 20), None), ("日期乙", None)],
    ])
    zeros = make_book(tmp_path / "zeros.xlsx", [
        [(123, "00000"), ("甲", None)],
        [(42, "00000"), ("乙", None)],
    ])
    full = keylens.audit_baseline(
        {"ref": ref, "pass": passing, "dates": dates, "zeros": zeros},
        reference="ref", key="sku")
    assert_report_shape(full)
    statuses = [(entry["left"], entry["right"], entry["status"])
                for entry in full.summary["relations"]]
    assert [(rel.left, rel.right) for rel in full.relations] == [
        (left, right) for left, right, _ in statuses]  # 关系对象与 summary 条目同序
    assert statuses == [
        ("ref", "pass", "pass"),
        ("ref", "dates", "review"),
        ("ref", "zeros", "fail")]
    assert full.status == "fail"
    review_only = keylens.audit_baseline(
        {"ref": ref, "pass": passing, "dates": dates}, reference="ref", key="sku")
    assert review_only.status == "review"
    single = keylens.audit_baseline({"ref": ref, "pass": passing}, reference="ref", key="sku")
    assert single.status == "pass"


# ---------------------------------------------------------------- 结构与副本

def test_report_structure_and_issue_copies(tmp_path):
    """结构：relations 是 TableComparison 列表、summary["relations"] 是字典列表；
    issues 是各关系 issue 副本并附加 comparison。"""
    alpha = make_book(tmp_path / "alpha.xlsx", [
        [(123, "00000"), ("甲", None)],
        [(77, None), ("乙", None)],
    ])
    beta = make_book(tmp_path / "beta.xlsx", [
        [(123, None), ("甲", None)],
        [(77, None), ("乙", None)],
    ])
    gamma = make_book(tmp_path / "gamma.xlsx", [
        [(77, None), ("乙", None)],
        [(88, None), ("丙", None)],
    ])
    report = keylens.audit_all_pairs({"alpha": alpha, "beta": beta, "gamma": gamma}, key="sku")
    assert_report_shape(report)
    summary = report.summary
    assert set(summary["tables"]) == {"alpha", "beta", "gamma"}
    assert isinstance(summary["errors"], list)
    pairs = {(e["left"], e["right"]) for e in summary["relations"]}
    assert pairs == {("alpha", "beta"), ("alpha", "gamma"), ("beta", "gamma")}
    total = sum(len(rel.issues) for rel in report.relations)
    assert len(report.issues) == total  # 副本数量等于各关系之和
    as_dict = report.to_dict()
    assert {"summary", "issues", "relations"} <= set(as_dict)
    assert len(as_dict["relations"]) == 3
    for entry in as_dict["relations"]:
        assert {"left", "right", "summary", "issues"} <= set(entry)
    parsed = json.loads(report.to_json())
    assert {"summary", "issues", "relations"} <= set(parsed)


# ---------------------------------------------------------------- max_examples

def test_max_examples_zero_and_one(tmp_path):
    """max_examples=0 合法（统计保留、示例为空）；=1 也合法；JSON 正常。"""
    ref = make_book(tmp_path / "ref.xlsx", [
        [(123, "00000"), ("甲", None)],
    ])
    cand = make_book(tmp_path / "cand.xlsx", [
        [(123, None), ("甲", None)],
    ])
    tables = {"ref": ref, "cand": cand}
    default = keylens.audit_baseline(tables, reference="ref", key="sku")
    zero = keylens.audit_baseline(tables, reference="ref", key="sku", max_examples=0)
    one = keylens.audit_baseline(tables, reference="ref", key="sku", max_examples=1)
    assert default.summary["false_matches"] == 1
    assert zero.issues == []  # 0 表示不列示例
    assert zero.summary["false_matches"] == default.summary["false_matches"]  # 总数保留
    assert isinstance(one.issues, list)
    assert one.summary["false_matches"] == default.summary["false_matches"]
    json.loads(zero.to_json())
    json.loads(one.to_json())


# ---------------------------------------------------------------- show 与序列化

def test_show_and_serialization(tmp_path, capsys):
    """.show() 输出且返回文本；to_dict/to_json 结构；状态属性一致。"""
    ref = make_book(tmp_path / "ref.xlsx", [[("K1", None), ("一", None)]])
    cand = make_book(tmp_path / "cand.xlsx", [
        [("K1", None), ("一", None)],
        [("K2", None), ("二", None)],
    ])
    report = keylens.audit_baseline({"ref": ref, "cand": cand}, reference="ref", key="sku")
    text = report.show()
    captured = capsys.readouterr().out
    combined = (text if isinstance(text, str) else "") + captured
    assert len(combined) > 0
    assert isinstance(report.to_dict(), dict)
    parsed = json.loads(report.to_json())
    assert parsed["summary"]["workflow"] == "baseline"
    assert parsed["summary"]["reference"] == "ref"
    assert report.status == report.summary["status"]


# ---------------------------------------------------------------- 非法输入

def test_invalid_inputs(tmp_path):
    """非法输入 ValueError；缺文件 FileNotFoundError。"""
    good = make_book(tmp_path / "good.xlsx", [[("K1", None), ("一", None)]])
    other = make_book(tmp_path / "other.xlsx", [[("K1", None), ("一", None)]])
    with pytest.raises(ValueError):
        keylens.audit_baseline({"only": good}, reference="only", key="sku")  # 少于 2 表
    with pytest.raises(ValueError):
        keylens.audit_all_pairs({"only": good}, key="sku")
    with pytest.raises(ValueError):
        keylens.audit_baseline({"a": good, "b": other}, reference="missing", key="sku")
    with pytest.raises(ValueError):
        keylens.audit_baseline({"a": good, "b": other}, reference="", key="sku")
    with pytest.raises(ValueError):
        keylens.audit_baseline({"": good, "b": other}, reference="b", key="sku")  # 空标签
    with pytest.raises(ValueError):
        keylens.audit_baseline({"a": 123, "b": other}, reference="a", key="sku")  # 值类型非法
    with pytest.raises(ValueError):
        keylens.audit_baseline([good, other], reference="a", key="sku")  # 非 Mapping
    with pytest.raises(ValueError):
        keylens.audit_baseline({"a": good, "b": other}, reference="a", key=None)
    with pytest.raises(ValueError):
        keylens.audit_baseline({"a": good, "b": other}, reference="a", key="sku", max_examples=-1)
    with pytest.raises(ValueError):
        keylens.audit_all_pairs({"a": keylens.Table(good, sheet=99), "b": other}, key="sku")
    with pytest.raises(FileNotFoundError):
        keylens.audit_baseline({"a": tmp_path / "missing.xlsx", "b": other},
                               reference="a", key="sku")

