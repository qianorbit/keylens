# -*- coding: utf-8 -*-
"""KeyLens Excel 审计测试。

样例一律用 openpyxl 现场生成到 pytest tmp_path（生成样例不依赖 keylens 可导入）；
演示场景复用 examples/make_demo.py 的生成函数（同样只用 openpyxl）。
口径（固定夹具）：default 3对错1漏0，str 2对错1漏1，display 2对；
跨模式去重后只报 A2 错配、A3 漏配各一对。
运行：python -m pytest tests/ -q
"""

from __future__ import annotations

import datetime
import json
import sys
from pathlib import Path

import pytest
from openpyxl import Workbook

EXAMPLES_DIR = Path(__file__).resolve().parent.parent / "examples"
if str(EXAMPLES_DIR) not in sys.path:
    sys.path.insert(0, str(EXAMPLES_DIR))

import make_demo  # noqa: E402  仅使用其 openpyxl 生成函数
import keylens  # noqa: E402  被测库

SUMMARY_FIELDS = (
    "left_rows", "right_rows", "expected_pairs",
    "false_matches", "missed_matches", "excluded_rows", "modes",
)
MODE_FIELDS = (
    "matches", "false_matches", "missed_matches", "null_matches",
    "extra_rows", "duplicate_left", "duplicate_right",
)
SIDE_FIELDS = ("file", "sheet", "coordinate", "value", "display", "number_format", "imported")


def make_book(path, rows, sheet_name="明细", headers=("sku", "name")):
    """rows: [(sku, name, 数字格式或 None), ...]；现场生成真实 xlsx。"""
    path = Path(path)
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append(list(headers))
    for sku, name, fmt in rows:
        ws.append([sku, name])
        if fmt:
            ws.cell(row=ws.max_row, column=1).number_format = fmt
    wb.save(path)
    return path


def issue_codes(report):
    return {i["code"] for i in report.issues}


def fixture_pair(tmp_path):
    return make_demo.generate(tmp_path)


def test_fixture_default_mode(tmp_path):
    left, right = fixture_pair(tmp_path)
    report = keylens.audit(left, right, key="sku")
    summary = report.summary
    for field in SUMMARY_FIELDS:
        assert field in summary
    default = summary["modes"]["default"]
    assert default["matches"] == 3  # A2/A3/A4 全部匹配
    assert default["false_matches"] == 1
    assert default["missed_matches"] == 0
    assert summary["left_rows"] == 3
    assert summary["right_rows"] == 3


def test_fixture_str_mode(tmp_path):
    left, right = fixture_pair(tmp_path)
    report = keylens.audit(left, right, key="sku")
    str_modes = report.summary["modes"]["str"]
    assert str_modes["matches"] == 2  # A2+A4；"42" 与 "00042" 不匹配
    assert str_modes["false_matches"] == 1
    assert str_modes["missed_matches"] == 1
    assert str_modes["duplicate_left"] == 0
    assert str_modes["duplicate_right"] == 0


def test_fixture_cross_mode_dedup(tmp_path):
    """跨模式去重后只报 A2 错配、A3 漏配各一对；display 模式 2 对。"""
    left, right = fixture_pair(tmp_path)
    report = keylens.audit(left, right, key="sku")
    summary = report.summary
    assert summary["expected_pairs"] == 2
    assert summary["false_matches"] == 1
    assert summary["missed_matches"] == 1
    modes = summary["modes"]
    assert modes["display"]["matches"] == 2
    false_issues = [i for i in report.issues if i["code"] == "FALSE_MATCH"]
    missed_issues = [i for i in report.issues if i["code"] == "MISSED_MATCH"]
    assert len(false_issues) == 1, f"A2 错配应只有一对: {false_issues}"
    assert len(missed_issues) == 1, f"A3 漏配应只有一对: {missed_issues}"
    false_issue = false_issues[0]
    missed_issue = missed_issues[0]
    assert false_issue["left"]["coordinate"] == "A2" and false_issue["right"]["coordinate"] == "A2"
    assert missed_issue["left"]["coordinate"] == "A3" and missed_issue["right"]["coordinate"] == "A3"
    assert set(false_issue["modes"]) == {"default", "str"}
    assert set(missed_issue["modes"]) == {"str"}


def test_duplicate_keys_expansion(tmp_path):
    """两表相同（101一次、102两次、103一次）：6 对、额外 2；重复本身不算错漏。"""
    rows = [(101, "a", None), (102, "b", None), (103, "c", None), (102, "b", None)]
    left = make_book(tmp_path / "l.xlsx", rows)
    right = make_book(tmp_path / "r.xlsx", rows)
    report = keylens.audit(left, right, key="sku")
    default = report.summary["modes"]["default"]
    assert default["matches"] == 6  # 102 两侧各两次产生 4 个行对，加 101/103 共 6
    assert default["extra_rows"] == 2
    assert default["false_matches"] == 0  # 重复本身不算错配
    assert default["missed_matches"] == 0  # 重复本身不算漏配
    assert default["duplicate_left"] == 1
    assert default["duplicate_right"] == 1
    codes = issue_codes(report)
    assert "JOIN_EXPANSION" in codes
    assert "DUPLICATE_KEY" in codes


def test_null_keys(tmp_path):
    left = make_book(tmp_path / "l.xlsx", [("A", "甲", None), (None, "乙", None), ("C", "丙", None)])
    right = make_book(tmp_path / "r.xlsx", [("A", "甲", None), (None, "乙", None), ("C", "丙", None)])
    report = keylens.audit(left, right, key="sku")
    for mode in ("default", "str"):
        assert report.summary["modes"][mode]["null_matches"] >= 1
    assert "NULL_MATCH" in issue_codes(report)


def test_date_risk(tmp_path):
    """日期只检查风险与排除数，不假定匹配数。"""
    left = make_book(tmp_path / "l.xlsx", [(datetime.date(2024, 1, 15), "日期款", None)])
    right = make_book(tmp_path / "r.xlsx", [("2024-01-15", "日期款", None)])
    report = keylens.audit(left, right, key="sku")
    assert "DATE_RISK" in issue_codes(report)
    assert isinstance(report.summary["excluded_rows"], int)


def test_long_number_risk(tmp_path):
    """长数字只检查风险与排除数，不假定匹配数。"""
    rows = [("1234567890123456", "长号A", None), (1234567890123456, "长号B", None)]
    left = make_book(tmp_path / "l.xlsx", rows)
    right = make_book(tmp_path / "r.xlsx", rows)
    report = keylens.audit(left, right, key="sku")
    assert "PRECISION_RISK" in issue_codes(report)
    assert isinstance(report.summary["excluded_rows"], int)


def test_sheet_names(tmp_path):
    def two_sheet_book(path):
        path = Path(path)
        wb = Workbook()
        ws1 = wb.active
        ws1.title = "明细"
        ws1.append(["sku", "name"])
        ws1.append(["A", "甲"])
        ws1.append(["B", "乙"])
        ws2 = wb.create_sheet("汇总")
        ws2.append(["sku", "name"])
        ws2.append(["C", "丙"])
        wb.save(path)
        return path

    left = two_sheet_book(tmp_path / "l.xlsx")
    right = two_sheet_book(tmp_path / "r.xlsx")
    report = keylens.audit(left, right, key="sku", left_sheet="明细", right_sheet="明细")
    assert report.summary["modes"]["default"]["matches"] == 2  # A、B
    report = keylens.audit(left, right, key="sku", left_sheet="汇总", right_sheet="汇总")
    assert report.summary["modes"]["default"]["matches"] == 1  # C
    keylens.audit(left, right, key="sku", left_sheet=0, right_sheet="汇总")  # 索引与名称混用应能运行
    with pytest.raises(ValueError):
        keylens.audit(left, right, key="sku", left_sheet="不存在的表", right_sheet="汇总")
    with pytest.raises(ValueError):
        keylens.audit(left, right, key="sku", left_sheet=99, right_sheet=0)


def test_invalid_inputs(tmp_path):
    left, right = fixture_pair(tmp_path)
    with pytest.raises(FileNotFoundError):
        keylens.audit(tmp_path / "missing.xlsx", right, key="sku")
    with pytest.raises(FileNotFoundError):
        keylens.audit(left, tmp_path / "missing.xlsx", key="sku")
    with pytest.raises(ValueError):
        keylens.audit(left, right, key=None)
    with pytest.raises(ValueError):
        keylens.audit(left, right, key=123)
    with pytest.raises(ValueError):
        keylens.audit(left, right, key="")
    with pytest.raises(ValueError):
        keylens.audit(left, right, key="sku", max_examples=-1)
    bad = tmp_path / "bad.xlsx"
    bad.write_bytes(b"this is not an xlsx file")
    with pytest.raises(ValueError):
        keylens.audit(bad, right, key="sku")
    report = keylens.audit(left, right, key="sku", max_examples=0)  # max_examples=0 合法
    assert isinstance(report.issues, list)


def test_chinese_no_zero_soft_match(tmp_path):
    """中英文混合无自动去 0 软匹配；相同中文键应匹配。"""
    left = make_book(tmp_path / "l.xlsx", [("编号-001", "产品甲", None), ("SKU-7", "产品乙", None)])
    right = make_book(tmp_path / "r.xlsx", [("编号-001", "产品甲", None), ("SKU-7", "产品乙", None)])
    report = keylens.audit(left, right, key="sku")
    assert report.summary["modes"]["default"]["matches"] == 2
    left2 = make_book(tmp_path / "l2.xlsx", [("编号-001", "甲", None)])
    right2 = make_book(tmp_path / "r2.xlsx", [("编号-1", "甲", None)])
    report2 = keylens.audit(left2, right2, key="sku")
    assert report2.summary["modes"]["default"]["matches"] == 0  # 无自动去 0 软匹配


def test_max_examples_per_category(tmp_path):
    """上限按类限量而非按总数：四个左侧数字+00000 vs 对侧四个普通数字。"""
    left = make_book(tmp_path / "l.xlsx", [
        (1, "a", "00000"), (2, "b", "00000"), (3, "c", "00000"), (4, "d", "00000"),
    ])
    right = make_book(tmp_path / "r.xlsx", [
        (1, "a", None), (2, "b", None), (3, "c", None), (4, "d", None),
    ])
    capped = keylens.audit(left, right, key="sku", max_examples=2)
    n_capped = sum(1 for i in capped.issues if i["code"] == "FALSE_MATCH")
    assert n_capped == 2  # 按类限量 2：恰列 2 条
    full = keylens.audit(left, right, key="sku")
    n_full = sum(1 for i in full.issues if i["code"] == "FALSE_MATCH")
    assert n_full == 4  # 默认上限 20 时四个显示差异全部列出
    assert capped.summary["false_matches"] == full.summary["false_matches"] == 4  # issues 含额外 LEADING_ZERO 风险，勿用总长度
    assert isinstance(full.to_dict(), dict)
    assert isinstance(json.loads(full.to_json()), dict)


def test_show_prints_chinese(tmp_path, capsys):
    left, right = fixture_pair(tmp_path)
    report = keylens.audit(left, right, key="sku")
    report.show()  # 展示断言用 capsys 捕获 stdout，不依赖 show 的返回值
    captured = capsys.readouterr().out
    assert any("\u4e00" <= ch <= "\u9fff" for ch in captured)


def test_report_api_shape(tmp_path):
    left, right = fixture_pair(tmp_path)
    report = keylens.audit(left, right, key="sku")
    summary = report.summary
    for field in SUMMARY_FIELDS:
        assert field in summary
    for mode in ("default", "str"):
        m = summary["modes"][mode]
        for field in MODE_FIELDS:
            assert isinstance(m[field], int)
    assert isinstance(report.issues, list)
    for issue in report.issues:
        assert isinstance(issue, dict)
        assert "code" in issue and "modes" in issue and "left" in issue and "right" in issue
        assert isinstance(issue["modes"], list)
        if issue["code"] in ("FALSE_MATCH", "MISSED_MATCH"):
            for side in ("left", "right"):
                for field in SIDE_FIELDS:
                    assert field in issue[side]
    assert isinstance(report.to_dict(), dict)
    assert isinstance(report.to_json(), str)


@pytest.mark.parametrize("fmt,hidden", [
    (";;;", True), ('0;0;0;"ID-"@', True), ('"ID-"@', True),
    ('0;0;0;@', False), ('"unit;price"0', False), ('00000', False),
    (r'0\;0\;0', False),
])
def test_text_format_is_not_assumed_to_show_the_stored_id(tmp_path, fmt, hidden):
    a = make_book(tmp_path / "a.xlsx", [("abc", "a", fmt)])
    b = make_book(tmp_path / "b.xlsx", [("abc", "b", None)])
    report = keylens.audit(a, b, key="sku")
    assert report.summary["expected_pairs"] == (0 if hidden else 1)
    assert report.summary["excluded_rows"] == int(hidden)
    assert ("UNSUPPORTED_FORMAT" in issue_codes(report)) == hidden


def test_one_formatted_corner_does_not_expand_sparse_sheet(tmp_path, monkeypatch):
    from openpyxl import load_workbook
    from openpyxl.worksheet.worksheet import Worksheet

    a = make_book(tmp_path / "sparse.xlsx", [("A", "a", None)])
    b = make_book(tmp_path / "b.xlsx", [("A", "b", None)])
    wb = load_workbook(a)
    wb.active["XFD1048576"].number_format = "0000"
    wb.save(a)
    wb.close()
    original = Worksheet.iter_rows

    def refuse_huge_rectangle(self, *args, **kwargs):
        if self.max_row > 100_000 and not kwargs.get("max_row"):
            pytest.fail("attempt to materialize a sparse formatted rectangle")
        return original(self, *args, **kwargs)

    monkeypatch.setattr(Worksheet, "iter_rows", refuse_huge_rectangle)
    report = keylens.audit(a, b, key="sku")
    assert report.summary["expected_pairs"] == report.summary["modes"]["default"]["matches"] == 1
    checked = keylens.verify_merge({"input": a}, b, key="sku")
    assert checked.summary["status"] == "pass"


def test_numeric_excel_header_preserves_actual_dataframe_key_column(tmp_path):
    a = make_book(tmp_path / "left.xlsx", [("x", "one", None)], headers=(101, "v"))
    b = make_book(tmp_path / "right.xlsx", [("x", "two", None)], headers=(101, "v"))
    report = keylens.audit(a, b, key="101")
    assert not report.summary["errors"]
    assert {report.summary["modes"][m]["matches"] for m in ("default", "str")} == {1}
