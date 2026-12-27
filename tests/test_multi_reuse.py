"""Per-workflow preparation reuse, pair parity and cache lifetime."""
import json
from itertools import combinations
from unittest.mock import patch

import pytest
from openpyxl import Workbook

import keylens
from keylens import _multi


def _book(path, rows, second_rows=()):
    wb = Workbook()
    for sheet, records in ((wb.active, rows), (wb.create_sheet("Second"), second_rows)):
        sheet.append(["sku", "region", "memo"])
        for sku, fmt, region in records:
            sheet.append([sku, region, "row"])
            sheet.cell(sheet.max_row, 1).number_format = fmt
    wb.active.title = "First"
    wb.save(path)
    wb.close()
    return path


def _legacy(tables, pairs, key, cap, workflow, reference=None):
    """Reference computation: invoke independent public single-pair audits."""
    comparisons = []
    for a, b in pairs:
        left, right = tables[a], tables[b]
        report = keylens.audit(left.path, right.path, key=key,
                               left_sheet=left.sheet, right_sheet=right.sheet,
                               max_examples=cap)
        comparisons.append(keylens.TableComparison(a, b, report))
    return keylens.MultiTableReport(workflow, tables, comparisons,
                                   reference=reference, max_examples=cap)


@pytest.fixture
def tables(tmp_path):
    a = _book(tmp_path / "a.xlsx", [(42, "00000", "X"), (42, "00000", "X"),
                                    (None, "General", "Y"), ("NA", "General", "Q")],
              [("0042", "General", "X"), (None, "General", None)])
    b = _book(tmp_path / "b.xlsx", [("00042", "General", "X"), (42, "General", "Y"),
                                    (None, "General", "Y"), ("NA", "General", "Q")])
    c = _book(tmp_path / "c.xlsx", [("OTHER", "General", "Y"), (42, "General", "X")])
    # Three files, four distinct sheet selections, five logical labels. Equal
    # text/path-like input and sheet selection reuse one prepared workbook.
    return {"a": keylens.Table(a), "b": keylens.Table(b),
            "a_alias": keylens.Table(str(a)), "a_second": keylens.Table(a, "Second"),
            "c": keylens.Table(c)}


@pytest.mark.parametrize("cap", [0, 3])
@pytest.mark.parametrize("key", ["sku", ("sku", "region")])
def test_all_pairs_matches_exact_separate_audits(tables, key, cap):
    expected = _legacy(tables, list(combinations(tables, 2)), key, cap, "all_pairs")
    original = _multi.prepare_input
    with patch.object(_multi, "prepare_input", wraps=original) as prep:
        actual = keylens.audit_all_pairs(tables, key=key, max_examples=cap)
    assert prep.call_count == 4
    assert actual.to_json() == expected.to_json()
    assert len(actual.relations) == 10


def test_baseline_reference_can_be_a_later_label_and_reads_once(tables):
    reference = "a_alias"
    pairs = [(reference, label) for label in tables if label != reference]
    expected = _legacy(tables, pairs, "sku", 2, "baseline", reference=reference)
    with patch.object(_multi, "prepare_input", wraps=_multi.prepare_input) as prep:
        actual = keylens.audit_baseline(tables, reference=reference, key="sku", max_examples=2)
    assert prep.call_count == 4
    assert actual.to_json() == expected.to_json()
    assert [(r.left, r.right) for r in actual.relations] == pairs


def test_a_later_invocation_reads_changed_workbook(tmp_path):
    left = _book(tmp_path / "a.xlsx", [(42, "00000", "X")])
    right = _book(tmp_path / "b.xlsx", [(42, "General", "X")])
    tables = {"a": left, "b": right}
    first = keylens.audit_all_pairs(tables, key="sku")
    assert first.status == "fail"
    _book(right, [(42, "00000", "X")])
    with patch.object(_multi, "prepare_input", wraps=_multi.prepare_input) as prep:
        second = keylens.audit_all_pairs(tables, key="sku")
    assert prep.call_count == 2
    assert second.summary["false_matches"] == second.summary["missed_matches"] == 0
    assert second.status == "review"  # leading-zero import evidence is still present


def test_mutation_in_one_relation_never_changes_other_relation(tables):
    report = keylens.audit_all_pairs(tables, key="sku", max_examples=3)
    first, second = report.relations[:2]
    assert first.issues
    baseline = json.dumps(second.to_dict(), ensure_ascii=False)
    for issue in first.issues:
        if issue["left"]:
            issue["left"]["imported"]["default"] = "changed"
            issue["left"]["components"][0]["value"] = "changed"
    assert json.dumps(second.to_dict(), ensure_ascii=False) == baseline


def test_lazy_structural_failure_not_hidden_by_valid_sheet_cache(tmp_path):
    good = _book(tmp_path / "good.xlsx", [(42, "General", "X")], [(42, "General", "X")])
    other = _book(tmp_path / "other.xlsx", [(42, "General", "X")])
    tables = {"valid": keylens.Table(good, 1), "other": other,
              "invalid": keylens.Table(good, True), "missing": tmp_path / "missing.xlsx"}
    with patch.object(_multi, "prepare_input", wraps=_multi.prepare_input) as prep:
        with pytest.raises(ValueError, match="sheet must be"):
            keylens.audit_all_pairs(tables, key="sku")
    # Earlier valid pair is still handled, then invalid bool selector aborts.
    assert prep.call_count == 3
    assert prep.call_args_list[-1].args[1] is True


def test_zero_examples_does_not_build_unused_side_evidence(tables):
    from keylens import _report
    with patch.object(_report, "_side", wraps=_report._side) as side:
        result = keylens.audit_all_pairs(tables, key="sku", max_examples=0)
    assert side.call_count == 0
    assert result.issues == []
    assert result.summary["false_matches"] > 0
    assert result.summary["risk_counts"]
