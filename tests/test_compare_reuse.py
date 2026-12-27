"""The comparison shortcut is exact group-partition equivalence, never a sample."""
from unittest.mock import patch

from keylens import _compare, _native


def cell(text):
    return {"kind": "text", "digits": text, "width": 0}


def test_equal_complete_partitions_reuse_native_result():
    values = [cell("A"), cell("B"), cell("A"), cell("B")]
    modes = {"default": [1, 2, 1, 2], "str": [1, 2, 1, 2]}
    with patch.object(_native, "stats", wraps=_native.stats) as stats, \
         patch.object(_native, "diff", wraps=_native.diff) as diff:
        summary, pairs, profiles = _compare.compare(values, 2, modes, 20)
    assert stats.call_count == 1
    assert diff.call_count == 0
    assert summary["expected_pairs"] == 2
    assert summary["false_matches"] == summary["missed_matches"] == 0
    assert pairs == []
    # Reused native statistics do not introduce mutable list aliasing.
    assert profiles["display"][1] == profiles["default"][1] == profiles["str"][1]
    profiles["default"][1].clear()
    assert len(profiles["display"][1]) == len(profiles["str"][1]) == 4


def test_identical_import_modes_reuse_diff_without_discarding_mismatch():
    values = [cell("A"), cell("B"), cell("A"), cell("C")]
    modes = {"default": [1, 2, 1, 2], "str": [1, 2, 1, 2]}
    with patch.object(_native, "stats", wraps=_native.stats) as stats, \
         patch.object(_native, "diff", wraps=_native.diff) as diff:
        summary, pairs, _ = _compare.compare(values, 2, modes, 20)
    assert stats.call_count == 2
    assert diff.call_count == 2
    assert summary["false_matches"] == 1
    assert summary["missed_matches"] == 0
    assert pairs == [("FALSE_MATCH", 1, 3, ["default", "str"])]


def test_unknown_display_is_not_mistaken_for_null_import_equivalence():
    values = [cell("A"), {"kind": "unknown", "digits": "", "width": 0},
              cell("A"), cell("B")]
    modes = {"default": [1, 0, 1, 0], "str": [1, 2, 1, 3]}
    summary, _, _ = _compare.compare(values, 2, modes, 20)
    assert summary["excluded_rows"] == 1
    # Unknown display row is excluded from wrong-pair analysis but remains
    # visible in the exact pandas-mode total/null match count.
    assert summary["modes"]["default"]["matches"] == 2
    assert summary["modes"]["default"]["null_matches"] == 1
