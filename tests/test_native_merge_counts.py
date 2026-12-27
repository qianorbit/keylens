# -*- coding: utf-8 -*-
"""Tests for keylens._native.merge_counts (the multi-table counting core).

They import the installed keylens package directly (no path tricks, no skips):
a missing package or a missing _libkeylens.so must fail loudly, never pass by
pretence. Every expectation comes from a small pure-Python reference that is
independent of the native implementation. Run with:
    python -m pytest tests/test_native_merge_counts.py -q
"""
from __future__ import annotations

import random
from collections import Counter

import pytest

from keylens import _native


def ref_merge_counts(ids, table_ids, n_sources):
    """Independent reference: per-group product of source frequencies vs result rows."""
    tables = [Counter() for _ in range(n_sources + 1)]
    for i, t in enumerate(table_ids):
        if ids[i] != 0:
            tables[t][ids[i]] += 1
    m = max(ids) if ids else 0
    groups = [(0, 0)] * (m + 1)  # id 0 is ignored, so group 0 stays (0, 0)
    for g in range(1, m + 1):
        e = 1
        for t in range(n_sources):
            e *= tables[t].get(g, 0)  # any missing source zeroes the product
        groups[g] = (e, tables[n_sources].get(g, 0))
    return {
        "expected_rows": sum(e for e, _ in groups),
        "actual_rows": sum(a for _, a in groups),
        "missing_rows": sum(max(e - a, 0) for e, a in groups),
        "extra_rows": sum(max(a - e, 0) for e, a in groups),
        "groups": groups,
    }


def test_merge_two_sources_product():
    # s0: [1,1,2]; s1: [1,1,1,2]; result: [1,1,2]. g1: 2*3=6 vs 2; g2: 1*1=1 vs 1.
    ids = [1, 1, 2, 1, 1, 1, 2, 1, 1, 2]
    table_ids = [0, 0, 0, 1, 1, 1, 1, 2, 2, 2]
    got = _native.merge_counts(ids, table_ids, 2)
    assert got == ref_merge_counts(ids, table_ids, 2)
    assert got["groups"] == [(0, 0), (6, 2), (1, 1)]
    assert got["expected_rows"] == 7
    assert got["actual_rows"] == 3
    assert got["missing_rows"] == 4
    assert got["extra_rows"] == 0


def test_merge_three_sources_and_result():
    # s0: [1,1,2,2,2]; s1: [1,1,1,2]; s2: [1,2,2]; result: [1,1,2].
    # g1: 2*3*1=6 vs 2; g2: 3*1*2=6 vs 1.
    ids = [1, 1, 2, 2, 2, 1, 1, 1, 2, 1, 2, 2, 1, 1, 2]
    table_ids = [0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 3, 3, 3]
    got = _native.merge_counts(ids, table_ids, 3)
    assert got == ref_merge_counts(ids, table_ids, 3)
    assert got["groups"] == [(0, 0), (6, 2), (6, 1)]
    assert got["expected_rows"] == 12
    assert got["actual_rows"] == 3
    assert got["missing_rows"] == 9
    assert got["extra_rows"] == 0


def test_merge_empty_source_zeroes_every_group():
    # n_sources=3 but table 1 has no rows: no group can line up with all sources.
    ids = [1, 2, 1, 2]
    table_ids = [0, 2, 3, 3]
    got = _native.merge_counts(ids, table_ids, 3)
    assert got == ref_merge_counts(ids, table_ids, 3)
    assert got["groups"] == [(0, 0), (0, 1), (0, 1)]
    assert got["expected_rows"] == 0
    assert got["actual_rows"] == 2
    assert got["missing_rows"] == 0
    assert got["extra_rows"] == 2


def test_merge_missing_and_blank_unique():
    # Blank keys take unique ids per row at the labels stage: a blank in one
    # source cannot match the others (expected 0), and a result-only row is extra.
    ids = [1, 2, 1, 3, 1, 2, 3]
    table_ids = [0, 0, 1, 1, 2, 2, 2]
    got = _native.merge_counts(ids, table_ids, 2)
    assert got == ref_merge_counts(ids, table_ids, 2)
    assert got["groups"] == [(0, 0), (1, 1), (0, 1), (0, 1)]
    assert got["expected_rows"] == 1
    assert got["actual_rows"] == 3
    assert got["missing_rows"] == 0
    assert got["extra_rows"] == 2


def test_merge_zero_ids_only():
    got = _native.merge_counts([0, 0, 0, 0], [0, 0, 1, 1], 1)
    assert got["expected_rows"] == 0
    assert got["actual_rows"] == 0
    assert got["missing_rows"] == 0
    assert got["extra_rows"] == 0
    assert got["groups"] == [(0, 0)]


def test_merge_empty_input():
    got = _native.merge_counts([], [], 2)
    assert got["expected_rows"] == 0
    assert got["actual_rows"] == 0
    assert got["missing_rows"] == 0
    assert got["extra_rows"] == 0
    assert got["groups"] == [(0, 0)]


def test_merge_single_source():
    # n_sources=1: expected = source frequency; the result keeps one id1 row
    # and drops id2 -> g1 (2, 1), g2 (5, 0).
    ids = [1, 1, 2, 2, 2, 2, 2, 1]
    table_ids = [0, 0, 0, 0, 0, 0, 0, 1]
    got = _native.merge_counts(ids, table_ids, 1)
    assert got == ref_merge_counts(ids, table_ids, 1)
    assert got["groups"] == [(0, 0), (2, 1), (5, 0)]
    assert got["expected_rows"] == 7
    assert got["actual_rows"] == 1
    assert got["missing_rows"] == 6
    assert got["extra_rows"] == 0
    # tuples are accepted as well as lists
    assert _native.merge_counts((1,), (0,), 1)["groups"] == [(0, 0), (1, 0)]


def test_merge_u64_product():
    # 100_000 x 100_000 rows sharing one id: expected 10^10 needs u64, not u32.
    ids = [1] * 200_005
    table_ids = [0] * 100_000 + [1] * 100_000 + [2] * 5
    got = _native.merge_counts(ids, table_ids, 2)
    assert got["groups"] == [(0, 0), (10_000_000_000, 5)]
    assert got["expected_rows"] == 10_000_000_000
    assert got["actual_rows"] == 5
    assert got["missing_rows"] == 10_000_000_000 - 5
    assert got["extra_rows"] == 0


def test_merge_random_against_reference():
    rng = random.Random(31)
    for _ in range(40):
        n_sources = rng.randint(1, 3)
        n = rng.randint(0, 40)
        ids = [rng.choice([0, 1, 1, 2, 3, 4, 5]) for _ in range(n)]
        table_ids = [rng.randint(0, n_sources) for _ in range(n)]
        got = _native.merge_counts(ids, table_ids, n_sources)
        assert got == ref_merge_counts(ids, table_ids, n_sources)
        assert len(got["groups"]) == (max(ids) + 1 if ids else 1)
        assert got["groups"][0] == (0, 0)


def test_merge_invalid_inputs():
    with pytest.raises(ValueError):
        _native.merge_counts("not a list", [0], 1)
    with pytest.raises(ValueError):
        _native.merge_counts([1], [0, 1], 1)  # length mismatch
    with pytest.raises(ValueError):
        _native.merge_counts([1, 2], [0, 0], 0)  # n_sources 0
    with pytest.raises(ValueError):
        _native.merge_counts([1, -3], [0, 0], 1)  # negative id
    with pytest.raises(ValueError):
        _native.merge_counts([1.5], [0], 1)  # non-int id
    with pytest.raises(ValueError):
        _native.merge_counts([True], [0], 1)  # bool id
    with pytest.raises(ValueError):
        _native.merge_counts([1], [2], 1)  # table_id beyond n_sources
    with pytest.raises(ValueError):
        _native.merge_counts([1], [-1], 1)  # negative table_id
    with pytest.raises(ValueError):
        _native.merge_counts([_native.MAX_ID + 1], [0], 1)  # id beyond 2^32-1
    with pytest.raises(ValueError):
        _native.merge_counts([1], ["0"], 1)  # non-int table id
    with pytest.raises(ValueError):
        _native.merge_counts([1], [0], 1.5)  # non-int n_sources
    with pytest.raises(ValueError):
        _native.merge_counts([1], [0], True)  # bool n_sources
    with pytest.raises(ValueError):
        _native.merge_counts([1], [0], _native.MAX_ID + 1)  # n_sources bound


@pytest.mark.parametrize("index", [0, 1, 2, 3, 4, 5])
def test_merge_count_result_still_validates_each_header_and_group_zero(monkeypatch, index):
    def wrong_result(_name, *args):
        out = args[-2]
        # One source row and one result row; all totals below are normally valid.
        out[:] = [1, 1, 0, 0, 0, 0, 1, 1]
        out[index] += 1

    monkeypatch.setattr(_native, "_call_checked", wrong_result)
    with pytest.raises(_native.NativeError):
        _native.merge_counts([1, 1], [0, 1], 1)
