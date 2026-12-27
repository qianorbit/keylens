"""Tests for keylens._native and keylens._compare.

They import the installed keylens package directly (no path tricks, no skips):
a missing package or a missing _libkeylens.so must fail loudly, never pass by
pretence. Every expectation comes from small pure-Python reference stand-ins
that are independent of the native implementation. Run against the installed
package with:  python -m pytest tests/test_native.py -q
"""
from __future__ import annotations

import random
from collections import Counter

import pytest

from keylens import _compare, _native


def cell(kind, digits="", width=0, **extra):
    base = {
        "file": "t.xlsx", "sheet": "S", "coordinate": "A1", "value": digits,
        "data_type": "s", "number_format": "General", "kind": kind,
        "digits": digits, "width": width, "risk": None, "imported": {},
    }
    base.update(extra)
    return base


def ref_display(c):
    """Reference display text: text verbatim, numbers zero-filled to width."""
    if c["kind"] == "text":
        return c["digits"]
    if c["kind"] == "number":
        return c["digits"].zfill(c["width"])
    return None  # blank / unknown take no shared display group


def naive_stats(ids, nleft):
    left = Counter(x for x in ids[:nleft] if x)
    right = Counter(x for x in ids[nleft:] if x)
    groups = set(left) | set(right)
    return {
        "matches": sum(left[g] * right[g] for g in groups),
        "extra_rows": sum(left[g] * max(right[g] - 1, 0) for g in groups),
        "duplicate_left": sum(1 for g in left if left[g] > 1),
        "duplicate_right": sum(1 for g in right if right[g] > 1),
        "counts": [(0, 0) if x == 0 else (left[x], right[x]) for x in ids],
    }


def naive_diff_total(a, b, nleft):
    n = len(a)
    total = 0
    for i in range(nleft):
        if a[i] == 0 or b[i] == 0:
            continue
        for j in range(nleft, n):
            if a[j] == 0 or b[j] == 0:
                continue
            if a[i] == a[j] and b[i] != b[j]:
                total += 1
    return total


# ---------------------------------------------------------------- native labels

def test_labels_zero_values():
    assert _native.labels([]) == []
    assert _native.labels([cell("unknown"), cell("unknown", value=None)]) == [0, 0]
    st = _native.stats([0, 0], 1)
    assert st["matches"] == 0 and st["extra_rows"] == 0
    assert st["duplicate_left"] == 0 and st["duplicate_right"] == 0
    assert st["counts"] == [(0, 0), (0, 0)]
    total, pairs = _native.diff([0, 0], [0, 0], 1, 5)
    assert total == 0 and pairs == []


def test_labels_blanks_unique():
    ids = _native.labels([cell("blank") for _ in range(5)])
    assert len(ids) == 5
    assert all(isinstance(v, int) and v > 0 for v in ids)
    assert len(set(ids)) == 5


def test_labels_packed_utf8_spans_and_empty_bytes():
    # Offsets are UTF-8 byte counts, not code-point counts; embedded NULs
    # must not terminate the Blood slice. Empty text is not a missing key.
    rows = [
        cell("text", "é\x00键信"), cell("text", ""), cell("unknown"),
        cell("text", "é"), cell("blank"), cell("text", "é\x00键信"),
        cell("number", "7", 3), cell("text", "007"), cell("text", ""),
    ]
    assert _native.labels(rows) == [1, 2, 0, 3, 4, 1, 5, 5, 2]


def test_native_u64_input_buffer_is_a_snapshot():
    # The ctypes call can release the GIL. The source must not alias the
    # view that Blood reads, even after removing caller-owned items.
    values = [0, 1, _native.MAX_ID]
    packed = _native._pack_u64(values)
    values[:] = [99]
    assert packed[:] == [0, 1, _native.MAX_ID]


def test_labels_checks_every_native_output(monkeypatch):
    def wrong_result(_name, _meta, _meta_len, _data, _data_len, out, _size):
        out[:] = [1, _native.MAX_ID + 1, 2]

    monkeypatch.setattr(_native, "_call_checked", wrong_result)
    with pytest.raises(_native.NativeError, match=r"beyond 2\^32-1 at cell 1"):
        _native.labels([cell("blank")] * 3)


def test_labels_invariants_random():
    rng = random.Random(7)
    kinds = ["blank", "text", "number", "unknown"]
    cells = []
    for _ in range(80):
        kind = rng.choice(kinds)
        if kind == "text":
            cells.append(cell("text", digits=rng.choice(["A", "B", "00123", "123", "编号-001"])))
        elif kind == "number":
            cells.append(cell("number", digits=rng.choice(["7", "42", "123", "00042"]),
                              width=rng.choice([0, 5])))
        elif kind == "blank":
            cells.append(cell("blank"))
        else:
            cells.append(cell("unknown"))
    ids = _native.labels(cells)
    assert len(ids) == len(cells)
    display_ids = {}
    blank_ids = set()
    for c, v in zip(cells, ids):
        assert isinstance(v, int) and 0 <= v <= _native.MAX_ID
        d = ref_display(c)
        if c["kind"] == "unknown":
            assert v == 0
        elif c["kind"] == "blank":
            assert v > 0 and v not in blank_ids
            blank_ids.add(v)
        else:
            assert v > 0
            assert display_ids.setdefault(d, v) == v, (d, display_ids[d], v)
    assert not blank_ids & set(display_ids.values())
    assert len(set(display_ids.values())) == len(display_ids)  # distinct displays differ
    # width matters: 123 under a pure-zero mask differs from 123 under General
    narrow = _native.labels([cell("number", digits="123", width=5),
                             cell("number", digits="123", width=0)])
    assert narrow[0] != narrow[1]


# ---------------------------------------------------------------- native stats

def test_stats_random_against_naive():
    rng = random.Random(11)
    for _ in range(25):
        n = rng.randint(0, 40)
        nleft = rng.randint(0, n) if n else 0
        ids = [rng.choice([0, 1, 1, 2, 3, 4]) for _ in range(n)]
        assert _native.stats(ids, nleft) == naive_stats(ids, nleft)


def test_stats_zero_ids():
    st = _native.stats([0] * 6, 2)
    assert st["matches"] == 0 and st["extra_rows"] == 0
    assert st["duplicate_left"] == 0 and st["duplicate_right"] == 0
    assert st["counts"] == [(0, 0)] * 6


# ---------------------------------------------------------------- native diff

def test_diff_random_against_naive():
    rng = random.Random(13)
    for _ in range(25):
        n = rng.randint(0, 30)
        nleft = rng.randint(0, n) if n else 0
        a = [rng.choice([0, 1, 2, 3]) for _ in range(n)]
        b = [rng.choice([0, 1, 2, 3]) for _ in range(n)]
        expected = naive_diff_total(a, b, nleft)
        for cap in (0, 3, max(3, expected), max(3, expected) + 5):
            total, pairs = _native.diff(a, b, nleft, cap)
            assert total == expected
            assert len(pairs) == min(min(cap, nleft * (n - nleft)), expected)
            assert len(set(pairs)) == len(pairs)  # samples never repeat
            for i, j in pairs:
                assert 0 <= i < nleft <= j < n
                assert a[i] != 0 and b[i] != 0 and a[j] != 0 and b[j] != 0
                assert a[i] == a[j] and b[i] != b[j]


def test_diff_and_stats_100k_duplicate_keys():
    rng = random.Random(23)
    nleft = nright = 100_000
    n = nleft + nright
    a = [rng.randint(1, 5000) if rng.random() > 0.01 else 0 for _ in range(n)]
    b = list(a)
    for i in range(n):  # perturb b so some equal-a pairs become unequal
        if rng.random() < 0.3:
            b[i] = rng.randint(1, 5000) if rng.random() < 0.9 else 0

    # stats expectations come straight from a (rows with b == 0 still count)
    left_a = Counter(x for x in a[:nleft] if x)
    right_a = Counter(x for x in a[nleft:] if x)

    # diff expectations come from the (a, b) pair statistics (b == 0 rows skipped)
    left_ab = Counter()
    right_ab = Counter()
    for i in range(n):
        if a[i] == 0 or b[i] == 0:
            continue
        (left_ab if i < nleft else right_ab)[(a[i], b[i])] += 1
    right_by_a = Counter()
    for (x, _y), c in right_ab.items():
        right_by_a[x] += c
    expected_diff = (sum(c * right_by_a[x] for (x, _y), c in left_ab.items())
                     - sum(c * right_ab[(x, y)] for (x, y), c in left_ab.items()))

    total, pairs = _native.diff(a, b, nleft, 25)
    assert total == expected_diff
    assert len(pairs) == min(25, expected_diff)
    assert len(set(pairs)) == len(pairs)
    for i, j in pairs:
        assert 0 <= i < nleft <= j < n
        assert a[i] != 0 and b[i] != 0 and a[j] != 0 and b[j] != 0
        assert a[i] == a[j] and b[i] != b[j]

    st = _native.stats(a, nleft)
    assert st["matches"] == sum(c * right_a[x] for x, c in left_a.items())
    assert st["extra_rows"] == sum(c * max(right_a[x] - 1, 0) for x, c in left_a.items())
    assert st["duplicate_left"] == sum(1 for c in left_a.values() if c > 1)
    assert st["duplicate_right"] == sum(1 for c in right_a.values() if c > 1)
    assert len(st["counts"]) == n
    for idx, (lc, rc) in enumerate(st["counts"]):
        if a[idx] == 0:
            assert lc == 0 and rc == 0
        elif idx < nleft:
            assert lc >= 1
        else:
            assert rc >= 1


def test_diff_and_stats_100k_all_equal():
    # 100_000 对 100_000：全部 a=1，b 左侧全 1、右侧全 2
    nleft = nright = 100_000
    n = nleft + nright
    a = [1] * n
    b = [1] * nleft + [2] * nright
    total, pairs = _native.diff(a, b, nleft, 3)
    assert total == 10_000_000_000
    assert len(pairs) == 3  # 示例恰好 3 个
    assert len(set(pairs)) == 3
    for i, j in pairs:
        assert 0 <= i < nleft <= j < n
    st = _native.stats(a, nleft)
    assert st["matches"] == 10_000_000_000
    assert st["extra_rows"] == 100_000 * 99_999
    assert st["duplicate_left"] == 1 and st["duplicate_right"] == 1
    assert st["counts"] == [(100_000, 100_000)] * n


# ---------------------------------------------------------------- compare layer

def fixture_cells():
    """The fixed fixture: sku column of left/right sheets (A2..A4 each)."""
    return [
        cell("number", digits="123", width=5, value=123, number_format="00000", coordinate="A2"),
        cell("number", digits="42", width=5, value=42, number_format="00000", coordinate="A3"),
        cell("number", digits="77", width=0, value=77, coordinate="A4"),
        cell("number", digits="123", width=0, value=123, coordinate="A2"),
        cell("text", digits="00042", value="00042", coordinate="A3"),
        cell("number", digits="77", width=0, value=77, coordinate="A4"),
    ]


FIXTURE_MODES = {"default": [1, 2, 3, 1, 2, 3], "str": [1, 2, 3, 1, 4, 3]}


def test_compare_fixture():
    summary, pairs, profiles = _compare.compare(fixture_cells(), 3, dict(FIXTURE_MODES), 20)
    assert summary["left_rows"] == 3 and summary["right_rows"] == 3
    assert summary["expected_pairs"] == 2  # display: A3 与 A4 两对
    assert summary["excluded_rows"] == 0

    display = summary["modes"]["display"]
    assert display["matches"] == 2
    assert display["extra_rows"] == 0
    assert display["duplicate_left"] == 0 and display["duplicate_right"] == 0
    default = summary["modes"]["default"]
    assert (default["matches"], default["false_matches"], default["missed_matches"]) == (3, 1, 0)
    assert default["null_matches"] == 0
    assert default["extra_rows"] == 0 and default["duplicate_left"] == 0
    assert default["duplicate_right"] == 0
    str_mode = summary["modes"]["str"]
    assert (str_mode["matches"], str_mode["false_matches"], str_mode["missed_matches"]) == (2, 1, 1)
    # 跨模式去重后只报 A2 错配、A3 漏配各一对
    assert summary["false_matches"] == 1 and summary["missed_matches"] == 1
    # A2 错配在两种读法下都成立；A3 漏配只在 str 读法成立（default 把
    # "00042" 与 42 归为同组，与 display 一致，不构成漏配）。
    assert pairs == [
        ("FALSE_MATCH", 0, 3, ["default", "str"]),
        ("MISSED_MATCH", 1, 4, ["str"]),
    ]

    assert set(profiles) == {"display", "default", "str"}
    for key in ("display", "default", "str"):
        ids, counts = profiles[key]
        assert len(ids) == 6 and len(counts) == 6
    D = profiles["display"][0]
    assert D[1] == D[4] and D[2] == D[5]
    assert D[0] != D[1] and D[0] != D[3] and D[3] != D[4]
    P = profiles["default"][0]
    assert all(v >= 1 for v in P)  # null 组变为 1
    assert P[0] == P[3] and P[1] == P[4] and P[2] == P[5]
    S = profiles["str"][0]
    assert S[0] == S[3] and S[2] == S[5] and S[1] != S[4]
    assert profiles["default"][1] == [(1, 1)] * 6
    assert profiles["str"][1] == [(1, 1), (1, 0), (1, 1), (1, 1), (0, 1), (1, 1)]
    assert profiles["display"][1] == [(1, 0), (1, 1), (1, 1), (0, 1), (1, 1), (1, 1)]


def test_compare_disabled_modes():
    cells = fixture_cells()
    summary, pairs, profiles = _compare.compare(cells, 3, {"default": None, "str": None}, 10)
    assert summary["false_matches"] is None and summary["missed_matches"] is None
    assert set(summary["modes"]) == {"display"}
    assert set(profiles) == {"display"}
    assert pairs == []
    assert summary["expected_pairs"] == 2

    summary, pairs, profiles = _compare.compare(
        cells, 3, {"default": [1, 2, 3, 1, 2, 3], "str": None}, 10)
    assert summary["false_matches"] == 1 and summary["missed_matches"] == 0
    assert set(summary["modes"]) == {"display", "default"}
    assert set(profiles) == {"display", "default"}
    assert pairs == [("FALSE_MATCH", 0, 3, ["default"])]


def test_compare_example_caps():
    cells = fixture_cells()
    modes = dict(FIXTURE_MODES)
    summary, pairs, _ = _compare.compare(cells, 3, modes, 0)
    assert pairs == []
    assert summary["false_matches"] == 1 and summary["missed_matches"] == 1
    summary, pairs, _ = _compare.compare(cells, 3, modes, 1)
    assert len([p for p in pairs if p[0] == "FALSE_MATCH"]) <= 1
    assert len([p for p in pairs if p[0] == "MISSED_MATCH"]) <= 1


def test_compare_invalid_inputs():
    cells = fixture_cells()
    modes = dict(FIXTURE_MODES)
    with pytest.raises(ValueError):
        _compare.compare("not a list", 3, modes, 5)
    with pytest.raises(ValueError):
        _compare.compare(cells, -1, modes, 5)
    with pytest.raises(ValueError):
        _compare.compare(cells, 7, modes, 5)
    with pytest.raises(ValueError):
        _compare.compare(cells, 1.5, modes, 5)
    with pytest.raises(ValueError):
        _compare.compare(cells, True, modes, 5)
    with pytest.raises(ValueError):
        _compare.compare(cells, 3, modes, -1)
    with pytest.raises(ValueError):
        _compare.compare(cells, 3, modes, "5")
    with pytest.raises(ValueError):
        _compare.compare(cells, 3, ["default"], 5)
    with pytest.raises(ValueError):
        _compare.compare(cells, 3, {"default": [1, 2, 3]}, 5)  # 长度不足
    with pytest.raises(ValueError):
        _compare.compare(cells, 3, {"str": [1, -2, 3, 1, 4, 3]}, 5)  # 负 id
    with pytest.raises(ValueError):
        _compare.compare(cells, 3, {"default": [1, 2.5, 3, 1, 2, 3]}, 5)  # 非 int


def test_native_validation():
    with pytest.raises(ValueError):
        _native.labels("not a list")
    with pytest.raises(ValueError):
        _native.labels([{"kind": "weird"}])
    with pytest.raises(ValueError):
        _native.labels([{"kind": "number", "digits": "1.5", "width": 0}])
    with pytest.raises(ValueError):
        _native.labels([{"kind": "text", "digits": 5, "width": 0}])
    with pytest.raises(ValueError):
        _native.labels([{"kind": "text", "digits": "x", "width": -1}])
    with pytest.raises(ValueError):
        _native.stats([1, -3], 1)
    with pytest.raises(ValueError):
        _native.stats([1, 2], 3)  # nleft 超过行数
    with pytest.raises(ValueError):
        _native.diff([1], [1, 2], 1, 1)  # a/b 长度不等
    with pytest.raises(ValueError):
        _native.diff([1], [1], 0, -1)  # 负示例上限
    with pytest.raises(ValueError):
        _native.diff([_native.MAX_ID + 1], [1], 1, 1)  # id 超出 2^32-1
