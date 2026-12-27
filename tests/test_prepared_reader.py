"""Prepared reader: reusable per-call evidence, never shared mutable reports."""
from pathlib import Path

import pytest
from openpyxl import Workbook

from keylens import _reader


def _book(path, rows, headers=("key", "subkey", "measure"), sheet="Data"):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)
    wb.close()
    return path


def test_prepared_pair_keeps_legacy_grouping_and_detaches_records(tmp_path):
    a = _book(tmp_path / "a.xlsx", [
        ("001", "A", "1.50"), (None, None, None),
        (None, "X", 3), ("001", "A", 2), ("NA", "X", 4),
    ])
    b = _book(tmp_path / "b.xlsx", [
        (1, "A", 5), (None, "X", 6), ("002", "B", 7),
    ])
    c = _book(tmp_path / "c.xlsx", [
        ("other", "C", 8), (None, "X", 9),
    ])
    key = ("key", "subkey")
    p = [_reader.prepare_input(path, "Data", key, "measure") for path in (a, b, c)]
    expected_ab = _reader.read_inputs(a, b, key, "Data", "Data", left_measure="measure", right_measure="measure")
    expected_ac = _reader.read_inputs(a, c, key, "Data", "Data", left_measure="measure", right_measure="measure")
    ab, ac = _reader.read_prepared(p[0], p[1], key), _reader.read_prepared(p[0], p[2], key)
    assert ab == expected_ab
    assert ac == expected_ac
    assert ab[0][1]["_null_modes"]  # sparse key missing component
    ab[0][0]["components"][0]["value"] = "mutated"
    ab[0][0]["_measure"]["value"] = 999
    ab[0][0]["imported"]["str"][0] = "mutated"
    ab[0][1]["_null_modes"].append("mutated")
    assert ac == expected_ac
    assert _reader.read_prepared(p[0], p[1], key) == expected_ab
    with pytest.raises(ValueError, match="keys do not match"):
        _reader.read_prepared(p[0], p[1], "subkey")


def test_one_open_pandas_workbook_per_preparation_no_pair_rereads(tmp_path, monkeypatch):
    paths = [_book(tmp_path / f"source{i}.xlsx", [(i, "X", i)]) for i in range(3)]
    real_read = _reader.load_workbook
    real_excel = _reader.pd.ExcelFile
    evidence, pandas_opens, parse_calls = [], [], []

    def observed_load(path, *args, **kwargs):
        evidence.append(Path(path))
        return real_read(path, *args, **kwargs)

    def observed_excel(path, *args, **kwargs):
        pandas_opens.append(Path(path))
        excel = real_excel(path, *args, **kwargs)
        original = excel.parse
        def parse(*args, **kwargs):
            parse_calls.append((Path(path), kwargs.get("dtype")))
            return original(*args, **kwargs)
        excel.parse = parse
        return excel

    monkeypatch.setattr(_reader, "load_workbook", observed_load)
    monkeypatch.setattr(_reader.pd, "ExcelFile", observed_excel)
    prepared = [_reader.prepare_input(path, 0, "key") for path in paths]
    for i in range(3):
        for j in range(i + 1, 3):
            _reader.read_prepared(prepared[i], prepared[j], "key")
    assert evidence == paths
    assert pandas_opens == paths
    assert parse_calls == [(path, dtype) for path in paths for dtype in (None, str)]


def test_mode_parse_errors_deferred_and_left_side_wins(tmp_path, monkeypatch):
    a = _book(tmp_path / "a.xlsx", [("a", "x", 1)])
    b = _book(tmp_path / "b.xlsx", [("b", "x", 2)])
    original = _reader._read_mode_values

    def parse(path, sheet, key, mode, *args, **kwargs):
        if mode == "default":
            if path == a:
                raise ValueError("left parse failed")
            raise _reader._RowMisalignmentError("right alignment failed")
        return original(path, sheet, key, mode, *args, **kwargs)

    monkeypatch.setattr(_reader, "_read_mode_values", parse)
    pa = _reader.prepare_input(a, 0, "key")
    pb = _reader.prepare_input(b, 0, "key")
    result = _reader.read_prepared(pa, pb, "key")
    assert result[3] == {"default": "mode 'default' failed: ValueError: left parse failed"}
    assert all(c["imported"]["default"] is None for c in result[0])
    assert "str" in result[2]
    with pytest.raises(_reader._RowMisalignmentError, match="right alignment failed"):
        _reader.read_prepared(pb, pa, "key")


def test_prepare_after_source_change_reads_new_value(tmp_path):
    path = _book(tmp_path / "a.xlsx", [("first", "x", 1)])
    a = _reader.prepare_input(path, 0, "key")
    _book(path, [("second", "x", 1)])
    b = _reader.prepare_input(path, 0, "key")
    first = _reader.read_prepared(a, a, "key")[0]
    second = _reader.read_prepared(b, b, "key")[0]
    assert first[0]["value"] == "first"
    assert second[0]["value"] == "second"


@pytest.mark.parametrize("dtype,values", [
    ("int64", [1, 2, 1, 3]),
    ("uint64", [1, 2, 1, 2**63]),
    ("float64", [1.0, None, -0.0, 0.0]),
    ("bool", [True, False, True, True]),
    ("datetime64[ns]", ["2024-01-01", None, "2024-03-10", "2024-01-01"]),
    ("timedelta64[ns]", [1, None, 2, 1]),
])
def test_same_primitive_gate_elision_preserves_group_ids(dtype, values, monkeypatch):
    pd = _reader.pd
    a, b = pd.Series(values, dtype=dtype), pd.Series(values[::-1], dtype=dtype)
    x = pd.DataFrame({"first": a, "second": b})
    y = pd.DataFrame({"first": b, "second": a})

    # Run actual legacy gate first, then prove the fast path returns exact
    # same IDs while never invoking pandas merge for these primitive pairs.
    with monkeypatch.context() as patch:
        patch.setattr(_reader, "_skip_merge_gate", lambda left, right: False)
        expected_single = _reader._group_ids(a, b)
        expected_multi = _reader._group_ids(x, y)

    def must_not_merge(*args, **kwargs):
        raise AssertionError("same primitive dtypes need no merge compatibility probe")

    monkeypatch.setattr(pd.DataFrame, "merge", must_not_merge)
    assert _reader._group_ids(a, b) == expected_single
    assert _reader._group_ids(x, y) == expected_multi


def test_heterogeneous_and_object_keys_still_use_real_pandas_gate(monkeypatch):
    pd = _reader.pd
    original = pd.DataFrame.merge
    calls = []

    def tracked(self, *args, **kwargs):
        calls.append(1)
        return original(self, *args, **kwargs)

    monkeypatch.setattr(pd.DataFrame, "merge", tracked)
    a, b = pd.Series([1, 2], dtype="int64"), pd.Series(["x", "y"], dtype=object)
    with pytest.raises(ValueError):
        _reader._group_ids(a, b)
    _reader._group_ids(b, b)
    _reader._group_ids(pd.Series([1, None], dtype="Int64"), pd.Series([1], dtype="Int64"))
    assert len(calls) == 3


def test_exact_string_proof_is_per_prepared_column_not_object_dtype(monkeypatch):
    pd = _reader.pd
    a = pd.Series(["001", "x", "001"], dtype=object)
    b = pd.Series(["x", "001", "π"], dtype=object)
    aa = pd.DataFrame({"a": a, "n": [1, 2, 3]})
    bb = pd.DataFrame({"a": b, "n": [3, 2, 1]})
    expected_single = _reader._group_ids(a, b, skip_gate=False)
    expected_multi = _reader._group_ids(aa, bb, skip_gate=False)
    pa, pb = _reader._mode_projection(a), _reader._mode_projection(b)
    paa, pbb = _reader._mode_projection(aa), _reader._mode_projection(bb)
    assert _reader._prepared_skip_gate(pa, pb)
    assert _reader._prepared_skip_gate(paa, pbb)

    class StringSubclass(str):
        pass

    for values in (["x", None], ["x", float("nan")], ["x", 1], [StringSubclass("x")], []):
        bad = _reader._mode_projection(pd.Series(values, dtype=object))
        assert not _reader._prepared_skip_gate(pa, bad)
    bad_multi = _reader._mode_projection(pd.DataFrame({"a": ["a", None], "n": [1, 2]}))
    assert not _reader._prepared_skip_gate(paa, bad_multi)

    def must_not_merge(*args, **kwargs):
        raise AssertionError("exact built-in strings need no merge compatibility probe")

    monkeypatch.setattr(pd.DataFrame, "merge", must_not_merge)
    assert _reader._group_ids(a, b, skip_gate=_reader._prepared_skip_gate(pa, pb)) == expected_single
    assert _reader._group_ids(aa, bb, skip_gate=_reader._prepared_skip_gate(paa, pbb)) == expected_multi


def test_prepared_composite_reuses_safe_tuple_normalization(monkeypatch):
    pd = _reader.pd
    a = pd.DataFrame({
        "n": pd.Series([1.0, None, -0.0, 2.0], dtype="float64"),
        "when": pd.Series(["2024-03-01", None, None, "2024-01-01"], dtype="datetime64[ns]"),
        "s": ["A", "B", "B", "C"],
    })
    b = a.iloc[::-1].reset_index(drop=True)
    expected = _reader._group_ids(a, b, skip_gate=False)
    pa, pb = _reader._mode_projection(a), _reader._mode_projection(b)
    assert _reader._prepared_skip_gate(pa, pb)

    def forbidden(*args, **kwargs):
        raise AssertionError("safe prepared composite should reuse normalized row tuples")

    with monkeypatch.context() as patch:
        patch.setattr(pd, "concat", forbidden)
        assert _reader._prepared_group_ids(pa, pb) == expected

    # A different dtype may change the raw key representation on concatenation.
    mixed = b.copy()
    mixed["s"] = pd.Series([1, 2, 3, 4], dtype=object)
    pm = _reader._mode_projection(mixed)
    assert not _reader._prepared_skip_gate(pa, pm)
    assert _reader._prepared_group_ids(pa, pm) == _reader._group_ids(a, mixed, skip_gate=False)
