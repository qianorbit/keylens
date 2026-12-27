"""keylens._native - ctypes bindings for the Blood-compiled _libkeylens.so.

Fixed native protocol (Blood 0.0.24):

* keylens_abi_version() -> u32 returns 1.
* keylens_labels_v1(meta:[u64], data:[u8], mut out:[u64]) -> i32:
  one [kind, byte_offset, byte_len, width] meta entry per row; data is the
  UTF-8 concatenation of every row's digits; out receives one display group id
  per row (0 = indeterminate, equal displays share one positive id, blanks unique).
* keylens_stats_v1(ids:[u64], nl:u64, mut out:[u64]) -> i32: ids lists the
  left rows first then the right rows, id 0 is skipped; out is 4 + 2*N u64:
  matched row pairs, extra rows, duplicate left/right group counts, then one
  (left frequency, right frequency) pair per row ([0, 0] for id 0).
* keylens_diff_v1(a:[u64], b:[u64], nl:u64, mut out:[u64]) -> i32: a and b
  have equal length; rows whose either id is 0 are ignored; out is
  [total pairs, sample count, i0, j0, ...] with 0 <= i < nl <= j < N.
* keylens_merge_counts_v1(ids:[u64], table_ids:[u64], n_sources:u64, mut out:[u64]) -> i32:
  ids and table_ids have equal length; table_id 0..n_sources-1 are the source tables
  and n_sources is the merged result table; rows with id 0 are ignored; out is
  4 + 2*(M+1) u64 words (M = max(ids), 0 when all ids are 0): [sum expected, sum
  actual, sum missing, sum extra, then one (expected, actual) pair per display group
  g = 0..M, group 0 always (0, 0)]. Expected per group is the product of that key's
  frequency across all source tables (0 when any source lacks the key). Return codes:
  0 ok; 1 length mismatch; 2 n_sources 0; 3 table id beyond n_sources; 4 id beyond
  2^32-1; 5 out too small; 6 n_sources beyond 2^32-1.

Blood slices are pointer + size_t (element count) pairs; every keylens function
returns i32 (0 = success, non-zero = invalid length/argument). After every call
blood_last_trap_code is checked on the same thread and every returned value is
range-checked before it is trusted. The platform library (.dll/.dylib/.so) is
loaded from the package directory only - it is never compiled here and there is no fallback.
"""
from __future__ import annotations

import array
import ctypes
import re
import sys
from pathlib import Path

__all__ = ["NativeError", "MAX_ID", "labels", "stats", "diff", "merge_counts", "impact", "is_available"]

MAX_ID = 0xFFFFFFFF  # group ids are restricted to <= 2^32 - 1
_ABI_VERSION = 1
_PLATFORM_LIBS = {
    "win32": ("_libkeylens.dll", "_libkeylens.so", "_libkeylens.dylib"),
    "darwin": ("_libkeylens.dylib", "_libkeylens.so", "_libkeylens.dll"),
}
_LIB_NAMES = _PLATFORM_LIBS.get(
    sys.platform, ("_libkeylens.so", "_libkeylens.dylib", "_libkeylens.dll"))

_KIND_CODES = {"blank": 0, "text": 1, "number": 2, "unknown": 3}
_INTEGER_RE = re.compile(r"\A[0-9]+\Z")

_u64 = ctypes.c_uint64
_u8 = ctypes.c_uint8
_size = ctypes.c_size_t
_i32 = ctypes.c_int32


def _pack_u64(values):
    """Snapshot validated ints once. ctypes retains the private array through the call."""
    buf = array.array("Q", values)
    return (_u64 * len(buf)).from_buffer(buf)


class NativeError(RuntimeError):
    """The native library is unusable, trapped, or returned untrustworthy data."""


_lib = None


def _check_int(value, name, minimum=0):
    if isinstance(value, bool) or not isinstance(value, int):
        raise ValueError("%s must be an int, got %s" % (name, type(value).__name__))
    if value < minimum:
        raise ValueError("%s must be >= %d, got %d" % (name, minimum, value))
    return value


def _load():
    """Load the shared library once, verify its ABI version, and return it."""
    global _lib
    if _lib is not None:
        return _lib
    package_dir = Path(__file__).resolve().parent
    path = next((package_dir / name for name in _LIB_NAMES
                 if (package_dir / name).is_file()), None)
    if path is None:
        raise FileNotFoundError(
            "native library not found (tried %s); build it with Blood (no fallback is used)"
            % ", ".join(str(package_dir / name) for name in _LIB_NAMES))
    try:
        lib = ctypes.CDLL(str(path))
    except OSError as exc:
        raise NativeError("cannot load %s: %s" % (path, exc)) from exc
    try:
        lib.keylens_abi_version.restype = ctypes.c_uint32
        lib.keylens_abi_version.argtypes = []
        lib.keylens_labels_v1.restype = _i32
        lib.keylens_labels_v1.argtypes = [
            ctypes.POINTER(_u64), _size, ctypes.POINTER(_u8), _size,
            ctypes.POINTER(_u64), _size]
        lib.keylens_stats_v1.restype = _i32
        lib.keylens_stats_v1.argtypes = [
            ctypes.POINTER(_u64), _size, _u64, ctypes.POINTER(_u64), _size]
        lib.keylens_diff_v1.restype = _i32
        lib.keylens_diff_v1.argtypes = [
            ctypes.POINTER(_u64), _size, ctypes.POINTER(_u64), _size, _u64,
            ctypes.POINTER(_u64), _size]
        lib.keylens_merge_counts_v1.restype = _i32
        lib.keylens_merge_counts_v1.argtypes = [
            ctypes.POINTER(_u64), _size, ctypes.POINTER(_u64), _size, _u64,
            ctypes.POINTER(_u64), _size]
        lib.keylens_merge_counts_v2.restype = _i32
        lib.keylens_merge_counts_v2.argtypes = [
            ctypes.POINTER(_u64), _size, ctypes.POINTER(_u64), _size, _u64, _u64,
            ctypes.POINTER(_u64), _size]
        lib.keylens_impact_v1.restype = _i32
        lib.keylens_impact_v1.argtypes = [
            ctypes.POINTER(_u64), _size, ctypes.POINTER(_u64), _size,
            ctypes.POINTER(_u64), _size, _u64, ctypes.POINTER(_u64), _size]
        lib.blood_last_trap_code.restype = _i32
        lib.blood_last_trap_code.argtypes = []
    except AttributeError as exc:
        raise NativeError("native library is missing a required export: %s" % exc) from exc
    version = lib.keylens_abi_version()
    trap = lib.blood_last_trap_code()
    if trap != 0:
        raise NativeError("blood_last_trap_code reported %d after keylens_abi_version" % trap)
    if version != _ABI_VERSION:
        raise NativeError(
            "native ABI version %d does not match expected %d" % (version, _ABI_VERSION))
    _lib = lib
    return lib


def _call_checked(name, *args):
    """Invoke one export, then immediately check the blood trap code on this thread."""
    lib = _load()
    fn = getattr(lib, name)
    rc = fn(*args)
    trap = lib.blood_last_trap_code()
    if trap != 0:
        raise NativeError("blood_last_trap_code reported %d after %s" % (trap, name))
    if rc != 0:
        if name == "keylens_impact_v1" and rc == 3:
            raise NativeError("impact exceeds the unsigned 64-bit monetary range; no totals returned")
        raise NativeError("%s returned %d (invalid length or argument)" % (name, rc))


def _validate_ids(values, name):
    for idx, value in enumerate(values):
        if isinstance(value, bool) or not isinstance(value, int):
            raise ValueError("%s[%d] must be an int, got %s" % (name, idx, type(value).__name__))
        if value < 0 or value > MAX_ID:
            raise ValueError("%s[%d] must be within 0..2^32-1, got %d" % (name, idx, value))


def labels(cells):
    """Return one display group id per key cell (0 = indeterminate, blanks unique).

    Each cell contributes [kind, byte_offset, byte_len, width] to meta, where kind
    is 0 blank / 1 text / 2 non-negative integer / 3 indeterminate, and data is the
    UTF-8 concatenation of the row digits. Returns a list of ints within 0..2^32-1.
    """
    _load()
    if not isinstance(cells, (list, tuple)):
        raise ValueError("cells must be a list of key-cell dicts, got %s" % type(cells).__name__)
    # Keep packed metadata and one contiguous byte payload, not four Python
    # list entries and a separately retained bytes object per workbook row.
    meta = array.array("Q")
    data = bytearray()
    for idx, cell in enumerate(cells):
        if not isinstance(cell, dict):
            raise ValueError("cell %d must be a dict, got %s" % (idx, type(cell).__name__))
        try:
            kind, digits, width = cell["kind"], cell["digits"], cell["width"]
        except KeyError as exc:
            raise ValueError("cell %d is missing %r" % (idx, exc.args[0])) from exc
        if kind not in _KIND_CODES:
            raise ValueError("cell %d has unknown kind %r" % (idx, kind))
        if not isinstance(digits, str):
            raise ValueError("cell %d digits must be a str, got %s" % (idx, type(digits).__name__))
        if isinstance(width, bool) or not isinstance(width, int) or width < 0:
            raise ValueError("cell %d width must be a non-negative int, got %r" % (idx, width))
        if kind == "number":
            if not _INTEGER_RE.match(digits):
                raise ValueError(
                    "cell %d number digits must be a decimal integer string, got %r" % (idx, digits))
        elif kind == "text":
            if width != 0:
                raise ValueError("cell %d text width must be 0, got %r" % (idx, width))
        else:  # blank / unknown
            if digits != "" or width != 0:
                raise ValueError(
                    "cell %d kind %r must keep digits empty and width 0" % (idx, kind))
        raw = digits.encode("utf-8")
        meta.extend((_KIND_CODES[kind], len(data), len(raw), width))
        data.extend(raw)
    n = len(cells)
    # Both buffers are private, complete, and pinned by their ctypes views.
    meta_arr = (_u64 * len(meta)).from_buffer(meta)
    data_arr = (_u8 * len(data)).from_buffer(data)
    out = (_u64 * n)()
    _call_checked("keylens_labels_v1", meta_arr, len(meta), data_arr, len(data), out, n)
    result = out[:]
    if max(result, default=0) > MAX_ID:
        idx = next(i for i, v in enumerate(result) if v > MAX_ID)
        raise NativeError(
            "keylens_labels_v1 produced id %d beyond 2^32-1 at cell %d" % (result[idx], idx))
    return result


def stats(ids, nleft):
    """Group statistics for one id array (left rows first, id 0 skipped).

    Returns a dict with matches, extra_rows, duplicate_left, duplicate_right and
    counts: the per-row (left frequency, right frequency) pair of the row's group
    ((0, 0) for id 0 rows).
    """
    _load()
    if not isinstance(ids, (list, tuple)):
        raise ValueError("ids must be a list, got %s" % type(ids).__name__)
    _validate_ids(ids, "ids")
    n = len(ids)
    _check_int(nleft, "nleft")
    if nleft > n:
        raise ValueError("nleft %d exceeds the number of ids %d" % (nleft, n))
    out = (_u64 * (4 + 2 * n))()
    _call_checked("keylens_stats_v1", _pack_u64(ids), n, nleft, out, 4 + 2 * n)
    counts = []
    for idx in range(n):
        left_count = out[4 + 2 * idx]
        right_count = out[5 + 2 * idx]
        if ids[idx] == 0:
            if left_count or right_count:
                raise NativeError("stats gave counts (%d, %d) for id 0 at row %d"
                                  % (left_count, right_count, idx))
        elif idx < nleft:
            if left_count < 1:
                raise NativeError("stats gave left count 0 for left row %d" % idx)
        elif right_count < 1:
            raise NativeError("stats gave right count 0 for right row %d" % idx)
        counts.append((left_count, right_count))
    return {
        "matches": out[0],
        "extra_rows": out[1],
        "duplicate_left": out[2],
        "duplicate_right": out[3],
        "counts": counts,
    }


def diff(a, b, nleft, max_examples):
    """Row pairs equal in a but unequal in b (rows with either id 0 ignored).

    Returns (total, examples) where total is the exact pair count and examples
    holds at most max_examples unique (i, j) pairs with 0 <= i < nleft <= j <
    len(a); the effective cap never exceeds nleft * (len(a) - nleft), the
    maximum number of row pairs, so an oversized cap cannot allocate a huge
    buffer. Neither the totals nor the samples are fully expanded beyond the
    cap.
    """
    _load()
    if not isinstance(a, (list, tuple)) or not isinstance(b, (list, tuple)):
        raise ValueError("a and b must be lists, got %s and %s"
                         % (type(a).__name__, type(b).__name__))
    if len(a) != len(b):
        raise ValueError("a and b must have equal length, got %d and %d" % (len(a), len(b)))
    _validate_ids(a, "a")
    _validate_ids(b, "b")
    n = len(a)
    _check_int(nleft, "nleft")
    if nleft > n:
        raise ValueError("nleft %d exceeds the number of rows %d" % (nleft, n))
    _check_int(max_examples, "max_examples")
    cap = min(max_examples, nleft * (n - nleft))  # never allocate beyond the pair count
    out = (_u64 * (2 + 2 * cap))()
    _call_checked("keylens_diff_v1", _pack_u64(a), n, _pack_u64(b), n, nleft,
                  out, 2 + 2 * cap)
    total = out[0]
    actual = out[1]
    if actual != min(cap, total):
        raise NativeError("diff returned %d examples for total %d (cap %d)"
                          % (actual, total, cap))
    pairs = []
    seen = set()
    for t in range(actual):
        i = out[2 + 2 * t]
        j = out[3 + 2 * t]
        if not (0 <= i < nleft <= j < n):
            raise NativeError("diff example (%d, %d) out of range for n=%d, nleft=%d"
                              % (i, j, n, nleft))
        if (i, j) in seen:
            raise NativeError("diff returned duplicate example (%d, %d)" % (i, j))
        seen.add((i, j))
        pairs.append((i, j))
    return total, pairs


def merge_counts(ids, table_ids, n_sources, join="inner"):
    """Row counts expected vs actual per display group for a multi-table merge.

    `ids` and `table_ids` are equal-length sequences; `table_id` 0..n_sources-1
    addresses a source table and `n_sources` the merged result table. Rows with
    id 0 (indeterminate) are ignored. Returns a dict with expected_rows (sum of
    per-group expected counts), actual_rows, missing_rows (sum of max(expected -
    actual, 0)), extra_rows (sum of max(actual - expected, 0)) and groups: one
    (expected, actual) tuple per display group id 0..M with M = max(ids) (group
    0 is always (0, 0)). A group's expected count is the product of that key's
    frequency across every source table and is 0 when any source lacks the key,
    so blank keys with unique ids never match and result-only rows count extra.
    """
    _load()
    if not isinstance(ids, (list, tuple)) or not isinstance(table_ids, (list, tuple)):
        raise ValueError("ids and table_ids must be lists, got %s and %s"
                         % (type(ids).__name__, type(table_ids).__name__))
    if len(ids) != len(table_ids):
        raise ValueError("ids and table_ids must have equal length, got %d and %d"
                         % (len(ids), len(table_ids)))
    _validate_ids(ids, "ids")
    _check_int(n_sources, "n_sources")
    if n_sources < 1:
        raise ValueError("n_sources must be >= 1, got %d" % n_sources)
    if join in ("left_anti", "right_anti") and n_sources < 2:
        raise ValueError("anti joins require at least two source tables")
    if n_sources > MAX_ID:
        raise ValueError("n_sources must be <= 2^32-1, got %d" % n_sources)
    for idx, value in enumerate(table_ids):
        if isinstance(value, bool) or not isinstance(value, int):
            raise ValueError("table_ids[%d] must be an int, got %s"
                             % (idx, type(value).__name__))
        if value < 0 or value > n_sources:
            raise ValueError("table_ids[%d] must be within 0..n_sources (%d), got %d"
                             % (idx, n_sources, value))
    join_codes = {"inner": 0, "left": 1, "right": 2, "outer": 3,
                  "left_anti": 4, "right_anti": 5}
    if join not in join_codes:
        raise ValueError("unsupported join %r" % (join,))
    n = len(ids)
    m = max(ids, default=0)
    size = 4 + 2 * (m + 1)
    out = (_u64 * size)()
    if join == "inner":
        _call_checked("keylens_merge_counts_v1", _pack_u64(ids), n, _pack_u64(table_ids), n,
                      n_sources, out, size)
    else:
        _call_checked("keylens_merge_counts_v2", _pack_u64(ids), n, _pack_u64(table_ids), n,
                      n_sources, join_codes[join], out, size)
    if out[4] or out[5]:
        raise NativeError("merge_counts must return groups starting with (0, 0), got %r"
                          % ([(out[4], out[5])],))
    groups = [(0, 0)]
    sum_expected = sum_actual = sum_missing = sum_extra = 0
    # Validate the native totals with Python's unbounded integers in the same
    # pass that materializes the public result, rather than four extra scans.
    for k in range(6, size, 2):
        expected, actual = out[k], out[k + 1]
        groups.append((expected, actual))
        sum_expected += expected
        sum_actual += actual
        if expected > actual:
            sum_missing += expected - actual
        else:
            sum_extra += actual - expected
    headers = (out[0], out[1], out[2], out[3])
    expected_headers = (sum_expected, sum_actual, sum_missing, sum_extra)
    if headers != expected_headers:
        raise NativeError("merge_counts headers %r disagree with groups %r"
                          % (headers, expected_headers))
    return {
        "expected_rows": out[0],
        "actual_rows": out[1],
        "missing_rows": out[2],
        "extra_rows": out[3],
        "groups": groups,
    }


def impact(display, mode, weights, nleft):
    """Compute weighted INNER-join totals and triples of per-left contributions."""
    n = len(display)
    if len(mode) != n or len(weights) != n:
        raise ValueError("impact columns must have equal lengths")
    _check_int(nleft, "nleft")
    if nleft > n:
        raise ValueError("nleft exceeds impact row count")
    for label, ids in (("display", display), ("mode", mode)):
        _validate_ids(ids, label)
        if 0 in ids:
            raise ValueError("impact requires determinate positive group ids")
    for value in weights:
        _check_int(value, "weight")
        if value > 0xFFFFFFFFFFFFFFFF:
            raise ValueError("impact weight exceeds unsigned 64-bit range")
    size = 6 + 3 * nleft
    out = (_u64 * size)()
    _call_checked("keylens_impact_v1", _pack_u64(display), n, _pack_u64(mode), n,
                  _pack_u64(weights), n, nleft, out, size)
    expected, imported, common, false, missed, gross = out[:6]
    rows = list(zip(out[6::3], out[7::3], out[8::3]))
    # Verify internal consistency before exposing any monetary total. This is
    # contract validation, not a Python implementation of the weighted join.
    if (any(c > min(e, i) for e, i, c in rows)
            or (sum(row[0] for row in rows), sum(row[1] for row in rows),
                sum(row[2] for row in rows)) != (expected, imported, common)
            or common > min(expected, imported)
            or false != imported - common or missed != expected - common
            or gross != false + missed):
        raise NativeError("keylens_impact_v1 returned inconsistent monetary totals")
    return (expected, imported, common, false, missed, gross), rows


def is_available():
    """True when _libkeylens.so exists, loads, and reports the expected ABI."""
    try:
        _load()
        return True
    except (FileNotFoundError, NativeError):
        return False
