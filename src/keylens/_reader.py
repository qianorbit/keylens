"""keylens._reader — read left/right .xlsx key columns with openpyxl evidence and pandas import modes.

read_inputs(left, right, key, left_sheet, right_sheet, *, left_measure=None,
            right_measure=None) -> (cells, nleft, modes, errors)

cells  : one dict per KEY cell, left file first then right, each ascending source row.
nleft  : number of kept left rows.
modes  : {default:[...], str:[...]} for each usable mode; cross-table group ids in cells
         order; 0 always means a pandas null, positive ints group equivalent keys shared
         across the two files; original value types are preserved. Composite nulls group
  by the complete tuple; their evidence flags the modes with a missing component.
errors : mode name -> error string for modes whose pandas parse/merge failed.

Contract (local .xlsx, first row = header, one or more same-named key columns):
* left_sheet/right_sheet: a sheet name (str) or a 0-based sheet index (int).
* Excel rows align to pandas rows BEFORE filtering: with header=0 the data row at pandas
  index i is Excel row i+2. All-empty rows are dropped; rows whose key cell is empty but
  carry other data are kept (their key groups to 0). A header with no data rows yields
  zero cells.
* openpyxl records the evidence; pandas.read_excel supplies imported values for the
  default mode and, with dtype=str forced, for the str mode.
* Optional left_measure/right_measure names select one source measure column on
  the corresponding side, read in the same evidence pass and row order as the
  key. Its raw cell value and source metadata are attached as "_measure". No
  display formatting, formula evaluation or numeric interpretation is attempted.

Errors:
* Structural problems raise directly: a non-string/path-like or non-.xlsx path, a missing
  or invalid sheet, a missing or duplicated key header, and a corrupt/unopenable workbook
  (BadZipFile etc. wrapped as ValueError) all raise ValueError; a missing input file raises
  FileNotFoundError. Row misalignment raises _RowMisalignmentError (a ValueError subclass).
* Only a specific mode's pandas parse/merge failure is recorded in errors[mode]; the other
  mode still succeeds. A merge of incompatible key dtypes (e.g. datetime vs object, int vs
  non-numeric text) fails that mode.

kind is one of blank/text/number/unknown (every unknown cell carries a risk):
* blank   empty cell (None or "").
* text    a string cell without a text-changing format; digits keeps the text verbatim.
* number  a non-negative, integer-valued number with <=15 significant digits and a
          General or pure-zero-mask format; digits is the decimal integer string and
          width the length of the pure-zero mask (0 for General).
* unknown dates, formulas, error cells (data_type 'e'), booleans, negative/decimal
          numbers, numbers over 15 digits, numbers with complex formats, merged-range
          cells, and any unrecognized cell type.

risk: EXCEL_ERROR / FORMULA / DATE_RISK / PRECISION_RISK / UNSUPPORTED_FORMAT /
MERGED_CELL (never None when kind is unknown).
"""
from __future__ import annotations

import datetime as _dt
import json
import math
import os
from dataclasses import dataclass
from functools import lru_cache

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

__all__ = ["read_inputs", "prepare_input", "read_prepared"]

MODES = ("default", "str")
_MAX_SIG_DIGITS = 15


class _RowMisalignmentError(ValueError):
    """pandas rows cannot be aligned to the openpyxl used range."""


def _is_blank(value) -> bool:
    return value is None or (isinstance(value, str) and value == "")


def _json_safe(value):
    """Convert a pandas/openpyxl value to a strict-JSON-safe Python value."""
    if value is None or value is pd.NaT or value is pd.NA:
        return None
    if isinstance(value, bool):
        return value
    if isinstance(value, (_dt.datetime, _dt.date, _dt.time)):
        return value.isoformat()
    if isinstance(value, _dt.timedelta):
        return str(value)
    if hasattr(value, "item"):  # numpy / pandas scalar
        try:
            inner = value.item()
        except Exception:
            return str(value)
        return None if inner is None else _json_safe(inner)
    if isinstance(value, float):
        return value if math.isfinite(value) else None  # NaN / inf -> None
    if isinstance(value, (str, int)):
        return value
    try:  # pandas NA / NaT
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    return str(value)  # exotic objects (e.g. formula objects)


def _sig_digits(value) -> int:
    return len(str(abs(int(value))))


@lru_cache(maxsize=256)
def _text_format_preserves_key(fmt):
    """Hidden/custom text sections aren't raw display keys (Excel number formats).

    Do not split quoted/escaped semicolons or treat escaped @ as a placeholder.
    Unknown text decorations are deliberately sent for review, not rendered.
    """
    if not fmt or fmt in ("General", "@"):
        return True
    parts = [""]
    quoted = False
    escaped = False
    for char in fmt:
        if escaped:
            parts[-1] += "~"  # literal; not a separator/placeholder
            escaped = False
        elif not quoted and char in ("\\", "_", "*"):
            parts[-1] += "~"
            escaped = True
        elif char == '"':
            quoted = not quoted
            parts[-1] += "~"
        elif char == ";" and not quoted:
            parts.append("")
        else:
            parts[-1] += "~" if quoted else char
    if quoted or escaped or len(parts) > 4:
        return False
    if len(parts) == 4 or any("@" in part for part in parts):
        return parts[-1] == "@" and not any("@" in p for p in parts[:-1])
    return True


def _classify(value, data_type, number_format, in_merged):
    """Return (kind, digits, width, risk); kind unknown always carries a risk."""
    if in_merged:
        return "unknown", "", 0, "MERGED_CELL"
    if _is_blank(value):
        return "blank", "", 0, None
    if data_type == "e":
        return "unknown", "", 0, "EXCEL_ERROR"
    if data_type == "f":
        return "unknown", "", 0, "FORMULA"
    if data_type == "d" or isinstance(value, (_dt.datetime, _dt.date, _dt.time)):
        return "unknown", "", 0, "DATE_RISK"
    if isinstance(value, bool):
        return "unknown", "", 0, "UNSUPPORTED_FORMAT"
    if isinstance(value, str):
        if not _text_format_preserves_key(number_format):
            return "unknown", "", 0, "UNSUPPORTED_FORMAT"
        return "text", value, 0, None
    if isinstance(value, (int, float)):
        integer_valued = isinstance(value, int) or (isinstance(value, float) and value.is_integer())
        if not integer_valued or value < 0:
            return "unknown", "", 0, "UNSUPPORTED_FORMAT"
        if _sig_digits(value) > _MAX_SIG_DIGITS:
            return "unknown", "", 0, "PRECISION_RISK"
        fmt = number_format or "General"
        if fmt in ("General", ""):
            return "number", str(int(value)), 0, None
        if fmt and set(fmt) == {"0"}:
            return "number", str(int(value)), len(fmt), None
        return "unknown", "", 0, "UNSUPPORTED_FORMAT"
    return "unknown", "", 0, "UNSUPPORTED_FORMAT"


def _check_input_path(path):
    if not isinstance(path, (str, os.PathLike)):
        raise ValueError("input path must be a string or path-like, got %s" % type(path).__name__)
    if not os.path.isfile(path):
        raise FileNotFoundError("input file not found: %s" % (path,))
    if not os.path.basename(str(path)).lower().endswith(".xlsx"):
        raise ValueError("input file must be a .xlsx workbook: %s" % os.path.basename(str(path)))


def _resolve_sheet(wb, sheet, fname):
    if isinstance(sheet, str):
        if sheet in wb.sheetnames:
            return wb[sheet]
        raise ValueError("sheet '%s' not found in %s; available: %s" % (sheet, fname, list(wb.sheetnames)))
    if isinstance(sheet, int) and not isinstance(sheet, bool):
        if 0 <= sheet < len(wb.worksheets):
            return wb.worksheets[sheet]
        raise ValueError("sheet index %d out of range in %s (0..%d)" % (sheet, fname, len(wb.worksheets) - 1))
    raise ValueError("sheet must be a str name or an int index, got %s in %s" % (type(sheet).__name__, fname))


def _sheet_layout(ws):
    """Scan populated cells, not the potentially enormous formatted rectangle.

    A normal openpyxl worksheet is already stored as a sparse mapping; unlike
    iter_rows(), visiting that mapping does not instantiate cells for each hole.
    Do this before asking ws.cell() for any missing key or projected column.
    """
    headers, rows = {}, set()
    for (r, c), cell in ws._cells.items():
        if not _is_blank(cell.value):
            if r == 1:
                headers[c] = cell.value
            else:
                rows.add(r)
    header = [headers.get(c) for c in range(1, max(headers, default=0) + 1)]
    anchors = {(rng.min_row, rng.min_col) for rng in ws.merged_cells.ranges}
    return header, sorted(rows), anchors


def _key_row(ws, r, key_cols, header, merged_anchors, fname):
    parts = []
    for col in key_cols:
        cell = ws.cell(r, col)
        merged = isinstance(cell, MergedCell) or (r, col) in merged_anchors
        kind, digits, width, risk = _classify(cell.value, cell.data_type,
                                              cell.number_format, merged)
        parts.append({
            "column": str(header[col - 1]), "coordinate": cell.coordinate,
            "value": _json_safe(cell.value), "kind": kind, "digits": digits,
            "width": width, "risk": risk, "data_type": cell.data_type,
            "number_format": cell.number_format,
        })
    first = parts[0]
    record = {k: v for k, v in first.items() if k != "column"}
    record.update(file=fname, sheet=ws.title, components=parts)
    if len(parts) > 1:
        kinds = {p["kind"] for p in parts}
        kind = "unknown" if "unknown" in kinds else "blank" if "blank" in kinds else "text"
        shown = [p["digits"].zfill(p["width"]) if p["kind"] == "number"
                 else p["digits"] if p["kind"] == "text" else None for p in parts]
        value = json.dumps(shown, ensure_ascii=False, separators=(",", ":"))
        record.update(kind=kind, risk=next((p["risk"] for p in parts if p["risk"]), None),
                      coordinate="+".join(p["coordinate"] for p in parts), value=value,
                      digits=value if kind == "text" else "", width=0)
    return record


def _header_column(header, name, ws, fname):
    """Resolve the exact source header before pandas can rename duplicates."""
    matches = [idx for idx, val in enumerate(header, start=1)
               if val is not None and str(val) == name]
    if not matches:
        raise ValueError("column '%s' not found in the header row of sheet '%s' in %s" % (name, ws.title, fname))
    if len(matches) > 1:
        raise ValueError("header column '%s' is duplicated in sheet '%s' of %s" % (name, ws.title, fname))
    return matches[0]


def _measure_evidence(ws, r, col, header, anchors, fname):
    """Observe, never interpret, the source measure associated with this key row."""
    cell = ws.cell(r, col)
    return {
        "column": str(header[col - 1]),
        "coordinate": cell.coordinate,
        "value": _json_safe(cell.value),
        "data_type": cell.data_type,
        "number_format": cell.number_format,
        "merged": isinstance(cell, MergedCell) or (r, col) in anchors,
        "file": fname,
        "sheet": ws.title,
    }


def _read_evidence(path, sheet, key, measure=None):
    """openpyxl evidence pass. Returns {cells, kept_rows, last_nonempty}; raises ValueError."""
    fname = os.path.basename(str(path))
    try:
        wb = load_workbook(path, data_only=False)
    except FileNotFoundError:
        raise
    except Exception as exc:  # BadZipFile / corrupt / unsupported -> ValueError
        raise ValueError("cannot open %s as an .xlsx workbook: %s: %s" % (fname, type(exc).__name__, exc)) from exc
    try:
        ws = _resolve_sheet(wb, sheet, fname)
        header, kept_rows, anchors = _sheet_layout(ws)
        keys = key if isinstance(key, (tuple, list)) else (key,)
        key_cols = [_header_column(header, name, ws, fname) for name in keys]
        measure_col = _header_column(header, measure, ws, fname) if measure is not None else None

        cells = []
        for r in kept_rows:
            record = _key_row(ws, r, key_cols, header, anchors, fname)
            record["imported"] = {m: None for m in MODES}
            if measure_col is not None:
                record["_measure"] = _measure_evidence(ws, r, measure_col, header, anchors, fname)
            cells.append(record)
        return {"cells": cells, "kept_rows": kept_rows, "key_cols": key_cols,
                "last_nonempty": kept_rows[-1] if kept_rows else 1}
    finally:
        wb.close()


def _read_mode_values(path, sheet, key, mode, kept_rows, last_nonempty, key_cols, *, excel=None):
    """pandas read for one mode. Returns the kept key Series (dtype preserved)."""
    fname = os.path.basename(str(path))
    if mode not in MODES:
        raise ValueError("unknown mode '%s'" % mode)
    # Ignore trailing styles but not actual rows, including those with blank keys.
    opts = {"sheet_name": sheet, "nrows": last_nonempty - 1,
            "dtype": str if mode == "str" else None}
    df = pd.read_excel(path, **opts) if excel is None else excel.parse(**opts)
    keys = key if isinstance(key, (tuple, list)) else (key,)
    if len(df) < last_nonempty - 1:
        raise _RowMisalignmentError("row misalignment in %s (mode '%s'): pandas produced %d rows but the sheet uses %d"
                                    % (fname, mode, len(df), last_nonempty - 1))
    kept_idx = [r - 2 for r in kept_rows]
    # Position is resolved against the exact source header, before pandas renaming
    # (e.g. a numeric Excel header can legally be requested by its string name).
    frame = df.iloc[kept_idx, [c - 1 for c in key_cols]].reset_index(drop=True)
    frame.columns = list(keys)
    return frame if len(keys) > 1 else frame.iloc[:, 0]


# The pandas 2.x merge compatibility gate explicitly continues when two
# non-categorical dtypes are equal. Restrict the fast path to these concrete
# NumPy dtypes produced by Excel inference, never heterogeneous objects,
# extension arrays, coercions, or different dtypes.
_MERGE_SAFE_DTYPES = frozenset(np.dtype(name) for name in (
    "bool", "int64", "uint64", "float64", "datetime64[ns]", "timedelta64[ns]",
))


def _same_primitive_dtype(left, right):
    return isinstance(left, np.dtype) and left in _MERGE_SAFE_DTYPES and left == right


def _skip_merge_gate(left, right):
    if isinstance(left, pd.DataFrame):
        return (isinstance(right, pd.DataFrame) and left.columns.equals(right.columns)
                and all(_same_primitive_dtype(a, b) for a, b in zip(left.dtypes, right.dtypes)))
    return isinstance(right, pd.Series) and _same_primitive_dtype(left.dtype, right.dtype)


def _group_ids(left_series, right_series, *, skip_gate=None):
    """Check pandas dtype compatibility, then factorize the combined pair."""
    if skip_gate is None:
        skip_gate = _skip_merge_gate(left_series, right_series)
    if isinstance(left_series, pd.DataFrame):
        keys = list(left_series.columns)
        if not skip_gate:
            left_reps = left_series.drop_duplicates()
            right_reps = right_series.drop_duplicates()
            left_reps.merge(right_reps, on=keys, how="inner", sort=False)
        combined = pd.concat([left_series, right_series], ignore_index=True)
        tuples = [tuple(None if pd.isna(v) else v for v in row) for row in combined.itertuples(index=False, name=None)]
        codes, _uniques = pd.factorize(pd.Series(tuples, dtype=object))
        return [int(code) + 1 if code >= 0 else 0 for code in codes.tolist()]
    if not skip_gate:
        left_reps = left_series.drop_duplicates().to_frame(name="_key")
        right_reps = right_series.drop_duplicates().to_frame(name="_key")
        # Preserve pandas' actual coercion, warnings and failures for every
        # dtype combination not proven compatible above.
        left_reps.merge(right_reps, on="_key", how="inner", sort=False)
    combined = pd.concat([left_series, right_series], ignore_index=True)
    codes, _uniques = pd.factorize(combined)
    return [int(code) + 1 if code >= 0 else 0 for code in codes.tolist()]


def _key_names(key):
    keys = key if isinstance(key, (tuple, list)) else (key,)
    if not keys or any(not isinstance(name, str) or not name.strip() for name in keys) or len(set(keys)) != len(keys):
        raise ValueError("key must be a non-empty string or unique sequence of non-empty strings")
    return tuple(keys)


def _check_measure(name, label):
    if name is not None and (not isinstance(name, str) or not name.strip()):
        raise ValueError("%s must be a non-empty column name or None" % label)


@dataclass(frozen=True)
class _ModeFailure:
    """A deferred parse failure without a traceback retaining workbook memory."""

    name: str
    message: str
    misalignment: bool

    @classmethod
    def from_exception(cls, exc):
        return cls(type(exc).__name__, str(exc), isinstance(exc, _RowMisalignmentError))

    def describe(self, mode):
        return "mode '%s' failed: %s: %s" % (mode, self.name, self.message)


@dataclass(frozen=True)
class _ModeValues:
    # Private, read-only-by-convention pandas objects; group IDs are never
    # cached across pairs, since pandas dtype compatibility is pair-specific.
    values: object
    imported: tuple
    nulls: tuple
    exact_strings: tuple
    composite_keys: tuple | None


@dataclass(frozen=True)
class _PreparedInput:
    """Call-local projection. Never cache on disk or across public calls."""

    keys: tuple
    cells: tuple
    modes: dict


def _exact_string_column(series):
    # Object dtype alone is not a proof: it may contain numbers, missing
    # sentinels, or arbitrary objects. Check the original raw values once,
    # never their JSON-safe projections. Only exact built-in str qualify.
    return (series.dtype == np.dtype("object") and len(series) > 0
            and all(type(value) is str for value in series))


def _mode_projection(vals):
    if isinstance(vals, pd.DataFrame):
        imported, nulls, raw_keys = [], [], []
        exact = tuple(_exact_string_column(vals.iloc[:, i]) for i in range(len(vals.columns)))
        keep_keys = all(text or (isinstance(d, np.dtype) and d in _MERGE_SAFE_DTYPES)
                        for d, text in zip(vals.dtypes, exact))
        for parts in vals.itertuples(index=False, name=None):
            imported.append(tuple(_json_safe(v) for v in parts))
            normalized = tuple(None if pd.isna(v) else v for v in parts)
            if keep_keys:
                raw_keys.append(normalized)
            nulls.append(any(v is None for v in normalized))
        return _ModeValues(vals, tuple(imported), tuple(nulls), exact,
                           tuple(raw_keys) if keep_keys else None)
    return _ModeValues(vals, tuple(_json_safe(v) for v in vals), (), (_exact_string_column(vals),), None)


def _prepared_skip_gate(left, right):
    """Only mutually proven equal primitive or exact-string columns qualify."""
    a, b = left.values, right.values
    if isinstance(a, pd.DataFrame):
        if not isinstance(b, pd.DataFrame) or not a.columns.equals(b.columns):
            return False
        ad, bd = tuple(a.dtypes), tuple(b.dtypes)
    elif isinstance(a, pd.Series) and isinstance(b, pd.Series):
        ad, bd = (a.dtype,), (b.dtype,)
    else:
        return False
    return all(
        _same_primitive_dtype(x, y)
        or (x == y == np.dtype("object") and ls and rs)
        for x, y, ls, rs in zip(ad, bd, left.exact_strings, right.exact_strings)
    )


def _prepared_group_ids(left, right):
    skip = _prepared_skip_gate(left, right)
    if skip and left.composite_keys is not None and right.composite_keys is not None:
        # Exact same concrete dtypes imply no pair-specific concat coercion.
        # Normalize the source row tuples once during preparation, then
        # factorize the two original row sequences in their combined order.
        combined = pd.Series(left.composite_keys + right.composite_keys, dtype=object)
        codes, _uniques = pd.factorize(combined)
        return [int(code) + 1 if code >= 0 else 0 for code in codes.tolist()]
    # Mixed/extension/incompatible dtypes still require pandas concat and
    # normalization after its pair-specific type coercion.
    return _group_ids(left.values, right.values, skip_gate=skip)


def _prepare_modes(path, sheet, keys, info):
    outcomes = {}
    try:
        # Reuse the same open pandas workbook across both independent import
        # modes. Each mode still performs its own dtype inference.
        with pd.ExcelFile(path) as excel:
            for mode in MODES:
                try:
                    vals = _read_mode_values(path, sheet, keys, mode, info["kept_rows"],
                                             info["last_nonempty"], info["key_cols"], excel=excel)
                    outcomes[mode] = _mode_projection(vals)
                except Exception as exc:
                    outcomes[mode] = _ModeFailure.from_exception(exc)
    except Exception as exc:
        failure = _ModeFailure.from_exception(exc)
        for mode in MODES:
            outcomes.setdefault(mode, failure)
    return _PreparedInput(keys, tuple(info["cells"]), outcomes)


def prepare_input(path, sheet, key, measure=None):
    """Prepare a single workbook/sheet for repeated pair comparisons.

    Structural errors raise during the source evidence pass. Parse errors are
    captured for later pair-specific evaluation, just like read_inputs. This
    object is private to one operation, not a persistent cache of a mutable file.
    """
    keys = _key_names(key)
    _check_measure(measure, "measure")
    _check_input_path(path)
    return _prepare_modes(path, sheet, keys, _read_evidence(path, sheet, keys, measure))


def _clone_cell(cell):
    # All openpyxl/pandas evidence values in this structure are strict JSON
    # primitives. Detach every nested mutable container before exposing a pair.
    copy = dict(cell)
    copy["components"] = [dict(part) for part in cell["components"]]
    copy["imported"] = {m: None for m in MODES}
    if "_measure" in cell:
        copy["_measure"] = dict(cell["_measure"])
    return copy


def _attach_mode(rows, projection, mode):
    if projection.nulls:
        for cell, parts, missing in zip(rows, projection.imported, projection.nulls):
            cell["imported"][mode] = list(parts)
            if missing:
                cell.setdefault("_null_modes", []).append(mode)
    else:
        for cell, value in zip(rows, projection.imported):
            cell["imported"][mode] = value


def _read_pair(left, right, *, detach):
    # One-shot read_inputs owns both fresh preparations exclusively, so it
    # can avoid cloning their evidence. Reused inputs always detach records.
    if detach:
        rows = ([_clone_cell(cell) for cell in left.cells],
                [_clone_cell(cell) for cell in right.cells])
    else:
        rows = (list(left.cells), list(right.cells))
    modes, errors = {}, {}
    for mode in MODES:
        a, b = left.modes[mode], right.modes[mode]
        # Preserve the old left-before-right mode error priority. A failed
        # parse leaves both sides' imported evidence unset for that mode.
        failure = a if isinstance(a, _ModeFailure) else b if isinstance(b, _ModeFailure) else None
        if failure is not None:
            if failure.misalignment:
                raise _RowMisalignmentError(failure.message)
            errors[mode] = failure.describe(mode)
            continue
        try:
            _attach_mode(rows[0], a, mode)
            _attach_mode(rows[1], b, mode)
            modes[mode] = _prepared_group_ids(a, b)
        except _RowMisalignmentError:
            raise
        except Exception as exc:
            errors[mode] = _ModeFailure.from_exception(exc).describe(mode)
    return rows[0] + rows[1], len(rows[0]), modes, errors


def read_prepared(left, right, key):
    """Rebuild one pair from prepared inputs as fresh legacy reader records."""
    keys = _key_names(key)
    if left.keys != keys or right.keys != keys:
        raise ValueError("prepared input keys do not match requested keys")
    return _read_pair(left, right, detach=True)


def read_inputs(left, right, key, left_sheet, right_sheet, *, left_measure=None,
                right_measure=None):
    """Read both workbooks and return (cells, nleft, modes, errors).

    Measure column names are optional per side. When supplied, every kept key
    row on that side has the exact source measure cell in its "_measure" field.
    The measure does not affect pandas key grouping or which rows are kept.
    """
    keys = _key_names(key)
    _check_measure(left_measure, "left_measure")
    _check_measure(right_measure, "right_measure")

    # Structural evidence errors retain priority over per-mode errors on
    # either side. No reusable objects escape this single-pair operation.
    _check_input_path(left)
    left_info = _read_evidence(left, left_sheet, keys, left_measure)
    _check_input_path(right)
    right_info = _read_evidence(right, right_sheet, keys, right_measure)
    return _read_pair(_prepare_modes(left, left_sheet, keys, left_info),
                      _prepare_modes(right, right_sheet, keys, right_info), detach=False)
