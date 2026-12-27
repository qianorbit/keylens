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
from functools import lru_cache

import pandas as pd
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell

__all__ = ["read_inputs"]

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


def _read_mode_values(path, sheet, key, mode, kept_rows, last_nonempty, key_cols):
    """pandas read for one mode. Returns the kept key Series (dtype preserved)."""
    fname = os.path.basename(str(path))
    if mode not in MODES:
        raise ValueError("unknown mode '%s'" % mode)
    # Ignore trailing styles but not actual rows, including those with blank keys.
    df = pd.read_excel(path, sheet_name=sheet, nrows=last_nonempty - 1,
                       dtype=str if mode == "str" else None)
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


def _group_ids(left_series, right_series):
    """Real pd.merge compatibility gate, then shared cross-table numbering via factorize."""
    if isinstance(left_series, pd.DataFrame):
        keys = list(left_series.columns)
        left_reps = left_series.drop_duplicates()
        right_reps = right_series.drop_duplicates()
        left_reps.merge(right_reps, on=keys, how="inner", sort=False)
        combined = pd.concat([left_series, right_series], ignore_index=True)
        tuples = [tuple(None if pd.isna(v) else v for v in row) for row in combined.itertuples(index=False, name=None)]
        codes, _uniques = pd.factorize(pd.Series(tuples, dtype=object))
        return [int(code) + 1 if code >= 0 else 0 for code in codes.tolist()]
    left_reps = left_series.drop_duplicates().to_frame(name="_key")
    right_reps = right_series.drop_duplicates().to_frame(name="_key")
    # Real merge: raises ValueError for incompatible key dtypes (datetime vs object,
    # int vs non-numeric text, ...), failing the mode. Result intentionally not saved.
    left_reps.merge(right_reps, on="_key", how="inner", sort=False)
    combined = pd.concat([left_series, right_series], ignore_index=True)
    codes, _uniques = pd.factorize(combined)
    return [int(code) + 1 if code >= 0 else 0 for code in codes.tolist()]


def read_inputs(left, right, key, left_sheet, right_sheet, *, left_measure=None,
                right_measure=None):
    """Read both workbooks and return (cells, nleft, modes, errors).

    Measure column names are optional per side. When supplied, every kept key
    row on that side has the exact source measure cell in its "_measure" field.
    The measure does not affect pandas key grouping or which rows are kept.
    """
    keys = key if isinstance(key, (tuple, list)) else (key,)
    if not keys or any(not isinstance(name, str) or not name.strip() for name in keys) or len(set(keys)) != len(keys):
        raise ValueError("key must be a non-empty string or unique sequence of non-empty strings")
    key = keys[0] if isinstance(key, str) else tuple(keys)

    measures = {"left": left_measure, "right": right_measure}
    for side, name in measures.items():
        if name is not None and (not isinstance(name, str) or not name.strip()):
            raise ValueError("%s_measure must be a non-empty column name or None" % side)

    sides = (("left", left, left_sheet), ("right", right, right_sheet))
    info = {}
    for side, path, sheet in sides:
        _check_input_path(path)
        info[side] = _read_evidence(path, sheet, key, measures[side])

    cells = []
    nleft = 0
    for side, _p, _s in sides:
        cells.extend(info[side]["cells"])
        if side == "left":
            nleft = len(info[side]["cells"])

    modes = {}
    errors = {}
    for mode in MODES:
        try:
            side_values = {}
            for side, path, sheet in sides:
                side_values[side] = _read_mode_values(path, sheet, key, mode,
                                                      info[side]["kept_rows"], info[side]["last_nonempty"],
                                                      info[side]["key_cols"])
            for side, _p, _s in sides:
                vals = side_values[side]
                rows = info[side]["cells"]
                if isinstance(vals, pd.DataFrame):
                    for cell, parts in zip(rows, vals.itertuples(index=False, name=None)):
                        cell["imported"][mode] = [_json_safe(v) for v in parts]
                        if any(pd.isna(v) for v in parts):
                            cell.setdefault("_null_modes", []).append(mode)
                else:
                    for cell, value in zip(rows, vals):
                        cell["imported"][mode] = _json_safe(value)
            modes[mode] = _group_ids(side_values["left"], side_values["right"])
        except _RowMisalignmentError:
            raise
        except Exception as exc:
            errors[mode] = "mode '%s' failed: %s: %s" % (mode, type(exc).__name__, exc)

    return cells, nleft, modes, errors
