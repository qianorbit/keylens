"""keylens._reader — read left/right .xlsx key columns with openpyxl evidence and pandas import modes.

read_inputs(left, right, key, left_sheet, right_sheet) -> (cells, nleft, modes, errors)

cells  : one dict per KEY cell, left file first then right, each ascending source row.
nleft  : number of kept left rows.
modes  : {default:[...], str:[...]} for each usable mode; cross-table group ids in cells
         order; 0 always means a pandas null, positive ints group equivalent keys shared
         across the two files; original value types are preserved.
errors : mode name -> error string for modes whose pandas parse/merge failed.

Contract (local .xlsx, first row = header, one same-named key column):
* left_sheet/right_sheet: a sheet name (str) or a 0-based sheet index (int).
* Excel rows align to pandas rows BEFORE filtering: with header=0 the data row at pandas
  index i is Excel row i+2. All-empty rows are dropped; rows whose key cell is empty but
  carry other data are kept (their key groups to 0). A header with no data rows yields
  zero cells.
* openpyxl records the evidence; pandas.read_excel supplies imported values for the
  default mode and, with dtype=str forced, for the str mode.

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
* text    a string cell; digits keeps the text verbatim.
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

import pandas as pd
from openpyxl import load_workbook

__all__ = ["read_inputs"]

MODES = ("default", "str")
_MAX_SIG_DIGITS = 15


class _RowMisalignmentError(ValueError):
    """pandas rows cannot be aligned to the openpyxl used range."""


def _is_blank(value) -> bool:
    return value is None or (isinstance(value, str) and value == "")


def _json_safe(value):
    """Convert a pandas/openpyxl value to a strict-JSON-safe Python value."""
    if value is None:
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


def _read_evidence(path, sheet, key):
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
        header = [c.value for c in ws[1]] if ws.max_row >= 1 else []
        keys = key if isinstance(key, (tuple, list)) else (key,)
        key_cols = []
        for name in keys:
            matches = [idx for idx, val in enumerate(header, start=1)
                       if val is not None and str(val) == name]
            if not matches:
                raise ValueError("column '%s' not found in the header row of sheet '%s' in %s" % (name, ws.title, fname))
            if len(matches) > 1:
                raise ValueError("header column '%s' is duplicated in sheet '%s' of %s" % (name, ws.title, fname))
            key_cols.append(matches[0])

        last_nonempty = 0
        empty_rows = set()
        for row in ws.iter_rows():
            r = row[0].row
            if any(not _is_blank(c.value) for c in row):
                if r > last_nonempty:
                    last_nonempty = r
            else:
                empty_rows.add(r)

        kept_rows = [r for r in range(2, last_nonempty + 1) if r not in empty_rows]
        merged_ranges = list(ws.merged_cells.ranges)
        cells = []
        for r in kept_rows:
            component_cells = []
            for key_col in key_cols:
                part = ws.cell(row=r, column=key_col)
                part_coord = part.coordinate
                part_merged = any(part_coord in rng for rng in merged_ranges)
                pkind, pdigits, pwidth, prisk = _classify(
                    part.value, part.data_type, part.number_format, part_merged)
                component_cells.append({
                    "column": str(header[key_col - 1]), "coordinate": part_coord,
                    "value": _json_safe(part.value), "kind": pkind,
                    "digits": pdigits, "width": pwidth, "risk": prisk,
                    "data_type": part.data_type, "number_format": part.number_format,
                })
            cell = ws.cell(row=r, column=key_cols[0])
            coord = cell.coordinate if len(key_cols) == 1 else "+".join(p["coordinate"] for p in component_cells)
            if len(component_cells) == 1:
                kind, digits, width, risk = (component_cells[0]["kind"],
                    component_cells[0]["digits"], component_cells[0]["width"],
                    component_cells[0]["risk"])
                value = component_cells[0]["value"]
            else:
                kinds = [p["kind"] for p in component_cells]
                kind = "unknown" if "unknown" in kinds else ("blank" if "blank" in kinds else "text")
                risk = next((p["risk"] for p in component_cells if p["risk"]), None)
                shown = [p["digits"].zfill(p["width"]) if p["kind"] == "number" and p["width"] else p["digits"] if p["kind"] in ("number", "text") else None for p in component_cells]
                value = json.dumps(shown, ensure_ascii=False, separators=(",", ":"))
                digits, width = (value, 0) if kind == "text" else ("", 0)
            cells.append({
                "file": fname,
                "sheet": ws.title,
                "coordinate": coord,
                "value": value,
                "data_type": cell.data_type,
                "number_format": cell.number_format,
                "kind": kind,
                "digits": digits,
                "width": width,
                "risk": risk,
                "components": component_cells,
                "imported": {m: None for m in MODES},
            })
        return {"cells": cells, "kept_rows": kept_rows, "last_nonempty": last_nonempty}
    finally:
        wb.close()


def _read_mode_values(path, sheet, key, mode, kept_rows, last_nonempty):
    """pandas read for one mode. Returns the kept key Series (dtype preserved)."""
    fname = os.path.basename(str(path))
    if mode == "default":
        df = pd.read_excel(path, sheet_name=sheet)
    elif mode == "str":
        df = pd.read_excel(path, sheet_name=sheet, dtype=str)
    else:
        raise ValueError("unknown mode '%s'" % mode)
    keys = key if isinstance(key, (tuple, list)) else (key,)
    missing = [name for name in keys if name not in df.columns]
    if missing:
        raise ValueError("column(s) %r missing when pandas read %s (mode '%s')" % (missing, fname, mode))
    if len(df) < last_nonempty - 1:
        raise _RowMisalignmentError("row misalignment in %s (mode '%s'): pandas produced %d rows but the sheet uses %d"
                                    % (fname, mode, len(df), last_nonempty - 1))
    kept_idx = [r - 2 for r in kept_rows]
    return df[list(keys)].iloc[kept_idx].reset_index(drop=True) if len(keys) > 1 else df[keys[0]].iloc[kept_idx].reset_index(drop=True)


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


def read_inputs(left, right, key, left_sheet, right_sheet):
    """Read both workbooks and return (cells, nleft, modes, errors)."""
    keys = key if isinstance(key, (tuple, list)) else (key,)
    if not keys or any(not isinstance(name, str) or not name.strip() for name in keys) or len(set(keys)) != len(keys):
        raise ValueError("key must be a non-empty string or unique sequence of non-empty strings")
    key = keys[0] if isinstance(key, str) else tuple(keys)

    sides = (("left", left, left_sheet), ("right", right, right_sheet))
    info = {}
    for side, path, sheet in sides:
        _check_input_path(path)
        info[side] = _read_evidence(path, sheet, key)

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
                                                      info[side]["kept_rows"], info[side]["last_nonempty"])
            for side, _p, _s in sides:
                vals = side_values[side]
                for i, row in enumerate(info[side]["kept_rows"]):
                    info[side]["cells"][i]["imported"][mode] = _json_safe(vals.iloc[i])
            modes[mode] = _group_ids(side_values["left"], side_values["right"])
        except _RowMisalignmentError:
            raise
        except Exception as exc:
            errors[mode] = "mode '%s' failed: %s: %s" % (mode, type(exc).__name__, exc)

    return cells, nleft, modes, errors
