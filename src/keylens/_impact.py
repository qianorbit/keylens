"""Audit the hypothetical quantity × price effects of key mismatches.

The workbook read, strict decimal conversion and report evidence live here.
All weighted join sums and products are computed by the Blood native ABI; no
potentially enormous Cartesian join result is materialized.
"""
from __future__ import annotations

import hashlib
import heapq
import json
import math
import os
import re
import tempfile
from collections import Counter
from decimal import Decimal
from pathlib import Path

from openpyxl.styles.numbers import BUILTIN_FORMATS

from . import _native
from ._compare import compare
from ._reader import _check_input_path, read_inputs
from ._report import _check_key, _check_max_examples, _side

__all__ = ["ImpactReport", "audit_impact"]
_MAX_U64 = (1 << 64) - 1
_AMOUNT_RE = re.compile(r"[0-9]+(?:\.[0-9]+)?\Z")
_NUMBER_FORMAT_RE = re.compile(r"(?:0+|#,##0)(?:\.0+)?\Z")
_NUMERIC_BUILTINS = frozenset(BUILTIN_FORMATS[i] for i in (*range(3, 9), *range(37, 45)))
_AMOUNT_FIELDS = ("expected_value", "imported_value", "common_value",
                  "false_value", "missed_value", "gross_value", "net_value")
_PAIR_FIELDS = ("expected_pairs", "imported_pairs", "false_matches", "missed_matches")
_ASSUMPTION = (
    "Hypothetical inner-join sum of left quantity × right unit price; all quantities "
    "and prices must use consistent units and the same currency. This is not actual financial loss."
)


def _scale(value, name):
    if type(value) is not int or not 0 <= value <= 6:
        raise ValueError(f"{name} must be an integer in 0..6")
    return value


class _AmountError(ValueError):
    pass


def _scaled(measure, scale):
    """Check a stored decimal and encode its exact nonnegative integer units."""
    if measure["merged"]:
        raise _AmountError("MERGED_MEASURE")
    data_type = measure["data_type"]
    if data_type in ("f", "e", "d", "b"):
        raise _AmountError({"f": "FORMULA_MEASURE", "e": "ERROR_MEASURE",
                            "d": "DATE_MEASURE", "b": "BOOLEAN_MEASURE"}[data_type])
    value = measure["value"]
    if value is None or value == "":
        raise _AmountError("MISSING_MEASURE")
    fmt = measure["number_format"] or "General"
    if type(value) is bool:
        raise _AmountError("BOOLEAN_MEASURE")
    if isinstance(value, str) and data_type in ("s", "inlineStr", "str"):
        if fmt not in ("General", "@") and not _NUMBER_FORMAT_RE.fullmatch(fmt):
            raise _AmountError("UNSUPPORTED_MEASURE_FORMAT")
        text = value
    elif type(value) in (int, float) and data_type == "n":
        if fmt != "General" and fmt not in _NUMERIC_BUILTINS and not _NUMBER_FORMAT_RE.fullmatch(fmt):
            raise _AmountError("UNSUPPORTED_MEASURE_FORMAT")
        if type(value) is float and not math.isfinite(value):
            raise _AmountError("INVALID_DECIMAL_MEASURE")
        if value < 0:
            raise _AmountError("INVALID_DECIMAL_MEASURE")
        # Decimal(str(float)) uses the observed Excel value, not binary
        # multiplication, and never rounds to the requested scale.
        text = format(Decimal(str(value)), "f")
        if "." in text:
            text = text.rstrip("0").rstrip(".")
        # Conservative Excel guard: even a 16-digit integer ending in zero
        # might already have lost its source precision before opening.
        digits = text.replace(".", "").lstrip("0")
        if len(digits) > 15:
            raise _AmountError("PRECISION_MEASURE")
    else:
        raise _AmountError("UNSUPPORTED_MEASURE_TYPE")
    if not _AMOUNT_RE.fullmatch(text):
        raise _AmountError("INVALID_DECIMAL_MEASURE")
    integer, sep, fraction = text.partition(".")
    if sep and len(fraction) > scale:
        raise _AmountError("MEASURE_SCALE_EXCEEDED")
    digits = (integer + fraction.ljust(scale, "0")).lstrip("0") or "0"
    if len(digits) > 20:
        raise _AmountError("MEASURE_U64_OVERFLOW")
    units = int(digits)
    if units > _MAX_U64:
        raise _AmountError("MEASURE_U64_OVERFLOW")
    return units


def _fixed(units, scale):
    sign = "-" if units < 0 else ""
    text = str(abs(units))
    if scale:
        text = text.zfill(scale + 1)
        text = text[:-scale] + "." + text[-scale:]
    return sign + text


def _snapshot(source, directory, side, *, filename=None):
    """Take an isolated copy and hash exactly the bytes the readers will use."""
    _check_input_path(source)
    name = filename if filename is not None else os.path.basename(os.fspath(source))
    target_dir = Path(directory) / side
    target_dir.mkdir(mode=0o700)
    target = target_dir / name
    digest = hashlib.sha256()
    total = 0
    with open(source, "rb") as original, target.open("xb") as copy:
        before = os.fstat(original.fileno())
        while block := original.read(1024 * 1024):
            copy.write(block)
            digest.update(block)
            total += len(block)
        after = os.fstat(original.fileno())
    if ((before.st_size, before.st_mtime_ns, before.st_ctime_ns)
            != (after.st_size, after.st_mtime_ns, after.st_ctime_ns)
            or total != before.st_size):
        raise ValueError(f"{side} workbook changed while being snapshotted: {name}")
    return target, {"side": side, "file": name, "sha256": digest.hexdigest()}


def _locator(cell, measure=False):
    item = cell["_measure"] if measure else cell
    result = {k: item[k] for k in ("file", "sheet", "coordinate")}
    if measure:
        result.update(column=item["column"], data_type=item["data_type"],
                      number_format=item["number_format"])
    return result


class ImpactReport:
    """Weighted join sensitivity report. Status is pass, fail, or incomplete."""

    def __init__(self, summary, issues):
        self.summary = summary
        self.issues = issues

    @property
    def status(self):
        return self.summary["status"]

    def to_dict(self):
        return {"summary": self.summary, "issues": self.issues}

    def to_json(self):
        return json.dumps(self.to_dict(), ensure_ascii=False, allow_nan=False)

    def show(self):
        s = self.summary
        lines = [f"KeyLens impact: {self.status.upper()} ({s['mode']})", _ASSUMPTION]
        if self.status == "incomplete":
            lines.append("No impact totals: unresolved key, measure or import-mode evidence.")
        else:
            lines.append(f"False matches: {s['false_matches']}; missed matches: {s['missed_matches']}")
            lines.append(f"Expected: {s['expected_value']}; imported: {s['imported_value']}; "
                         f"gross difference: {s['gross_value']}; net difference: {s['net_value']}")
        if s["risk_counts"]:
            lines.append("Risk counts: " + ", ".join(f"{k}={v}" for k, v in s["risk_counts"].items()))
        for issue in self.issues:
            row = issue.get("left") or issue.get("right") or issue.get("cell")
            if row:
                lines.append(f"{issue['code']}: {row['file']} / {row['sheet']} / {row['coordinate']}")
        result = "\n".join(lines)
        print(result)
        return result


def audit_impact(left, right, *, key, left_quantity, right_unit_price, mode,
                 quantity_scale=0, price_scale=2, left_sheet=0, right_sheet=0,
                 max_examples=20):
    """Quantify display-vs-pandas join mismatch exposure for a selected import mode.

    Exact nonnegative stored decimal values only; no currency, unit conversion,
    rounding, formula evaluation, or assumption of unique join keys.
    """
    key = _check_key(key)
    max_examples = _check_max_examples(max_examples)
    if max_examples > 1000:
        raise ValueError("impact max_examples must be between 0 and 1000")
    quantity_scale = _scale(quantity_scale, "quantity_scale")
    price_scale = _scale(price_scale, "price_scale")
    if not isinstance(mode, str) or mode not in ("default", "str"):
        raise ValueError("mode must be 'default' or 'str'")
    for name, value in (("left_quantity", left_quantity), ("right_unit_price", right_unit_price)):
        if not isinstance(value, str) or not value.strip():
            raise ValueError(f"{name} must be a nonempty column name")

    # Separate directories preserve both basenames, including equal names
    # from different folders. All pandas and openpyxl passes see the snapshots.
    _check_input_path(left)
    _check_input_path(right)
    shared_source = os.path.samefile(left, right)
    with tempfile.TemporaryDirectory(prefix="keylens-impact-") as work:
        left_copy, lp = _snapshot(left, work, "left")
        # Two sheets (or aliases) of the same workbook must use the same
        # captured bytes, even when the original changes after the first copy.
        right_copy, rp = _snapshot(left_copy if shared_source else right, work, "right",
                                   filename=os.path.basename(os.fspath(right)))
        cells, nleft, modes, errors = read_inputs(
            left_copy, right_copy, key, left_sheet, right_sheet,
            left_measure=left_quantity, right_measure=right_unit_price)

    lp["sheet"] = cells[0]["sheet"] if nleft else left_sheet
    rp["sheet"] = cells[nleft]["sheet"] if len(cells) > nleft else right_sheet
    value_scale = quantity_scale + price_scale
    summary = {
        "status": "incomplete", "mode": mode, "assumption": _ASSUMPTION,
        "key": list(key) if isinstance(key, tuple) else key, "left_quantity": left_quantity, "right_unit_price": right_unit_price,
        "quantity_scale": quantity_scale, "price_scale": price_scale, "value_scale": value_scale,
        "left_rows": nleft, "right_rows": len(cells) - nleft,
        "inputs": [lp, rp], "risk_counts": {}, "errors": {},
        **dict.fromkeys(_AMOUNT_FIELDS + _PAIR_FIELDS),
    }
    issues = []
    risk_counts = Counter()
    weights = []

    def risk(code, row, measure=False):
        risk_counts[code] += 1
        if len(issues) < max_examples:
            issues.append({"code": code, "side": "left" if row < nleft else "right",
                           "cell": _locator(cells[row], measure)})

    for i, cell in enumerate(cells):
        if cell["kind"] == "unknown":
            risk(cell["risk"] or "UNKNOWN_KEY", i)
        if cell["kind"] == "blank" or any(part["kind"] == "blank" for part in cell.get("components", ())):
            risk("MISSING_KEY", i)
        try:
            weights.append(_scaled(cell["_measure"], quantity_scale if i < nleft else price_scale))
        except _AmountError as exc:
            # Never put raw unsupported financial values or formulas in the report.
            risk(str(exc), i, measure=True)
    summary["risk_counts"] = dict(risk_counts)
    if mode not in modes:
        # Pandas errors can contain raw workbook values; do not surface them.
        summary["errors"][mode] = "Selected pandas import/merge mode unavailable"
    if risk_counts or mode not in modes:
        return ImpactReport(summary, issues)

    audit, pairs, profiles = compare(cells, nleft, {mode: modes[mode]}, max_examples)
    display = profiles["display"][0]
    imported = profiles[mode][0]
    totals, rows = _native.impact(display, imported, weights, nleft)
    expected, received, common, false, missed, gross = totals
    summary.update(zip(_AMOUNT_FIELDS, (_fixed(v, value_scale)
                                         for v in (*totals, received - expected))))
    summary.update(expected_pairs=audit["expected_pairs"],
                   imported_pairs=audit["modes"][mode]["matches"],
                   false_matches=audit["false_matches"], missed_matches=audit["missed_matches"])
    summary["status"] = "fail" if audit["false_matches"] or audit["missed_matches"] else "pass"

    # Highest gross changed exposure per left row, not simply largest net
    # difference. O(N log(cap)) selection with deterministic source-row ties.
    ranked = heapq.nlargest(max_examples,
                            ((e + a - 2 * c, -i, e, a, c)
                             for i, (e, a, c) in enumerate(rows) if e != c or a != c))
    for g, neg_i, e, a, c in ranked:
        i = -neg_i
        issues.append({
            "code": "ROW_IMPACT", "left": _side(cells[i]),
            "quantity": _fixed(weights[i], quantity_scale),
            "quantity_cell": _locator(cells[i], measure=True),
            "expected_value": _fixed(e, value_scale),
            "imported_value": _fixed(a, value_scale),
            "common_value": _fixed(c, value_scale),
            "false_value": _fixed(a - c, value_scale),
            "missed_value": _fixed(e - c, value_scale),
            "gross_value": _fixed(g, value_scale),
            "net_value": _fixed(a - e, value_scale),
        })
    # Pair evidence is independently capped by code and preserves zero-value
    # mismatches (even when no ROW_IMPACT appears). This is provenance, not an
    # extra numerical sum or materialized full join.
    for code, i, j, _ in pairs:
        issues.append({
            "code": code, "left": _side(cells[i]), "right": _side(cells[j]),
            "quantity": _fixed(weights[i], quantity_scale),
            "unit_price": _fixed(weights[j], price_scale),
            "quantity_cell": _locator(cells[i], measure=True),
            "unit_price_cell": _locator(cells[j], measure=True),
        })
    return ImpactReport(summary, issues)
