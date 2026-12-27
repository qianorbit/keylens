"""Local workbook audit and aggregate impact command line; no raw cells by default."""
from __future__ import annotations

import argparse
from importlib.metadata import PackageNotFoundError, version
import os
from pathlib import Path
import sys
import tempfile
import warnings

from . import audit
from ._native import NativeError


def _sample_limit(value):
    try:
        number = int(value)
    except ValueError:
        number = -1
    if not 0 <= number <= 1000:
        raise argparse.ArgumentTypeError("must be an integer from 0 through 1000")
    return number


def _scale(value):
    try:
        number = int(value)
    except ValueError:
        number = -1
    if not 0 <= number <= 6:
        raise argparse.ArgumentTypeError("must be an integer from 0 through 6")
    return number


def _input_options(command):
    command.add_argument("left", type=Path, metavar="LEFT.xlsx")
    command.add_argument("right", type=Path, metavar="RIGHT.xlsx")
    command.add_argument("--key", required=True, action="append", metavar="COLUMN",
                         help="exact column header; repeat in order for a composite key")
    for side in ("left", "right"):
        command.add_argument(f"--{side}-sheet", default=0, metavar="NAME",
                             help=f"exact worksheet name in the {side} workbook (default: first sheet)")
    command.add_argument("--json", type=Path, metavar="NEW_FILE",
                         help="write a detailed report, including sensitive values, to a NEW file in a private directory")
    command.add_argument("--max-examples", type=_sample_limit, default=20, metavar="N",
                         help="JSON examples per issue category, 0 to 1000 (default: 20; 0 for none)")


def _parser():
    parser = argparse.ArgumentParser(prog="keylens", description="Audit Excel join keys locally.")
    try:
        installed = version("keylens")
    except PackageNotFoundError:
        installed = "uninstalled source checkout"
    parser.add_argument("--version", action="version", version=f"KeyLens {installed}")
    commands = parser.add_subparsers(dest="command", required=True)
    command = commands.add_parser(
        "audit", help="compare two .xlsx workbooks without changing them",
        description="Compare Excel display keys with pandas imports. Prints counts, not cell values.",
        epilog="Exit: 0 complete (see counts); 1 findings with --fail-on-issues; "
               "2 error or incomplete comparison (including excluded rows).",
        allow_abbrev=False,
    )
    _input_options(command)
    command.add_argument("--fail-on-issues", action="store_true",
                         help="return 1 on confirmed mismatches or risk indicators in a complete audit")
    impact = commands.add_parser(
        "impact", help="quantify value drift from incorrect Excel join pairs",
        description="Measure quantity × unit-price drift against display-key pairs for one pandas import mode. "
                    "Prints only aggregate counts and exact decimal values, not raw cells.",
        epilog="Exit: 0 complete with correct pair set; 1 complete with false or missed pairs "
               "(even when net value is zero); 2 error or incomplete assessment.",
        allow_abbrev=False,
    )
    _input_options(impact)
    impact.add_argument("--quantity", required=True, metavar="LEFT_COLUMN",
                        help="exact quantity column in the left worksheet")
    impact.add_argument("--unit-price", required=True, metavar="RIGHT_COLUMN",
                        help="exact unit-price column in the right worksheet")
    impact.add_argument("--mode", choices=("default", "str"), required=True,
                        help="pandas import mode to compare against the display-key pair set")
    impact.add_argument("--quantity-scale", type=_scale, default=0, metavar="N",
                        help="decimal places required for quantity (default: 0)")
    impact.add_argument("--price-scale", type=_scale, default=2, metavar="N",
                        help="decimal places required for unit price (default: 2)")
    return parser


def _write_new(path, report):
    """Publish only a completed file, never replace a file or follow a destination symlink."""
    # mkstemp creates a private file (0600 on POSIX); Windows inherits the directory ACL.
    # Link within the same directory: the atomic publish fails if the name is already taken.
    # Filesystems without hard-link support fail closed rather than overwriting/partial writing.
    fd, scratch = tempfile.mkstemp(prefix=".keylens-", suffix=".tmp", dir=path.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as output:
            output.write(report.to_json())
            output.write("\n")
            output.flush()
            os.fsync(output.fileno())
        os.link(scratch, path)
    finally:
        os.unlink(scratch)


def _audit_error(exc):
    # Library exceptions may quote workbook cells, filenames or sheet names. Give operators
    # actionable categories without copying potentially confidential details to CI logs.
    if isinstance(exc, FileNotFoundError):
        return "Input or native library not found. Check the files and install a matching KeyLens wheel."
    if isinstance(exc, NativeError):
        return "Native comparison failed. Check that the installed wheel matches this platform."
    if isinstance(exc, PermissionError):
        return "Permission denied while reading a workbook."
    if isinstance(exc, ValueError):
        hint = str(exc)
        if hint.startswith(("column", "header column")):
            return "Key header missing or duplicated. Check both worksheets' first rows."
        if hint.startswith("sheet"):
            return "Worksheet not found. Supply its exact name or omit the sheet option for the first sheet."
        if hint.startswith("row misalignment"):
            return "Workbook rows could not be aligned safely. No audit result was produced."
    return "Audit failed. Check that the inputs are readable .xlsx workbooks with the requested keys."


def _error(message):
    print(f"keylens: {message}", file=sys.stderr)
    return 2


def _publish_report(path, report):
    try:
        _write_new(path, report)
    except FileExistsError:
        return _error("Report destination already exists. Nothing was overwritten.")
    except (OSError, ValueError, TypeError):
        return _error("Cannot write the report. Use a new path in a writable private directory "
                      "on a filesystem that supports hard links.")
    print("Detailed JSON written. It may contain sensitive workbook data.")
    return 0


def _run_impact(args, key):
    # Import here so the legacy audit command is independent of the optional
    # impact implementation even when developing from a source checkout.
    from . import audit_impact

    if not args.quantity.strip() or not args.unit_price.strip():
        return _error("Quantity and unit-price headers must be non-empty.")
    try:
        with warnings.catch_warnings(record=True) as notices:
            report = audit_impact(
                args.left, args.right, key=key, left_quantity=args.quantity,
                right_unit_price=args.unit_price, mode=args.mode,
                quantity_scale=args.quantity_scale, price_scale=args.price_scale,
                left_sheet=args.left_sheet, right_sheet=args.right_sheet,
                max_examples=args.max_examples if args.json else 0,
            )
    except (ValueError, OSError, OverflowError, NativeError) as exc:
        if isinstance(exc, (OverflowError, NativeError)):
            return _error("Native impact calculation failed or exceeded its exact integer range. "
                          "No complete impact result was produced.")
        return _error(_audit_error(exc))
    summary = report.summary
    print("KeyLens impact")
    print(f"Import mode: {args.mode}")
    print(f"Status: {report.status}")
    print("Model: quantity × unit price, consistent units and currency; not actual financial loss.")
    print(f"Input rows: left={summary['left_rows']}, right={summary['right_rows']}")
    for field, label in (
        ("expected_pairs", "Expected display pairs"),
        ("imported_pairs", "Imported pairs"),
        ("false_matches", "False pairs"),
        ("missed_matches", "Missed pairs"),
        ("expected_value", "Expected value"),
        ("imported_value", "Imported value"),
        ("common_value", "Common value"),
        ("false_value", "False-pair value"),
        ("missed_value", "Missed-pair value"),
        ("gross_value", "Gross discrepancy"),
        ("net_value", "Net discrepancy (imported minus expected)"),
    ):
        value = summary[field]
        print(f"{label}: {value if value is not None else 'unknown'}")
    print(f"Value decimal places: {summary['value_scale']}")
    if notices:
        print(f"Reader warnings: {len(notices)} (details withheld from terminal)")
    if args.json is not None:
        if _publish_report(args.json, report):
            return 2
    if report.status not in ("pass", "fail"):
        return _error("Incomplete impact assessment. Do not treat unknown figures as zero.")
    counts = summary["false_matches"], summary["missed_matches"]
    if any(type(n) is not int or n < 0 for n in counts):
        return _error("Impact pair counts are unavailable or invalid.")
    if any(counts):
        return 1
    if report.status != "pass":
        return _error("Inconsistent impact result. No clean assessment can be reported.")
    return 0


def main(argv=None):
    args = _parser().parse_args(argv)
    if any(not name.strip() for name in args.key) or len(set(args.key)) != len(args.key):
        return _error("Use distinct, non-empty column headers for --key.")
    if args.json is not None and (args.json == Path("-") or os.path.lexists(args.json)):
        return _error("--json requires a NEW file path, not stdout, an existing file or a symlink.")
    if any(p.suffix.lower() != ".xlsx" for p in (args.left, args.right)):
        return _error("Supply two .xlsx workbooks.")
    key = args.key[0] if len(args.key) == 1 else tuple(args.key)
    if args.command == "impact":
        return _run_impact(args, key)
    try:
        # Workbook readers can emit warnings containing cell values. Never echo them.
        with warnings.catch_warnings(record=True) as notices:
            report = audit(args.left, args.right, key=key, left_sheet=args.left_sheet,
                           right_sheet=args.right_sheet, max_examples=args.max_examples if args.json else 0)
    except (ValueError, OSError, NativeError) as exc:
        return _error(_audit_error(exc))
    summary = report.summary
    false = summary["false_matches"]
    missed = summary["missed_matches"]
    excluded = summary["excluded_rows"]
    modes = summary["modes"]
    missing_modes = [name for name in ("default", "str") if name not in modes]
    incomplete = bool(excluded or missing_modes or summary["errors"] or false is None or missed is None)
    risks = summary["risk_counts"]
    print("KeyLens audit")
    print(f"Input rows: left={summary['left_rows']}, right={summary['right_rows']}")
    print(f"Expected display pairs: {summary['expected_pairs']}")
    print(f"False matches: {false if false is not None else 'unknown'}")
    print(f"Missed matches: {missed if missed is not None else 'unknown'}")
    print(f"Excluded rows: {excluded}")
    print(f"Unavailable import modes: {', '.join(missing_modes) or 'none'}")
    print("Risk indicators: " + (", ".join(f"{name}={count}" for name, count in sorted(risks.items())) or "none"))
    if notices:
        print(f"Reader warnings: {len(notices)} (details withheld from terminal)")
    if args.json is not None:
        if _publish_report(args.json, report):
            return 2
    if incomplete:
        return _error("Incomplete comparison. Counts cover assessed rows and available import modes only.")
    if args.fail_on_issues and (false or missed or any(risks.values())):
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
