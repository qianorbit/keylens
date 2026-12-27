"""Local, count-only-by-default command line for the KeyLens workbook auditor."""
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
    command.add_argument("left", type=Path, metavar="LEFT.xlsx")
    command.add_argument("right", type=Path, metavar="RIGHT.xlsx")
    command.add_argument("--key", required=True, action="append", metavar="COLUMN",
                         help="exact column header; repeat in order for a composite key")
    for side in ("left", "right"):
        command.add_argument(f"--{side}-sheet", default=0, metavar="NAME",
                             help=f"exact worksheet name in the {side} workbook (default: first sheet)")
    command.add_argument("--json", type=Path, metavar="NEW_FILE",
                         help="write a detailed report, including cell values, to a NEW file in a private directory")
    command.add_argument("--max-examples", type=_sample_limit, default=20, metavar="N",
                         help="JSON examples per issue category, 0 to 1000 (default: 20; 0 for none)")
    command.add_argument("--fail-on-issues", action="store_true",
                         help="return 1 on confirmed mismatches or risk indicators in a complete audit")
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


def main(argv=None):
    args = _parser().parse_args(argv)
    if any(not name.strip() for name in args.key) or len(set(args.key)) != len(args.key):
        return _error("Use distinct, non-empty column headers for --key.")
    if args.json is not None and (args.json == Path("-") or os.path.lexists(args.json)):
        return _error("--json requires a NEW file path, not stdout, an existing file or a symlink.")
    if any(p.suffix.lower() != ".xlsx" for p in (args.left, args.right)):
        return _error("Supply two .xlsx workbooks.")
    key = args.key[0] if len(args.key) == 1 else tuple(args.key)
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
        try:
            _write_new(args.json, report)
        except FileExistsError:
            return _error("Report destination already exists. Nothing was overwritten.")
        except (OSError, ValueError, TypeError):
            return _error("Cannot write the report. Use a new path in a writable private directory "
                          "on a filesystem that supports hard links.")
        print("Detailed JSON written. It may contain sensitive workbook data.")
    if incomplete:
        return _error("Incomplete comparison. Counts cover assessed rows and available import modes only.")
    if args.fail_on_issues and (false or missed or any(risks.values())):
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
