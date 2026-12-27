"""Installed CLI impact behavior, arithmetic summaries and privacy boundaries."""
from __future__ import annotations

import json
import os
from pathlib import Path
import stat
import subprocess
import sys

import pytest
from openpyxl import Workbook

from keylens import __main__ as cli


def _book(path, rows, formats=(), title="Private Sheet"):
    wb = Workbook()
    ws = wb.active
    ws.title = title
    for row in rows:
        ws.append(row)
    for coordinate, fmt in formats:
        ws[coordinate].number_format = fmt
    wb.save(path)
    wb.close()
    return path


@pytest.fixture
def workbooks(tmp_path):
    # Under display keys row 2 matches right row 2 ("00042"), while row 3
    # is "42"; default import coerces all numeric-looking strings and can
    # create wrong pairs. Both quantities zero: pair discrepancies still fail.
    left = _book(tmp_path / "private-quantities.xlsx",
                 [["secretRegion", "secretSKU", "privateQuantity"],
                  ["privateNorth", 42, 0], ["privateNorth", 42, 0]],
                 [("B2", "00000")])
    right = _book(tmp_path / "private-prices.xlsx",
                  [["secretRegion", "secretSKU", "privatePrice"],
                   ["privateNorth", "00042", 23.45], ["privateNorth", "42", 67.89]])
    return left, right


def _argv(paths, *extras, mode="default"):
    return ["impact", *map(str, paths), "--key", "secretRegion", "--key", "secretSKU",
            "--quantity", "privateQuantity", "--unit-price", "privatePrice",
            "--mode", mode, *extras]


def test_net_zero_still_fails_and_no_cells_are_printed(workbooks, capsys):
    before = [p.read_bytes() for p in workbooks]
    assert cli.main(_argv(workbooks)) == 1
    out, err = capsys.readouterr()
    assert "Status: fail" in out
    assert "Net discrepancy (imported minus expected): 0.00" in out
    assert "Expected display pairs: 2" in out
    assert "False pairs:" in out
    assert not err
    for private in ("privateNorth", "privateQuantity", "privatePrice", "private-prices", "secretSKU",
                    "00042", "23.45", "67.89", "Private Sheet"):
        assert private not in out + err
    assert before == [p.read_bytes() for p in workbooks]


def test_clean_composite_entrypoint_and_json(tmp_path):
    left = _book(tmp_path / "private-one.xlsx",
                 [["secretRegion", "secretSKU", "privateQuantity"], ["privateNorth", "sku-xyz", 3.125]])
    right = _book(tmp_path / "private-two.xlsx",
                  [["secretRegion", "secretSKU", "privatePrice"], ["privateNorth", "sku-xyz", 10.02]])
    dest = tmp_path / "report.json"
    result = subprocess.run([sys.executable, "-m", "keylens", *_argv(
        (left, right), "--quantity-scale", "3", "--left-sheet", "Private Sheet",
        "--right-sheet", "Private Sheet", "--json", str(dest),
        "--max-examples", "0", mode="str")], capture_output=True, text=True)
    assert result.returncode == 0, result.stderr
    assert "Expected value: 31.31250" in result.stdout
    assert "Imported value: 31.31250" in result.stdout
    assert "Net discrepancy (imported minus expected): 0.00000" in result.stdout
    assert "Detailed JSON written. It may contain sensitive workbook data." in result.stdout
    assert "private-one" not in result.stdout + result.stderr
    data = json.loads(dest.read_text(encoding="utf-8"))
    assert data["summary"]["expected_value"] == data["summary"]["imported_value"] == "31.31250"
    assert data["summary"]["status"] == "pass"
    assert data["issues"] == []
    if os.name == "posix":
        assert stat.S_IMODE(dest.stat().st_mode) == 0o600


def test_partial_impact_outputs_unknown_and_returns_two(tmp_path, capsys):
    left = _book(tmp_path / "private-left.xlsx",
                 [["secretRegion", "secretSKU", "privateQuantity"], ["privateNorth", "sku", "=123456+1"]])
    right = _book(tmp_path / "private-right.xlsx",
                  [["secretRegion", "secretSKU", "privatePrice"], ["privateNorth", "sku", 1.00]])
    dest = tmp_path / "partial.json"
    assert cli.main(_argv((left, right), "--json", str(dest))) == 2
    out, err = capsys.readouterr()
    assert "Status: incomplete" in out
    assert "Expected value: unknown" in out and "Imported value: unknown" in out
    assert "Incomplete impact" in err
    assert "=123456+1" not in out + err and "private-left" not in out + err
    assert json.loads(dest.read_text(encoding="utf-8"))["summary"]["expected_value"] is None


def test_impact_rejects_unsafe_output(workbooks, tmp_path):
    dest = tmp_path / "reserved.json"
    dest.write_bytes(b"keep this")
    assert cli.main(_argv(workbooks, "--json", str(dest))) == 2
    assert dest.read_bytes() == b"keep this"
    assert cli.main(_argv(workbooks, "--json", "-")) == 2
    before = workbooks[0].read_bytes()
    assert cli.main(_argv(workbooks, "--json", str(workbooks[0]))) == 2
    assert before == workbooks[0].read_bytes()


@pytest.mark.parametrize("options", [
    ("--quantity-scale", "7"), ("--price-scale", "-1"), ("--price-scale", "0.5"),
    ("--mode", "unsupported"), ("--max-examples", "1001"),
])
def test_impact_bad_options(workbooks, options):
    with pytest.raises(SystemExit) as exc:
        cli.main(_argv(workbooks, *options))
    assert exc.value.code == 2


def test_incomplete_report_and_warnings_never_expose_private_data(workbooks, monkeypatch, capsys):
    from types import SimpleNamespace
    import warnings
    import keylens

    def partial(*args, **kwargs):
        warnings.warn("secret warning contains cell value", UserWarning)
        fields = ("expected_pairs", "imported_pairs", "false_matches", "missed_matches", "expected_value",
                  "imported_value", "common_value", "false_value", "missed_value", "gross_value", "net_value")
        summary = dict.fromkeys(fields)
        summary.update(left_rows=2, right_rows=2, value_scale=2, errors=["secret error message"])
        assert kwargs["max_examples"] == 0
        return SimpleNamespace(status="incomplete", summary=summary)

    monkeypatch.setattr(keylens, "audit_impact", partial)
    assert cli.main(_argv(workbooks)) == 2
    out, err = capsys.readouterr()
    assert "Reader warnings: 1" in out and "Incomplete impact" in err
    assert "secret warning" not in out + err and "secret error" not in out + err


def test_overflow_is_not_exposed_as_a_valid_value(workbooks, monkeypatch, capsys):
    import keylens

    def overflow(*args, **kwargs):
        raise OverflowError("secret raw value")

    monkeypatch.setattr(keylens, "audit_impact", overflow)
    assert cli.main(_argv(workbooks)) == 2
    out, err = capsys.readouterr()
    assert not out and "exact integer range" in err and "secret" not in err
