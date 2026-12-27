"""Command-line contracts, including the no-clobber and privacy boundaries."""
import json
import os
import stat
import subprocess
import sys
import warnings
from pathlib import Path

import pytest
from openpyxl import Workbook

from keylens import AuditReport
from keylens import __main__ as cli


def _book(path, rows, title="Data"):
    wb = Workbook()
    ws = wb.active
    ws.title = title
    for row in rows:
        ws.append(row)
    wb.save(path)
    wb.close()
    return path


@pytest.fixture
def clean(tmp_path):
    rows = [["region", "sku"], ["North", "confidential-product"], ["South", "confidential-product"]]
    return tuple(_book(tmp_path / f"confidential-{n}.xlsx", rows, title="0") for n in range(2))


def _args(paths, *options):
    return ["audit", *(str(p) for p in paths), *options]


def test_module_entrypoint_clean_composite(clean):
    before = [p.read_bytes() for p in clean]
    cmd = [sys.executable, "-m", "keylens", *_args(clean, "--key", "region", "--key", "sku",
                                                   "--left-sheet", "0", "--right-sheet", "0", "--fail-on-issues")]
    result = subprocess.run(cmd, capture_output=True, text=True)
    assert result.returncode == 0, result.stderr
    assert "Expected display pairs: 2" in result.stdout and "Risk indicators: none" in result.stdout
    assert "confidential" not in result.stdout + result.stderr
    assert before == [p.read_bytes() for p in clean]
    assert set(clean[0].parent.iterdir()) == set(clean)


def test_demo_counts_export_and_gate(tmp_path, capsys):
    folder = Path(__file__).resolve().parents[1] / "examples"
    inputs = [folder / "orders.xlsx", folder / "products.xlsx"]
    argv = _args(inputs, "--key", "sku")
    assert cli.main(argv) == 0  # findings are not a failed execution by default
    assert cli.main([*argv, "--fail-on-issues"]) == 1
    out = capsys.readouterr().out
    assert all(field in out for field in ["Expected display pairs: 2", "False matches: 1", "Missed matches: 1"])
    assert all(value not in out for value in ["A2", "A3", "00123", "00042", "orders.xlsx"])
    path = tmp_path / "audit.json"
    assert cli.main([*argv, "--json", str(path)]) == 0
    report = json.loads(path.read_text(encoding="utf-8"))
    assert report["summary"]["false_matches"] == 1 and report["summary"]["missed_matches"] == 1
    assert any(i["left"]["coordinate"] == "A2" for i in report["issues"] if i["code"] == "FALSE_MATCH")
    if os.name == "posix":
        assert stat.S_IMODE(path.stat().st_mode) == 0o600
    counts_only = tmp_path / "compact.json"
    assert cli.main([*argv, "--max-examples", "0", "--json", str(counts_only), "--fail-on-issues"]) == 1
    compact = json.loads(counts_only.read_text(encoding="utf-8"))
    assert compact["issues"] == [] and compact["summary"] == report["summary"]
    assert set(tmp_path.iterdir()) == {path, counts_only}


def test_risk_only_can_fail_ci(clean, capsys):
    assert cli.main(_args(clean, "--key", "sku", "--fail-on-issues")) == 1
    out = capsys.readouterr().out
    assert "False matches: 0" in out and "Missed matches: 0" in out
    assert "DUPLICATE_KEY=" in out and "confidential" not in out


def test_incomplete_exclusions_are_not_clean(tmp_path, capsys):
    books = [_book(tmp_path / f"secret-{i}.xlsx", [["key", "detail"], ["=1+1", "keep-row"], ["x", "ok"]])
             for i in range(2)]
    path = tmp_path / "partial.json"
    assert cli.main(_args(books, "--key", "key", "--json", str(path), "--fail-on-issues")) == 2
    out, err = capsys.readouterr()
    assert "Excluded rows: 2" in out and "Incomplete comparison" in err
    assert "secret" not in out + err and "=1+1" not in out + err
    assert json.loads(path.read_text(encoding="utf-8"))["summary"]["excluded_rows"] == 2


def test_mode_error_warns_without_leaking(monkeypatch, clean, capsys):
    def partial(*args, **kwargs):
        warnings.warn("secret-in-warning", UserWarning)
        return AuditReport({"left_rows": 1, "right_rows": 1, "expected_pairs": 0,
                            "false_matches": None, "missed_matches": None, "excluded_rows": 0,
                            "modes": {"display": {}}, "errors": {"default": "secret-in-error"}, "risk_counts": {}}, [])
    monkeypatch.setattr(cli, "audit", partial)
    assert cli.main(_args(clean, "--key", "sku")) == 2
    out, err = capsys.readouterr()
    assert "False matches: unknown" in out and "Unavailable import modes: default, str" in out
    assert "Incomplete comparison" in err and "secret" not in out + err


@pytest.mark.parametrize("options", [["--key", ""], ["--key", "sku", "--key", "sku"],
                                    ["--key", "missing-header"], ["--key", "sku", "--left-sheet", "secret-missing"]])
def test_bad_arguments_do_not_emit_workbook_details(clean, capsys, options):
    assert cli.main(_args(clean, *options)) == 2
    out, err = capsys.readouterr()
    assert err and not out and "Traceback" not in err
    assert "confidential" not in err and "secret-missing" not in err


def test_reject_existing_output_including_input_and_dangling_link(clean):
    regular = clean[0].parent / "output.json"
    regular.write_text("original")
    for path in (regular, *clean):
        before = path.read_bytes()
        assert cli.main(_args(clean, "--key", "sku", "--json", str(path))) == 2
        assert path.read_bytes() == before
    assert cli.main(_args(clean, "--key", "sku", "--json", "-")) == 2
    link = regular.with_name("link.json")
    target = regular.with_name("missing.json")
    try:
        link.symlink_to(target)
    except OSError:
        pytest.skip("symlink not supported")
    assert cli.main(_args(clean, "--key", "sku", "--json", str(link))) == 2
    assert link.is_symlink() and not target.exists()


def test_no_clobber_even_if_target_appears_after_precheck(tmp_path, monkeypatch):
    dest = tmp_path / "race.json"
    report = AuditReport({}, [])
    real_link = os.link

    def race(src, dst):
        dest.write_bytes(b"preserve me")
        real_link(src, dst)

    monkeypatch.setattr(os, "link", race)
    with pytest.raises(FileExistsError):
        cli._write_new(dest, report)
    assert dest.read_bytes() == b"preserve me"
    assert list(tmp_path.iterdir()) == [dest]


def test_serialization_failure_leaves_no_partial_artifact(tmp_path, monkeypatch):
    def fail():
        raise ValueError("serialization failed")
    report = AuditReport({}, [])
    monkeypatch.setattr(report, "to_json", fail)
    with pytest.raises(ValueError):
        cli._write_new(tmp_path / "nope.json", report)
    assert list(tmp_path.iterdir()) == []


def test_missing_io_and_usage(clean, tmp_path, capsys):
    assert cli.main(_args([tmp_path / "absent.xlsx", clean[1]], "--key", "sku")) == 2
    assert cli.main(_args(clean, "--key", "sku", "--json", str(tmp_path / "absent" / "report.json"))) == 2
    assert "Cannot write the report" in capsys.readouterr().err
    for argv, code in ((["--help"], 0), (["--version"], 0), (["audit", "--help"], 0), ([], 2),
                       (_args(clean, "--key", "sku", "--max-examples", "1001"), 2),
                       (_args(clean, "--key", "sku", "--max-examples", "-1"), 2)):
        with pytest.raises(SystemExit) as caught:
            cli.main(argv)
        assert caught.value.code == code
