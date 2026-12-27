"""Reproducible multi-workbook performance workloads using fictional data.

Run the same fixture directory in independent baseline and candidate
environments. Compare complete report hashes, not just row counts.
"""
from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path
import sys
import time


def generate(directory, count):
    import openpyxl
    from openpyxl.cell import WriteOnlyCell

    directory.mkdir(parents=True, exist_ok=True)
    planned = [f"vendor-{i:02}.xlsx" for i in range(count)]
    planned += [f"widevendor-{i:02}.xlsx" for i in range(32)]
    planned += [f"{kind}-{side}.xlsx" for kind in ("ordinary", "wide")
                for side in ("left", "right")]
    if any((directory / name).exists() for name in planned):
        raise FileExistsError("choose a new fixture directory")

    def book(name, n, width, kind, index=0, risk=False):
        path = directory / name
        workbook = openpyxl.Workbook(write_only=True)
        sheet = workbook.create_sheet("Supplier")
        sheet.append(["sku", "region", "quantity", "unit_price"]
                     + [f"attribute_{i+1}" for i in range(width)])
        for i in range(n):
            k = (i * 7 + index) % max(5, n // 2) + 1
            if kind == "text":
                key = str(k).zfill(6)
            elif kind == "mixed" and i % 7 == 0:
                key = "SKU-ABC-" + str(k)
            elif kind == "mixed" and i % 9 == 0:
                key = "NA"
            elif kind == "number":
                key = k
            else:
                key = str(k) if i % 2 else k
            cell = WriteOnlyCell(sheet, value=key)
            if isinstance(key, int) and (i % 4 == 0 or index % 3 == 0):
                cell.number_format = "000000"
            if risk and i % 13 == 0:
                cell.value = "=1+1"
            if risk and i % 17 == 0:
                cell.value = None
            if risk and i % 19 == 0:
                cell.value = 1234567890123456
            extra = [f"attr-{i%11}-{j%9}" if j % 3 == 0 else (i+j) % 100000
                     for j in range(width)]
            sheet.append([cell, "region-" + str(i % 4), (i % 30)+1,
                          (i % 250)+1, *extra])
        guide = workbook.create_sheet("Guide")
        guide.append(["note"])
        guide.append(["synthetic only"])
        with path.open("xb") as stream:
            workbook.save(stream)
        workbook.close()

    for j in range(count):
        book(f"vendor-{j:02}.xlsx", 24, 8, ("text", "number", "mixed")[j % 3],
             index=j, risk=j % 7 == 0)
    for j in range(32):
        book(f"widevendor-{j:02}.xlsx", 50, 40, ("text", "number", "mixed")[j % 3],
             index=j, risk=j % 7 == 0)
    for side, kind in (("left", "number"), ("right", "text")):
        book(f"wide-{side}.xlsx", 800, 96, kind)
        book(f"ordinary-{side}.xlsx", 800, 8, kind)
    manifest = {name: hashlib.sha256((directory/name).read_bytes()).hexdigest()
                for name in planned}
    (directory/"manifest.json").write_text(json.dumps(manifest, indent=2))
    print(f"Generated {len(planned)} synthetic workbooks.")


def run(directory, workload, output, save_json):
    start_import = time.perf_counter_ns()
    import keylens
    import_ms = (time.perf_counter_ns() - start_import) / 1e6
    t = time.perf_counter_ns()
    if workload.startswith("multi-"):
        _, workflow, n = workload.split("-")
        family = "widevendor" if workflow == "pairswide" else "vendor"
        tables = {f"{family}-{i:02}": keylens.Table(directory/f"{family}-{i:02}.xlsx",
                                                  sheet="Supplier")
                  for i in range(int(n))}
        kwargs = {"key": ("sku", "region"), "max_examples": 2}
        if workflow in ("pairs", "pairswide"):
            result = keylens.audit_all_pairs(tables, **kwargs)
        elif workflow == "baseline":
            result = keylens.audit_baseline(tables, reference="vendor-00", **kwargs)
        else:
            raise ValueError("unknown workflow")
    else:
        kind, scenario = workload.split("-")
        left, right = directory/f"{kind}-left.xlsx", directory/f"{kind}-right.xlsx"
        kwargs = {"key": "sku", "left_sheet": "Supplier",
                  "right_sheet": "Supplier", "max_examples": 5}
        if scenario == "audit":
            result = keylens.audit(left, right, **kwargs)
        elif scenario == "impact":
            result = keylens.audit_impact(left, right, left_quantity="quantity",
                                          right_unit_price="unit_price", mode="str", **kwargs)
        else:
            raise ValueError("unknown scenario")
    operation_ms = (time.perf_counter_ns() - t) / 1e6
    t = time.perf_counter_ns()
    raw = result.to_json().encode("utf-8")
    serialization_ms = (time.perf_counter_ns() - t) / 1e6
    peak_rss_kib = None
    if sys.platform.startswith("linux"):
        import resource
        peak_rss_kib = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
    obj = {"workload": workload, "import_ms": import_ms,
           "operation_ms": operation_ms, "serialization_ms": serialization_ms,
           "peak_rss_kib": peak_rss_kib, "sha256": hashlib.sha256(raw).hexdigest(),
           "bytes": len(raw)}
    if save_json:
        output.with_suffix(".report.json").write_bytes(raw)
    output.write_text(json.dumps(obj, indent=2) + "\n")
    print(json.dumps(obj, indent=2))


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parsers = parser.add_subparsers(dest="command", required=True)
    create = parsers.add_parser("generate")
    create.add_argument("directory", type=Path)
    create.add_argument("--vendors", type=int, default=64)
    measure = parsers.add_parser("run")
    measure.add_argument("directory", type=Path)
    measure.add_argument("workload")
    measure.add_argument("output", type=Path)
    measure.add_argument("--save-json", action="store_true")
    a = parser.parse_args()
    if a.command == "generate":
        if not 2 <= a.vendors <= 100:
            parser.error("--vendors must be between 2 and 100")
        generate(a.directory, a.vendors)
    else:
        run(a.directory, a.workload, a.output, a.save_json)
