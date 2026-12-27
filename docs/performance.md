# Performance and scale

[Home](../README.md) · [Audit guide](audit-guide.md)

These are development-tree measurements, not results from the published v0.0.1 wheel or service-level guarantees. They use synthetic inputs and local execution. No external workbook data was used.

## A million in-memory keys

The Python-to-Blood bridge now avoids retaining a separate byte buffer for every label and avoids unnecessary copies of packed integer arrays. Both versions use the **same** Blood 0.0.24 native library and API (old wrapper from `c6fcb00`). On one Intel Xeon Platinum 8573C Linux host with CPython 3.12.16, five fresh processes per wrapper were interleaved and pinned to a single CPU. The timed interval is only the labeling call; peak RSS is the entire process's high-water mark.

| One million labels | Median call time | Median peak RSS |
| --- | ---: | ---: |
| Previous wrapper | 1.3012 s | 251.5 MiB |
| Development wrapper | **0.7183 s** | **104.2 MiB** |

Both versions returned the same group ID for every row. The native-endian uint64 output SHA-256 on this x86-64 host is `7f736a6fd7d22cfc214b4cc63f587ae3255813656b02a1da0496b90266eac640`. The shared object was SHA-256 `1e94ffc8cd32297b89e179eec4d422a65baa15bde820a0fe47528a6caedd4802`. This compares two versions of the private adapter, not the speed of different Blood compilers or full workbook reads.

Recreate the workload with the same native library in each isolated package checkout. Use a fresh process per measurement and alternate the old and new wrappers:

```python
import array
import gc
import hashlib
import time
from keylens import _native

keys = [
    {
        "kind": "number" if i % 4 == 0 else "text",
        "digits": str(i) if i % 4 == 0 else f"编号-{i:06d}",
        "width": 8 if i % 4 == 0 else 0,
    }
    for i in range(4096)
]
cells = (keys * 245)[:1_000_000]
gc.collect()
start = time.perf_counter()
ids = _native.labels(cells)
print(time.perf_counter() - start)
assert len(ids) == 1_000_000
assert all(value == i % 4096 + 1 for i, value in enumerate(ids))
print(hashlib.sha256(array.array("Q", ids).tobytes()).hexdigest())
```

Run the script with `/usr/bin/time -v` for peak memory. The private adapter is used solely to isolate its cost; applications should use the public audit API.

A separate, smaller end-to-end comparison with two 10,000-row workbooks and 1,700 recurring SKU keys found **no reliable speedup** from the adapter change alone: median wall time 2.551 s versus 2.975 s (three runs per wrapper, ranges 2.502–3.004 s and 2.527–3.074 s). Both JSON reports had the same hash. Workbook reading and other work dominate smaller end-to-end cases.

## Verifying a join without materializing every expected row

Projected multi-table verification now counts expected value combinations from per-source frequencies rather than materializing their Cartesian product. That matters when a key occurs many times in every source table. For a fixed synthetic input, each of three source workbooks contains one shared key and 32 distinct values for its own projected field. A result workbook contains just two rows, one correct and one with a wrong projected value. The reports agree on 32,768 expected rows, one matched row, 32,767 missing rows, one extra row and one value change.

| Projected inner-join verification | Elapsed | Peak RSS |
| --- | ---: | ---: |
| Previous implementation | 0.556 s | 119,824 KiB |
| Development implementation | 0.024 s | 87,012 KiB |

With 1,000 distinct values in each source (a *theoretical* billion combinations), the development implementation calculated one billion expected rows, one matching result, 999,999,999 missing rows, one extra row and one value change in about 0.122 s, with 95,228 KiB peak RSS. It did **not** materialize or read a billion rows. This is a single synthetic demonstration per size; it is not a guarantee for every join or a benchmark of one billion actual rows.

Recreate either input in a temporary directory. The output records intentionally differ, and the example limits diagnostic samples:

```python
from pathlib import Path
from tempfile import TemporaryDirectory
from time import perf_counter
from openpyxl import Workbook
from keylens import verify_merge

n = 32  # or 1,000 for the new implementation only
with TemporaryDirectory() as tmp:
    path = Path(tmp)
    sources = {}
    for name in ("x", "y", "z"):
        wb = Workbook()
        wb.active.append(["key", name])
        for i in range(n):
            wb.active.append(["same", f"{name}{i}"])
        sources[name] = path / f"{name}.xlsx"
        wb.save(sources[name])
    wb = Workbook()
    wb.active.append(["key", "x", "y", "z"])
    wb.active.append(["same", "x0", "y0", "z0"])
    wb.active.append(["same", "bad", "y0", "z0"])
    result_path = path / "result.xlsx"
    wb.save(result_path)
    start = perf_counter()
    report = verify_merge(
        sources, result_path, key="key",
        columns={name: (name, name) for name in sources},
        max_examples=2,
    )
    print(perf_counter() - start)
    print(report.summary)
```

For these tests, the elapsed interval covers `verify_merge` after workbook creation, and peak RSS includes workbook creation and imports. The expected rows can grow combinatorially; actual workbook size, number of distinct keys, sheet formatting, selected columns, duplicates, missing data and host resources all influence performance.

## Weighted join impact without expanding pair rows

The development impact kernel groups right-side price sums by display ID, selected import ID, and their intersection. It derives each left quantity's expected, imported and common extended values from those group sums. All additions and multiplications are checked unsigned integers; unrepresentable inputs fail rather than wrapping. No Cartesian list of matching row pairs is allocated.

On the same Intel Xeon Platinum 8573C host, a standalone Blood 0.0.24 **O3 + Full LTO** generic native test library was evaluated with preallocated ctypes inputs/output. Nine calls per case were timed after warm-up. The synthetic native library SHA-256 was `2293ab247df2609e13ee325f935cdc9cee0bea54afc53364b68bbd5da62be252`.

| Left rows | Right rows | Shared groups | Virtual inner join pairs | Median native kernel time |
| ---: | ---: | ---: | ---: | ---: |
| 40,000 | 25,000 | 1 | 1,000,000,000 | 1.530 ms |
| 100,000 | 100,000 | 100 | 100,000,000 | 5.203 ms |
| 100,000 | 100,000 | 100,000 | 100,000 | 12.384 ms |
| 250,000 | 250,000 | 1 | 62,500,000,000 | 14.161 ms |

These are **hypothetical row-pair cardinalities with aggregate values**, not physical Excel rows or expanded results. Timings exclude workbook IO, parsing, ID construction, Python marshaling, allocation outside the native call and report formatting. Build flags and data distribution may affect times; the wheel's native library need not be byte-identical to this optimized standalone test.

The one-billion-pair case is included as a native unit test, along with invalid inputs and overflow rejection. See the [live synthetic business scenario and its interpretation](impact-audit.md). Independent brute-force oracle checks on bounded groups compare the complete totals and per-left slots, not just their number.
