# Performance and scale

[Home](../README.md) · [Audit guide](audit-guide.md)

These are development-tree measurements, not results from the published v0.0.1 wheel or service-level guarantees. They use synthetic inputs and local execution. No external workbook data was used.

## Current 0.0.2 acceleration: repeated reconciliations and native pair checks

These comparisons use the archived 0.0.2 development implementation at [0ad67f7](https://github.com/qianorbit/keylens/commit/0ad67f7) and the new optimized development wheel, both built with Blood 0.0.24. The tested old/new native shared-library SHA-256 digests were `48f3aef8158a57472b1ee744e72526a6adbc796eeb9d9c6bfa7dd53101e4b7fb` and `ceb63717ee8b14f73a2dc648d44acc2d04daf5faae813f905a5c430ae906e720`, respectively. These are workload-specific comparisons, not a benchmark against Power Query, pandas, or every reconciliation product.

### All-pairs workbook workflows: reuse the source preparation

Comparing all possible pairs of N supplier catalogues creates N(N−1)/2 independent comparisons. Instead of repeatedly opening and preparing a particular worksheet, KeyLens now reuses the prepared source evidence within **one** multi-table audit call, keyed by path, sheet and that call's key specification. The source preparation still collects cell-format evidence and executes separate default/string pandas parse semantics; the two pandas parses share an ExcelFile handle. This is one logical preparation per source key, not a promise of one physical file read. For 64 distinct sources the pair-by-pair strategy visits 4,032 source preparations (two per relation); the new reuse strategy needs 64 logical preparations, a 63× reduction in that preparation count, not a 63× audit speed claim.

Each relation still computes its own comparison/group identities and creates its own evidence. There is no process-wide cache, cross-run reuse, skipped pair validation or assumption that identical workbook names mean identical contents. The next public call rereads its inputs. Use stable local files for the duration of a workflow.

The standard synthetic supplier catalogues each contain 24 rows and 12 columns; the wide-catalogue workload uses 50 rows and 44 columns per catalogue. They contain stored numeric, text, padded and mixed identifiers, composite keys, and selected deliberately problematic cells. Every old/new full JSON report is byte-identical, including the selected evidence. Timings below measure the public audit call after import and before JSON serialization, including local workbook reading, import and report construction. They are **single exploratory runs**, not interleaved medians: the archived measurements and candidate runs occurred at different times during a concurrent build/test session. Environmental load can affect these ratios. Use the reproducible runner to measure your actual machine.

| Catalogues | Relations | Archived call | Optimized call | Observed ratio | Process peak RSS (old → new) |
| ---: | ---: | ---: | ---: | ---: | ---: |
| 12 | 66 | 4.710 s | 0.604 s | 7.80× | 93.3 → 92.8 MiB |
| 25 | 300 | 28.801 s | 1.852 s | 15.55× | 103.2 → 103.2 MiB |
| 32 (wide) | 496 | 129.339 s | 5.781 s | **22.37×** | 118.4 → 119.6 MiB |
| 40 | 780 | 54.423 s | 4.234 s | 12.85× | 124.2 → 123.1 MiB |
| 64 | 2,016 | 222.728 s | 11.059 s | 20.14× | 178.5 → 175.9 MiB |

In the 64-catalogue case, both results contain 5,087 false matches and 4,244 missed matches. The complete 20,872,191-byte JSON report had SHA-256 `dc0d797ea5c87325675120eb410d7fdb42e00abd1028e671bb830e436225ebf5`. JSON serialization, separately timed, took 0.391/0.509 s; it is excluded from the table's public-call times. For the wide 32-catalogue run the output was 6,693,147 bytes, with SHA-256 `a293f22498f171cc390987239a49637c37616eb57a02607f46178b2d1a90878d`, 2,191 false and 1,812 missed matches. Its two samples were pinned to different logical CPU cores on the same host during concurrent work; import-inclusive and serialization-inclusive total was approximately 20.07× versus the 22.37× public-call ratio. The 64-catalogue import-inclusive and serialization-inclusive total was approximately 18.63×. These observations do not establish precise speedups attributable solely to the optimization under controlled load.

A 25-catalogue **master-reference** run, not an all-pairs run, took 1.435 → 0.785 s in single exploratory calls. Choose the master-reference API when that is your actual business rule: it avoids unrelated comparisons rather than trying to accelerate them. The multi-table cache removes repeated preparation but retains more input evidence during the call; its memory trade-off will vary with workbook sizes and result counts.

### Isolated native difference check: unchanged columns

A high-cardinality native check used 200,000 rows (100,000 left, 100,000 right), two prepacked group-ID columns of 200,000 entries each (display and import), and preallocated output, verified exact output bytes, and took nine shuffled, interleaved timed rounds of seven calls per sample on pinned CPU 3 of the Linux host, with the final repeat on the otherwise idle core. The inputs in the first two cases represent identical display/import group columns. The native kernel can prove they agree, avoiding full difference enumeration. A divergent-column case still performs the general comparison.

| Native workload | Archived median | Optimized median | Speedup |
| --- | ---: | ---: | ---: |
| Identical columns, output capacity 20 examples | 20.147 ms | 0.312 ms | **64.52×** |
| Identical columns, count-only output | 20.211 ms | 0.310 ms | **65.2×** |
| One changed row, count-only output | 20.405 ms | 10.228 ms | 1.99× |

The first result's output SHA-256 is `52a3e0804d93dc525ec3c67ef8ac5b01756ecf0513e36f3c19435e4c82cb5d29`. An independent nine-round single-call interleaved measurement of the same 200,000-row equal-column example path returned 38.644 → 0.381 ms (101.5×); with nonidentical columns it recorded 35.585 → 14.689 ms (2.42×). Both runs used the exact old/new native artifacts above, and matched bytes. Differences between measurements show why a single peak ratio should not be generalized.

These figures exclude Excel IO, decoding, pandas, group-ID creation, buffer packing and reports. The count-only and bounded-example representations are different modes. They do not mean that a full workbook audit or a highly changed join is 65× faster. Checked bounds, argument validation and trap detection remain enabled.

### Reproduce the workbook workload

Generate one set of fictional workbooks using [the benchmark runner](../benchmarks/reconciliation.py). Install the archived and current wheels into separate compatible Python environments. Use the same input directory and single CPU, with background load minimized. Run several interleaved measurements and compare full report hashes.

```sh
python benchmarks/reconciliation.py generate ./bench-fixtures --vendors 64
/path/to/archived-python benchmarks/reconciliation.py run ./bench-fixtures multi-pairs-64 archived.json --save-json
/path/to/current-python benchmarks/reconciliation.py run ./bench-fixtures multi-pairs-64 current.json --save-json
```

The runner reports import, public-operation and serialization intervals separately, with report hash and Linux peak RSS. Workbook generation and report export are outside the public-operation interval. Freshly generated XLSX container metadata may differ, so preserve the same generated fixture set for the comparison rather than regenerating inputs between runs. See [commercial evaluation and alternatives](commercial-hypothesis.md) for when repeated source preparation matters in practice.

The sections below preserve earlier verified measurements, not new-build numbers.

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
