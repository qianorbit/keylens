# KeyLens

**The row count matches. The total matches. The reconciliation can still be wrong.**

KeyLens is a local Excel reconciliation control for teams that join orders, supplier catalogues and price lists in pandas. It checks whether the row pairs produced after importing a workbook agree with the identifiers actually displayed in its cells.

The **0.0.2 development version** goes a step further: measure the modeled quantity × unit-price value of wrong and missed pairs, show how those discrepancies can cancel to zero, and rank affected left-side records for review. The workbooks stay on your machine.

| **Proof, not just totals** | **22.37× observed** | **64.52× measured** |
| :-- | :--: | :--: |
| Source cells and modeled wrong/missed pair amounts | 32 wide-catalogue all-pairs public audit, identical JSON (single exploratory run) | Native difference check on 200,000 rows with agreeing display/import group IDs (median, excludes Excel) |

Measured against the archived 0.0.2 development implementation, not competing applications. See the [scope and reproducible workloads](docs/performance.md#current-002-acceleration-repeated-reconciliations-and-native-pair-checks).

[Try released v0.0.1](#try-the-sample) · [Impact audit (development)](docs/impact-audit.md) · [Audit guide](docs/audit-guide.md) · [Performance](docs/performance.md) · [Commercial licensing](#commercial-licensing)

## A reconciliation that passes the wrong checks

An order for Excel's displayed SKU `00123` is incorrectly mapped to a catalogue row for `123`. A genuine order for `00042` is missed when one workbook stores it as a padded number and the other as text. A third order matches correctly.

Under the stated policy that these displays are distinct business identities:

| Check | Expected | Imported as strings |
| --- | ---: | ---: |
| Inner-join row count | 2 | 2 |
| Modeled quantity × price total | 110.00 | 110.00 |
| **Which products match?** | **00042 and 77** | **123 and 77** |

**The count agrees. The amount agrees. The rows do not.**

The synthetic impact audit finds a false-pair amount of 100.00, a missed-pair amount of 100.00, **gross exposure of 200.00**, and **net difference of 0.00**. The wrong and missed amounts cancel. These are same-currency/same-unit hypothetical join amounts, not confirmed losses or money recovered.

For authorized evaluators using the 0.0.2 development build:

```bash
python examples/make_impact_demo.py ./impact-demo
python -m keylens impact impact-demo/impact-orders.xlsx impact-demo/impact-prices-balanced.xlsx --key sku --quantity quantity --unit-price unit_price --mode str
```

The expected exit status is 1: the pair set is wrong even though the net amount is zero. The [impact guide](docs/impact-audit.md) explains both cases, the model, exact API and limits. The inputs are synthetic and reproducible; no customer records or credentials are needed.

## What makes the workbook boundary matter

A spreadsheet can present an identifier differently from the value stored in the file. [pandas maintainer discussion](https://github.com/pandas-dev/pandas/issues/61539) explains the stored-value versus display-format boundary. Standard join/cardinality checks operate on the resulting imported keys. If these already lost a display distinction, passing those checks does not restore the distinction.

KeyLens retains original cells and compares the row identities selected by supported Excel display rules with those selected by pandas. Its narrow purpose is evidence at this boundary, not replacing dataframe joins, generic data tests, or ERP invoice matching. See the [commercial and comparison research](docs/commercial-hypothesis.md).

## Two matches, one wrong product

In the [orders workbook](examples/orders.xlsx), cell A3 stores the number `42` with the number format `00000`. The [product catalogue](examples/products.xlsx) stores the **text** `00042`. They look identical in Excel. Reading both columns with `dtype=str` still yields `"42"` on one side and `"00042"` on the other.

| Source cells (orders ↔ products) | Excel displays | Default pandas import | Import with `dtype=str` |
| --- | --- | --- | --- |
| A2 ↔ A2 | `00123` ↔ `123` | Matches different IDs | Matches different IDs |
| A3 ↔ A3 | `00042` ↔ `00042` | Matches | Misses the pair |
| A4 ↔ A4 | `77` ↔ `77` | Matches | Matches |

If the displayed SKU is the business key, **two** pairs should match. The string import returns **two** pairs, passes a one-to-one check, and still swaps a valid pair for an invalid one. That is the problem KeyLens was built to make visible. If your SKUs are numeric and padding is purely cosmetic, use that business rule instead.

## Try the sample

The following is for authorized evaluators and licensees; [permission is required](LICENSE). Use Python 3.10+ and a wheel from [release v0.0.1](https://github.com/qianorbit/keylens/releases/tag/v0.0.1). Linux x86-64, Linux ARM64 (both glibc 2.28+) and Windows x64 wheels are published. There is no macOS wheel in that release. Use the GitHub artifacts, not a similarly named package from a registry.

From a directory containing the downloaded wheel, install its exact filename. For example, on Linux x86-64:

```bash
python -m pip install ./keylens-0.0.1-py3-none-manylinux_2_28_x86_64.whl
```

Run this from the repository root, or put the two linked workbooks in a local `examples/` directory:

```python
from keylens import audit

report = audit("examples/orders.xlsx", "examples/products.xlsx", key="sku")
for issue in report.issues:
    if issue["code"] in {"FALSE_MATCH", "MISSED_MATCH"}:
        print(issue["code"], issue["left"]["coordinate"], issue["right"]["coordinate"])

# FALSE_MATCH A2 A2
# MISSED_MATCH A3 A3
```

Use `report.summary["modes"]` for per-import counts, `report.issues` for cell evidence, or `report.to_json()` to export a detailed report. Raw values may appear in exports; do not attach them to a public issue.

## Where it fits

| Your question | Start with |
| --- | --- |
| Did the **same records** match under the spreadsheet and import rules? | KeyLens `audit`, before accepting the join. |
| Does this key have the expected one-to-many relationship after import? | [pandas `merge(validate=...)`](https://pandas.pydata.org/docs/reference/api/pandas.merge.html). Its cardinality check complements a row-pair audit. |
| Does the dataset satisfy its schema or an established set of quality rules? | [Pandera schemas](https://pandera.readthedocs.io/en/stable/dataframe_schemas.html) or [Great Expectations](https://docs.greatexpectations.io/docs/reference/learn/data_quality_use_cases/uniqueness/). Keep those checks; they answer a different question. |
| Does the delivered workbook contain the expected keys, row counts and selected values? | KeyLens `verify_merge`, after the join. |

KeyLens does not rewrite workbooks, infer your business rules, or reproduce every Excel display format. An impact audit pass means only that the modeled pair sets agree under the chosen display and import policies, not that invoices, quantities, taxes, discounts, postings or payments are correct. A formula, date, unsupported number format or uncertain long identifier should be reviewed, not silently counted as a clean match. See [supported keys, exclusions and multi-file examples](docs/audit-guide.md).

## Reconcile a network of supplier catalogues

An annual price list, a monthly vendor feed and the master product table may use different stored identifier types. If one approved master is authoritative, compare each supplier to that master. If every relationship must agree, examine all pairs.

```python
from keylens import audit_baseline, audit_all_pairs

tables = {
    "master": "master.xlsx",
    "supplier_a": "supplier-a.xlsx",
    "supplier_b": "supplier-b.xlsx",
}
# Select only the workflow required by your reconciliation policy.
against_master = audit_baseline(tables, reference="master", key=("region", "sku"))
all_relationships = audit_all_pairs(tables, key=("region", "sku"))
print(against_master.status, all_relationships.status)
```

Use actual paths to trusted local workbooks and matching headers. In the optimized development build, each source's preparation is reused within the call; default/string import semantics, independent comparison results and source-cell evidence are retained. No global cache is carried to later calls. A workflow that examines 64 distinct sources has 2,016 relations. It reduces logical source preparation from 4,032 visits to 64 (63× fewer), not the number of relations or validation requirements.

See [the audit guide](docs/audit-guide.md) for selecting the worksheet, evidence and failure policy, and the [commercial research](docs/commercial-hypothesis.md) for choosing the right control.

## Built for large reconciliations

The new development build reused source preparation across a synthetic 32-catalogue all-pairs audit: **129.34 s → 5.78 s** (22.4×) in single exploratory public-call timings, producing byte-identical complete JSON reports. This workload contains 496 relations and 50 rows × 44 columns per catalogue. A separate 64-catalogue, 2,016-relation workload measured **222.73 s → 11.06 s** (20.1×).

An isolated native test on 200,000 rows (100,000 left + 100,000 right), with agreeing display and import group-ID arrays of 200,000 entries each and bounded evidence capacity, improved **20.147 ms → 0.312 ms** (64.52× median). In count-only mode that agreeing-column workload measured 65.2×; a single changed row measured 1.99×. These are different measurement boundaries and input conditions, not a blanket claim about full Excel processing.

The workbook measurements occurred during development work and are not controlled interleaved medians. The wide-workbook comparison also used different logical CPU cores on the same machine. Background load, sheet width, number of catalogues, relation count, key duplication and diagnostic output can change results. Reproduce on your workload rather than treating an observed ratio as a guarantee.

The 0.0.2 development build reduces temporary copies between Python and the Blood kernel. In an isolated million-label benchmark, call time fell from **1.30 s to 0.72 s** and median process peak memory from **252 MiB to 104 MiB**, with identical group IDs. Projected join verification also avoids constructing the Cartesian product; it calculated a billion theoretical expected combinations from 3,000 synthetic source rows without materializing those combinations.

The development weighted kernel was also measured at approximately **1.530 ms** median for 40,000 left rows and 25,000 right rows sharing a key: one billion virtual combinations, with exact aggregate results. That measurement uses preallocated native buffers and excludes Excel reading, key building, input packing and report generation. It is not one billion real workbook rows or an end-to-end workbook throughput result.

These are deliberately scoped measurements, not end-to-end Excel speed claims. [Method, results and reproducible examples](docs/performance.md).

## What's in this repository?

The Python API reads workbook cells with openpyxl and imports them with pandas. A native [Blood](https://github.com/anomalyco/blood) kernel compares groups of keys without materializing the full join just to count differences. A wheel includes that kernel; end users do not need the compiler. [Blood runtime and third-party notices](LICENSES/blood-0.0.25/THIRD-PARTY-NOTICES.md) are included separately from the proprietary KeyLens license.

The published **v0.0.1** wheels were built with Blood **0.0.22**. The **0.0.2 development tree** targets Blood **0.0.25** and adds command-line join/impact audits for CI, multi-table checks, and projected result verification. A source change does not update a previously published wheel. The [audit guide](docs/audit-guide.md#run-an-audit-from-the-command-line-development-version) separates the development CLI from the released Python API.

## Commercial licensing

KeyLens is proprietary. Public source and release artifacts are available for inspection; other uses, including evaluation and commercial deployment, require prior written permission from [qianorbit](https://github.com/qianorbit) under the [license](LICENSE).

[Request evaluation or commercial terms](https://github.com/qianorbit/keylens/issues/new?title=KeyLens%20licensing%20inquiry). Mention your platform and whether you need internal use or redistribution; **do not post workbooks, account details or contract terms**. For a bug report, use synthetic IDs and a minimal example.
