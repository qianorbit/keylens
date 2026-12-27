# KeyLens

**The join returned the right number of rows. Did it match the right products?**

KeyLens audits Excel joins for teams that reconcile orders, catalogues and supplier exports in pandas. It compares the pairs of rows pandas would join with the pairs implied by the identifiers shown in the workbooks. When they disagree, it points to the original cells. The workbooks stay on your machine. Use trusted local workbooks; spreadsheet parsing is not a sandbox.

[Try the sample](#try-the-sample) · [Audit guide](docs/audit-guide.md) · [Performance](docs/performance.md) · [Release downloads](https://github.com/qianorbit/keylens/releases) · [Commercial licensing](#commercial-licensing)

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

KeyLens does not rewrite workbooks, infer your business rules, or reproduce every Excel display format. A formula, date, unsupported number format or uncertain long identifier should be reviewed, not silently counted as a clean match. See [supported keys, exclusions and multi-file examples](docs/audit-guide.md).

## Built for scale

The 0.0.2 development build reduces temporary copies between Python and the Blood kernel. In an isolated million-label benchmark, call time fell from **1.30 s to 0.72 s** and median process peak memory from **252 MiB to 104 MiB**, with identical group IDs. Projected join verification also avoids constructing the Cartesian product; it calculated a billion theoretical expected combinations from 3,000 synthetic source rows without materializing those combinations.

These are deliberately scoped measurements, not end-to-end Excel speed claims. [Method, results and reproducible examples](docs/performance.md).

## What's in this repository?

The Python API reads workbook cells with openpyxl and imports them with pandas. A native [Blood](https://github.com/anomalyco/blood) kernel compares groups of keys without materializing the full join just to count differences. A wheel includes that kernel; end users do not need the compiler. [Blood runtime and third-party notices](LICENSES/blood-0.0.24/THIRD-PARTY-NOTICES.md) are included separately from the proprietary KeyLens license.

The published **v0.0.1** wheels were built with Blood **0.0.22**. The **0.0.2 development tree** targets Blood **0.0.24** and adds a command-line audit for CI. A source change does not update a previously published wheel. The [audit guide](docs/audit-guide.md#run-an-audit-from-the-command-line-development-version) separates the development CLI from the released Python API.

## Commercial licensing

KeyLens is proprietary. Public source and release artifacts are available for inspection; other uses, including evaluation and commercial deployment, require prior written permission from [qianorbit](https://github.com/qianorbit) under the [license](LICENSE).

[Request evaluation or commercial terms](https://github.com/qianorbit/keylens/issues/new?title=KeyLens%20licensing%20inquiry). Mention your platform and whether you need internal use or redistribution; **do not post workbooks, account details or contract terms**. For a bug report, use synthetic IDs and a minimal example.
