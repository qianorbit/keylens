# Auditing an Excel join

Use KeyLens when the identifier **as displayed in a spreadsheet** is meaningful. A local workbook preserves both the stored value and its number format; an already-imported DataFrame may no longer tell you whether `42` was shown as `42` or `00042`. Microsoft explains this distinction in [Keeping leading zeros and large numbers](https://support.microsoft.com/en-us/excel/keeping-leading-zeros-and-large-numbers).

## Choose the right check

- **Two inputs:** `audit(left, right, key=...)` compares which source rows match under the default pandas import, a string import, and the supported Excel display rules. If a production importer applies its own converters or normalization, these are not simulated; check the actual delivered workbook using `verify_merge`.
- **One master, several feeds:** `audit_baseline(tables, reference=..., key=...)` compares each candidate with a named master. Use `audit_all_pairs(tables, key=...)` only when every pair of feeds matters.
- **A completed merge:** `verify_merge(sources, result, ...)` compares expected keys and their multiplicities with a result workbook. Supply an explicit `columns` mapping when copied cell values matter. Without it you are checking keys and counts, not all payload fields.

### Example: compare supplier catalogues against a master

Replace the paths and headers with your own. All input tables in this example use `region` and `sku` in header row 1. A path selects the first sheet; `Table` lets you name a sheet explicitly.

```python
from keylens import Table, audit_baseline

tables = {
    "master": Table("catalogue.xlsx", sheet="Products"),
    "north": "supplier-north.xlsx",
    "south": "supplier-south.xlsx",
}
audit = audit_baseline(tables, reference="master", key=("region", "sku"))
print(audit.status)  # pass, review or fail
```

Pass composite keys in a consistent order. Pairwise `audit` also accepts `left_sheet` and `right_sheet`, each a name or a zero-based index.

### Example: accept or reject a merged deliverable

```python
from keylens import verify_merge

result = verify_merge(
    {"orders": "orders.xlsx", "catalogue": "catalogue.xlsx"},
    "delivery.xlsx",
    key="sku",
    join="left",
    columns={
        "qty": ("orders", "quantity"),
        "unit_price": ("catalogue", "price"),
    },
)
print(result.status)
```

Here `delivery.xlsx` should retain the orders, join on `sku`, and carry the source quantities and prices into the named output columns. If the output key header differs from the source key header, pass `result_key`.

Available join modes: `inner`, `left`, `right`, `outer`, `left_anti` and `right_anti`. Source mapping order matters: left starts with the **first** source and right with the **last**. For multiple sources, an inner key must appear in every source; an outer key may appear in any. Anti modes retain keys exclusive to the selected end source. Arbitrary filtering, cross joins and aggregates are outside the verifier's contract.

## Read the evidence, not just the total

| Pairwise report field | What it means |
| --- | --- |
| `expected_pairs` | Number of source-row pairs under the supported display rules. Repeated keys can produce more than one pair. |
| `false_matches` / `missed_matches` | Distinct affected row pairs across available import modes. Do not sum per-mode counts; the same pair can appear in both. |
| `modes` | Counts for each available mode (`default`, `str`, `display`). Inspect the mode that matches your importer. |
| `risk_counts` | Reasons to review, such as duplicate keys, join expansion, null matching or leading zeros. A risk is not necessarily a wrong pair. |
| `excluded_rows` / `errors` | Indeterminate display keys and unavailable import comparisons. Zero confirmed differences is not an all-clear if an import failed or rows were excluded. |

The fields above are under `report.summary`. `report.issues` gives workbook, sheet, cell coordinate, stored value, format and interpreted key for sampled evidence. `max_examples` caps samples per issue category, not the counts. See the [bundled reproduction](../examples/reproduce.py) for explicit row-pair assertions.

**Supported inputs:** local `.xlsx` files, row 1 headers, text identifiers and nonnegative integers of up to 15 digits using `General` or an all-zero number format such as `00000`. Formulas, Excel errors, dates, merged key cells, unsupported formats and overlong numeric identifiers require review. KeyLens does not recalculate formulas or recover digits already lost in Excel. For two inputs, [pandas import options](https://pandas.pydata.org/docs/reference/api/pandas.read_excel.html) and the original workbook formatting both matter.

## Build the development version locally

This is a source-build path for authorized users, not a published PyPI release. Install the official [Blood 0.0.24 compiler](https://github.com/anomalyco/blood/releases/tag/v0.0.24), Python 3.10+ and the appropriate native toolchain. From a clean checkout:

```bash
python -m venv .venv
# Linux: activate .venv and place the Blood compiler and clang on PATH
. .venv/bin/activate
python -m pip install build
blood --version
python -m build
python -m pip install dist/keylens-0.0.2-py3-none-linux_x86_64.whl
keylens --version
```

The install filename shown is for a native Linux x86-64 build; select the actual wheel produced on your platform. The build refuses an incorrect Blood compiler version or an unsupported target. A local Linux wheel is not automatically a manylinux wheel: portable release tags require the dedicated policy check in the release workflow. The existing v0.0.1 GitHub Release remains unchanged.

## Run an audit from the command line (development version)

This command is for an authorized installation built from the development source, **not** the published v0.0.1 wheels. It writes no files by default:

```bash
python -m keylens audit examples/orders.xlsx examples/products.xlsx --key sku
```

Use `--fail-on-issues` to turn findings into a failing exit status for CI. Exit **0** means the audit completed without triggering your chosen failure policy. Exit **1** means that policy found a mismatch, a missed pair or a risk. Exit **2** means the audit could not finish reliably (for example, an unavailable import mode or indeterminate rows) or encountered an input/output error. Do not treat exit 2 as a clean run.

Repeat `--key` in order for a composite key, e.g. `--key region --key sku`. Pass `--json report.json` only if you want a detailed local file: it can contain actual cell values. The command refuses to overwrite an existing report. For shared build logs, prefer the default count summary and keep evidence files access-controlled.

[Back to the project overview](../README.md)
