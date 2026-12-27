# Audit the value of mismatched join pairs

[Home](../README.md) · [Join audit guide](audit-guide.md) · [Commercial hypothesis](commercial-hypothesis.md)

A correct row count is not a correct reconciliation. A correct total is not necessarily a correct reconciliation either.

KeyLens 0.0.2 development adds a **quantity × unit price impact audit** for an inner join between two local workbooks. Under the explicit business rule that the supported Excel display identifiers determine equality, compare the value attached to expected row pairs against those from one chosen pandas import mode. The result is a modeled discrepancy, not an accounting loss, a confirmed overpayment or a recoverable claim.

This workflow is intended for authorized evaluators and licensees under the [KeyLens license](../LICENSE). It is not in the published v0.0.1 wheel.

## Reproduce the same-count, same-total failure

Create an isolated directory of three synthetic files:

```sh
python examples/make_impact_demo.py ./impact-demo
```

The generator refuses to overwrite existing inputs. Every value is fictional. In this example, we stipulate identical item units and a single currency for all records.

| Orders cell | Stored and formatted SKU | Quantity |
| --- | --- | ---: |
| A2 | numeric 123 shown as `00123` | 5 |
| A3 | numeric 42 shown as `00042` | 2 |
| A4 | numeric 77 shown as `77` | 1 |

| Prices cell | Stored and formatted SKU | Unit price in balanced workbook |
| --- | --- | ---: |
| A2 | numeric 123 shown as `123` | 20 |
| A3 | text `00042` | 50 |
| A4 | numeric 77 shown as `77` | 10 |

The expected inner join uses the displayed SKU as identity; the compared join reads pandas string representations.

- **False pair:** orders A2 ↔ prices A2. It models 5 × 20 = **100**, though the displayed identifiers disagree.
- **Missed pair:** orders A3 ↔ prices A3. It should model 2 × 50 = **100**, but the string import misses it.
- **Common pair:** orders A4 ↔ prices A4. Both representations model 1 × 10 = **10**.

| Metric | Balanced case | Unequal-price case |
| --- | ---: | ---: |
| Expected pairs | 2 | 2 |
| Imported pairs | 2 | 2 |
| Expected modeled value | 110.00 | 160.00 |
| Imported modeled value | 110.00 | 110.00 |
| Common modeled value | 10.00 | 10.00 |
| False-pair value | 100.00 | 100.00 |
| Missed-pair value | 100.00 | 150.00 |
| Gross exposure | **200.00** | **250.00** |
| Net difference (imported − expected) | **0.00** | **−50.00** |

The third file changes the missed pair's unit price from 50 to 75. Both cases are join failures under the stated display policy even though each join returns two rows. In particular, a zero net difference in the balanced case conceals two different business records.

## Run the impact audit from Python or CI

Using the development build, run:

```python
from keylens import audit_impact

report = audit_impact(
    "impact-demo/impact-orders.xlsx", "impact-demo/impact-prices-balanced.xlsx",
    key="sku", left_quantity="quantity", right_unit_price="unit_price",
    mode="str", quantity_scale=0, price_scale=2,
)
assert report.status == "fail"
assert report.summary["expected_pairs"] == report.summary["imported_pairs"] == 2
assert report.summary["expected_value"] == report.summary["imported_value"] == "110.00"
assert report.summary["false_value"] == "100.00"
assert report.summary["missed_value"] == "100.00"
assert report.summary["gross_value"] == "200.00"
assert report.summary["net_value"] == "0.00"

for issue in report.issues:
    if issue["code"] == "ROW_IMPACT":
        print(issue["left"]["coordinate"], issue["gross_value"], issue["net_value"])
```

Select `mode="default"` for the default pandas import or `mode="str"` for a string import. The mode is mandatory. The quantity and price scales are each integers from 0 to 6: values outside the stated precision are refused instead of rounded. Report amounts are exact fixed-decimal strings, with the combined value scale equal to quantity scale plus price scale. The consistent source currency and compatible quantity/price units must be established externally; the tool does not infer or convert them.

The command-line equivalent:

```sh
python -m keylens impact impact-demo/impact-orders.xlsx impact-demo/impact-prices-balanced.xlsx --key sku --quantity quantity --unit-price unit_price --mode str --quantity-scale 0 --price-scale 2
```

Exit **0** means the complete modeled display and imported pair sets agree. Exit **1** means false or missed pairs, including zero-value or mutually canceling differences. Exit **2** means an input error or incomplete assessment. A pass is not approval of a broader invoice, payment, or accounting process. Add `--json report.json` only when you need a new local evidence file; keep it private, because reports may include original identifiers, coordinates, input hashes and aggregate amounts.

## How the amounts are defined

Let E be the set of left/right row-identity pairs under the supported Excel display rules and I the set under the selected import mode. Let `v(i,j) = quantity(i) × unit_price(j)`, with both quantities and prices explicitly interpreted at the selected scales.

| Metric | Definition |
| --- | --- |
| Expected | Sum of v for E |
| Imported | Sum of v for I |
| Common | Sum for E ∩ I |
| False | Sum for I minus E |
| Missed | Sum for E minus I |
| Gross | False + missed |
| Net | Imported − expected, equivalent to false − missed |

A single row may pair with several rows on the other side. The exposure then includes every distinct pair, not just every left record once. Do not interpret gross as a sum of unique invoice amounts, a cost avoided or a write-off. It measures disagreement under this model. A net of zero does not clear a nonzero false or missed pair count, including pairs carrying a zero amount.

For large workloads, KeyLens groups keys and uses aggregate values and counts rather than materializing a many-to-many join just to calculate the model. Ranked left-side evidence helps focus investigation (bounded to 0–1000 examples per requested category; counts and weighted totals remain exact); it is not a substitute for checking the original source files and the complete reconciliation policy.

## Boundaries

- Use two local `.xlsx` workbooks, row 1 headers, and a defined inner-join key. Composite keys follow the supported ordered-key rules.
- Confirm that the displayed IDs are the actual business identities and that your importer corresponds to the selected pandas mode. Do not automatically apply this audit to an actual pipeline using arbitrary converters, custom formatting, canonical numeric IDs or unrelated filtering.
- Amounts require exact fixed-scale, nonnegative quantities and unit prices. Numeric amounts using General, simple zero masks, supported grouping masks, or the built-in Excel numeric currency/accounting format IDs 3–8 and 37–44 use the stored amount, not the rounded display. Text amounts must be strict decimal strings without grouping separators or currency signs. Formatting does not establish currency/unit identity. Dates, percentages, scaled/scientific/hidden formats, uncertain precision and unsupported custom formats are excluded; digits already lost in Excel cannot be recovered. No tax, discounts, shipping, currency conversion, unit conversion, rebates, returns or posted accounting amounts are modeled.
- Any blank or partially blank composite key makes the impact audit incomplete: there is no established business identity to value. Unsupported or indeterminate key/measure values, unavailable import comparison or overflow cannot establish trustworthy complete exposure. Incomplete evidence produces no trusted totals; native overflow raises an error. Review these before interpreting totals. Never equate an incomplete report to zero impact.
- Preserve the original files and protect any reports containing identifiers and cell evidence. The source workbooks are not rewritten; run the tool on trusted local files, not untrusted uploads.
