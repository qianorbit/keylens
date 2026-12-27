# Commercial hypothesis: reconcile meaning before reconciling totals

KeyLens is a narrow Excel join-control product, not an ERP replacement. Its value proposition is reducing the cost of proving a join respects a business identifier, and prioritizing confirmed wrong/missed pairs by an explicitly defined quantity-times-price exposure. The discussion below is a product hypothesis, not verified buying intent, pricing, or a claim of exclusive invention.

## Why a correct-looking total is not enough

A reconciliation workflow needs more than numerical equality:

1. A stored cell's underlying type/value and its displayed identifier may differ.
2. A data importer maps the underlying cells into a different representation.
3. A normal join can therefore produce a different set of row identities from a join on the agreed displayed business key.
4. A row-count or net-amount check can pass when a wrong pair and a missed pair cancel.
5. Reviewing every row is expensive. A useful control shows both the source evidence and the size of the affected quantity-times-price amounts, without expanding a many-to-many join just to measure them.

Displayed identity must actually be the stated business rule. If `00123` and `123` mean the same item, intentionally normalizing the two values may be correct. The tool must not choose the rule for the customer.

## Independent evidence and alternatives

| Primary source | Evidence | Commercial implication |
| --- | --- | --- |
| [Microsoft Dynamics 365 invoice matching](https://learn.microsoft.com/en-us/dynamics365/finance/accounts-payable/accounts-payable-invoice-matching) | Accounts payable workflows have configured controls for invoice prices, quantities and tolerances against purchase orders and product receipts. Total and per-line variances can matter. | Buyers already understand discrepancy review. A narrow upstream check can complement these controls; it cannot replace three-way matching, approval, tax, discount or actual-posting logic. |
| [pandas issue #61539](https://github.com/pandas-dev/pandas/issues/61539), including maintainer comment | Cell read semantics follow stored data rather than Excel display rules. Per-cell formatting inference was deliberately not made a pandas responsibility. A converter to string is not a request to render a number according to the Excel format. | This is a documented seam, not a claim that pandas is faulty at its own API. Retaining workbook-level evidence before import is valuable when display semantics are contractual. |
| [pandas merge documentation](https://pandas.pydata.org/docs/reference/api/pandas.merge.html) | `validate` checks expected key multiplicity; `indicator` provides matched/unmatched categories. | Use both in ordinary join pipelines. They cannot prove that the imported key represents what the original user saw. A pass is not proof of correct business identity. |
| [dbt data tests](https://docs.getdbt.com/reference/resource-properties/data-tests) | In particular, uniqueness and relationship tests validate model data and referential consistency. | A custom test can implement customer rules once the required evidence is in the model. KeyLens focuses on capturing the original XLSX evidence; do not propose replacing dbt. |
| [Great Expectations uniqueness](https://docs.greatexpectations.io/docs/reference/learn/data_quality_use_cases/uniqueness/) | Framework for expressing and continuously testing data quality rules, including identifier uniqueness. | Complement existing assertions with a source-to-import pair comparison. Generic frameworks can also be extended. |
| [DataComPy pandas comparison](https://capitalone.github.io/datacompy/pandas_usage.html) | Compares two DataFrames and describes differing rows/values, including quantitative columns. | Good choice after data is read. The original Excel format and cell location are not inherently part of a DataFrame. Use comparison tools downstream; investigate KeyLens for the workbook ingress step. |

Existing platforms can implement similar functionality using custom controls. The primary sources establish the workflow and representation problem, not the frequency of incidents, market size, willingness to pay, or an absolute world-first.

## The recurring multi-workbook opportunity

A second narrow workflow is repeatedly reconciling many supplier sheets and alternative product catalogues before accepting the next published master. For a known authoritative master, check each feed against that master. For peer-to-peer consistency across every source, an all-pairs workflow requires N(N−1)/2 relations. Those are different business controls; all-pairs should not be used simply to report a higher performance ratio.

Relevant official techniques already exist:

- [Power Query merge queries](https://learn.microsoft.com/en-us/power-query/merge-queries-overview) emphasizes matching column types and composite selection order. [Repeated query evaluations](https://learn.microsoft.com/en-us/power-query/multiple-queries) explains how additional source requests can arise. [Table.Buffer](https://learn.microsoft.com/en-us/powerquery-m/table-buffer) can help some workflows but may make others slower due to buffering cost or lost downstream folding.
- [pandas IO guidance](https://pandas.pydata.org/docs/user_guide/io.html) describes ExcelFile reuse for multiple reads; [openpyxl optimized modes](https://openpyxl.readthedocs.io/en/stable/optimized.html) demonstrate streaming read-only processing and lower memory usage.

KeyLens applies the reuse principle to workbook-origin **evidence** and import semantics, without claiming to outperform all Power Query transformations. Reusing logical source preparation inside one audit call avoids repeatedly doing the same expensive workbook preparation for each comparison. It does not skip comparison-specific joins or use a persistent cache. With equally sized files, master-versus-all-candidates does not offer the same theoretical IO reduction as all-pairs; the actual benefit depends on file size, complexity, the required relation set and report construction. A recurring customer with many source files and validated display conventions is a more relevant pilot candidate than a single ad hoc spreadsheet.

## First buyer hypothesis

Start with a recurring procurement or inventory reconciliation delivered as Excel: a business analyst receives a supplier catalogue, maps purchase-order quantities to unit prices, and sends a reviewed output to finance or an operations lead. Their existing pandas/Excel scripts and row-count checks should remain in place.

The daily user is the analyst or data engineer. The possible sponsor is the team owner responsible for accepting the reconciliation. An outsourced reconciliation provider is also a candidate: a reusable control might reduce repeated review effort. A buyer with authoritative identifiers in a governed database and no workbook ingress ambiguity is a poor initial fit.

## Demonstrate, then validate demand

1. Show the synthetic balanced case in the [impact audit guide](impact-audit.md): same row count and same net modeled value, but a wrong and missed line generate nonzero gross exposure. Show the exact cells and rules. Make the difference visible in minutes.
2. Ask an authorized evaluation participant to describe their *existing* identifier convention, input formats, incident history, how review effort is measured, and the responsible sign-off person. Do not collect private workbooks through public GitHub issues.
3. With express written permission, run a small locally controlled retrospective pilot using synthetic or appropriately approved inputs. Keep the existing review process as the independent oracle. Define accepted display rules and the single price/quantity unit plus currency first. Record confirmed discrepancies, excluded rows, review time, and false alarms.
4. Seek approval for a paid continuation only if the control catches independently confirmed issues or demonstrably saves review time. A buyer should decide whether to use internal evaluation or a licensed deployment; see [the actual license](../LICENSE). No license or pricing is promised by this document.
5. Stop if the workbook representation problem is rare, identifiers are intentionally normalized, the pilot adds false alarms faster than it removes review work, or the customer requires unsupported ERP features. Reassess rather than broadening the product without evidence.

Potential economic value is not the same as gross modeled exposure. Only an independent review of what was actually posted, invoiced, received, paid, or corrected can establish realized impact. Do not sell unverified exposure as recovered money.
