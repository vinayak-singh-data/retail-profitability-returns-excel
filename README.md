# Retail Profitability & Returns | Excel Analytics Case Study

**Educational portfolio project** • Synthetic e-commerce and store order-line data • USD • 2025

![Dashboard preview — static rendering of independently computed synthetic metrics](images/dashboard_preview.png)

## Business question

Which categories and regions drive sales and contribution profit, and where do returns create a potential margin risk? This case demonstrates how an analyst could turn a noisy transaction export into a checked, filter-driven Excel reporting workflow. It is not a real client engagement or evidence of employer results.

## Explore the workbook

Open `Retail_Profitability_Returns.xlsx` in Excel. On **Dashboard**, select Region, Category and Month in the amber cells (B4, B5, B6). The four headline cards follow all three selectors. The monthly trend always displays the full year while honoring Region and Category. Region comparison ignores Region alone; Category comparison ignores Category alone; both honor the other filters. These comparisons are intentionally useful for context instead of showing only the currently selected dimension. Charts use formula-driven Summary ranges.

| Worksheet | Contents |
|---|---|
| Dashboard | Four KPI cards, three charts, filter selections, metric scope |
| Summary | Formula-driven overall, monthly, regional and category aggregations |
| Clean | 1,200 deduplicated and normalized order lines, with calculated row-level metrics |
| Raw | 1,216 unmodified synthetic source lines, with deliberately injected anomalies |
| Cleaning log | Record-level exclusion/normalization log, source CSV row number and reason |
| Guide | Data definitions, formulas, methodology, assumptions, refresh notes |

The workbook is a bounded 1,200-line snapshot; it recalculates existing formula ranges when the selected filters change. To append or replace data, adapt and rerun the Python generator and verification rather than assuming Excel automatically extends its fixed SUMIFS ranges.

## Data cleaning, quality, and reproducibility

- Seeded synthetic generation produces 100 valid lines per month. No names, addresses, personal identifiers, credentials, or employer data.
- Retain original source in **Raw** and `data/raw_orders.csv`.
- Normalize region/category whitespace and letter case. Deduplicate exact repeated line IDs (12 in this source). In a real system, conflicting duplicates should be quarantined and verified, not silently discarded.
- Exclude four deliberately malformed records: nonpositive units, returns greater than units, unknown region, invalid discount.
- **1,216 raw rows = 1,200 accepted + 12 duplicate exclusions + 4 invalid exclusions**. The cleaning log records 135 events including 119 normalization events and 16 exclusions. Cleansed input rows remain separate from calculated Excel columns.
- For real-world ingestion, additionally validate data types, time zones, business keys, currency and return timing, and reconcile to source ledger totals before relying on results.

## Metric definitions

| Measure | Formula / convention |
|---|---|
| Gross sales | Units × unit price × (1 − discount rate), rounded to cents per line |
| Refunds | Returned units × discounted unit price, rounded to cents per line |
| Net sales | Gross sales − refunds |
| Net cost of goods | (Units − returned units) × unit cost |
| Return handling | Returned units × handling cost per unit |
| Contribution profit | Net sales − net cost of goods − outbound cost − return handling |
| Unit return rate | SUM(returned units) / SUM(units) |
| Contribution margin | SUM(contribution profit) / SUM(net sales) |

The worksheet uses ROUND, TEXT, SUMIFS and IFERROR. Return rate and contribution margin are ratio-of-sums, not averages of individual row percentages. Where a denominator is zero the workbook displays 0%; interpret this as not applicable rather than evidence of zero returns or zero margin. Contribution profit is **not financial-statement net profit**. It assumes returned inventory is fully restockable and the related unit cost is recovered; excludes fixed overhead, tax, payment fees, inventory damage and other expenses. Returns are attributed to original sale month (not return-processing month); transactions represent order lines, not unique customer orders.

## Findings for this fictional dataset

| KPI | 2025 result |
|---|---:|
| Discounted gross sales | $298,160.00 |
| Refunds | $31,164.45 |
| Net sales | $266,995.55 |
| Contribution profit | $79,321.01 |
| Contribution margin | 29.71% |
| Sold units | 3,579 |
| Returned units | 377 |
| Unit return rate | 10.53% |

1. **Electronics is the largest category by net sales** ($130,694.70) and also leads contribution dollars ($23,884.46), yet its contribution margin (18.28%) is the lowest. Examine product mix, discounts, acquisition cost and return handling before making pricing decisions.
2. **Apparel has the highest unit return rate** (16.52%) while its contribution margin is strongest (46.25%). A sensible next investigation would compare item/size-level return reasons, not infer a cause from category alone.
3. **West leads regional contribution profit** ($18,317.41), while North has the highest regional margin (31.09%). Distinguish absolute contribution from rate when allocating further analysis.
4. **September has the highest net sales** ($26,267.10), whereas December has the highest contribution profit ($7,462.06). Revenue volume and profitable contribution need not peak together. July's 14.44% unit return rate is the highest monthly rate; inspect the mix and denominator before drawing causal conclusions.

These findings describe the deterministic synthetic data only. The generation intentionally varies cost and return probabilities by category/channel to supply practice signals. No forecast, causal claim, financial recommendation, or real commercial improvement is asserted.

## Reproduce and verify

Python 3 with `XlsxWriter`, `openpyxl`, and `matplotlib`:

```bash
python -m pip install -r requirements.txt
python analysis/build_case.py
python analysis/verify_case.py
python analysis/preview.py
```

The verification script independently normalizes/deduplicates/checks raw CSV data using SQLite, computes metrics with SQL, and compares 8,580 numerical workbook caches against independent results (including all line-level calculations, Summary values, and headline KPI caches). It also checks formula presence, 3 charts, 3 data validations, and absence of cached formula errors. The static PNG is computed from these independently verified numbers, not a screenshot of Excel. See `analysis/qa_results.json` for complete results.

## Files

- `Retail_Profitability_Returns.xlsx` — interactive workbook
- `data/` — source CSV, cleaned input CSV, cleaning log
- `analysis/` — deterministic generator, independent verifier, preview generator, QA outputs
- `images/dashboard_preview.png` — static all-selection dashboard preview
- `requirements.txt` — reproducibility dependencies

## Limitations and usage

This project was created as an original supported portfolio exercise. A portfolio owner should reproduce it, inspect formulas, and explain the methodology in their own words before an interview. Keep the synthetic-data disclosure and do not present the fictional findings as personal employment experience. The distribution contains no access tokens or personal/employer files.

### Recalculation test

A separate test copy was edited with the dashboard selectors set to **West / Electronics / 2025-11** and recalculated using LibreOffice Calc, not Microsoft Excel. The independent verifier passed all **8,580** numerical comparisons again, including the changed headline amounts: net sales **$2,219.40**, contribution profit **$327.28**, unit return rate **1/14 = 7.14%**, contribution margin **14.75%**. The original all-selection workbook was not modified. Results are recorded in `analysis/qa_filtered_recalc.json`. The workbook uses standard Excel formulas; the Microsoft Excel desktop application and Excel Web were not exercised in this environment.
