# Quality assurance

- Source generator produced 1,216 raw rows. Independent SQLite eligibility and deduplication resulted in 1,200 accepted rows, 12 duplicates, 4 invalid rows excluded.
- 8,580 numerical cache comparisons passed for all-selection workbook. For each accepted line, the ID and month matched independently and all seven calculated numeric values matched. Summary dimension metrics and 4 dashboard formulas matched. Three chart objects and three validation rules present; no cached formula error cells.
- Independent calculation from raw CSV does not import the generator; uses SQLite normalization, eligibility, deduplication, SUM/ROUND, and ratio calculations.
- **Recalculation**: Openpyxl edited only a temporary copy with filters West, Electronics, November 2025. LibreOffice headless opened and saved that copy to XLSX, and independent verification passed the same 8,580 numerical comparisons. Actual selected metrics: gross sales $2,407.40, refund $188.00, net $2,219.40, contribution profit $327.28, 14 sold units, one returned, 7.142857% return rate, 14.74632784% contribution margin. Original workbook unchanged.
- No Microsoft Excel desktop or web execution was performed. Formula caches in original were written by XlsxWriter and independently validated; Excel-compatible behavior supported by successful separate Calc recalculation.
- Static PNG reviewed visually: labels, scales, charts, four KPI cards and synthetic-data disclosure visible; not a screenshot of Excel.
- Only synthetic data used, no credentials/PII/employer records. Source files support reproducibility. Chart object checks confirm charts and ranges exist; visual layout in every spreadsheet app is not guaranteed.
