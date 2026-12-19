# Sales Performance Analysis (Excel)

An Excel analysis of 200 sales orders (January–June 2026) across products, regions and months. It covers data cleaning, lookups, profit calculations, quality checks and a dashboard.

**File:** `Sales_Performance_Review.xlsx`

## Key findings

- **Recommendation: cap standard discounts at 20%.** Profit margin falls from about 36% on full-price orders to 13% at 21–30% off, and the 4 orders discounted over 50% lost money.
- **Totals:** about $50.7K in net sales and $11.7K in gross profit, a 23.1% margin, from 647 units.
- **Data quality:** 15 of 200 records flagged for review (6 blank regions, 5 missing quantities, 4 discounts over 50%), plus 9 inconsistently typed regions that were cleaned.
- **Trends:** May had the highest sales (about $11.6K). North led all regions (about $16.1K). Office products sold the least but had the best margin (about 40%).

## What's in the workbook

| Sheet | Contents |
|---|---|
| Overview | Purpose and sheet guide |
| Products | Product list with prices and cost rates |
| Orders | Raw order records, including messy data |
| Calculations | Cleaned regions, product lookups, sales, cost, profit and review flags |
| Dashboard | KPIs, monthly and regional summaries, charts |
| Key Findings | Recommendation and answers to the analysis questions |

## Skills used

- **Data cleaning:** TRIM, PROPER and IF to standardize regions and handle blanks
- **Lookups:** VLOOKUP with IFERROR
- **Calculations:** net sales, cost, gross profit and margin per order
- **Quality control:** IF/OR rule flagging records for review, with conditional formatting
- **Summaries:** SUMIFS, SUMIF, COUNTIF and AVERAGE
- **Visualization:** KPI dashboard with line and bar charts

Based on a guided project from Coursera's *Microsoft Excel: Learn with Projects* Specialization.
