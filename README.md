# Superstore Sales & Profitability Analysis

An end-to-end Excel analysis of 10,194 Superstore order lines (Jan 2023 – Dec 2026). The project cleans the data, builds pivot tables and a print-ready KPI dashboard, and turns the results into recommendations on discounting, product mix, regions, customer segments and returns.

## Business Questions

- How much does the business sell and earn, and at what margin?
- Which categories, sub-categories, regions and customer segments make or lose money?
- How do discounts affect profit?
- How have sales and profit changed from 2023 to 2026?
- How much revenue is lost to returns?

## Key Findings

| Metric | Value |
|---|---|
| Total sales | $2,326,534 |
| Total profit | $292,297 |
| Profit margin | 12.6% |
| Total orders | 5,111 |
| Average order value | $455.20 |
| Return rate (orders) | 5.8% |

- **Technology** gives 36% of sales but 50% of profit. **Furniture** gives 32% of sales but only about 7% of profit (2.6% margin).
- **Tables, Bookcases and Supplies** are loss-making sub-categories (about $22.6K lost combined).
- **Discounts are the biggest profit leak.** Lines with no discount earn a 29.6% margin. Lines discounted 30% or more lose $136K in total.
- **West** is the strongest region (15.0% margin). **Central** has the lowest margin (7.9%).
- **Home Office** has the best margin (14.0%) and **Consumer** the lowest (11.6%).
- Sales grew 29.8% in 2025 and 21.4% in 2026, and profit rose every year.
- About 7.8% of sales (by order line) were returned.

## Workbook Structure

| Sheet | Purpose |
|---|---|
| Dashboard | 6 KPI tiles, 7 charts and a key insights panel (A4 landscape, print-ready) |
| Read_Me | Sheet index, method and notes |
| Summary_KPIs | Headline KPIs, editable as-of date, regional manager table, data-quality checks |
| Category_Analysis, SubCategory_Analysis, Region_Analysis, Segment_Analysis, Discount_Analysis, Monthly_Trend, Returns_Analysis | Pivot tables behind each chart |
| Working_Orders | Cleaned data table (`Sales_Data`) with `Date_Status` and `Return_Status` helper columns |
| Raw_Orders | Original data, untouched |
| People, Returns | Lookup tables (regional managers, returned orders) |

## Methodology

1. Keep the raw data untouched in `Raw_Orders`.
2. Copy it to `Working_Orders`, convert to an Excel Table (`Sales_Data`) and add helper columns.
3. Run data-quality checks (blanks, non-positive sales, date logic, duplicates, orphaned returns).
4. Build seven pivot tables and pivot charts from `Sales_Data`.
5. Calculate KPIs with formulas (`SUMIFS`, `COUNTIFS`, `COUNTA(UNIQUE())`) in `Summary_KPIs`.
6. Assemble the dashboard, with insight text written as formulas so it updates with the data.
7. Cross-check the results with an independent recalculation.

## Data Quality Notes

- No missing values, no non-positive sales or quantities, and no ship dates before order dates.
- Two pairs of identical line items (ignoring Row ID) were kept and documented.
- Some order dates are later than the report as-of date. They are flagged `Future` in `Date_Status` but kept in totals. The as-of date is editable in `Summary_KPIs!B8`.

## Tools

Microsoft Excel (Excel Tables, pivot tables, pivot charts, formulas). Python was used only to verify results.

> Excel 365 is recommended because the Total Orders KPI uses `UNIQUE()`. After changing the data, use **Data → Refresh All**.

## Repository Contents

```
├── Superstore_Sales_Analysis_Final.xlsx                              # workbook with data, pivots and dashboard
├── Superstore Sales & Profitability Analysis - Project Report.pdf    # full written report
├── Screenshot 2026-12-16 103424.png                                  # dashboard screenshot
├── Screenshot 2026-12-16 103442.png                                  # dashboard screenshot
├── Screenshot 2026-12-16 103454.png                                  # dashboard screenshot
└── README.md
```

## Recommendations

1. Add an approval step for discounts above 20–30%.
2. Reprice or review costs for Tables, Bookcases, Supplies and Machines.
3. Prioritise Technology (Copiers, Phones, Accessories) and high-margin Paper.
4. Investigate discounting and product mix in the Central region.
5. Target Home Office and Corporate customers.
6. Track return reasons and reduce the main causes.

## Author

**SHARVARI BHATKAR** · BSc Computer Science 
