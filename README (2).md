# Executive Sales Dashboard & KPI Reporting

A fully formula-driven Excel dashboard — no hardcoded numbers, everything recalculates if the underlying data changes. Built on the same public [Sample Superstore dataset](https://github.com/leonism/sample-superstore) used across this portfolio's projects.

**Open `executive_dashboard.xlsx` in Excel or LibreOffice to explore.**

## What this project does

- **Raw Data sheet**: the cleaned dataset loaded as a native Excel Table (`SalesData`) — the Power Query equivalent of an analysis-ready load
- **Summary sheet**: `SUMIFS`-based aggregations by month, category, and region — feeding the dashboard charts directly, so they update live if the raw data changes
- **Dashboard sheet**: 4 KPI cards (Total Revenue, Total Profit, Profit Margin, Average Order Value) plus 3 charts — monthly revenue trend, revenue by category, revenue by region

## Key formulas used

- `SUMIFS(SalesData[Sales], SalesData[Category], ...)` — category/region/month aggregation
- A helper-column distinct-count pattern (`COUNTIF` first-occurrence flag) to get **true distinct order count** for Average Order Value — the same problem DAX solves with `DISTINCTCOUNT()`
- All KPI cards are formulas referencing each other (e.g. margin = profit ÷ revenue), not typed-in numbers

## Verified against the SQL analysis

Every KPI on this dashboard matches the SQL results from the companion [Retail Sales Performance Analytics](../retail-sales-analytics) project exactly — $2,297,201 revenue, $286,397 profit, 12.5% margin, $459 AOV — confirming both pipelines independently produce the same numbers.

## Tools used

Excel (formulas, Tables, native charts) · Power Query-style data prep · KPI/DAX-equivalent measure design

## Data source

[Sample Superstore dataset](https://github.com/leonism/sample-superstore), a widely-used public retail sales dataset.

---
Built by [Jyoshna Naluvala](https://www.linkedin.com/in/jyoshnanaluvala) — naluvalajyoshna25@gmail.com
