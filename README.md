# Jewellery Sales Analytics Dashboard (Excel)

A fully interactive sales analytics dashboard built in **pure Microsoft Excel**: no Power BI, no macros, no add-ins.

![Main dashboard](LinkedIn_Main_Dashboard.png)
![Advanced analytics](LinkedIn_Advanced_Analytics.png)

## What it does
Four live dropdown filters (**Year, Outlet, Channel, Category**) drive every number, chart and sentence on the page.

- **12 KPI tiles** with year-on-year change: net sales, gross profit, margin, invoices, AOV, units, target achievement, discount, repeat customers, diamond share, gold grams, diamond carats
- **Auto insights**: sentences built by formulas that rewrite themselves when filters change
- **Monthly sales vs target and prior year** (combo chart)
- **Category, metal and channel mix**, outlet scorecard, top-10 designs, salesperson leaderboard
- **Seasonality heatmap**: outlet × month
- **2026 forecast**: seasonal index × damped trend, with a low–high range
- **What-if simulator**: price, discount, gold rate, footfall and price elasticity → profit impact and verdict
- **Target achievement gauge**
- **Pareto (80/20) / ABC analysis** of designs
- **Statistical health check**: volatility (CV), peak-season share, discount ↔ margin correlation, weekend uplift, outlet concentration

## How it is built
- `Data` sheet: one row per invoice (Excel Table), plus formula helper columns
- `Analysis` sheet: the engine. Every figure is `SUMIFS` / `COUNTIFS` / `INDEX-MATCH` / `LARGE` reading the dashboard filters.
- `Targets` and `Lists` sheets: editable inputs (blue text)
- `build_dashboard.py`: generates the workbook with openpyxl
- `excel_recalc_export.py`: opens it in Excel, recalculates, checks for formula errors and exports the PDF/PNG previews

## Data
All transactions, names and targets are **sample (synthetic) data** generated for demonstration: 4,071 invoices across 6 outlets, 2024–2025. They are not real company figures.

## Files
| File | What it is |
|---|---|
| `Jewellery_Sales_Analytics_Dashboard.xlsx` | The dashboard. Open it in Excel and change the filters in row 5. |
| `LinkedIn_Carousel.pdf` | 2-page PDF preview |
| `LinkedIn_Main_Dashboard.png`, `LinkedIn_Advanced_Analytics.png` | Screenshots |
| `build_dashboard.py`, `excel_recalc_export.py` | Build and export scripts |
