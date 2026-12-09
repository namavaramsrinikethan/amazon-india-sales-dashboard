# Amazon India Sales, Profit & Operations Dashboard

An interactive Microsoft Excel dashboard built for the Sapphire IQ Innovations Pvt. Ltd. internship project.

## Project overview

This dashboard analyzes 10,000 Amazon India order records across sales, profitability, products, order status, payment methods, fulfillment methods, and shipping states.

## Dashboard sections

1. **Overall Sales & Profit** — total sales, total profit, orders, units sold, average order value, gross profit margin, and monthly trends.
2. **Category & Product Performance** — category-level sales, profit and units, plus the top 10 products by sales.
3. **Order Status & Revenue at Risk** — delivered, shipped, returned and cancelled orders, return and cancellation rates, and the value of returned/cancelled orders.
4. **Payment, Fulfillment & Geography** — sales and profit by payment method and fulfillment type, plus state-level sales, profit and orders.

## Key figures (all statuses)

| Metric | Value |
|---|---:|
| Total orders | 10,000 |
| Total sales | ₹155,789,893.89 |
| Total profit | ₹33,167,008.49 |
| Units sold | 24,926 |
| Average order value | ₹15,578.99 |
| Gross profit margin | 21.29% |

The dataset covers 1 January 2024 to 30 August 2026. 2026 is a partial year.

## Interactivity

The workbook includes slicers for order year, category, payment method, fulfillment, and shipping state. Open the workbook in **Microsoft Excel desktop** to use the interactive PivotTables, charts, and slicers. Compatibility with other spreadsheet applications is not guaranteed.

## Repository contents

- `output/Amazon_India_Sales_Dashboard.xlsx` — final interactive Excel dashboard.
- `output/dashboard_preview.pdf` — PDF preview of the dashboard.
- `output/verification_report.md` — workbook validation summary.
- `scripts/build_dashboard.ps1` — PowerShell build script.
- `scripts/verify_dashboard.ps1` — PowerShell verification script.

## Important metric note

Total sales includes all order statuses. The returned/cancelled order value is shown as a **revenue-at-risk proxy**, not confirmed cash loss or refunds. Profit is zero for cancelled and returned orders in this dataset.

## How to use

1. Download `Amazon_India_Sales_Dashboard.xlsx` from the `output` folder.
2. Open it in Microsoft Excel desktop.
3. Use the slicers at the top of the Dashboard sheet to filter the KPIs and charts.
4. Clear slicer selections to restore the all-record view.


## Technologies Used

- Microsoft Excel
- Excel PivotTables and PivotCharts
- Excel Slicers
- PowerShell
- Markdown
- Git and GitHub

## Data and confidentiality

The source sales dataset is not included in this repository. Only share the workbook, source data, or generated evidence publicly if permitted by the internship provider and the dataset owner.
