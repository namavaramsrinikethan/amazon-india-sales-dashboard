# Verification Report — Sapphire IQ Amazon India Sales Dashboard

**Final Workbook:** `D:\Amazon_India_Dashboard_Project\output\Amazon_India_Sales_Dashboard.xlsx`  
**Build Script:** `D:\Amazon_India_Dashboard_Project\scripts\build_dashboard.ps1`  
**Verification Script:** `D:\Amazon_India_Dashboard_Project\scripts\verify_dashboard.ps1`  
**Rendered Preview:** `D:\Amazon_India_Dashboard_Project\evidence\dashboard_preview.pdf` (440,133 bytes, 5 landscape pages)  
**Validation Logs:** `D:\Amazon_India_Dashboard_Project\evidence\build_log.txt`, `D:\Amazon_India_Dashboard_Project\evidence\verify_log.txt`  
**Excel Host Used:** Desktop Microsoft Excel `16.0` (`Build 20625`, `C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE`)

---

## 1. Summary of Validation Results

- **Total Automated Checks Run:** `52`
- **Passed:** `52`
- **Failed:** `0`
- **Input Integrity:** Neither `input\Amazon Sales Data India.xlsx` nor `input\Amazon India Dashboard Sapphire IQ.pdf` was modified.

---

## 2. Structural & Native Excel Object Verification

| Object / Check | Expected | Verified Result | Status |
|---|---|---|---|
| Worksheets | `Dashboard` (visible), `Data` (visible), `Pivot_Engine` (hidden) | `Dashboard (-1)`, `Data (-1)`, `Pivot_Engine (0)` | PASS |
| Opening Active Sheet | `Dashboard` (cursor at `B2`) | `Dashboard` | PASS |
| Structured Table (`SalesData`) | `A1:V10001` (10,000 rows × 22 cols) | `$A$1:$V$10001` (10,000 rows × 22 cols) | PASS |
| Unique `Order_ID`s | 10,000 | 10,000 | PASS |
| `Order_Date` Typing | Genuine Excel serial date (`yyyy-mm-dd`) | Numeric `Double` (`45394` on `B2`, `yyyy-mm-dd`) | PASS |
| Shared `PivotCache` | 1 cache bound to `SalesData` | `PivotCaches = 1` | PASS |
| Native `PivotTable`s | 16 on `Pivot_Engine` | `16` (`RefreshAll` succeeded cleanly) | PASS |
| Native `PivotChart`s | 15 on `Dashboard` (`PivotLayout != null`, titled, 0 overlaps) | `15` native `PivotChart`s, all titled, 0 overlaps | PASS |
| Native `SlicerCache`s | 5 (`Order_Year`, `Category`, `Payment_Method`, `Fulfillment`, `Ship_State`) | `5`, each connected to all `16` PivotTables, unfiltered on open | PASS |
| Formula Errors (`Dashboard` & `Data`) | 0 errors | `0` errors | PASS |

### Documented Helper Columns Added to `SalesData` (`N:V`)
All 13 original columns (`A:M`) and values are preserved unchanged (`Order_Date` converted from text to Excel serial date):
- `Order_Year` (`=YEAR(B2)`): Numeric order year (`2024`, `2025`, `2026`) for slicer & annual slicing.
- `Order_Month` (`=DATE(YEAR(B2),MONTH(B2),1)`): Month-start Excel date (`mmm yyyy`) for chronological monthly trend sorting.
- `Completed_Sales_INR` (`=IF(OR(L2="Delivered",L2="Shipped"),H2,0)`): Gross order value for Delivered + Shipped orders.
- `At_Risk_Sales_INR` (`=IF(OR(L2="Cancelled",L2="Returned"),H2,0)`): Gross order value for Cancelled + Returned orders.
- `Delivered_Flag`, `Shipped_Flag`, `Returned_Flag`, `Cancelled_Flag`, `At_Risk_Orders`: Binary `1`/`0` status indicator columns ensuring `GETPIVOTDATA` status-count and rate KPIs remain valid even when a filtered slice has `0` rows for a specific status.

---

## 3. Verified Numerical Totals (Unfiltered State)

All values below were read directly from the `Dashboard` worksheet's `GETPIVOTDATA`-linked cells inside desktop Microsoft Excel `16.0` and compared against independent Python (`Decimal` / `pandas`) calculations from the source XML:

| KPI / Metric | Dashboard Cell | Verified Value | Independent Source Truth | Diff |
|---|---|---|---|---|
| Total Sales (All Statuses) | `B18` | ₹155,789,893.89 | ₹155,789,893.89 | 0.00 |
| Total Profit | `F18` | ₹33,167,008.49 | ₹33,167,008.49 | 0.00 |
| Total Orders | `J16` | 10,000 | 10,000 | 0 |
| Units Ordered (All Statuses) | `N16` | 24,926 | 24,926 | 0 |
| Average Order Value (AOV) | `R18` | ₹15,578.99 | ₹15,578.9894 | 0.00 |
| Gross Profit Margin % | `V16` | 21.29% (`0.2129`) | 21.2896% | 0.0000 |
| Delivered + Shipped Margin % | `V18` | 23.67% (`0.2367`) | 23.6669% | 0.0000 |
| Delivered Orders | `B78` | 8,147 | 8,147 | 0 |
| Shipped Orders | `F78` | 868 | 868 | 0 |
| Returned Orders | `J78` | 485 | 485 | 0 |
| Cancelled Orders | `N78` | 500 | 500 | 0 |
| Return Rate % | `J80` | 4.85% | 4.85% | 0.0000 |
| Cancellation Rate % | `N80` | 5.00% | 5.00% | 0.0000 |
| Cancelled + Returned Value (At-Risk) | `R80` | ₹15,648,742.64 | ₹15,648,742.64 | 0.00 |
| Delivered + Shipped Sales | `V80` | ₹140,141,151.25 | ₹140,141,151.25 | 0.00 |

> **Reconciliation Note:** Independent `Decimal` summation of the exact XML values in `input\Amazon Sales Data India.xlsx` confirms Delivered + Shipped sales equal `₹140,141,151.25` (`140141151.24999999999263`) and Cancelled + Returned sales equal `₹15,648,742.64` (`15648742.63999999998186`), summing to exactly `₹155,789,893.89` (a `₹0.05` rounding difference compared to the prompt's `₹140,141,151.30` / `₹15,648,742.59` reference note).

---

## 4. Interactive Slicer Cross-Filtering Verification

| Test Scenario | Orders (Actual / Exp) | Sales (Actual / Exp) | Profit (Actual / Exp) | Returned / Cancelled | Top-10 Pivot Rows | Status |
|---|---|---|---|---|---|---|
| `Order_Year = 2025` + `Category = Electronics & Mobiles` | `1,108` / `1,108` | ₹45,276,237.38 / ₹45,276,237.38 | ₹9,612,227.26 / ₹9,612,227.26 | `65` / `49` | `5` (Electronics only) | PASS |
| Sparse: `Category = Pantry & Groceries` + `Ship_State = Rajasthan` | `56` / `56` | ₹84,586.54 / ₹84,586.54 | ₹16,950.54 / ₹16,950.54 | `1` / `4` | — | PASS |
| Clear All Slicers | `10,000` / `10,000` | ₹155,789,893.89 / ₹155,789,893.89 | Restored | Restored | Restored | PASS |

---

## 5. Technical Note on Environment & COM Host Selection

During execution, standard `New-Object -ComObject Excel.Application` resolved via `HKCU` registry override to Kingsoft WPS Office (`et.exe`, Version `12.0`), which failed on `CreatePivotTable` (`0x8FE33002`). Both scripts were engineered to launch `C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE` directly and bind via the Windows Running Object Table (`GetRunningObjectTable`) without modifying the user's registry, ensuring 100% genuine Microsoft Excel `16.0` object creation and verification.
