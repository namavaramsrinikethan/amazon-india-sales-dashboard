<#
.SYNOPSIS
    Builds the Sapphire IQ - Amazon India Sales Dashboard Excel workbook using native desktop Excel COM automation.
.DESCRIPTION
    Reads input\Amazon Sales Data India.xlsx strictly read-only, creates a new workbook with:
      - Data worksheet (SalesData Excel Table with true Excel dates & documented helper columns)
      - Pivot_Engine worksheet (shared PivotCache, 13 native PivotTables)
      - Dashboard worksheet (all 4 assignment sections, 12 GETPIVOTDATA KPI cards, 15 native PivotCharts, 5 connected Slicers)
#>

[CmdletBinding()]
param(
    [string]$ProjectRoot = "D:\Amazon_India_Dashboard_Project",
    [string]$OutputPath = ""
)

$ErrorActionPreference = "Stop"

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path $ProjectRoot "output\Amazon_India_Sales_Dashboard.xlsx"
}

$InputPath = Join-Path $ProjectRoot "input\Amazon Sales Data India.xlsx"
$EvidenceDir = Join-Path $ProjectRoot "evidence"
$OutputDir = Split-Path -Parent $OutputPath
$LogPath = Join-Path $EvidenceDir "build_log.txt"

New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null
New-Item -ItemType Directory -Force -Path $EvidenceDir | Out-Null

function Write-Log {
    param([string]$Message)
    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    $line = "[$ts] $Message"
    Write-Output $line
    Add-Content -Path $LogPath -Value $line -Encoding UTF8
}

if (Test-Path $LogPath) { Remove-Item $LogPath -Force }
Write-Log "Starting Amazon India Sales Dashboard build..."
Write-Log "InputPath : $InputPath"
Write-Log "OutputPath: $OutputPath"

if (-not (Test-Path $InputPath)) {
    throw "Input workbook not found at $InputPath"
}

# Temp candidate path so existing final output is never corrupted mid-build
$TempOutPath = Join-Path $OutputDir ("_tmp_build_" + [guid]::NewGuid().ToString("N") + ".xlsx")

# Excel constants
$xlDatabase = 1
$xlRowField = 1
$xlColumnField = 2
$xlSum = -4157
$xlCount = -4112
$xlDescending = 2
$xlAscending = 1
$xlAutomatic = -4105
$xlTop = -4160
$xlColumnClustered = 51
$xlBarClustered = 57
$xlLineMarkers = 65
$xlPrimary = 1
$xlSecondary = 2
$xlCategory = 1
$xlValue = 2
$xlAxisCrossesMaximum = 2
$xlLegendPositionBottom = -4107
$xlLegendPositionTop = -4160
$xlLabelPositionOutsideEnd = 2
$xlDataLabelsShowValue = 2
$xlCenter = -4108
$xlLeft = -4131
$xlRight = -4152
$xlVAlignCenter = -4108
$xlSheetHidden = 0
$xlSheetVisible = -1
$xlEdgeTop = 8
$xlEdgeBottom = 9
$xlEdgeLeft = 7
$xlEdgeRight = 10
$xlContinuous = 1
$xlThin = 2
$xlMedium = -4138
$xlWorkbookDefault = 51

# Palette (BGR integer helper for Excel RGB)
function Rgb([int]$r, [int]$g, [int]$b) {
    return $r + ($g * 256) + ($b * 65536)
}

$CLR_NAVY       = Rgb 15 23 42      # #0F172A Header dark slate-navy
$CLR_BLUE_DARK  = Rgb 30 58 138     # #1E3A8A Section banner / primary series
$CLR_BLUE_MED   = Rgb 37 99 235     # #2563EB Primary chart accent
$CLR_TEAL       = Rgb 13 148 136    # #0D9488 Profit / positive accent
$CLR_AMBER      = Rgb 217 119 6     # #D97706 Amazon amber / secondary accent
$CLR_CORAL      = Rgb 220 38 38     # #DC2626 Loss / cancellation accent
$CLR_ORANGE     = Rgb 234 88 12     # #EA580C Return accent
$CLR_SLATE_DARK = Rgb 51 65 85      # #334155 Dark text
$CLR_SLATE_MUTED= Rgb 100 116 139   # #64748B Subtitle / muted label
$CLR_CARD_BG    = Rgb 255 255 255   # #FFFFFF Card surface
$CLR_CANVAS_BG  = Rgb 248 250 252   # #F8FAFC Dashboard background
$CLR_BORDER     = Rgb 203 213 225   # #CBD5E1 Subtle border
$CLR_NOTE_BG    = Rgb 241 245 249   # #F1F5F9 Callout background
$CLR_WHITE      = Rgb 255 255 255

$excel = $null
$excelProc = $null
$inWb = $null
$wb = $null
$SeedPath = Join-Path $OutputDir ("_seed_" + [guid]::NewGuid().ToString("N") + ".xlsx")

function Release-Com($obj) {
    if ($null -ne $obj) {
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) | Out-Null } catch {}
    }
}

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

public static class RotHelper {
    [DllImport("ole32.dll")]
    private static extern int GetRunningObjectTable(int reserved, out IRunningObjectTable prot);
    [DllImport("ole32.dll")]
    private static extern int CreateBindCtx(int reserved, out IBindCtx ppbc);

    public static object GetWorkbookByPath(string targetPath) {
        IRunningObjectTable rot;
        if (GetRunningObjectTable(0, out rot) != 0 || rot == null) return null;
        IEnumMoniker enumMon;
        rot.EnumRunning(out enumMon);
        enumMon.Reset();
        IMoniker[] mons = new IMoniker[1];
        IBindCtx ctx;
        CreateBindCtx(0, out ctx);
        string normTarget = System.IO.Path.GetFullPath(targetPath).ToLowerInvariant();
        IntPtr fetched = Marshal.AllocHGlobal(4);
        try {
            while (enumMon.Next(1, mons, fetched) == 0) {
                string name;
                mons[0].GetDisplayName(ctx, null, out name);
                if (!string.IsNullOrEmpty(name) && name.ToLowerInvariant() == normTarget) {
                    object obj;
                    if (rot.GetObject(mons[0], out obj) == 0) return obj;
                }
            }
        } finally {
            Marshal.FreeHGlobal(fetched);
        }
        return null;
    }
}
"@

try {
    $ExcelExe = "C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE"
    if (-not (Test-Path $ExcelExe)) {
        throw "Desktop Microsoft Excel not found at $ExcelExe"
    }

    Write-Log "Staging read-only seed copy and launching desktop Microsoft Excel 16..."
    Copy-Item -Path $InputPath -Destination $SeedPath -Force
    Unblock-File -Path $SeedPath -ErrorAction SilentlyContinue
    $excelProc = Start-Process -FilePath $ExcelExe -ArgumentList ("/x `"" + $SeedPath + "`"") -PassThru

    $deadline = (Get-Date).AddSeconds(30)
    while ((Get-Date) -lt $deadline) {
        Start-Sleep -Milliseconds 500
        try {
            $inWb = [RotHelper]::GetWorkbookByPath($SeedPath)
            if ($null -ne $inWb) {
                $excel = $inWb.Application
                break
            }
        } catch {}
    }
    if ($null -eq $excel) {
        throw "Timed out attaching to Microsoft Excel via Running Object Table."
    }

    if ($excel.Name -ne "Microsoft Excel" -or -not ($excel.Version -like "16.*")) {
        throw ("Attached to unexpected spreadsheet host: Name={0}, Version={1}" -f $excel.Name, $excel.Version)
    }

    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false
    $excel.EnableEvents = $false
    Write-Log ("Attached to {0} Version {1} (Build {2}, PID {3})" -f $excel.Name, $excel.Version, $excel.Build, $excelProc.Id)

    # 1. Read source data from seed copy (input workbook itself is untouched)
    $inWs = $inWb.Worksheets.Item("Sheet1")
    $raw = $inWs.Range("A1:M10001").Value2
    $inWb.Close($false)
    Release-Com $inWs
    Release-Com $inWb
    $inWb = $null
    if (Test-Path $SeedPath) { Remove-Item $SeedPath -Force -ErrorAction SilentlyContinue }
    Write-Log "Source data loaded into memory (10,001 rows x 13 cols); seed workbook closed."

    # Convert Order_Date text (col 2) to Excel serial date (OADate)
    $rowCount = $raw.GetLength(0)
    $colCount = $raw.GetLength(1)
    $outArr = New-Object 'object[,]' $rowCount, $colCount

    for ($r = 1; $r -le $rowCount; $r++) {
        for ($c = 1; $c -le $colCount; $c++) {
            $val = $raw[$r, $c]
            if ($r -gt 1 -and $c -eq 2) {
                $dt = [datetime]::ParseExact([string]$val, "yyyy-MM-dd", [System.Globalization.CultureInfo]::InvariantCulture)
                $outArr[($r - 1), ($c - 1)] = $dt.ToOADate()
            } else {
                $outArr[($r - 1), ($c - 1)] = $val
            }
        }
    }
    Write-Log "Converted Order_Date strings to OLE Automation date serials."

    # 2. Create destination workbook
    $wb = $excel.Workbooks.Add()
    # Ensure exactly 3 sheets: Dashboard, Pivot_Engine, Data
    while ($wb.Worksheets.Count -lt 3) {
        $wb.Worksheets.Add() | Out-Null
    }
    while ($wb.Worksheets.Count -gt 3) {
        $wb.Worksheets.Item($wb.Worksheets.Count).Delete()
    }

    $wsDash  = $wb.Worksheets.Item(1)
    $wsPivot = $wb.Worksheets.Item(2)
    $wsData  = $wb.Worksheets.Item(3)

    $wsDash.Name  = "Dashboard"
    $wsPivot.Name = "Pivot_Engine"
    $wsData.Name  = "Data"

    # Set clean workbook font default
    $wb.Styles.Item("Normal").Font.Name = "Segoe UI"
    $wb.Styles.Item("Normal").Font.Size = 10

    # 3. Populate Data worksheet + Excel Table SalesData
    Write-Log "Populating Data worksheet and creating SalesData table..."
    $wsData.Range("A1:M10001").Value2 = $outArr

    # Documented helper column headers (N1:V1)
    $helperHeaders = @(
        "Order_Year",
        "Order_Month",
        "Completed_Sales_INR",
        "At_Risk_Sales_INR",
        "Delivered_Flag",
        "Shipped_Flag",
        "Returned_Flag",
        "Cancelled_Flag",
        "At_Risk_Orders"
    )
    for ($i = 0; $i -lt $helperHeaders.Count; $i++) {
        $wsData.Cells.Item(1, 14 + $i).Value2 = $helperHeaders[$i]
    }

    # Create Excel Table SalesData over A1:V10001
    $tableRange = $wsData.Range("A1:V10001")
    $lo = $wsData.ListObjects.Add(1, $tableRange, $null, 1) # xlSrcRange=1, xlYes=1
    $lo.Name = "SalesData"
    $lo.TableStyle = "TableStyleMedium2"

    # Apply helper formulas cleanly across DataBodyRange
    $wsData.Range("N2:N10001").Formula = "=YEAR(B2)"
    $wsData.Range("O2:O10001").Formula = "=DATE(YEAR(B2),MONTH(B2),1)"
    $wsData.Range("P2:P10001").Formula = '=IF(OR(L2="Delivered",L2="Shipped"),H2,0)'
    $wsData.Range("Q2:Q10001").Formula = '=IF(OR(L2="Cancelled",L2="Returned"),H2,0)'
    $wsData.Range("R2:R10001").Formula = '=IF(L2="Delivered",1,0)'
    $wsData.Range("S2:S10001").Formula = '=IF(L2="Shipped",1,0)'
    $wsData.Range("T2:T10001").Formula = '=IF(L2="Returned",1,0)'
    $wsData.Range("U2:U10001").Formula = '=IF(L2="Cancelled",1,0)'
    $wsData.Range("V2:V10001").Formula = '=IF(OR(L2="Cancelled",L2="Returned"),1,0)'

    # Number formatting on Data sheet
    $wsData.Range("B2:B10001").NumberFormat = "yyyy-mm-dd"
    $wsData.Range("E2:E10001").NumberFormat = "#,##0"
    $wsData.Range("F2:F10001").NumberFormat = "₹#,##0.00"
    $wsData.Range("G2:G10001").NumberFormat = "0.0%"
    $wsData.Range("H2:I10001").NumberFormat = "₹#,##0.00"
    $wsData.Range("N2:N10001").NumberFormat = "0"
    $wsData.Range("O2:O10001").NumberFormat = "mmm yyyy"
    $wsData.Range("P2:Q10001").NumberFormat = "₹#,##0.00"
    $wsData.Range("R2:V10001").NumberFormat = "0"

    $wsData.Columns.Item("A:V").AutoFit() | Out-Null
    $wsData.Rows.Item(1).Font.Bold = $true

    # Force full calculation before creating PivotCache
    $excel.CalculateFull()
    Write-Log "SalesData table created and calculated."

    # 4. Create single shared PivotCache and all PivotTables on Pivot_Engine
    Write-Log "Creating shared PivotCache and PivotTables on Pivot_Engine..."
    $pc = $wb.PivotCaches().Create($xlDatabase, "SalesData")
    $allPivots = New-Object System.Collections.ArrayList

    function New-Pivot {
        param([string]$Name, [int]$Row, [int]$Col)
        $dest = $wsPivot.Cells.Item($Row, $Col)
        $pt = $pc.CreatePivotTable($dest, $Name)
        $pt.RowAxisLayout(1) # xlTabularRow = 1
        $pt.ColumnGrand = $true
        $pt.RowGrand = $true
        $pt.HasAutoFormat = $false
        $allPivots.Add($pt) | Out-Null
        return $pt
    }

    function Add-SumField($pt, [string]$SrcField, [string]$Caption, [string]$NumFmt) {
        $df = $pt.AddDataField($pt.PivotFields($SrcField), $Caption, $xlSum)
        $df.NumberFormat = $NumFmt
        return $df
    }

    function Add-CountField($pt, [string]$SrcField, [string]$Caption, [string]$NumFmt) {
        $df = $pt.AddDataField($pt.PivotFields($SrcField), $Caption, $xlCount)
        $df.NumberFormat = $NumFmt
        return $df
    }

    # 4.1 pt_KPI (Row 3, Col A) - feeds all KPI cards
    $ptKPI = New-Pivot -Name "pt_KPI" -Row 3 -Col 1
    Add-SumField   $ptKPI "Total_Sales_INR"     "Total Sales"       "₹#,##0.00" | Out-Null
    Add-SumField   $ptKPI "Profit_INR"          "Total Profit"      "₹#,##0.00" | Out-Null
    Add-CountField $ptKPI "Order_ID"            "Total Orders"      "#,##0"     | Out-Null
    Add-SumField   $ptKPI "Quantity"            "Total Units"       "#,##0"     | Out-Null
    Add-SumField   $ptKPI "Completed_Sales_INR" "Completed Sales"   "₹#,##0.00" | Out-Null
    Add-SumField   $ptKPI "At_Risk_Sales_INR"   "At-Risk Sales"     "₹#,##0.00" | Out-Null
    Add-SumField   $ptKPI "Delivered_Flag"      "Delivered Orders"  "#,##0"     | Out-Null
    Add-SumField   $ptKPI "Shipped_Flag"        "Shipped Orders"    "#,##0"     | Out-Null
    Add-SumField   $ptKPI "Returned_Flag"       "Returned Orders"   "#,##0"     | Out-Null
    Add-SumField   $ptKPI "Cancelled_Flag"      "Cancelled Orders"  "#,##0"     | Out-Null
    Add-SumField   $ptKPI "At_Risk_Orders"      "At-Risk Orders"    "#,##0"     | Out-Null
    $ptKPI.DataPivotField.Orientation = $xlColumnField

    # 4.2 pt_Monthly (Row 12, Col A) - 32 months
    $ptMonthly = New-Pivot -Name "pt_Monthly" -Row 12 -Col 1
    $pfMonth = $ptMonthly.PivotFields("Order_Month")
    $pfMonth.Orientation = $xlRowField
    $pfMonth.NumberFormat = "mmm yyyy"
    $pfMonth.AutoSort($xlAscending, "Order_Month")
    Add-SumField $ptMonthly "Total_Sales_INR" "Monthly Sales"  "₹#,##0" | Out-Null
    Add-SumField $ptMonthly "Profit_INR"      "Monthly Profit" "₹#,##0" | Out-Null
    $ptMonthly.DataPivotField.Orientation = $xlColumnField

    # 4.3 pt_Cat_Sales (Row 55, Col A)
    $ptCatSales = New-Pivot -Name "pt_Cat_Sales" -Row 55 -Col 1
    $pfCS = $ptCatSales.PivotFields("Category")
    $pfCS.Orientation = $xlRowField
    Add-SumField $ptCatSales "Total_Sales_INR" "Category Sales" "₹#,##0" | Out-Null
    $pfCS.AutoSort($xlDescending, "Category Sales")

    # 4.4 pt_Cat_Profit (Row 68, Col A)
    $ptCatProfit = New-Pivot -Name "pt_Cat_Profit" -Row 68 -Col 1
    $pfCP = $ptCatProfit.PivotFields("Category")
    $pfCP.Orientation = $xlRowField
    Add-SumField $ptCatProfit "Profit_INR" "Category Profit" "₹#,##0" | Out-Null
    $pfCP.AutoSort($xlDescending, "Category Profit")

    # 4.5 pt_Cat_Units (Row 81, Col A)
    $ptCatUnits = New-Pivot -Name "pt_Cat_Units" -Row 81 -Col 1
    $pfCU = $ptCatUnits.PivotFields("Category")
    $pfCU.Orientation = $xlRowField
    Add-SumField $ptCatUnits "Quantity" "Units Ordered" "#,##0" | Out-Null
    $pfCU.AutoSort($xlDescending, "Units Ordered")

    # 4.6 pt_Top10_Products (Row 94, Col A)
    $ptTop10 = New-Pivot -Name "pt_Top10_Products" -Row 94 -Col 1
    $pfProd = $ptTop10.PivotFields("Product")
    $pfProd.Orientation = $xlRowField
    $dfTop10 = Add-SumField $ptTop10 "Total_Sales_INR" "Product Sales" "₹#,##0"
    $pfProd.PivotFilters.Add(1, $dfTop10, 10) | Out-Null # xlTopCount = 1
    $pfProd.AutoSort($xlDescending, "Product Sales")

    # 4.7 pt_Status_Orders (Row 115, Col A)
    $ptStatus = New-Pivot -Name "pt_Status_Orders" -Row 115 -Col 1
    $pfSt = $ptStatus.PivotFields("Order_Status")
    $pfSt.Orientation = $xlRowField
    Add-CountField $ptStatus "Order_ID" "Orders" "#,##0" | Out-Null
    $pfSt.AutoSort($xlDescending, "Orders")

    # 4.8 pt_Cat_RetCanc (Row 128, Col A)
    $ptCatRetCanc = New-Pivot -Name "pt_Cat_RetCanc" -Row 128 -Col 1
    $pfCRC = $ptCatRetCanc.PivotFields("Category")
    $pfCRC.Orientation = $xlRowField
    Add-SumField $ptCatRetCanc "Returned_Flag"  "Returned Orders"  "#,##0" | Out-Null
    Add-SumField $ptCatRetCanc "Cancelled_Flag" "Cancelled Orders" "#,##0" | Out-Null
    $ptCatRetCanc.DataPivotField.Orientation = $xlColumnField
    $pfCRC.AutoSort($xlDescending, "Cancelled Orders")

    # 4.9 pt_Cat_AtRisk (Row 142, Col A)
    $ptCatAtRisk = New-Pivot -Name "pt_Cat_AtRisk" -Row 142 -Col 1
    $pfCAR = $ptCatAtRisk.PivotFields("Category")
    $pfCAR.Orientation = $xlRowField
    Add-SumField $ptCatAtRisk "At_Risk_Sales_INR" "Cancelled + Returned Value" "₹#,##0" | Out-Null
    $pfCAR.AutoSort($xlDescending, "Cancelled + Returned Value")

    # 4.10 pt_Pay_Sales (Row 155, Col A)
    $ptPaySales = New-Pivot -Name "pt_Pay_Sales" -Row 155 -Col 1
    $pfPS = $ptPaySales.PivotFields("Payment_Method")
    $pfPS.Orientation = $xlRowField
    Add-SumField $ptPaySales "Total_Sales_INR" "Sales" "₹#,##0" | Out-Null
    $pfPS.AutoSort($xlDescending, "Sales")

    # 4.11 pt_Pay_Profit (Row 168, Col A)
    $ptPayProfit = New-Pivot -Name "pt_Pay_Profit" -Row 168 -Col 1
    $pfPP = $ptPayProfit.PivotFields("Payment_Method")
    $pfPP.Orientation = $xlRowField
    Add-SumField $ptPayProfit "Profit_INR" "Profit" "₹#,##0" | Out-Null
    $pfPP.AutoSort($xlDescending, "Profit")

    # 4.12 pt_Ful_Sales (Row 181, Col A)
    $ptFulSales = New-Pivot -Name "pt_Ful_Sales" -Row 181 -Col 1
    $pfFS = $ptFulSales.PivotFields("Fulfillment")
    $pfFS.Orientation = $xlRowField
    Add-SumField $ptFulSales "Total_Sales_INR" "Sales" "₹#,##0" | Out-Null
    $pfFS.AutoSort($xlDescending, "Sales")

    # 4.13 pt_Ful_Profit (Row 193, Col A)
    $ptFulProfit = New-Pivot -Name "pt_Ful_Profit" -Row 193 -Col 1
    $pfFP = $ptFulProfit.PivotFields("Fulfillment")
    $pfFP.Orientation = $xlRowField
    Add-SumField $ptFulProfit "Profit_INR" "Profit" "₹#,##0" | Out-Null
    $pfFP.AutoSort($xlDescending, "Profit")

    # 4.14 pt_State_Sales (Row 205, Col A)
    $ptStateSales = New-Pivot -Name "pt_State_Sales" -Row 205 -Col 1
    $pfSS = $ptStateSales.PivotFields("Ship_State")
    $pfSS.Orientation = $xlRowField
    Add-SumField $ptStateSales "Total_Sales_INR" "Sales" "₹#,##0" | Out-Null
    $pfSS.AutoSort($xlDescending, "Sales")

    # 4.15 pt_State_Profit (Row 222, Col A)
    $ptStateProfit = New-Pivot -Name "pt_State_Profit" -Row 222 -Col 1
    $pfSP = $ptStateProfit.PivotFields("Ship_State")
    $pfSP.Orientation = $xlRowField
    Add-SumField $ptStateProfit "Profit_INR" "Profit" "₹#,##0" | Out-Null
    $pfSP.AutoSort($xlDescending, "Profit")

    # 4.16 pt_State_Orders (Row 239, Col A)
    $ptStateOrders = New-Pivot -Name "pt_State_Orders" -Row 239 -Col 1
    $pfSO = $ptStateOrders.PivotFields("Ship_State")
    $pfSO.Orientation = $xlRowField
    Add-CountField $ptStateOrders "Order_ID" "Orders" "#,##0" | Out-Null
    $pfSO.AutoSort($xlDescending, "Orders")

    $wsPivot.Columns.Item("A:M").AutoFit() | Out-Null
    Write-Log ("Created {0} PivotTables on Pivot_Engine sharing one PivotCache." -f $allPivots.Count)

    # 5. Design Dashboard Canvas
    Write-Log "Designing Dashboard worksheet layout, KPI cards, Slicers, and PivotCharts..."
    $wsDash.Activate()
    $excel.ActiveWindow.DisplayGridlines = $false
    $excel.ActiveWindow.Zoom = 85

    # Set column grid: Col A margin, Cols B..Y (24 cols) uniform width
    $wsDash.Columns.Item("A").ColumnWidth = 2.5
    $wsDash.Columns.Item("B:Y").ColumnWidth = 9.8
    $wsDash.Columns.Item("Z").ColumnWidth = 2.5

    # Canvas background
    $wsDash.Range("A1:Z154").Interior.Color = $CLR_CANVAS_BG

    # Header banner (B2:Y4)
    $wsDash.Range("B2:Y2").Merge()
    $wsDash.Range("B2").Value2 = "SAPPHIRE IQ  |  AMAZON INDIA SALES, PROFIT & OPERATIONS DASHBOARD"
    $wsDash.Range("B2:Y2").Interior.Color = $CLR_NAVY
    $wsDash.Range("B2:Y2").Font.Color = $CLR_WHITE
    $wsDash.Range("B2:Y2").Font.Bold = $true
    $wsDash.Range("B2:Y2").Font.Size = 16
    $wsDash.Range("B2:Y2").VerticalAlignment = $xlVAlignCenter
    $wsDash.Range("B2:Y2").IndentLevel = 1
    $wsDash.Rows.Item(2).RowHeight = 30

    $wsDash.Range("B3:Y3").Merge()
    $wsDash.Range("B3").Value2 = "Executive Summary for Management Review  |  10,000 Orders  |  01 Jan 2024 – 30 Aug 2026 (Note: 2026 reflects Jan–Aug YTD)  |  Currency: INR (₹)"
    $wsDash.Range("B3:Y3").Interior.Color = $CLR_NAVY
    $wsDash.Range("B3:Y3").Font.Color = (Rgb 203 213 225)
    $wsDash.Range("B3:Y3").Font.Size = 10
    $wsDash.Range("B3:Y3").VerticalAlignment = $xlVAlignCenter
    $wsDash.Range("B3:Y3").IndentLevel = 1
    $wsDash.Rows.Item(3).RowHeight = 20

    # Amber accent strip under header
    $wsDash.Range("B4:Y4").Merge()
    $wsDash.Range("B4:Y4").Interior.Color = $CLR_AMBER
    $wsDash.Rows.Item(4).RowHeight = 3

    # Filter label row
    $wsDash.Range("B5:Y5").Merge()
    $wsDash.Range("B5").Value2 = "INTERACTIVE FILTERS  —  Select any value below to cross-filter all KPIs and charts (use top-right filter icon to clear)"
    $wsDash.Range("B5").Font.Bold = $true
    $wsDash.Range("B5").Font.Size = 9
    $wsDash.Range("B5").Font.Color = $CLR_SLATE_DARK
    $wsDash.Range("B5").VerticalAlignment = $xlVAlignCenter
    $wsDash.Rows.Item(5).RowHeight = 18

    # Slicer host rows 6..12 (generous height so 5-row slicers show all items without scrollbars)
    for ($r = 6; $r -le 12; $r++) { $wsDash.Rows.Item($r).RowHeight = 23.5 }
    $wsDash.Rows.Item(13).RowHeight = 10

    # Helper to draw section header banner
    function Add-SectionBanner([int]$Row, [string]$Title) {
        $rng = $wsDash.Range("B${Row}:Y${Row}")
        $rng.Merge()
        $wsDash.Range("B${Row}").Value2 = $Title
        $rng.Interior.Color = $CLR_BLUE_DARK
        $rng.Font.Color = $CLR_WHITE
        $rng.Font.Bold = $true
        $rng.Font.Size = 11.5
        $rng.VerticalAlignment = $xlVAlignCenter
        $rng.IndentLevel = 1
        $wsDash.Rows.Item($Row).RowHeight = 25
    }

    # Helper to build a 5-row KPI Card (Top row = Label, Rows+1..+2 = Hero display, Row+3 = Exact numeric audit cell, Row+4 = Context note)
    function Add-KpiCard {
        param(
            [string]$StartCol,
            [string]$EndCol,
            [int]$TopRow,
            [string]$Label,
            [string]$HeroFormula,
            [string]$HeroNumFmt,
            [string]$ExactFormula,
            [string]$ExactNumFmt,
            [string]$NoteText,
            [int]$AccentColor
        )
        $r1 = $TopRow
        $r2 = $TopRow + 1
        $r3 = $TopRow + 2
        $r4 = $TopRow + 3
        $r5 = $TopRow + 4

        $cardRng = $wsDash.Range("${StartCol}${r1}:${EndCol}${r5}")
        $cardRng.Interior.Color = $CLR_CARD_BG
        foreach ($edge in @($xlEdgeTop, $xlEdgeBottom, $xlEdgeLeft, $xlEdgeRight)) {
            $cardRng.Borders.Item($edge).LineStyle = $xlContinuous
            $cardRng.Borders.Item($edge).Weight = $xlThin
            $cardRng.Borders.Item($edge).Color = $CLR_BORDER
        }
        # Accent top border
        $cardRng.Borders.Item($xlEdgeTop).Weight = $xlMedium
        $cardRng.Borders.Item($xlEdgeTop).Color = $AccentColor

        $wsDash.Range("${StartCol}${r1}:${EndCol}${r1}").Merge()
        $wsDash.Range("${StartCol}${r1}").Value2 = $Label
        $wsDash.Range("${StartCol}${r1}").Font.Bold = $true
        $wsDash.Range("${StartCol}${r1}").Font.Size = 8.5
        $wsDash.Range("${StartCol}${r1}").Font.Color = $CLR_SLATE_MUTED
        $wsDash.Range("${StartCol}${r1}").HorizontalAlignment = $xlCenter
        $wsDash.Range("${StartCol}${r1}").VerticalAlignment = $xlVAlignCenter

        $wsDash.Range("${StartCol}${r2}:${EndCol}${r3}").Merge()
        $wsDash.Range("${StartCol}${r2}").Formula = $HeroFormula
        if ($HeroNumFmt) { $wsDash.Range("${StartCol}${r2}").NumberFormat = $HeroNumFmt }
        $wsDash.Range("${StartCol}${r2}").Font.Bold = $true
        $wsDash.Range("${StartCol}${r2}").Font.Size = 18
        $wsDash.Range("${StartCol}${r2}").Font.Color = $CLR_NAVY
        $wsDash.Range("${StartCol}${r2}").HorizontalAlignment = $xlCenter
        $wsDash.Range("${StartCol}${r2}").VerticalAlignment = $xlVAlignCenter

        $wsDash.Range("${StartCol}${r4}:${EndCol}${r4}").Merge()
        $wsDash.Range("${StartCol}${r4}").Formula = $ExactFormula
        $wsDash.Range("${StartCol}${r4}").NumberFormat = $ExactNumFmt
        $wsDash.Range("${StartCol}${r4}").Font.Size = 8.5
        $wsDash.Range("${StartCol}${r4}").Font.Color = $CLR_SLATE_DARK
        $wsDash.Range("${StartCol}${r4}").HorizontalAlignment = $xlCenter
        $wsDash.Range("${StartCol}${r4}").VerticalAlignment = $xlVAlignCenter

        $wsDash.Range("${StartCol}${r5}:${EndCol}${r5}").Merge()
        $wsDash.Range("${StartCol}${r5}").Value2 = $NoteText
        $wsDash.Range("${StartCol}${r5}").Font.Size = 8
        $wsDash.Range("${StartCol}${r5}").Font.Italic = $true
        $wsDash.Range("${StartCol}${r5}").Font.Color = $CLR_SLATE_MUTED
        $wsDash.Range("${StartCol}${r5}").HorizontalAlignment = $xlCenter
        $wsDash.Range("${StartCol}${r5}").VerticalAlignment = $xlVAlignCenter
    }

    # Build dynamic INR Cr/L display formula helper using GETPIVOTDATA
    function InrScaleFormula([string]$FieldCaption) {
        $gp = 'IFERROR(GETPIVOTDATA("' + $FieldCaption + '",Pivot_Engine!$A$3),0)'
        return '=IF(' + $gp + '>=10000000,TEXT(' + $gp + '/10000000,"₹#,##0.00")&" Cr",IF(' + $gp + '>=100000,TEXT(' + $gp + '/100000,"₹#,##0.00")&" L",TEXT(' + $gp + ',"₹#,##0")))'
    }

    function ExactGpFormula([string]$FieldCaption) {
        return '=IFERROR(GETPIVOTDATA("' + $FieldCaption + '",Pivot_Engine!$A$3),0)'
    }

    # --- SECTION 1: Overall Sales & Profit Performance ---
    Add-SectionBanner -Row 14 -Title "1. OVERALL SALES & PROFIT PERFORMANCE  —  How is the business performing overall?"
    $wsDash.Rows.Item(15).RowHeight = 16
    $wsDash.Rows.Item(16).RowHeight = 15
    $wsDash.Rows.Item(17).RowHeight = 15
    $wsDash.Rows.Item(18).RowHeight = 15
    $wsDash.Rows.Item(19).RowHeight = 15

    Add-KpiCard -StartCol "B" -EndCol "E" -TopRow 15 -Label "TOTAL SALES (ALL STATUSES)" `
        -HeroFormula (InrScaleFormula "Total Sales") -HeroNumFmt "@" `
        -ExactFormula (ExactGpFormula "Total Sales") -ExactNumFmt '"Exact: "₹#,##0.00' `
        -NoteText "Gross order value across all statuses" -AccentColor $CLR_BLUE_MED

    Add-KpiCard -StartCol "F" -EndCol "I" -TopRow 15 -Label "TOTAL PROFIT" `
        -HeroFormula (InrScaleFormula "Total Profit") -HeroNumFmt "@" `
        -ExactFormula (ExactGpFormula "Total Profit") -ExactNumFmt '"Exact: "₹#,##0.00' `
        -NoteText "₹0 profit on Cancelled & Returned" -AccentColor $CLR_TEAL

    Add-KpiCard -StartCol "J" -EndCol "M" -TopRow 15 -Label "TOTAL ORDERS" `
        -HeroFormula (ExactGpFormula "Total Orders") -HeroNumFmt "#,##0" `
        -ExactFormula '=IFERROR(GETPIVOTDATA("Delivered Orders",Pivot_Engine!$A$3)+GETPIVOTDATA("Shipped Orders",Pivot_Engine!$A$3),0)' -ExactNumFmt '"Deliv.+Ship.: "#,##0' `
        -NoteText "Unique Order_ID records" -AccentColor $CLR_BLUE_DARK

    Add-KpiCard -StartCol "N" -EndCol "Q" -TopRow 15 -Label "UNITS ORDERED (ALL STATUSES)" `
        -HeroFormula (ExactGpFormula "Total Units") -HeroNumFmt "#,##0" `
        -ExactFormula '=IFERROR(GETPIVOTDATA("Total Units",Pivot_Engine!$A$3)/GETPIVOTDATA("Total Orders",Pivot_Engine!$A$3),0)' -ExactNumFmt '"Avg Units/Order: "0.00' `
        -NoteText "Includes all order statuses" -AccentColor $CLR_AMBER

    Add-KpiCard -StartCol "R" -EndCol "U" -TopRow 15 -Label "AVERAGE ORDER VALUE (AOV)" `
        -HeroFormula '=IFERROR(GETPIVOTDATA("Total Sales",Pivot_Engine!$A$3)/GETPIVOTDATA("Total Orders",Pivot_Engine!$A$3),0)' -HeroNumFmt "₹#,##0" `
        -ExactFormula '=IFERROR(GETPIVOTDATA("Total Sales",Pivot_Engine!$A$3)/GETPIVOTDATA("Total Orders",Pivot_Engine!$A$3),0)' -ExactNumFmt '"Exact: "₹#,##0.00' `
        -NoteText "Total Sales ÷ Total Orders" -AccentColor $CLR_BLUE_MED

    Add-KpiCard -StartCol "V" -EndCol "Y" -TopRow 15 -Label "GROSS PROFIT MARGIN %" `
        -HeroFormula '=IFERROR(GETPIVOTDATA("Total Profit",Pivot_Engine!$A$3)/GETPIVOTDATA("Total Sales",Pivot_Engine!$A$3),0)' -HeroNumFmt "0.00%" `
        -ExactFormula '=IFERROR(GETPIVOTDATA("Total Profit",Pivot_Engine!$A$3)/GETPIVOTDATA("Completed Sales",Pivot_Engine!$A$3),0)' -ExactNumFmt '"Deliv.+Ship. Margin: "0.00%' `
        -NoteText "Total Profit ÷ Total Sales" -AccentColor $CLR_TEAL

    $wsDash.Rows.Item(20).RowHeight = 8
    # Monthly Trend Chart rows 21..37
    $wsDash.Range("B38:Y38").Merge()
    $wsDash.Range("B38").Value2 = "Note: Source data covers Jan 2024 – Aug 2026 (2026 is a partial 8-month year). Total Sales includes all order statuses; Profit is ₹0 on Cancelled and Returned orders."
    $wsDash.Range("B38:Y38").Interior.Color = $CLR_NOTE_BG
    $wsDash.Range("B38:Y38").Font.Size = 8.5
    $wsDash.Range("B38:Y38").Font.Color = $CLR_SLATE_DARK
    $wsDash.Range("B38:Y38").IndentLevel = 1
    $wsDash.Rows.Item(38).RowHeight = 18
    $wsDash.Rows.Item(39).RowHeight = 10

    # --- SECTION 2: Category & Product Performance ---
    Add-SectionBanner -Row 40 -Title "2. CATEGORY & PRODUCT PERFORMANCE  —  Which categories and products are driving the business?"
    $wsDash.Rows.Item(57).RowHeight = 8
    $wsDash.Rows.Item(75).RowHeight = 10

    # --- SECTION 3: Order Status & Revenue Loss ---
    Add-SectionBanner -Row 76 -Title "3. ORDER STATUS & REVENUE AT RISK  —  How many orders are completed vs. cancelled or returned?"
    $wsDash.Rows.Item(77).RowHeight = 16
    $wsDash.Rows.Item(78).RowHeight = 15
    $wsDash.Rows.Item(79).RowHeight = 15
    $wsDash.Rows.Item(80).RowHeight = 15
    $wsDash.Rows.Item(81).RowHeight = 15

    Add-KpiCard -StartCol "B" -EndCol "E" -TopRow 77 -Label "DELIVERED ORDERS" `
        -HeroFormula (ExactGpFormula "Delivered Orders") -HeroNumFmt "#,##0" `
        -ExactFormula '=IFERROR(GETPIVOTDATA("Delivered Orders",Pivot_Engine!$A$3)/GETPIVOTDATA("Total Orders",Pivot_Engine!$A$3),0)' -ExactNumFmt '"Share: "0.00%' `
        -NoteText "Successfully delivered" -AccentColor $CLR_TEAL

    Add-KpiCard -StartCol "F" -EndCol "I" -TopRow 77 -Label "SHIPPED ORDERS" `
        -HeroFormula (ExactGpFormula "Shipped Orders") -HeroNumFmt "#,##0" `
        -ExactFormula '=IFERROR(GETPIVOTDATA("Shipped Orders",Pivot_Engine!$A$3)/GETPIVOTDATA("Total Orders",Pivot_Engine!$A$3),0)' -ExactNumFmt '"Share: "0.00%' `
        -NoteText "In transit / shipped" -AccentColor $CLR_BLUE_MED

    Add-KpiCard -StartCol "J" -EndCol "M" -TopRow 77 -Label "RETURNED ORDERS" `
        -HeroFormula (ExactGpFormula "Returned Orders") -HeroNumFmt "#,##0" `
        -ExactFormula '=IFERROR(GETPIVOTDATA("Returned Orders",Pivot_Engine!$A$3)/GETPIVOTDATA("Total Orders",Pivot_Engine!$A$3),0)' -ExactNumFmt '"Return Rate: "0.00%' `
        -NoteText "Returned ÷ Total Orders" -AccentColor $CLR_ORANGE

    Add-KpiCard -StartCol "N" -EndCol "Q" -TopRow 77 -Label "CANCELLED ORDERS" `
        -HeroFormula (ExactGpFormula "Cancelled Orders") -HeroNumFmt "#,##0" `
        -ExactFormula '=IFERROR(GETPIVOTDATA("Cancelled Orders",Pivot_Engine!$A$3)/GETPIVOTDATA("Total Orders",Pivot_Engine!$A$3),0)' -ExactNumFmt '"Cancel Rate: "0.00%' `
        -NoteText "Cancelled ÷ Total Orders" -AccentColor $CLR_CORAL

    Add-KpiCard -StartCol "R" -EndCol "U" -TopRow 77 -Label "CANCELLED + RETURNED VALUE" `
        -HeroFormula (InrScaleFormula "At-Risk Sales") -HeroNumFmt "@" `
        -ExactFormula (ExactGpFormula "At-Risk Sales") -ExactNumFmt '"Exact: "₹#,##0.00' `
        -NoteText "Proxy for gross revenue at risk" -AccentColor $CLR_CORAL

    Add-KpiCard -StartCol "V" -EndCol "Y" -TopRow 77 -Label "DELIVERED + SHIPPED SALES" `
        -HeroFormula (InrScaleFormula "Completed Sales") -HeroNumFmt "@" `
        -ExactFormula (ExactGpFormula "Completed Sales") -ExactNumFmt '"Exact: "₹#,##0.00' `
        -NoteText "Active / completed gross sales" -AccentColor $CLR_TEAL

    $wsDash.Range("B82:Y82").Merge()
    $wsDash.Range("B82").Formula = '= "Interpretation: " & TEXT(IFERROR(GETPIVOTDATA("At-Risk Orders",Pivot_Engine!$A$3),0),"#,##0") & " Cancelled + Returned orders (" & TEXT(IFERROR(GETPIVOTDATA("At-Risk Orders",Pivot_Engine!$A$3)/GETPIVOTDATA("Total Orders",Pivot_Engine!$A$3),0),"0.00%") & " of orders) carry " & TEXT(IFERROR(GETPIVOTDATA("At-Risk Sales",Pivot_Engine!$A$3),0),"₹#,##0.00") & " in gross order value (" & TEXT(IFERROR(GETPIVOTDATA("At-Risk Sales",Pivot_Engine!$A$3)/GETPIVOTDATA("Total Sales",Pivot_Engine!$A$3),0),"0.00%") & " of Gross Sales) at risk; Profit is ₹0 in source."'
    $wsDash.Range("B82:Y82").Interior.Color = $CLR_NOTE_BG
    $wsDash.Range("B82:Y82").Font.Size = 8.5
    $wsDash.Range("B82:Y82").Font.Color = $CLR_SLATE_DARK
    $wsDash.Range("B82:Y82").IndentLevel = 1
    $wsDash.Rows.Item(82).RowHeight = 20
    $wsDash.Rows.Item(83).RowHeight = 8
    $wsDash.Rows.Item(100).RowHeight = 10

    # --- SECTION 4: Payment, Fulfillment & Geographic Performance ---
    Add-SectionBanner -Row 101 -Title "4. PAYMENT, FULFILLMENT & GEOGRAPHIC PERFORMANCE  —  Which channels and states generate business?"
    $wsDash.Rows.Item(117).RowHeight = 8
    $wsDash.Rows.Item(132).RowHeight = 8

    # 6. Place 5 Native Excel Slicers and Connect to ALL PivotTables
    Write-Log "Creating and connecting 5 native Excel Slicers..."
    function Add-DashboardSlicer {
        param(
            [string]$FieldName,
            [string]$SlicerName,
            [string]$Caption,
            [string]$RangeAddr,
            [int]$Cols
        )
        $rng = $wsDash.Range($RangeAddr)
        $sc = $wb.SlicerCaches.Add2($ptKPI, $FieldName)
        $sl = $sc.Slicers.Add($wsDash, [Type]::Missing, $SlicerName, $Caption, $rng.Top, $rng.Left, $rng.Width, $rng.Height)
        $sl.NumberOfColumns = $Cols
        try { $sl.Style = "SlicerStyleLight1" } catch {}
        foreach ($p in $allPivots) {
            if ($p.Name -ne $ptKPI.Name) {
                $sc.PivotTables.AddPivotTable($p) | Out-Null
            }
        }
        return $sc
    }

    $scYear  = Add-DashboardSlicer -FieldName "Order_Year"     -SlicerName "Slicer_Year"        -Caption "Order Year"     -RangeAddr "B6:E12" -Cols 3
    $scCat   = Add-DashboardSlicer -FieldName "Category"       -SlicerName "Slicer_Category"    -Caption "Category"       -RangeAddr "F6:J12" -Cols 1
    $scPay   = Add-DashboardSlicer -FieldName "Payment_Method" -SlicerName "Slicer_Payment"     -Caption "Payment Method" -RangeAddr "K6:O12" -Cols 1
    $scFul   = Add-DashboardSlicer -FieldName "Fulfillment"    -SlicerName "Slicer_Fulfillment" -Caption "Fulfillment"    -RangeAddr "P6:S12" -Cols 1
    $scState = Add-DashboardSlicer -FieldName "Ship_State"     -SlicerName "Slicer_State"       -Caption "Ship State"     -RangeAddr "T6:Y12" -Cols 2

    # 7. Build all 15 Native PivotCharts on Dashboard
    Write-Log "Creating 15 native PivotCharts on Dashboard..."

    function Style-ChartBase($chartObj, [string]$Title, [bool]$ShowLegend) {
        $ch = $chartObj.Chart
        $ch.ShowAllFieldButtons = $false
        $ch.HasTitle = $true
        $ch.ChartTitle.Text = $Title
        $ch.ChartTitle.Font.Name = "Segoe UI"
        $ch.ChartTitle.Font.Size = 11
        $ch.ChartTitle.Font.Bold = $true
        $ch.ChartTitle.Font.Color = $CLR_NAVY
        $ch.HasLegend = $ShowLegend
        if ($ShowLegend) {
            $ch.Legend.Position = $xlLegendPositionTop
            $ch.Legend.Font.Size = 9
        }
        $ch.ChartArea.Border.Color = $CLR_BORDER
        $ch.ChartArea.Border.Weight = $xlThin
        $ch.ChartArea.Interior.Color = $CLR_WHITE
        $ch.PlotArea.Interior.Color = $CLR_WHITE
        return $ch
    }

    function Add-BarPivotChart {
        param(
            $PivotTable,
            [string]$RangeAddr,
            [string]$Title,
            [int]$BarColor,
            [string]$ValueAxisTitle,
            [string]$DataLabelFmt,
            [double]$MajorUnit = 0
        )
        $rng = $wsDash.Range($RangeAddr)
        $obj = $wsDash.ChartObjects().Add($rng.Left, $rng.Top, $rng.Width, $rng.Height)
        $ch = $obj.Chart
        $ch.SetSourceData($PivotTable.TableRange1)
        $ch.ChartType = $xlBarClustered
        Style-ChartBase $obj $Title $false | Out-Null

        # Reverse category order so top-ranked item is at top; keep value axis at bottom
        $axCat = $ch.Axes($xlCategory)
        $axCat.ReversePlotOrder = $true
        $axCat.Crosses = $xlAxisCrossesMaximum
        $axCat.TickLabels.Font.Size = 9
        $axCat.TickLabels.Font.Color = $CLR_SLATE_DARK

        $axVal = $ch.Axes($xlValue)
        $axVal.TickLabels.Font.Size = 8
        $axVal.TickLabels.Font.Color = $CLR_SLATE_MUTED
        if ($MajorUnit -gt 0) { $axVal.MajorUnit = $MajorUnit }
        $axVal.HasMajorGridlines = $true
        $axVal.MajorGridlines.Border.Color = (Rgb 226 232 240)
        if ($ValueAxisTitle) {
            $axVal.HasTitle = $true
            $axVal.AxisTitle.Text = $ValueAxisTitle
            $axVal.AxisTitle.Font.Size = 8.5
            $axVal.AxisTitle.Font.Color = $CLR_SLATE_MUTED
        }

        $s1 = $ch.SeriesCollection(1)
        $s1.Format.Fill.Solid()
        $s1.Format.Fill.ForeColor.RGB = $BarColor
        $s1.HasDataLabels = $true
        $dl1 = $s1.DataLabels()
        $dl1.Position = $xlLabelPositionOutsideEnd
        $dl1.Font.Size = 8.5
        $dl1.Font.Color = $CLR_SLATE_DARK
        if ($DataLabelFmt) { $dl1.NumberFormat = $DataLabelFmt }
        $ch.ChartGroups(1).GapWidth = 60
        return $obj
    }

    # Section 1: Monthly Sales & Profit Combo PivotChart (B21:Y37)
    $rngM = $wsDash.Range("B21:Y37")
    $objM = $wsDash.ChartObjects().Add($rngM.Left, $rngM.Top, $rngM.Width, $rngM.Height)
    $chM = $objM.Chart
    $chM.SetSourceData($ptMonthly.TableRange1)
    $chM.ChartType = $xlColumnClustered
    Style-ChartBase $objM "Monthly Sales & Profit Trend (Jan 2024 – Aug 2026)" $true | Out-Null
    $sSales = $chM.SeriesCollection(1)
    $sSales.Format.Fill.ForeColor.RGB = $CLR_BLUE_MED
    $sSales.AxisGroup = $xlPrimary
    $sProfit = $chM.SeriesCollection(2)
    $sProfit.ChartType = $xlLineMarkers
    $sProfit.AxisGroup = $xlSecondary
    $sProfit.Format.Line.ForeColor.RGB = $CLR_TEAL
    $sProfit.Format.Line.Weight = 2.25
    $sProfit.MarkerStyle = 8 # xlMarkerStyleCircle
    $sProfit.MarkerSize = 5
    $sProfit.MarkerBackgroundColor = $CLR_TEAL
    $sProfit.MarkerForegroundColor = $CLR_WHITE

    $axMCat = $chM.Axes($xlCategory)
    $axMCat.TickLabels.Font.Size = 8.5
    $axMCat.TickLabels.Orientation = -45
    $axMVal1 = $chM.Axes($xlValue, $xlPrimary)
    $axMVal1.HasTitle = $true
    $axMVal1.AxisTitle.Text = "Monthly Sales (₹)"
    $axMVal1.AxisTitle.Font.Size = 9
    $axMVal1.TickLabels.Font.Size = 8.5
    $axMVal1.MajorGridlines.Border.Color = (Rgb 226 232 240)
    $axMVal2 = $chM.Axes($xlValue, $xlSecondary)
    $axMVal2.HasTitle = $true
    $axMVal2.AxisTitle.Text = "Monthly Profit (₹)"
    $axMVal2.AxisTitle.Font.Size = 9
    $axMVal2.TickLabels.Font.Size = 8.5
    $axMVal2.HasMajorGridlines = $false

    # Section 2 Charts
    Add-BarPivotChart $ptCatSales  "B41:M56" "Category-wise Sales (₹)"                   $CLR_BLUE_MED  "Sales (₹)"          "₹#,##0" | Out-Null
    Add-BarPivotChart $ptCatProfit "N41:Y56" "Category-wise Profit (₹)"                  $CLR_TEAL      "Profit (₹)"         "₹#,##0" | Out-Null
    Add-BarPivotChart $ptCatUnits  "B58:M74" "Category-wise Units Ordered (All Statuses)" $CLR_AMBER    "Units Ordered"      "#,##0"  | Out-Null
    Add-BarPivotChart $ptTop10     "N58:Y74" "Top 10 Products by Sales (₹)"              $CLR_BLUE_DARK "Sales (₹)"          "₹#,##0" | Out-Null

    # Section 3 Charts
    Add-BarPivotChart $ptStatus    "B84:I99" "Orders by Order Status"                    $CLR_BLUE_DARK "Order Count"        "#,##0"  | Out-Null

    # Category-wise Returns & Cancellations (Clustered Bar, 2 series)
    $rngCRC = $wsDash.Range("J84:Q99")
    $objCRC = $wsDash.ChartObjects().Add($rngCRC.Left, $rngCRC.Top, $rngCRC.Width, $rngCRC.Height)
    $chCRC = $objCRC.Chart
    $chCRC.SetSourceData($ptCatRetCanc.TableRange1)
    $chCRC.ChartType = $xlBarClustered
    Style-ChartBase $objCRC "Category-wise Returns & Cancellations (Orders)" $true | Out-Null
    $axCRCCat = $chCRC.Axes($xlCategory)
    $axCRCCat.ReversePlotOrder = $true
    $axCRCCat.Crosses = $xlAxisCrossesMaximum
    $axCRCCat.TickLabels.Font.Size = 8.5
    $axCRCVal = $chCRC.Axes($xlValue)
    $axCRCVal.HasTitle = $true
    $axCRCVal.AxisTitle.Text = "Orders"
    $axCRCVal.AxisTitle.Font.Size = 8.5
    $axCRCVal.TickLabels.Font.Size = 8.5
    $axCRCVal.MajorGridlines.Border.Color = (Rgb 226 232 240)
    $chCRC.SeriesCollection(1).Format.Fill.Solid()
    $chCRC.SeriesCollection(1).Format.Fill.ForeColor.RGB = $CLR_ORANGE
    $chCRC.SeriesCollection(2).Format.Fill.Solid()
    $chCRC.SeriesCollection(2).Format.Fill.ForeColor.RGB = $CLR_CORAL
    $chCRC.SeriesCollection(1).HasDataLabels = $true
    $chCRC.SeriesCollection(2).HasDataLabels = $true
    $chCRC.SeriesCollection(1).DataLabels().Font.Size = 8
    $chCRC.SeriesCollection(2).DataLabels().Font.Size = 8

    Add-BarPivotChart $ptCatAtRisk "R84:Y99" "Cancelled + Returned Order Value by Category (₹)" $CLR_CORAL "At-Risk Gross Order Value (₹)" "₹#,##0" 5000000 | Out-Null

    # Section 4 Charts
    Add-BarPivotChart $ptPaySales    "B102:M116" "Sales by Payment Method (₹)"     $CLR_BLUE_MED  "Sales (₹)"   "₹#,##0" | Out-Null
    Add-BarPivotChart $ptPayProfit   "N102:Y116" "Profit by Payment Method (₹)"    $CLR_TEAL      "Profit (₹)"  "₹#,##0" | Out-Null
    Add-BarPivotChart $ptFulSales    "B118:M131" "Sales by Fulfillment Method (₹)" $CLR_BLUE_DARK "Sales (₹)"   "₹#,##0" | Out-Null
    Add-BarPivotChart $ptFulProfit   "N118:Y131" "Profit by Fulfillment Method (₹)"$CLR_TEAL      "Profit (₹)"  "₹#,##0" | Out-Null
    Add-BarPivotChart $ptStateSales  "B133:I150" "State-wise Sales (₹)"            $CLR_BLUE_MED  "Sales (₹)"   "₹#,##0" 10000000 | Out-Null
    Add-BarPivotChart $ptStateProfit "J133:Q150" "State-wise Profit (₹)"           $CLR_TEAL      "Profit (₹)"  "₹#,##0" 2000000  | Out-Null
    Add-BarPivotChart $ptStateOrders "R133:Y150" "State-wise Orders"               $CLR_AMBER     "Order Count" "#,##0"  | Out-Null

    # 8. Refresh all PivotCaches/PivotTables and configure clean opening state
    Write-Log "Refreshing all PivotTables and verifying clean state..."
    $wb.RefreshAll()
    $excel.CalculateFull()

    # Hide Pivot_Engine after confirming refresh works cleanly
    $wsPivot.Visible = $xlSheetHidden

    # Page Setup on Dashboard for crisp Landscape PDF/Print preview (clean section page breaks)
    $ps = $wsDash.PageSetup
    $ps.Orientation = 2 # xlLandscape
    $ps.Zoom = $false
    $ps.FitToPagesWide = 1
    $ps.FitToPagesTall = $false
    $ps.PrintArea = "B2:Y150"
    $wsDash.ResetAllPageBreaks()
    $wsDash.HPageBreaks.Add($wsDash.Rows.Item(40))  | Out-Null
    $wsDash.HPageBreaks.Add($wsDash.Rows.Item(76))  | Out-Null
    $wsDash.HPageBreaks.Add($wsDash.Rows.Item(101)) | Out-Null
    $wsDash.HPageBreaks.Add($wsDash.Rows.Item(133)) | Out-Null

    # Clean cursor / active state
    $wsDash.Activate()
    $wsDash.Range("B2").Select() | Out-Null

    # Save to temp candidate path
    Write-Log "Saving candidate workbook to $TempOutPath..."
    $wb.SaveAs($TempOutPath, $xlWorkbookDefault)
    $wb.Close($false)
    Release-Com $wb
    $wb = $null

    # Atomically promote temp build to OutputPath
    if (Test-Path $OutputPath) { Remove-Item $OutputPath -Force }
    Move-Item -Path $TempOutPath -Destination $OutputPath -Force
    Write-Log "Successfully built workbook at $OutputPath"
}
catch {
    Write-Log ("ERROR: " + $_.Exception.Message)
    if ($_.InvocationInfo) {
        Write-Log ("AT: Line {0} -> {1}" -f $_.InvocationInfo.ScriptLineNumber, $_.InvocationInfo.Line.Trim())
    }
    throw
}
finally {
    if ($null -ne $inWb) { try { $inWb.Close($false) } catch {}; Release-Com $inWb }
    if ($null -ne $wb) { try { $wb.Close($false) } catch {}; Release-Com $wb }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        Release-Com $excel
    }
    if (Test-Path $SeedPath) { Remove-Item $SeedPath -Force -ErrorAction SilentlyContinue }
    if ($null -ne $excelProc -and -not $excelProc.HasExited) {
        Start-Sleep -Seconds 1
        if (-not $excelProc.HasExited) {
            try { $excelProc.Kill() } catch {}
        }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
