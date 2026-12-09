<#
.SYNOPSIS
    Validates output\Amazon_India_Sales_Dashboard.xlsx using desktop Microsoft Excel COM automation.
.DESCRIPTION
    Performs comprehensive structural, numeric, formula-error, PivotTable refresh, PivotChart,
    Slicer cross-filtering, sparse-filter, and layout-overlap checks, and exports PDF/PNG previews to evidence\.
#>

[CmdletBinding()]
param(
    [string]$ProjectRoot = "D:\Amazon_India_Dashboard_Project",
    [string]$WorkbookPath = ""
)

$ErrorActionPreference = "Stop"

if ([string]::IsNullOrWhiteSpace($WorkbookPath)) {
    $WorkbookPath = Join-Path $ProjectRoot "output\Amazon_India_Sales_Dashboard.xlsx"
}

$EvidenceDir = Join-Path $ProjectRoot "evidence"
$LogPath     = Join-Path $EvidenceDir "verify_log.txt"
$PdfPath     = Join-Path $EvidenceDir "dashboard_preview.pdf"

New-Item -ItemType Directory -Force -Path $EvidenceDir | Out-Null
if (Test-Path $LogPath) { Remove-Item $LogPath -Force }

$failures = New-Object System.Collections.ArrayList
$checks   = New-Object System.Collections.ArrayList

function Write-VLog([string]$Msg) {
    $ts = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    $line = "[$ts] $Msg"
    Write-Output $line
    Add-Content -Path $LogPath -Value $line -Encoding UTF8
}

function Assert-Check([string]$Name, [bool]$Cond, [string]$Detail = "") {
    if ($Cond) {
        $msg = "PASS | $Name" + ($(if ($Detail) { " | $Detail" } else { "" }))
        Write-VLog $msg
        $checks.Add($msg) | Out-Null
    } else {
        $msg = "FAIL | $Name" + ($(if ($Detail) { " | $Detail" } else { "" }))
        Write-VLog $msg
        $checks.Add($msg) | Out-Null
        $failures.Add($msg) | Out-Null
    }
}

function Assert-Approx([string]$Name, [double]$Actual, [double]$Expected, [double]$Tol = 0.02) {
    $diff = [math]::Abs($Actual - $Expected)
    Assert-Check $Name ($diff -le $Tol) ("Actual={0:N4}, Expected={1:N4}, Diff={2:N6}" -f $Actual, $Expected, $diff)
}

function Release-Com($obj) {
    if ($null -ne $obj) {
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($obj) | Out-Null } catch {}
    }
}

Write-VLog "Starting verification of: $WorkbookPath"
if (-not (Test-Path $WorkbookPath)) {
    throw "Workbook not found: $WorkbookPath"
}

$excel = $null
$excelProc = $null
$wb = $null

Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

public static class RotHelperVerify {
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

    Write-VLog "Launching desktop Microsoft Excel 16 (read-only) to verify workbook..."
    Unblock-File -Path $WorkbookPath -ErrorAction SilentlyContinue
    $excelProc = Start-Process -FilePath $ExcelExe -ArgumentList ("/x /r `"" + $WorkbookPath + "`"") -PassThru

    $deadline = (Get-Date).AddSeconds(30)
    while ((Get-Date) -lt $deadline) {
        Start-Sleep -Milliseconds 500
        try {
            $wb = [RotHelperVerify]::GetWorkbookByPath($WorkbookPath)
            if ($null -ne $wb) {
                $excel = $wb.Application
                break
            }
        } catch {}
    }
    if ($null -eq $wb -or $null -eq $excel) {
        throw "Timed out attaching to Microsoft Excel via Running Object Table."
    }

    Assert-Check "Desktop Microsoft Excel 16 Attached" ($excel.Name -eq "Microsoft Excel" -and ($excel.Version -like "16.*")) ("Name=$($excel.Name), Version=$($excel.Version), Build=$($excel.Build)")
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.ScreenUpdating = $false

    # 1. Sheet checks
    $sheetNames = @()
    for ($i = 1; $i -le $wb.Worksheets.Count; $i++) {
        $sheetNames += $wb.Worksheets.Item($i).Name
    }
    Assert-Check "Worksheets Exist" (($sheetNames -contains "Dashboard") -and ($sheetNames -contains "Data") -and ($sheetNames -contains "Pivot_Engine")) ("Sheets: " + ($sheetNames -join ", "))

    $wsDash  = $wb.Worksheets.Item("Dashboard")
    $wsPivot = $wb.Worksheets.Item("Pivot_Engine")
    $wsData  = $wb.Worksheets.Item("Data")

    Assert-Check "Dashboard Visible" ($wsDash.Visible -eq -1) ("Visible=" + $wsDash.Visible)
    Assert-Check "Data Visible" ($wsData.Visible -eq -1) ("Visible=" + $wsData.Visible)
    Assert-Check "Pivot_Engine Hidden" ($wsPivot.Visible -eq 0) ("Visible=" + $wsPivot.Visible)
    Assert-Check "Opening Active Sheet is Dashboard" ($wb.ActiveSheet.Name -eq "Dashboard") ("ActiveSheet=" + $wb.ActiveSheet.Name)

    # 2. SalesData Table checks
    $lo = $wsData.ListObjects.Item("SalesData")
    Assert-Check "SalesData Table Exists" ($null -ne $lo) ("Range=" + $lo.Range.Address())
    Assert-Check "SalesData Row Count" ($lo.DataBodyRange.Rows.Count -eq 10000) ("Rows=" + $lo.DataBodyRange.Rows.Count)
    Assert-Check "SalesData Column Count" ($lo.ListColumns.Count -eq 22) ("Cols=" + $lo.ListColumns.Count)

    # Verify Order_Date converted to numeric date serial
    $firstDateVal = $wsData.Range("B2").Value2
    $firstDateFmt = $wsData.Range("B2").NumberFormat
    Assert-Check "Order_Date is Numeric Excel Date" (($firstDateVal -is [double]) -and ($firstDateFmt -eq "yyyy-mm-dd")) ("Value2=$firstDateVal, Fmt=$firstDateFmt")

    # Verify Unique Order_IDs via WorksheetFunction.CountA / unique check in PowerShell
    $orderIds = $wsData.Range("A2:A10001").Value2
    $idSet = New-Object 'System.Collections.Generic.HashSet[string]'
    for ($r = 1; $r -le 10000; $r++) {
        $oid = $orderIds.GetValue($r, 1)
        $idSet.Add([string]$oid) | Out-Null
    }
    Assert-Check "Unique Order_IDs = 10,000" ($idSet.Count -eq 10000) ("Unique=" + $idSet.Count)

    # 3. PivotTables & RefreshAll
    $ptCount = $wsPivot.PivotTables().Count
    Assert-Check "PivotTables Count on Pivot_Engine" ($ptCount -eq 16) ("Count=$ptCount")
    Assert-Check "Shared PivotCache Count" ($wb.PivotCaches().Count -eq 1) ("PivotCaches=" + $wb.PivotCaches().Count)

    $wb.RefreshAll()
    $excel.CalculateFull()
    Assert-Check "RefreshAll Executed Cleanly" $true

    # 4. PivotCharts checks (existence, PivotLayout, titles, no overlaps)
    $chCount = $wsDash.ChartObjects().Count
    Assert-Check "PivotCharts Count on Dashboard" ($chCount -eq 15) ("ChartObjects=$chCount")

    $allPivotChart = $true
    $allHaveTitles = $true
    $chartBoxes = @()
    for ($i = 1; $i -le $chCount; $i++) {
        $co = $wsDash.ChartObjects($i)
        $ch = $co.Chart
        if ($null -eq $ch.PivotLayout) { $allPivotChart = $false }
        if (-not $ch.HasTitle -or [string]::IsNullOrWhiteSpace($ch.ChartTitle.Text)) { $allHaveTitles = $false }
        $chartBoxes += [pscustomobject]@{
            Name = $co.Name; Title = $ch.ChartTitle.Text
            L = $co.Left; T = $co.Top; R = ($co.Left + $co.Width); B = ($co.Top + $co.Height)
        }
    }
    Assert-Check "All Charts Linked to PivotLayout (Native PivotCharts)" $allPivotChart
    Assert-Check "All Charts Have Titles" $allHaveTitles

    $chartOverlap = $false
    for ($i = 0; $i -lt $chartBoxes.Count; $i++) {
        for ($j = $i + 1; $j -lt $chartBoxes.Count; $j++) {
            $a = $chartBoxes[$i]; $b = $chartBoxes[$j]
            if (($a.L -lt ($b.R - 1)) -and ($a.R -gt ($b.L + 1)) -and ($a.T -lt ($b.B - 1)) -and ($a.B -gt ($b.T + 1))) {
                $chartOverlap = $true
                Write-VLog "OVERLAP: $($a.Title) vs $($b.Title)"
            }
        }
    }
    Assert-Check "Zero Chart Overlaps" (-not $chartOverlap)

    # 5. Slicers checks
    $scCount = $wb.SlicerCaches.Count
    Assert-Check "SlicerCaches Count = 5" ($scCount -eq 5) ("SlicerCaches=$scCount")
    $allConnected = $true
    $allUnfilteredInitially = $true
    for ($i = 1; $i -le $scCount; $i++) {
        $sc = $wb.SlicerCaches.Item($i)
        $connectedPts = $sc.PivotTables.Count
        if ($connectedPts -ne 16) { $allConnected = $false }
        if ($sc.FilterCleared -eq $false) { $allUnfilteredInitially = $false }
        Write-VLog ("  SlicerCache[{0}]: Source={1}, ConnectedPivots={2}, FilterCleared={3}" -f $i, $sc.SourceName, $connectedPts, $sc.FilterCleared)
    }
    Assert-Check "All 5 SlicerCaches Connected to All 16 PivotTables" $allConnected
    Assert-Check "All Slicers Unfiltered on Open" $allUnfilteredInitially

    # 6. Check for formula errors on Dashboard and Data
    $errCount = 0
    foreach ($wsCheck in @($wsDash, $wsData)) {
        $used = $wsCheck.UsedRange
        $vals = $used.Value2
        if ($vals -is [System.Array]) {
            $rows = $vals.GetLength(0); $cols = $vals.GetLength(1)
            for ($r = 1; $r -le $rows; $r++) {
                for ($c = 1; $c -le $cols; $c++) {
                    $v = $vals[$r, $c]
                    if ($v -is [int] -and $v -lt -2000) {
                        $errCount++
                        Write-VLog "FORMULA_ERROR on $($wsCheck.Name) R${r}C${c}: $v"
                    }
                    if ($v -is [string] -and $v -match '^#(REF!|DIV/0!|VALUE!|NAME\?|N/A|NUM!|NULL!)$') {
                        $errCount++
                        Write-VLog "FORMULA_ERROR_STR on $($wsCheck.Name) R${r}C${c}: $v"
                    }
                }
            }
        }
    }
    Assert-Check "Zero Formula Errors Across Dashboard and Data" ($errCount -eq 0) ("Errors=$errCount")

    # 7. Verify exact unfiltered KPI values read directly from Dashboard GETPIVOTDATA cells
    # Section 1 exact cells: B18 (Total Sales), F18 (Total Profit), J16 (Total Orders), N16 (Units), R18 (AOV), V16 (Gross Margin %), V18 (Deliv+Ship Margin %)
    # Section 3 exact cells: B78 (Delivered), F78 (Shipped), J78 (Returned), N78 (Cancelled), J80 (Return Rate), N80 (Cancel Rate), R80 (At-Risk Sales), V80 (Completed Sales)
    Assert-Approx "KPI Total Sales (B18)"             ([double]$wsDash.Range("B18").Value2) 155789893.89 0.05
    Assert-Approx "KPI Total Profit (F18)"            ([double]$wsDash.Range("F18").Value2) 33167008.49  0.05
    Assert-Approx "KPI Total Orders (J16)"            ([double]$wsDash.Range("J16").Value2) 10000        0
    Assert-Approx "KPI Total Units (N16)"             ([double]$wsDash.Range("N16").Value2) 24926        0
    Assert-Approx "KPI AOV (R18)"                     ([double]$wsDash.Range("R18").Value2) 15578.989389 0.01
    Assert-Approx "KPI Gross Profit Margin % (V16)"   ([double]$wsDash.Range("V16").Value2) 0.21289577   0.0001
    Assert-Approx "KPI Deliv+Ship Margin % (V18)"     ([double]$wsDash.Range("V18").Value2) 0.23666858   0.0001
    Assert-Approx "KPI Delivered Orders (B78)"        ([double]$wsDash.Range("B78").Value2) 8147         0
    Assert-Approx "KPI Shipped Orders (F78)"          ([double]$wsDash.Range("F78").Value2) 868          0
    Assert-Approx "KPI Returned Orders (J78)"         ([double]$wsDash.Range("J78").Value2) 485          0
    Assert-Approx "KPI Cancelled Orders (N78)"        ([double]$wsDash.Range("N78").Value2) 500          0
    Assert-Approx "KPI Return Rate % (J80)"           ([double]$wsDash.Range("J80").Value2) 0.0485       0.0001
    Assert-Approx "KPI Cancellation Rate % (N80)"     ([double]$wsDash.Range("N80").Value2) 0.0500       0.0001
    Assert-Approx "KPI At-Risk Sales (R80)"           ([double]$wsDash.Range("R80").Value2) 15648742.64  0.05
    Assert-Approx "KPI Completed Sales (V80)"         ([double]$wsDash.Range("V80").Value2) 140141151.25 0.05

    # 8. Export clean PDF preview of Dashboard BEFORE slicer mutation tests
    Write-VLog "Exporting Dashboard PDF preview to $PdfPath..."
    $wsDash.ExportAsFixedFormat(0, $PdfPath) # xlTypePDF = 0
    Assert-Check "PDF Preview Exported" (Test-Path $PdfPath) ("Size=" + (Get-Item $PdfPath).Length + " bytes")

    # 9. Interactive Slicer Cross-Filtering Tests (in memory, read-only)
    Write-VLog "Running interactive slicer cross-filtering tests..."
    function Set-SlicerSingleValue($sc, [string]$targetVal) {
        $sc.ClearManualFilter()
        foreach ($si in $sc.SlicerItems) {
            $si.Selected = ($si.Name -eq $targetVal -or $si.Caption -eq $targetVal)
        }
    }

    function Get-SlicerCache($sourceName) {
        for ($i = 1; $i -le $wb.SlicerCaches.Count; $i++) {
            $c = $wb.SlicerCaches.Item($i)
            if ($c.SourceName -eq $sourceName) { return $c }
        }
        throw "SlicerCache not found for SourceName=$sourceName"
    }

    $scYear  = Get-SlicerCache "Order_Year"
    $scCat   = Get-SlicerCache "Category"
    $scState = Get-SlicerCache "Ship_State"

    # Test Case A: Order_Year=2025 + Category=Electronics & Mobiles
    Set-SlicerSingleValue $scYear "2025"
    Set-SlicerSingleValue $scCat  "Electronics & Mobiles"
    $excel.CalculateFull()
    Assert-Approx "Slicer Filter [2025 + Electronics] Orders"    ([double]$wsDash.Range("J16").Value2) 1108        0
    Assert-Approx "Slicer Filter [2025 + Electronics] Units"     ([double]$wsDash.Range("N16").Value2) 2744        0
    Assert-Approx "Slicer Filter [2025 + Electronics] Sales"     ([double]$wsDash.Range("B18").Value2) 45276237.38 0.05
    Assert-Approx "Slicer Filter [2025 + Electronics] Profit"    ([double]$wsDash.Range("F18").Value2) 9612227.26  0.05
    Assert-Approx "Slicer Filter [2025 + Electronics] Returned"  ([double]$wsDash.Range("J78").Value2) 65          0
    Assert-Approx "Slicer Filter [2025 + Electronics] Cancelled" ([double]$wsDash.Range("N78").Value2) 49          0

    # Verify Top 10 PivotTable also updated to 5 electronics products
    $ptTop10 = $wsPivot.PivotTables("pt_Top10_Products")
    $top10Rows = $ptTop10.RowRange.Rows.Count - 2 # minus header & grand total
    Assert-Check "Slicer Filter Updates Top10 PivotTable" ($top10Rows -eq 5) ("VisibleProductRows=$top10Rows")

    # Test Case B: Sparse combination (Pantry & Groceries + Rajasthan)
    $scYear.ClearManualFilter()
    Set-SlicerSingleValue $scCat   "Pantry & Groceries"
    Set-SlicerSingleValue $scState "Rajasthan"
    $excel.CalculateFull()
    Assert-Approx "Slicer Sparse [Pantry + Rajasthan] Orders"    ([double]$wsDash.Range("J16").Value2) 56       0
    Assert-Approx "Slicer Sparse [Pantry + Rajasthan] Sales"     ([double]$wsDash.Range("B18").Value2) 84586.54 0.05
    Assert-Approx "Slicer Sparse [Pantry + Rajasthan] Profit"    ([double]$wsDash.Range("F18").Value2) 16950.54 0.05
    Assert-Approx "Slicer Sparse [Pantry + Rajasthan] Returned"  ([double]$wsDash.Range("J78").Value2) 1        0
    Assert-Approx "Slicer Sparse [Pantry + Rajasthan] Cancelled" ([double]$wsDash.Range("N78").Value2) 4        0

    # Clear all slicers and verify full restoration
    $scCat.ClearManualFilter()
    $scState.ClearManualFilter()
    $excel.CalculateFull()
    Assert-Approx "After Clear Slicers Orders Restored" ([double]$wsDash.Range("J16").Value2) 10000        0
    Assert-Approx "After Clear Slicers Sales Restored"  ([double]$wsDash.Range("B18").Value2) 155789893.89 0.05

    $wb.Close($false)
    Release-Com $wb
    $wb = $null

    Write-VLog ("Verification Summary: {0} checks run, {1} failures." -f $checks.Count, $failures.Count)
    if ($failures.Count -gt 0) {
        throw ("Verification failed with {0} failure(s)." -f $failures.Count)
    }
}
finally {
    if ($null -ne $wb) { try { $wb.Close($false) } catch {}; Release-Com $wb }
    if ($null -ne $excel) {
        try { $excel.Quit() } catch {}
        Release-Com $excel
    }
    if ($null -ne $excelProc -and -not $excelProc.HasExited) {
        Start-Sleep -Seconds 1
        if (-not $excelProc.HasExited) {
            try { $excelProc.Kill() } catch {}
        }
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
