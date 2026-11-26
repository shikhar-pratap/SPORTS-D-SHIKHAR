# convert_to_excel.ps1
# Automates Microsoft Excel via COM to build a production multi-tab Excel Workbook with formatted tables and Pivot Analysis

$ErrorActionPreference = "Stop"

$workspaceRoot = (Get-Location).Path
$excelPath = Join-Path $workspaceRoot "data\Sports_Performance_Data.xlsx"

Write-Host "Creating Excel application COM instance..."
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $workbook = $excel.Workbooks.Add()
    # Remove default sheets except one
    while ($workbook.Worksheets.Count -gt 1) {
        $workbook.Worksheets.Item(2).Delete()
    }

    $csvConfigs = @(
        @{ SheetName = "Dim_Teams"; CsvPath = (Join-Path $workspaceRoot "data\Dim_Teams.csv"); TableName = "Table_Teams" },
        @{ SheetName = "Dim_Players"; CsvPath = (Join-Path $workspaceRoot "data\Dim_Players.csv"); TableName = "Table_Players" },
        @{ SheetName = "Fact_Matches"; CsvPath = (Join-Path $workspaceRoot "data\Fact_Matches.csv"); TableName = "Table_Matches" },
        @{ SheetName = "Fact_TeamMatchStats"; CsvPath = (Join-Path $workspaceRoot "data\Fact_TeamMatchStats.csv"); TableName = "Table_TeamMatchStats" },
        @{ SheetName = "Fact_PlayerMatchPerf"; CsvPath = (Join-Path $workspaceRoot "data\Fact_PlayerMatchPerformance.csv"); TableName = "Table_PlayerMatchPerf" },
        @{ SheetName = "Dim_Date"; CsvPath = (Join-Path $workspaceRoot "data\Dim_Date.csv"); TableName = "Table_Date" }
    )

    $isFirst = $true
    foreach ($cfg in $csvConfigs) {
        $sheet = $null
        if ($isFirst) {
            $sheet = $workbook.Worksheets.Item(1)
            $sheet.Name = $cfg.SheetName
            $isFirst = $false
        } else {
            $sheet = $workbook.Worksheets.Add([System.Reflection.Missing]::Value, $workbook.Worksheets.Item($workbook.Worksheets.Count))
            $sheet.Name = $cfg.SheetName
        }

        Write-Host "Populating sheet: $($cfg.SheetName)..."
        $rows = Import-Csv -Path $cfg.CsvPath
        if ($rows.Count -eq 0) { continue }

        $props = $rows[0].psobject.Properties | Select-Object -ExpandProperty Name
        $colCount = $props.Count
        $rowCount = $rows.Count

        # Create 2D array for fast batch insertion
        $dataArray = New-Object 'object[,]' ($rowCount + 1), $colCount

        # Headers
        for ($c = 0; $c -lt $colCount; $c++) {
            $dataArray[0, $c] = $props[$c]
        }

        # Values
        for ($r = 0; $r -lt $rowCount; $r++) {
            $rowObj = $rows[$r]
            for ($c = 0; $c -lt $colCount; $c++) {
                $val = $rowObj.($props[$c])
                # Convert numbers if numeric
                $numVal = 0.0
                if ([double]::TryParse($val, [ref]$numVal)) {
                    $dataArray[$r + 1, $c] = $numVal
                } else {
                    $dataArray[$r + 1, $c] = $val
                }
            }
        }

        $startCell = $sheet.Cells.Item(1, 1)
        $endCell = $sheet.Cells.Item($rowCount + 1, $colCount)
        $range = $sheet.Range($startCell, $endCell)
        $range.Value2 = $dataArray

        # Convert to Excel Table (ListObject)
        $xlSrcRange = 1 # xlSrcRange
        $xlYes = 1 # xlYes (has headers)
        $listObj = $sheet.ListObjects.Add($xlSrcRange, $range, [System.Reflection.Missing]::Value, $xlYes)
        $listObj.Name = $cfg.TableName
        $listObj.TableStyle = "TableStyleMedium9" # Professional Blue theme

        # Auto-fit columns
        $range.EntireColumn.AutoFit() | Out-Null
    }

    # Add Summary Dashboard Tab in Excel
    $summarySheet = $workbook.Worksheets.Add($workbook.Worksheets.Item(1))
    $summarySheet.Name = "Executive_Summary"
    $summarySheet.Tab.ColorIndex = 5 # Blue color

    # Title block
    $summarySheet.Cells.Item(1, 1).Value2 = "SPORTS TEAM PERFORMANCE EXECUTIVE DASHBOARD"
    $summarySheet.Cells.Item(1, 1).Font.Size = 18
    $summarySheet.Cells.Item(1, 1).Font.Bold = $true
    $summarySheet.Cells.Item(1, 1).Font.Color = 0xFFFFFF # White
    $summarySheet.Range("A1:H1").Interior.Color = 0x8B1C10 # Dark Navy/Blue
    $summarySheet.Range("A1:H1").Merge()

    # Subtitle
    $summarySheet.Cells.Item(2, 1).Value2 = "Premier League Analysis • Matches, Team Head-to-Head & Player Stats"
    $summarySheet.Cells.Item(2, 1).Font.Italic = $true
    $summarySheet.Cells.Item(2, 1).Font.Size = 11

    # KPI Metric Cards
    $kpiDefs = @(
        @{ Cell = "B4"; LabelCell = "B5"; Title = "Total Matches"; Formula = "=COUNTA(Table_Matches[MatchID])" },
        @{ Cell = "D4"; LabelCell = "D5"; Title = "Total Teams"; Formula = "=COUNTA(Table_Teams[TeamID])" },
        @{ Cell = "F4"; LabelCell = "F5"; Title = "Total Players"; Formula = "=COUNTA(Table_Players[PlayerID])" },
        @{ Cell = "H4"; LabelCell = "H5"; Title = "Total Goals Scored"; Formula = "=SUM(Table_Matches[HomeScore]) + SUM(Table_Matches[AwayScore])" }
    )

    foreach ($kpi in $kpiDefs) {
        $c = $summarySheet.Range($kpi.Cell)
        $c.Formula = $kpi.Formula
        $c.Font.Size = 20
        $c.Font.Bold = $true
        $c.HorizontalAlignment = -4108 # Center
        $c.Interior.Color = 0xF2F2F2 # Light grey
        
        $lbl = $summarySheet.Range($kpi.LabelCell)
        $lbl.Value2 = $kpi.Title
        $lbl.Font.Size = 10
        $lbl.Font.Bold = $true
        $lbl.Font.Color = 0x595959
        $lbl.HorizontalAlignment = -4108
    }

    $summarySheet.Columns.AutoFit() | Out-Null

    # Save Excel workbook
    Write-Host "Saving Excel workbook to $excelPath..."
    $workbook.SaveAs($excelPath, 51) # 51 = xlOpenXMLWorkbook (.xlsx)
    $workbook.Close()
    Write-Host "Workbook created successfully!"
} catch {
    Write-Error "Error building Excel workbook: $_"
} finally {
    $excel.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
