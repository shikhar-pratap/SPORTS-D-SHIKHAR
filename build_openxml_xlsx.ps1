Add-Type -AssemblyName System.IO.Compression.FileSystem

$tempDir = Join-Path $env:TEMP ("xlsx_gen_" + [Guid]::NewGuid().ToString())
New-Item -ItemType Directory -Force -Path $tempDir | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $tempDir "_rels") | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $tempDir "xl") | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $tempDir "xl\_rels") | Out-Null
New-Item -ItemType Directory -Force -Path (Join-Path $tempDir "xl\worksheets") | Out-Null

# [Content_Types].xml
$contentTypes = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet4.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet5.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet6.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>
'@
[System.IO.File]::WriteAllText((Join-Path $tempDir "[Content_Types].xml"), $contentTypes, [System.Text.Encoding]::UTF8)

# _rels/.rels
$rootRels = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>
'@
[System.IO.File]::WriteAllText((Join-Path $tempDir "_rels\.rels"), $rootRels, [System.Text.Encoding]::UTF8)

# xl/styles.xml
$stylesXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="1">
    <border><left/><right/><top/><bottom/><diagonal/></border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>
  </cellXfs>
</styleSheet>
'@
[System.IO.File]::WriteAllText((Join-Path $tempDir "xl\styles.xml"), $stylesXml, [System.Text.Encoding]::UTF8)

# Sheets mapping
$sheets = @(
    @{ Id = 1; Name = "Dim_Teams"; Csv = ".\data\Dim_Teams.csv" },
    @{ Id = 2; Name = "Dim_Players"; Csv = ".\data\Dim_Players.csv" },
    @{ Id = 3; Name = "Fact_Matches"; Csv = ".\data\Fact_Matches.csv" },
    @{ Id = 4; Name = "Fact_TeamMatchStats"; Csv = ".\data\Fact_TeamMatchStats.csv" },
    @{ Id = 5; Name = "Fact_PlayerMatchPerf"; Csv = ".\data\Fact_PlayerMatchPerformance.csv" },
    @{ Id = 6; Name = "Dim_Date"; Csv = ".\data\Dim_Date.csv" }
)

function Get-ColLetter([int]$colIndex) {
    $div = $colIndex
    $colName = ""
    while ($div -gt 0) {
        $mod = ($div - 1) % 26
        $colName = [char](65 + $mod) + $colName
        $div = [int](($div - $mod) / 26)
    }
    return $colName
}

function Escape-Xml([string]$str) {
    if ([string]::IsNullOrEmpty($str)) { return "" }
    return $str.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace('"', "&quot;").Replace("'", "&apos;")
}

# Generate sheets XML
for ($i = 0; $i -lt $sheets.Count; $i++) {
    $s = $sheets[$i]
    $csvData = Import-Csv -Path $s.Csv
    $headers = $csvData[0].psobject.Properties.Name
    
    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.AppendLine('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
    [void]$sb.AppendLine('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
    [void]$sb.AppendLine('  <sheetData>')
    
    # Header row (Row 1)
    [void]$sb.AppendLine('    <row r="1">')
    for ($c = 0; $c -lt $headers.Count; $c++) {
        $colRef = (Get-ColLetter ($c + 1)) + "1"
        $val = Escape-Xml $headers[$c]
        [void]$sb.AppendLine("      <c r=`"$colRef`" t=`"inlineStr`" s=`"1`"><is><t>$val</t></is></c>")
    }
    [void]$sb.AppendLine('    </row>')

    # Data rows
    $rowNum = 2
    foreach ($row in $csvData) {
        [void]$sb.AppendLine("    <row r=`"$rowNum`">")
        for ($c = 0; $c -lt $headers.Count; $c++) {
            $colRef = (Get-ColLetter ($c + 1)) + "$rowNum"
            $rawVal = $row.($headers[$c])
            $num = 0.0
            if ([double]::TryParse($rawVal, [ref]$num)) {
                [void]$sb.AppendLine("      <c r=`"$colRef`"><v>$rawVal</v></c>")
            } else {
                $val = Escape-Xml $rawVal
                [void]$sb.AppendLine("      <c r=`"$colRef`" t=`"inlineStr`"><is><t>$val</t></is></c>")
            }
        }
        [void]$sb.AppendLine('    </row>')
        $rowNum++
    }

    [void]$sb.AppendLine('  </sheetData>')
    [void]$sb.AppendLine('</worksheet>')

    [System.IO.File]::WriteAllText((Join-Path $tempDir "xl\worksheets\sheet$($s.Id).xml"), $sb.ToString(), [System.Text.Encoding]::UTF8)
}

# xl/workbook.xml
$wbXml = [System.Text.StringBuilder]::new()
[void]$wbXml.AppendLine('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
[void]$wbXml.AppendLine('<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">')
[void]$wbXml.AppendLine('  <sheets>')
for ($i = 0; $i -lt $sheets.Count; $i++) {
    $s = $sheets[$i]
    [void]$wbXml.AppendLine("    <sheet name=`"$($s.Name)`" sheetId=`"$($s.Id)`" r:id=`"rId$($s.Id)`"/>")
}
[void]$wbXml.AppendLine('  </sheets>')
[void]$wbXml.AppendLine('</workbook>')
[System.IO.File]::WriteAllText((Join-Path $tempDir "xl\workbook.xml"), $wbXml.ToString(), [System.Text.Encoding]::UTF8)

# xl/_rels/workbook.xml.rels
$wbRels = [System.Text.StringBuilder]::new()
[void]$wbRels.AppendLine('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
[void]$wbRels.AppendLine('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">')
for ($i = 0; $i -lt $sheets.Count; $i++) {
    $s = $sheets[$i]
    [void]$wbRels.AppendLine("  <Relationship Id=`"rId$($s.Id)`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet`" Target=`"worksheets/sheet$($s.Id).xml`"/>")
}
$stylesId = $sheets.Count + 1
[void]$wbRels.AppendLine("  <Relationship Id=`"rId$stylesId`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles`" Target=`"styles.xml`"/>")
[void]$wbRels.AppendLine('</Relationships>')
[System.IO.File]::WriteAllText((Join-Path $tempDir "xl\_rels\workbook.xml.rels"), $wbRels.ToString(), [System.Text.Encoding]::UTF8)

# Package into ZIP (.xlsx)
$outputPath = (Join-Path (Get-Location).Path "data\Sports_Performance_Data.xlsx")
if (Test-Path $outputPath) { Remove-Item $outputPath -Force }

[System.IO.Compression.ZipFile]::CreateFromDirectory($tempDir, $outputPath)
Remove-Item -Recurse -Force $tempDir
Write-Host "Excel OpenXML package created successfully at: $outputPath"
