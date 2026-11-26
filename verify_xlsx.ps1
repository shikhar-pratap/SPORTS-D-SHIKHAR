Add-Type -AssemblyName System.IO.Compression.FileSystem

$xlsxPath = "C:\projects\SportsDashboard\data\Sports_Performance_Data.xlsx"
$zip = [System.IO.Compression.ZipFile]::OpenRead($xlsxPath)
Write-Host "Total entries in zip: " $zip.Entries.Count
foreach ($entry in $zip.Entries) {
    Write-Host " - " $entry.FullName
}
$zip.Dispose()
