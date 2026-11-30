# PowerShell script to check freeze panes in xlsx
Add-Type -AssemblyName System.IO.Compression.FileSystem

$file = "C:\Users\wilki\Refilling station\web\data\GonzalesInventory.xlsx"
$tempDir = "C:\temp\xlsx_check"
if (Test-Path $tempDir) { Remove-Item $tempDir -Recurse -Force }
New-Item -ItemType Directory -Path $tempDir | Out-Null

[System.IO.Compression.ZipFile]::ExtractToDirectory($file, $tempDir)

$sheets = @(
    "xl/worksheets/sheet1.xml",
    "xl/worksheets/sheet2.xml",
    "xl/worksheets/sheet3.xml",
    "xl/worksheets/sheet4.xml",
    "xl/worksheets/sheet5.xml",
    "xl/worksheets/sheet6.xml"
)

foreach ($sheet in $sheets) {
    $path = Join-Path $tempDir $sheet
    if (Test-Path $path) {
        $xml = Get-Content $path -Raw
        Write-Host "=== $sheet ==="

        # Check cols
        if ($xml -match '<cols>(.*?)</cols>') {
            Write-Host "COLS: $($matches[0])"
        } else {
            Write-Host "COLS: MISSING"
        }

        # Check sheetView
        if ($xml -match '<sheetView[^>]*>') {
            Write-Host "SHEETVIEW: $($matches[0])"
        } else {
            Write-Host "SHEETVIEW: MISSING"
        }
        Write-Host ""
    }
}

# Cleanup
Remove-Item $tempDir -Recurse -Force