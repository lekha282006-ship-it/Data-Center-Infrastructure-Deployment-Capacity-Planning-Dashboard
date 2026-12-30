param(
    [string]$ProjectRoot = (Split-Path -Parent $PSScriptRoot)
)

$ErrorActionPreference = "Stop"
$generator = Join-Path $ProjectRoot "scripts\generate_project.py"
$enhancer = Join-Path $ProjectRoot "scripts\add_excel_pivots.ps1"

Write-Output "Generating deterministic datasets, workbook sheets, and Power BI assets..."
& py -3.11 $generator
if ($LASTEXITCODE -ne 0) {
    throw "The Python generator failed with exit code $LASTEXITCODE."
}

Write-Output "Creating native Excel tables, PivotTables, slicers, and calculated values..."
& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $enhancer -ProjectRoot $ProjectRoot
if ($LASTEXITCODE -ne 0) {
    throw "Excel workbook enhancement failed with exit code $LASTEXITCODE."
}

Write-Output "Running end-to-end CSV and workbook validation..."
& py -3.11 (Join-Path $ProjectRoot "scripts\validate_project.py")
if ($LASTEXITCODE -ne 0) {
    throw "Project validation failed with exit code $LASTEXITCODE."
}

Write-Output "Portfolio build completed."
