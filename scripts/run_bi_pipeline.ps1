# Rebuilds everything from data\raw_qsr_transactions.csv: workbook, dashboard image, deck, then runs the checks.
# Needs Windows with Excel and PowerPoint. Use -SkipDeck to rebuild only the workbook.
param([switch]$SkipDeck)

$ErrorActionPreference = "Stop"
$here = Split-Path -Parent $MyInvocation.MyCommand.Path
$root = Split-Path -Parent $here
New-Item -ItemType Directory -Force -Path (Join-Path $root "docs\images"), (Join-Path $root "presentation") | Out-Null

function Invoke-Step($name, $file, $arguments = @()) {
    Write-Output "`n=== $name ==="
    & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $here $file) @arguments
    if ($LASTEXITCODE -ne 0) { throw "$file failed" }
}
Invoke-Step "1. Build the workbook" "build_workbook.ps1"
Invoke-Step "2. Save the dashboard image" "render_pdf.ps1" @("-Pdf", (Join-Path $root "docs\dashboard.pdf"), "-Png", (Join-Path $root "docs\images\dashboard.png"))
if (-not $SkipDeck) { Invoke-Step "3. Build the deck" "build_deck.ps1" }
Invoke-Step "4. Check the results against the raw file" "verify_workbook.ps1"
