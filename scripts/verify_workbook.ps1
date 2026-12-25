# Recalculates the corrected totals from the raw CSV, without using Excel or Power Query,
# and compares them with the values saved in the workbook and the deck.
# Runs in Windows PowerShell 5.1 and in PowerShell 7 on Linux (GitHub Actions).

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$root  = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$inv   = [System.Globalization.CultureInfo]::InvariantCulture
$xlsx  = Join-Path $root "Excel - QSR Data Analysis.xlsx"
$deck  = Join-Path (Join-Path $root "presentation") "QSR_Executive_Deck.pptx"
$csv   = Join-Path (Join-Path $root "data") "raw_qsr_transactions.csv"
$fails = New-Object System.Collections.Generic.List[string]

function Test-Equal($label, $actual, $expected) {
    $ok = if ($expected -is [string]) { "$actual" -eq $expected } else { [math]::Abs([double]::Parse("$actual", $inv) - [double]$expected) -lt 0.005 }
    $mark = if ($ok) { "OK  " } else { "FAIL" }
    Write-Output ("{0}  {1}: {2}" -f $mark, $label, $actual)
    if (-not $ok) { $fails.Add("$label is '$actual', expected '$expected'") }
}

# ---- 1. Work out the right answer from the raw file ----
$rows = @(Import-Csv $csv | ForEach-Object {
    [pscustomobject]@{ Id = $_.'Order ID'.Trim(); Month = $_.Date.Substring(0, 7); Date = [datetime]::ParseExact($_.Date, 'yyyy-MM-dd', $inv)
        Product = $_.Product.Trim(); City = $_.City.Trim(); Price = [decimal]::Parse($_.Price, $inv); Qty = [int]$_.Quantity }
})
$usual = @{}
foreach ($g in ($rows | Group-Object Product)) { $usual[$g.Name] = ($g.Group | Group-Object Price | Sort-Object Count -Descending | Select-Object -First 1).Group[0].Price }
$good = @{}
foreach ($r in $rows) { if ($r.Price -eq $usual[$r.Product]) { $good["$($r.Id)|$($r.Product)|$($r.Qty)"] = $true } }
$offPrice = @($rows | Where-Object { $_.Price -ne $usual[$_.Product] })
$clean    = @($rows | Where-Object { $_.Price -eq $usual[$_.Product] -or -not $good["$($_.Id)|$($_.Product)|$($_.Qty)"] })
function Get-Revenue($set) { $t = [decimal]0; foreach ($r in $set) { $t += $r.Qty * $usual[$r.Product] }; $t }
function Get-PerDay($month) { $set = @($clean | Where-Object { $_.Month -eq $month }); $d = $set.Date | Sort-Object; (Get-Revenue $set) / (($d[-1] - $d[0]).Days + 1) }
$received = [decimal]0; foreach ($r in $rows) { $received += $r.Qty * $r.Price }
$revenue  = Get-Revenue $clean

# ---- 2. Read the saved workbook values ----
$zip = [System.IO.Compression.ZipFile]::OpenRead($xlsx)
function Read-Part($z, $name) { $sr = New-Object System.IO.StreamReader($z.GetEntry($name).Open()); try { [xml]$sr.ReadToEnd() } finally { $sr.Dispose() } }
$shared = @((Read-Part $zip "xl/sharedStrings.xml").sst.si | ForEach-Object { $_.InnerText })
$rels = @{}; foreach ($r in (Read-Part $zip "xl/_rels/workbook.xml.rels").Relationships.Relationship) { $rels[$r.Id] = $r.Target }
$cells = @{}; $errors = 0; $sheetNames = @()
foreach ($s in (Read-Part $zip "xl/workbook.xml").workbook.sheets.sheet) {
    $sheetNames += $s.name; $map = @{}
    $part = Read-Part $zip ("xl/" + $rels[$s.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")])
    foreach ($c in $part.GetElementsByTagName("c")) {
        if ($c.t -eq "e") { $errors++; Write-Output "      formula error in $($s.name)!$($c.r): $($c.v)" }
        $map[$c.r] = if ($c.t -eq "s") { $shared[[int]$c.v] } else { "$($c.v)" }
    }
    $cells[$s.name] = $map
}
$zip.Dispose()
$dash = $cells["Executive_Summary"]; $chk = $cells["Data_Checks"]

# ---- 3. Compare ----
Test-Equal "Sheets" ($sheetNames -join ", ") "Raw_Data, Power_Query_Clean, Data_Checks, Analysis_Pivots, Executive_Summary"
Test-Equal "Formula errors" $errors 0
Test-Equal "Raw rows" $chk["C6"] $rows.Count
Test-Equal "Raw revenue" $chk["D6"] $received
Test-Equal "Off-price rows caught" @($cells["Data_Checks"].Keys | Where-Object { $_ -match '^B(\d+)$' -and [int]$Matches[1] -gt 33 }).Count $offPrice.Count
Test-Equal "Clean rows" $chk["C10"] $clean.Count
Test-Equal "Clean revenue" $chk["D10"] $revenue
Test-Equal "Workbook result" $chk["E13"] "All checks pass"
Test-Equal "Dashboard revenue" $dash["B6"] $revenue
Test-Equal "Dashboard orders" $dash["D6"] @($clean.Id | Select-Object -Unique).Count
foreach ($n in 12..16) {
    $city = $dash["B$n"]; $prod = $dash["I$n"]
    Test-Equal "$city revenue" $dash["E$n"] (Get-Revenue @($clean | Where-Object { $_.City -eq $city }))
    Test-Equal "$prod revenue" $dash["L$n"] (Get-Revenue @($clean | Where-Object { $_.Product -eq $prod }))
}
Test-Equal "November revenue per day" $dash["G21"] (Get-PerDay "2022-11")
Test-Equal "December revenue per day" $dash["G22"] (Get-PerDay "2022-12")

if (Test-Path $deck) {
    $zip = [System.IO.Compression.ZipFile]::OpenRead($deck); $text = ""
    foreach ($e in $zip.Entries) { if ($e.FullName -match '^ppt/slides/slide\d+\.xml$') { $text += (Read-Part $zip $e.FullName).DocumentElement.InnerText + " " } }
    $zip.Dispose()
    $want = '$' + $revenue.ToString("N0", $inv)
    Test-Equal "Deck shows the workbook revenue" $(if ($text.Contains($want)) { $want } else { "not found" }) $want
} else { $fails.Add("Missing deck: $deck") }

if ($fails.Count) { Write-Output "`n$($fails.Count) check(s) failed:"; $fails | ForEach-Object { Write-Output "  $_" }; exit 1 }
Write-Output "`nAll checks pass."
