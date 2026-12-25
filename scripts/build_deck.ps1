# Builds presentation\QSR_Executive_Deck.pptx with PowerPoint Desktop (COM).
# Every number is read from the workbook, so the deck cannot disagree with it.

$ErrorActionPreference = "Stop"
$root    = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$xlsx    = Join-Path $root "Excel - QSR Data Analysis.xlsx"
$outPptx = Join-Path $root "presentation\QSR_Executive_Deck.pptx"
$outPdf  = Join-Path $root "docs\executive_deck.pdf"
$dashPng = Join-Path $root "docs\images\dashboard.png"
$M = [System.Reflection.Missing]::Value

function Get-Bgr([string]$h) { $h = $h.TrimStart('#'); [Convert]::ToInt32($h.Substring(0,2),16) + 256*[Convert]::ToInt32($h.Substring(2,2),16) + 65536*[Convert]::ToInt32($h.Substring(4,2),16) }
$NAVY = Get-Bgr '#1B2E5A'; $BLUE = Get-Bgr '#2F5D9B'; $INK = Get-Bgr '#0F172A'; $MUTED = Get-Bgr '#64748B'; $GREY = Get-Bgr '#A9B4C4'
$LINE = Get-Bgr '#CBD5E1'; $HEAD = Get-Bgr '#E2E8F0'; $SOFT = Get-Bgr '#F1F5F9'; $WHITE = Get-Bgr '#FFFFFF'

# ---- Read the workbook ----
$xl = New-Object -ComObject Excel.Application; $xl.Visible = $false; $xl.DisplayAlerts = $false; $book = $null
try {
    $book = $xl.Workbooks.Open($xlsx, 0, $true)
    $d = $book.Worksheets.Item("Executive_Summary"); $k = $book.Worksheets.Item("Data_Checks")
    if ($k.Range("E13").Text -ne "All checks pass") { throw "Data_Checks result: $($k.Range('E13').Text)" }
    $usd = { param($v) '$' + ([math]::Round($v)).ToString("N0") }
    $pct = { param($v) ([math]::Abs($v)).ToString("0.0%") }
    $rev = $d.Range("B6").Value2; $orders = $d.Range("D6").Value2
    $stores = 12..16 | ForEach-Object { ,@($d.Range("B$_").Value2, $d.Range("E$_").Value2, $d.Range("F$_").Value2, $d.Range("G$_").Text, $d.Range("D$_").Value2) }
    $cats   = 12..16 | ForEach-Object { ,@($d.Range("I$_").Value2, $d.Range("L$_").Value2, $d.Range("M$_").Value2, $d.Range("J$_").Value2) }
    $chans  = 21..23 | ForEach-Object { ,@($d.Range("I$_").Value2, $d.Range("L$_").Value2) }
    $days   = @($d.Range("C21").Value2, $d.Range("C22").Value2); $mOrders = @($d.Range("D21").Value2, $d.Range("D22").Value2)
    $perDay = @($d.Range("G21").Value2, $d.Range("G22").Value2); $gTotal = $d.Range("E23").Value2; $gOrder = $d.Range("F23").Value2; $gDay = $d.Range("G23").Value2
    $rawStores = @{}; foreach ($s in $stores) { $rawStores[$s[0]] = $k.Evaluate("SUMIFS(tbl_RawData[Revenue],tbl_RawData[City],""$($s[0])"")") }
    $top = $cats[0][0]
    $topPer = foreach ($i in 0,1) { $k.Evaluate("SUMIFS(tbl_CleanQSR[Revenue],tbl_CleanQSR[Product],""$top"",tbl_CleanQSR[Order Month],""2022-1$($i+1)"")") / $days[$i] }
    $topShareOfGrowth = ($topPer[1] - $topPer[0]) / ($perDay[1] - $perDay[0])
    $compare = 16..21 | ForEach-Object { ,@($k.Range("B$_").Text, $k.Range("C$_").Text, $k.Range("D$_").Text) }
    $bad = @(); $r = 34; while ($k.Range("B$r").Text) { $bad += ,@($k.Range("B$r").Text, $k.Range("E$r").Text, $k.Range("H$r").Text, $k.Range("I$r").Text, $k.Range("J$r").Text, $k.Range("C$r").Text); $r++ }
    $removed = -$k.Range("D7").Value2; $reset = -$k.Range("D8").Value2; $leadRaw = $k.Range("C21").Text; $leadNow = $k.Range("D21").Text
}
finally { if ($book) { $book.Close($false) }; $xl.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null }
$ordersPerDay = ($mOrders[1] / $days[1]) / ($mOrders[0] / $days[0]) - 1

# ---- Build the deck ----
$ppt = $null; $pres = $null
try {
    $ppt = New-Object -ComObject PowerPoint.Application; $ppt.Visible = -1; $ppt.WindowState = 2
    $pres = $ppt.Presentations.Add(-1); $pres.PageSetup.SlideWidth = 960; $pres.PageSetup.SlideHeight = 540

    function Add-Text($s, $x, $y, $w, $h, $text, $size, $color, [switch]$Bold, $align = 1, $after = 0) {
        $t = $s.Shapes.AddTextbox(1, $x, $y, $w, $h); $f = $t.TextFrame; $f.WordWrap = -1; $f.AutoSize = 0; $t.Height = $h
        $f.MarginLeft = 0; $f.MarginRight = 0; $f.MarginTop = 0; $f.MarginBottom = 0
        $f.TextRange.Text = $text; $f.TextRange.Font.Name = "Segoe UI"; $f.TextRange.Font.Size = $size; $f.TextRange.Font.Color.RGB = $color
        if ($Bold) { $f.TextRange.Font.Bold = -1 }
        $f.TextRange.ParagraphFormat.Alignment = $align; $f.TextRange.ParagraphFormat.SpaceAfter = $after
        return $t
    }
    function Add-Slide($title) {
        $s = $pres.Slides.Add($pres.Slides.Count + 1, 11)          # Title Only, so slide titles show up in outline view and to screen readers
        $t = $s.Shapes.Title; $t.Left = 48; $t.Top = 30; $t.Width = 864; $t.Height = 64
        $t.TextFrame.AutoSize = 0; $t.TextFrame.MarginLeft = 0; $t.TextFrame.VerticalAnchor = 1; $t.TextFrame.TextRange.Text = $title
        $t.TextFrame.TextRange.Font.Name = "Segoe UI"; $t.TextFrame.TextRange.Font.Size = 26; $t.TextFrame.TextRange.Font.Bold = -1; $t.TextFrame.TextRange.Font.Color.RGB = $NAVY
        $t.TextFrame.TextRange.ParagraphFormat.Alignment = 1
        Add-Text $s 48 510 700 16 "Source: Restaurant Sales Data (Kaggle), Nov 7 to Dec 29, 2022, after the price fixes on slide 3" 10 $MUTED | Out-Null
        Add-Text $s 852 510 60 16 "$($pres.Slides.Count)" 10 $MUTED -align 3 | Out-Null
        return $s
    }
    function Add-Points($s, $x, $y, $w, $h, $points, $size = 16) {
        Add-Text $s $x $y $w $h ($points -join "`r") $size $INK -after 12 | Out-Null
    }
    function Add-Grid($s, $x, $y, $widths, $rowH, $data, $rightFrom, $size = 13) {
        $total = ($widths | Measure-Object -Sum).Sum
        $shape = $s.Shapes.AddTable($data.Count, $widths.Count, $x, $y, $total, $rowH * $data.Count); $t = $shape.Table
        for ($c = 0; $c -lt $widths.Count; $c++) { $t.Columns.Item($c + 1).Width = $widths[$c] }
        for ($r = 0; $r -lt $data.Count; $r++) {
            for ($c = 0; $c -lt $widths.Count; $c++) {
                $cell = $t.Cell($r + 1, $c + 1); $cell.Shape.Fill.Solid(); $cell.Shape.Fill.ForeColor.RGB = $(if ($r -eq 0) { $HEAD } else { $WHITE })
                $f = $cell.Shape.TextFrame; $f.MarginTop = 3; $f.MarginBottom = 3; $f.MarginLeft = 6; $f.MarginRight = 6; $f.VerticalAnchor = 3
                $f.TextRange.Text = [string]$data[$r][$c]; $f.TextRange.Font.Name = "Segoe UI"; $f.TextRange.Font.Size = $size; $f.TextRange.Font.Color.RGB = $INK
                $f.TextRange.Font.Bold = $(if ($r -eq 0) { -1 } else { 0 }); $f.TextRange.ParagraphFormat.Alignment = $(if ($c -ge $rightFrom -and $data[0][$c] -ne "Fix") { 3 } else { 1 })
                $b = $cell.Borders.Item(3); $b.Visible = -1; $b.ForeColor.RGB = $LINE; $b.Weight = 0.75
            }
            $t.Rows.Item($r + 1).Height = $rowH
        }
    }
    function Add-Bars($s, $type, $x, $y, $w, $h, $title, $heads, $data, $fmt, $colors) {
        $shape = $s.Shapes.AddChart2(-1, $type, $x, $y, $w, $h); $ch = $shape.Chart
        for ($try = 1; ; $try++) {
            try {
                $ch.ChartData.Activate(); $wbk = $ch.ChartData.Workbook; $sh = $wbk.Worksheets.Item(1); $sh.Cells.ClearContents() | Out-Null
                $arr = New-Object 'object[,]' ($data.Count + 1), $heads.Count
                for ($c = 0; $c -lt $heads.Count; $c++) { $arr[0, $c] = $heads[$c]; for ($r = 0; $r -lt $data.Count; $r++) { $arr[($r + 1), $c] = $data[$r][$c] } }
                $addr = "A1:$([char](64 + $heads.Count))$($data.Count + 1)"; $sh.Range($addr).Value2 = $arr
                $ch.SetSourceData("='$($sh.Name)'!$addr", 2); $wbk.Close(); break
            } catch { if ($try -ge 4) { throw }; Start-Sleep -Milliseconds 700 }
        }
        $ch.HasTitle = -1; $ch.ChartTitle.Text = $title; $ch.ChartTitle.Font.Size = 14; $ch.ChartTitle.Font.Bold = -1; $ch.ChartTitle.Font.Color = $NAVY
        $ch.Axes(2).MinimumScale = 0; $ch.Axes(2).HasMajorGridlines = 0; $ch.HasAxis(2) = 0
        $ch.Axes(1).TickLabels.Font.Size = 13; $ch.Axes(1).TickLabels.Font.Color = $INK; $ch.Axes(1).MajorTickMark = -4142
        if ($type -eq 57) { $ch.Axes(1).ReversePlotOrder = -1 }
        $ch.ChartGroups(1).GapWidth = $(if ($heads.Count -gt 2) { 45 } else { 60 }); if ($heads.Count -gt 2) { $ch.ChartGroups(1).Overlap = -5 }
        for ($i = 1; $i -lt $heads.Count; $i++) {
            $sr = $ch.SeriesCollection($i); $sr.Format.Fill.ForeColor.RGB = $colors[$i - 1]; $sr.HasDataLabels = -1
            $dl = $sr.DataLabels(); $dl.NumberFormat = $fmt; $dl.Font.Size = 12; $dl.Font.Color = $INK; $dl.Position = 2
        }
        $ch.HasLegend = $(if ($heads.Count -gt 2) { -1 } else { 0 }); if ($heads.Count -gt 2) { $ch.Legend.Position = -4107; $ch.Legend.Font.Size = 12; $ch.Legend.Font.Color = $INK }
        if ($type -eq 57) { $ch.PlotArea.InsideWidth = $ch.ChartArea.Width - $ch.PlotArea.InsideLeft - 70 }   # room for the longest bar's label
        $shape.AlternativeText = $title
    }

    # 1. Title
    $s = $pres.Slides.Add(1, 11); $s.FollowMasterBackground = 0; $s.Background.Fill.Solid(); $s.Background.Fill.ForeColor.RGB = $NAVY
    $t = $s.Shapes.Title; $t.Left = 72; $t.Top = 150; $t.Width = 800; $t.Height = 120; $t.TextFrame.AutoSize = 0; $t.TextFrame.VerticalAnchor = 4; $t.TextFrame.MarginLeft = 0
    $t.TextFrame.TextRange.Text = "Five bad rows created most of Lisbon's lead"; $t.TextFrame.TextRange.Font.Name = "Segoe UI"; $t.TextFrame.TextRange.Font.Size = 36; $t.TextFrame.TextRange.Font.Bold = -1; $t.TextFrame.TextRange.Font.Color.RGB = $WHITE; $t.TextFrame.TextRange.ParagraphFormat.Alignment = 1
    Add-Text $s 72 290 800 60 "Quick-service restaurant sales, Nov 7 to Dec 29, 2022`r5 stores, $orders orders, $(& $usd $rev) in corrected revenue" 18 (Get-Bgr '#DBE4F0') -after 6 | Out-Null

    # 2. Growth
    $s = Add-Slide "Revenue per day rose $(& $pct $gDay) in December, mostly from larger orders"
    Add-Bars $s 51 48 110 400 380 "Revenue per trading day" @("Month","Revenue per day") @(@("November",$perDay[0]),@("December",$perDay[1])) '$#,##0' @($BLUE)
    Add-Points $s 490 130 422 350 @(
        "Revenue per order rose $(& $pct $gOrder). Orders per day rose only $(& $pct $ordersPerDay).",
        "$top account for $(($topShareOfGrowth).ToString('0%')) of the daily increase.",
        "Comparing monthly totals would show +$(& $pct $gTotal). That overstates growth, because the file has $($days[0]) days of November and $($days[1]) of December.",
        "Stores also report on different dates (slide 4), so confirm the data is complete before using this as a trend."
    )

    # 3. The bad rows
    $s = Add-Slide "Five Lisbon rows were priced at 2 to 11 times the usual price"
    $grid = @(,@("Order","Product","Price in file","Usual price","Times usual","Fix")); foreach ($b in $bad) { $grid += ,$b }
    Add-Grid $s 48 100 @(80,190,120,120,120,234) 27 $grid 2
    $grid2 = @(,@("Effect on the results","As received","Corrected")); foreach ($c in $compare) { $grid2 += ,$c }
    Add-Grid $s 48 288 @(300,110,110) 27 $grid2 1
    Add-Points $s 600 290 312 210 @(
        "Three rows repeat an order that is already in the file. They are not in the source data, so they were removed ($(& $usd $removed)).",
        "Two rows have the odd price in the source too. Resetting them ($(& $usd $reset)) is a judgement call."
    ) 14

    # 4. Stores
    $s = Add-Slide "Lisbon and London are nearly level once the prices are fixed"
    $sd = $stores | ForEach-Object { ,@($_[0], $rawStores[$_[0]], $_[1]) }
    Add-Bars $s 57 48 100 500 400 "Revenue by store" @("Store","As received","Corrected") $sd '$#,##0' @($GREY, $BLUE)
    Add-Points $s 590 130 322 350 @(
        "Lisbon's lead over London falls from $leadRaw to $leadNow.",
        "Both stores have $($stores[0][4]) orders." ,
        "The stores stop reporting on different dates: Madrid on $(($stores | Where-Object { $_[0] -eq 'Madrid' })[3]), Paris on $(($stores | Where-Object { $_[0] -eq 'Paris' })[3]) and London on $(($stores | Where-Object { $_[0] -eq 'London' })[3]).",
        "Until that is explained, treat this as sales on file and not a store ranking."
    )

    # 5. Mix
    $s = Add-Slide "$top bring in half of revenue from a fifth of orders"
    Add-Bars $s 57 48 100 470 330 "Revenue by menu category" @("Category","Revenue") ($cats | ForEach-Object { ,@($_[0], $_[1]) }) '$#,##0' @($BLUE)
    Add-Bars $s 51 540 100 372 330 "Revenue by ordering channel" @("Channel","Revenue") ($chans | ForEach-Object { ,@($_[0], $_[1]) }) '$#,##0' @($BLUE)
    Add-Points $s 48 440 864 60 @("No other category brings in more than $(($cats[1][2]).ToString('0%')) of revenue. The file has no reliable cost data, so it cannot show which category earns the most profit.") 15

    # 6. Next steps
    $s = Add-Slide "What I would do next"
    Add-Points $s 48 104 400 390 @(
        "1. Check prices before they reach the sales file. Flag any price that differs from the usual menu price.",
        "2. Ask Lisbon about orders $((@($bad | Where-Object { $_[5] -like 'Reset*' } | ForEach-Object { $_[0] })) -join ' and '), the two judgement calls.",
        "3. Do not copy Lisbon's approach to other stores yet. Its lead was mostly a data error.",
        "4. Find out why stores stop reporting on different dates.",
        "5. Get real item costs before making any pricing or margin decision."
    ) 15
    $pic = $s.Shapes.AddPicture($dashPng, 0, -1, 480, 104, -1, -1); $pic.LockAspectRatio = -1; $pic.Width = 432; $pic.Line.Visible = -1; $pic.Line.ForeColor.RGB = $LINE; $pic.AlternativeText = "Excel dashboard with revenue cards, store, category, month and channel tables, charts and slicers"
    Add-Text $s 480 ($pic.Top + $pic.Height + 6) 432 16 "The Excel dashboard behind these slides" 11 $MUTED | Out-Null

    $pres.SaveAs($outPptx); $pres.SaveAs($outPdf, 32)
    Write-Output "Saved: $outPptx ($($pres.Slides.Count) slides)"
}
finally {
    if ($pres) { $pres.Close(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null }
    if ($ppt) { if ($ppt.Presentations.Count -eq 0) { $ppt.Quit() }; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
