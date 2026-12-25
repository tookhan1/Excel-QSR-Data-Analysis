# Builds "Excel - QSR Data Analysis.xlsx" from data\raw_qsr_transactions.csv with Excel Desktop (COM).
# The workbook is built in a temp file and only replaces the real one if every check passes.

$ErrorActionPreference = "Stop"

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$root      = Split-Path -Parent $scriptDir
$csvPath   = Join-Path $root "data\raw_qsr_transactions.csv"
$pqDir     = Join-Path $root "power_query"
$outXlsx   = Join-Path $root "Excel - QSR Data Analysis.xlsx"
$tmpXlsx   = Join-Path ([System.IO.Path]::GetTempPath()) ("qsr_build_" + [guid]::NewGuid().ToString("N") + ".xlsx")
$pdfPath   = Join-Path $root "docs\dashboard.pdf"
$missing   = [System.Reflection.Missing]::Value

function Get-Bgr([string]$hex) {
    # Excel stores colours as blue-green-red, so convert from the usual #RRGGBB
    $h = $hex.TrimStart('#')
    return [Convert]::ToInt32($h.Substring(0,2),16) + 256 * [Convert]::ToInt32($h.Substring(2,2),16) + 65536 * [Convert]::ToInt32($h.Substring(4,2),16)
}
$NAVY = Get-Bgr '#1B2E5A'; $BLUE = Get-Bgr '#2F5D9B'; $INK = Get-Bgr '#0F172A'; $MUTED = Get-Bgr '#64748B'
$LINE = Get-Bgr '#CBD5E1'; $HEAD = Get-Bgr '#E2E8F0'; $SOFT = Get-Bgr '#F1F5F9'; $WHITE = Get-Bgr '#FFFFFF'
$PALE = Get-Bgr '#DBE4F0'
$OKBG = Get-Bgr '#DCFCE7'; $OKFG = Get-Bgr '#166534'; $BADBG = Get-Bgr '#FEE2E2'; $BADFG = Get-Bgr '#991B1B'

$rows = @(Import-Csv $csvPath)
$xl = $null; $wb = $null

try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false; $xl.DisplayAlerts = $false; $xl.ScreenUpdating = $false
    $wb = $xl.Workbooks.Add()
    while ($wb.Worksheets.Count -lt 5) { $wb.Worksheets.Add($missing, $wb.Worksheets.Item($wb.Worksheets.Count)) | Out-Null }

    $names = @("Raw_Data", "Power_Query_Clean", "Data_Checks", "Analysis_Pivots", "Executive_Summary")
    for ($i = 0; $i -lt 5; $i++) { $wb.Worksheets.Item($i + 1).Name = $names[$i] }
    $wsRaw = $wb.Worksheets.Item(1); $wsClean = $wb.Worksheets.Item(2); $wsChk = $wb.Worksheets.Item(3)
    $wsPivot = $wb.Worksheets.Item(4); $wsExec = $wb.Worksheets.Item(5)
    $wsRaw.Tab.Color = $MUTED; $wsClean.Tab.Color = $MUTED; $wsChk.Tab.Color = $BLUE; $wsPivot.Tab.Color = $MUTED; $wsExec.Tab.Color = $NAVY

    # =====================================================================
    # 1. Raw_Data: the file exactly as received, with problem cells marked
    # =====================================================================
    $headers = @("Order ID","Date","Product","Price","Quantity","Cost","City","Country/Region","Purchase Type","Payment Method","Manager","Revenue")
    $n = $rows.Count; $last = $n + 1
    $data = New-Object 'object[,]' $last, 12
    for ($c = 0; $c -lt 12; $c++) { $data[0, $c] = $headers[$c] }
    for ($i = 0; $i -lt $n; $i++) {
        $r = $rows[$i]
        $data[($i+1), 0] = [string]$r."Order ID"
        $data[($i+1), 1] = [datetime]::ParseExact($r.Date, "yyyy-MM-dd", $null)
        $data[($i+1), 2] = [string]$r.Product
        $data[($i+1), 3] = [double]$r.Price
        $data[($i+1), 4] = [int]$r.Quantity
        $data[($i+1), 5] = [double]$r.Cost
        $data[($i+1), 6] = [string]$r.City
        $data[($i+1), 7] = [string]$r."Country/Region"
        $data[($i+1), 8] = [string]$r."Purchase Type"
        $data[($i+1), 9] = [string]$r."Payment Method"
        $data[($i+1), 10] = [string]$r.Manager
        $data[($i+1), 11] = [double]$r.Revenue
    }
    $wsRaw.Range("A1:A$last").NumberFormat = "@"      # IDs stay text
    $rawRange = $wsRaw.Range("A1:L$last"); $rawRange.Value2 = $data
    $wsRaw.Range("B2:B$last").NumberFormat = "yyyy-mm-dd"
    $wsRaw.Range("D2:D$last").NumberFormat = '$#,##0.00'; $wsRaw.Range("F2:F$last").NumberFormat = '$#,##0.00'; $wsRaw.Range("L2:L$last").NumberFormat = '$#,##0.00'
    $wsRaw.Range("E2:E$last").NumberFormat = "#,##0"
    $tblRaw = $wsRaw.ListObjects.Add(1, $rawRange, $missing, 1); $tblRaw.Name = "tbl_RawData"; $tblRaw.TableStyle = "TableStyleLight1"
    $wsRaw.Range("L2:L$last").Formula2 = "=ROUND([@Quantity]*[@Price],2)"

    # Warn (not block) on bad entries, so pasted rows are flagged and never lost
    $dv = $wsRaw.Range("C2:C$last").Validation; $dv.Delete(); $dv.Add(3, 2, 1, "Burgers,Fries,Beverages,Chicken Sandwiches,Sides & Other") | Out-Null
    $dv.ErrorTitle = "Unexpected product"; $dv.ErrorMessage = "Expected Burgers, Fries, Beverages, Chicken Sandwiches or Sides & Other."
    foreach ($col in "D","E") {
        $dv = $wsRaw.Range("${col}2:$col$last").Validation; $dv.Delete(); $dv.Add(2, 2, 5, "0") | Out-Null
        $dv.ErrorTitle = "Check this number"; $dv.ErrorMessage = "Price and quantity must be greater than 0."
    }

    function Add-FormulaFormat($rng, $formula, $bg, $fg) {
        $rng.Worksheet.Activate(); $rng.Cells.Item(1,1).Select() | Out-Null   # relative references follow the active cell
        $f = $rng.FormatConditions.Add(2, $missing, $formula); $f.Interior.Color = $bg; $f.Font.Color = $fg; $f.Font.Bold = $true
    }
    Add-FormulaFormat $wsRaw.Range("A2:A$last") '=LEN(TRIM($A2))=0' $BADBG $BADFG
    Add-FormulaFormat $wsRaw.Range("D2:D$last") "=`$D2<>MODE.SNGL(IF(`$C`$2:`$C`$$last=`$C2,`$D`$2:`$D`$$last))" $BADBG $BADFG
    Add-FormulaFormat $wsRaw.Range("E2:E$last") '=OR(NOT(ISNUMBER($E2)),$E2<=0)' $BADBG $BADFG

    $wsRaw.Range("N2").Value2 = "Checks before refresh"; $wsRaw.Range("O2").Value2 = "Rows"
    $wsRaw.Range("N3").Value2 = "Blank order IDs";                      $wsRaw.Range("O3").Formula2 = '=SUM(--(LEN(TRIM(tbl_RawData[Order ID]))=0))'
    $wsRaw.Range("N4").Value2 = "Price or quantity of 0 or less";       $wsRaw.Range("O4").Formula2 = '=SUM(--((tbl_RawData[Price]<=0)+(tbl_RawData[Quantity]<=0)>0))'
    $wsRaw.Range("N5").Value2 = "Unexpected products";                  $wsRaw.Range("O5").Formula2 = '=SUM(--ISNA(MATCH(TRIM(tbl_RawData[Product]),{"Burgers","Fries","Beverages","Chicken Sandwiches","Sides & Other"},0)))'
    $wsRaw.Range("N6").Value2 = "Prices off the usual price (red)";     $wsRaw.Range("O6").Formula2 = '=SUM(--(MAP(tbl_RawData[Product],tbl_RawData[Price],LAMBDA(p,x,x<>MODE.SNGL(IF(tbl_RawData[Product]=p,tbl_RawData[Price]))))))'
    $wsRaw.Range("N7").Value2 = "Rows with stray spaces";               $wsRaw.Range("O7").Formula2 = '=SUM(--((LEN(tbl_RawData[Purchase Type])<>LEN(TRIM(tbl_RawData[Purchase Type])))+(LEN(tbl_RawData[Payment Method])<>LEN(TRIM(tbl_RawData[Payment Method])))>0))'
    $wsRaw.Range("N9").Value2 = "Power Query fixes the last two. Fix the first three here."
    $wsRaw.Range("N10").Value2 = "Cost is not in the source dataset and is not used."
    $wsRaw.Range("N9:N10").Font.Color = $MUTED; $wsRaw.Range("N9:N10").Font.Italic = $true
    $wsRaw.Range("N2:O2").Interior.Color = $NAVY; $wsRaw.Range("N2:O2").Font.Color = $WHITE; $wsRaw.Range("N2:O2").Font.Bold = $true
    $wsRaw.Range("N2:O7").Borders.LineStyle = 1; $wsRaw.Range("N2:O7").Borders.Color = $LINE
    $wsRaw.Columns.AutoFit() | Out-Null; $wsRaw.Range("N1").ColumnWidth = 34; $wsRaw.Range("O1").ColumnWidth = 9

    # =====================================================================
    # 2. Power Query: one staging query, two loaded tables
    # =====================================================================
    foreach ($q in @(@("QSR_Checked","qsr_checked.pq"), @("Clean_QSR","clean_qsr.pq"), @("Price_Exceptions","price_exceptions.pq"))) {
        $m = [System.IO.File]::ReadAllText((Join-Path $pqDir $q[1]), [System.Text.Encoding]::UTF8)
        $wb.Queries.Add($q[0], $m) | Out-Null
    }
    function Add-QueryTable($ws, $cell, $query, $tableName) {
        $conn = "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=`$Workbook`$;Location=$query;Extended Properties="""""
        $lo = $ws.ListObjects.Add(0, $conn, $true, 1, $ws.Range($cell))
        $lo.QueryTable.CommandType = 2; $lo.QueryTable.CommandText = @("SELECT * FROM [$query]")
        $lo.QueryTable.BackgroundQuery = $false; $lo.QueryTable.AdjustColumnWidth = $false
        $lo.QueryTable.Refresh($false) | Out-Null
        $lo.Name = $tableName; $lo.TableStyle = "TableStyleLight1"
        return $lo
    }
    $tblClean = Add-QueryTable $wsClean "A1" "Clean_QSR" "tbl_CleanQSR"
    $cr = $tblClean.ListRows.Count + 1
    $wsClean.Range("B2:B$cr").NumberFormat = "yyyy-mm-dd"; $wsClean.Range("J2:J$cr").NumberFormat = '$#,##0.00'
    $wsClean.Range("K2:K$cr").NumberFormat = "#,##0";      $wsClean.Range("L2:L$cr").NumberFormat = '$#,##0.00'
    Add-FormulaFormat $wsClean.Range("M2:M$cr") '=$M2<>"As received"' (Get-Bgr '#FEF3C7') (Get-Bgr '#92400E')
    $wsClean.Columns.AutoFit() | Out-Null

    $wb.Names.Add("QSR_PER", "=LAMBDA(total,count,IF(count=0,0,total/count))") | Out-Null
    $wb.Names.Add("QSR_CHANGE", "=LAMBDA(before,after,IF(before=0,0,after/before-1))") | Out-Null
    # Trading days in a month: first to last sale date across all stores, so November counts 24 days and not 30
    $wb.Names.Add("QSR_DAYS", '=LAMBDA(dates,months,which,MAXIFS(dates,months,which)-MINIFS(dates,months,which)+1)') | Out-Null

    # =====================================================================
    # 3. Analysis_Pivots
    # =====================================================================
    $wsPivot.Activate(); $xl.ActiveWindow.DisplayGridlines = $false
    $wsPivot.Range("B2").Value2 = "PivotTables behind the dashboard"; $wsPivot.Range("B2").Font.Size = 14; $wsPivot.Range("B2").Font.Bold = $true
    $wsPivot.Range("B3").Value2 = "The slicers on Executive_Summary filter every PivotTable here except pt_AuditTotal, which always shows the full total."
    $wsPivot.Range("B3").Font.Color = $MUTED
    $pc = $wb.PivotCaches().Create(1, "tbl_CleanQSR")

    function Add-Pivot($cell, $name, $rowField, $measures) {
        $pt = $pc.CreatePivotTable($wsPivot.Range($cell), $name)
        $pt.HasAutoFormat = $false
        if ($rowField) { $pt.PivotFields($rowField).Orientation = 1; $pt.CompactLayoutRowHeader = $rowField }
        foreach ($m in $measures) {
            switch ($m) {
                "Orders"        { $f = $pt.AddDataField($pt.PivotFields("Order ID"), "Orders", -4112);        $f.NumberFormat = "#,##0" }
                "Units"         { $f = $pt.AddDataField($pt.PivotFields("Quantity"), "Units", -4157);         $f.NumberFormat = "#,##0" }
                "Total Revenue" { $f = $pt.AddDataField($pt.PivotFields("Revenue"), "Total Revenue", -4157);  $f.NumberFormat = '$#,##0.00' }
                "Last Sale"     { $f = $pt.AddDataField($pt.PivotFields("Date"), "Last Sale", -4136);         $f.NumberFormat = "mmm d" }
            }
        }
        if ($rowField -and $rowField -ne "Order Month") { $pt.PivotFields($rowField).AutoSort(2, "Total Revenue") }
        $pt.TableStyle2 = "PivotStyleLight16"
        return $pt
    }
    $ptKpi      = Add-Pivot "B6"  "pt_Total"      $null            @("Total Revenue","Orders","Units")
    $ptStore    = Add-Pivot "B11" "pt_Stores"     "City"           @("Orders","Total Revenue","Last Sale")
    $ptCat      = Add-Pivot "B21" "pt_Categories" "Product"        @("Orders","Units","Total Revenue")
    $ptChan     = Add-Pivot "B31" "pt_Channels"   "Purchase Type"  @("Orders","Units","Total Revenue")
    $ptMonth    = Add-Pivot "B39" "pt_Months"     "Order Month"    @("Orders","Total Revenue")
    $ptPay      = Add-Pivot "B46" "pt_Payments"   "Payment Method" @("Orders","Units","Total Revenue")
    $ptChStore  = Add-Pivot "H11" "pt_ChartStores"     "City"          @("Total Revenue")
    $ptChCat    = Add-Pivot "H21" "pt_ChartCategories" "Product"       @("Total Revenue")
    $ptChChan   = Add-Pivot "H31" "pt_ChartChannels"   "Purchase Type" @("Total Revenue")
    $ptAudit    = Add-Pivot "H6"  "pt_AuditTotal" $null            @("Total Revenue","Orders")
    $labels = @{ "B5"="All sales in the selection"; "H5"="All sales, ignores slicers (used by Data_Checks)"; "B10"="Stores"; "B20"="Menu categories"; "B30"="Ordering channels"; "B38"="Months"; "B45"="Payment methods"; "H10"="Chart source: stores"; "H20"="Chart source: categories"; "H30"="Chart source: channels" }
    foreach ($k in $labels.Keys) { $wsPivot.Range($k).Value2 = $labels[$k]; $wsPivot.Range($k).Font.Bold = $true; $wsPivot.Range($k).Font.Color = $NAVY }
    $wsPivot.Columns.Item("A").ColumnWidth = 2
    foreach ($c in "B","C","D","E","H","I") { $wsPivot.Columns.Item($c).ColumnWidth = 19 }

    # =====================================================================
    # 4. Data_Checks: how the raw file becomes the dashboard numbers
    # =====================================================================
    $wsChk.Activate(); $xl.ActiveWindow.DisplayGridlines = $false
    $wsChk.Cells.Font.Name = "Segoe UI"; $wsChk.Cells.Font.Size = 10
    $w = @{ A=2; B=48; C=20; D=17; E=20; F=13; G=11; H=15; I=13; J=13; K=18; L=18; M=17 }
    foreach ($k in $w.Keys) { $wsChk.Columns.Item($k).ColumnWidth = $w[$k] }
    $wsChk.Range("B2").Value2 = "Data checks"; $wsChk.Range("B2").Font.Size = 18; $wsChk.Range("B2").Font.Bold = $true; $wsChk.Range("B2").Font.Color = $NAVY
    $wsChk.Range("B3").Value2 = "How the raw file becomes the dashboard numbers, and what each fix changed. The slicers do not affect this tab."; $wsChk.Range("B3").Font.Color = $MUTED

    # Load the caught rows first, because the formulas above them refer to this table
    $tblEx = Add-QueryTable $wsChk "B33" "Price_Exceptions" "tbl_PriceExceptions"

    function Set-Header($rng, $values) {
        for ($i = 0; $i -lt $values.Count; $i++) { $rng.Cells.Item(1, $i + 1).Value2 = $values[$i] }
        $rng.Interior.Color = $NAVY; $rng.Font.Color = $WHITE; $rng.Font.Bold = $true; $rng.VerticalAlignment = -4108; $rng.RowHeight = 22
        for ($i = 2; $i -le $values.Count; $i++) { $rng.Cells.Item(1, $i).HorizontalAlignment = -4152 }
    }
    Set-Header $wsChk.Range("B5:E5") @("1. From raw file to dashboard", "Rows", "Revenue", "Check")
    $steps = @(
        @("As received (Raw_Data)",               '=ROWS(tbl_RawData)', '=SUM(tbl_RawData[Revenue])', ''),
        @("Repeat rows removed",                  '=-COUNTIFS(tbl_PriceExceptions[Action],"Remove*")', '=SUMIFS(tbl_PriceExceptions[Revenue Impact],tbl_PriceExceptions[Action],"Remove*")', ''),
        @("Prices reset to the usual price",      '=0', '=SUMIFS(tbl_PriceExceptions[Revenue Impact],tbl_PriceExceptions[Action],"Reset*")', '=COUNTIFS(tbl_PriceExceptions[Action],"Reset*")&" rows changed"'),
        @("Expected total",                       '=SUM(C6:C8)', '=SUM(D6:D8)', ''),
        @("Power_Query_Clean total",              '=ROWS(tbl_CleanQSR)', '=SUM(tbl_CleanQSR[Revenue])', '=IF(AND(C10=C9,ROUND(D10-D9,2)=0),"Matches","CHECK")'),
        @("PivotTable total",                     '=GETPIVOTDATA("Orders",Analysis_Pivots!$H$6)', '=GETPIVOTDATA("Total Revenue",Analysis_Pivots!$H$6)', '=IF(AND(C11=C9,ROUND(D11-D9,2)=0),"Matches","CHECK")'),
        @("Order IDs that still appear twice",    '=ROWS(tbl_CleanQSR)-ROWS(UNIQUE(tbl_CleanQSR[Order ID]))', '', '=IF(C12=0,"None","CHECK")')
    )
    for ($i = 0; $i -lt $steps.Count; $i++) {
        $r = 6 + $i; $wsChk.Range("B$r").Value2 = $steps[$i][0]
        foreach ($p in @(@("C",1),@("D",2),@("E",3))) { if ($steps[$i][$p[1]]) { $wsChk.Range("$($p[0])$r").Formula2 = $steps[$i][$p[1]] } }
    }
    $wsChk.Range("C6:C12").NumberFormat = '#,##0;-#,##0;0'; $wsChk.Range("D6:D12").NumberFormat = '$#,##0.00;-$#,##0.00;$0.00'
    $wsChk.Range("E6:E12").HorizontalAlignment = -4152
    $wsChk.Range("B9:E9").Font.Bold = $true; $wsChk.Range("B9:E9").Interior.Color = $SOFT
    $wsChk.Range("B13").Value2 = "Result"; $wsChk.Range("E13").Formula2 = '=IF(COUNTIF(E10:E12,"CHECK")=0,"All checks pass","Needs a look")'
    $wsChk.Range("B13:E13").Font.Bold = $true; $wsChk.Range("E13").HorizontalAlignment = -4152
    Add-FormulaFormat $wsChk.Range("E13:E13") '=$E$13="All checks pass"' $OKBG $OKFG
    Add-FormulaFormat $wsChk.Range("E10:E13") '=OR($E10="CHECK",$E10="Needs a look")' $BADBG $BADFG

    Set-Header $wsChk.Range("B15:E15") @("2. What the fixes changed", "As received", "Corrected", "Difference")
    $rawM = 'TEXT(tbl_RawData[Date],"yyyy-mm")'
    $cmp = @(
        @("Total revenue", '=D6', '=D10', '=D16-C16', '$#,##0'),
        @("Orders", '=C6', '=C10', '=D17-C17', '#,##0;-#,##0;0'),
        @("December vs November, total revenue", "=LET(ym,$rawM,rev,tbl_RawData[Revenue],QSR_CHANGE(SUM(rev*(ym=""2022-11"")),SUM(rev*(ym=""2022-12""))))", '=QSR_CHANGE(SUMIFS(tbl_CleanQSR[Revenue],tbl_CleanQSR[Order Month],"2022-11"),SUMIFS(tbl_CleanQSR[Revenue],tbl_CleanQSR[Order Month],"2022-12"))', '=D18-C18', 'pct'),
        @("December vs November, revenue per day", "=LET(ym,$rawM,rev,tbl_RawData[Revenue],QSR_CHANGE(SUM(rev*(ym=""2022-11""))/QSR_DAYS(tbl_CleanQSR[Date],tbl_CleanQSR[Order Month],""2022-11""),SUM(rev*(ym=""2022-12""))/QSR_DAYS(tbl_CleanQSR[Date],tbl_CleanQSR[Order Month],""2022-12"")))", '=QSR_CHANGE(SUMIFS(tbl_CleanQSR[Revenue],tbl_CleanQSR[Order Month],"2022-11")/QSR_DAYS(tbl_CleanQSR[Date],tbl_CleanQSR[Order Month],"2022-11"),SUMIFS(tbl_CleanQSR[Revenue],tbl_CleanQSR[Order Month],"2022-12")/QSR_DAYS(tbl_CleanQSR[Date],tbl_CleanQSR[Order Month],"2022-12"))', '=D19-C19', 'pct'),
        @("Lisbon share of revenue", '=SUMIFS(tbl_RawData[Revenue],tbl_RawData[City],"Lisbon")/D6', '=SUMIFS(tbl_CleanQSR[Revenue],tbl_CleanQSR[City],"Lisbon")/D10', '=D20-C20', 'share'),
        @("Lisbon lead over London", '=SUMIFS(tbl_RawData[Revenue],tbl_RawData[City],"Lisbon")-SUMIFS(tbl_RawData[Revenue],tbl_RawData[City],"London")', '=SUMIFS(tbl_CleanQSR[Revenue],tbl_CleanQSR[City],"Lisbon")-SUMIFS(tbl_CleanQSR[Revenue],tbl_CleanQSR[City],"London")', '=D21-C21', '$#,##0')
    )
    for ($i = 0; $i -lt $cmp.Count; $i++) {
        $r = 16 + $i; $wsChk.Range("B$r").Value2 = $cmp[$i][0]
        $wsChk.Range("C$r").Formula2 = $cmp[$i][1]; $wsChk.Range("D$r").Formula2 = $cmp[$i][2]
        switch ($cmp[$i][4]) {
            'pct'   { $wsChk.Range("C${r}:D$r").NumberFormat = '+0.0%;-0.0%;0.0%'; $wsChk.Range("E$r").Formula2 = "=TEXT((D$r-C$r)*100,""+0.0;-0.0"")&"" pts""" }
            'share' { $wsChk.Range("C${r}:D$r").NumberFormat = '0.0%';             $wsChk.Range("E$r").Formula2 = "=TEXT((D$r-C$r)*100,""+0.0;-0.0"")&"" pts""" }
            default { $wsChk.Range("C${r}:D$r").NumberFormat = $cmp[$i][4]; $wsChk.Range("E$r").Formula2 = $cmp[$i][3]; $wsChk.Range("E$r").NumberFormat = $(if ($cmp[$i][4] -like '$*') { '$#,##0;-$#,##0;$0' } else { '#,##0;-#,##0;0' }) }
        }
    }
    $wsChk.Range("E16:E21").HorizontalAlignment = -4152

    $wsChk.Range("B23").Value2 = "3. Judgement calls and limits"
    $notes = @(
        '="The three repeat rows are not in the source file, so they were removed. Orders "&TEXTJOIN(" and ",TRUE,FILTER(tbl_PriceExceptions[Order ID],LEFT(tbl_PriceExceptions[Action],5)="Reset"))&" are in the source at odd prices, so resetting them is a judgement call."',
        '="If those two prices were real, revenue would be "&TEXT(D10-D8,"$#,##0")&" and Lisbon would lead London by "&TEXT(D21-D8,"$#,##0")&"."',
        '="Stores stop reporting on different dates: "&LET(city,SORT(UNIQUE(tbl_CleanQSR[City])),TEXTJOIN(", ",TRUE,city&" "&TEXT(MAXIFS(tbl_CleanQSR[Date],tbl_CleanQSR[City],city),"mmm d")))&". Confirm whether data is missing before ranking stores."',
        '="Orders average "&TEXT(SUM(tbl_CleanQSR[Quantity])/ROWS(tbl_CleanQSR),"#,##0")&" units, so each row is more likely a batch of sales than one customer''s order."',
        'The source has no cost data, so this workbook does not report margin. The Cost column in Raw_Data is not used.',
        'Quantities in the raw file are the source''s decimal quantities rounded up to whole units.',
        'Source: "Restaurant Sales Data", Kaggle (rohitgrewal), Open Database License. kaggle.com/datasets/rohitgrewal/restaurant-sales-data'
    )
    for ($i = 0; $i -lt $notes.Count; $i++) {
        $rng = $wsChk.Range("B$(24+$i):I$(24+$i)"); $rng.Merge(); $rng.WrapText = $true; $rng.VerticalAlignment = -4160; $rng.RowHeight = 17
        $wsChk.Range("B$(24+$i)").Formula2 = $notes[$i]
    }
    $wsChk.Range("B32").Value2 = "4. Rows the price check caught"
    foreach ($c in "B23","B32") { $wsChk.Range($c).Font.Bold = $true; $wsChk.Range($c).Font.Color = $NAVY; $wsChk.Range($c).Font.Size = 11 }
    $wsChk.Range("B5:E13").Borders.LineStyle = 1; $wsChk.Range("B5:E13").Borders.Color = $LINE
    $wsChk.Range("B15:E21").Borders.LineStyle = 1; $wsChk.Range("B15:E21").Borders.Color = $LINE

    $er = 33 + $tblEx.ListRows.Count
    $wsChk.Range("B34:B$er").HorizontalAlignment = -4131
    $wsChk.Range("F34:F$er").NumberFormat = "mmm d"; $wsChk.Range("G34:G$er").NumberFormat = "#,##0"
    $wsChk.Range("H34:I$er").NumberFormat = '$#,##0.00'; $wsChk.Range("J34:J$er").NumberFormat = '0.0"x"'; $wsChk.Range("K34:M$er").NumberFormat = '$#,##0.00;-$#,##0.00;$0.00'
    $wsChk.Range("F33:M33").HorizontalAlignment = -4152
    $wsChk.Range("B33:M33").Interior.Color = $HEAD
    $xl.CalculateFullRebuild()

    # =====================================================================
    # 5. Executive_Summary
    # =====================================================================
    $ws = $wsExec
    $ws.Activate(); $xl.ActiveWindow.DisplayGridlines = $false
    $ws.Cells.Font.Name = "Segoe UI"; $ws.Cells.Font.Size = 10
    $w = [ordered]@{ A=2; B=17; C=16; D=10; E=15; F=12; G=13; H=3; I=21; J=11; K=12; L=15; M=12; N=3; O=11; P=11 }
    foreach ($k in $w.Keys) { $ws.Columns.Item($k).ColumnWidth = $w[$k] }
    $heights = @{ 1=8; 2=32; 3=20; 4=8; 5=20; 6=32; 7=8; 8=26; 9=10; 10=22; 11=20; 17=20; 18=12; 19=22; 20=20; 23=20; 24=18 }
    foreach ($k in $heights.Keys) { $ws.Rows.Item($k).RowHeight = $heights[$k] }
    foreach ($k in 12,13,14,15,16,21,22) { $ws.Rows.Item($k).RowHeight = 20 }

    $ws.Range("B2:P3").Interior.Color = $NAVY
    $ws.Range("B2").Value2 = "QSR sales dashboard"; $ws.Range("B2").Font.Size = 18; $ws.Range("B2").Font.Bold = $true; $ws.Range("B2").Font.Color = $WHITE
    $ws.Range("B3").Formula2 = '=TEXT(MIN(tbl_CleanQSR[Date]),"mmm d")&" to "&TEXT(MAX(tbl_CleanQSR[Date]),"mmm d, yyyy")&"   |   "&ROWS(UNIQUE(tbl_CleanQSR[City]))&" stores   |   "&ROWS(tbl_PriceExceptions)&" bad price rows fixed (see Data_Checks)   |   "&Data_Checks!E13'
    $ws.Range("B3").Font.Color = $PALE; $ws.Range("B2:B3").IndentLevel = 1; $ws.Range("B2:P3").VerticalAlignment = -4108

    function Add-Card($cols, $title, $formula, $fmt) {
        $a, $b = $cols.Split(":")
        $l = $ws.Range("${a}5:${b}5"); $v = $ws.Range("${a}6:${b}6"); $l.Merge(); $v.Merge()
        $ws.Range("${a}5").Value2 = $title; $ws.Range("${a}6").Formula2 = $formula; $v.NumberFormat = $fmt
        $l.Font.Color = $MUTED; $l.HorizontalAlignment = -4108; $l.VerticalAlignment = -4107
        $v.Font.Size = 18; $v.Font.Bold = $true; $v.Font.Color = $INK; $v.HorizontalAlignment = -4108; $v.VerticalAlignment = -4108
        $ws.Range("${a}5:${b}6").Interior.Color = $SOFT; foreach ($e in 7,8,9,10) { $x = $ws.Range("${a}5:${b}6").Borders.Item($e); $x.LineStyle = 1; $x.Color = $LINE }
    }
    $tot = 'Analysis_Pivots!$B$6'
    Add-Card "B:C" "Revenue"           "=IFERROR(GETPIVOTDATA(""Total Revenue"",$tot),0)" '$#,##0'
    Add-Card "D:E" "Orders"            "=IFERROR(GETPIVOTDATA(""Orders"",$tot),0)" '#,##0'
    Add-Card "F:G" "Units"             "=IFERROR(GETPIVOTDATA(""Units"",$tot),0)" '#,##0'
    Add-Card "I:J" "Revenue per order" "=QSR_PER(B6,D6)" '$#,##0'
    Add-Card "K:M" "Revenue per day"   "=QSR_PER(B6,SUM(C21:C22))" '$#,##0'

    $ws.Range("B8:M8").Merge(); $ws.Range("B8").Formula2 = '=IF(B6=0,"No sales match this selection.",LET(cat,XLOOKUP(MAX(L12:L16),L12:L16,I12:I16),store,XLOOKUP(MAX(E12:E16),E12:E16,B12:B16),IF(COUNTIF(D21:D22,">0")<2,"One month selected. ","December revenue per day "&IF(G23>=0,"rose ","fell ")&TEXT(ABS(G23),"0.0%")&" from November. ")&cat&IF(RIGHT(cat,1)="s"," bring"," brings")&" in "&TEXT(MAX(M12:M16),"0%")&" of revenue. "&IF(COUNTIF(E12:E16,">0")<2,store&" is the only store selected.",store&" ("&TEXT(LARGE(F12:F16,1),"0%")&") and "&XLOOKUP(LARGE(E12:E16,2),E12:E16,B12:B16)&" ("&TEXT(LARGE(F12:F16,2),"0%")&") are the largest stores.")))'
    $ws.Range("B8").Font.Size = 11; $ws.Range("B8").Font.Bold = $true; $ws.Range("B8").Font.Color = $NAVY; $ws.Range("B8").VerticalAlignment = -4108

    function Add-Table($top, $left, $right, $title, $heads, $bodyRows) {
        $t = $ws.Range("$left${top}:$right$top"); $t.Font.Bold = $true; $t.Font.Size = 11; $t.Font.Color = $NAVY; $ws.Range("$left$top").Value2 = $title; $t.VerticalAlignment = -4107
        $h = $ws.Range("$left$($top+1):$right$($top+1)")
        for ($i = 0; $i -lt $heads.Count; $i++) { $h.Cells.Item(1, $i + 1).Value2 = $heads[$i] }
        $h.Interior.Color = $HEAD; $h.Font.Bold = $true
        $all = $ws.Range("$left$($top+1):$right$($top+1+$bodyRows)"); $all.VerticalAlignment = -4108
        $all.Borders.Item(12).LineStyle = 1; $all.Borders.Item(12).Color = $LINE; $all.Borders.Item(9).LineStyle = 1; $all.Borders.Item(9).Color = $LINE
    }
    # Row order is fixed by total revenue, so a slicer changes the numbers without moving the rows
    function Get-Ordered($field) { return "=LET(k,UNIQUE(tbl_CleanQSR[$field]),SORTBY(k,SUMIFS(tbl_CleanQSR[Revenue],tbl_CleanQSR[$field],k),-1))" }
    function Get-Piv($measure, $anchor, $field, $cell) { return "=IFERROR(GETPIVOTDATA(""$measure"",Analysis_Pivots!$anchor,""$field"",$cell),0)" }

    Add-Table 10 "B" "G" "Stores" @("Store","Manager","Orders","Revenue","Share","Last sale") 6
    $ws.Range("B12").Formula2 = Get-Ordered "City"
    $ws.Range("C12:C16").Formula2 = '=XLOOKUP(B12,tbl_CleanQSR[City],tbl_CleanQSR[Manager],"")'
    $ws.Range("D12:D16").Formula2 = Get-Piv "Orders" '$B$11' "City" "B12"
    $ws.Range("E12:E16").Formula2 = Get-Piv "Total Revenue" '$B$11' "City" "B12"
    $ws.Range("G12:G16").Formula2 = Get-Piv "Last Sale" '$B$11' "City" "B12"
    $ws.Range("B17").Value2 = "Total"; $ws.Range("D17").Formula2 = "=SUM(D12:D16)"; $ws.Range("E17").Formula2 = "=SUM(E12:E16)"; $ws.Range("G17").Formula2 = "=MAX(G12:G16)"
    $ws.Range("F12:F17").Formula2 = '=QSR_PER(E12,$E$17)'

    Add-Table 10 "I" "M" "Menu categories" @("Category","Orders","Units","Revenue","Share") 6
    $ws.Range("I12").Formula2 = Get-Ordered "Product"
    $ws.Range("J12:J16").Formula2 = Get-Piv "Orders" '$B$21' "Product" "I12"
    $ws.Range("K12:K16").Formula2 = Get-Piv "Units" '$B$21' "Product" "I12"
    $ws.Range("L12:L16").Formula2 = Get-Piv "Total Revenue" '$B$21' "Product" "I12"
    $ws.Range("I17").Value2 = "Total"; foreach ($c in "J","K","L") { $ws.Range("${c}17").Formula2 = "=SUM(${c}12:${c}16)" }
    $ws.Range("M12:M17").Formula2 = '=QSR_PER(L12,$L$17)'

    Add-Table 19 "B" "G" "November vs December" @("Month","Trading days","Orders","Revenue","Per order","Per day") 3
    $ws.Range("B21").Formula2 = '=DATEVALUE(SORT(UNIQUE(tbl_CleanQSR[Order Month]))&"-01")'
    $ws.Range("D21:D22").Formula2 = Get-Piv "Orders" '$B$39' "Order Month" 'TEXT(B21,"yyyy-mm")'
    $ws.Range("E21:E22").Formula2 = Get-Piv "Total Revenue" '$B$39' "Order Month" 'TEXT(B21,"yyyy-mm")'
    $ws.Range("C21:C22").Formula2 = '=IF(D21=0,0,QSR_DAYS(tbl_CleanQSR[Date],tbl_CleanQSR[Order Month],TEXT(B21,"yyyy-mm")))'
    $ws.Range("F21:F22").Formula2 = "=QSR_PER(E21,D21)"; $ws.Range("G21:G22").Formula2 = "=QSR_PER(E21,C21)"
    $ws.Range("B23").Value2 = "Change"; foreach ($c in "D","E","F","G") { $ws.Range("${c}23").Formula2 = "=IF(COUNTIF(`$D`$21:`$D`$22,"">0"")<2,""-"",QSR_CHANGE(${c}21,${c}22))" }

    Add-Table 19 "I" "M" "Ordering channels" @("Channel","Orders","Units","Revenue","Share") 3
    $ws.Range("I21").Formula2 = Get-Ordered "Purchase Type"
    $ws.Range("J21:J23").Formula2 = Get-Piv "Orders" '$B$31' "Purchase Type" "I21"
    $ws.Range("K21:K23").Formula2 = Get-Piv "Units" '$B$31' "Purchase Type" "I21"
    $ws.Range("L21:L23").Formula2 = Get-Piv "Total Revenue" '$B$31' "Purchase Type" "I21"
    $ws.Range("M21:M23").Formula2 = '=QSR_PER(L21,SUM($L$21:$L$23))'

    $num = '#,##0;-#,##0;"-"'; $usd = '$#,##0;-$#,##0;"-"'; $pct = '0.0%;-0.0%;"-"'; $chg = '+0.0%;-0.0%;0.0%'
    foreach ($a in "D12:D17","J12:K17","C21:D22","J21:K23") { $ws.Range($a).NumberFormat = $num }
    foreach ($a in "E12:E17","L12:L17","E21:G22","L21:L23") { $ws.Range($a).NumberFormat = $usd }
    foreach ($a in "F12:F17","M12:M17","M21:M23") { $ws.Range($a).NumberFormat = $pct }
    $ws.Range("G12:G17").NumberFormat = 'mmm d;;"-"'; $ws.Range("B21:B22").NumberFormat = "mmm yyyy"; $ws.Range("D23:G23").NumberFormat = $chg
    foreach ($a in "D11:G17","J11:M17","C20:G23","J20:M23") { $ws.Range($a).HorizontalAlignment = -4152 }
    foreach ($a in "B21:B23") { $ws.Range($a).HorizontalAlignment = -4131 }
    foreach ($a in "B17:G17","I17:M17","B23:G23") { $ws.Range($a).Font.Bold = $true; $ws.Range($a).Interior.Color = $SOFT }

    # Charts. Three are PivotCharts; the per-day chart reads the month table, which also follows the slicers.
    $wb.RefreshAll() | Out-Null; $xl.CalculateFullRebuild()
    function Format-Chart($co, $title, $type) {
        $ch = $co.Chart; $ch.HasTitle = $true; $ch.ChartTitle.Text = $title
        $ch.ChartTitle.Font.Name = "Segoe UI"; $ch.ChartTitle.Font.Size = 11; $ch.ChartTitle.Font.Bold = $true; $ch.ChartTitle.Font.Color = $NAVY
        $ch.HasLegend = $false
        $ch.Axes(2).MinimumScale = 0; $ch.Axes(2).HasMajorGridlines = $false; $ch.HasAxis(2) = $false
        $ch.Axes(1).TickLabels.Font.Size = 10; $ch.Axes(1).TickLabels.Font.Color = $INK; $ch.Axes(1).MajorTickMark = -4142; $ch.Axes(1).Format.Line.ForeColor.RGB = $LINE
        if ($type -eq 57) { $ch.Axes(1).ReversePlotOrder = $true }
        $s = $ch.SeriesCollection(1); $s.Format.Fill.ForeColor.RGB = $BLUE; $s.HasDataLabels = $true
        $dl = $s.DataLabels(); $dl.NumberFormat = '$#,##0.0,"K"'; $dl.Font.Size = 10; $dl.Font.Color = $INK; $dl.Position = 2
        $ch.ChartGroups(1).GapWidth = $(if ($type -eq 57) { 55 } else { 90 })
        $ch.ChartArea.Format.Line.ForeColor.RGB = $LINE; $ch.ChartArea.RoundedCorners = $false
        if ($type -eq 57) { $ch.PlotArea.InsideWidth = $ch.ChartArea.Width - $ch.PlotArea.InsideLeft - 62 }   # room for the longest bar's label
    }
    $cTop = $ws.Range("B25").Top; $cH = 190; $gap = 10
    $lx = $ws.Range("B25").Left; $lw = $ws.Range("B25:G25").Width; $rx = $ws.Range("I25").Left; $rw = $ws.Range("I25:M25").Width
    function Add-PivotChart($x, $y, $wd, $pt, $title, $type, $name) {
        $co = $ws.ChartObjects().Add($x, $y, $wd, $cH); $co.Name = $name
        $co.Chart.SetSourceData($pt.TableRange1); $co.Chart.ChartType = $type; $co.Chart.ShowAllFieldButtons = $false
        Format-Chart $co $title $type
    }
    Add-PivotChart $lx $cTop $lw $ptChStore "Revenue by store" 57 "Chart_Stores"
    Add-PivotChart $rx $cTop $rw $ptChCat "Revenue by menu category" 57 "Chart_Categories"
    $co = $ws.ChartObjects().Add($lx, $cTop + $cH + $gap, $lw, $cH); $co.Name = "Chart_PerDay"; $co.Chart.ChartType = 51
    while ($co.Chart.SeriesCollection().Count -gt 0) { $co.Chart.SeriesCollection(1).Delete() | Out-Null }
    $s = $co.Chart.SeriesCollection().NewSeries(); $s.Values = $ws.Range("G21:G22"); $s.XValues = $ws.Range("B21:B22"); $s.Name = "Revenue per day"
    $co.Chart.Axes(1).CategoryType = 2
    Format-Chart $co "Revenue per trading day" 51
    Add-PivotChart $rx ($cTop + $cH + $gap) $rw $ptChChan "Revenue by ordering channel" 51 "Chart_Channels"

    # Slicers: every one filters every PivotTable except the audit total
    $sTop = $ws.Range("O5").Top; $sLeft = $ws.Range("O5").Left; $sW = $ws.Range("O5:P5").Width
    $specs = @( @("City","Store",5), @("Order Month","Month",2), @("Product","Menu category",5), @("Purchase Type","Channel",3), @("Payment Method","Payment",3) )
    foreach ($sp in $specs) {
        $h = 36 + 23 * $sp[2]
        $sc = $wb.SlicerCaches.Add2($ptKpi, $sp[0])
        foreach ($pt in $ptStore,$ptCat,$ptChan,$ptMonth,$ptPay,$ptChStore,$ptChCat,$ptChChan) { $sc.PivotTables.AddPivotTable($pt) | Out-Null }
        $sl = $sc.Slicers.Add($ws, $missing, $sp[0], $sp[1], $sTop, $sLeft, $sW, $h); $sl.Style = "SlicerStyleLight1"; $sl.RowHeight = 18
        $sTop += $h + 10
    }

    $ps = $ws.PageSetup
    $ps.PrintArea = "A1:Q$($ws.ChartObjects('Chart_PerDay').BottomRightCell.Row + 1)"
    $ps.Orientation = 2; $ps.Zoom = $false; $ps.FitToPagesWide = 1; $ps.FitToPagesTall = 1; $ps.CenterHorizontally = $true
    foreach ($m in "LeftMargin","RightMargin","TopMargin","BottomMargin") { $ps.$m = 18 }

    $wsRaw.Activate(); $wsRaw.Range("A2").Select() | Out-Null; $xl.ActiveWindow.FreezePanes = $true
    $wsClean.Activate(); $wsClean.Range("A2").Select() | Out-Null; $xl.ActiveWindow.FreezePanes = $true
    foreach ($s in $wsPivot, $wsChk, $ws) { $s.Activate(); $s.Range("A1").Select() | Out-Null; $xl.ActiveWindow.ScrollRow = 1 }

    $wb.RefreshAll() | Out-Null; $xl.CalculateUntilAsyncQueriesDone(); $xl.CalculateFullRebuild()

    # =====================================================================
    # 6. Test before saving: totals tie, and a slicer moves the cards and tables
    # =====================================================================
    if ($wsChk.Range("E13").Text -ne "All checks pass") { throw "Data_Checks result: $($wsChk.Range('E13').Text)" }
    if ([math]::Round($ws.Range("B6").Value2 - $wsChk.Range("D10").Value2, 2) -ne 0) { throw "Dashboard revenue does not match the clean table" }
    $before = $ws.Range("B6").Value2
    $sc = $wb.SlicerCaches | Where-Object { $_.SourceName -eq "City" }
    foreach ($it in $sc.SlicerItems) { if ($it.Name -ne "London") { $it.Selected = $false } }
    $xl.Calculate()
    $london = [math]::Round(($rows | Where-Object { $_.City -eq "London" } | ForEach-Object { [double]$_.Price * [int]$_.Quantity } | Measure-Object -Sum).Sum, 2)
    $got = @($ws.Range("B6").Value2, $ws.Range("E17").Value2, $ws.Range("L17").Value2, ($ws.Range("E21").Value2 + $ws.Range("E22").Value2)) | ForEach-Object { [math]::Round($_, 2) }
    Write-Output "Slicer test (London only): card, stores, categories, months = $($got -join ' / ') | expected $london"
    if (@($got | Where-Object { $_ -ne $london }).Count) { throw "Slicer test failed" }
    if ($wsChk.Range("E13").Text -ne "All checks pass") { throw "Data_Checks moved with the slicer" }
    $sc.ClearManualFilter(); $xl.Calculate()
    if ($ws.Range("B6").Value2 -ne $before) { throw "Dashboard did not return to the full total" }

    Write-Output ("Revenue: {0} | Orders: {1} | Per day: {2} | {3}" -f $ws.Range("B6").Text, $ws.Range("D6").Text, $ws.Range("K6").Text, $wsChk.Range("E13").Text)
    Write-Output ("Headline: " + $ws.Range("B8").Text)

    $ws.Activate()
    $wb.SaveAs($tmpXlsx, 51)
    $ws.ExportAsFixedFormat(0, $pdfPath)
}
finally {
    if ($wb) { $wb.Close($false) | Out-Null; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null }
    if ($xl) { $xl.Quit() | Out-Null; [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

Move-Item -LiteralPath $tmpXlsx -Destination $outXlsx -Force
Write-Output "Saved: $outXlsx"
