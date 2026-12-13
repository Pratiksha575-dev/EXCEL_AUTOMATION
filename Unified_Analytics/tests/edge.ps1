# Edge-case suite: awkward files, every workflow step, forms and toggles.
# Runs in its own hidden Excel instance and never saves the application workbook.
param(
    [string]$Book = (Join-Path $PSScriptRoot "..\..\Unified_Analytics.xlsm"),
    [string]$Work = (Join-Path $env:TEMP "ua_edge"),
    [int]$TimeoutSec = 900
)
$Book = [System.IO.Path]::GetFullPath($Book)
if (Test-Path $Work) { Remove-Item $Work -Recurse -Force }
New-Item -ItemType Directory -Force $Work | Out-Null

$script:pass = 0; $script:fail = 0
function Check($name, $ok, $detail = "") {
    if ($ok) { $script:pass++; Write-Host "PASS  $name" }
    else { $script:fail++; Write-Host "FAIL  $name  $detail" }
}
function Put($name, $text, $enc = (New-Object System.Text.UTF8Encoding($false))) {
    $p = Join-Path $Work $name
    [System.IO.File]::WriteAllText($p, $text, $enc)
    return $p
}

# ---------------------------------------------------------------- data files --
$quoted = Put "quoted.csv" (@(
    'id,name,note,amount,code,formula',
    '1,"Smith, John","line one',
    'line two","1,200.50",00501,=1+1',
    ('2,Zo' + [char]0x00EB + ' ' + [char]0x092A + [char]0x094D + [char]0x0930 + ',5" pipe,10,00502,@SUM(A1)'),
    '3,"Say ""hi""",plain,20,00503,-abc',
    '4,Bob,x,30,00504,+x',
    '5,Cy,y,40,00505,ok') -join "`r`n")
$semi = Put "semi.csv" "id;price;label`r`n1;12,5;a`r`n2;7,25;b`r`n3;100,0;c`r`n"
$tab = Put "tab.tsv" "id`tqty`tcity`r`n1`t5`tPune`r`n2`t7`tThane`r`n"
$pipe = Put "pipe.txt" "id|qty|city`r`n1|5|Pune`r`n2|7|Thane`r`n"
$empty = Put "empty.csv" ""
$headeronly = Put "header_only.csv" "a,b,c`r`n"
$odd = Put "odd.csv" "x,x,blank,=head,001`r`n1,2,,a,b`r`n3,4,,c,d`r`n5,6,,a,b`r`n"
$onerow = Put "one_row.csv" "a,b,when`r`n1,hello,2024-01-05`r`n"
$mdy = Put "mdy.csv" "when,v`r`n01/13/2024,1`r`n02/01/2024,2`r`n03/04/2024,3`r`n"
$dmy = Put "dmy.csv" "when,v`r`n13/01/2024,1`r`n01/02/2024,2`r`n04/03/2024,3`r`n"
$cp = Put "ansi.csv" ("name,v`r`nJos" + [char]0x00E9 + ",1`r`nAndr" + [char]0x00E9 + ",2`r`n") ([System.Text.Encoding]::GetEncoding(1252))
$u16 = Put "utf16.csv" ("name,v`r`nZo" + [char]0x00EB + ",1`r`nAl,2`r`n") ([System.Text.Encoding]::Unicode)

$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine("order_id,when,region,value,account")
$d0 = Get-Date -Year 2024 -Month 1 -Day 1
foreach ($i in 1..100) {
    $region = @("North", "South", "East")[$i % 3]
    $val = if ($i % 10 -eq 0) { "" } else { "$i" }
    [void]$sb.AppendLine("$i,$($d0.AddDays($i - 1).ToString('yyyy-MM-dd')),$region,$val,9000000000000000$($i.ToString('000'))")
}
$dates = Put "dates.csv" $sb.ToString()

$cmpA = Put "cmp_a.csv" "emp_id,name,salary,joined,zip`r`n1,Ann,100,2024-01-01,00001`r`n2,Ben,200,2024-02-01,00002`r`n3,Cat,300,2024-03-01,00003`r`n4,Dev,400,2024-04-01,00004`r`n"
$cmpB = Put "cmp_b.csv" "emp_id;name;salary;joined;zip`r`n4;Dev;400;2024-04-01;00004`r`n1;Ann;100;2024-01-01;00001`r`n2;Ben;250;2024-02-01;00002`r`n5;Eve;500;2024-05-01;00005`r`n"
$dirty = Put "dirty.csv" "id,city,score,temp`r`n1, Pune ,10,20`r`n2,Thane,,21`r`n3,Pune,12,22`r`n3,Pune,12,22`r`n4,?,13,abc`r`n5,Nagpur,11,23`r`n,,,`r`n6,Pune,14,24`r`n"

# ------------------------------------------------------------------ Excel -----
Add-Type -Name Win -Namespace UA -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);'
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][UA.Win]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
Write-Host "test Excel pid $xlPid"
$watch = Start-Job -ScriptBlock {
    param($sec, $id)
    Add-Type @"
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
public static class WinList {
 delegate bool P(IntPtr h, IntPtr l);
 [DllImport("user32.dll")] static extern bool EnumWindows(P p, IntPtr l);
 [DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr h, P p, IntPtr l);
 [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
 [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
 [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
 [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
 public static string Dialog(uint target){ var r=new List<string>();
  EnumWindows((h,l)=>{ uint pid; GetWindowThreadProcessId(h,out pid); var c=new StringBuilder(100); GetClassName(h,c,100);
   if(pid==target && IsWindowVisible(h) && c.ToString()=="#32770"){ var t=new StringBuilder(300); GetWindowText(h,t,300); r.Add(t.ToString());
    EnumChildWindows(h,(k,m)=>{ var s=new StringBuilder(600); GetWindowText(k,s,600); if(s.Length>0) r.Add(s.ToString()); return true;},IntPtr.Zero);} return true;},IntPtr.Zero);
  return string.Join(" | ", r.ToArray()); }
}
"@
    $end = (Get-Date).AddSeconds($sec); $seen = 0
    while ((Get-Date) -lt $end) {
        Start-Sleep 3
        if (-not (Get-Process -Id $id -ErrorAction SilentlyContinue)) { return }
        $d = [WinList]::Dialog($id)
        if ($d) { $seen++ } else { $seen = 0 }
        if ($seen -ge 2) { "ERROR WINDOW: $d"; break }
    }
    if ($seen -lt 2) { "TIMEOUT after $sec s" }
    Stop-Process -Id $id -Force -ErrorAction SilentlyContinue
} -ArgumentList $TimeoutSec, $xlPid

$xl.Visible = $false
$xl.DisplayAlerts = $false
$xl.AutomationSecurity = 1
try {
    $wb = $xl.Workbooks.Open($Book)
    $xl.Run("modMain.CmdSilent", $true)

    # helper macros that click the form buttons (module is never saved)
    $m = $wb.VBProject.VBComponents.Add(1); $m.Name = "modTestTmp"
    $m.CodeModule.AddFromString(@'
Public Function T_Search(ByVal col As Long, ByVal op As String, ByVal a As String, ByVal b As String) As String
    Load frmSearch
    frmSearch.cbCol1.ListIndex = col
    frmSearch.cbOp1.Value = op
    frmSearch.txtA1.Text = a
    frmSearch.txtB1.Text = b
    frmSearch.btnSearch.Value = True
    T_Search = frmSearch.lblResult.Caption
    frmSearch.btnClear.Value = True
    T_Search = T_Search & "|cleared=" & frmSearch.txtA1.Text
    frmSearch.btnClose.Value = True
End Function
Public Function T_Err() As String
    T_Err = gLastError
    gLastError = ""
End Function
Public Function T_Actions() As String
    Dim ws As Worksheet, s As Shape, d As String
    For Each ws In ThisWorkbook.Worksheets
        For Each s In ws.Shapes
            If s.Type = 1 Then
                If Len(s.OnAction) > 0 Then
                    If InStr(d, "[" & Mid$(s.OnAction, InStrRev(s.OnAction, "!") + 1) & "]") = 0 Then d = d & "[" & Mid$(s.OnAction, InStrRev(s.OnAction, "!") + 1) & "]"
                End If
            End If
        Next s
    Next ws
    T_Actions = d
End Function
Public Function T_Progress() As String
    T_Progress = IIf(Busy(), "BUSY ", "idle ") & gProgressText
End Function
'@)

    function Cfg($k) { return [string]$xl.Run("modCore.CfgGet", $k) }
    function Cell($sheet, $r, $c) { return $wb.Worksheets.Item($sheet).Cells.Item($r, $c).Value2 }
    function HasSheet($n) { foreach ($s in $wb.Worksheets) { if ($s.Name -eq $n) { return $true } }; return $false }
    function LastRow($sheet) { $w = $wb.Worksheets.Item($sheet); return $w.Cells.Item($w.Rows.Count, 1).End(-4162).Row }
    function Err() { return [string]$xl.Run("modTestTmp.T_Err") }
    function Load($path) { [void](Err); [void]$xl.Run("modMain.CmdImport", $path); [void]$xl.Run("modMain.CmdLoadData") }
    function RunAll($path) { [void](Err); [void]$xl.Run("modMain.CmdRunAll", $path); return Err }

    # --- quoting, unicode, leading zeros, formula-like text
    Load $quoted
    Check "quoted: 5 rows loaded" ((Cfg "DataLoadedRows") -eq "5") (Cfg "DataLoadedRows")
    Check "quoted: comma inside quotes" ((Cell "Data" 2 2) -eq "Smith, John") (Cell "Data" 2 2)
    Check "quoted: line break inside quotes" ((Cell "Data" 2 3) -eq "line one`nline two") (Cell "Data" 2 3)
    Check "quoted: grouped thousands is a number" ((Cell "Data" 2 4) -eq 1200.5) (Cell "Data" 2 4)
    Check "quoted: leading zero code kept" ((Cell "Data" 2 5) -eq "00501") (Cell "Data" 2 5)
    Check "quoted: =1+1 stays text" ((Cell "Data" 2 6) -eq "=1+1" -and -not $wb.Worksheets.Item("Data").Cells.Item(2, 6).HasFormula) (Cell "Data" 2 6)
    Check "quoted: stray quote does not swallow rows" ((Cell "Data" 3 3) -eq '5" pipe') (Cell "Data" 3 3)
    Check "quoted: doubled quotes" ((Cell "Data" 4 2) -eq 'Say "hi"') (Cell "Data" 4 2)
    Check "quoted: preview has no formulas" (-not $wb.Worksheets.Item("Preview").Cells.Item(2, 6).HasFormula)
    $e = RunAll $quoted
    Check "quoted: run all" ($e -eq "" -and (HasSheet "Report")) $e

    # --- delimiters
    Load $semi
    Check "semicolon: 3 columns" ((Cfg "NCols") -eq "3") (Cfg "NCols")
    Check "semicolon: 12,5 not turned into 125" ((Cell "Data" 2 2) -eq "12,5") (Cell "Data" 2 2)
    Load $tab
    Check "tab file" ((Cfg "NCols") -eq "3" -and (Cell "Data" 2 3) -eq "Pune")
    Load $pipe
    Check "pipe file" ((Cfg "NCols") -eq "3" -and (Cell "Data" 3 3) -eq "Thane")

    # --- empty / header only
    $e = RunAll $empty
    Check "empty file: stops with a message" ($e -like "*empty*") $e
    $e = RunAll $headeronly
    Check "header only: stops with a message" ($e -like "*no data rows*") $e
    Check "header only: no dashboard built" (-not (HasSheet "Dashboard"))

    # --- duplicate / odd headers, empty column
    $e = RunAll $odd
    Check "odd headers: run all" ($e -eq "") $e
    Check "odd headers: duplicate renamed" ((Cell "Schema" 3 2) -eq "x_2") (Cell "Schema" 3 2)
    Check "odd headers: '=head' stays text" ((Cell "Data" 1 4) -eq "=head") (Cell "Data" 1 4)
    Check "odd headers: '001' stays text" ((Cell "Data" 1 5) -eq "001") (Cell "Data" 1 5)

    # --- one data row
    $e = RunAll $onerow
    Check "one row: run all" ($e -eq "" -and (HasSheet "Dashboard")) $e

    # --- date order and encodings
    Load $mdy
    Check "US dates detected" ((Cfg "FileDateOrder") -eq "MDY") (Cfg "FileDateOrder")
    Check "US dates: 02/01 is 1 Feb" ([DateTime]::FromOADate((Cell "Data" 3 1)).ToString("yyyy-MM-dd") -eq "2024-02-01")
    Load $dmy
    Check "day-first dates detected" ((Cfg "FileDateOrder") -eq "DMY") (Cfg "FileDateOrder")
    Check "day-first: 01/02 is 1 Feb" ([DateTime]::FromOADate((Cell "Data" 3 1)).ToString("yyyy-MM-dd") -eq "2024-02-01")
    Load $cp
    Check "ANSI file accents" ((Cell "Data" 2 1) -eq ("Jos" + [char]0x00E9)) (Cell "Data" 2 1)
    Load $u16
    Check "UTF-16 file" ((Cell "Data" 2 1) -eq ("Zo" + [char]0x00EB) -and (Cell "Data" 3 2) -eq 2) (Cell "Data" 2 1)

    # --- dates dataset: stale-state, search, export, pivot, theme
    $e = RunAll $dates
    Check "dates: run all" ($e -eq "") $e
    Check "dates: long account numbers kept exactly" ([string](Cell "Data" 2 5) -eq "9000000000000000001") (Cell "Data" 2 5)
    $hits = @(
        @("when", ">", "2024-03-31", "", 9), @("when", "between", "2024-01-01", "2024-01-10", 10),
        @("when", "equals", "2024-02-01", "", 1), @("when", "contains", "2024-03", "", 31),
        @("value", ">=", "95", "", 5), @("region", "equals", "north", "", 33), @("*", "equals", "South", "", 34))
    foreach ($h in $hits) {
        $xl.Run("modSearch.CmdSearchOne", $h[0], $h[1], $h[2], $h[3])
        Check "search $($h[0]) $($h[1]) $($h[2])" ((Cfg "SearchHits") -eq "$($h[4])") "got $(Cfg 'SearchHits') want $($h[4])"
    }
    [void](Err)
    $r = [string]$xl.Run("modTestTmp.T_Search", 4, "between", "10", "19")
    Check "search form: search, clear, close" ($r -like "9 matching*|cleared=") $r
    $csvOut = Join-Path $Work "export.csv"
    $xl.Run("modSearch.ExportSheetToFile", "Data", $csvOut)
    $lines = [System.IO.File]::ReadAllLines($csvOut)
    Check "export CSV: all rows" ($lines.Count -eq 101) $lines.Count
    Check "export CSV: readable values" ($lines[1] -eq "1,2024-01-01,South,1,9000000000000000001") $lines[1]
    $xOut = Join-Path $Work "export.xlsx"
    $xl.Run("modSearch.ExportSheetToFile", "Data", $xOut)
    Check "export XLSX" (Test-Path $xOut)
    $pdf = Join-Path $Work "report.pdf"
    $xl.Run("modMain.CmdReportPdf", $pdf)
    Check "report PDF written" ((Test-Path $pdf) -and (Get-Item $pdf).Length -gt 20000)
    [void](Err)
    $xl.Run("modMain.CmdDashboard")
    $e = Err
    $db = $wb.Worksheets.Item("Dashboard")
    $pv = $wb.Worksheets.Item("PivotTables")
    function Shown { $xl.Calculate(); return [string]$db.Shapes.Item("kpiv_1").TextFrame2.TextRange.Text }
    function Types($sheet) { return (($wb.Worksheets.Item($sheet).ChartObjects() | ForEach-Object { $_.Chart.ChartType }) -join " ") }
    $total = $pv.PivotTables().Item("pt_totals").DataBodyRange.Cells.Item(1, 1).Value2
    Check "dashboard: pivot totals count every row" ($e -eq "" -and $total -eq 100) "total=$total $e"
    $pivotCharts = @($db.ChartObjects() | Where-Object { $null -ne $_.Chart.PivotLayout }).Count
    Check "dashboard: PivotCharts are on the dashboard" ($pivotCharts -ge 3) $pivotCharts
    Check "dashboard: no chart on the PivotTables sheet" ($pv.ChartObjects().Count -eq 0)
    Check "dashboard: trend PivotChart for dated data" (@($pv.PivotTables() | Where-Object { $_.Name -eq "pt_trend" }).Count -eq 1)
    Check "dashboard: slicers and timeline" ($wb.SlicerCaches.Count -ge 2) $wb.SlicerCaches.Count
    Check "dashboard: no sidebar" (@($db.Shapes | Where-Object { $_.Name -like "nav*" }).Count -eq 0)
    $sc = $wb.SlicerCaches.Item(1)
    $sc.SlicerItems.Item("East").Selected = $false
    Check "slicer: rows shown follows the filter" ((Shown) -eq "67") (Shown)
    $xl.Run("modDashboard.ResetFilters")
    Check "slicer: reset filters" ((Shown) -eq "100") (Shown)
    $xl.Run("modMain.CmdReport")
    $rp = $wb.Worksheets.Item("Report")
    Check "report holds every dashboard chart" ($rp.ChartObjects().Count -eq $db.ChartObjects().Count) "$($rp.ChartObjects().Count) vs $($db.ChartObjects().Count)"
    Check "each chart has a type list" (@($db.DropDowns() | Where-Object { $_.Name -notin "dd_all", "dd_group", "dd_number", "dd_period", "dd_month", "dd_day" }).Count -eq $db.ChartObjects().Count -and $rp.DropDowns().Count -eq $rp.ChartObjects().Count) "$($db.DropDowns().Count)/$($rp.DropDowns().Count)"
    $xl.Run("modCharts.SetChartType", "p_count", "Line")
    Check "chart type: changes on dashboard and report" ($db.ChartObjects("ch_p_count").Chart.ChartType -eq 65 -and $rp.ChartObjects("ch_p_count").Chart.ChartType -eq 65)
    $xl.Run("modMain.CmdDashboard")
    $db = $wb.Worksheets.Item("Dashboard"); $pv = $wb.Worksheets.Item("PivotTables")
    Check "chart type: remembered after rebuilding" ($db.ChartObjects("ch_p_count").Chart.ChartType -eq 65)
    foreach ($pair in @(@("Column", 51), @("Bar", 57), @("Line", 65), @("Area", 1), @("Pie", 5), @("Doughnut", -4120))) {
        $xl.Run("modCharts.SetAllChartTypes", $pair[0])
        $got = @((Types "Dashboard").Split(" ") | Sort-Object -Unique)
        # a long line is drawn without markers, which Excel reports as a plain line (4)
        $want = if ($pair[0] -eq "Line") { @(4, 65) } else { @($pair[1]) }
        Check "chart type for all: $($pair[0])" (@($got | Where-Object { [int]$_ -notin $want }).Count -eq 0) ($got -join " ")
    }
    $xl.Run("modCharts.SetAllChartTypes", "Default")
    Check "chart type for all: back to defaults" (@((Types "Dashboard").Split(" ") | Sort-Object -Unique).Count -gt 1)
    $pdf2 = Join-Path $Work "dashboard.pdf"
    $xl.Run("modDashboard.SaveDashboardPdf", $pdf2)
    Check "dashboard PDF written" ((Test-Path $pdf2) -and (Get-Item $pdf2).Length -gt 20000)
    Check "dashboard prints one page wide" ($db.PageSetup.FitToPagesWide -eq 1 -and $db.PageSetup.PrintArea -ne "")
    [void](Err)

    # --- every action ends on its own sheet, never on Log
    foreach ($pair in @(@("modMain.CmdProfile", "Profile"), @("modMain.CmdCleanAll", "Clean"), @("modMain.CmdAnalyze", "KPI"),
                        @("modMain.CmdDashboard", "Dashboard"), @("modMain.CmdReport", "Report"), @("modMain.CmdCompareClean", "Diff"), @("modMain.CmdHelp", "Help"), @("modMain.GoHome", "Home"))) {
        $xl.Run($pair[0])
        Check "$($pair[0]) lands on $($pair[1])" ($xl.ActiveSheet.Name -eq $pair[1]) $xl.ActiveSheet.Name
    }
    $xl.Run("modSearch.CmdSearchOne", "region", "equals", "North", "")
    Check "search lands on SearchResults" ($xl.ActiveSheet.Name -eq "SearchResults") $xl.ActiveSheet.Name

    # --- tables are bordered
    foreach ($c in @(@("Data", "B3"), @("Clean", "B3"), @("Schema", "B3"), @("Profile", "B14"), @("Category", "B7"),
                     @("SearchResults", "B3"), @("Log", "B3"), @("Trend", "B6"), @("CleanRules", "B8"), @("ChangeLog", "B5"), @("Help", "B5"))) {
        $b = $wb.Worksheets.Item($c[0]).Range($c[1]).Borders.Item(9).LineStyle
        Check "bordered table: $($c[0])" ($b -eq 1) "$($c[1]) linestyle=$b"
    }

    # --- theme
    $xl.Run("modMain.CmdToggleTheme")
    $db = $wb.Worksheets.Item("Dashboard")
    $bg = $db.Range("C30").Interior.Color
    Check "theme toggle: dark" ((Cfg "DashTheme") -eq "DARK" -and $bg -lt 4000000) "$(Cfg 'DashTheme') $bg"
    Check "theme toggle: button offers light" ($db.Shapes.Item("hdr_theme").TextFrame2.TextRange.Text -eq "Light mode")
    $homeBg = $wb.Worksheets.Item("Home").Range("C30").Interior.Color
    Check "theme toggle: Home stays light" ($homeBg -gt 15000000) $homeBg
    $xl.Run("modMain.CmdReport")
    Check "theme toggle: report charts stay light" ($wb.Worksheets.Item("Report").ChartObjects(1).Chart.ChartArea.Format.Fill.ForeColor.RGB -eq 16777215)
    $xl.Run("modMain.CmdToggleTheme")
    $bg = $wb.Worksheets.Item("Dashboard").Range("C30").Interior.Color
    Check "theme toggle: back to light" ((Cfg "DashTheme") -eq "LIGHT" -and $bg -gt 15000000) $bg

    # --- Home and buttons
    $hm = $wb.Worksheets.Item("Home")
    $targets = @($hm.Shapes | Where-Object { $_.Name -match '^(step|more)_\d+$' } | ForEach-Object { $_.OnAction -replace '^.*!', '' })
    Check "Home: each action appears once" ($targets.Count -eq 14 -and @($targets | Sort-Object -Unique).Count -eq 14) ($targets -join ",")
    Check "Home: no sidebar, no control panel" (@($hm.Shapes | Where-Object { $_.Name -like "nav*" }).Count -eq 0 -and @($targets | Where-Object { $_ -match "ShowMainForm" }).Count -eq 0)
    $acts = [string]$xl.Run("modTestTmp.T_Actions")
    $missing = @()
    foreach ($a in [regex]::Matches($acts, "\[([^\]]+)\]")) {
        $parts = $a.Groups[1].Value.Split(".")
        $cm = $wb.VBProject.VBComponents.Item($parts[0]).CodeModule
        if ($cm.Lines(1, $cm.CountOfLines) -notmatch "Public Sub $($parts[1])\b") { $missing += $a.Groups[1].Value }
    }
    Check "every sheet button points to a macro" ($missing.Count -eq 0 -and $acts.Length -gt 100) ($missing -join ",")
    [void](Err)
    # --- tables on the sheets that need numeric measures
    $mx = New-Object System.Text.StringBuilder
    [void]$mx.AppendLine("region,score,amount")
    foreach ($i in 1..200) { [void]$mx.AppendLine("$(@('North','South','East')[$i % 3]),$(($i * 7) % 101),$(($i % 23) * 10)") }
    $measures = Put "measures.csv" $mx.ToString()
    $e = RunAll $measures
    foreach ($n in "KPI", "Anomalies") {
        $b = $wb.Worksheets.Item($n).Range("B5").Borders.Item(9).LineStyle
        Check "bordered table: $n" ($b -eq 1) "B5 linestyle=$b $e"
    }
    # --- start over empties the workbook
    $e = RunAll $measures
    $xl.Run("modMain.CmdSilent", $true)
    $xl.Run("modMain.CmdStartOver")
    $e = Err
    $left = @($wb.Worksheets | ForEach-Object Name | Sort-Object) -join ","
    Check "start over: only Home and settings remain" ($left -eq "Config,Home" -and $e -eq "") "$left $e"
    Check "start over: no filters or pivot data left" ($wb.SlicerCaches.Count -eq 0 -and $wb.PivotCaches().Count -eq 0) "$($wb.SlicerCaches.Count)/$($wb.PivotCaches().Count)"
    Check "start over: dataset forgotten" ((Cfg "DatasetName") -eq "" -and $wb.Worksheets.Item("Home").Shapes.Item("statusCard").TextFrame2.TextRange.Text -match "No dataset loaded")
    Check "start over: ends on Home" ($xl.ActiveSheet.Name -eq "Home") $xl.ActiveSheet.Name
    $e = RunAll $measures
    Check "start over: a file can be loaded again" ($e -eq "" -and @($wb.Worksheets | ForEach-Object Name) -contains "Dashboard") $e
    # --- trend periods: dates, times and months
    function Choices() { $d = $wb.Worksheets.Item("Dashboard").DropDowns("dd_period"); return (1..$d.ListCount | ForEach-Object { $d.List($_) }) -join "|" }
    function Periods() { return [int](Cfg "TrendRows") }
    function RecordSum() { $w = $wb.Worksheets.Item("Trend"); $n = Periods; $s = 0; foreach ($i in 5..(4 + $n)) { $s += [double]$w.Cells.Item($i, 2).Value2 }; return $s }
    function View($v) { [void](Err); [void]$xl.Run("modMain.SetView", "TrendPeriod", $v) }
    $e = RunAll $dates
    Check "periods offered for dates" ((Choices) -eq "Auto|Daily|Weekly|Monthly|Quarterly|Yearly") (Choices)
    foreach ($p in @(@("Daily", 100), @("Weekly", 15), @("Monthly", 4), @("Quarterly", 2), @("Yearly", 1))) {
        View $p[0]
        Check "trend $($p[0]): $($p[1]) periods, every row counted" ((Err) -eq "" -and (Periods) -eq $p[1] -and (RecordSum) -eq 100) "periods=$(Periods) rows=$(RecordSum)"
    }
    Check "trend choice shows on the report" (@($wb.Worksheets.Item("Report").ChartObjects() | Where-Object { $_.Chart.HasTitle -and $_.Chart.ChartTitle.Text -eq "Records over time (yearly)" }).Count -eq 1)

    $hb = New-Object System.Text.StringBuilder
    [void]$hb.AppendLine("when,region,amount")
    $h0 = [datetime]"2024-03-01T00:00:00"
    foreach ($i in 0..239) { [void]$hb.AppendLine("$($h0.AddMinutes(20 * $i).ToString('yyyy-MM-dd HH:mm:ss')),$(@('North','South','East')[$i % 3]),$(($i % 29) * 3)") }
    $hourly = Put "hourly.csv" $hb.ToString()
    $e = RunAll $hourly
    Check "times: run all" ($e -eq "") $e
    Check "periods offered for times" ((Choices) -eq "Auto|Hourly|Daily|Weekly|Monthly|Quarterly|Yearly") (Choices)
    function LiveChart() { return $wb.Worksheets.Item("Dashboard").ChartObjects("ch_trend").Chart }
    function Live() { try { return $null -ne (LiveChart).PivotLayout.PivotTable } catch { return $false } }
    function LivePoints() { return @((LiveChart).SeriesCollection(1).Values).Count }
    function LiveSum() { return (@((LiveChart).SeriesCollection(1).Values) | Measure-Object -Sum).Sum }
    function Lists() { return (@($wb.Worksheets.Item("Dashboard").DropDowns() | ForEach-Object Name | Where-Object { $_ -in "dd_month", "dd_day" }) -join ",") }
    View "Hourly"
    Check "trend Hourly: 24 hours, all dates added up" ((Periods) -eq 24 -and (RecordSum) -eq 240 -and [double](Cell "Trend" 5 2) -eq 12) "periods=$(Periods) rows=$(RecordSum)"
    Check "Hourly offers a day (one month of data)" ((Lists) -eq "dd_day") (Lists)
    $day1 = [int]([datetime]"2024-03-01").ToOADate()
    [void](Err); $xl.Run("modMain.SetView", "TrendDay", "$day1")
    Check "trend Hourly for one day" ((Err) -eq "" -and (Periods) -eq 24 -and (RecordSum) -eq 72 -and [double](Cell "Trend" 5 2) -eq 3) "periods=$(Periods) rows=$(RecordSum)"
    Check "trend Hourly for one day: first mean" ([Math]::Abs([double](Cell "Trend" 5 3) - 3) -lt 1e-9) (Cell "Trend" 5 3)
    View "Daily"
    Check "trend Daily from times: 4 days" ((Periods) -eq 4 -and (RecordSum) -eq 240 -and [double](Cell "Trend" 5 2) -eq 72) "periods=$(Periods) rows=$(RecordSum)"

    # two months: the month filter narrows hourly and daily views
    $tb = New-Object System.Text.StringBuilder
    [void]$tb.AppendLine("when,region,amount")
    foreach ($i in 0..119) { [void]$tb.AppendLine("$($h0.AddHours(12 * $i).ToString('yyyy-MM-dd HH:mm:ss')),$(@('North','South','East')[$i % 3]),$($i % 31)") }
    $two = Put "two_months.csv" $tb.ToString()
    $e = RunAll $two
    View "Daily"
    Check "two months daily: 60 days" ($e -eq "" -and (Periods) -eq 60 -and (RecordSum) -eq 120) "$e periods=$(Periods) rows=$(RecordSum)"
    Check "Daily offers the month" ((Lists) -eq "dd_month") (Lists)
    $april = 2024 * 12 + 3
    [void](Err); $xl.Run("modMain.SetView", "TrendMonth", "$april")
    Check "daily, April only" ((Err) -eq "" -and (Periods) -eq 29 -and (RecordSum) -eq 58) "periods=$(Periods) rows=$(RecordSum)"
    Check "April chart is still a live PivotChart" (Live)
    Check "April chart has 29 days" ((LivePoints) -eq 29 -and (LiveSum) -eq 58) "points=$(LivePoints) sum=$(LiveSum)"
    function Card() { $xl.Calculate(); return [string]$wb.Worksheets.Item("Dashboard").Shapes.Item("kpiv_1").TextFrame2.TextRange.Text }
    function ZoneSum() { return (@($wb.Worksheets.Item("Dashboard").ChartObjects("ch_p_count").Chart.SeriesCollection(1).Values) | Measure-Object -Sum).Sum }
    Check "April also filters the other PivotCharts and Rows shown" ((ZoneSum) -eq 58 -and (Card) -eq "58") "chart=$(ZoneSum) card=$(Card)"
    $region = @($wb.SlicerCaches | Where-Object { $_.SlicerCacheType -eq 1 -and $_.Name -match "region" })[0]
    $region.SlicerItems.Item("East").Selected = $false
    Check "slicer also filters the April chart" ((LiveSum) -eq 38) "sum=$(LiveSum)"
    $xl.Run("modDashboard.ResetFilters")
    Check "reset keeps the April choice" ((LiveSum) -eq 58 -and (ZoneSum) -eq 58) "trend=$(LiveSum) zones=$(ZoneSum)"
    Check "month shows in the chart title" (@($wb.Worksheets.Item("Report").ChartObjects() | Where-Object { $_.Chart.HasTitle -and $_.Chart.ChartTitle.Text -eq "Records over time (daily, Apr 2024)" }).Count -eq 1)
    View "Hourly"
    Check "hourly, April added up" ((Periods) -eq 24 -and (RecordSum) -eq 58 -and [double](Cell "Trend" 5 2) -eq 29) "periods=$(Periods) rows=$(RecordSum)"
    Check "April hourly chart is live and keeps all 24 hours" ((Live) -and (LivePoints) -eq 24 -and (LiveSum) -eq 58) "points=$(LivePoints) sum=$(LiveSum)"
    Check "Hourly offers month and day" ((Lists) -eq "dd_month,dd_day") (Lists)
    $xl.Run("modMain.SetView", "TrendMonth", "")
    # dates running over New Year stay in date order
    $nb = New-Object System.Text.StringBuilder
    [void]$nb.AppendLine("when,region,amount")
    foreach ($i in 0..39) { [void]$nb.AppendLine("$(([datetime]'2023-12-15').AddDays($i).ToString('yyyy-MM-dd')),$(@('North','South')[$i % 2]),$($i % 9)") }
    [void]$nb.AppendLine("2023-12-15,North,1")
    $e = RunAll (Put "new_year.csv" $nb.ToString())
    View "Daily"
    $v = @((LiveChart).SeriesCollection(1).Values)
    Check "daily over New Year: 40 days, December first" ($e -eq "" -and (Live) -and $v.Count -eq 40 -and $v[0] -eq 2 -and (LiveSum) -eq 41) "$e points=$($v.Count) first=$($v[0])"

    # the same date in two years stays two points
    $yb = New-Object System.Text.StringBuilder
    [void]$yb.AppendLine("when,region,amount")
    foreach ($i in 0..79) { $d = if ($i -lt 40) { ([datetime]"2023-03-01").AddDays($i % 20) } else { ([datetime]"2024-03-01").AddDays($i % 20) }
        [void]$yb.AppendLine("$($d.ToString('yyyy-MM-dd')),$(@('North','South')[$i % 2]),$($i % 9)") }
    $e = RunAll (Put "two_years.csv" $yb.ToString())
    View "Daily"
    Check "over a year of days: daily opens on the latest month" ($e -eq "" -and (Cfg "TrendScope") -eq "Mar 2024" -and (Periods) -eq 20 -and (RecordSum) -eq 40) "$e $(Cfg 'TrendScope') periods=$(Periods) rows=$(RecordSum)"
    Check "two years daily: dates of different years are not added together" ((Live) -and (LiveSum) -eq 40 -and (ZoneSum) -eq 40) "trend=$(LiveSum) zones=$(ZoneSum)"
    $ml = $wb.Worksheets.Item("Dashboard").DropDowns("dd_month")
    Check "long daily data: no All months line, latest month shown" ([string]$ml.List(1) -ne "All months" -and $ml.ListIndex -eq $ml.ListCount) "$($ml.List(1)) $($ml.ListIndex)/$($ml.ListCount)"
    [void](Err); $xl.Run("modMain.SetView", "TrendMonth", "$(2023 * 12 + 2)")
    Check "long daily data: another month" ((Err) -eq "" -and (Cfg "TrendScope") -eq "Mar 2023" -and (LiveSum) -eq 40 -and (ZoneSum) -eq 40) "$(Cfg 'TrendScope') trend=$(LiveSum)"
    View "Monthly"
    Check "back to monthly: all dates again" ((ZoneSum) -eq 80 -and (Card) -eq "80") "chart=$(ZoneSum) card=$(Card)"
    $e = RunAll $two
    View "Monthly"
    Check "monthly view has no month or day list" ((Lists) -eq "" -and (RecordSum) -eq 120) (Lists)

    $mb = New-Object System.Text.StringBuilder
    [void]$mb.AppendLine("month,site,visits")
    foreach ($i in 0..71) { [void]$mb.AppendLine("$(2020 + [Math]::Floor($i / 24))/$((($i % 12) + 1).ToString('00')),$(@('A','B')[$i % 2]),$($i + 1)") }
    $monthly = Put "monthly.csv" $mb.ToString()
    $e = RunAll $monthly
    Check "year/month text is read as a date" ($e -eq "" -and (Cell "Schema" 2 3) -eq "Date") "$e $(Cell 'Schema' 2 3)"
    Check "periods offered for months" ((Choices) -eq "Auto|Monthly|Quarterly|Yearly") (Choices)
    Check "months open month by month" ((Cfg "TrendGran") -eq "Month" -and (Periods) -eq 36 -and (RecordSum) -eq 72) "$(Cfg 'TrendGran') $(Periods) $(RecordSum)"

    # --- group by and number
    $e = RunAll $measures
    function Titles() { return (@($wb.Worksheets.Item("Dashboard").ChartObjects() | ForEach-Object { if ($_.Chart.HasTitle) { $_.Chart.ChartTitle.Text } }) -join " ; ") }
    [void](Err)
    $xl.Run("modMain.SetView", "DashGroup", "region")
    Check "group by: charts use the picked column" ((Err) -eq "" -and (Titles) -match "Records by region" -and (Titles) -match "Share by region") (Titles)
    $xl.Run("modMain.SetView", "DashMeasure", "score")
    Check "number: charts use the picked number" ((Err) -eq "" -and (Titles) -match "Average score by region") (Titles)
    Check "number: card follows" ($wb.Worksheets.Item("Dashboard").Shapes.Item("kpil_3").TextFrame2.TextRange.Text -eq "Average score")
    $prog = [string]$xl.Run("modTestTmp.T_Progress")
    Check "progress: job finished and reported its steps" ($prog -like "idle *Updating the charts*") $prog
    $e = RunAll $measures
    $prog = [string]$xl.Run("modTestTmp.T_Progress")
    Check "progress: run all shows step and time left" ($prog -like "idle Running the full analysis | Step * of *left*") $prog
    Check "a new file starts with the automatic choices" ((Cfg "DashGroup") -eq "" -and (Cfg "DashMeasure") -eq "")

    # --- compare
    [void](Err)
    $xl.Run("modMain.CmdCompareFiles", $cmpA, $cmpB)
    $e = Err
    Check "compare: runs" ($e -eq "") $e
    Check "compare: 1 changed, 1 added, 1 deleted" ((Cfg "CmpChangedCells") -eq "1" -and (Cfg "CmpAdded") -eq "1" -and (Cfg "CmpDeleted") -eq "1") "$(Cfg 'CmpChangedCells')/$(Cfg 'CmpAdded')/$(Cfg 'CmpDeleted')"
    Check "compare: matched by emp_id" ([string](Cell "Diff" 2 1) -like "*Matched by: emp_id*") (Cell "Diff" 2 1)
    $xl.Run("modMain.CmdCompareFiles", $cmpA, $cmpA)
    Check "compare: same file is identical" ((Cfg "CmpIdentical") -eq "Y")
    $xA = Join-Path $Work "cmp_a.xlsx"
    $t = $xl.Workbooks.Add(); $s = $t.Worksheets.Item(1)
    $s.Range("E:E").NumberFormat = "@"
    $rows = @(@("emp_id", "name", "salary", "joined", "zip"), @(1, "Ann", 100, 45292, "00001"), @(2, "Ben", 200, 45323, "00002"), @(3, "Cat", 300, 45352, "00003"), @(4, "Dev", 400, 45383, "00004"))
    for ($i = 0; $i -lt 5; $i++) { $s.Range("A$($i + 1):E$($i + 1)").Value2 = [object[]]$rows[$i] }
    $s.Range("D2:D5").NumberFormat = "yyyy-mm-dd"
    $t.SaveAs($xA, 51); $t.Close($false)
    $xl.Run("modMain.CmdCompareFiles", $cmpA, $xA)
    Check "compare: CSV equals the same data in Excel" ((Cfg "CmpIdentical") -eq "Y") "$(Cfg 'CmpChangedCells') changed"
    [void](Err)
    $xl.Run("modMain.CmdCompareFiles", $headeronly, $headeronly)
    Check "compare: header-only files do not crash" ((Err) -eq "")
    $xl.Run("modMain.CmdCompareFiles", $odd, $odd)
    Check "compare: duplicate headers identical" ((Cfg "CmpIdentical") -eq "Y")

    # --- cleaning and raw vs clean
    $e = RunAll $dirty
    Check "dirty: run all" ($e -eq "") $e
    Check "dirty: duplicate and empty row removed" ((Cfg "CleanRowsBefore") -eq "8" -and (Cfg "CleanRowsAfter") -eq "6") "$(Cfg 'CleanRowsBefore') -> $(Cfg 'CleanRowsAfter')"
    $xl.Run("modMain.CmdCompareClean")
    Check "raw vs clean: only removed rows are 'deleted'" ((Cfg "CmpDeleted") -eq "2" -and (Cfg "CmpAdded") -eq "0") "del=$(Cfg 'CmpDeleted') add=$(Cfg 'CmpAdded') changed=$(Cfg 'CmpChangedCells')"
    Check "raw vs clean: few real changes" ([int](Cfg "CmpChangedCells") -le 5) (Cfg "CmpChangedCells")

    # --- a new dataset must not show the previous one's figures
    Load $tab
    Check "new file clears old quality score" ((Cfg "Q_Overall") -eq "" -and (Cfg "RowsInSource") -eq "")

    # --- Excel source: second sheet, numbers as text, #N/A, workbook already open
    $src = Join-Path $Work "source.xlsx"
    $t = $xl.Workbooks.Add()
    $s = $t.Worksheets.Item(1); $s.Name = "Notes"; $s.Range("A1").Value2 = "ignore me"
    $s = $t.Worksheets.Add([Type]::Missing, $s); $s.Name = "Sales"
    $s.Range("A:B").NumberFormat = "@"
    $s.Range("A1:E1").Value2 = [object[]]@("sku", "qty", "sold", "price", "team")
    foreach ($i in 1..20) {
        $s.Range("A$($i + 1):E$($i + 1)").Value2 = [object[]]@($i.ToString("000"), "$($i * 2)", [double](45292 + $i), [double](10.5 + $i), @("A", "B")[$i % 2])
    }
    $s.Range("C2:C21").NumberFormat = "yyyy-mm-dd"
    $s.Range("D5").Formula = "=NA()"
    $t.SaveAs($src, 51); $t.Close($false)
    $books = $xl.Workbooks.Count
    [void](Err)
    $xl.Run("modMain.CmdImport", $src, "Sales")
    $xl.Run("modMain.CmdLoadData")
    $e = Err
    Check "xlsx: second sheet loaded" ($e -eq "" -and (Cfg "DataLoadedRows") -eq "20") "$e $(Cfg 'DataLoadedRows')"
    Check "xlsx: text numbers become numbers" ((Cell "Data" 2 2) -is [double]) (Cell "Data" 2 2)
    Check "xlsx: leading zero sku kept" ((Cell "Data" 2 1) -eq "001") (Cell "Data" 2 1)
    Check "xlsx: #N/A is missing" ($null -eq (Cell "Data" 5 4)) (Cell "Data" 5 4)
    Check "xlsx: source closed again" ($xl.Workbooks.Count -eq $books) $xl.Workbooks.Count
    $xl.Run("modMain.CmdCleanAll"); $xl.Run("modMain.CmdAnalyze"); $xl.Run("modMain.CmdDashboard"); $xl.Run("modMain.CmdReport")
    $e = Err
    Check "xlsx: clean, analyse, dashboard, report" ($e -eq "" -and (HasSheet "Report")) $e
    $user = $xl.Workbooks.Open($src)
    $user.Worksheets.Item("Notes").Range("B2").Value2 = "unsaved work"
    $wb.Activate()      # unqualified macro names resolve against the active book
    $xl.Run("modMain.CmdImport", $src, "Sales")
    $xl.Run("modMain.CmdProfile")
    $still = $false
    foreach ($b in $xl.Workbooks) { if ($b.FullName -eq $src) { $still = ($b.Worksheets.Item("Notes").Range("B2").Value2 -eq "unsaved work") } }
    Check "xlsx: a workbook you have open is left alone" $still
    $user.Close($false)

    $wb.Close($false)
}
catch { Check "suite did not crash" $false "$($_.Exception.Message) at line $($_.InvocationInfo.ScriptLineNumber)" }
finally {
    Receive-Job $watch -ErrorAction SilentlyContinue | ForEach-Object { Write-Host $_ }
    Stop-Job $watch -ErrorAction SilentlyContinue; Remove-Job $watch -Force -ErrorAction SilentlyContinue
    try { $xl.Quit(); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) } catch { Write-Host "Excel was terminated (timeout or error dialog?)" }
    Write-Host "TOTAL: $script:pass passed, $script:fail failed"
    Remove-Variable xl, wb, m, t, s, user, pt, b, cm -ErrorAction SilentlyContinue
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    # only ever the instance this script started
    Start-Sleep 3; Get-Process -Id $xlPid -ErrorAction SilentlyContinue | Where-Object ProcessName -eq "EXCEL" | Stop-Process -Force
}
