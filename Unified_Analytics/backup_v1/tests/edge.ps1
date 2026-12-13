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
Public Function T_Panel() As String
    gLastError = ""
    Load frmMain
    frmMain.btn2.Value = True
    frmMain.btn3.Value = True
    frmMain.btn4.Value = True
    frmMain.btn5.Value = True
    frmMain.btn8.Value = True
    frmMain.btnClose.Value = True
    T_Panel = gLastError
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
    $xl.Run("modMain.CmdPivotDashboard")
    $e = Err
    $pt = $wb.Worksheets.Item("PivotDash").PivotTables().Item(1)
    $total = $pt.GetPivotData("Records").Value2
    Check "pivot dashboard counts every row" ($e -eq "" -and $total -eq 100) "total=$total $e"
    $xl.Run("modMain.CmdToggleTheme")
    $bg = $wb.Worksheets.Item("Dashboard").Range("C30").Interior.Color
    Check "theme toggle: dark" ((Cfg "DashTheme") -eq "DARK" -and $bg -lt 4000000) "$(Cfg 'DashTheme') $bg"
    Check "theme toggle: button offers light" ($wb.Worksheets.Item("Dashboard").Shapes.Item("hdr_theme").TextFrame2.TextRange.Text -eq "Light mode")
    $homeBg = $wb.Worksheets.Item("Home").Range("C30").Interior.Color
    Check "theme toggle: Home stays light" ($homeBg -gt 15000000) $homeBg
    $xl.Run("modMain.CmdReport")
    Check "theme toggle: report charts stay light" ($wb.Worksheets.Item("Report").ChartObjects(1).Chart.ChartArea.Format.Fill.ForeColor.RGB -eq 16777215)
    $xl.Run("modMain.CmdToggleTheme")
    $bg = $wb.Worksheets.Item("Dashboard").Range("C30").Interior.Color
    Check "theme toggle: back to light" ((Cfg "DashTheme") -eq "LIGHT" -and $bg -gt 15000000) $bg
    $acts = [string]$xl.Run("modTestTmp.T_Actions")
    $missing = @()
    foreach ($a in [regex]::Matches($acts, "\[([^\]]+)\]")) {
        $parts = $a.Groups[1].Value.Split(".")
        $cm = $wb.VBProject.VBComponents.Item($parts[0]).CodeModule
        if ($cm.Lines(1, $cm.CountOfLines) -notmatch "Public Sub $($parts[1])\b") { $missing += $a.Groups[1].Value }
    }
    Check "every sheet button points to a macro" ($missing.Count -eq 0 -and $acts.Length -gt 100) ($missing -join ",")
    [void](Err)
    $r = [string]$xl.Run("modTestTmp.T_Panel")
    Check "control panel buttons" ($r -eq "") $r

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
