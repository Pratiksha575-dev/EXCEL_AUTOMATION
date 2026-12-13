# Creates the UserForms (frmMain control panel, frmSearch) and the Workbook_Open hook.
function Add-Ctl($comp, $prog, $name, $l, $t, $w, $h, $caption) {
    $c = $comp.Designer.Controls.Add($prog, $name, $true)
    $c.Left = $l; $c.Top = $t; $c.Width = $w; $c.Height = $h
    if ($caption) { $c.Caption = $caption }
    return $c
}

function BGR($r, $g, $b) { return [int]($r + 256 * $g + 65536 * $b) }
$script:cBg = BGR 244 246 250; $script:cInk = BGR 15 23 42; $script:cMuted = BGR 100 116 139; $script:cSlate = BGR 15 35 64
$script:cIndigo = BGR 37 99 235; $script:cTeal = BGR 13 148 136; $script:cSky = BGR 109 91 208; $script:cAmber = BGR 217 138 11
$script:cRose = BGR 229 88 107; $script:cGrey = BGR 100 116 139; $script:cWhite = BGR 255 255 255

function Style-Ctl($c, $kind, $color) {
    try { $c.Font.Name = "Segoe UI"; $c.Font.Size = 9 } catch {}
    switch ($kind) {
        "button" { try { $c.BackColor = $color; $c.ForeColor = $script:cWhite; $c.Font.Bold = $true; $c.Font.Size = 10; $c.TakeFocusOnClick = $false } catch {} }
        "label"  { try { $c.ForeColor = $script:cMuted; $c.BackStyle = 0 } catch {} }
        "input"  { try { $c.BackColor = $script:cWhite; $c.ForeColor = $script:cInk; $c.BorderStyle = 1; $c.BorderColor = (BGR 203 213 225) } catch {} }
        "band"   { try { $c.BackColor = $script:cSlate; $c.ForeColor = $script:cWhite; $c.Font.Size = 13; $c.Font.Bold = $true; $c.BackStyle = 1; $c.TextAlign = 1 } catch {} }
        "bandtxt" { try { $c.ForeColor = $script:cWhite; $c.BackStyle = 0 } catch {} }
        "option" { try { $c.ForeColor = $script:cInk; $c.BackStyle = 0 } catch {} }
    }
}

function Add-AppForms($wb) {
    $proj = $wb.VBProject

    # ------------------------------------------------------------ frmSearch --
    $f = $proj.VBComponents.Add(3); $f.Name = "frmSearch"
    $f.Properties("Caption").Value = "Search & Filter"
    $f.Properties("Width").Value = 570; $f.Properties("Height").Value = 330
    $f.Properties("BackColor").Value = $script:cBg
    $band = Add-Ctl $f "Forms.Label.1" "lblBand" 0 0 570 40 ""; Style-Ctl $band "band" 0
    $bt = Add-Ctl $f "Forms.Label.1" "lblBandTxt" 16 10 400 22 "Search and Filter"; Style-Ctl $bt "bandtxt" 0
    $hint = Add-Ctl $f "Forms.Label.1" "lblHint" 16 50 536 28 "Pick a column (or 'any column'), an operator and a value. Up to three criteria. Results go to the SearchResults sheet."; Style-Ctl $hint "label" 0
    $y = 90
    $h1 = Add-Ctl $f "Forms.Label.1" "lblH1" 32 ($y - 16) 120 14 "COLUMN"; Style-Ctl $h1 "label" 0
    $h2 = Add-Ctl $f "Forms.Label.1" "lblH2" 192 ($y - 16) 90 14 "OPERATOR"; Style-Ctl $h2 "label" 0
    $h3 = Add-Ctl $f "Forms.Label.1" "lblH3" 292 ($y - 16) 120 14 "VALUE"; Style-Ctl $h3 "label" 0
    $h4 = Add-Ctl $f "Forms.Label.1" "lblB" 440 ($y - 16) 110 14 "2nd value (between)"; Style-Ctl $h4 "label" 0
    foreach ($i in 1..3) {
        $n = Add-Ctl $f "Forms.Label.1" "lblC$i" 16 ($y + 4) 14 14 "$i"; Style-Ctl $n "label" 0
        $c1 = Add-Ctl $f "Forms.ComboBox.1" "cbCol$i" 32 $y 154 22 $null; Style-Ctl $c1 "input" 0
        $c2 = Add-Ctl $f "Forms.ComboBox.1" "cbOp$i" 192 $y 94 22 $null; Style-Ctl $c2 "input" 0
        $c3 = Add-Ctl $f "Forms.TextBox.1" "txtA$i" 292 $y 142 22 $null; Style-Ctl $c3 "input" 0
        $c4 = Add-Ctl $f "Forms.TextBox.1" "txtB$i" 440 $y 112 22 $null; Style-Ctl $c4 "input" 0
        $y += 32
    }
    $o1 = Add-Ctl $f "Forms.OptionButton.1" "optAnd" 32 192 220 18 "Match ALL criteria (AND)"; Style-Ctl $o1 "option" 0
    $o2 = Add-Ctl $f "Forms.OptionButton.1" "optOr" 262 192 220 18 "Match ANY criterion (OR)"; Style-Ctl $o2 "option" 0
    $b1 = Add-Ctl $f "Forms.CommandButton.1" "btnSearch" 32 224 120 32 "Search"; Style-Ctl $b1 "button" $script:cIndigo
    $b2 = Add-Ctl $f "Forms.CommandButton.1" "btnClear" 160 224 90 32 "Clear"; Style-Ctl $b2 "button" $script:cGrey
    $b3 = Add-Ctl $f "Forms.CommandButton.1" "btnExport" 258 224 150 32 "Export results..."; Style-Ctl $b3 "button" $script:cTeal
    $b4 = Add-Ctl $f "Forms.CommandButton.1" "btnClose" 416 224 90 32 "Close"; Style-Ctl $b4 "button" $script:cSlate
    $lr = Add-Ctl $f "Forms.Label.1" "lblResult" 32 268 520 20 ""; Style-Ctl $lr "label" 0
    try { $lr.Font.Bold = $true; $lr.ForeColor = $script:cIndigo } catch {}
    $code = @'
Option Explicit

Private Sub UserForm_Initialize()
    Dim i As Long, c As Long, ops As Variant, k As Long, ctl As Object
    For Each ctl In Me.Controls
        ctl.Font.Name = "Segoe UI": ctl.Font.Size = 9
        If TypeName(ctl) = "CommandButton" Then ctl.Font.Bold = True: ctl.Font.Size = 10
    Next ctl
    Me.lblBandTxt.Font.Size = 14: Me.lblBandTxt.Font.Bold = True
    Me.lblResult.Font.Bold = True
    LoadSchemaState
    ops = SearchOps()
    For i = 1 To 3
        With Me.Controls("cbCol" & i)
            .Style = fmStyleDropDownList
            .AddItem "(any column)"
            For c = 1 To gNCols: .AddItem gHeaders(c): Next c
            .ListIndex = 0
        End With
        With Me.Controls("cbOp" & i)
            .Style = fmStyleDropDownList
            For k = 0 To UBound(ops): .AddItem ops(k): Next k
            .ListIndex = 0
        End With
    Next i
    Me.optAnd.Value = True
    Me.lblResult.Caption = "Searching in: " & IIf(SheetExists("Clean"), "Clean", "Data") & " sheet"
End Sub

Private Sub btnClear_Click()
    Dim i As Long
    For i = 1 To 3
        Me.Controls("txtA" & i).Text = "": Me.Controls("txtB" & i).Text = ""
        Me.Controls("cbCol" & i).ListIndex = 0: Me.Controls("cbOp" & i).ListIndex = 0
    Next i
End Sub

Private Sub btnSearch_Click()
    Dim cols(1 To 3) As Long, ops(1 To 3) As String, a(1 To 3) As String, b(1 To 3) As String
    Dim i As Long, n As Long, op As String, hits As Long
    For i = 1 To 3
        op = Me.Controls("cbOp" & i).Text
        If Len(Me.Controls("txtA" & i).Text) > 0 Or op = "is blank" Or op = "not blank" Then
            n = n + 1
            cols(n) = Me.Controls("cbCol" & i).ListIndex
            ops(n) = op
            a(n) = Me.Controls("txtA" & i).Text
            b(n) = Me.Controls("txtB" & i).Text
        End If
    Next i
    If n = 0 Then Me.lblResult.Caption = "Enter at least one value to search for.": Exit Sub
    Me.lblResult.Caption = "Searching...": DoEvents
    hits = RunSearch(cols, ops, a, b, n, Me.optAnd.Value)
    Me.lblResult.Caption = Format$(hits, "#,##0") & " matching row(s) - see the SearchResults sheet."
End Sub

Private Sub btnExport_Click()
    If Not SheetExists("SearchResults") Then Me.lblResult.Caption = "Run a search first.": Exit Sub
    modSearch.CmdExportSheet "SearchResults"
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
'@
    $f.CodeModule.AddFromString($code)

    # -------------------------------------------------------------- frmMain --
    $m = $proj.VBComponents.Add(3); $m.Name = "frmMain"
    $m.Properties("Caption").Value = "Unified Analytics - Control Panel"
    $m.Properties("Width").Value = 340; $m.Properties("Height").Value = 520
    $m.Properties("BackColor").Value = $script:cBg
    $band = Add-Ctl $m "Forms.Label.1" "lblBand" 0 0 340 44 ""; Style-Ctl $band "band" 0
    $bt = Add-Ctl $m "Forms.Label.1" "lblBandTxt" 16 12 300 22 "Control Panel"; Style-Ctl $bt "bandtxt" 0
    $items = @(
        @("btn1", "1   Load dataset", "modMain.CmdImport", "indigo"),
        @("btn2", "2   Profile and quality", "modMain.CmdProfile", "teal"),
        @("btn3", "3   Clean (rules + run)", "modMain.CmdCleanAll", "teal"),
        @("btn4", "4   Analyse", "modMain.CmdAnalyze", "sky"),
        @("btn5", "5   Build dashboard", "modMain.CmdDashboard", "sky"),
        @("btn6", "6   Compare two files", "modMain.CmdCompareFiles", "amber"),
        @("btn7", "7   Search and filter", "modMain.ShowSearchForm", "amber"),
        @("btn8", "8   Build report", "modMain.CmdReport", "rose"),
        @("btn9", "8   Export report to PDF", "modMain.CmdReportPdf", "rose"),
        @("btn10", "9   Export data (CSV / Excel)", "modMain.CmdExportSheet", "rose"),
        @("btn11", "Run everything on a file", "modMain.CmdRunAll", "slate"))
    $colors = @{ indigo = $script:cIndigo; teal = $script:cTeal; sky = $script:cSky; amber = $script:cAmber; rose = $script:cRose; slate = $script:cSlate }
    $y = 58; $code2 = "Option Explicit`r`n`r`nPrivate Sub UserForm_Initialize()`r`n    Dim ctl As Object`r`n    For Each ctl In Me.Controls`r`n        ctl.Font.Name = `"Segoe UI`": ctl.Font.Size = 10`r`n        If TypeName(ctl) = `"CommandButton`" Then ctl.Font.Bold = True`r`n    Next ctl`r`n    Me.lblBandTxt.Font.Size = 14: Me.lblBandTxt.Font.Bold = True`r`nEnd Sub`r`n`r`n"
    foreach ($it in $items) {
        $bt = Add-Ctl $m "Forms.CommandButton.1" $it[0] 16 $y 306 34 $it[1]
        Style-Ctl $bt "button" $colors[$it[3]]
        try { $bt.TextAlign = 1 } catch {}
        $code2 += "Private Sub $($it[0])_Click()`r`n    Application.Run `"$($it[2])`"`r`nEnd Sub`r`n`r`n"
        $y += 40
    }
    $bc = Add-Ctl $m "Forms.CommandButton.1" "btnClose" 16 ($y + 6) 306 30 "Close"; Style-Ctl $bc "button" $script:cGrey
    $code2 += "Private Sub btnClose_Click()`r`n    Unload Me`r`nEnd Sub`r`n"
    $m.CodeModule.AddFromString($code2)

    # ---------------------------------------------------------- Workbook_Open --
    $tw = $proj.VBComponents.Item("ThisWorkbook")
    $tw.CodeModule.AddFromString("Private Sub Workbook_Open()`r`n    modMain.OnOpen`r`nEnd Sub")
}
