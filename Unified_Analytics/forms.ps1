# Creates the UserForm (frmSearch) and the Workbook_Open hook.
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

    # ---------------------------------------------------------- frmProgress --
    $p = $proj.VBComponents.Add(3); $p.Name = "frmProgress"
    $p.Properties("Caption").Value = "Working..."
    $p.Properties("Width").Value = 390; $p.Properties("Height").Value = 192
    $p.Properties("BackColor").Value = $script:cWhite
    $band = Add-Ctl $p "Forms.Label.1" "lblBand" 0 0 390 34 ""; Style-Ctl $band "band" 0
    $ttl = Add-Ctl $p "Forms.Label.1" "lblTitle" 16 9 350 18 "Working"; Style-Ctl $ttl "bandtxt" 0
    $stp = Add-Ctl $p "Forms.Label.1" "lblStep" 16 44 354 16 ""; Style-Ctl $stp "option" 0
    $det = Add-Ctl $p "Forms.Label.1" "lblDetail" 16 62 354 28 ""; Style-Ctl $det "label" 0
    $trk = Add-Ctl $p "Forms.Label.1" "lblTrack" 16 96 352 10 ""; $trk.BackColor = (BGR 226 232 240)
    $bar = Add-Ctl $p "Forms.Label.1" "lblBar" 16 96 1 10 ""; $bar.BackColor = $script:cIndigo
    $tim = Add-Ctl $p "Forms.Label.1" "lblTime" 16 114 354 18 ""; Style-Ctl $tim "option" 0
    $ela = Add-Ctl $p "Forms.Label.1" "lblElapsed" 16 134 354 16 ""; Style-Ctl $ela "label" 0
    $p.CodeModule.AddFromString(@'
Option Explicit

Private Sub UserForm_Initialize()
    Dim ctl As Object
    For Each ctl In Me.Controls
        ctl.Font.Name = "Segoe UI": ctl.Font.Size = 9
    Next ctl
    Me.lblTitle.Font.Size = 11: Me.lblTitle.Font.Bold = True
    Me.lblStep.Font.Size = 10: Me.lblStep.Font.Bold = True
    Me.lblTime.Font.Size = 10: Me.lblTime.Font.Bold = True
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = 1     ' it closes by itself when the work ends
End Sub
'@)

    # ----------------------------------------------------------- frmFilters --
    $q = $proj.VBComponents.Add(3); $q.Name = "frmFilters"
    $q.Properties("Caption").Value = "Choose filters"
    $q.Properties("Width").Value = 306; $q.Properties("Height").Value = 352
    $q.Properties("BackColor").Value = $script:cBg
    $band = Add-Ctl $q "Forms.Label.1" "lblBand" 0 0 306 34 ""; Style-Ctl $band "band" 0
    $ttl = Add-Ctl $q "Forms.Label.1" "lblTitle" 14 9 270 18 "Choose filters"; Style-Ctl $ttl "bandtxt" 0
    $hint = Add-Ctl $q "Forms.Label.1" "lblHint" 14 42 276 16 "Tick up to 8 columns."; Style-Ctl $hint "label" 0
    $lst = Add-Ctl $q "Forms.ListBox.1" "lstCols" 14 60 272 206 $null; Style-Ctl $lst "input" 0
    $lst.ColumnCount = 2; $lst.ColumnWidths = "180 pt;60 pt"; $lst.ListStyle = 1; $lst.MultiSelect = 1
    $msg = Add-Ctl $q "Forms.Label.1" "lblMsg" 14 270 276 16 ""; Style-Ctl $msg "label" 0
    $a1 = Add-Ctl $q "Forms.CommandButton.1" "btnAuto" 14 290 100 28 "Automatic"; Style-Ctl $a1 "button" $script:cGrey
    $a2 = Add-Ctl $q "Forms.CommandButton.1" "btnApply" 186 290 100 28 "Apply"; Style-Ctl $a2 "button" $script:cIndigo
    $q.CodeModule.AddFromString(@'
Option Explicit

Private Sub UserForm_Initialize()
    Dim ctl As Object, cols() As Long, counts() As Long, pick() As Long, n As Long, m As Long, i As Long, k As Long
    For Each ctl In Me.Controls
        ctl.Font.Name = "Segoe UI": ctl.Font.Size = 9
        If TypeName(ctl) = "CommandButton" Then ctl.Font.Bold = True: ctl.Font.Size = 10
    Next ctl
    Me.lblTitle.Font.Size = 11: Me.lblTitle.Font.Bold = True
    Me.lstCols.Font.Size = 10
    n = FilterChoices(cols, counts)
    m = FilterColumns(pick)
    For i = 1 To n
        Me.lstCols.AddItem gHeaders(cols(i))
        Me.lstCols.List(i - 1, 1) = counts(i) & " values"
        For k = 1 To m
            If pick(k) = cols(i) Then Me.lstCols.Selected(i - 1) = True
        Next k
    Next i
    If n = 0 Then Me.lblMsg.Caption = "No column has 2 to 60 different values."
End Sub

Private Sub btnApply_Click()
    Dim i As Long, n As Long, s As String
    For i = 0 To Me.lstCols.ListCount - 1
        If Me.lstCols.Selected(i) Then
            n = n + 1
            s = s & IIf(n > 1, vbTab, "") & Me.lstCols.List(i, 0)
        End If
    Next i
    If n = 0 Then Me.lblMsg.Caption = "Tick at least one column, or press Automatic.": Exit Sub
    If n > 8 Then Me.lblMsg.Caption = "Tick no more than 8 (" & n & " are ticked).": Exit Sub
    Unload Me
    ApplyFilterChoice s
End Sub

Private Sub btnAuto_Click()
    Unload Me
    ApplyFilterChoice ""
End Sub
'@)

    # ---------------------------------------------------------- Workbook_Open --
    $tw = $proj.VBComponents.Item("ThisWorkbook")
    $tw.CodeModule.AddFromString("Private Sub Workbook_Open()`r`n    modMain.OnOpen`r`nEnd Sub")
}
