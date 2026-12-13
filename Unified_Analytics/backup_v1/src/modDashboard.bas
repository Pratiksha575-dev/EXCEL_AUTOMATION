Attribute VB_Name = "modDashboard"
Option Explicit
'==============================================================================
' modDashboard - STEP 5: auto-built dashboard (KPI cards, insights, charts) from
' the analysis results, plus an optional interactive PivotTable dashboard with
' slicers / timeline. Nothing here depends on specific column names.
'==============================================================================
Private Const NAVY As Long = 6567967      ' RGB(31,56,100)

Private Function Rgbc(ByVal r As Long, ByVal g As Long, ByVal b As Long) As Long
    Rgbc = RGB(r, g, b)
End Function

Public Sub BuildDashboard()
    Dim ws As Worksheet
    If Not HasData() Then Notify "Please load a dataset first (Step 1).", vbExclamation: Exit Sub
    FastOn
    On Error GoTo fail
    EnsureResults
    Trace "dashboard start"
    Set ws = FreshSheet("Dashboard")
    Application.ScreenUpdating = True        ' shapes position reliably with updating on
    ws.Cells.Font.Name = "Segoe UI"
    gDark = (UCase$(CfgGet("DashTheme", "LIGHT")) = "DARK")
    ws.Range("A1:BZ600").Interior.Color = Th("bg")
    DrawSidebar ws, "Dashboard"

    Dim L As Double, W As Double, gap As Double
    L = ws.Columns("A").Width: W = 820: gap = 10
    Dim rowsTxt As String
    rowsTxt = Format$(Val(CfgGet("RowsInSource", CfgGet("EstRows", "0"))), "#,##0")
    DrawHeader ws, L, W, CfgGet("DatasetName") & " analytics", rowsTxt & " rows, " & gNCols & " columns. Generated " & Format$(Now, "dd mmm yyyy, hh:nn")
    AddThemeToggle ws, L + 16 + W - 134
    L = L + 16

    ' ---- four KPI cards --------------------------------------------------------------
    Dim pm As String, kpi As Worksheet, rr As Long, lastK As Long
    Dim cMean As Double, cMed As Double, hasPm As Boolean
    pm = CfgGet("PrimaryMeasure")
    If SheetExists("KPI") And Len(pm) > 0 Then
        Set kpi = ThisWorkbook.Worksheets("KPI")
        lastK = kpi.Cells(kpi.Rows.Count, 1).End(xlUp).Row
        For rr = 5 To lastK
            If StrComp(CStr(kpi.Cells(rr, 1).Value), pm, vbTextCompare) = 0 Then
                cMean = kpi.Cells(rr, 4).Value: cMed = kpi.Cells(rr, 9).Value: hasPm = True
                Exit For
            End If
        Next rr
    End If
    Dim lab(1 To 4) As String, vl(1 To 4) As String, sb(1 To 4) As String, q As Double
    q = Val(CfgGet("Q_Overall", "0"))
    lab(1) = "Total rows": vl(1) = rowsTxt: sb(1) = gNCols & " columns"
    lab(2) = "Data quality": vl(2) = Format$(q, "0.0%"): sb(2) = Format$(Val(CfgGet("TotalMissing", "0")), "#,##0") & " missing cells"
    If hasPm Then
        lab(3) = "Average " & pm: vl(3) = FmtNum(cMean): sb(3) = "median " & FmtNum(cMed)
    Else
        lab(3) = "Measure columns": vl(3) = CStr(CountByRole("Measure")): sb(3) = "set roles on the Schema sheet"
    End If
    lab(4) = "Anomaly rate": vl(4) = "-": sb(4) = "no numeric measure"
    If SheetExists("Anomalies") And hasPm Then
        Dim an As Worksheet: Set an = ThisWorkbook.Worksheets("Anomalies")
        For rr = 5 To 19
            If StrComp(CStr(an.Cells(rr, 1).Value), pm, vbTextCompare) = 0 Then
                vl(4) = Format$(an.Cells(rr, 6).Value, "0.0%"): sb(4) = Format$(an.Cells(rr, 5).Value, "#,##0") & " outlying values"
                Exit For
            End If
        Next rr
    End If
    Dim i As Long, x As Double, kw As Double, s As Shape
    kw = (W - 3 * gap) / 4
    For i = 1 To 4
        x = L + (i - 1) * (kw + gap)
        Set s = AddBox(ws, "kpi_" & i, x, 74, kw, 76, Th("card"), Th("border"))
        Set s = AddBox(ws, "kpibar_" & i, x, 74, kw, 3, ThSeries(i))
        Set s = AddBox(ws, "kpil_" & i, x + 3, 81, kw - 6, 17, Th("card"))
        BoxText s, Left$(lab(i), 32), 9.5, Th("muted"), False, False, 6
        Set s = AddBox(ws, "kpiv_" & i, x + 3, 98, kw - 6, 31, Th("card"))
        BoxText s, vl(i), 20, Th("ink"), True, False, 6
        Set s = AddBox(ws, "kpis_" & i, x + 3, 129, kw - 6, 16, Th("card"))
        BoxText s, sb(i), 9, ThSeries(i), False, False, 6
    Next i

    ' ---- row 1: trend (or distribution) + top categories -----------------------------------
    Dim wL As Double, wR As Double, y As Double, nCharts As Long
    wL = (W - gap) * 0.6: wR = (W - gap) - wL
    Dim hasTrend As Boolean, hasHist As Boolean, nCat As Long, barK As Long, donutK As Long, usedHist As Boolean
    hasTrend = SheetExists("Trend") And CfgGet("TrendRows") <> ""
    hasHist = CfgGet("HistRow") <> ""
    nCat = CfgGetLong("CatCount", 0)
    donutK = PickDonut(nCat)
    barK = 1: If barK = donutK And nCat > 1 Then barK = 2
    y = 162
    If hasTrend Then
        PlaceTrendChart ws, 1, y, L, L, wL, 226, pm: nCharts = nCharts + 1
        HighlightPeak ws
    ElseIf hasHist Then
        PlaceHistChart ws, 1, y, L, L, wL, 226, pm: nCharts = nCharts + 1: usedHist = True
    Else
        PlaceQualityChart ws, 1, y, L, L, wL, 226: nCharts = nCharts + 1
    End If
    If nCat > 0 Then
        PlaceCategoryChart ws, 1, y, L + wL + gap, L, wR, 226, barK: nCharts = nCharts + 1
    ElseIf hasHist And Not usedHist Then
        PlaceHistChart ws, 1, y, L + wL + gap, L, wR, 226, pm: nCharts = nCharts + 1: usedHist = True
    End If

    ' ---- row 2: key insights + share donut -------------------------------------------------
    y = y + 226 + gap
    Dim ins As Collection, t As String, n As Long, ln As String
    Set ins = BuildInsights()
    Set s = AddBox(ws, "insights", L, y, IIf(donutK > 0, wL, W), 178, Th("card"), Th("border"), 8)
    t = "Key insights"
    For i = 2 To ins.Count
        If n >= 5 Then Exit For
        ln = ins(i): If Len(ln) > 150 Then ln = Left$(ln, 147) & "..."
        t = t & vbCr & ChrW(9613) & "  " & ln: n = n + 1
    Next i
    BoxText s, t, 9.5, Th("ink"), False, False, 12, False
    With s.TextFrame2
        .MarginTop = 9
        .TextRange.ParagraphFormat.SpaceAfter = 5
        .TextRange.Paragraphs(1).Font.Size = 11: .TextRange.Paragraphs(1).Font.Bold = msoTrue
        For i = 1 To n
            .TextRange.Paragraphs(i + 1).Characters(1, 1).Font.Fill.ForeColor.RGB = ThSeries(Choose(i, 1, 3, 4, 2, 5))
        Next i
    End With
    If donutK > 0 Then PlaceDonutChart ws, y, L + wL + gap, wR, 178, donutK: nCharts = nCharts + 1

    ' ---- remaining charts in two columns ------------------------------------------------------
    y = y + 178 + gap
    Dim cw As Double, slot As Long
    cw = (W - gap) / 2
    If hasHist And Not usedHist Then slot = slot + 1: PlaceHistChart ws, slot, y, L, L + cw + gap, cw, 220, pm
    If hasTrend Then
        If CfgGet("WeekdayCol") <> "" Then slot = slot + 1: PlaceWeekdayChart ws, slot, y, L, L + cw + gap, cw, 220
        If CfgGet("HasHour") = "Y" Then slot = slot + 1: PlaceHourChart ws, slot, y, L, L + cw + gap, cw, 220
    End If
    For i = 1 To nCat
        If i <> barK And i <> donutK Then
            slot = slot + 1: PlaceCategoryChart ws, slot, y, L, L + cw + gap, cw, 220, i
            Exit For
        End If
    Next i
    slot = slot + 1: PlaceQualityChart ws, slot, y, L, L + cw + gap, cw, 220
    nCharts = nCharts + slot
    Trace "dashboard charts done"

    On Error Resume Next
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ActiveWindow.Zoom = 100
    ActiveWindow.ScrollRow = 1: ActiveWindow.ScrollColumn = 1
    ws.Tab.Color = Th("blue")
    ws.Range("A1").Select
    Trace "dashboard page setup"
    With ws.ChartObjects(ws.ChartObjects.Count)
        ws.PageSetup.PrintArea = ws.Range(ws.Cells(1, 1), ws.Cells(.BottomRightCell.Row + 2, ws.Shapes("hdr_bg").BottomRightCell.Column)).Address
    End With
    Application.PrintCommunication = False
    With ws.PageSetup
        .Orientation = xlLandscape: .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = 1
        .LeftMargin = Application.InchesToPoints(0.2): .RightMargin = Application.InchesToPoints(0.2)
        .TopMargin = Application.InchesToPoints(0.2): .BottomMargin = Application.InchesToPoints(0.2)
        .HeaderMargin = 0: .FooterMargin = 0
        .CenterHorizontally = True: .CenterVertically = True
    End With
    Application.PrintCommunication = True
    On Error GoTo 0
    Trace "dashboard finished"
    gDark = False
    FastOff
    LogMsg "Dashboard built with " & nCharts & " charts"
    Notify "Dashboard created (" & nCharts & " charts)."
    Exit Sub
fail:
    Dim m As String: m = Err.Description
    On Error GoTo -1
    On Error Resume Next
    gDark = False
    Application.PrintCommunication = True
    FastOff
    Notify "Dashboard failed: " & m, vbCritical
End Sub

' The light / dark switch beside the "Run full analysis" button
Private Sub AddThemeToggle(ByVal ws As Worksheet, ByVal runLeft As Double)
    Dim s As Shape
    ws.Shapes("hdr_title").Width = ws.Shapes("hdr_title").Width - 122
    ws.Shapes("hdr_sub").Width = ws.Shapes("hdr_sub").Width - 122
    Set s = AddBox(ws, "hdr_theme", runLeft - 122, 16, 112, 29, Th("card"), IIf(gDark, Th("muted"), Th("border")), 6, "modMain.CmdToggleTheme")
    BoxText s, IIf(gDark, "Light mode", "Dark mode"), 10.5, Th("ink"), False, True, 4
End Sub

' Re-runs analysis / profile when they are missing or older than the current settings
Public Sub EnsureResults()
    Dim sv As Boolean
    sv = gQuiet: gQuiet = True
    If Not SheetExists("KPI") Or CfgGet("AnaSig") <> AnaSig() Then RunAnalysis
    If Not SheetExists("Profile") Or CfgGet("ProfSig") <> ProfSig() Then RunProfile
    gQuiet = sv
End Sub

' Prefer a category with few values where no single value swamps the rest
Private Function PickDonut(ByVal nCat As Long) As Long
    Dim k As Long, st As Long, en As Long, best As Long, bestScore As Double, score As Double
    Dim cat As Worksheet, r As Long, tot As Double, mx As Double
    If nCat = 0 Then Exit Function
    Set cat = ThisWorkbook.Worksheets("Category")
    bestScore = 1E+99
    For k = 1 To nCat
        st = CLng(CfgGet("CatStart" & k, "0")): en = CLng(CfgGet("CatEnd" & k, "0"))
        If st > 0 And en > st Then
            tot = 0: mx = 0
            For r = st To en
                tot = tot + cat.Cells(r, 2).Value
                If cat.Cells(r, 2).Value > mx Then mx = cat.Cells(r, 2).Value
            Next r
            If CStr(cat.Cells(en + 1, 1).Value) = "(all other values)" Then tot = tot + cat.Cells(en + 1, 2).Value
            score = en - st + 1
            If SafeDiv(mx, tot) > 0.95 Then score = score + 1000
            If score < bestScore Then bestScore = score: best = k
        End If
    Next k
    PickDonut = best
End Function

Private Sub PlaceDonutChart(ByVal ws As Worksheet, ByVal top As Double, ByVal leftX As Double, ByVal cw As Double, ByVal chh As Double, ByVal k As Long)
    Dim cat As Worksheet, st As Long, en As Long, r As Long, n As Long, i As Long
    Dim labels() As String, vals() As Double, other As Double, nm As String
    Set cat = ThisWorkbook.Worksheets("Category")
    st = CLng(CfgGet("CatStart" & k, "0")): en = CLng(CfgGet("CatEnd" & k, "0"))
    nm = Split(CStr(cat.Cells(st - 2, 1).Value), "  (")(0)
    n = en - st + 1: If n > 4 Then n = 4
    For r = st + n To en: other = other + cat.Cells(r, 2).Value: Next r
    If CStr(cat.Cells(en + 1, 1).Value) = "(all other values)" Then other = other + cat.Cells(en + 1, 2).Value
    ReDim labels(0 To n - IIf(other > 0, 0, 1))
    ReDim vals(0 To n - IIf(other > 0, 0, 1))
    Dim tot As Double
    For i = 0 To n - 1
        labels(i) = Left$(CStr(cat.Cells(st + i, 1).Value), 18): vals(i) = cat.Cells(st + i, 2).Value: tot = tot + vals(i)
    Next i
    If other > 0 Then labels(n) = "Other": vals(n) = other: tot = tot + other
    For i = 0 To UBound(labels)
        labels(i) = labels(i) & "  " & IIf(vals(i) > 0 And SafeDiv(vals(i), tot) < 0.01, "<1%", Format$(SafeDiv(vals(i), tot), "0%"))
    Next i
    Dim ch As Chart
    Set ch = NewChart(ws, 1, top, leftX, leftX, cw, chh, xlDoughnut, "Share by " & nm)
    With ch.SeriesCollection.NewSeries
        .Name = "Records": .Values = vals: .XValues = labels
    End With
    On Error Resume Next
    Dim clr As Variant: clr = Array("blue", "amber", "teal", "coral", "soft")
    For i = 0 To UBound(labels)
        ch.SeriesCollection(1).Points(i + 1).Format.Fill.ForeColor.RGB = Th(CStr(clr(i)))
        ch.SeriesCollection(1).Points(i + 1).Format.Line.ForeColor.RGB = Th("card")
    Next i
    ch.ChartGroups(1).DoughnutHoleSize = 68
    ch.HasLegend = True
    ch.Legend.Position = xlLegendPositionRight
    ch.Legend.Font.Size = 9
    ch.Legend.Font.Color = Th("muted")
End Sub

' Colour the busiest period coral
Private Sub HighlightPeak(ByVal ws As Worksheet)
    Dim t As Worksheet, nb As Long, r As Long, mx As Double, pk As Long
    On Error Resume Next
    Set t = ThisWorkbook.Worksheets("Trend")
    nb = CLng(CfgGet("TrendRows"))
    For r = 1 To nb
        If t.Cells(4 + r, 2).Value > mx Then mx = t.Cells(4 + r, 2).Value: pk = r
    Next r
    If pk > 0 And ws.ChartObjects.Count > 0 Then
        ws.ChartObjects(ws.ChartObjects.Count).Chart.SeriesCollection(1).Points(pk).Format.Fill.ForeColor.RGB = Th("coral")
    End If
End Sub

' Places every available analysis chart on ws in a 2-column grid. Returns the number of charts.
Public Function AddCharts(ByVal ws As Worksheet, ByVal top As Double, ByVal leftA As Double, ByVal leftB As Double, _
                          ByVal cw As Double, ByVal chh As Double) As Long
    Dim slot As Long, k As Long, nCat As Long, pm As String
    pm = CfgGet("PrimaryMeasure")
    If SheetExists("Trend") And CfgGet("TrendRows") <> "" Then
        slot = slot + 1: PlaceTrendChart ws, slot, top, leftA, leftB, cw, chh, pm
    End If
    nCat = CfgGetLong("CatCount", 0)
    For k = 1 To nCat
        If k > 2 Then Exit For
        slot = slot + 1
        PlaceCategoryChart ws, slot, top, leftA, leftB, cw, chh, k
    Next k
    If SheetExists("Trend") And CfgGet("WeekdayCol") <> "" Then
        slot = slot + 1: PlaceWeekdayChart ws, slot, top, leftA, leftB, cw, chh
        If CfgGet("HasHour") = "Y" Then slot = slot + 1: PlaceHourChart ws, slot, top, leftA, leftB, cw, chh
    End If
    If CfgGet("HistRow") <> "" Then slot = slot + 1: PlaceHistChart ws, slot, top, leftA, leftB, cw, chh, pm
    slot = slot + 1: PlaceQualityChart ws, slot, top, leftA, leftB, cw, chh
    AddCharts = slot
End Function

Public Function FmtNum(ByVal v As Double) As String
    Dim a As Double: a = Abs(v)
    If a >= 1000000000# Then
        FmtNum = Format$(v / 1000000000#, "0.00") & "B"
    ElseIf a >= 1000000# Then
        FmtNum = Format$(v / 1000000#, "0.00") & "M"
    ElseIf a >= 10000 Then
        FmtNum = Format$(v / 1000#, "0.0") & "K"
    ElseIf a >= 100 Then
        FmtNum = Format$(v, "#,##0")
    Else
        FmtNum = Format$(v, "0.00")
    End If
End Function

'------------------------------------------------------------------- insights --
Public Function BuildInsights() As Collection
    Dim c As New Collection, s As String
    Dim ws As Worksheet, r As Long, lastR As Long, best As Double, bestName As String

    c.Add "Dataset has " & Format$(Val(CfgGet("RowsInSource", CfgGet("EstRows", "0"))), "#,##0") & " rows and " & gNCols & _
          " columns; overall data-quality score is " & Format$(Val(CfgGet("Q_Overall", "0")), "0.0%") & "."

    If SheetExists("Profile") Then
        Set ws = ThisWorkbook.Worksheets("Profile")
        lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        best = -1
        For r = 13 To lastR
            If Val(CStr(ws.Cells(r, 6).Value)) > best Then best = ws.Cells(r, 6).Value: bestName = CStr(ws.Cells(r, 1).Value)
        Next r
        If best > 0 Then
            c.Add "Most incomplete column: '" & bestName & "' (" & Format$(best, "0.0%") & " missing). Total missing cells: " & Format$(Val(CfgGet("TotalMissing", "0")), "#,##0") & "."
        ElseIf lastR >= 13 Then
            c.Add "No missing values were found in any profiled column."
        End If
    End If

    If SheetExists("Category") And CfgGetLong("CatCount", 0) > 0 Then
        Set ws = ThisWorkbook.Worksheets("Category")
        Dim k As Long, st As Long
        For k = 1 To CfgGetLong("CatCount", 0)
            If k > 2 Then Exit For
            st = CLng(CfgGet("CatStart" & k, "0"))
            If st > 0 Then
                c.Add "In '" & Replace(Split(CStr(ws.Cells(st - 2, 1).Value), "  (")(0), "'", "") & "', the most frequent value is '" & CStr(ws.Cells(st, 1).Value) & _
                      "' (" & Format$(ws.Cells(st, 3).Value, "0.0%") & " of records)."
            End If
        Next k
    End If

    If SheetExists("KPI") And Len(CfgGet("PrimaryMeasure")) > 0 Then
        Set ws = ThisWorkbook.Worksheets("KPI")
        lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        For r = 5 To lastR
            If StrComp(CStr(ws.Cells(r, 1).Value), CfgGet("PrimaryMeasure"), vbTextCompare) = 0 Then
                Dim mean As Double, med As Double
                mean = ws.Cells(r, 4).Value: med = ws.Cells(r, 9).Value
                s = "'" & CfgGet("PrimaryMeasure") & "' averages " & FmtNum(mean) & " (median " & FmtNum(med) & ")"
                If med <> 0 Then
                    If mean > med * 1.2 Then
                        s = s & " - right-skewed: a few large values pull the mean above the median."
                    ElseIf mean < med * 0.8 Then
                        s = s & " - left-skewed: a few small values pull the mean below the median."
                    Else
                        s = s & " - fairly symmetric distribution."
                    End If
                End If
                c.Add s
                Exit For
            End If
        Next r
    End If

    If SheetExists("Correlation") Then
        Set ws = ThisWorkbook.Worksheets("Correlation")
        Dim n As Long, j As Long, v As Double, bj As Long, bk As Long
        n = ws.Cells(3, ws.Columns.Count).End(xlToLeft).Column - 1
        best = 0
        For j = 1 To n - 1
            For k = j + 1 To n
                If IsNumeric(ws.Cells(3 + j, 1 + k).Value) Then
                    v = ws.Cells(3 + j, 1 + k).Value
                    If Abs(v) > Abs(best) Then best = v: bj = j: bk = k
                End If
            Next k
        Next j
        If bj > 0 And Abs(best) >= 0.5 Then
            c.Add "Strongest relationship: '" & ws.Cells(3, 1 + bj).Value & "' vs '" & ws.Cells(3, 1 + bk).Value & "' (r = " & Format$(best, "0.00") & ", " & IIf(best > 0, "move together", "move in opposite directions") & ")."
        End If
    End If

    If SheetExists("Trend") And CfgGet("TrendRows") <> "" Then
        Set ws = ThisWorkbook.Worksheets("Trend")
        Dim nb As Long: nb = CLng(CfgGet("TrendRows"))
        If nb >= 2 Then
            Dim pk As Long, mx As Double
            For r = 5 To 4 + nb
                If ws.Cells(r, 2).Value > mx Then mx = ws.Cells(r, 2).Value: pk = r
            Next r
            Dim lbl As String
            Select Case CfgGet("TrendGran")
                Case "Day": lbl = Format$(ws.Cells(pk, 1).Value, "dd mmm yyyy")
                Case "Month": lbl = Format$(ws.Cells(pk, 1).Value, "mmm yyyy")
                Case Else: lbl = Format$(ws.Cells(pk, 1).Value, "yyyy")
            End Select
            c.Add "Activity peaks " & IIf(CfgGet("TrendGran") = "Day", "on ", "in ") & lbl & " with " & Format$(mx, "#,##0") & " records (" & GranWord(CfgGet("TrendGran")) & " view over " & nb & " periods)."
        End If
    End If

    If SheetExists("Anomalies") And CfgGetLong("CatCount", -1) >= -1 Then
        Set ws = ThisWorkbook.Worksheets("Anomalies")
        best = 0: bestName = ""
        For r = 5 To 20
            If IsNumeric(ws.Cells(r, 6).Value) And Len(CStr(ws.Cells(r, 1).Value)) > 0 Then
                If ws.Cells(r, 6).Value > best Then best = ws.Cells(r, 6).Value: bestName = CStr(ws.Cells(r, 1).Value)
            End If
        Next r
        If best > 0 Then c.Add "'" & bestName & "' has the most outliers: " & Format$(best, "0.0%") & " of values fall outside the IQR fences - review the Anomalies sheet."
    End If
    Set BuildInsights = c
End Function

'------------------------------------------------------------------- charts -----
Private Function NewChart(ByVal ws As Worksheet, ByVal slot As Long, ByVal top As Double, ByVal leftA As Double, ByVal leftB As Double, _
                          ByVal cw As Double, ByVal chh As Double, ByVal ctype As Long, ByVal title As String) As Chart
    Dim co As ChartObject, row As Long, col As Long, L As Double, T As Double
    Trace "chart " & ws.Name & ": " & title
    row = (slot - 1) \ 2: col = (slot - 1) Mod 2
    L = IIf(col = 0, leftA, leftB): T = top + row * (chh + 14)
    Set co = ws.ChartObjects.Add(L, T, cw, chh)
    co.Placement = xlMove
    With co.Chart
        .ChartType = ctype
        Do While .SeriesCollection.Count > 0: .SeriesCollection(1).Delete: Loop
    End With
    StyleChartCard co.Chart, title
    Set NewChart = co.Chart
End Function

Private Sub PlaceTrendChart(ByVal ws As Worksheet, ByVal slot As Long, ByVal top As Double, ByVal la As Double, ByVal lb As Double, _
                            ByVal cw As Double, ByVal chh As Double, ByVal pm As String)
    Dim t As Worksheet, nb As Long, mc As Long, c As Long, lastC As Long
    Set t = ThisWorkbook.Worksheets("Trend")
    nb = CLng(CfgGet("TrendRows"))
    Dim ch As Chart
    Set ch = NewChart(ws, slot, top, la, lb, cw, chh, xlColumnClustered, "Records over time (" & GranWord(CfgGet("TrendGran")) & ")")
    With ch.SeriesCollection.NewSeries
        .Name = "Records": .Values = t.Range(t.Cells(5, 2), t.Cells(4 + nb, 2)): .XValues = t.Range(t.Cells(5, 1), t.Cells(4 + nb, 1))
        .Format.Fill.ForeColor.RGB = Th("blue")
    End With
    lastC = CLng(CfgGet("TrendCols"))
    mc = 0
    For c = 3 To lastC - 1
        If StrComp(CStr(t.Cells(4, c).Value), "Mean " & pm, vbTextCompare) = 0 Then mc = c
    Next c
    If mc = 0 And lastC > 3 Then mc = 3
    If mc > 0 Then
        With ch.SeriesCollection.NewSeries
            .Name = CStr(t.Cells(4, mc).Value): .Values = t.Range(t.Cells(5, mc), t.Cells(4 + nb, mc)): .XValues = t.Range(t.Cells(5, 1), t.Cells(4 + nb, 1))
            .ChartType = xlLine: .AxisGroup = xlSecondary
            .Format.Line.ForeColor.RGB = Th("amber"): .Format.Line.Weight = 2.5
        End With
        ch.HasLegend = True: ch.Legend.Position = xlLegendPositionBottom
        On Error Resume Next
        ch.Legend.Font.Color = Th("muted")
        ch.Axes(xlValue, xlSecondary).TickLabels.Font.Color = Th("muted")
        ch.Axes(xlValue, xlSecondary).Format.Line.Visible = msoFalse
        On Error GoTo 0
    End If
    On Error Resume Next
    StyleAxes ch
    ch.Axes(xlCategory).CategoryType = xlCategoryScale
    Select Case CfgGet("TrendGran")
        Case "Day": ch.Axes(xlCategory).TickLabels.NumberFormat = "dd mmm"
        Case "Month": ch.Axes(xlCategory).TickLabels.NumberFormat = "mmm yy"
        Case Else: ch.Axes(xlCategory).TickLabels.NumberFormat = "yyyy"
    End Select
    ch.Axes(xlValue).TickLabels.NumberFormat = "#,##0"
    ch.Axes(xlValue).MajorGridlines.Format.Line.ForeColor.RGB = Th("grid")
End Sub

Private Sub PlaceCategoryChart(ByVal ws As Worksheet, ByVal slot As Long, ByVal top As Double, ByVal la As Double, ByVal lb As Double, _
                               ByVal cw As Double, ByVal chh As Double, ByVal k As Long)
    Dim cat As Worksheet, st As Long, en As Long, nm As String
    Set cat = ThisWorkbook.Worksheets("Category")
    st = CLng(CfgGet("CatStart" & k, "0")): en = CLng(CfgGet("CatEnd" & k, "0"))
    If st = 0 Or en < st Then Exit Sub
    If en > st + 9 Then en = st + 9
    nm = Split(CStr(cat.Cells(st - 2, 1).Value), "  (")(0)
    Dim ch As Chart
    Set ch = NewChart(ws, slot, top, la, lb, cw, chh, xlBarClustered, "Top values: " & nm)
    With ch.SeriesCollection.NewSeries
        .Name = "Records": .Values = cat.Range(cat.Cells(st, 2), cat.Cells(en, 2)): .XValues = cat.Range(cat.Cells(st, 1), cat.Cells(en, 1))
        .Format.Fill.ForeColor.RGB = IIf(k = 1, Th("teal"), Th("violet"))
        .HasDataLabels = True
        .DataLabels.NumberFormat = "#,##0": .DataLabels.Font.Size = 8
    End With
    On Error Resume Next
    StyleAxes ch
    ch.Axes(xlCategory).ReversePlotOrder = True
    ch.Axes(xlValue).TickLabels.NumberFormat = "#,##0"
    ch.ChartGroups(1).GapWidth = 60
End Sub

Private Sub PlaceWeekdayChart(ByVal ws As Worksheet, ByVal slot As Long, ByVal top As Double, ByVal la As Double, ByVal lb As Double, _
                              ByVal cw As Double, ByVal chh As Double)
    Dim t As Worksheet, wc As Long
    Set t = ThisWorkbook.Worksheets("Trend")
    wc = CLng(CfgGet("WeekdayCol"))
    Dim ch As Chart
    Set ch = NewChart(ws, slot, top, la, lb, cw, chh, xlColumnClustered, "Records by weekday")
    With ch.SeriesCollection.NewSeries
        .Name = "Records": .Values = t.Range(t.Cells(5, wc + 1), t.Cells(11, wc + 1)): .XValues = t.Range(t.Cells(5, wc), t.Cells(11, wc))
        .Format.Fill.ForeColor.RGB = Th("amber")
    End With
    On Error Resume Next
    StyleAxes ch
    ch.Axes(xlValue).TickLabels.NumberFormat = "#,##0"
    ch.ChartGroups(1).GapWidth = 50
End Sub

Private Sub PlaceHourChart(ByVal ws As Worksheet, ByVal slot As Long, ByVal top As Double, ByVal la As Double, ByVal lb As Double, _
                           ByVal cw As Double, ByVal chh As Double)
    Dim t As Worksheet, wc As Long
    Set t = ThisWorkbook.Worksheets("Trend")
    wc = CLng(CfgGet("WeekdayCol"))
    Dim ch As Chart
    Set ch = NewChart(ws, slot, top, la, lb, cw, chh, xlLine, "Records by hour of day")
    With ch.SeriesCollection.NewSeries
        .Name = "Records": .Values = t.Range(t.Cells(15, wc + 1), t.Cells(38, wc + 1)): .XValues = t.Range(t.Cells(15, wc), t.Cells(38, wc))
        .Format.Line.ForeColor.RGB = Th("rose"): .Format.Line.Weight = 3
    End With
    On Error Resume Next
    StyleAxes ch
    ch.Axes(xlValue).TickLabels.NumberFormat = "#,##0"
End Sub

Private Sub PlaceHistChart(ByVal ws As Worksheet, ByVal slot As Long, ByVal top As Double, ByVal la As Double, ByVal lb As Double, _
                           ByVal cw As Double, ByVal chh As Double, ByVal pm As String)
    Dim k As Worksheet, hr As Long
    Set k = ThisWorkbook.Worksheets("KPI")
    hr = CLng(CfgGet("HistRow"))
    Dim ch As Chart
    Set ch = NewChart(ws, slot, top, la, lb, cw, chh, xlColumnClustered, "Distribution of " & pm)
    With ch.SeriesCollection.NewSeries
        .Name = "Share": .Values = k.Range(k.Cells(hr + 1, 2), k.Cells(hr + 20, 2)): .XValues = k.Range(k.Cells(hr + 1, 1), k.Cells(hr + 20, 1))
        .Format.Fill.ForeColor.RGB = Th("violet")
    End With
    On Error Resume Next
    StyleAxes ch
    ch.ChartGroups(1).GapWidth = 8
    ch.Axes(xlValue).TickLabels.NumberFormat = "0%"
    ch.Axes(xlCategory).TickLabels.Font.Size = 7
    ch.Axes(xlCategory).TickLabelSpacing = 4
End Sub

Private Sub PlaceQualityChart(ByVal ws As Worksheet, ByVal slot As Long, ByVal top As Double, ByVal la As Double, ByVal lb As Double, _
                              ByVal cw As Double, ByVal chh As Double)
    Dim p As Worksheet
    If Not SheetExists("Profile") Then Exit Sub
    Set p = ThisWorkbook.Worksheets("Profile")
    Dim ch As Chart
    Set ch = NewChart(ws, slot, top, la, lb, cw, chh, xlBarClustered, "Data quality dimensions")
    With ch.SeriesCollection.NewSeries
        Dim r As Long, n As Long, vals() As Double, labs() As String
        For r = 5 To 8
            If VarType(p.Cells(r, 2).Value) = vbDouble Then
                ReDim Preserve vals(0 To n): ReDim Preserve labs(0 To n)
                vals(n) = p.Cells(r, 2).Value: labs(n) = CStr(p.Cells(r, 1).Value): n = n + 1
            End If
        Next r
        .Name = "Score": .Values = vals: .XValues = labs
        .Format.Fill.ForeColor.RGB = Th("teal")
        .HasDataLabels = True: .DataLabels.NumberFormat = "0.0%"
        .DataLabels.Position = xlLabelPositionInsideEnd: .DataLabels.Font.Color = RGB(255, 255, 255): .DataLabels.Font.Bold = True
    End With
    On Error Resume Next
    StyleAxes ch
    ch.Axes(xlValue).MinimumScale = 0: ch.Axes(xlValue).MaximumScale = 1
    ch.Axes(xlValue).TickLabels.NumberFormat = "0%"
    ch.Axes(xlCategory).ReversePlotOrder = True
    ch.Axes(xlCategory).TickLabels.Font.Size = 8
    ch.ChartGroups(1).GapWidth = 60
End Sub

'==============================================================================
' Interactive PivotTable dashboard with slicers + timeline (needs Data sheet)
'==============================================================================
Public Sub BuildPivotDashboard()
    If Not HasData() Then Notify "Please load a dataset first (Step 1).", vbExclamation: Exit Sub
    If Not EnsureData() Then Exit Sub
    Dim wsD As Worksheet, ws As Worksheet, pc As PivotCache, pt As PivotTable
    Dim srcName As String, lastR As Long, lastC As Long, c As Long
    FastOn
    On Error GoTo fail
    srcName = IIf(SheetExists("Clean"), "Clean", "Data")
    Set wsD = ThisWorkbook.Worksheets(srcName)
    lastR = LastUsedRow(wsD): lastC = gNCols
    DeleteSheetIfExists "PivotDash"
    Set ws = GetSheet("PivotDash")
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ws.Range("A1").Value = "Interactive Pivot Dashboard (" & srcName & " sheet)"
    StyleTitle ws.Range("A1"), 18
    ws.Range("A2").Value = "Use the slicers / timeline to filter. Drag fields in the PivotTable Fields pane to explore any combination."
    ws.Range("A1:T2").Interior.Color = Th("navy")
    ws.Range("A1").Font.Color = RGB(255, 255, 255)
    ws.Range("A2").Font.Color = Th("side")
    ws.Rows(1).RowHeight = 30

    Set pc = ThisWorkbook.PivotCaches.Create(xlDatabase, wsD.Range(wsD.Cells(1, 1), wsD.Cells(lastR, lastC)))
    Dim catIdx As Long, measIdx As Long, dateIdx As Long
    catIdx = ColIndexByRole("Category", 1): measIdx = ColIndexByName(CfgGet("PrimaryMeasure"))
    If measIdx = 0 Then measIdx = ColIndexByRole("Measure", 1)
    dateIdx = ColIndexByRole("Date", 1)
    Set pt = pc.CreatePivotTable(ws.Range("B24"), "ptMain")
    pt.ManualUpdate = True
    If catIdx > 0 Then
        With pt.PivotFields(gHeaders(catIdx))
            .Orientation = xlRowField
            .Position = 1
        End With
    End If
    ' count a column that has no blanks, otherwise "Records" would come out short
    Dim cntIdx As Long, blanks As Double, fewest As Double, recName As String
    fewest = 1E+99
    For c = 1 To gNCols
        blanks = Application.WorksheetFunction.CountBlank(wsD.Range(wsD.Cells(2, c), wsD.Cells(lastR, c)))
        If blanks < fewest Then fewest = blanks: cntIdx = c
        If blanks = 0 Then Exit For
    Next c
    recName = "Records": If ColIndexByName(recName) > 0 Then recName = "Record count"
    pt.AddDataField pt.PivotFields(gHeaders(cntIdx)), recName, xlCount
    If measIdx > 0 Then
        pt.AddDataField pt.PivotFields(gHeaders(measIdx)), "Average " & gHeaders(measIdx), xlAverage
        pt.DataFields("Average " & gHeaders(measIdx)).NumberFormat = "#,##0.00"
    End If
    pt.DataFields(recName).NumberFormat = "#,##0"
    pt.TableStyle2 = "PivotStyleMedium2"
    pt.ManualUpdate = False
    If catIdx > 0 Then
        On Error Resume Next
        pt.PivotFields(gHeaders(catIdx)).AutoSort xlDescending, recName
        pt.PivotFields(gHeaders(catIdx)).AutoShow xlAutomatic, xlTop, 12, recName
        On Error GoTo fail
    End If
    pt.RefreshTable
    Trace "pivot rows=" & pt.RowFields.Count & " range=" & pt.TableRange1.Address & " cat=" & catIdx & " " & gHeaders(catIdx)

    ' pivot chart
    Dim co As ChartObject
    Set co = ws.ChartObjects.Add(ws.Range("B5").Left, ws.Range("B5").Top, 520, 270)
    co.Chart.SetSourceData pt.TableRange1
    co.Chart.ChartType = xlColumnClustered
    co.Chart.HasTitle = True: co.Chart.ChartTitle.Text = "Records by " & IIf(catIdx > 0, gHeaders(catIdx), "all")

    ' slicers: up to 3 category fields
    Dim sc As SlicerCache, n As Long, k As Long, leftPos As Double
    leftPos = ws.Range("L5").Left
    For k = 1 To 6
        c = ColIndexByRole("Category", k)
        If c = 0 Then Exit For
        If n >= 3 Then Exit For
        Dim nm As String: nm = gHeaders(c)
        Dim dc As Long
        On Error Resume Next
        Set sc = Nothing
        Set sc = ThisWorkbook.SlicerCaches.Add2(pt, nm)
        If Not sc Is Nothing Then
            sc.Slicers.Add ws, , "sl_" & n, nm, ws.Range("L5").Top, leftPos + n * 150, 140, 270
            n = n + 1
        End If
        On Error GoTo fail
    Next k
    Trace "after slicers range=" & pt.TableRange1.Address
    ' timeline
    If dateIdx > 0 Then
        On Error Resume Next
        Dim tc As SlicerCache
        Set tc = ThisWorkbook.SlicerCaches.Add2(pt, gHeaders(dateIdx), , xlTimeline)
        If Not tc Is Nothing Then tc.Slicers.Add ws, , "tl_date", gHeaders(dateIdx), ws.Range("B1").Top + 330, ws.Range("B1").Left, 520, 120
        On Error GoTo fail
    End If
    FastOff
    LogMsg "Pivot dashboard built (" & n & " slicers)"
    If Not gSilent Then Notify "Interactive pivot dashboard created with " & n & " slicer(s)."
    Exit Sub
fail:
    Dim m As String: m = Err.Description
    On Error GoTo -1
    On Error Resume Next
    FastOff
    Notify "Pivot dashboard failed: " & m, vbCritical
End Sub
