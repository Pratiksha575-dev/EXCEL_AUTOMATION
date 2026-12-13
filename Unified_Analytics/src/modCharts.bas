Attribute VB_Name = "modCharts"
Option Explicit
'==============================================================================
' modCharts - chart catalogue shared by the Dashboard and the Report, plus the
' "chart type" drop-downs. Every chart has a key; its data (unfiltered) is kept
' on the hidden ChartData sheet and its chosen type in Config (CT_<key>).
'
' ChartData layout, two columns per chart: row 1 key, 2 title, 3 default type,
' 4 colour, 5 number format, 6 section (P = snapshot of a pivot chart, A =
' analysis chart), 7 number of points, rows 8+ label / value.
'==============================================================================
Private Const TYPE_LIST As String = "Column,Bar,Line,Area,Pie,Doughnut"
Private Const FIRST_ROW As Long = 8

'---------------------------------------------------------------- chart data ---
Public Sub ChartDataReset()
    Dim ws As Worksheet, cur As Object
    If Not SheetExists("ChartData") Then
        Set cur = ActiveSheet
        Set ws = GetSheet("ChartData")
        cur.Activate
        ws.Visible = xlSheetHidden
    End If
    ThisWorkbook.Worksheets("ChartData").Cells.Clear
End Sub

Public Function ChartCount() As Long
    Dim ws As Worksheet, n As Long
    If Not SheetExists("ChartData") Then Exit Function
    Set ws = ThisWorkbook.Worksheets("ChartData")
    Do While Len(CStr(ws.Cells(1, 2 * n + 1).Value)) > 0
        n = n + 1
    Loop
    ChartCount = n
End Function

Private Function ChartIndex(ByVal key As String) As Long
    Dim i As Long
    For i = 1 To ChartCount()
        If CStr(ThisWorkbook.Worksheets("ChartData").Cells(1, 2 * i - 1).Value) = key Then ChartIndex = i: Exit Function
    Next i
End Function

Public Function ChartInfo(ByVal i As Long, ByVal row As Long) As String
    ChartInfo = CStr(ThisWorkbook.Worksheets("ChartData").Cells(row, 2 * i - 1).Value)
End Function

' labels and vals are 1-based arrays of n points
Public Sub ChartDataAdd(ByVal key As String, ByVal title As String, ByVal defType As String, ByVal clr As String, _
                        ByVal numFmt As String, ByVal section As String, ByRef labels() As String, ByRef vals() As Double, ByVal n As Long)
    Dim ws As Worksheet, c As Long, i As Long, outv() As Variant
    If n < 1 Then Exit Sub
    Set ws = ThisWorkbook.Worksheets("ChartData")
    c = 2 * ChartCount() + 1
    ws.Range(ws.Cells(1, c), ws.Cells(7, c)).NumberFormat = "@"
    ws.Cells(1, c).Value = key
    ws.Cells(2, c).Value = title
    ws.Cells(3, c).Value = defType
    ws.Cells(4, c).Value = clr
    ws.Cells(5, c).Value = numFmt
    ws.Cells(6, c).Value = section
    ws.Cells(7, c).Value = CStr(n)
    ReDim outv(1 To n, 1 To 2)
    For i = 1 To n
        outv(i, 1) = labels(i): outv(i, 2) = vals(i)
    Next i
    ws.Range(ws.Cells(FIRST_ROW, c), ws.Cells(FIRST_ROW + n - 1, c)).NumberFormat = "@"
    ws.Range(ws.Cells(FIRST_ROW, c), ws.Cells(FIRST_ROW + n - 1, c + 1)).Value = outv
End Sub

'------------------------------------------------------------------- creating ---
' An ordinary chart drawn from ChartData entry i
Public Function MakeDataChart(ByVal ws As Worksheet, ByVal i As Long, ByVal L As Double, ByVal T As Double, _
                              ByVal W As Double, ByVal H As Double) As ChartObject
    Dim d As Worksheet, co As ChartObject, c As Long, n As Long
    Set d = ThisWorkbook.Worksheets("ChartData")
    c = 2 * i - 1
    n = CLng(Val(ChartInfo(i, 7)))
    Trace "chart " & ws.Name & ": " & ChartInfo(i, 2)
    Set co = ws.ChartObjects.Add(L, T, W, H)
    co.Name = "ch_" & ChartInfo(i, 1)
    co.Placement = xlMove
    With co.Chart
        Do While .SeriesCollection.Count > 0: .SeriesCollection(1).Delete: Loop
        With .SeriesCollection.NewSeries
            .Name = ChartInfo(i, 2)
            .Values = d.Range(d.Cells(FIRST_ROW, c + 1), d.Cells(FIRST_ROW + n - 1, c + 1))
            .XValues = d.Range(d.Cells(FIRST_ROW, c), d.Cells(FIRST_ROW + n - 1, c))
        End With
    End With
    StyleChartCard co.Chart, ChartInfo(i, 2)
    ApplyType co.Chart, EffectiveType(ChartInfo(i, 1), ChartInfo(i, 3)), ChartInfo(i, 4), ChartInfo(i, 5)
    AddTypePicker ws, co, EffectiveType(ChartInfo(i, 1), ChartInfo(i, 3))
    Set MakeDataChart = co
End Function

' Every chart of the catalogue on ws in two columns (used by the report). Returns the number of charts.
Public Function AddCharts(ByVal ws As Worksheet, ByVal top As Double, ByVal leftA As Double, ByVal leftB As Double, _
                          ByVal cw As Double, ByVal chh As Double) As Long
    Dim i As Long, n As Long
    n = ChartCount()
    For i = 1 To n
        MakeDataChart ws, i, IIf((i - 1) Mod 2 = 0, leftA, leftB), top + ((i - 1) \ 2) * (chh + 14), cw, chh
    Next i
    AddCharts = n
End Function

'----------------------------------------------------------------------- types ---
Public Function EffectiveType(ByVal key As String, ByVal defType As String) As String
    Dim t As String
    t = CfgGet("CT_" & key)
    If Len(t) = 0 Then t = CfgGet("CT_ALL")
    If Len(t) = 0 Or t = "Default" Then t = defType
    EffectiveType = t
End Function

Private Function SliceColor(ByVal i As Long) As Long
    Dim a As Variant
    a = Array("blue", "amber", "teal", "coral", "violet", "sky", "soft", "navy2")
    SliceColor = Th(CStr(a((i - 1) Mod 8)))
End Function

Public Sub ApplyType(ByVal ch As Chart, ByVal typ As String, ByVal clrName As String, ByVal fmtIn As String)
    Dim s As Series, n As Long, i As Long, clr As Long, numFmt As String
    numFmt = fmtIn
    On Error Resume Next
    Select Case typ
        Case "Bar": ch.ChartType = xlBarClustered
        Case "Line": ch.ChartType = xlLineMarkers
        Case "Area": ch.ChartType = xlArea
        Case "Pie": ch.ChartType = xlPie
        Case "Doughnut": ch.ChartType = xlDoughnut
        Case Else: ch.ChartType = xlColumnClustered
    End Select
    Set s = ch.SeriesCollection(1)
    If s Is Nothing Then Exit Sub
    s.ClearFormats
    s.HasDataLabels = False
    n = UBound(s.Values) - LBound(s.Values) + 1
    clr = Th(clrName)
    If typ = "Pie" Or typ = "Doughnut" Then
        For i = 1 To IIf(n > 60, 60, n)
            s.Points(i).Format.Fill.ForeColor.RGB = SliceColor(i)
            s.Points(i).Format.Line.ForeColor.RGB = Th("card")
        Next i
        If typ = "Doughnut" Then ch.ChartGroups(1).DoughnutHoleSize = 58
        ch.HasLegend = (n <= 15)
        ch.Legend.Position = xlLegendPositionRight
        ch.Legend.Font.Size = 9
        ch.Legend.Font.Color = Th("muted")
        If n <= 8 Then
            s.HasDataLabels = True
            s.DataLabels.ShowValue = False
            s.DataLabels.ShowPercentage = True
            s.DataLabels.Font.Size = 8
            s.DataLabels.Font.Color = RGB(255, 255, 255)
            s.DataLabels.Font.Bold = True
        End If
    Else
        ch.HasLegend = False
        Select Case typ
            Case "Line"
                s.Format.Line.Visible = msoTrue
                s.Format.Line.ForeColor.RGB = clr
                If n <= 40 Then
                    s.Format.Line.Weight = 2.25
                    s.MarkerStyle = xlMarkerStyleCircle
                    s.MarkerSize = 5
                    s.MarkerBackgroundColor = clr
                    s.MarkerForegroundColor = clr
                Else                ' long series: a thin plain line (marker colours would bring markers back)
                    s.Format.Line.Weight = 1.25
                    s.MarkerStyle = xlMarkerStyleNone
                End If
            Case Else
                s.Format.Fill.Visible = msoTrue
                s.Format.Fill.Solid
                s.Format.Fill.ForeColor.RGB = clr
        End Select
        StyleAxes ch
        ch.Axes(xlCategory).CategoryType = xlCategoryScale
        ch.Axes(xlCategory).ReversePlotOrder = (typ = "Bar")
        ch.Axes(xlCategory).TickLabels.Font.Size = 8
        Dim v As Variant, lowest As Double, highest As Double
        For Each v In s.Values
            If VarType(v) = vbDouble Then
                If v < lowest Then lowest = v
                If v > highest Then highest = v
            End If
        Next v
        If numFmt = "#,##0.00" And highest >= 100 Then numFmt = "#,##0"
        ch.Axes(xlValue).TickLabels.NumberFormat = numFmt
        If lowest >= 0 Then ch.Axes(xlValue).MinimumScale = 0
        If numFmt = "0%" And highest > 0.9 And highest <= 1 Then ch.Axes(xlValue).MaximumScale = 1
        If lowest < 0 Then ch.Axes(xlCategory).TickLabelPosition = xlTickLabelPositionLow
        If typ = "Column" Or typ = "Bar" Then ch.ChartGroups(1).GapWidth = IIf(n > 15, 20, 55)
        If (typ = "Column" Or typ = "Bar") And n <= 10 Then
            s.HasDataLabels = True
            s.DataLabels.NumberFormat = numFmt
            s.DataLabels.Font.Size = 8
            s.DataLabels.Font.Color = Th("muted")
            If numFmt = "0%" And highest > 0.9 Then
                s.DataLabels.Position = xlLabelPositionInsideEnd
                s.DataLabels.Font.Color = RGB(255, 255, 255)
                s.DataLabels.Font.Bold = True
            End If
        End If
    End If
End Sub

'------------------------------------------------------------------- drop-downs ---
' The small "chart type" list in the top right corner of a chart
Public Sub AddTypePicker(ByVal ws As Worksheet, ByVal co As ChartObject, ByVal current As String)
    Dim dd As Object, a As Variant, i As Long
    a = Split(TYPE_LIST, ",")
    Set dd = ws.DropDowns.Add(co.Left + co.Width - 90, co.Top + 6, 82, 16)
    dd.Name = "dd_" & Mid$(co.Name, 4)
    For i = 0 To UBound(a)
        dd.AddItem a(i)
        If a(i) = current Then dd.ListIndex = i + 1
    Next i
    dd.OnAction = "modCharts.PickChartType"
    dd.PrintObject = False
    dd.Placement = xlMove
End Sub

Public Sub PickChartType()
    Dim ws As Worksheet, nm As String, a As Variant, k As Long
    On Error GoTo done
    Set ws = ActiveSheet
    nm = CStr(Application.Caller)
    k = ws.DropDowns(nm).ListIndex
    If k < 1 Then Exit Sub
    a = Split(TYPE_LIST, ",")
    SetChartType Mid$(nm, 4), CStr(a(k - 1))
done:
End Sub

' Changes one chart wherever it appears (dashboard and report) and remembers the choice
Public Sub SetChartType(ByVal key As String, ByVal typ As String)
    CfgSet "CT_" & key, typ
    Redraw key
    LogMsg "Chart '" & key & "' shown as " & typ
End Sub

Private Sub Redraw(ByVal key As String)
    Dim i As Long, shName As Variant, ws As Worksheet, co As ChartObject, a As Variant, k As Long, typ As String
    i = ChartIndex(key)
    If i = 0 Then Exit Sub
    typ = EffectiveType(key, ChartInfo(i, 3))
    a = Split(TYPE_LIST, ",")
    For Each shName In Array("Dashboard", "Report")
        If SheetExists(CStr(shName)) Then
            Set ws = ThisWorkbook.Worksheets(CStr(shName))
            Set co = Nothing
            On Error Resume Next
            Set co = ws.ChartObjects("ch_" & key)
            On Error GoTo 0
            If Not co Is Nothing Then
                If shName = "Dashboard" Then gDark = (UCase$(CfgGet("DashTheme", "LIGHT")) = "DARK")
                ApplyType co.Chart, typ, ChartInfo(i, 4), ChartInfo(i, 5)
                gDark = False
                On Error Resume Next
                For k = 0 To UBound(a)
                    If a(k) = typ Then ws.DropDowns("dd_" & key).ListIndex = k + 1
                Next k
                On Error GoTo 0
            End If
        End If
    Next shName
End Sub

' "All charts" list on the dashboard: Default, or one type for every chart
Public Sub AddAllPicker(ByVal ws As Worksheet, ByVal L As Double, ByVal T As Double, ByVal W As Double)
    Dim dd As Object, a As Variant, i As Long, cur As String
    a = Split("Default," & TYPE_LIST, ",")
    cur = CfgGet("CT_ALL", "Default")
    Set dd = ws.DropDowns.Add(L, T, W, 18)
    dd.Name = "dd_all"
    For i = 0 To UBound(a)
        dd.AddItem a(i)
        If a(i) = cur Then dd.ListIndex = i + 1
    Next i
    dd.OnAction = "modCharts.PickAllChartTypes"
    dd.PrintObject = False
End Sub

Public Sub PickAllChartTypes()
    Dim a As Variant, k As Long
    On Error GoTo done
    a = Split("Default," & TYPE_LIST, ",")
    k = ActiveSheet.DropDowns("dd_all").ListIndex
    If k >= 1 Then SetAllChartTypes CStr(a(k - 1))
done:
End Sub

Public Sub SetAllChartTypes(ByVal typ As String)
    Dim i As Long
    CfgSet "CT_ALL", typ
    For i = 1 To ChartCount()
        CfgSet "CT_" & ChartInfo(i, 1), ""
    Next i
    Application.ScreenUpdating = False
    For i = 1 To ChartCount()
        Redraw ChartInfo(i, 1)
    Next i
    Application.ScreenUpdating = True
    LogMsg "All charts shown as " & typ
End Sub
