Attribute VB_Name = "modTheme"
Option Explicit
'==============================================================================
' modTheme - navy design with small colour accents: palette, shape helpers,
' the clickable sidebar used by Home and Dashboard, and chart styling.
'==============================================================================
Public Const SIDEBAR_COLS As Double = 21        ' width of column A (characters)
Public gDark As Boolean            ' True only while the dark dashboard is being drawn

Public Function Th(ByVal nm As String) As Long
    If gDark Then
        Select Case nm
            Case "navy", "slate":    Th = RGB(7, 11, 22): Exit Function
            Case "navy2":            Th = RGB(32, 54, 94): Exit Function
            Case "ink":              Th = RGB(233, 239, 249): Exit Function
            Case "muted":            Th = RGB(150, 165, 190): Exit Function
            Case "bg":               Th = RGB(13, 19, 33): Exit Function
            Case "card":             Th = RGB(23, 32, 51): Exit Function
            Case "border":           Th = RGB(45, 59, 86): Exit Function
            Case "grid":             Th = RGB(42, 54, 78): Exit Function
            Case "blue", "indigo":   Th = RGB(79, 134, 247): Exit Function
            Case "sky":              Th = RGB(112, 170, 255): Exit Function
            Case "teal":             Th = RGB(32, 178, 164): Exit Function
            Case "violet":           Th = RGB(146, 128, 232): Exit Function
            Case "amber":            Th = RGB(240, 170, 52): Exit Function
            Case "coral", "rose":    Th = RGB(244, 112, 130): Exit Function
            Case "soft":             Th = RGB(86, 108, 150): Exit Function
        End Select
    End If
    Select Case nm
        Case "navy", "slate":    Th = RGB(15, 35, 64)
        Case "navy2":            Th = RGB(30, 58, 102)
        Case "side", "onDark":   Th = RGB(175, 192, 218)
        Case "ink":              Th = RGB(15, 31, 56)
        Case "muted":            Th = RGB(107, 122, 144)
        Case "bg":               Th = RGB(244, 246, 250)
        Case "card":             Th = RGB(255, 255, 255)
        Case "border":           Th = RGB(226, 231, 240)
        Case "grid":             Th = RGB(237, 241, 247)
        Case "blue", "indigo":   Th = RGB(37, 99, 235)
        Case "sky":              Th = RGB(79, 140, 240)
        Case "teal":             Th = RGB(13, 148, 136)
        Case "violet":           Th = RGB(109, 91, 208)
        Case "amber":            Th = RGB(217, 138, 11)
        Case "coral", "rose":    Th = RGB(229, 88, 107)
        Case "green":            Th = RGB(22, 150, 90)
        Case "soft":             Th = RGB(191, 208, 242)
        Case Else:               Th = RGB(0, 0, 0)
    End Select
End Function

Public Function ThSeries(ByVal i As Long) As Long
    Dim a As Variant
    a = Array("blue", "teal", "amber", "coral", "violet", "sky")
    ThSeries = Th(CStr(a((i - 1) Mod 6)))
End Function

'------------------------------------------------------------------ shapes -----
Public Function AddBox(ByVal ws As Worksheet, ByVal nm As String, ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal H As Double, _
                       ByVal fillClr As Long, Optional ByVal lineClr As Long = -1, Optional ByVal radius As Double = 0, Optional ByVal macro As String = "") As Shape
    Dim s As Shape, short As Double
    Set s = ws.Shapes.AddShape(IIf(radius > 0, msoShapeRoundedRectangle, msoShapeRectangle), L, T, W, H)
    If Len(nm) > 0 Then s.Name = nm
    If radius > 0 Then
        short = IIf(W < H, W, H)
        If short > 0 Then s.Adjustments.Item(1) = IIf(radius / short > 0.5, 0.5, radius / short)
    End If
    s.Fill.ForeColor.RGB = fillClr
    If lineClr < 0 Then
        s.Line.Visible = msoFalse
    Else
        s.Line.ForeColor.RGB = lineClr: s.Line.Weight = 0.75
    End If
    s.Shadow.Visible = msoFalse
    s.Placement = xlFreeFloating
    s.TextFrame2.TextRange.Text = ""
    If Len(macro) > 0 Then s.OnAction = macro
    Set AddBox = s
End Function

Public Sub BoxText(ByVal s As Shape, ByVal txt As String, ByVal sz As Double, ByVal clr As Long, Optional ByVal isBold As Boolean = False, _
                   Optional ByVal centred As Boolean = False, Optional ByVal leftPad As Double = 8, Optional ByVal middle As Boolean = True)
    With s.TextFrame2
        .MarginLeft = leftPad: .MarginRight = 6: .MarginTop = 2: .MarginBottom = 2
        .VerticalAnchor = IIf(middle, msoAnchorMiddle, msoAnchorTop)
        .WordWrap = msoTrue
        .TextRange.Text = txt
        .TextRange.Font.Name = "Segoe UI"
        .TextRange.Font.Size = sz
        .TextRange.Font.Fill.ForeColor.RGB = clr
        .TextRange.Font.Bold = IIf(isBold, msoTrue, msoFalse)
        .TextRange.ParagraphFormat.Alignment = IIf(centred, msoAlignCenter, msoAlignLeft)
    End With
End Sub

' Navy navigation column down the left side of a sheet
Public Sub DrawSidebar(ByVal ws As Worksheet, ByVal active As String)
    Dim items As Variant, i As Long, y As Double, w As Double, s As Shape, isOn As Boolean
    ws.Columns("A").ColumnWidth = SIDEBAR_COLS
    ws.Range("A1:A400").Interior.Color = Th("navy")
    w = ws.Columns("A").Width
    Set s = AddBox(ws, "nav_title", 0, 10, w, 28, Th("navy"))
    BoxText s, "Workbench", 13, RGB(255, 255, 255), True, False, 16
    items = Array(Array("Home", "modMain.GoHome", "blue"), Array("Load data", "modMain.CmdImport", "blue"), _
                  Array("Quality", "modMain.CmdProfile", "teal"), Array("Cleaning", "modMain.CmdCleanAll", "teal"), _
                  Array("Analysis", "modMain.CmdAnalyze", "violet"), Array("Dashboard", "modMain.GoDashboard", "violet"), _
                  Array("Compare", "modMain.CmdCompareFiles", "amber"), Array("Search", "modMain.ShowSearchForm", "amber"), _
                  Array("Report", "modMain.CmdReport", "coral"))
    y = 52
    For i = 0 To UBound(items)
        isOn = (StrComp(items(i)(0), active, vbTextCompare) = 0)
        Set s = AddBox(ws, "nav_" & i, 0, y, w, 27, IIf(isOn, Th("navy2"), Th("navy")), -1, 0, CStr(items(i)(1)))
        BoxText s, CStr(items(i)(0)), 10.5, IIf(isOn, RGB(255, 255, 255), Th("side")), isOn, False, 30
        Set s = AddBox(ws, "navdot_" & i, 16, y + 10.5, 6, 6, Th(CStr(items(i)(2))), -1, 1.5, CStr(items(i)(1)))
        y = y + 29
    Next i
End Sub

' White top bar with title, subtitle and the main action button
Public Sub DrawHeader(ByVal ws As Worksheet, ByVal L As Double, ByVal W As Double, ByVal title As String, ByVal subTitle As String)
    Dim s As Shape
    Set s = AddBox(ws, "hdr_bg", L, 0, W + 32, 60, Th("card"))
    Set s = AddBox(ws, "hdr_line", L, 60, W + 32, 1, Th("border"))
    Set s = AddBox(ws, "hdr_title", L + 8, 7, W - 170, 27, Th("card"))
    BoxText s, title, 17, Th("ink"), True, False, 8
    Set s = AddBox(ws, "hdr_sub", L + 8, 34, W - 170, 19, Th("card"))
    BoxText s, subTitle, 9.5, Th("muted"), False, False, 8
    Set s = AddBox(ws, "hdr_run", L + 16 + W - 134, 16, 134, 29, Th("blue"), -1, 6, "modMain.CmdRunAll")
    BoxText s, "Run full analysis", 10.5, RGB(255, 255, 255), True, True, 4
End Sub

'------------------------------------------------------------------- charts -----
Public Sub StyleChartCard(ByVal ch As Chart, ByVal title As String)
    On Error Resume Next
    With ch
        .HasTitle = True
        .ChartTitle.Text = title
        .ChartTitle.Font.Name = "Segoe UI Semibold"
        .ChartTitle.Font.Size = 11
        .ChartTitle.Font.Bold = False
        .ChartTitle.Font.Color = Th("ink")
        .ChartTitle.Left = 10
        .ChartArea.Format.Fill.ForeColor.RGB = Th("card")
        .ChartArea.Format.Line.Visible = msoTrue
        .ChartArea.Format.Line.ForeColor.RGB = Th("border")
        .ChartArea.Format.Line.Weight = 0.75
        .ChartArea.RoundedCorners = True
        .PlotArea.Format.Fill.Visible = msoFalse
        .ChartArea.Font.Name = "Segoe UI"
        .ChartArea.Font.Size = 9
        .ChartArea.Font.Color = Th("muted")
        .HasLegend = False
    End With
End Sub

Public Sub StyleAxes(ByVal ch As Chart)
    On Error Resume Next
    With ch.Axes(xlValue)
        .Format.Line.Visible = msoFalse
        .MajorGridlines.Format.Line.ForeColor.RGB = Th("grid")
        .MajorGridlines.Format.Line.Weight = 0.75
        .TickLabels.Font.Color = Th("muted")
    End With
    With ch.Axes(xlCategory)
        .Format.Line.ForeColor.RGB = Th("border")
        .TickLabels.Font.Color = Th("muted")
        .MajorTickMark = xlNone
    End With
End Sub
