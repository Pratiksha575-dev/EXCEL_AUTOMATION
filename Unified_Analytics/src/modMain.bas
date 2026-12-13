Attribute VB_Name = "modMain"
Option Explicit
'==============================================================================
' modMain - entry points used by the Home sheet buttons and the
' automated tests. Each Cmd* runs one workflow step, then refreshes Home.
'==============================================================================

Private mViewKey As String, mViewValue As String     ' a list choice waiting to be drawn

'------------------------------------------------------------- Home sheet -----

Public Sub SetupWorkbook()
    Dim ws As Worksheet, s As Shape, i As Long, L As Double, W As Double, x As Double, y As Double, cw As Double
    Set ws = ThisWorkbook.Worksheets("Home")
    Do While ws.Shapes.Count > 0: ws.Shapes(1).Delete: Loop
    ws.Cells.Clear
    ws.Columns("A").ColumnWidth = 2
    ws.Cells.Font.Name = "Segoe UI"
    ws.Range("A1:AD400").Interior.Color = RGB(233, 237, 243)
    L = ws.Columns("A").Width + 8: W = 1100
    DrawHeader ws, L - 8, W, "Data analytics workbench", "Load any CSV or Excel file, then check, clean, analyse and report"

    ' navy title bar across the whole window
    With ws.Shapes("hdr_bg")
        .Left = 0: .Width = 1600: .Height = 62: .Fill.ForeColor.RGB = Th("navy")
    End With
    ws.Shapes("hdr_line").Delete
    For Each s In ws.Shapes
        If s.Name = "hdr_title" Or s.Name = "hdr_sub" Then
            s.Fill.Visible = msoFalse
            s.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = IIf(s.Name = "hdr_title", RGB(255, 255, 255), Th("side"))
        End If
    Next s
    ws.Shapes("hdr_run").Left = L + W - ws.Shapes("hdr_run").Width
    Set s = AddBox(ws, "hdr_clear", ws.Shapes("hdr_run").Left - 124, 16, 112, 29, Th("navy"), Th("side"), 6, "modMain.CmdStartOver")
    BoxText s, "Start over", 10.5, RGB(255, 255, 255), True, True, 4

    ' ---- two framed rows with a side label: main steps, more actions ---------------
    Const STRIP As Double = 62
    Dim x0 As Double, aw As Double, clr As Long
    DrawFrame ws, "1", L, 74, W, 220, STRIP, Th("blue"), "Main" & vbCr & "steps"
    DrawFrame ws, "2", L, 306, W, 102, STRIP, Th("amber"), "More" & vbCr & "actions"
    x0 = L + STRIP + 12: aw = W - STRIP - 24

    Dim steps As Variant
    steps = Array( _
        Array("01", "Load dataset", "CSV or Excel, types detected automatically", "blue", "modMain.CmdImport"), _
        Array("02", "Check quality", "Missing values, errors, outliers and a score", "teal", "modMain.CmdProfile"), _
        Array("03", "Clean data", "Editable rules and a full change log", "teal", "modMain.CmdCleanAll"), _
        Array("04", "Analyse", "Measures, categories, trends and anomalies", "violet", "modMain.CmdAnalyze"), _
        Array("05", "Dashboard", "PivotCharts, filters, chart types, printing", "amber", "modMain.CmdDashboard"), _
        Array("06", "Build report", "All charts and tables, ready to save as PDF", "coral", "modMain.CmdReport"))
    cw = (aw - 2 * 12) / 3
    For i = 0 To 5
        x = x0 + (i Mod 3) * (cw + 12): y = 86 + (i \ 3) * 104
        clr = RGB(246, 248, 252)
        Set s = AddBox(ws, "step_" & i, x, y, cw, 92, clr, RGB(213, 222, 236), 6, CStr(steps(i)(4)))
        Set s = AddBox(ws, "stripe_" & i, x + 1, y + 5, 5, 82, Th(CStr(steps(i)(3))), -1, 0, CStr(steps(i)(4)))
        Set s = AddBox(ws, "badge_" & i, x + 15, y + 10, 30, 19, Th(CStr(steps(i)(3))), -1, 5, CStr(steps(i)(4)))
        BoxText s, CStr(steps(i)(0)), 9.5, RGB(255, 255, 255), True, True, 2
        Set s = AddBox(ws, "stept_" & i, x + 8, y + 35, cw - 12, 21, clr, -1, 0, CStr(steps(i)(4)))
        BoxText s, CStr(steps(i)(1)), 12.5, Th("ink"), True, False, 7
        Set s = AddBox(ws, "stepd_" & i, x + 8, y + 58, cw - 12, 28, clr, -1, 0, CStr(steps(i)(4)))
        BoxText s, CStr(steps(i)(2)), 9.5, Th("muted"), False, False, 7, False
    Next i

    Dim more As Variant
    more = Array( _
        Array("Compare two files", RGB(253, 227, 181), "modMain.CmdCompareFiles"), Array("Compare raw vs clean", RGB(253, 227, 181), "modMain.CmdCompareClean"), _
        Array("Search and filter", RGB(223, 208, 251), "modMain.ShowSearchForm"), Array("Cleaning rules", RGB(189, 235, 227), "modMain.CmdCleanRules"), _
        Array("Export report PDF", RGB(250, 207, 198), "modMain.CmdReportPdf"), Array("Export data", RGB(250, 207, 198), "modMain.CmdExportSheet"), _
        Array("Settings", RGB(203, 220, 252), "modMain.CmdSettings"), Array("How to use", RGB(203, 220, 252), "modMain.CmdHelp"))
    cw = (aw - 3 * 10) / 4
    For i = 0 To UBound(more)
        x = x0 + (i Mod 4) * (cw + 10): y = 318 + (i \ 4) * 44
        Set s = AddBox(ws, "more_" & i, x, y, cw, 34, CLng(more(i)(1)), -1, 6, CStr(more(i)(2)))
        BoxText s, CStr(more(i)(0)), 10.5, Th("ink"), True, True, 4
    Next i
    ' ---- dataset status strip (text filled by RefreshHome) -----------------------------
    Set s = AddBox(ws, "statusCard", L, 420, W, 66, Th("card"), Th("border"), 8)
    Set s = AddBox(ws, "statusAccent", L, 428, 3, 50, Th("blue"))

    On Error Resume Next
    ws.Tab.Color = Th("navy")
    ThisWorkbook.Worksheets("Config").Visible = xlSheetHidden
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    FitHome
    With ws.PageSetup
        .Orientation = xlLandscape: .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = 1
        .PrintArea = ws.Range(ws.Cells(1, 1), ws.Cells(ws.Shapes("statusCard").BottomRightCell.Row + 2, ws.Shapes("statusCard").BottomRightCell.Column + 1)).Address
        .LeftMargin = Application.InchesToPoints(0.2): .RightMargin = Application.InchesToPoints(0.2)
    End With
    On Error GoTo 0
    RefreshHome
End Sub
' a white framed panel with a coloured label down its left side
Private Sub DrawFrame(ByVal ws As Worksheet, ByVal id As String, ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal H As Double, _
                      ByVal strip As Double, ByVal clr As Long, ByVal label As String)
    Dim s As Shape
    Set s = AddBox(ws, "panel_" & id, L, T, W, H, RGB(255, 255, 255), clr, 8)
    s.Line.Weight = 1.5
    Set s = AddBox(ws, "stripend_" & id, L + strip - 12, T, 12, H, clr)
    Set s = AddBox(ws, "strip_" & id, L, T, strip - 6, H, clr, -1, 8)
    BoxText s, label, 11, RGB(255, 255, 255), True, True, 8
End Sub

' zooms Home so that it fills the window it is shown in
Public Sub FitHome()
    Dim ws As Worksheet, br As Range
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Home")
    If Not ActiveSheet Is ws Then Exit Sub
    Set br = ws.Shapes("statusCard").BottomRightCell
    ws.Range(ws.Cells(1, 1), ws.Cells(br.Row + 1, br.Column + 1)).Select
    ActiveWindow.Zoom = True
    If ActiveWindow.Zoom > 160 Then ActiveWindow.Zoom = 160
    If ActiveWindow.Zoom < 70 Then ActiveWindow.Zoom = 70
    ActiveWindow.ScrollRow = 1: ActiveWindow.ScrollColumn = 1
    ws.Range("A1").Select
End Sub

Public Sub CmdHelp()
    Dim ws As Worksheet, items As Variant, i As Long
    If Busy() Then Exit Sub
    FastOn
    On Error GoTo done
    Set ws = FreshSheet("Help")
    ws.Cells.Font.Name = "Segoe UI": ws.Cells.Font.Size = 11
    ws.Range("A1").Value = "How to use this workbook"
    StyleTitle ws.Range("A1"), 18
    ws.Range("A3:C3").Value = Array("Button on Home", "What it does", "Where to look")
    items = Array( _
        Array("Run full analysis", "Does every step below in one go for the file you pick.", "Dashboard"), _
        Array("Start over", "Empties the workbook: the loaded data and all results are removed. Your own files are not touched.", "Home"), _
        Array("1. Load dataset", "Reads a CSV or Excel file and detects each column's type. Change the yellow cells if needed.", "Schema, Preview"), _
        Array("2. Check quality", "Missing values, errors, outliers, duplicates and an overall score.", "Profile"), _
        Array("3. Clean data", "Cleans a copy of the data and lists every change. The loaded data is not altered.", "Clean, ChangeLog"), _
        Array("4. Analyse", "Key measures, categories, trends by hour, day, week, month, quarter or year, unusual values and correlations.", "KPI, Category, Trend, Anomalies"), _
        Array("5. Dashboard", "Click a slicer to filter. Group by, Number, Trend by, Month and Day choose what the charts show. Each chart has its own type list.", "Dashboard"), _
        Array("6. Build report", "A formatted report with every dashboard chart.", "Report"), _
        Array("Compare two files", "Shows added, deleted and changed rows between two files.", "Diff, Diff_View"), _
        Array("Compare raw vs clean", "Shows what cleaning changed.", "Diff, Diff_View"), _
        Array("Search and filter", "Finds rows with up to three conditions and can export them.", "SearchResults"), _
        Array("Cleaning rules", "Set what Clean data does to each column.", "CleanRules"), _
        Array("Export report PDF", "Saves the report as a PDF file.", "-"), _
        Array("Export data", "Saves the search results, cleaned data or loaded data as CSV or Excel.", "-"), _
        Array("Settings", "How very large files are read, and the day / month order of dates.", "-"))
    For i = 0 To UBound(items)
        ws.Range(ws.Cells(4 + i, 1), ws.Cells(4 + i, 3)).Value = items(i)
    Next i
    StyleHeader ws.Range("A3:C3")
    ws.Columns("A").ColumnWidth = 26: ws.Columns("B").ColumnWidth = 96: ws.Columns("C").ColumnWidth = 34
    ws.Range(ws.Cells(4, 1), ws.Cells(4 + UBound(items), 3)).WrapText = True
    ws.Range(ws.Cells(4, 1), ws.Cells(4 + UBound(items), 3)).RowHeight = 24
    ws.Rows(3).RowHeight = 26
done:
    FastOff
    RefreshHome
    ShowSheet "Help"
    On Error Resume Next
    ActiveWindow.DisplayGridlines = False
End Sub

Public Sub RefreshHome()
    Dim ws As Worksheet, done As String, q As Double, shp As Shape, t As String, qv As String, p As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Home")
    If ws Is Nothing Then Exit Sub
    Set shp = ws.Shapes("statusCard")
    If shp Is Nothing Then GoTo ordering
    q = -1
    If Len(CfgGet("DatasetName")) = 0 Then
        t = "No dataset loaded yet" & vbCr & "Click 'Run full analysis' or 'Load dataset' to begin."
    Else
        If CfgGet("Q_Overall") = "" Then
            qv = "not checked yet"
        Else
            q = Val(CfgGet("Q_Overall")): qv = Format$(q, "0.0%")
        End If
        If SheetExists("Profile") Then done = done & ", quality"
        If SheetExists("Clean") Then done = done & ", cleaning"
        If SheetExists("KPI") Then done = done & ", analysis"
        If SheetExists("Dashboard") Then done = done & ", dashboard"
        If SheetExists("Diff") Then done = done & ", compare"
        If SheetExists("Report") Then done = done & ", report"
        If Len(done) > 2 Then done = Mid$(done, 3) Else done = "nothing yet"
        t = "Current dataset: " & CfgGet("DatasetName") & "      Rows: " & Format$(Val(CfgGet("RowsInSource", CfgGet("EstRows", "0"))), "#,##0") & _
            "      Columns: " & Val(CfgGet("NCols")) & "      Quality: " & qv & vbCr & "Completed: " & done
    End If
    BoxText shp, t, 10.5, Th("muted"), False, False, 18
    With shp.TextFrame2.TextRange
        .ParagraphFormat.SpaceAfter = 4
        .Paragraphs(1).Font.Fill.ForeColor.RGB = Th("ink")
        .Paragraphs(1).Font.Bold = msoTrue
        If q >= 0 Then
            p = InStr(t, "Quality: ")
            If p > 0 Then .Characters(p + 9, Len(qv)).Font.Fill.ForeColor.RGB = IIf(q >= 0.95, Th("green"), IIf(q >= 0.85, Th("amber"), Th("coral")))
        End If
    End With
ordering:
    OrderSheets
End Sub

Public Sub GoHome()
    If Busy() Then Exit Sub
    ThisWorkbook.Worksheets("Home").Activate
    RefreshHome
    FitHome
End Sub


Private Sub OrderSheets()
    Dim order As Variant, nm As Variant, pos As Long, cur As Object
    On Error Resume Next
    Set cur = ActiveSheet                  ' moving a tab activates it, so remember where we were
    On Error GoTo 0
    order = Array("Home", "Schema", "Preview", "Data", "CleanRules", "Clean", "ChangeLog", "Profile", "KPI", "Category", "Trend", "Anomalies", "Correlation", _
                  "Dashboard", "PivotTables", "Diff", "Diff_View", "SearchResults", "Report", "Help", "Config", "Log")
    pos = 1
    On Error Resume Next
    For Each nm In order
        If SheetExists(CStr(nm)) Then
            If pos <= ThisWorkbook.Worksheets.Count Then
                If ThisWorkbook.Worksheets(CStr(nm)).Index <> pos Then ThisWorkbook.Worksheets(CStr(nm)).Move Before:=ThisWorkbook.Worksheets(pos)
            End If
            pos = pos + 1
        End If
    Next nm
    ThisWorkbook.Worksheets("Schema").Tab.Color = Th("amber")
    ThisWorkbook.Worksheets("Dashboard").Tab.Color = Th("blue")
    ThisWorkbook.Worksheets("Report").Tab.Color = Th("rose")
    ThisWorkbook.Worksheets("Clean").Tab.Color = Th("teal")
    If Not cur Is Nothing Then
        If cur.Parent Is ThisWorkbook And Not ActiveSheet Is cur Then cur.Activate
    End If
End Sub

' every action finishes on the sheet that holds its result
Private Sub ShowSheet(ByVal nm As String)
    On Error Resume Next
    If SheetExists(nm) Then
        ThisWorkbook.Activate
        ThisWorkbook.Worksheets(nm).Activate
        If nm = "Home" Then FitHome
    End If
End Sub

Public Sub OnOpen()
    On Error Resume Next
    ThisWorkbook.Worksheets("Home").Activate
    RefreshHome
    FitHome
End Sub

'------------------------------------------------------------------ steps -----
' Each long step opens a progress job; the window only appears when it takes a while.
Public Sub CmdImport(Optional ByVal path As String = "", Optional ByVal sheetName As String = "")
    Dim ok As Boolean
    If Busy() Then Exit Sub
    If Len(path) = 0 Then path = PickDataFile()
    If Len(path) = 0 Then Exit Sub
    ProgressStart "Loading the file", "import"
    ProgressPhase "import"
    ok = ImportSchema(path, sheetName)
    If ok Then RefreshHome
    ProgressEnd
    If ok Then
        Notify "Dataset loaded: " & CfgGet("DatasetName") & vbCrLf & _
               gNCols & " columns, about " & Format$(CDbl(CfgGet("EstRows", "0")), "#,##0") & " rows." & vbCrLf & _
               "Review the Schema sheet (yellow cells) to adjust types and roles, then continue with Step 2."
    End If
End Sub

Public Sub CmdProfile()
    If Busy() Then Exit Sub
    ProgressStart "Checking data quality", "profile"
    ProgressPhase "profile"
    RunProfile
    RefreshHome
    ShowSheet "Profile"
    ProgressEnd
End Sub

Public Sub CmdLoadData()
    If Busy() Then Exit Sub
    ProgressStart "Loading the rows", "load"
    ProgressPhase "load"
    LoadToSheet
    RefreshHome
    ShowSheet "Data"
    ProgressEnd
End Sub

Public Sub CmdCleanRules()
    If Busy() Then Exit Sub
    BuildCleanRules
    RefreshHome
    ShowSheet "CleanRules"
    Notify "Cleaning rules created on the CleanRules sheet. Edit the yellow cells if you wish, then run Step 3 (Clean data)."
End Sub

Public Sub CmdCleanAll()
    CmdClean
End Sub

Public Sub CmdClean()
    If Busy() Then Exit Sub
    ProgressStart "Cleaning the data", IIf(SheetExists("CleanRules"), "clean", "rules,clean")
    If Not SheetExists("CleanRules") Then ProgressPhase "rules": BuildCleanRules
    ProgressPhase "clean"
    RunClean
    RefreshHome
    ShowSheet "Clean"
    ProgressEnd
End Sub

Public Sub CmdAnalyze()
    If Busy() Then Exit Sub
    ProgressStart "Analysing the data", "analyse"
    ProgressPhase "analyse"
    RunAnalysis
    RefreshHome
    ShowSheet "KPI"
    ProgressEnd
End Sub

Public Sub CmdDashboard()
    If Busy() Then Exit Sub
    ProgressStart "Building the dashboard", IIf(SheetExists("KPI"), "dashboard", "analyse,dashboard")
    If Not SheetExists("KPI") Then ProgressPhase "analyse": EnsureResults
    ProgressPhase "dashboard"
    BuildDashboard
    RefreshHome
    ShowSheet "Dashboard"
    ProgressEnd
End Sub

' Switches the dashboard between the light and the dark theme
Public Sub CmdToggleTheme()
    Dim sv As Boolean
    If Busy() Then Exit Sub
    If TypeName(Application.Caller) = "String" Then RunAfterClick "modMain.CmdToggleTheme": Exit Sub
    CfgSet "DashTheme", IIf(UCase$(CfgGet("DashTheme", "LIGHT")) = "DARK", "LIGHT", "DARK")
    If SheetExists("Dashboard") Or HasData() Then
        ProgressStart "Changing the theme", "dashboard"
        ProgressPhase "dashboard"
        sv = gQuiet: gQuiet = True
        BuildDashboard
        gQuiet = sv
        RefreshHome
        ShowSheet "Dashboard"
        ProgressEnd
    End If
End Sub

' "Group by", "Number" and "Trend by" lists on the dashboard and the Trend sheet
Public Sub PickView()
    Dim dd As Object, v As String, key As String
    On Error GoTo done
    Set dd = ActiveSheet.DropDowns(CStr(Application.Caller))
    If dd.ListIndex < 1 Then Exit Sub
    v = dd.List(dd.ListIndex)
    key = IIf(dd.Name = "dd_group", "DashGroup", "DashMeasure")
    SetViewLater key, v
done:
End Sub

Public Sub PickPeriod()
    Dim dd As Object, i As Long, v As String
    On Error GoTo done
    Set dd = ActiveSheet.DropDowns(CStr(Application.Caller))
    i = dd.ListIndex
    If i < 1 Then Exit Sub
    Select Case dd.Name
        Case "dd_month"
            If CStr(dd.List(1)) = "All months" Then i = i - 1     ' long daily data has no such line
            If i > 0 Then v = CStr(TrendMonths()(i))
            SetViewLater "TrendMonth", v
        Case "dd_day"
            If i > 1 Then v = CStr(DayAt(i))
            SetViewLater "TrendDay", v
        Case Else
            SetViewLater "TrendPeriod", CStr(dd.List(i))
    End Select
done:
End Sub

' A button or list that redraws the sheet it sits on must not do so while Excel is
' still handling the click - Excel closes without a message. The work is started
' again just afterwards, from Excel's timer.
Private Sub RunAfterClick(ByVal macro As String)
    Application.OnTime Now, "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & macro
End Sub

Private Sub SetViewLater(ByVal key As String, ByVal value As String)
    mViewKey = key: mViewValue = value
    RunAfterClick "modMain.ApplyView"
End Sub

Public Sub ApplyView()
    Dim key As String
    key = mViewKey: mViewKey = ""
    If Len(key) > 0 Then SetView key, mViewValue
End Sub

' the "Choose filters" button and its tick list
Public Sub ShowFilterForm()
    If Busy() Then Exit Sub
    If Not HasData() Then Notify "Please load a dataset first (Step 1).", vbExclamation: Exit Sub
    frmFilters.Show
End Sub

Public Sub ApplyFilterChoice(ByVal columnNames As String)
    SetViewLater "DashFilters", columnNames
End Sub

' stores a choice and redraws everything that shows it
Public Sub SetView(ByVal key As String, ByVal value As String)
    Dim sv As Boolean, here As String
    If Busy() Then Exit Sub
    If Not HasData() Then Exit Sub
    CfgSet key, value
    If key = "TrendMonth" Then CfgSet "TrendDay", ""
    here = ActiveSheet.Name
    Dim rep As Boolean
    rep = SheetExists("Report") And key <> "DashFilters"       ' the report has no slicers
    ProgressStart "Updating the charts", IIf(rep, "dashboard,report", "dashboard")
    sv = gQuiet: gQuiet = True
    If key <> "DashGroup" And key <> "DashFilters" Then BuildTrend
    If SheetExists("Dashboard") Then ProgressPhase "dashboard": BuildDashboard
    If rep Then ProgressPhase "report": BuildReport
    gQuiet = sv
    RefreshHome
    ShowSheet here
    ProgressEnd
End Sub

Public Sub CmdCompareClean()
    If Busy() Then Exit Sub
    If Not (SheetExists("Data") And SheetExists("Clean")) Then
        Notify "Run Step 3 (Clean data) first so that both the Data and Clean sheets exist.", vbExclamation
        Exit Sub
    End If
    ProgressStart "Comparing raw and clean data", "compare"
    ProgressPhase "compare"
    RunCompare "@Data", "", "@Clean", "", IIf(SheetExists("RowMap"), "|rowmap|", "")
    RefreshHome
    ShowSheet "Diff"
    ProgressEnd
End Sub

Public Sub CmdCompareFiles(Optional ByVal pathA As String = "", Optional ByVal pathB As String = "", Optional ByVal keyCols As String = "")
    If Busy() Then Exit Sub
    If Len(pathA) = 0 Then
        If Not gSilent Then MsgBox "Select the BASELINE file (A).", vbInformation, APP_NAME
        pathA = PickDataFile()
        If Len(pathA) = 0 Then Exit Sub
    End If
    If Len(pathB) = 0 Then
        If Not gSilent Then MsgBox "Select the file to COMPARE against the baseline (B).", vbInformation, APP_NAME
        pathB = PickDataFile()
        If Len(pathB) = 0 Then Exit Sub
        keyCols = InputBox("Key column(s) that identify a row (comma separated)." & vbLf & "Leave blank to detect automatically, or type NONE to compare by row position.", APP_NAME, "")
        If StrPtr(keyCols) = 0 Then Exit Sub          ' Cancel pressed
        If StrComp(keyCols, "NONE", vbTextCompare) = 0 Then keyCols = "|none|"
    End If
    ProgressStart "Comparing the two files", "compare"
    ProgressPhase "compare"
    RunCompare pathA, "", pathB, "", keyCols
    RefreshHome
    ShowSheet "Diff"
    ProgressEnd
End Sub

Public Sub CmdReport()
    If Busy() Then Exit Sub
    ProgressStart "Building the report", "report"
    ProgressPhase "report"
    BuildReport
    RefreshHome
    ShowSheet "Report"
    ProgressEnd
End Sub

Public Sub CmdReportPdf(Optional ByVal path As String = "")
    If Busy() Then Exit Sub
    ExportReportPdf path
End Sub

Public Sub CmdExportSheet(Optional ByVal sheetName As String = "")
    If Busy() Then Exit Sub
    modSearch.CmdExportSheet sheetName
End Sub

Public Sub CmdExportSheetPdf(ByVal sheetName As String, ByVal path As String)
    Dim ws As Worksheet
    On Error GoTo fail
    Set ws = ThisWorkbook.Worksheets(sheetName)
    ws.ExportAsFixedFormat 0, path
    Exit Sub
fail:
    Notify "Could not export '" & sheetName & "' to PDF: " & Err.Description, vbCritical
End Sub

'------------------------------------------------------------- run everything --
Public Sub CmdRunAll(Optional ByVal path As String = "")
    Dim sv As Boolean, t0 As Double, m As String
    If Busy() Then Exit Sub
    If Len(path) = 0 Then path = PickDataFile()
    If Len(path) = 0 Then Exit Sub
    t0 = Timer
    sv = gQuiet: gQuiet = True          ' "done" boxes off; warnings and errors still show
    gLastError = ""
    On Error GoTo fail
    ProgressStart "Running the full analysis", "import,load,rules,clean,bigprofile,analyse,dashboard,report"
    ProgressPhase "import"
    If Not ImportSchema(path) Then GoTo stopped
    If Val(CfgGet("EstRows", "0")) <= MAXROWS Then
        ProgressPhase "load"
        If Not LoadToSheet() Then GoTo stopped
        ProgressPhase "rules"
        BuildCleanRules
        ProgressPhase "clean"
        RunClean
    Else
        ProgressPhase "bigprofile"
        RunProfile
    End If
    If Len(gLastError) > 0 Then GoTo stopped
    ProgressPhase "analyse"
    RunAnalysis
    If Len(gLastError) > 0 Then GoTo stopped
    ProgressPhase "dashboard"
    BuildDashboard
    If Len(gLastError) > 0 Then GoTo stopped
    ProgressPhase "report"
    BuildReport
    If Len(gLastError) > 0 Then GoTo stopped
    gQuiet = sv
    RefreshHome
    ShowSheet "Dashboard"
    ProgressEnd
    Notify "Complete! Finished in " & Format$(Timer - t0, "0") & " s." & vbCrLf & "Open the Dashboard, Report, Profile and ChangeLog sheets."
    Exit Sub
stopped:                                ' the failing step has already shown its message
    gQuiet = sv
    RefreshHome
    ProgressEnd
    Exit Sub
fail:
    m = Err.Description
    gQuiet = sv
    ProgressEnd
    Notify "Run-all stopped: " & m, vbCritical
End Sub

' Empties the workbook again. The loaded data and every result go; your files and your settings stay.
Public Sub CmdStartOver()
    Dim nm As Variant, i As Long, r As Long, k As String, ws As Worksheet
    If Busy() Then Exit Sub
    If Not gSilent Then
        If MsgBox("Start over?" & vbLf & vbLf & "This removes the loaded data and all results from this workbook, including any changes made on the Schema and CleanRules sheets." & _
                  vbLf & vbLf & "Your own files are not touched.", vbYesNo + vbQuestion + vbDefaultButton2, APP_NAME) <> vbYes Then Exit Sub
    End If
    FastOn
    On Error Resume Next
    Do While VBA.UserForms.Count > 0: Unload VBA.UserForms(0): Loop
    ThisWorkbook.Worksheets("Home").Activate
    For i = ThisWorkbook.SlicerCaches.Count To 1 Step -1
        ThisWorkbook.SlicerCaches(i).Delete
    Next i
    For Each nm In Array("Dashboard", "PivotTables", "ChartData", "Report", "Schema", "Preview", "Data", "CleanRules", "Clean", "ChangeLog", "Profile", "Quality", _
                         "KPI", "Category", "Trend", "TrendBase", "Anomalies", "Correlation", "Diff", "Diff_View", "RowMap", "SearchResults", "Help", "Log")
        DeleteSheetIfExists CStr(nm)
    Next nm
    BigDrop
    Set ws = ThisWorkbook.Worksheets("Config")
    For r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row To 2 Step -1
        k = CStr(ws.Cells(r, 1).Value)
        If k <> "ScanMode" And k <> "DateOrder" And k <> "DashTheme" Then ws.Rows(r).Delete
    Next r
    gLastError = ""
    LoadSchemaState
    FastOff
    RefreshHome
    ShowSheet "Home"
End Sub

Public Sub CmdSettings()
    Dim s As String
    If Busy() Then Exit Sub
    s = InputBox("Scan mode for large datasets:" & vbLf & "  AUTO  = sample very large files for speed (default)" & vbLf & "  FULL  = read every row (slow on millions of rows)" & _
                 vbLf & "  a number N = use every N-th row", APP_NAME, CfgGet("ScanMode", "AUTO"))
    s = UCase$(Trim$(s))
    If Len(s) > 0 Then
        If s = "AUTO" Or s = "FULL" Or (IsNumeric(s) And Val(s) >= 1) Then
            CfgSet "ScanMode", s
        Else
            Notify "Scan mode must be AUTO, FULL or a whole number. It was not changed.", vbExclamation
        End If
    End If
    s = InputBox("Order of ambiguous dates like 03/04/2024:" & vbLf & "  DMY (day first) or MDY (month first)" & _
                 IIf(CfgGet("FileDateOrder") <> "", vbLf & vbLf & "The loaded file's own dates show " & CfgGet("FileDateOrder") & ".", ""), APP_NAME, DateOrderInUse())
    s = UCase$(Trim$(s))
    If Len(s) > 0 Then
        If s = "DMY" Or s = "MDY" Then
            If s <> DateOrderInUse() Then CfgSet "DateOrder", s: CfgSet "FileDateOrder", ""
        Else
            Notify "Date order must be DMY or MDY. It was not changed.", vbExclamation
        End If
    End If
    RefreshHome
End Sub

'--------------------------------------------------------------------- forms ---

Public Sub ShowSearchForm()
    If Busy() Then Exit Sub
    If Not HasData() Then Notify "Please load a dataset first (Step 1).", vbExclamation: Exit Sub
    frmSearch.Show vbModeless
End Sub

Public Sub CmdSilent(ByVal v As Boolean)
    gSilent = v
    gTrace = v
End Sub

Public Sub CmdTraceTest()
    Trace "trace test"
End Sub

Public Sub TestForms()
    Dim f As Object
    Load frmSearch
    frmSearch.cbCol1.ListIndex = 5
    frmSearch.cbOp1.ListIndex = 1
    frmSearch.txtA1.Text = "female"
    Trace "frmSearch loaded, cols=" & frmSearch.cbCol1.ListCount
    Unload frmSearch
End Sub
