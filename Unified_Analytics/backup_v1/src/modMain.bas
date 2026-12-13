Attribute VB_Name = "modMain"
Option Explicit
'==============================================================================
' modMain - entry points used by the Home sheet buttons, the control panel form
' and automated tests. Each Cmd* runs one workflow step, then refreshes Home.
'==============================================================================

'------------------------------------------------------------- Home sheet -----
Public Sub SetupWorkbook()
    Dim ws As Worksheet, s As Shape, i As Long, L As Double, W As Double, x As Double, y As Double, cw As Double
    Set ws = ThisWorkbook.Worksheets("Home")
    Do While ws.Shapes.Count > 0: ws.Shapes(1).Delete: Loop
    ws.Cells.Clear
    ws.Cells.Font.Name = "Segoe UI"
    ws.Range("A1:AD400").Interior.Color = Th("bg")
    DrawSidebar ws, "Home"
    L = ws.Columns("A").Width: W = 780
    DrawHeader ws, L, W, "Data analytics workbench", "Load any CSV or Excel file, then check, clean, analyse, compare, search and report"
    L = L + 16

    ' ---- the six main steps ------------------------------------------------------
    Dim steps As Variant
    steps = Array( _
        Array("01", "Load dataset", "CSV or Excel, types detected automatically", "blue", "modMain.CmdImport"), _
        Array("02", "Check quality", "Missing values, errors, outliers and a score", "teal", "modMain.CmdProfile"), _
        Array("03", "Clean data", "Editable rules and a full change log", "teal", "modMain.CmdCleanAll"), _
        Array("04", "Analyse", "Measures, categories, trends and anomalies", "violet", "modMain.CmdAnalyze"), _
        Array("05", "Compare files", "Two files side by side, cell by cell", "amber", "modMain.CmdCompareFiles"), _
        Array("06", "Build report", "Formatted report ready to export as PDF", "coral", "modMain.CmdReport"))
    cw = (W - 2 * 14) / 3
    For i = 0 To 5
        x = L + (i Mod 3) * (cw + 14): y = 78 + (i \ 3) * 108
        Set s = AddBox(ws, "step_" & i, x, y, cw, 96, Th("card"), Th("border"), 8, CStr(steps(i)(4)))
        Set s = AddBox(ws, "badge_" & i, x + 14, y + 13, 30, 19, Th(CStr(steps(i)(3))), -1, 5, CStr(steps(i)(4)))
        BoxText s, CStr(steps(i)(0)), 9.5, RGB(255, 255, 255), True, True, 2
        Set s = AddBox(ws, "stept_" & i, x + 7, y + 40, cw - 14, 21, Th("card"), -1, 0, CStr(steps(i)(4)))
        BoxText s, CStr(steps(i)(1)), 12.5, Th("ink"), True, False, 7
        Set s = AddBox(ws, "stepd_" & i, x + 7, y + 63, cw - 14, 26, Th("card"), -1, 0, CStr(steps(i)(4)))
        BoxText s, CStr(steps(i)(2)), 9.5, Th("muted"), False, False, 7, False
    Next i

    ' ---- more actions ------------------------------------------------------------
    Set s = AddBox(ws, "more_title", L, 298, 300, 20, Th("bg"))
    BoxText s, "More actions", 11, Th("ink"), True, False, 0
    Dim more As Variant
    more = Array( _
        Array("Dashboard", "violet", "modMain.CmdDashboard"), Array("Pivot dashboard", "violet", "modMain.CmdPivotDashboard"), _
        Array("Cleaning rules", "teal", "modMain.CmdCleanRules"), Array("Compare raw vs clean", "amber", "modMain.CmdCompareClean"), _
        Array("Search and filter", "amber", "modMain.ShowSearchForm"), Array("Export report PDF", "coral", "modMain.CmdReportPdf"), _
        Array("Export data", "coral", "modMain.CmdExportSheet"), Array("Settings", "blue", "modMain.CmdSettings"), _
        Array("Control panel", "blue", "modMain.ShowMainForm"), Array("Load another file", "blue", "modMain.CmdImport"))
    cw = (W - 4 * 10) / 5
    For i = 0 To UBound(more)
        x = L + (i Mod 5) * (cw + 10): y = 324 + (i \ 5) * 40
        Set s = AddBox(ws, "more_" & i, x, y, cw, 32, Th("card"), Th("border"), 6, CStr(more(i)(2)))
        BoxText s, CStr(more(i)(0)), 10, Th("ink"), False, False, 24
        Set s = AddBox(ws, "moredot_" & i, x + 11, y + 13, 6, 6, Th(CStr(more(i)(1))), -1, 1.5, CStr(more(i)(2)))
    Next i

    ' ---- dataset status strip (text filled by RefreshHome) -----------------------------
    Set s = AddBox(ws, "statusCard", L, 416, W, 66, Th("card"), Th("border"), 8)
    Set s = AddBox(ws, "statusAccent", L, 424, 3, 50, Th("blue"))

    On Error Resume Next
    ws.Tab.Color = Th("navy")
    ThisWorkbook.Worksheets("Config").Tab.Color = RGB(160, 160, 160)
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ActiveWindow.Zoom = 100
    ws.Range("A1").Select
    With ws.PageSetup
        .Orientation = xlLandscape: .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = 1
        .PrintArea = ws.Range(ws.Cells(1, 1), ws.Cells(ws.Shapes("statusCard").BottomRightCell.Row + 2, ws.Shapes("statusCard").BottomRightCell.Column + 1)).Address
        .LeftMargin = Application.InchesToPoints(0.2): .RightMargin = Application.InchesToPoints(0.2)
    End With
    On Error GoTo 0
    RefreshHome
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
    ThisWorkbook.Worksheets("Home").Activate
    RefreshHome
End Sub

Public Sub GoDashboard()
    If SheetExists("Dashboard") Then
        ThisWorkbook.Worksheets("Dashboard").Activate
    Else
        CmdDashboard
    End If
End Sub

Private Sub OrderSheets()
    Dim order As Variant, nm As Variant, pos As Long
    order = Array("Home", "Schema", "Preview", "Data", "CleanRules", "Clean", "ChangeLog", "Profile", "KPI", "Category", "Trend", "Anomalies", "Correlation", _
                  "Dashboard", "PivotDash", "Diff", "Diff_View", "SearchResults", "Report", "Config", "Log")
    pos = 1
    On Error Resume Next
    For Each nm In order
        If SheetExists(CStr(nm)) Then
            If pos <= ThisWorkbook.Worksheets.Count Then
                ThisWorkbook.Worksheets(CStr(nm)).Move Before:=ThisWorkbook.Worksheets(pos)
            End If
            pos = pos + 1
        End If
    Next nm
    ThisWorkbook.Worksheets("Schema").Tab.Color = Th("amber")
    ThisWorkbook.Worksheets("Dashboard").Tab.Color = Th("blue")
    ThisWorkbook.Worksheets("Report").Tab.Color = Th("rose")
    ThisWorkbook.Worksheets("Clean").Tab.Color = Th("teal")
End Sub

Public Sub OnOpen()
    On Error Resume Next
    ThisWorkbook.Worksheets("Home").Activate
    RefreshHome
End Sub

'------------------------------------------------------------------ steps -----
Public Sub CmdImport(Optional ByVal path As String = "", Optional ByVal sheetName As String = "")
    If Len(path) = 0 Then path = PickDataFile()
    If Len(path) = 0 Then Exit Sub
    If ImportSchema(path, sheetName) Then
        RefreshHome
        Notify "Dataset loaded: " & CfgGet("DatasetName") & vbCrLf & _
               gNCols & " columns, about " & Format$(CDbl(CfgGet("EstRows", "0")), "#,##0") & " rows." & vbCrLf & _
               "Review the Schema sheet (yellow cells) to adjust types and roles, then continue with Step 2."
    End If
End Sub

Public Sub CmdProfile()
    RunProfile
    RefreshHome
End Sub

Public Sub CmdLoadData()
    LoadToSheet
    RefreshHome
End Sub

Public Sub CmdCleanRules()
    BuildCleanRules
    RefreshHome
    Notify "Cleaning rules created on the CleanRules sheet. Edit the yellow cells if you wish, then run Step 3b."
End Sub

Public Sub CmdCleanAll()
    If Not SheetExists("CleanRules") Then BuildCleanRules
    RunClean
    RefreshHome
End Sub

Public Sub CmdClean()
    RunClean
    RefreshHome
End Sub

Public Sub CmdAnalyze()
    RunAnalysis
    RefreshHome
End Sub

Public Sub CmdDashboard()
    BuildDashboard
    RefreshHome
End Sub

' Switches the dashboard between the light and the dark theme
Public Sub CmdToggleTheme()
    Dim sv As Boolean
    CfgSet "DashTheme", IIf(UCase$(CfgGet("DashTheme", "LIGHT")) = "DARK", "LIGHT", "DARK")
    If SheetExists("Dashboard") Or HasData() Then
        sv = gQuiet: gQuiet = True
        BuildDashboard
        gQuiet = sv
        RefreshHome
        If SheetExists("Dashboard") Then ThisWorkbook.Worksheets("Dashboard").Activate
    End If
End Sub

Public Sub CmdPivotDashboard()
    BuildPivotDashboard
    RefreshHome
End Sub

Public Sub CmdCompareClean()
    If Not (SheetExists("Data") And SheetExists("Clean")) Then
        Notify "Run Step 3b (Run cleaning) first so that both the Data and Clean sheets exist.", vbExclamation
        Exit Sub
    End If
    RunCompare "@Data", "", "@Clean", "", IIf(SheetExists("RowMap"), "|rowmap|", "")
    RefreshHome
End Sub

Public Sub CmdCompareFiles(Optional ByVal pathA As String = "", Optional ByVal pathB As String = "", Optional ByVal keyCols As String = "")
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
    RunCompare pathA, "", pathB, "", keyCols
    RefreshHome
End Sub

Public Sub CmdReport()
    BuildReport
    RefreshHome
End Sub

Public Sub CmdReportPdf(Optional ByVal path As String = "")
    ExportReportPdf path
End Sub

Public Sub CmdExportSheet(Optional ByVal sheetName As String = "")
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
    If Len(path) = 0 Then path = PickDataFile()
    If Len(path) = 0 Then Exit Sub
    t0 = Timer
    sv = gQuiet: gQuiet = True          ' "done" boxes off; warnings and errors still show
    gLastError = ""
    On Error GoTo fail
    If Not ImportSchema(path) Then GoTo stopped
    If Val(CfgGet("EstRows", "0")) <= MAXROWS Then
        If Not LoadToSheet() Then GoTo stopped
        BuildCleanRules
        RunClean
    Else
        RunProfile
    End If
    If Len(gLastError) > 0 Then GoTo stopped
    RunAnalysis
    If Len(gLastError) > 0 Then GoTo stopped
    BuildDashboard
    If Len(gLastError) > 0 Then GoTo stopped
    BuildReport
    If Len(gLastError) > 0 Then GoTo stopped
    gQuiet = sv
    RefreshHome
    ThisWorkbook.Worksheets("Dashboard").Activate
    Notify "Complete! Finished in " & Format$(Timer - t0, "0") & " s." & vbCrLf & "Open the Dashboard, Report, Profile and ChangeLog sheets."
    Exit Sub
stopped:                                ' the failing step has already shown its message
    gQuiet = sv
    RefreshHome
    Exit Sub
fail:
    m = Err.Description
    gQuiet = sv
    Notify "Run-all stopped: " & m, vbCritical
End Sub

Public Sub CmdSettings()
    Dim s As String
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
Public Sub ShowMainForm()
    frmMain.Show vbModeless
End Sub

Public Sub ShowSearchForm()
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
    Load frmMain
    Unload frmMain
    Trace "frmMain loaded"
End Sub
