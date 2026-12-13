Attribute VB_Name = "modReport"
Option Explicit
'==============================================================================
' modReport - STEP 8: one-click formatted technical report (summary, quality,
' metrics, categories, anomalies, charts, column dictionary) with PDF export.
'==============================================================================

Private Sub Section(ByVal ws As Worksheet, ByRef r As Long, ByVal title As String)
    r = r + 1
    With ws.Range(ws.Cells(r, 2), ws.Cells(r, 9))
        .Interior.Color = Th("slate")
        .Font.Color = RGB(255, 255, 255): .Font.Bold = True: .Font.Size = 11
    End With
    ws.Cells(r, 2).Value = title
    ws.Rows(r).RowHeight = 20
    r = r + 1
End Sub

Public Sub BuildReport()
    Dim ws As Worksheet, r As Long, i As Long, j As Long
    If Not HasData() Then Notify "Please load a dataset first (Step 1).", vbExclamation: Exit Sub
    FastOn
    On Error GoTo fail
    ' the report repeats every dashboard chart, so the dashboard has to be current
    If CfgGet("ChartSig") <> "Y" Or Not SheetExists("Dashboard") Then
        Dim sv As Boolean: sv = gQuiet: gQuiet = True
        BuildDashboard
        gQuiet = sv
        Application.ScreenUpdating = False
    End If
    EnsureResults
    Trace "report start"

    Set ws = FreshSheet("Report")
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 34
    ws.Columns("C:I").ColumnWidth = 15
    ws.Cells.Font.Name = "Calibri": ws.Cells.Font.Size = 10

    ws.Range("B1").Value = "TECHNICAL DATA ANALYSIS REPORT"
    ws.Range("B1").Font.Size = 22: ws.Range("B1").Font.Bold = True: ws.Range("B1").Font.Color = Th("slate")
    ws.Rows(1).RowHeight = 36
    ws.Range("B2").Value = "Dataset: " & CfgGet("DatasetName") & "     |     Generated: " & Format$(Now, "dd mmm yyyy, hh:nn") & _
        "     |     Source file: " & CfgGet("SourcePath")
    ws.Range("B2").Font.Italic = True: ws.Range("B2").Font.Color = RGB(100, 100, 100)
    ws.Range("B3:I3").Borders(xlEdgeBottom).Color = Th("slate"): ws.Range("B3:I3").Borders(xlEdgeBottom).Weight = xlMedium
    r = 3
    Dim secRow As New Collection      ' first row of each section, used to place page breaks

    ' ---- 1 executive summary ---------------------------------------------------------
    secRow.Add r + 1
    Section ws, r, "1. EXECUTIVE SUMMARY"
    Dim ins As Collection: Set ins = BuildInsights()
    For i = 1 To ins.Count
        With ws.Range(ws.Cells(r, 2), ws.Cells(r, 9))
            .Merge: .WrapText = True: .Value = ChrW(8226) & "  " & ins(i): .VerticalAlignment = xlTop
        End With
        ws.Rows(r).RowHeight = 28
        r = r + 1
    Next i

    ' ---- 2 dataset & quality --------------------------------------------------------------
    secRow.Add r + 1
    Section ws, r, "2. DATASET OVERVIEW & DATA QUALITY"
    ws.Range(ws.Cells(r, 2), ws.Cells(r, 3)).Value = Array("Property", "Value")
    StyleHeader ws.Range(ws.Cells(r, 2), ws.Cells(r, 3))
    Dim props As Variant
    props = Array( _
        Array("Rows in source", Format$(Val(CfgGet("RowsInSource", CfgGet("EstRows", "0"))), "#,##0")), _
        Array("Columns", CStr(gNCols)), _
        Array("Measure / Category / Date / ID / Text columns", CountByRole("Measure") & " / " & CountByRole("Category") & " / " & CountByRole("Date") & " / " & CountByRole("ID") & " / " & CountByRole("Text")), _
        Array("Completeness", Format$(Val(CfgGet("Q_Completeness")), "0.0%")), _
        Array("Validity", PctOrNA("Q_Validity")), _
        Array("Uniqueness", PctOrNA("Q_Uniqueness")), _
        Array("Consistency", Format$(Val(CfgGet("Q_Consistency")), "0.0%")), _
        Array("OVERALL QUALITY SCORE", Format$(Val(CfgGet("Q_Overall")), "0.0%")), _
        Array("Duplicate rows", CfgGet("DupRows", "n/a")), _
        Array("Missing cells", Format$(Val(CfgGet("TotalMissing", "0")), "#,##0")))
    For i = 0 To UBound(props)
        r = r + 1
        ws.Cells(r, 2).Value = props(i)(0): ws.Cells(r, 3).Value = "'" & props(i)(1)
        ws.Cells(r, 3).HorizontalAlignment = xlRight
    Next i
    ws.Range(ws.Cells(r - 2, 2), ws.Cells(r - 2, 3)).Font.Bold = True
    ws.Range(ws.Cells(r - 9, 2), ws.Cells(r, 3)).Borders.Color = RGB(220, 224, 230)
    If CfgGet("QA_Overall") <> "" Then
        r = r + 2
        ws.Cells(r, 2).Value = "Cleaning applied: quality " & Format$(Val(CfgGet("QB_Overall")), "0.0%") & " -> " & Format$(Val(CfgGet("QA_Overall")), "0.0%") & _
            "; rows " & Format$(Val(CfgGet("CleanRowsBefore")), "#,##0") & " -> " & Format$(Val(CfgGet("CleanRowsAfter")), "#,##0")
        ws.Cells(r, 2).Font.Italic = True
    End If
    r = r + 1

    ' ---- 3 key metrics ------------------------------------------------------------------------
    If SheetExists("KPI") Then
        Dim k As Worksheet: Set k = ThisWorkbook.Worksheets("KPI")
        Dim lastK As Long: lastK = k.Cells(k.Rows.Count, 1).End(xlUp).Row
        Dim nM As Long: nM = 0
        Do While nM + 5 <= lastK And Len(CStr(k.Cells(5 + nM, 1).Value)) > 0 And Not (k.Cells(5 + nM, 2).Value = "" And nM > 0)
            If Left$(CStr(k.Cells(5 + nM, 1).Value), 12) = "Distribution" Then Exit Do
            nM = nM + 1
        Loop
        If nM > 0 Then
            secRow.Add r + 1
            Section ws, r, "3. KEY METRICS (numeric measures)"
            ws.Range(ws.Cells(r, 2), ws.Cells(r, 9)).Value = Array("Measure", "Count", "Mean", "Std Dev", "Min", "Median", "Max", "Q1 - Q3")
            StyleHeader ws.Range(ws.Cells(r, 2), ws.Cells(r, 9))
            For i = 1 To nM
                r = r + 1
                AsText ws.Cells(r, 2)
                ws.Cells(r, 2).Value = k.Cells(4 + i, 1).Value
                ws.Cells(r, 3).Value = k.Cells(4 + i, 2).Value
                ws.Cells(r, 4).Value = k.Cells(4 + i, 4).Value
                ws.Cells(r, 5).Value = k.Cells(4 + i, 5).Value
                ws.Cells(r, 6).Value = k.Cells(4 + i, 6).Value
                ws.Cells(r, 7).Value = k.Cells(4 + i, 9).Value
                ws.Cells(r, 8).Value = k.Cells(4 + i, 12).Value
                ws.Cells(r, 9).Value = FmtNum(k.Cells(4 + i, 8).Value) & " - " & FmtNum(k.Cells(4 + i, 10).Value)
            Next i
            ws.Range(ws.Cells(r - nM + 1, 3), ws.Cells(r, 3)).NumberFormat = "#,##0"
            ws.Range(ws.Cells(r - nM + 1, 4), ws.Cells(r, 8)).NumberFormat = "#,##0.00"
            ws.Range(ws.Cells(r - nM + 1, 9), ws.Cells(r, 9)).HorizontalAlignment = xlRight
            ws.Range(ws.Cells(r - nM, 2), ws.Cells(r, 9)).Borders.Color = RGB(220, 224, 230)
            r = r + 1
        End If
    End If

    ' ---- 4 categories ---------------------------------------------------------------------------
    If SheetExists("Category") And CfgGetLong("CatCount", 0) > 0 Then
        Dim cat As Worksheet, st As Long, en As Long, kk As Long
        Set cat = ThisWorkbook.Worksheets("Category")
        secRow.Add r + 1
        Section ws, r, "4. TOP CATEGORY VALUES"
        For kk = 1 To CfgGetLong("CatCount", 0)
            If kk > 3 Then Exit For
            st = CLng(CfgGet("CatStart" & kk, "0")): en = CLng(CfgGet("CatEnd" & kk, "0"))
            If st > 0 And en >= st Then
                If en > st + 4 Then en = st + 4
                AsText ws.Cells(r, 2)
                ws.Cells(r, 2).Value = Split(CStr(cat.Cells(st - 2, 1).Value), "  (")(0)
                ws.Cells(r, 2).Font.Bold = True
                ws.Cells(r, 3).Value = "Records": ws.Cells(r, 4).Value = "Share"
                StyleHeader ws.Range(ws.Cells(r, 2), ws.Cells(r, 4))
                For i = st To en
                    r = r + 1
                    ws.Cells(r, 2).NumberFormat = "@": ws.Cells(r, 2).Value = CStr(cat.Cells(i, 1).Value)
                    ws.Cells(r, 3).Value = cat.Cells(i, 2).Value: ws.Cells(r, 4).Value = cat.Cells(i, 3).Value
                Next i
                ws.Range(ws.Cells(r - (en - st), 3), ws.Cells(r, 3)).NumberFormat = "#,##0"
                ws.Range(ws.Cells(r - (en - st), 4), ws.Cells(r, 4)).NumberFormat = "0.0%"
                r = r + 2
            End If
        Next kk
    End If

    ' ---- 5 anomalies --------------------------------------------------------------------------------
    If SheetExists("Anomalies") Then
        Dim an As Worksheet: Set an = ThisWorkbook.Worksheets("Anomalies")
        If Len(CStr(an.Cells(5, 1).Value)) > 0 Then
            secRow.Add r + 1
            Section ws, r, "5. ANOMALY DETECTION SUMMARY"
            ws.Range(ws.Cells(r, 2), ws.Cells(r, 6)).Value = Array("Measure", "Z-score anomalies", "Z-score %", "IQR anomalies", "IQR %")
            StyleHeader ws.Range(ws.Cells(r, 2), ws.Cells(r, 6))
            i = 5
            Do While Len(CStr(an.Cells(i, 1).Value)) > 0 And IsNumeric(an.Cells(i, 3).Value) And i < 30
                r = r + 1
                AsText ws.Cells(r, 2)
                ws.Cells(r, 2).Value = an.Cells(i, 1).Value: ws.Cells(r, 3).Value = an.Cells(i, 3).Value: ws.Cells(r, 4).Value = an.Cells(i, 4).Value
                ws.Cells(r, 5).Value = an.Cells(i, 5).Value: ws.Cells(r, 6).Value = an.Cells(i, 6).Value
                ws.Cells(r, 4).NumberFormat = "0.00%": ws.Cells(r, 6).NumberFormat = "0.00%"
                ws.Cells(r, 3).NumberFormat = "#,##0": ws.Cells(r, 5).NumberFormat = "#,##0"
                i = i + 1
            Loop
            r = r + 1
        End If
    End If

    ' ---- 6 charts -------------------------------------------------------------------------------------
    Dim chartsRow As Long: chartsRow = r
    Section ws, r, "6. CHARTS"
    r = r + 0
    Dim nCh As Long
    nCh = AddCharts(ws, ws.Cells(r, 2).Top + 4, ws.Cells(1, 2).Left, ws.Cells(1, 2).Left + 350, 340, 230)
    If nCh > 0 Then r = ws.ChartObjects(ws.ChartObjects.Count).BottomRightCell.Row + 2

    ' ---- 7 column dictionary ---------------------------------------------------------------------------
    Section ws, r, "7. APPENDIX - COLUMN DICTIONARY"
    Dim sc As Worksheet: Set sc = ThisWorkbook.Worksheets("Schema")
    ' missing % from the profile (every row); without a profile, from the rows sampled at load
    Dim miss As Object: Set miss = CreateObject("Scripting.Dictionary")
    If SheetExists("Profile") Then
        With ThisWorkbook.Worksheets("Profile")
            For i = 13 To 12 + gNCols
                If Len(CStr(.Cells(i, 1).Value)) > 0 Then miss(CStr(.Cells(i, 1).Value)) = .Cells(i, 6).Value
            Next i
        End With
    End If
    ws.Range(ws.Cells(r, 2), ws.Cells(r, 6)).Value = Array("Column", "Type", "Role", "Used", IIf(miss.Count > 0, "Missing %", "Missing % (sample)"))
    StyleHeader ws.Range(ws.Cells(r, 2), ws.Cells(r, 6))
    For i = 1 To gNCols
        r = r + 1
        ws.Cells(r, 2).NumberFormat = "@": ws.Cells(r, 2).Value = gHeaders(i)
        ws.Cells(r, 3).Value = gTypes(i): ws.Cells(r, 4).Value = gRoles(i): ws.Cells(r, 5).Value = IIf(gUse(i), "Yes", "No")
        If miss.Count = 0 Then
            ws.Cells(r, 6).Value = sc.Cells(i + 1, 6).Value
        ElseIf miss.Exists(gHeaders(i)) Then
            ws.Cells(r, 6).Value = miss(gHeaders(i))
        Else
            ws.Cells(r, 6).Value = "not profiled": ws.Cells(r, 6).HorizontalAlignment = xlRight
        End If
        ws.Cells(r, 6).NumberFormat = "0.0%"
    Next i
    r = r + 2
    ws.Cells(r, 2).Value = "Report generated by " & APP_NAME & IIf(CfgGet("ExactPct") = "Y", ". Analysis figures use all rows; the data profile quartiles and the histogram use a sample.", ". Quartiles and percentiles are estimated from a random sample of up to 20,000 values per column.")
    ws.Cells(r, 2).Font.Italic = True: ws.Cells(r, 2).Font.Color = RGB(120, 120, 120)

    Trace "report page setup"
    ws.PageSetup.PrintArea = ws.Range("A1:J" & r).Address
    On Error Resume Next            ' older Excel has no PrintCommunication
    Application.PrintCommunication = False
    On Error GoTo fail
    With ws.PageSetup
        .Orientation = xlPortrait
        .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = False
        .LeftMargin = Application.InchesToPoints(0.5): .RightMargin = Application.InchesToPoints(0.5)
        .TopMargin = Application.InchesToPoints(0.6): .BottomMargin = Application.InchesToPoints(0.6)
        .CenterFooter = "Page &P of &N": .LeftFooter = CfgGet("DatasetName"): .RightFooter = "&D"
    End With
    On Error Resume Next
    Application.PrintCommunication = True
    On Error GoTo fail
    On Error Resume Next
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ws.Range("A1").Select
    ' keep every chart whole: charts start on a new page, three rows of charts to a page
    ws.ResetAllPageBreaks
    KeepSectionsWhole ws, secRow, chartsRow
    ws.HPageBreaks.Add ws.Rows(chartsRow)
    For i = 7 To ws.ChartObjects.Count Step 6
        ws.HPageBreaks.Add ws.Rows(ws.ChartObjects(i).TopLeftCell.Row)
    Next i
    On Error GoTo fail
    FastOff
    LogMsg "Report built (" & r & " rows, " & nCh & " charts)"
    Notify "Report created on the 'Report' sheet. Use 'Export report to PDF' to save it."
    Exit Sub
fail:
    Dim m As String: m = Err.Description
    On Error GoTo -1
    On Error Resume Next
    Application.PrintCommunication = True
    FastOff
    Notify "Report failed: " & m, vbCritical
End Sub

' Starts a section on a new page when it would otherwise be split (and fits on one page).
Private Sub KeepSectionsWhole(ByVal ws As Worksheet, ByVal secRow As Collection, ByVal chartsRow As Long)
    Dim paperW As Double, paperH As Double, pageH As Double, pageTop As Double
    Dim i As Long, nextRow As Long, top As Double, bottom As Double
    paperW = 612: paperH = 792                                          ' Letter
    If ws.PageSetup.PaperSize = xlPaperA4 Then paperW = 595: paperH = 842
    ' printable height in sheet points: the page is scaled so that columns A:J fit its width
    pageH = (paperH - Application.InchesToPoints(1.2)) * ws.Range("A1:J1").Width / (paperW - Application.InchesToPoints(1))
    pageH = pageH * 0.97
    For i = 1 To secRow.Count
        If i < secRow.Count Then nextRow = secRow(i + 1) Else nextRow = chartsRow
        top = ws.Rows(secRow(i)).Top
        bottom = ws.Rows(nextRow).Top
        If bottom - pageTop > pageH And bottom - top <= pageH Then
            ws.HPageBreaks.Add ws.Rows(secRow(i))
            pageTop = top
        End If
        Do While bottom - pageTop > pageH
            pageTop = pageTop + pageH
        Loop
    Next i
End Sub

Public Sub ExportReportPdf(Optional ByVal path As String = "")
    Dim p As Variant, ws As Worksheet
    If Not SheetExists("Report") Then BuildReport
    If Not SheetExists("Report") Then Exit Sub
    If Len(path) = 0 Then
        p = Application.GetSaveAsFilename(InitialFileName:=CfgGet("DatasetName") & "_report.pdf", FileFilter:="PDF (*.pdf),*.pdf", Title:="Save report as PDF")
        If VarType(p) = vbBoolean Then Exit Sub
        path = CStr(p)
    End If
    Set ws = ThisWorkbook.Worksheets("Report")
    On Error GoTo fail
    ws.ExportAsFixedFormat 0, path
    LogMsg "Report exported to " & path
    Notify "Report saved to:" & vbCrLf & path
    Exit Sub
fail:
    Notify "Could not save the PDF to " & path & vbCrLf & "Close it if it is open in a viewer and check the folder. (" & Err.Description & ")", vbCritical
End Sub

Private Function PctOrNA(ByVal key As String) As String
    If CfgGet(key) = "n/a" Then PctOrNA = "not checked" Else PctOrNA = Format$(Val(CfgGet(key)), "0.0%")
End Function
