Attribute VB_Name = "modSchema"
Option Explicit
'==============================================================================
' modSchema - STEP 1: load any CSV / Excel file, auto-detect delimiter, headers,
' column types and roles. Results go to the Schema sheet (user-editable).
'==============================================================================
Private Const SAMPLE_ROWS As Long = 20000
Private Const DISTINCT_CAP As Long = 3000

Public Function PickDataFile() As String
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Select a dataset (CSV or Excel)"
        .Filters.Clear
        .Filters.Add "Data files", "*.csv;*.txt;*.tsv;*.xlsx;*.xlsm;*.xls;*.xlsb"
        .Filters.Add "All files", "*.*"
        .AllowMultiSelect = False
        If .Show = -1 Then PickDataFile = .SelectedItems(1)
    End With
End Function

Public Function DetectDelimiter(ByVal line As String) As String
    Dim cands As Variant, i As Long, best As String, bestN As Long, n As Long, inQ As Boolean, k As Long, ch As String
    cands = Array(",", ";", vbTab, "|")
    best = ","
    For i = 0 To UBound(cands)
        n = 0: inQ = False
        For k = 1 To Len(line)
            ch = Mid$(line, k, 1)
            If ch = """" Then
                inQ = Not inQ
            ElseIf ch = cands(i) And Not inQ Then
                n = n + 1
            End If
        Next k
        If n > bestN Then bestN = n: best = cands(i)
    Next i
    DetectDelimiter = best
End Function

Public Function SplitHeader(ByVal line As String, ByVal delim As String) As String()
    Dim v() As String, out() As String, i As Long, k As Long, f As String, q As Long, ub As Long
    If Len(line) > 0 Then If AscW(Left$(line, 1)) = &HFEFF Then line = Mid$(line, 2)
    v = Split(line, delim)
    ub = UBound(v)
    ReDim out(0 To ub)
    k = -1: i = 0
    Do While i <= ub
        f = v(i)
        If Left$(f, 1) = """" Then
            q = Len(f) - Len(Replace(f, """", ""))
            Do While ((q And 1) = 1 Or Len(f) = 1) And i < ub
                i = i + 1: f = f & delim & v(i)
                q = Len(f) - Len(Replace(f, """", ""))
            Loop
            If Len(f) >= 2 And Right$(f, 1) = """" Then f = Replace(Mid$(f, 2, Len(f) - 2), """""", """")
        End If
        k = k + 1: out(k) = Trim$(f): i = i + 1
    Loop
    ReDim Preserve out(0 To k)
    SplitHeader = out
End Function

Public Function UniqueName(ByVal nm As String, ByVal idx As Long, ByRef used As Object) As String
    Dim base As String, k As Long
    nm = Trim$(nm)
    If Len(nm) = 0 Then nm = "Column_" & idx
    base = nm: k = 1
    Do While used.Exists(LCase$(nm))
        k = k + 1: nm = base & "_" & k
    Loop
    used(LCase$(nm)) = 1
    UniqueName = nm
End Function

Private Function LooksLikeIdName(ByVal nm As String) As Boolean
    Dim s As String
    s = LCase$(nm)
    If s = "id" Or Right$(s, 3) = "_id" Or Left$(s, 3) = "id_" Or Right$(s, 3) = " id" Or Right$(s, 3) = ".id" _
       Or Right$(s, 3) = "key" Or Right$(s, 4) = "code" Or Right$(s, 3) = "_no" Then
        LooksLikeIdName = True
    ElseIf Right$(nm, 2) = "ID" Or Right$(nm, 2) = "Id" Then
        LooksLikeIdName = True
    End If
End Function

'=============================================================================
' MAIN ENTRY: analyse the file and write Schema, Preview, Config.
'=============================================================================
Public Function ImportSchema(ByVal path As String, Optional ByVal sheetName As String = "") As Boolean
    Dim ext As String, kind As String, delim As String, rd As clsReader
    Dim hdr() As String, ncols As Long, i As Long, c As Long, r As Long
    Dim sample As Variant, ns As Long, estRows As Double
    Dim wb As Workbook, ws As Worksheet, lastR As Long, ownWb As Boolean
    Dim charset As String, lineSep As Long, uf As Object

    If Len(Dir$(path)) = 0 Then Notify "File not found: " & path, vbCritical: Exit Function
    If StrComp(path, ThisWorkbook.FullName, vbTextCompare) = 0 Then Notify "Choose a data file, not the application itself.", vbCritical: Exit Function
    ext = FileExt(path)
    For Each uf In VBA.UserForms            ' an open search form lists the old columns
        If uf.Name = "frmSearch" Then Unload uf: Exit For
    Next uf
    FastOn
    On Error GoTo fail
    Status "Analysing file structure..."

    Select Case ext
        Case "xlsx", "xlsm", "xls", "xlsb"
            kind = "XLSX"
            Set wb = OpenReadOnly(path, ownWb)
            If Len(sheetName) = 0 Then
                If wb.Worksheets.Count > 1 And Not gSilent Then
                    Dim lst As String
                    For i = 1 To wb.Worksheets.Count: lst = lst & i & " = " & wb.Worksheets(i).Name & vbLf: Next i
                    Dim ans As String
                    ans = InputBox("This workbook has several sheets. Enter the number of the sheet to analyse:" & vbLf & vbLf & lst, APP_NAME, "1")
                    If Len(ans) = 0 Then
                        If ownWb Then wb.Close False
                        FastOff
                        Exit Function
                    End If
                    If IsNumeric(ans) Then If CLng(ans) >= 1 And CLng(ans) <= wb.Worksheets.Count Then sheetName = wb.Worksheets(CLng(ans)).Name
                End If
                If Len(sheetName) = 0 Then sheetName = wb.Worksheets(1).Name
            End If
            Set ws = wb.Worksheets(sheetName)
            ncols = LastUsedCol(ws)
            lastR = LastUsedRow(ws)
            ReDim hdr(0 To ncols - 1)
            For c = 1 To ncols: hdr(c - 1) = CStr(ws.Cells(1, c).Value): Next c
            Set rd = New clsReader
            rd.UseValue = True
            rd.OpenSheet ws, 2, IIf(lastR > SAMPLE_ROWS + 1, SAMPLE_ROWS + 1, lastR), ncols
            estRows = lastR - 1
            delim = ""
        Case Else
            kind = "CSV"
            Dim probe As clsReader, hl As String
            If FileLen(path) = 0 Then Err.Raise vbObjectError + 4, , "The file is empty."
            DetectTextFormat path, charset, lineSep
            Set probe = New clsReader
            probe.OpenCsv path, ",", 1, False, charset, lineSep
            hl = probe.ReadHeaderLine()
            probe.CloseIt
            delim = DetectDelimiter(hl)
            hdr = SplitHeader(hl, delim)
            ncols = UBound(hdr) + 1
            Set rd = New clsReader
            rd.OpenCsv path, delim, ncols, True, charset, lineSep
    End Select

    If ncols < 1 Then Err.Raise vbObjectError + 1, , "No columns found in the file."
    If ncols > 16000 Then Err.Raise vbObjectError + 2, , "Too many columns (" & ncols & ")."

    ' unique, clean names
    Dim used As Object
    Set used = CreateObject("Scripting.Dictionary")
    Dim names() As String
    ReDim names(1 To ncols)
    For c = 1 To ncols: names(c) = UniqueName(hdr(c - 1), c, used): Next c

    ' ---- read the sample -------------------------------------------------
    sample = rd.ReadChunk(SAMPLE_ROWS)
    If IsEmpty(sample) Then Err.Raise vbObjectError + 3, , "The file has a header but no data rows."
    ns = rd.ChunkRows
    If kind = "CSV" Then
        estRows = 0
        If rd.RowsRead > 0 Then estRows = FileLen(path) / (rd.CharsRead / rd.RowsRead)
        If Left$(charset, 7) = "unicode" Then estRows = estRows / 2
        If ns < SAMPLE_ROWS Then estRows = ns
    End If
    CfgSet "FileDateOrder", SniffDateOrder(sample, ns, ncols)
    LoadSchemaState          ' picks up the date order before values are classified

    ' ---- tally ------------------------------------------------------------
    Dim cnt() As Long, dicts() As Object, capped() As Boolean, k As Long, v As Variant, key As String
    Dim ex() As String
    ReDim cnt(1 To ncols, 0 To 5)
    ReDim dicts(1 To ncols)
    ReDim capped(1 To ncols)
    ReDim ex(1 To ncols)
    For c = 1 To ncols: Set dicts(c) = CreateObject("Scripting.Dictionary"): Next c
    For c = 1 To ncols
        For r = 1 To ns
            v = sample(r, c)
            k = ClassifyValue(v)
            cnt(c, k) = cnt(c, k) + 1
            If k <> 0 Then
                If Len(ex(c)) = 0 Then ex(c) = Left$(CStr(v), 40)
                If Not capped(c) Then
                    key = CStr(v)
                    If Not dicts(c).Exists(key) Then
                        If dicts(c).Count >= DISTINCT_CAP Then capped(c) = True Else dicts(c)(key) = 1
                    End If
                End If
            End If
        Next r
    Next c

    ' ---- decide type + role ----------------------------------------------
    Dim typ() As String, role() As String, nonMiss As Long, numC As Long, dateC As Long, dist As Long
    ReDim typ(1 To ncols): ReDim role(1 To ncols)
    For c = 1 To ncols
        nonMiss = ns - cnt(c, 0)
        numC = cnt(c, 1) + cnt(c, 2)
        dateC = cnt(c, 3) + cnt(c, 4)
        If nonMiss = 0 Then
            typ(c) = "Text"
        ElseIf numC >= 0.97 * nonMiss Then
            typ(c) = IIf(cnt(c, 2) > 0, "Decimal", "Integer")
        ElseIf dateC >= 0.97 * nonMiss Then
            typ(c) = IIf(cnt(c, 4) > 0, "DateTime", "Date")
        Else
            typ(c) = "Text"
        End If
        dist = dicts(c).Count
        Dim ratio As Double
        If nonMiss > 0 Then ratio = dist / nonMiss Else ratio = 0
        Select Case typ(c)
            Case "Date", "DateTime"
                role(c) = "Date"
            Case "Text"
                If nonMiss = 0 Then
                    role(c) = "Ignore"
                ElseIf dist <= 50 Or (ratio <= 0.05 And dist <= 500) Then
                    role(c) = "Category"
                ElseIf ratio > 0.9 And ns >= 30 Then
                    role(c) = "ID"
                Else
                    role(c) = "Text"
                End If
            Case "Integer"
                If dist <= 1 Then
                    role(c) = "Ignore"
                ElseIf LooksLikeIdName(names(c)) Then
                    role(c) = IIf(ratio > 0.5 And ns >= 30, "ID", "Category")
                ElseIf dist <= 20 Then
                    role(c) = "Category"
                ElseIf ratio > 0.98 And ns >= 100 And Not capped(c) Then
                    role(c) = "ID"
                Else
                    role(c) = "Measure"
                End If
            Case "Decimal"
                role(c) = IIf(dist <= 1, "Ignore", "Measure")
        End Select
    Next c

    ' ---- write Schema sheet ---------------------------------------------
    Dim sh As Worksheet
    Set sh = FreshSheet("Schema")
    sh.Range("A1:I1").Value = Array("#", "Column", "Type", "Role", "Use (Y/N)", "Missing % (sample)", "Distinct (sample)", "Example", "Notes")
    StyleHeader sh.Range("A1:I1")
    Dim outv() As Variant
    ReDim outv(1 To ncols, 1 To 9)
    For c = 1 To ncols
        outv(c, 1) = c
        outv(c, 2) = names(c)
        outv(c, 3) = typ(c)
        outv(c, 4) = role(c)
        outv(c, 5) = IIf(role(c) = "Ignore", "N", "Y")
        outv(c, 6) = SafeDiv(cnt(c, 0), ns)
        outv(c, 7) = IIf(capped(c), DISTINCT_CAP & "+", dicts(c).Count)
        outv(c, 8) = "'" & ex(c)
        If capped(c) Then outv(c, 9) = "High-cardinality" Else outv(c, 9) = ""
    Next c
    sh.Range("B2:B" & ncols + 1).NumberFormat = "@"
    sh.Range("A2").Resize(ncols, 9).Value = outv
    sh.Range("F2:F" & ncols + 1).NumberFormat = "0.0%"
    With sh.Range("C2:C" & ncols + 1).Validation
        .Delete
        .Add xlValidateList, xlValidAlertStop, xlBetween, "Integer,Decimal,Date,DateTime,Text"
    End With
    With sh.Range("D2:D" & ncols + 1).Validation
        .Delete
        .Add xlValidateList, xlValidAlertStop, xlBetween, "Measure,Category,Date,ID,Text,Ignore"
    End With
    With sh.Range("E2:E" & ncols + 1).Validation
        .Delete
        .Add xlValidateList, xlValidAlertStop, xlBetween, "Y,N"
    End With
    sh.Range("C2:E" & ncols + 1).Interior.Color = RGB(255, 249, 219)
    sh.Columns("A").ColumnWidth = 5: sh.Columns("B").ColumnWidth = 32
    sh.Columns("C:E").ColumnWidth = 12: sh.Columns("F:G").ColumnWidth = 18
    sh.Columns("H").ColumnWidth = 30: sh.Columns("I").ColumnWidth = 22
    sh.Range("K1").Value = "Edit the yellow columns (Type, Role, Use) to customise how every other step treats each column."
    sh.Range("K1").Font.Italic = True
    sh.Range("A1").Select
    On Error Resume Next
    ActiveWindow.FreezePanes = False
    sh.Range("A2").Select
    ActiveWindow.FreezePanes = True
    On Error GoTo fail

    ' ---- config ---------------------------------------------------------
    CfgSet "SourcePath", path
    CfgSet "SourceKind", kind
    CfgSet "SourceSheet", sheetName
    CfgSet "Delimiter", delim
    CfgSet "NCols", CStr(ncols)
    CfgSet "EstRows", Format$(estRows, "0")
    CfgSet "DatasetName", FileBase(path)
    CfgSet "ActiveSource", "FILE"
    CfgSet "DataLoadedRows", "0"
    If kind = "CSV" Then
        CfgSet "Encoding", charset
        CfgSet "LineSep", CStr(lineSep)
    End If
    BigDrop
    ' downstream outputs belong to the previous dataset
    Dim old As Variant
    For Each old In Array("Data", "Clean", "Profile", "Quality", "KPI", "Category", "Trend", "TrendBase", "Anomalies", "Correlation", "Dashboard", "Diff", "Diff_View", "RowMap", "SearchResults", "Report", "CleanRules", "ChangeLog", "PivotTables", "ChartData")
        DeleteSheetIfExists CStr(old)
    Next old
    For Each old In Array("RowsInSource", "RowsScanned", "AnalysedRows", "DataTruncated", "DataSig", "ProfSig", "AnaSig", "ExactPct", "AnalysisTime", _
            "Q_Overall", "Q_Completeness", "Q_Validity", "Q_Uniqueness", "Q_Consistency", "DupRows", "TotalMissing", _
            "QB_Overall", "QB_Completeness", "QB_Validity", "QB_Uniqueness", "QB_Consistency", "QB_Dups", "QB_Missing", _
            "QA_Overall", "QA_Completeness", "QA_Validity", "QA_Uniqueness", "QA_Consistency", "QA_Dups", "QA_Missing", _
            "CleanRowsBefore", "CleanRowsAfter", "PrimaryMeasure", "PrimaryDate", "SearchHits", _
            "HistRow", "TrendRows", "TrendCols", "TrendGran", "WeekdayCol", "HasHour", "CatCount", _
            "TrendPeriod", "TrendFinest", "TrendTimes", "TrendMeasures", "TrendNote", "TrendDateCol", "TrendMonth", "TrendDay", "TrendScope", "DashMeasure", "DashGroup", "DashFilters")
        CfgSet CStr(old), ""
    Next old

    rd.CloseIt
    If ownWb Then wb.Close False
    ownWb = False

    LoadSchemaState
    BuildPreview sample, ns, ncols, kind
    LogMsg "Imported " & path & " (" & ncols & " columns, ~" & Format$(estRows, "#,##0") & " rows)"
    FastOff
    ImportSchema = True
    Exit Function
fail:
    Dim msg As String
    msg = Err.Description
    On Error GoTo -1
    On Error Resume Next
    rd.CloseIt
    If ownWb Then wb.Close False
    FastOff
    Notify "Import failed: " & msg, vbCritical
End Function

Private Sub BuildPreview(ByRef sample As Variant, ByVal ns As Long, ByVal ncols As Long, ByVal kind As String)
    Dim n As Long, r As Long, c As Long, prev As Variant, ws As Worksheet
    n = ns: If n > 100 Then n = 100
    ReDim prev(1 To n, 1 To ncols)
    For r = 1 To n
        For c = 1 To ncols
            prev(r, c) = sample(r, c)
        Next c
    Next r
    TypeConvertChunk prev, n
    Set ws = FreshSheet("Preview")
    AsText ws.Range(ws.Cells(1, 1), ws.Cells(1, ncols))
    For c = 1 To ncols: ws.Cells(1, c).Value = gHeaders(c): Next c
    StyleHeader ws.Range(ws.Cells(1, 1), ws.Cells(1, ncols))
    For c = 1 To ncols
        If gTypes(c) = "Text" Then AsText ws.Range(ws.Cells(2, c), ws.Cells(n + 1, c))
    Next c
    GuardFormulas prev
    ws.Range(ws.Cells(2, 1), ws.Cells(n + 1, ncols)).Value = prev
    For c = 1 To ncols
        If gTypes(c) = "Date" Then
            ws.Range(ws.Cells(2, c), ws.Cells(n + 1, c)).NumberFormat = "yyyy-mm-dd"
        ElseIf gTypes(c) = "DateTime" Then
            ws.Range(ws.Cells(2, c), ws.Cells(n + 1, c)).NumberFormat = "yyyy-mm-dd hh:mm:ss"
        End If
    Next c
    ws.Cells(1, 1).Select
    ' widths from the text lengths: AutoFit has to measure every cell, long ones included
    Dim cc As Long, rw As Long, wide As Long
    For cc = 1 To ncols
        wide = Len(gHeaders(cc)) + 3
        For rw = 1 To n
            If Len(CStr(prev(rw, cc))) + 2 > wide Then wide = Len(CStr(prev(rw, cc))) + 2
        Next rw
        If wide > 40 Then wide = 40
        If wide < 10 Then wide = 10
        ws.Columns(cc).ColumnWidth = wide
    Next cc
End Sub

' Re-draws the preview after the user edits Type in the Schema sheet.
Public Sub RefreshPreview()
    Dim rd As clsReader, arr As Variant, n As Long
    If Not HasData() Then Exit Sub
    On Error Resume Next
    Set rd = OpenSource("FILE")
    arr = rd.ReadChunk(100)
    If IsEmpty(arr) Then rd.CloseIt: Exit Sub
    n = rd.ChunkRows
    rd.CloseIt
    BuildPreview arr, n, gNCols, CfgGet("SourceKind")
End Sub
