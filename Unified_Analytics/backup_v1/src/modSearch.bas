Attribute VB_Name = "modSearch"
Option Explicit
'==============================================================================
' modSearch - STEP 7: search / filter any column of the loaded dataset with up to
' three criteria (AND / OR), a global "any column" text search, and export.
'==============================================================================
Private Const CHUNK As Long = 50000
Private Const RESULT_CAP As Long = 200000

Public Function SearchOps() As Variant
    SearchOps = Array("contains", "equals", "not equals", "starts with", "ends with", ">", ">=", "<", "<=", "between", "is blank", "not blank")
End Function

' Date columns are stored as serial numbers, so the criteria are parsed as dates
Private Function EvalDate(ByVal x As Double, ByVal op As String, ByVal a As String, ByVal b As String) As Boolean
    Dim da As Double, db As Double, aEnd As Double, bEnd As Double, s As String
    Select Case op
        Case "contains", "starts with", "ends with"
            s = Format$(x, IIf(x = Int(x), "yyyy-mm-dd", "yyyy-mm-dd hh:nn:ss"))
            If op = "contains" Then EvalDate = (InStr(1, s, a, vbTextCompare) > 0)
            If op = "starts with" Then EvalDate = (Left$(s, Len(a)) = a)
            If op = "ends with" Then EvalDate = (Right$(s, Len(a)) = a)
            Exit Function
    End Select
    If Not ParseDateStr(a, da) Then Exit Function
    ' a date typed without a time means the whole day
    If da = Int(da) Then aEnd = da + 1 Else aEnd = da + 1 / 86400#
    Select Case op
        Case "equals": EvalDate = (x >= da - 0.000001 And x < aEnd - 0.000001)
        Case "not equals": EvalDate = Not (x >= da - 0.000001 And x < aEnd - 0.000001)
        Case ">": EvalDate = (x >= aEnd - 0.000001)
        Case ">=": EvalDate = (x >= da - 0.000001)
        Case "<": EvalDate = (x < da - 0.000001)
        Case "<=": EvalDate = (x < aEnd - 0.000001)
        Case "between"
            If Not ParseDateStr(b, db) Then Exit Function
            If db = Int(db) Then bEnd = db + 1 Else bEnd = db + 1 / 86400#
            EvalDate = (x >= da - 0.000001 And x < bEnd - 0.000001)
    End Select
End Function

Private Function Eval(ByRef v As Variant, ByVal op As String, ByVal a As String, ByVal b As String, ByVal isDt As Boolean) As Boolean
    Dim s As String, x As Double, y As Double, z As Double
    Select Case op
        Case "is blank": Eval = IsEmpty(v) Or (VarType(v) = vbString And Len(CStr(v)) = 0): Exit Function
        Case "not blank": Eval = Not (IsEmpty(v) Or (VarType(v) = vbString And Len(CStr(v)) = 0)): Exit Function
    End Select
    If IsEmpty(v) Then Eval = (op = "not equals"): Exit Function
    If isDt And VarType(v) = vbDouble Then Eval = EvalDate(CDbl(v), op, a, b): Exit Function
    Select Case op
        Case ">", ">=", "<", "<=", "between"
            If VarType(v) = vbDouble And IsNumeric(a) Then
                x = v: y = CDbl(a)
                Select Case op
                    Case ">": Eval = (x > y)
                    Case ">=": Eval = (x >= y)
                    Case "<": Eval = (x < y)
                    Case "<=": Eval = (x <= y)
                    Case "between"
                        If IsNumeric(b) Then z = CDbl(b): Eval = (x >= y And x <= z)
                End Select
            End If
            Exit Function
    End Select
    If VarType(v) = vbDouble Then s = CStr(v) Else s = CStr(v)
    Select Case op
        Case "contains": Eval = (InStr(1, s, a, vbTextCompare) > 0)
        Case "equals"
            If VarType(v) = vbDouble And IsNumeric(a) Then Eval = (CDbl(v) = CDbl(a)) Else Eval = (StrComp(s, a, vbTextCompare) = 0)
        Case "not equals"
            If VarType(v) = vbDouble And IsNumeric(a) Then Eval = (CDbl(v) <> CDbl(a)) Else Eval = (StrComp(s, a, vbTextCompare) <> 0)
        Case "starts with": Eval = (Left$(LCase$(s), Len(a)) = LCase$(a))
        Case "ends with": Eval = (Len(s) >= Len(a) And Right$(LCase$(s), Len(a)) = LCase$(a))
    End Select
End Function

Private Function SearchSheetName() As String
    If SheetExists("Clean") Then SearchSheetName = "Clean" Else SearchSheetName = "Data"
End Function

' cols/ops/va/vb are parallel arrays (1-based) of length n. col index 0 = any column.
Public Function RunSearch(ByRef cols() As Long, ByRef ops() As String, ByRef va() As String, ByRef vb() As String, _
                          ByVal n As Long, ByVal useAnd As Boolean) As Long
    Dim ws As Worksheet, src As String, lastR As Long, firstR As Long, lastC As Long
    Dim arr As Variant, r As Long, c As Long, i As Long, hit As Boolean, ok As Boolean, rc As Long
    Dim outArr() As Variant, no As Long, total As Long, t0 As Double

    If Not HasData() Then Notify "Please load a dataset first (Step 1).", vbExclamation: Exit Function
    If Not EnsureData() Then Exit Function
    Dim msg As String
    msg = CheckCriteria(cols, ops, va, vb, n)
    If Len(msg) > 0 Then Notify msg, vbExclamation: Exit Function
    Dim isDt() As Boolean
    ReDim isDt(1 To gNCols)
    For c = 1 To gNCols: isDt(c) = IsDateType(gTypes(c)): Next c
    t0 = Timer
    FastOn
    On Error GoTo fail
    src = SearchSheetName()
    Set ws = ThisWorkbook.Worksheets(src)
    lastR = LastUsedRow(ws): lastC = gNCols
    Dim res As Worksheet
    Set res = FreshSheet("SearchResults")
    AsText res.Range(res.Cells(1, 1), res.Cells(1, lastC))
    For c = 1 To lastC
        If gTypes(c) = "Text" Then AsText res.Columns(c)
        res.Cells(1, c).Value = gHeaders(c)
    Next c
    StyleHeader res.Range(res.Cells(1, 1), res.Cells(1, lastC))
    ReDim outArr(1 To CHUNK, 1 To lastC)
    no = 0: rc = 1
    firstR = 2
    Do While firstR <= lastR
        Dim lr As Long: lr = firstR + CHUNK - 1: If lr > lastR Then lr = lastR
        arr = ws.Range(ws.Cells(firstR, 1), ws.Cells(lr, lastC)).Value2
        If Not IsArray(arr) Then
            Dim one() As Variant: ReDim one(1 To 1, 1 To lastC): one(1, 1) = arr: arr = one
        End If
        Status "Searching... row " & Format$(firstR, "#,##0")
        For r = 1 To UBound(arr, 1)
            If useAnd Then ok = True Else ok = False
            For i = 1 To n
                If cols(i) = 0 Then
                    hit = False
                    For c = 1 To lastC
                        If Eval(arr(r, c), ops(i), va(i), vb(i), isDt(c)) Then hit = True: Exit For
                    Next c
                Else
                    hit = Eval(arr(r, cols(i)), ops(i), va(i), vb(i), isDt(cols(i)))
                End If
                If useAnd Then
                    If Not hit Then ok = False: Exit For
                Else
                    If hit Then ok = True: Exit For
                End If
            Next i
            If ok Then
                total = total + 1
                If total <= RESULT_CAP Then
                    no = no + 1
                    For c = 1 To lastC: outArr(no, c) = arr(r, c): Next c
                    If no = CHUNK Then
                        GuardFormulas outArr
                        res.Range(res.Cells(rc + 1, 1), res.Cells(rc + no, lastC)).Value2 = outArr
                        rc = rc + no: no = 0
                        ReDim outArr(1 To CHUNK, 1 To lastC)
                    End If
                End If
            End If
        Next r
        firstR = lr + 1
    Loop
    If no > 0 Then
        Dim fin() As Variant, rr As Long
        ReDim fin(1 To no, 1 To lastC)
        For rr = 1 To no: For c = 1 To lastC: fin(rr, c) = outArr(rr, c): Next c: Next rr
        GuardFormulas fin
        res.Range(res.Cells(rc + 1, 1), res.Cells(rc + no, lastC)).Value2 = fin
        rc = rc + no
    End If
    For c = 1 To lastC
        Select Case gTypes(c)
            Case "Date": res.Range(res.Cells(2, c), res.Cells(rc + 1, c)).NumberFormat = "yyyy-mm-dd"
            Case "DateTime": res.Range(res.Cells(2, c), res.Cells(rc + 1, c)).NumberFormat = "yyyy-mm-dd hh:mm:ss"
        End Select
    Next c
    res.Columns.ColumnWidth = 14
    res.Rows(1).RowHeight = 26
    res.Range("A1").Resize(1, lastC).AutoFilter
    On Error Resume Next
    res.Activate
    ActiveWindow.FreezePanes = False
    res.Range("A2").Select
    ActiveWindow.FreezePanes = True
    On Error GoTo fail
    CfgSet "SearchHits", CStr(total)
    FastOff
    LogMsg "Search on " & src & ": " & Format$(total, "#,##0") & " matching rows (" & Format$(Timer - t0, "0.0") & "s)"
    Notify Format$(total, "#,##0") & " matching row(s) found" & IIf(total > RESULT_CAP, " (first " & Format$(RESULT_CAP, "#,##0") & " shown)", "") & ". See the SearchResults sheet."
    RunSearch = total
    Exit Function
fail:
    Dim m As String: m = Err.Description
    On Error GoTo -1
    On Error Resume Next
    FastOff
    Notify "Search failed: " & m, vbCritical
End Function

' Says what is wrong with a criterion instead of returning no rows without a reason
Private Function CheckCriteria(ByRef cols() As Long, ByRef ops() As String, ByRef va() As String, ByRef vb() As String, ByVal n As Long) As String
    Dim i As Long, c As Long, d As Double
    For i = 1 To n
        c = cols(i)
        Select Case ops(i)
            Case ">", ">=", "<", "<=", "between"
                If c > 0 Then
                    If IsDateType(gTypes(c)) Then
                        If Not ParseDateStr(va(i), d) Then CheckCriteria = "Type a date such as 2024-01-31 for '" & gHeaders(c) & "'."
                        If ops(i) = "between" Then If Not ParseDateStr(vb(i), d) Then CheckCriteria = "'between' needs a second date for '" & gHeaders(c) & "'."
                    ElseIf IsNumericType(gTypes(c)) Then
                        If Not IsNumeric(va(i)) Then CheckCriteria = "Type a number for '" & gHeaders(c) & "'."
                        If ops(i) = "between" Then If Not IsNumeric(vb(i)) Then CheckCriteria = "'between' needs a second number for '" & gHeaders(c) & "'."
                    Else
                        CheckCriteria = "'" & ops(i) & "' works on number and date columns; '" & gHeaders(c) & "' is text."
                    End If
                End If
        End Select
        If Len(CheckCriteria) > 0 Then Exit Function
    Next i
End Function

' Convenience wrappers --------------------------------------------------------
Public Sub CmdSearchOne(ByVal colName As String, ByVal op As String, ByVal v1 As String, Optional ByVal v2 As String = "")
    Dim cols(1 To 1) As Long, ops(1 To 1) As String, a(1 To 1) As String, b(1 To 1) As String
    LoadSchemaState
    If Len(colName) = 0 Or colName = "*" Then cols(1) = 0 Else cols(1) = ColIndexByName(colName)
    If cols(1) = 0 And colName <> "*" And Len(colName) > 0 Then Notify "Column not found: " & colName, vbExclamation: Exit Sub
    ops(1) = op: a(1) = v1: b(1) = v2
    RunSearch cols, ops, a, b, 1, True
End Sub

' Export any sheet of this workbook to CSV or XLSX (chosen by the file extension)
Public Sub ExportSheetToFile(ByVal sheetName As String, ByVal path As String)
    Dim ws As Worksheet, wb As Workbook, ext As String
    If Not SheetExists(sheetName) Then Notify "Sheet not found: " & sheetName, vbExclamation: Exit Sub
    FastOn
    On Error GoTo fail
    Set ws = ThisWorkbook.Worksheets(sheetName)
    ws.Copy
    Set wb = ActiveWorkbook
    ext = FileExt(path)
    Application.DisplayAlerts = False
    If ext = "csv" Then
        wb.SaveAs path, xlCSVUTF8
    Else
        wb.SaveAs path, xlOpenXMLWorkbook
    End If
    wb.Close False
    Application.DisplayAlerts = True
    FastOff
    LogMsg "Exported " & sheetName & " to " & path
    If Not gSilent Then Notify "Exported '" & sheetName & "' to:" & vbCrLf & path
    Exit Sub
fail:
    Dim m As String: m = Err.Description
    On Error GoTo -1
    On Error Resume Next
    wb.Close False
    FastOff
    Notify "Export failed: " & m, vbCritical
End Sub

Public Sub CmdExportSheet(Optional ByVal sheetName As String = "")
    Dim p As Variant
    If Len(sheetName) = 0 Then sheetName = IIf(SheetExists("SearchResults"), "SearchResults", IIf(SheetExists("Clean"), "Clean", "Data"))
    p = Application.GetSaveAsFilename(InitialFileName:=sheetName & ".csv", FileFilter:="CSV (*.csv),*.csv,Excel workbook (*.xlsx),*.xlsx", Title:="Export " & sheetName)
    If VarType(p) = vbBoolean Then Exit Sub
    ExportSheetToFile sheetName, CStr(p)
End Sub
