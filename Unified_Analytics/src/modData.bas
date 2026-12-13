Attribute VB_Name = "modData"
Option Explicit
'==============================================================================
' modData - loads the active dataset into the "Data" worksheet (typed values)
' so row-level features (clean, search, compare, pivots) can work on it.
'==============================================================================
Private Const CHUNK As Long = 50000

Public Function LoadToSheet(Optional ByVal maxLoad As Long = 0) As Boolean
    Dim rd As clsReader, arr As Variant, ws As Worksheet, c As Long, nr As Long, rowPtr As Long
    Dim limitRows As Long, t0 As Double, truncated As Boolean, cap As Long

    If Not HasData() Then Notify "Please load a dataset first (Step 1).", vbExclamation: Exit Function
    t0 = Timer
    cap = MAXROWS
    If maxLoad > 0 And maxLoad < cap Then cap = maxLoad
    FastOn
    On Error GoTo fail
    DeleteSheetIfExists "RowMap"
    Set ws = FreshSheet("Data")
    For c = 1 To gNCols
        AsText ws.Cells(1, c)
        ws.Cells(1, c).Value = gHeaders(c)
        Select Case gTypes(c)
            Case "Text": ws.Range(ws.Cells(2, c), ws.Cells(cap + 1, c)).NumberFormat = "@"
            Case "Date": ws.Range(ws.Cells(2, c), ws.Cells(cap + 1, c)).NumberFormat = "yyyy-mm-dd"
            Case "DateTime": ws.Range(ws.Cells(2, c), ws.Cells(cap + 1, c)).NumberFormat = "yyyy-mm-dd hh:mm:ss"
        End Select
    Next c
    StyleHeader ws.Range(ws.Cells(1, 1), ws.Cells(1, gNCols))
    rowPtr = 2
    Set rd = OpenSource("FILE")
    Do
        arr = NextTyped(rd, CHUNK)
        If IsEmpty(arr) Then Exit Do
        nr = rd.ChunkRows
        GuardFormulas arr
        If rowPtr - 2 + nr > cap Then
            ' last (partial) chunk: trim
            truncated = True
            Dim keepN As Long, a2() As Variant, r As Long
            keepN = cap - (rowPtr - 2)
            If keepN > 0 Then
                ReDim a2(1 To keepN, 1 To gNCols)
                For r = 1 To keepN
                    For c = 1 To gNCols: a2(r, c) = arr(r, c): Next c
                Next r
                ws.Range(ws.Cells(rowPtr, 1), ws.Cells(rowPtr + keepN - 1, gNCols)).Value2 = a2
                rowPtr = rowPtr + keepN
            End If
            Exit Do
        End If
        ws.Range(ws.Cells(rowPtr, 1), ws.Cells(rowPtr + nr - 1, gNCols)).Value2 = arr
        rowPtr = rowPtr + nr
        ProgressFraction (rowPtr - 2) / (Val(CfgGet("EstRows", "0")) + 1)
        Status "Loading data into sheet... " & Format$(rowPtr - 2, "#,##0") & " rows"
    Loop
    rd.CloseIt
    ws.Rows(1).RowHeight = 28
    ws.Columns.ColumnWidth = 14
    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True
    On Error GoTo fail

    CfgSet "DataLoadedRows", CStr(rowPtr - 2)
    CfgSet "DataSig", DataSig()
    CfgSet "DataTruncated", IIf(truncated, "Y", "N")
    If Not truncated Then CfgSet "ActiveSource", "DATA"
    DeleteSheetIfExists "Clean"
    LogMsg "Data sheet loaded: " & Format$(rowPtr - 2, "#,##0") & " rows" & IIf(truncated, " (TRUNCATED at Excel limit)", "") & " in " & Format$(Timer - t0, "0.0") & "s"
    FastOff
    If truncated Then Notify "The file has more rows than one Excel sheet can hold. The first " & Format$(rowPtr - 2, "#,##0") & _
        " rows were loaded for row-level features (clean / search / compare). Profile and Analyse can still scan the full file (Active source = FILE).", vbExclamation
    LoadToSheet = True
    Exit Function
fail:
    Dim m As String: m = Err.Description
    On Error GoTo -1
    On Error Resume Next
    rd.CloseIt
    FastOff
    Notify "Load failed: " & m, vbCritical
End Function

Public Function EnsureData() As Boolean
    If SheetExists("Data") Then
        ' reload when the column types were changed on the Schema sheet after loading
        If LastUsedRow(ThisWorkbook.Worksheets("Data")) > 1 Then
            If CfgGet("DataSig") = "" Or CfgGet("DataSig") = DataSig() Then EnsureData = True: Exit Function
        End If
    End If
    EnsureData = LoadToSheet()
End Function
