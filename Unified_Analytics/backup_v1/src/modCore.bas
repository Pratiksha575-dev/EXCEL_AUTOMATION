Attribute VB_Name = "modCore"
Option Explicit
'==============================================================================
' modCore - shared helpers: sheets, config, logging, UI helpers
'==============================================================================
Public Const APP_NAME As String = "Unified Data Analytics Workbench"
Public Const MAXROWS As Long = 1048575
Public gSilent As Boolean            ' True = no message boxes (used by automated tests)
Public gTrace As Boolean             ' True = write progress to a trace file
Public gQuiet As Boolean             ' True = skip "done" messages while steps are chained
Public gLastError As String          ' last failure, so chained runs can stop on it

Private mCalcState As Long
Private mFastDepth As Long

Public Sub Notify(ByVal msg As String, Optional ByVal icon As VbMsgBoxStyle = vbInformation)
    LogMsg msg
    If icon = vbCritical Then gLastError = msg
    If gSilent Then Exit Sub
    If gQuiet And icon = vbInformation Then Exit Sub
    MsgBox msg, icon, APP_NAME
End Sub

Public Sub Status(ByVal msg As String)
    Application.StatusBar = msg
    Trace msg
End Sub

Public Sub FastOn()
    mFastDepth = mFastDepth + 1
    If mFastDepth = 1 Then
        mCalcState = Application.Calculation
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
    End If
End Sub

Public Sub FastOff()
    If mFastDepth > 0 Then mFastDepth = mFastDepth - 1
    If mFastDepth = 0 Then
        Application.Calculation = IIf(mCalcState = 0, xlCalculationAutomatic, mCalcState)
        Application.EnableEvents = True
        Application.ScreenUpdating = True
        Application.StatusBar = False
    End If
End Sub

Public Sub ResetFast()
    mFastDepth = 0
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
    Application.DisplayAlerts = True
End Sub

'------------------------------------------------------------------ sheets ----
Public Function SheetExists(ByVal nm As String) As Boolean
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If StrComp(ws.Name, nm, vbTextCompare) = 0 Then SheetExists = True: Exit Function
    Next ws
End Function

Public Function GetSheet(ByVal nm As String, Optional ByVal createIfMissing As Boolean = True) As Worksheet
    If SheetExists(nm) Then
        Set GetSheet = ThisWorkbook.Worksheets(nm)
    ElseIf createIfMissing Then
        Dim ws As Worksheet
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = nm
        Set GetSheet = ws
    End If
End Function

' Deletes and re-creates a sheet so no old tables/charts/pivots survive.
Public Function FreshSheet(ByVal nm As String) As Worksheet
    Dim ws As Worksheet
    Dim prevAlerts As Boolean
    prevAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False
    If SheetExists(nm) Then
        If ThisWorkbook.Worksheets.Count = 1 Then
            ThisWorkbook.Worksheets.Add After:=ThisWorkbook.Worksheets(1)
        End If
        ThisWorkbook.Worksheets(nm).Delete
    End If
    Application.DisplayAlerts = prevAlerts
    On Error Resume Next
    ThisWorkbook.Activate        ' never touch the window of another open workbook
    On Error GoTo 0
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = nm
    On Error Resume Next
    ActiveWindow.DisplayGridlines = False
    On Error GoTo 0
    Set FreshSheet = ws
End Function

Public Sub DeleteSheetIfExists(ByVal nm As String)
    If SheetExists(nm) Then
        Dim prev As Boolean
        prev = Application.DisplayAlerts
        Application.DisplayAlerts = False
        ThisWorkbook.Worksheets(nm).Delete
        Application.DisplayAlerts = prev
    End If
End Sub

Public Function ColLetter(ByVal n As Long) As String
    Dim s As String
    Do While n > 0
        s = Chr$(65 + ((n - 1) Mod 26)) & s
        n = (n - 1) \ 26
    Loop
    ColLetter = s
End Function

Public Function SafeSheetName(ByVal s As String) As String
    Dim bad As Variant, i As Long
    bad = Array("\", "/", "?", "*", "[", "]", ":")
    For i = 0 To UBound(bad)
        s = Replace(s, bad(i), "_")
    Next i
    SafeSheetName = Left$(s, 31)
End Function

Public Function FileBase(ByVal p As String) As String
    Dim i As Long
    i = InStrRev(p, "\")
    If i > 0 Then p = Mid$(p, i + 1)
    i = InStrRev(p, ".")
    If i > 1 Then p = Left$(p, i - 1)
    FileBase = p
End Function

Public Function FileExt(ByVal p As String) As String
    Dim i As Long
    i = InStrRev(p, ".")
    If i > 0 Then FileExt = LCase$(Mid$(p, i + 1))
End Function

Public Function AppFolder() As String
    AppFolder = ThisWorkbook.Path
    If Len(AppFolder) = 0 Then AppFolder = Environ$("USERPROFILE") & "\Documents"
End Function

'------------------------------------------------------------------ config ----
Private Function CfgSheet() As Worksheet
    Dim ws As Worksheet
    If Not SheetExists("Config") Then
        Set ws = GetSheet("Config")
        ws.Range("A1:B1").Value = Array("Key", "Value")
        ws.Range("A1:B1").Font.Bold = True
        ws.Columns("A").ColumnWidth = 24
        ws.Columns("B").ColumnWidth = 70
    End If
    Set CfgSheet = ThisWorkbook.Worksheets("Config")
End Function

Public Function CfgGet(ByVal key As String, Optional ByVal def As String = "") As String
    Dim ws As Worksheet, r As Long, lastR As Long
    Set ws = CfgSheet()
    lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lastR
        If StrComp(CStr(ws.Cells(r, 1).Value), key, vbTextCompare) = 0 Then
            If Len(CStr(ws.Cells(r, 2).Value)) > 0 Then CfgGet = CStr(ws.Cells(r, 2).Value) Else CfgGet = def
            Exit Function
        End If
    Next r
    CfgGet = def
End Function

Public Sub CfgSet(ByVal key As String, ByVal val As String)
    Dim ws As Worksheet, r As Long, lastR As Long
    Set ws = CfgSheet()
    lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lastR
        If StrComp(CStr(ws.Cells(r, 1).Value), key, vbTextCompare) = 0 Then
            ws.Cells(r, 2).NumberFormat = "@"
            ws.Cells(r, 2).Value = val
            Exit Sub
        End If
    Next r
    ws.Cells(lastR + 1, 1).Value = key
    ws.Cells(lastR + 1, 2).NumberFormat = "@"
    ws.Cells(lastR + 1, 2).Value = val
End Sub

Public Function CfgGetLong(ByVal key As String, ByVal def As Long) As Long
    Dim s As String
    s = CfgGet(key, "")
    If IsNumeric(s) And Len(s) > 0 Then CfgGetLong = CLng(s) Else CfgGetLong = def
End Function

'------------------------------------------------------------------- log ------
Public Sub LogMsg(ByVal msg As String)
    On Error Resume Next
    Dim ws As Worksheet, r As Long
    Set ws = GetSheet("Log")
    If ws.Cells(1, 1).Value = "" Then
        ws.Range("A1:B1").Value = Array("Time", "Message")
        ws.Range("A1:B1").Font.Bold = True
        ws.Columns("A").ColumnWidth = 20
        ws.Columns("B").ColumnWidth = 120
    End If
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If r > 5000 Then ws.Rows("2:2500").Delete: r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    ws.Cells(r, 1).Value = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    ws.Cells(r, 2).Value = Left$(Replace(msg, vbCrLf, " | "), 500)
End Sub

'----------------------------------------------------------- misc helpers -----
Public Function DictKeyToLong(ByVal d As Object) As Long
    DictKeyToLong = d.Count
End Function

Public Sub StyleHeader(ByVal rng As Range)
    With rng
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(30, 41, 59)
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
End Sub

Public Sub StyleTitle(ByVal rng As Range, Optional ByVal sz As Long = 16)
    With rng
        .Font.Bold = True
        .Font.Size = sz
        .Font.Color = RGB(15, 23, 42)
    End With
End Sub

' Debug trace to a text file (survives an Excel crash). Active while gTrace = True.
Public Sub Trace(ByVal msg As String)
    Dim f As Integer
    If gTrace Then
        f = FreeFile
        Open Environ$("TEMP") & "\ua_trace.txt" For Append As #f
        Print #f, Format$(Now, "hh:nn:ss") & "  " & msg
        Close #f
    End If
End Sub
