Attribute VB_Name = "modSource"
Option Explicit
'==============================================================================
' modSource - schema state, value parsing / typing, and data source openers.
' Works for ANY dataset: nothing here knows column names.
'==============================================================================
Public gNCols As Long
Public gHeaders() As String
Public gTypes() As String     ' Integer | Decimal | Date | DateTime | Text
Public gRoles() As String     ' Measure | Category | Date | ID | Text | Ignore
Public gUse() As Boolean

Private gDateOrder As String  ' DMY or MDY (used only for ambiguous dates)

'------------------------------------------------------------ schema state ----
Public Sub LoadSchemaState()
    Dim ws As Worksheet, n As Long, i As Long
    gNCols = 0
    gDateOrder = DateOrderInUse()
    If Not SheetExists("Schema") Then Exit Sub
    Set ws = ThisWorkbook.Worksheets("Schema")
    n = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row - 1
    If n < 1 Then Exit Sub
    gNCols = n
    ReDim gHeaders(1 To n): ReDim gTypes(1 To n): ReDim gRoles(1 To n): ReDim gUse(1 To n)
    For i = 1 To n
        gHeaders(i) = CStr(ws.Cells(i + 1, 2).Value)
        gTypes(i) = CStr(ws.Cells(i + 1, 3).Value)
        gRoles(i) = CStr(ws.Cells(i + 1, 4).Value)
        gUse(i) = (UCase$(CStr(ws.Cells(i + 1, 5).Value)) <> "N")
    Next i
End Sub

' The order detected from the file's own unambiguous dates wins over the setting
Public Function DateOrderInUse() As String
    DateOrderInUse = UCase$(CfgGet("FileDateOrder", CfgGet("DateOrder", "DMY")))
End Function

' For files other than the loaded dataset (compare); LoadSchemaState restores it
Public Sub SetDateOrder(ByVal s As String)
    If Len(s) = 0 Then s = UCase$(CfgGet("DateOrder", "DMY"))
    gDateOrder = s
End Sub

' Settings that decide whether the Data / KPI / Profile sheets are still current
Private Function TypeSig() As String
    Dim i As Long, s As String
    LoadSchemaState
    s = CfgGet("SourcePath") & "|" & gDateOrder
    For i = 1 To gNCols
        s = s & "|" & Left$(gTypes(i), 2) & Left$(gRoles(i), 2) & IIf(gUse(i), "Y", "N")
    Next i
    TypeSig = s
End Function

Public Function DataSig() As String
    Dim i As Long, s As String
    LoadSchemaState
    s = CfgGet("SourcePath") & "|" & gDateOrder
    For i = 1 To gNCols: s = s & "|" & Left$(gTypes(i), 2): Next i
    DataSig = s
End Function

Public Function ProfSig() As String
    ProfSig = TypeSig() & "|" & ActiveSourceName() & "|" & CfgGet("ScanMode", "AUTO")
End Function

Public Function AnaSig() As String
    AnaSig = ProfSig() & "|" & CfgGet("PrimaryDate") & "|" & CfgGet("PrimaryMeasure")
End Function

' Opens a workbook read-only. If the user already has it open, that copy is used
' and ownIt stays False so that it is never closed. Macros in it are not run.
Public Function OpenReadOnly(ByVal path As String, ByRef ownIt As Boolean) As Workbook
    Dim b As Workbook, nm As String, secWas As Long
    ownIt = False
    nm = Mid$(path, InStrRev(path, "\") + 1)
    For Each b In Application.Workbooks
        If StrComp(b.FullName, path, vbTextCompare) = 0 Then Set OpenReadOnly = b: Exit Function
    Next b
    For Each b In Application.Workbooks
        If StrComp(b.Name, nm, vbTextCompare) = 0 Then Err.Raise vbObjectError + 20, , _
            "A different workbook called '" & nm & "' is already open. Close it first, or rename one of the two files."
    Next b
    secWas = Application.AutomationSecurity
    Application.AutomationSecurity = 3          ' msoAutomationSecurityForceDisable
    On Error GoTo bad
    Set OpenReadOnly = Application.Workbooks.Open(path, UpdateLinks:=0, ReadOnly:=True)
    ownIt = True
    Application.AutomationSecurity = secWas
    Exit Function
bad:
    Dim n As Long, d As String: n = Err.Number: d = Err.Description
    Application.AutomationSecurity = secWas
    Err.Raise n, , d
End Function

' Looks at the start of a text file: UTF-16 / UTF-8 / Windows ANSI, and the line ending
Public Sub DetectTextFormat(ByVal path As String, ByRef charset As String, ByRef lineSep As Long)
    Const PEEK As Long = 2097152
    Dim f As Integer, b() As Byte, n As Long, i As Long, k As Long, need As Long, c As Long
    Dim hasLf As Boolean, hasCr As Boolean, badUtf As Boolean
    charset = "utf-8": lineSep = 10
    f = FreeFile
    Open path For Binary Access Read Shared As #f
    n = LOF(f): If n > PEEK Then n = PEEK
    If n < 2 Then Close #f: Exit Sub
    ReDim b(0 To n - 1)
    Get #f, , b
    Close #f
    If b(0) = &HFF And b(1) = &HFE Then charset = "unicode": Exit Sub
    If b(0) = &HFE And b(1) = &HFF Then charset = "unicodeFFFE": Exit Sub
    For i = 0 To n - 1
        c = b(i)
        If c < 128 Then
            If need > 0 Then badUtf = True: need = 0
            If c = 10 Then hasLf = True
            If c = 13 Then hasCr = True
        ElseIf need > 0 Then
            If c >= 128 And c < 192 Then need = need - 1 Else badUtf = True: need = 0
        ElseIf c >= 194 And c < 224 Then
            need = 1
        ElseIf c >= 224 And c < 240 Then
            need = 2
        ElseIf c >= 240 And c < 245 Then
            need = 3
        Else
            badUtf = True
        End If
    Next i
    If badUtf Then charset = "windows-1252"
    If hasCr And Not hasLf Then lineSep = 13
End Sub

' "MDY" or "DMY" when the file's own dates leave no doubt, otherwise ""
Public Function SniffDateOrder(ByRef sample As Variant, ByVal ns As Long, ByVal ncols As Long) As String
    Dim r As Long, c As Long, s As String, p() As String, a As Long, b As Long, dm As Long, md As Long, sp As Long
    For c = 1 To ncols
        For r = 1 To ns
            If VarType(sample(r, c)) = vbString Then
                s = Trim$(sample(r, c))
                sp = InStr(s, " "): If sp > 0 Then s = Left$(s, sp - 1)
                If s Like "#[/.-]#*[/.-]##*" Or s Like "##[/.-]#*[/.-]##*" Then
                    p = Split(Replace(Replace(s, "-", "/"), ".", "/"), "/")
                    If UBound(p) = 2 Then
                        If Len(p(0)) <= 2 And Len(p(1)) <= 2 And IsNumeric(p(0)) And IsNumeric(p(1)) And (Len(p(2)) = 4 Or Len(p(2)) = 2) Then
                            a = Val(p(0)): b = Val(p(1))
                            If a > 12 And a <= 31 And b >= 1 And b <= 12 Then dm = dm + 1
                            If b > 12 And b <= 31 And a >= 1 And a <= 12 Then md = md + 1
                        End If
                    End If
                End If
            End If
        Next r
    Next c
    If dm > 0 And md = 0 Then SniffDateOrder = "DMY"
    If md > 0 And dm = 0 Then SniffDateOrder = "MDY"
End Function

' Formats the header cells of a column list as text before names are written there
Public Sub AsText(ByVal rng As Range)
    On Error Resume Next
    rng.NumberFormat = "@"
End Sub

' Strings that Excel would treat as a formula get a leading apostrophe
Public Sub GuardFormulas(ByRef arr As Variant)
    Dim r As Long, c As Long, s As String
    For r = LBound(arr, 1) To UBound(arr, 1)
        For c = LBound(arr, 2) To UBound(arr, 2)
            If VarType(arr(r, c)) = vbString Then
                s = arr(r, c)
                If Len(s) > 1 Then
                    Select Case Left$(s, 1)
                        Case "=", "+", "@", "-": If Not IsNumeric(s) Then arr(r, c) = "'" & s
                    End Select
                ElseIf s = "=" Then
                    arr(r, c) = "'" & s
                End If
            End If
        Next c
    Next r
End Sub

Public Function HasData() As Boolean
    LoadSchemaState
    HasData = (gNCols > 0)
End Function

Public Function ColIndexByRole(ByVal role As String, Optional ByVal nth As Long = 1) As Long
    Dim i As Long, k As Long
    For i = 1 To gNCols
        If StrComp(gRoles(i), role, vbTextCompare) = 0 And gUse(i) Then
            k = k + 1
            If k = nth Then ColIndexByRole = i: Exit Function
        End If
    Next i
End Function

Public Function CountByRole(ByVal role As String) As Long
    Dim i As Long
    For i = 1 To gNCols
        If StrComp(gRoles(i), role, vbTextCompare) = 0 And gUse(i) Then CountByRole = CountByRole + 1
    Next i
End Function

Public Function ColIndexByName(ByVal nm As String) As Long
    Dim i As Long
    For i = 1 To gNCols
        If StrComp(gHeaders(i), nm, vbTextCompare) = 0 Then ColIndexByName = i: Exit Function
    Next i
End Function

Public Function IsNumericType(ByVal t As String) As Boolean
    IsNumericType = (t = "Integer" Or t = "Decimal")
End Function

Public Function IsDateType(ByVal t As String) As Boolean
    IsDateType = (t = "Date" Or t = "DateTime")
End Function

'--------------------------------------------------------- value parsing -----
Public Function IsMissingTok(ByVal s As String) As Boolean
    Select Case LCase$(Trim$(s))
        Case "", "?", "na", "n/a", "nan", "null", "none", "nil", "-", "--", "#n/a", "missing", "#null!"
            IsMissingTok = True
    End Select
End Function

' True when s looks like a plain number (no hex/other VB oddities).
Public Function IsNumStr(ByVal s As String) As Boolean
    Dim i As Long, ch As String, n As Long
    n = Len(s)
    If n = 0 Or n > 40 Then Exit Function
    For i = 1 To n
        ch = Mid$(s, i, 1)
        Select Case ch
            Case "0" To "9", ".", "-", "+", ",", "e", "E", " "
            Case Else: Exit Function
        End Select
    Next i
    If IsNumeric(s) Then
        ' keep leading-zero codes (e.g. ZIP 00501) as text
        Dim t As String
        t = Trim$(s)
        If Len(t) > 1 Then
            If Left$(t, 1) = "0" And Mid$(t, 2, 1) <> "." And Mid$(t, 2, 1) <> "," Then Exit Function
        End If
        ' long codes (account numbers etc.) would lose digits as numbers
        If n > 15 And t Like String$(16, "#") & "*" Then Exit Function
        ' a comma only counts as a thousands separator when it is placed like one
        ' (so the European 12,5 stays text instead of silently becoming 125)
        If InStr(t, ",") > 0 Then If Not GroupedRight(t) Then Exit Function
        IsNumStr = True
    End If
End Function

Private Function GroupedRight(ByVal t As String) As Boolean
    Dim p As Long, g() As String, i As Long
    If Left$(t, 1) = "-" Or Left$(t, 1) = "+" Then t = Mid$(t, 2)
    p = InStr(t, "."): If p > 0 Then t = Left$(t, p - 1)
    g = Split(t, ",")
    If UBound(g) < 1 Then Exit Function
    If Len(g(0)) < 1 Or Len(g(0)) > 3 Or Left$(g(0), 1) = "0" Then Exit Function
    For i = 1 To UBound(g)
        If i = UBound(g) Then
            If Not g(i) Like "###" Then Exit Function
        ElseIf Not (g(i) Like "###" Or g(i) Like "##") Then
            Exit Function
        End If
    Next i
    GroupedRight = True
End Function

Private Function MonthFromName(ByVal s As String) As Long
    Dim p As Long
    s = LCase$(Left$(Trim$(s), 3))
    If Len(s) < 3 Then Exit Function
    p = InStr("janfebmaraprmayjunjulaugsepoctnovdec", s)
    If p > 0 And ((p - 1) Mod 3 = 0) Then MonthFromName = (p - 1) \ 3 + 1
End Function

' Parses common date / datetime strings into an Excel serial. Returns False if not a date.
Public Function ParseDateStr(ByVal s As String, ByRef d As Double) As Boolean
    Dim y As Long, m As Long, dd As Long, a As Long, b As Long
    Dim datePart As String, timePart As String, p As Long, parts() As String
    Dim hh As Long, mi As Long, ss As Long, tfrac As Double

    s = Trim$(s)
    If Len(s) < 6 Or Len(s) > 35 Then Exit Function
    Select Case Asc(Left$(s, 1))
        Case 48 To 57
        Case Else: Exit Function
    End Select

    p = InStr(s, " ")
    If p = 0 Then p = InStr(s, "T")
    If p > 0 Then
        datePart = Left$(s, p - 1): timePart = Trim$(Mid$(s, p + 1))
    Else
        datePart = s
    End If

    If datePart Like "####-##-##" Or datePart Like "####/##/##" Then
        y = CLng(Left$(datePart, 4)): m = CLng(Mid$(datePart, 6, 2)): dd = CLng(Mid$(datePart, 9, 2))
    ElseIf (datePart Like "####-##" Or datePart Like "####/##") And Len(timePart) = 0 Then
        y = CLng(Left$(datePart, 4)): m = CLng(Mid$(datePart, 6, 2)): dd = 1      ' a month, e.g. 2003/06
    Else
        parts = Split(Replace(Replace(datePart, "-", "/"), ".", "/"), "/")
        If UBound(parts) <> 2 Then Exit Function
        If Len(parts(0)) = 4 And IsNumeric(parts(0)) And IsNumeric(parts(1)) And IsNumeric(parts(2)) _
                And Len(parts(1)) <= 2 And Len(parts(2)) <= 2 And InStr(datePart, ".") = 0 Then
            y = CLng(parts(0)): m = CLng(parts(1)): dd = CLng(parts(2))
            GoTo haveParts
        End If
        If Len(parts(2)) = 4 And IsNumeric(parts(2)) Then
            y = CLng(parts(2))
        ElseIf Len(parts(2)) = 2 And IsNumeric(parts(2)) Then
            y = CLng(parts(2)): If y < 50 Then y = 2000 + y Else y = 1900 + y
        Else
            Exit Function
        End If
        If IsNumeric(parts(1)) Then
            If Not IsNumeric(parts(0)) Then Exit Function
            a = CLng(parts(0)): b = CLng(parts(1))
            If a > 12 Then
                dd = a: m = b
            ElseIf b > 12 Then
                m = a: dd = b
            ElseIf gDateOrder = "MDY" Then
                m = a: dd = b
            Else
                dd = a: m = b
            End If
        Else
            m = MonthFromName(parts(1))
            If m = 0 Or Not IsNumeric(parts(0)) Then Exit Function
            dd = CLng(parts(0))
        End If
    End If
haveParts:
    If m < 1 Or m > 12 Or dd < 1 Or dd > 31 Or y < 1900 Or y > 2200 Then Exit Function
    On Error GoTo bad
    d = CDbl(DateSerial(y, m, dd))
    If Day(d) <> dd Then Exit Function

    If Len(timePart) > 0 Then
        If Right$(timePart, 1) = "Z" Then timePart = Left$(timePart, Len(timePart) - 1)
        If timePart Like "##:##:##*" Then
            hh = CLng(Left$(timePart, 2)): mi = CLng(Mid$(timePart, 4, 2)): ss = CLng(Mid$(timePart, 7, 2))
        ElseIf timePart Like "#:##:##*" Then
            hh = CLng(Left$(timePart, 1)): mi = CLng(Mid$(timePart, 3, 2)): ss = CLng(Mid$(timePart, 6, 2))
        ElseIf timePart Like "##:##*" Then
            hh = CLng(Left$(timePart, 2)): mi = CLng(Mid$(timePart, 4, 2))
        ElseIf timePart Like "#:##*" Then
            hh = CLng(Left$(timePart, 1)): mi = CLng(Mid$(timePart, 3, 2))
        Else
            Exit Function
        End If
        If InStr(1, timePart, "PM", vbTextCompare) > 0 And hh < 12 Then hh = hh + 12
        If InStr(1, timePart, "AM", vbTextCompare) > 0 And hh = 12 Then hh = 0
        If hh > 23 Or mi > 59 Or ss > 59 Then Exit Function
        tfrac = (hh * 3600# + mi * 60# + ss) / 86400#
        d = d + tfrac
    End If
    ParseDateStr = True
    Exit Function
bad:
    ParseDateStr = False
End Function

' Classifies a raw value: 0 missing, 1 integer, 2 decimal, 3 date, 4 datetime, 5 text
Public Function ClassifyValue(ByRef v As Variant) As Long
    Dim s As String, d As Double
    Select Case VarType(v)
        Case vbEmpty, vbNull, vbError
            ClassifyValue = 0
        Case vbDate
            If v - Int(CDbl(v)) > 0 Then ClassifyValue = 4 Else ClassifyValue = 3
        Case vbDouble, vbLong, vbInteger, vbSingle, vbCurrency, vbByte
            If CDbl(v) = Fix(CDbl(v)) Then ClassifyValue = 1 Else ClassifyValue = 2
        Case vbBoolean
            ClassifyValue = 5
        Case vbString
            s = CStr(v)
            If IsMissingTok(s) Then
                ClassifyValue = 0
            ElseIf IsNumStr(s) Then
                If InStr(s, ".") > 0 Or InStr(LCase$(s), "e") > 0 Then ClassifyValue = 2 Else ClassifyValue = 1
            ElseIf ParseDateStr(s, d) Then
                If d - Int(d) > 0 Then ClassifyValue = 4 Else ClassifyValue = 3
            Else
                ClassifyValue = 5
            End If
        Case Else
            ClassifyValue = 5
    End Select
End Function

' Converts a freshly read CSV chunk (all strings) to typed values, in place.
Public Sub TypeConvertChunk(ByRef arr As Variant, ByVal nrows As Long)
    Dim c As Long, r As Long, s As String, t As String, d As Double, v As Variant
    For c = 1 To gNCols
        t = gTypes(c)
        For r = 1 To nrows          ' #N/A and other error cells count as missing
            If VarType(arr(r, c)) = vbError Then arr(r, c) = Empty
        Next r
        Select Case t
            Case "Integer", "Decimal"
                For r = 1 To nrows
                    v = arr(r, c)
                    If VarType(v) = vbString Then
                        s = v
                        If Len(s) = 0 Then
                            arr(r, c) = Empty
                        ElseIf IsNumStr(s) Then
                            arr(r, c) = CDbl(s)
                        End If
                    End If
                Next r
            Case "Date", "DateTime"
                For r = 1 To nrows
                    v = arr(r, c)
                    If VarType(v) = vbString Then
                        s = v
                        If Len(s) = 0 Then
                            arr(r, c) = Empty
                        ElseIf ParseDateStr(s, d) Then
                            arr(r, c) = d
                        End If
                    End If
                Next r
            Case Else
                For r = 1 To nrows
                    If VarType(arr(r, c)) = vbString Then
                        If Len(arr(r, c)) = 0 Then arr(r, c) = Empty
                    End If
                Next r
        End Select
    Next c
End Sub

'------------------------------------------------------------ openers --------
' src: "FILE" (original CSV/Excel file), "DATA" (Data sheet), "CLEAN" (Clean sheet)
' Returns a reader positioned at the first data row. Caller must call CloseIt.
Public Function OpenSource(ByVal src As String, Optional ByVal stride As Long = 1) As clsReader
    Dim rd As clsReader, ws As Worksheet, lastR As Long
    LoadSchemaState
    Set rd = New clsReader
    Select Case UCase$(src)
        Case "FILE"
            Dim path As String, kind As String
            path = CfgGet("SourcePath")
            kind = CfgGet("SourceKind")
            If kind = "CSV" Then
                rd.OpenCsv path, CfgGet("Delimiter", ","), gNCols, True, CfgGet("Encoding", "utf-8"), CLng(Val(CfgGet("LineSep", "10")))
            Else
                Dim wb As Workbook, own As Boolean
                Set wb = OpenReadOnly(path, own)
                Set ws = wb.Worksheets(CfgGet("SourceSheet"))
                lastR = LastUsedRow(ws)
                rd.OpenSheet ws, 2, lastR, gNCols, wb, own
            End If
        Case "DATA", "CLEAN"
            Set ws = ThisWorkbook.Worksheets(IIf(UCase$(src) = "DATA", "Data", "Clean"))
            lastR = LastUsedRow(ws)
            rd.OpenSheet ws, 2, lastR, gNCols
    End Select
    rd.Stride = stride
    Set OpenSource = rd
End Function

Public Function LastUsedRow(ByVal ws As Worksheet) As Long
    Dim f As Range
    On Error Resume Next
    Set f = ws.Cells.Find("*", LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    On Error GoTo 0
    If f Is Nothing Then LastUsedRow = 1 Else LastUsedRow = f.Row
End Function

Public Function LastUsedCol(ByVal ws As Worksheet) As Long
    Dim f As Range
    On Error Resume Next
    Set f = ws.Cells.Find("*", LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    On Error GoTo 0
    If f Is Nothing Then LastUsedCol = 1 Else LastUsedCol = f.Column
End Function

' Reads the next chunk, typed. Returns Empty at the end.
Public Function NextTyped(ByVal rd As clsReader, ByVal maxRows As Long) As Variant
    Dim arr As Variant
    arr = rd.ReadChunk(maxRows)
    If IsEmpty(arr) Then NextTyped = Empty: Exit Function
    ' sheet sources too: numbers or dates stored as text must not count as errors
    TypeConvertChunk arr, rd.ChunkRows
    NextTyped = arr
End Function

' Which source is analysed: FILE (full file), DATA or CLEAN.
Public Function ActiveSourceName() As String
    Dim s As String
    s = UCase$(CfgGet("ActiveSource", "FILE"))
    If s = "CLEAN" And Not SheetExists("Clean") Then s = "DATA"
    If s = "DATA" And Not SheetExists("Data") Then s = "FILE"
    ActiveSourceName = s
End Function

' Estimated number of data rows in a source.
Public Function SourceRows(ByVal src As String) As Double
    Select Case UCase$(src)
        Case "FILE": SourceRows = Val(CfgGet("EstRows", "0"))
        Case "DATA": SourceRows = Val(CfgGet("DataLoadedRows", "0"))
        Case "CLEAN": SourceRows = Val(CfgGet("CleanRowsAfter", "0"))
    End Select
End Function

' Row-sampling stride for the heavy scans (profile / analyse).
' ScanMode: AUTO (default) | FULL | a number = scan 1 row in N.
Public Function AutoStride(ByVal src As String) As Long
    Dim m As String, est As Double, target As Double
    m = UCase$(Trim$(CfgGet("ScanMode", "AUTO")))
    If m = "FULL" Then AutoStride = 1: Exit Function
    If IsNumeric(m) Then
        AutoStride = CLng(m): If AutoStride < 1 Then AutoStride = 1
        Exit Function
    End If
    est = SourceRows(src)
    target = CfgGetLong("ScanTarget", 600000)
    If est <= target * 1.4 Then AutoStride = 1 Else AutoStride = CLng(Int(est / target + 0.999))
End Function

Public Function GranWord(ByVal gran As String) As String
    Select Case gran
        Case "Day": GranWord = "daily"
        Case "HourOfDay": GranWord = "by hour of day"
        Case Else: GranWord = LCase$(gran) & "ly"
    End Select
End Function
