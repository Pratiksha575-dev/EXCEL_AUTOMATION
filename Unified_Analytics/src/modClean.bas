Attribute VB_Name = "modClean"
Option Explicit
'==============================================================================
' modClean - STEP 3: rule-driven cleaning. Rules are generated per column from
' the Schema (type/role/missing %) and can be edited in the CleanRules sheet.
' The original "Data" sheet is never modified; results go to "Clean".
'==============================================================================
Private Const RULE_HDR As Long = 7           ' header row of the rules table
Private Const LOG_LIMIT As Long = 50000

Private mLogN As Long
Private mLog() As Variant
Private mSummary As Object                   ' "col|action" -> count
Private mBlankRow() As Boolean              ' rows that were completely empty in the raw data

'--------------------------------------------------------------- rules sheet --
Public Sub BuildCleanRules()
    Dim ws As Worksheet, c As Long, r As Long, miss As Double, schema As Worksheet
    If Not HasData() Then Notify "Please load a dataset first (Step 1).", vbExclamation: Exit Sub
    Set schema = ThisWorkbook.Worksheets("Schema")
    Set ws = FreshSheet("CleanRules")
    ws.Range("A1").Value = "Cleaning Rules"
    StyleTitle ws.Range("A1"), 16
    ws.Range("A2").Value = "Remove duplicate rows": ws.Range("B2").Value = "Y"
    ws.Range("A3").Value = "Drop completely empty rows": ws.Range("B3").Value = "Y"
    ws.Range("A4").Value = "Treat '?', NA, N/A, null, none, - as missing": ws.Range("B4").Value = "Y"
    ws.Range("A5").Value = "Edit the yellow cells, then click 'Run cleaning'. Defaults were chosen from each column's type, role and missing %."
    ws.Range("A5").Font.Italic = True
    ws.Range("B2:B4").Interior.Color = RGB(255, 249, 219)
    ListValidation ws.Range("B2:B4"), "Y,N"

    Dim hdr As Variant
    hdr = Array("Column", "Type", "Role", "Trim spaces", "Letter case", "Missing values", "Fill value", "Type errors", _
                "Min allowed", "Max allowed", "Out of range", "Outliers (IQR)", "Pattern (regex)", "Pattern mismatch")
    For c = 0 To UBound(hdr): ws.Cells(RULE_HDR, c + 1).Value = hdr(c): Next c
    StyleHeader ws.Range(ws.Cells(RULE_HDR, 1), ws.Cells(RULE_HDR, 14))

    r = RULE_HDR
    For c = 1 To gNCols
        If gUse(c) Then
            r = r + 1
            miss = Val(CStr(schema.Cells(c + 1, 6).Value))
            AsText ws.Cells(r, 1)
            ws.Cells(r, 1).Value = gHeaders(c): ws.Cells(r, 2).Value = gTypes(c): ws.Cells(r, 3).Value = gRoles(c)
            ws.Cells(r, 4).Value = IIf(gTypes(c) = "Text", "Y", "N")
            ws.Cells(r, 5).Value = "None"
            Select Case True
                Case gRoles(c) = "Measure"
                    ws.Cells(r, 6).Value = IIf(miss > 0 And miss <= 0.4, "Median", "Keep")
                Case gRoles(c) = "Category"
                    ws.Cells(r, 6).Value = IIf(miss > 0, "Fixed value", "Keep")
                    If miss > 0 Then ws.Cells(r, 7).NumberFormat = "@": ws.Cells(r, 7).Value = "Unknown"
                Case Else
                    ws.Cells(r, 6).Value = "Keep"
            End Select
            ws.Cells(r, 8).Value = "Blank"
            ws.Cells(r, 11).Value = "Keep"
            ws.Cells(r, 12).Value = "Keep"
            ws.Cells(r, 14).Value = "Keep"
        End If
    Next c
    If r > RULE_HDR Then
        ws.Range(ws.Cells(RULE_HDR + 1, 4), ws.Cells(r, 14)).Interior.Color = RGB(255, 249, 219)
        ListValidation ws.Range(ws.Cells(RULE_HDR + 1, 4), ws.Cells(r, 4)), "Y,N"
        ListValidation ws.Range(ws.Cells(RULE_HDR + 1, 5), ws.Cells(r, 5)), "None,UPPER,lower,Proper"
        ListValidation ws.Range(ws.Cells(RULE_HDR + 1, 6), ws.Cells(r, 6)), "Keep,Remove row,Mean,Median,Mode,Fixed value"
        ListValidation ws.Range(ws.Cells(RULE_HDR + 1, 8), ws.Cells(r, 8)), "Keep,Blank,Remove row"
        ListValidation ws.Range(ws.Cells(RULE_HDR + 1, 11), ws.Cells(r, 11)), "Keep,Blank,Cap to limit,Remove row"
        ListValidation ws.Range(ws.Cells(RULE_HDR + 1, 12), ws.Cells(r, 12)), "Keep,Cap to fences,Remove row"
        ListValidation ws.Range(ws.Cells(RULE_HDR + 1, 14), ws.Cells(r, 14)), "Keep,Blank,Remove row"
        ws.Range(ws.Cells(RULE_HDR + 1, 7), ws.Cells(r, 7)).NumberFormat = "@"
        ws.Range(ws.Cells(RULE_HDR + 1, 13), ws.Cells(r, 13)).NumberFormat = "@"
    End If
    ws.Columns("A").ColumnWidth = 40
    ws.Columns("B:C").ColumnWidth = 11
    ws.Columns("D:N").ColumnWidth = 15
    ws.Rows(RULE_HDR).RowHeight = 30
    On Error Resume Next
    ws.Activate
    ws.Range("A1").Select
    On Error GoTo 0
End Sub

Private Sub ListValidation(ByVal rng As Range, ByVal lst As String)
    With rng.Validation
        .Delete
        .Add xlValidateList, xlValidAlertStop, xlBetween, lst
    End With
End Sub

Private Sub AddLog(ByVal row As Long, ByVal col As String, ByVal oldV As Variant, ByVal newV As Variant, ByVal action As String)
    Dim k As String
    If row >= 2 Then If mBlankRow(row - 1) Then Exit Sub      ' it is removed anyway
    k = col & "|" & action
    mSummary(k) = mSummary(k) + 1
    If mLogN < LOG_LIMIT Then
        mLogN = mLogN + 1
        mLog(mLogN, 1) = row
        mLog(mLogN, 2) = col
        mLog(mLogN, 3) = "'" & CStr(oldV)
        mLog(mLogN, 4) = "'" & CStr(newV)
        mLog(mLogN, 5) = action
    End If
End Sub

Private Sub Bump(ByVal col As String, ByVal action As String, ByVal n As Long)
    Dim k As String
    k = col & "|" & action
    mSummary(k) = mSummary(k) + n
End Sub

' same result as the worksheet TRIM function, without a call into Excel for every cell
Private Function SquashSpaces(ByVal s As String) As String
    s = Trim$(s)
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    SquashSpaces = s
End Function

'-------------------------------------------------------------------- run ----
Public Sub RunClean()
    Dim wsD As Worksheet, wsC As Worksheet, wsR As Worksheet
    Dim n As Long, c As Long, rr As Long, r As Long, t0 As Double
    Dim keep() As Boolean, rowKey() As String, doDup As Boolean, doEmpty As Boolean, stdMissing As Boolean

    If Not HasData() Then Notify "Please load a dataset first (Step 1).", vbExclamation: Exit Sub
    If Not EnsureData() Then Exit Sub
    If Not SheetExists("CleanRules") Then BuildCleanRules
    t0 = Timer
    FastOn
    On Error GoTo fail

    ' quality BEFORE (profile on the Data sheet)
    CfgSet "ActiveSource", "DATA"
    Dim savedQuiet As Boolean: savedQuiet = gQuiet: gQuiet = True
    RunProfile
    gQuiet = savedQuiet
    CfgSet "QB_Overall", CfgGet("Q_Overall"): CfgSet "QB_Completeness", CfgGet("Q_Completeness")
    CfgSet "QB_Validity", CfgGet("Q_Validity"): CfgSet "QB_Uniqueness", CfgGet("Q_Uniqueness")
    CfgSet "QB_Consistency", CfgGet("Q_Consistency"): CfgSet "QB_Dups", CfgGet("DupRows")
    CfgSet "QB_Missing", CfgGet("TotalMissing")

    Set wsD = ThisWorkbook.Worksheets("Data")
    Set wsR = ThisWorkbook.Worksheets("CleanRules")
    n = LastUsedRow(wsD) - 1
    If n < 1 Then Notify "The Data sheet is empty.", vbExclamation: FastOff: Exit Sub

    DeleteSheetIfExists "Clean"
    wsD.Copy After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    Set wsC = ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    wsC.Name = "Clean"

    doDup = (UCase$(CStr(wsR.Range("B2").Value)) = "Y")
    doEmpty = (UCase$(CStr(wsR.Range("B3").Value)) = "Y")
    stdMissing = (UCase$(CStr(wsR.Range("B4").Value)) = "Y")

    ReDim keep(1 To n)
    For r = 1 To n: keep(r) = True: Next r
    If doDup Then ReDim rowKey(1 To n)

    Set mSummary = CreateObject("Scripting.Dictionary")
    mLogN = 0
    ReDim mLog(1 To LOG_LIMIT, 1 To 5)

    ' map rule rows by column name
    Dim ruleRow As Object: Set ruleRow = CreateObject("Scripting.Dictionary")
    ruleRow.CompareMode = vbTextCompare
    Dim lastRule As Long: lastRule = wsR.Cells(wsR.Rows.Count, 1).End(xlUp).Row
    For rr = RULE_HDR + 1 To lastRule
        ruleRow(CStr(wsR.Cells(rr, 1).Value)) = rr
    Next rr

    Dim colArr As Variant, one() As Variant
    ' empty rows are judged on the raw values, before any missing value gets filled
    ReDim mBlankRow(1 To n)
    If doEmpty Then
        For r = 1 To n: mBlankRow(r) = True: Next r
        For c = 1 To gNCols
            colArr = wsC.Range(wsC.Cells(2, c), wsC.Cells(n + 1, c)).Value2
            If Not IsArray(colArr) Then
                ReDim one(1 To 1, 1 To 1): one(1, 1) = colArr: colArr = one
            End If
            For r = 1 To n
                If mBlankRow(r) Then
                    If VarType(colArr(r, 1)) = vbString Then
                        If Len(colArr(r, 1)) > 0 Then If Not (stdMissing And IsMissingTok(CStr(colArr(r, 1)))) Then mBlankRow(r) = False
                    ElseIf Not IsEmpty(colArr(r, 1)) Then
                        mBlankRow(r) = False
                    End If
                End If
            Next r
        Next c
    End If
    ' every column takes part in the empty-row and duplicate tests, even unused ones
    For c = 1 To gNCols
        ProgressFraction (c - 1) / gNCols
        Status "Cleaning column " & c & " / " & gNCols & ": " & gHeaders(c)
        colArr = wsC.Range(wsC.Cells(2, c), wsC.Cells(n + 1, c)).Value2
        If Not IsArray(colArr) Then
            ReDim one(1 To 1, 1 To 1): one(1, 1) = colArr: colArr = one
        End If
        If gUse(c) And ruleRow.Exists(gHeaders(c)) Then
            CleanColumn colArr, n, c, wsR, CLng(ruleRow(gHeaders(c))), keep, stdMissing
        End If
        If doDup Then
            For r = 1 To n: rowKey(r) = rowKey(r) & CStr(colArr(r, 1)) & Chr$(1): Next r
        End If
        If gUse(c) Then
            GuardFormulas colArr
            wsC.Range(wsC.Cells(2, c), wsC.Cells(n + 1, c)).Value2 = colArr
        End If
    Next c

    If doEmpty Then
        Dim empt As Long
        For r = 1 To n
            If mBlankRow(r) Then keep(r) = False: empt = empt + 1
        Next r
        If empt > 0 Then Bump "(all columns)", "Empty row removed", empt
    End If
    If doDup Then
        Dim seen As Object, dupN As Long
        Set seen = CreateObject("Scripting.Dictionary")
        For r = 1 To n
            If keep(r) Then
                If seen.Exists(rowKey(r)) Then
                    keep(r) = False: dupN = dupN + 1
                    AddLog r + 1, "(row)", "duplicate", "removed", "Duplicate row removed"
                Else
                    seen.Add rowKey(r), 1
                End If
            End If
        Next r
        Erase rowKey
    End If

    ' compact removed rows
    Dim removed As Long, m As Long
    For r = 1 To n: If Not keep(r) Then removed = removed + 1
    Next r
    If removed > 0 Then
        m = n - removed
        Dim src As Variant, dst() As Variant, k As Long
        For c = 1 To gNCols
            src = wsC.Range(wsC.Cells(2, c), wsC.Cells(n + 1, c)).Value2
            If m > 0 Then
                ReDim dst(1 To m, 1 To 1)
                k = 0
                For r = 1 To n
                    If keep(r) Then k = k + 1: dst(k, 1) = src(r, 1)
                Next r
            End If
            wsC.Range(wsC.Cells(2, c), wsC.Cells(n + 1, c)).ClearContents
            If m > 0 Then
                GuardFormulas dst
                wsC.Range(wsC.Cells(2, c), wsC.Cells(m + 1, c)).Value2 = dst
            End If
        Next c
    End If
    WriteRowMap keep, n, n - removed
    CfgSet "CleanRowsBefore", CStr(n)
    CfgSet "CleanRowsAfter", CStr(n - removed)
    CfgSet "ActiveSource", "CLEAN"

    ' quality AFTER
    gQuiet = True
    RunProfile
    gQuiet = savedQuiet
    CfgSet "QA_Overall", CfgGet("Q_Overall"): CfgSet "QA_Completeness", CfgGet("Q_Completeness")
    CfgSet "QA_Validity", CfgGet("Q_Validity"): CfgSet "QA_Uniqueness", CfgGet("Q_Uniqueness")
    CfgSet "QA_Consistency", CfgGet("Q_Consistency"): CfgSet "QA_Dups", CfgGet("DupRows")
    CfgSet "QA_Missing", CfgGet("TotalMissing")

    WriteChangeLog n, n - removed, Timer - t0
    wsC.Rows(1).RowHeight = 28
    FastOff
    LogMsg "Cleaning done: " & Format$(n, "#,##0") & " -> " & Format$(n - removed, "#,##0") & " rows; quality " & _
           Format$(Val(CfgGet("QB_Overall")), "0.0%") & " -> " & Format$(Val(CfgGet("QA_Overall")), "0.0%")
    Notify "Cleaning complete." & vbCrLf & "Rows: " & Format$(n, "#,##0") & " -> " & Format$(n - removed, "#,##0") & vbCrLf & _
        "Quality score: " & Format$(Val(CfgGet("QB_Overall")), "0.0%") & " -> " & Format$(Val(CfgGet("QA_Overall")), "0.0%") & vbCrLf & _
        "See the ChangeLog sheet. The cleaned data is on the Clean sheet (Data is untouched)."
    Exit Sub
fail:
    Dim msg As String: msg = Err.Description & " [col " & c & ", row " & r & "]"
    On Error GoTo -1
    On Error Resume Next
    gQuiet = savedQuiet
    FastOff
    Notify "Cleaning failed: " & msg, vbCritical
End Sub

' Hidden sheet: which Data row each Clean row came from, so "raw vs clean" lines up
Private Sub WriteRowMap(ByRef keep() As Boolean, ByVal n As Long, ByVal m As Long)
    Dim ws As Worksheet, a() As Variant, r As Long, k As Long
    Set ws = FreshSheet("RowMap")
    ws.Range("A1").Value = "Data sheet row"
    If m > 0 Then
        ReDim a(1 To m, 1 To 1)
        For r = 1 To n
            If keep(r) Then k = k + 1: a(k, 1) = r + 1
        Next r
        ws.Range("A2").Resize(m, 1).Value2 = a
    End If
    ws.Visible = xlSheetHidden
End Sub

Private Sub CleanColumn(ByRef a As Variant, ByVal n As Long, ByVal c As Long, ByVal wsR As Worksheet, ByVal rr As Long, _
                        ByRef keep() As Boolean, ByVal stdMissing As Boolean)
    Dim nm As String, typ As String
    Dim doTrim As Boolean, casing As String, missAct As String, fillV As String, errAct As String
    Dim minV As Variant, maxV As Variant, rangeAct As String, outAct As String, pat As String, patAct As String
    Dim r As Long, v As Variant, s As String, d As Double

    nm = gHeaders(c): typ = gTypes(c)
    doTrim = (UCase$(CStr(wsR.Cells(rr, 4).Value)) = "Y")
    casing = CStr(wsR.Cells(rr, 5).Value)
    missAct = CStr(wsR.Cells(rr, 6).Value)
    fillV = CStr(wsR.Cells(rr, 7).Value)
    errAct = CStr(wsR.Cells(rr, 8).Value)
    minV = wsR.Cells(rr, 9).Value: maxV = wsR.Cells(rr, 10).Value
    rangeAct = CStr(wsR.Cells(rr, 11).Value)
    outAct = CStr(wsR.Cells(rr, 12).Value)
    pat = CStr(wsR.Cells(rr, 13).Value)
    patAct = CStr(wsR.Cells(rr, 14).Value)

    Dim isNum As Boolean, isDt As Boolean
    isNum = IsNumericType(typ): isDt = IsDateType(typ)

    ' ---- 1. standardise placeholders / whitespace / case -------------------
    Dim cntV As Long
    For r = 1 To n
        v = a(r, 1)
        If VarType(v) = vbString Then
            s = v
            If doTrim And Not isNum And Not isDt Then
                Dim t As String
                t = SquashSpaces(s)
                If t <> s Then AddLog r + 1, nm, s, t, "Trimmed spaces": s = t: a(r, 1) = s
            End If
            If stdMissing And IsMissingTok(s) Then
                AddLog r + 1, nm, s, "", "Placeholder -> blank"
                a(r, 1) = Empty
            ElseIf Not isNum And Not isDt Then
                Select Case casing
                    Case "UPPER": t = UCase$(s)
                    Case "lower": t = LCase$(s)
                    Case "Proper": t = StrConv(s, vbProperCase)
                    Case Else: t = s
                End Select
                If t <> s Then AddLog r + 1, nm, s, t, "Case changed": a(r, 1) = t
            End If
        End If
    Next r

    ' ---- 2. type errors ---------------------------------------------------
    If isNum Or isDt Then
        For r = 1 To n
            v = a(r, 1)
            If VarType(v) = vbString Then
                If errAct = "Blank" Then
                    AddLog r + 1, nm, v, "", "Type error -> blank": a(r, 1) = Empty
                ElseIf errAct = "Remove row" Then
                    If keep(r) Then AddLog r + 1, nm, v, "", "Type error -> row removed": keep(r) = False
                Else
                    Bump nm, "Type error kept", 1
                End If
            End If
        Next r
    End If

    ' ---- 3. regex pattern (text) ---------------------------------------------
    If Len(pat) > 0 And Not isNum And Not isDt And patAct <> "Keep" Then
        Dim re As Object: Set re = CreateObject("VBScript.RegExp")
        re.Pattern = pat: re.IgnoreCase = True: re.Global = False
        For r = 1 To n
            v = a(r, 1)
            If Not IsEmpty(v) Then
                If Not re.Test(CStr(v)) Then
                    If patAct = "Blank" Then
                        AddLog r + 1, nm, v, "", "Pattern mismatch -> blank": a(r, 1) = Empty
                    ElseIf patAct = "Remove row" Then
                        If keep(r) Then AddLog r + 1, nm, v, "", "Pattern mismatch -> row removed": keep(r) = False
                    End If
                End If
            End If
        Next r
    End If

    ' ---- 4. range + outliers (numeric) -----------------------------------------
    If isNum Then
        Dim hasMin As Boolean, hasMax As Boolean
        hasMin = (Len(CStr(minV)) > 0 And IsNumeric(minV))
        hasMax = (Len(CStr(maxV)) > 0 And IsNumeric(maxV))
        If (hasMin Or hasMax) And rangeAct <> "Keep" Then
            For r = 1 To n
                v = a(r, 1)
                If VarType(v) = vbDouble Then
                    d = v
                    If hasMin And d < CDbl(minV) Then
                        If rangeAct = "Blank" Then
                            AddLog r + 1, nm, d, "", "Out of range -> blank": a(r, 1) = Empty
                        ElseIf rangeAct = "Cap to limit" Then
                            AddLog r + 1, nm, d, CDbl(minV), "Out of range -> capped": a(r, 1) = CDbl(minV)
                        ElseIf keep(r) Then
                            AddLog r + 1, nm, d, "", "Out of range -> row removed": keep(r) = False
                        End If
                    ElseIf hasMax And d > CDbl(maxV) Then
                        If rangeAct = "Blank" Then
                            AddLog r + 1, nm, d, "", "Out of range -> blank": a(r, 1) = Empty
                        ElseIf rangeAct = "Cap to limit" Then
                            AddLog r + 1, nm, d, CDbl(maxV), "Out of range -> capped": a(r, 1) = CDbl(maxV)
                        ElseIf keep(r) Then
                            AddLog r + 1, nm, d, "", "Out of range -> row removed": keep(r) = False
                        End If
                    End If
                End If
            Next r
        End If

        ' outliers by IQR (fences from a sorted copy of all numeric values)
        If gRoles(c) = "Measure" Or outAct <> "Keep" Then
            Dim vals() As Double, cnt As Long, q1 As Double, q3 As Double, lo As Double, hi As Double
            ReDim vals(1 To n)
            cnt = 0
            For r = 1 To n
                If VarType(a(r, 1)) = vbDouble Then cnt = cnt + 1: vals(cnt) = a(r, 1)
            Next r
            If cnt >= 8 Then
                ReDim Preserve vals(1 To cnt)
                QuickSortD vals, 1, cnt
                q1 = PercentileSorted(vals, cnt, 0.25): q3 = PercentileSorted(vals, cnt, 0.75)
                lo = q1 - 1.5 * (q3 - q1): hi = q3 + 1.5 * (q3 - q1)
                Dim outN As Long: outN = 0
                For r = 1 To n
                    If VarType(a(r, 1)) = vbDouble Then
                        d = a(r, 1)
                        If d < lo Or d > hi Then
                            outN = outN + 1
                            If outAct = "Cap to fences" Then
                                Dim nv As Double: nv = IIf(d < lo, lo, hi)
                                AddLog r + 1, nm, d, nv, "Outlier capped": a(r, 1) = nv
                            ElseIf outAct = "Remove row" Then
                                If keep(r) Then AddLog r + 1, nm, d, "", "Outlier -> row removed": keep(r) = False
                            End If
                        End If
                    End If
                Next r
                If outAct = "Keep" And outN > 0 Then Bump nm, "Outliers detected (kept)", outN
            End If
            Erase vals
        End If
    End If

    ' ---- 5. missing values -------------------------------------------------------
    If missAct <> "Keep" Then
        Dim fill As Variant, haveFill As Boolean
        If missAct = "Remove row" Then
            For r = 1 To n
                If IsEmpty(a(r, 1)) Then
                    If keep(r) Then AddLog r + 1, nm, "", "", "Missing -> row removed": keep(r) = False
                End If
            Next r
        Else
            Select Case missAct
                Case "Mean", "Median"
                    If isNum Then
                        Dim vv() As Double, k As Long, sum As Double
                        ReDim vv(1 To n)
                        For r = 1 To n
                            If VarType(a(r, 1)) = vbDouble Then k = k + 1: vv(k) = a(r, 1): sum = sum + a(r, 1)
                        Next r
                        If k > 0 Then
                            If missAct = "Mean" Then
                                fill = sum / k
                            Else
                                ReDim Preserve vv(1 To k)
                                QuickSortD vv, 1, k
                                fill = PercentileSorted(vv, k, 0.5)
                            End If
                            If typ = "Integer" Then fill = Round(CDbl(fill), 0)
                            haveFill = True
                        End If
                    End If
                Case "Mode"
                    Dim dm As Object, key As Variant, best As Long
                    Set dm = CreateObject("Scripting.Dictionary")
                    For r = 1 To n
                        If Not IsEmpty(a(r, 1)) Then dm(a(r, 1)) = dm(a(r, 1)) + 1
                    Next r
                    For Each key In dm.Keys
                        If dm(key) > best Then best = dm(key): fill = key: haveFill = True
                    Next key
                Case "Fixed value"
                    If Len(fillV) > 0 Then
                        If isNum Then
                            If IsNumeric(fillV) Then fill = CDbl(fillV): haveFill = True
                        ElseIf isDt Then
                            If IsDate(fillV) Then fill = CDbl(CDate(fillV)): haveFill = True
                        Else
                            fill = fillV: haveFill = True
                        End If
                    End If
            End Select
            If haveFill Then
                For r = 1 To n
                    If IsEmpty(a(r, 1)) Then AddLog r + 1, nm, "", fill, "Missing filled (" & missAct & ")": a(r, 1) = fill
                Next r
            End If
        End If
    End If
End Sub

'---------------------------------------------------------------- change log --
Private Sub WriteChangeLog(ByVal rowsBefore As Long, ByVal rowsAfter As Long, ByVal secs As Double)
    Dim ws As Worksheet, k As Variant, r As Long, i As Long
    Set ws = FreshSheet("ChangeLog")
    ws.Range("A1").Value = "Cleaning Report"
    StyleTitle ws.Range("A1"), 18
    ws.Range("A2").Value = "Dataset: " & CfgGet("DatasetName") & "   |   Run time: " & Format$(secs, "0.0") & " s"
    ws.Range("A2").Font.Italic = True

    ws.Range("A4:D4").Value = Array("Measure", "Before", "After", "Change")
    StyleHeader ws.Range("A4:D4")
    ws.Range("A5:D5").Value = Array("Rows", rowsBefore, rowsAfter, rowsAfter - rowsBefore)
    ws.Range("A6:D6").Value = Array("Overall quality score", Val(CfgGet("QB_Overall")), Val(CfgGet("QA_Overall")), Val(CfgGet("QA_Overall")) - Val(CfgGet("QB_Overall")))
    ws.Range("A7:D7").Value = Array("Completeness", Val(CfgGet("QB_Completeness")), Val(CfgGet("QA_Completeness")), Val(CfgGet("QA_Completeness")) - Val(CfgGet("QB_Completeness")))
    ws.Range("A8:D8").Value = Array("Validity", Val(CfgGet("QB_Validity")), Val(CfgGet("QA_Validity")), Val(CfgGet("QA_Validity")) - Val(CfgGet("QB_Validity")))
    If CfgGet("QB_Uniqueness") = "n/a" Or CfgGet("QA_Uniqueness") = "n/a" Then
        ws.Range("A9:D9").Value = Array("Uniqueness", "not checked", "not checked", "-")
    Else
        ws.Range("A9:D9").Value = Array("Uniqueness", Val(CfgGet("QB_Uniqueness")), Val(CfgGet("QA_Uniqueness")), Val(CfgGet("QA_Uniqueness")) - Val(CfgGet("QB_Uniqueness")))
    End If
    ws.Range("A10:D10").Value = Array("Consistency", Val(CfgGet("QB_Consistency")), Val(CfgGet("QA_Consistency")), Val(CfgGet("QA_Consistency")) - Val(CfgGet("QB_Consistency")))
    ws.Range("A11:D11").Value = Array("Missing cells", Val(CfgGet("QB_Missing")), Val(CfgGet("QA_Missing")), Val(CfgGet("QA_Missing")) - Val(CfgGet("QB_Missing")))
    ws.Range("B5:D5,B11:D11").NumberFormat = "#,##0"
    ws.Range("B6:D10").NumberFormat = "0.0%"

    ws.Range("A13:C13").Value = Array("Column", "Action", "Count")
    StyleHeader ws.Range("A13:C13")
    r = 13
    For Each k In mSummary.Keys
        r = r + 1
        i = InStrRev(CStr(k), "|")            ' column names may contain "|" themselves
        AsText ws.Cells(r, 1)
        ws.Cells(r, 1).Value = Left$(CStr(k), i - 1): ws.Cells(r, 2).Value = Mid$(CStr(k), i + 1): ws.Cells(r, 3).Value = mSummary(k)
    Next k
    If r = 13 Then ws.Cells(14, 1).Value = "No changes were needed."
    ws.Range("C14:C" & r).NumberFormat = "#,##0"

    ' detailed log
    ws.Range("F13:J13").Value = Array("Row", "Column", "Old value", "New value", "Action")
    StyleHeader ws.Range("F13:J13")
    If mLogN > 0 Then
        Dim out() As Variant
        ReDim out(1 To mLogN, 1 To 5)
        Dim rr As Long
        For rr = 1 To mLogN
            For i = 1 To 5: out(rr, i) = mLog(rr, i): Next i
        Next rr
        ws.Range("G14").Resize(mLogN, 4).NumberFormat = "@"
        For rr = 1 To mLogN           ' text format already protects them: drop the apostrophes
            If Left$(out(rr, 3), 1) = "'" Then out(rr, 3) = Mid$(out(rr, 3), 2)
            If Left$(out(rr, 4), 1) = "'" Then out(rr, 4) = Mid$(out(rr, 4), 2)
        Next rr
        ws.Range("F14").Resize(mLogN, 5).Value = out
    End If
    ws.Range("F12").Value = "Detailed change log" & IIf(mLogN >= LOG_LIMIT, " (first " & Format$(LOG_LIMIT, "#,##0") & " changes shown; totals on the left are complete)", "")
    ws.Range("F12").Font.Bold = True
    ws.Columns("A").ColumnWidth = 34: ws.Columns("B").ColumnWidth = 30: ws.Columns("C:D").ColumnWidth = 14
    ws.Columns("E").ColumnWidth = 4: ws.Columns("F").ColumnWidth = 8: ws.Columns("G").ColumnWidth = 28
    ws.Columns("H:I").ColumnWidth = 20: ws.Columns("J").ColumnWidth = 36
    Erase mLog
End Sub
