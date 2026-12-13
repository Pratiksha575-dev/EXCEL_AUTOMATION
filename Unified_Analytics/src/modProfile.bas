Attribute VB_Name = "modProfile"
Option Explicit
'==============================================================================
' modProfile - STEP 2: full-scan data profile + quality scorecard.
' Streams the whole source (any size) in chunks; works on any columns.
'==============================================================================
Private Const CHUNK As Long = 50000
Private Const RES_CAP As Long = 20000
Private Const DICT_CAP As Long = 5000
Private Const DUP_ROW_LIMIT As Long = 300000
Private mDistinct() As Double      ' exact distinct counts from the fast route
Private mNoValid As Boolean        ' True when type errors cannot be counted

Public Sub RunProfile()
    Dim rd As clsReader, arr As Variant, nr As Long, r As Long, c As Long
    Dim src As String, t0 As Double, totalRows As Double

    If Not HasData() Then Notify "Please load a dataset first (Step 1).", vbExclamation: Exit Sub
    t0 = Timer
    src = ActiveSourceName()
    FastOn
    On Error GoTo fail
    ReDim mDistinct(1 To gNCols)
    mNoValid = False
    If UseBigEngine() Then
        If BigLoad() Then
            BigProfile src, t0
            FastOff
            Exit Sub
        End If
    End If

    ' ---- per-column accumulators ----------------------------------------
    Dim cMiss() As Double, cMissTok() As Double, cN() As Double, cErr() As Double, cWs() As Double
    Dim cMin() As Double, cMax() As Double, cSum() As Double, cSq() As Double
    Dim res() As Variant, resN() As Long, seen() As Double, dict() As Object, capped() As Boolean
    Dim isNum() As Boolean, isDt() As Boolean, needDict() As Boolean, errEx() As String
    ReDim cMiss(1 To gNCols): ReDim cMissTok(1 To gNCols): ReDim cN(1 To gNCols)
    ReDim cErr(1 To gNCols): ReDim cWs(1 To gNCols)
    ReDim cMin(1 To gNCols): ReDim cMax(1 To gNCols): ReDim cSum(1 To gNCols): ReDim cSq(1 To gNCols)
    ReDim res(1 To gNCols): ReDim resN(1 To gNCols): ReDim seen(1 To gNCols)
    ReDim dict(1 To gNCols): ReDim capped(1 To gNCols)
    ReDim isNum(1 To gNCols): ReDim isDt(1 To gNCols): ReDim needDict(1 To gNCols): ReDim errEx(1 To gNCols)

    Dim dummy() As Double
    For c = 1 To gNCols
        cMin(c) = 1E+300: cMax(c) = -1E+300
        isNum(c) = IsNumericType(gTypes(c))
        isDt(c) = IsDateType(gTypes(c))
        If gUse(c) Then
            If isNum(c) And gRoles(c) = "Measure" Then
                ReDim dummy(1 To RES_CAP)
                res(c) = dummy
            End If
            needDict(c) = (Not isDt(c)) And (gRoles(c) = "Category" Or gRoles(c) = "ID" Or gRoles(c) = "Text" Or Not isNum(c))
            If needDict(c) Then Set dict(c) = CreateObject("Scripting.Dictionary")
        End If
    Next c

    ' duplicate-row detection (only when the dataset is small enough)
    Dim doDup As Boolean, dupDict As Object, dupRows As Double, key As String
    Dim stride As Long, scl As Double, seenTotal As Double
    stride = AutoStride(src)
    doDup = (stride = 1 And SourceRows(src) <= DUP_ROW_LIMIT)
    If doDup Then Set dupDict = CreateObject("Scripting.Dictionary")

    Rnd -1: Randomize 12345
    Set rd = OpenSource(src, stride)

    Do
        arr = NextTyped(rd, CHUNK)
        If IsEmpty(arr) Then Exit Do
        nr = rd.ChunkRows
        ProgressFraction rd.RowsRead / (Val(CfgGet("EstRows", "0")) + 1)
        Status "Profiling... " & Format$(rd.RowsRead, "#,##0") & " rows"
        Dim v As Variant, x As Double, vt As Long, s As String
        For c = 1 To gNCols
            If Not gUse(c) Then GoTo nextCol
            If isNum(c) Or isDt(c) Then
                For r = 1 To nr
                    v = arr(r, c)
                    vt = VarType(v)
                    If vt = vbDouble Then
                        x = v
                        cN(c) = cN(c) + 1
                        If x < cMin(c) Then cMin(c) = x
                        If x > cMax(c) Then cMax(c) = x
                        If isNum(c) Then
                            cSum(c) = cSum(c) + x
                            cSq(c) = cSq(c) + x * x
                            If IsArray(res(c)) Then
                                seen(c) = seen(c) + 1
                                ReservoirAddV res(c), resN(c), seen(c), x
                            End If
                        End If
                        If needDict(c) Then
                            If dict(c).Exists(x) Then
                                dict(c)(x) = dict(c)(x) + 1
                            ElseIf dict(c).Count < DICT_CAP Then
                                dict(c).Add x, 1
                            Else
                                capped(c) = True
                            End If
                        End If
                    ElseIf vt = vbEmpty Then
                        cMiss(c) = cMiss(c) + 1
                    ElseIf vt = vbString Then
                        s = v
                        If IsMissingTok(s) Then
                            cMiss(c) = cMiss(c) + 1: cMissTok(c) = cMissTok(c) + 1
                        Else
                            cErr(c) = cErr(c) + 1
                            If Len(errEx(c)) = 0 Then errEx(c) = Left$(s, 30)
                        End If
                    Else
                        cMiss(c) = cMiss(c) + 1
                    End If
                Next r
            Else
                For r = 1 To nr
                    v = arr(r, c)
                    vt = VarType(v)
                    If vt = vbEmpty Then
                        cMiss(c) = cMiss(c) + 1
                    Else
                        If vt <> vbString Then s = CStr(v) Else s = v
                        If IsMissingTok(s) Then
                            cMiss(c) = cMiss(c) + 1: cMissTok(c) = cMissTok(c) + 1
                        Else
                            cN(c) = cN(c) + 1
                            If Len(s) <> Len(Trim$(s)) Then cWs(c) = cWs(c) + 1
                            If dict(c).Exists(s) Then
                                dict(c)(s) = dict(c)(s) + 1
                            ElseIf dict(c).Count < DICT_CAP Then
                                dict(c).Add s, 1
                            Else
                                capped(c) = True
                            End If
                        End If
                    End If
                Next r
            End If
nextCol:
        Next c
        If doDup Then
            For r = 1 To nr
                key = ""
                For c = 1 To gNCols
                    key = key & CStr(arr(r, c)) & Chr$(1)
                Next c
                If dupDict.Exists(key) Then dupRows = dupRows + 1 Else dupDict.Add key, 1
            Next r
        End If
        totalRows = totalRows + nr
    Loop
    scl = rd.Stride: seenTotal = rd.TotalRowsSeen
    rd.CloseIt

    ' ---- write the Profile sheet ---------------------------------------
    WriteProfile src, totalRows, cN, cMiss, cMissTok, cErr, cWs, cMin, cMax, cSum, cSq, res, resN, dict, capped, errEx, doDup, dupRows, Timer - t0, scl, seenTotal
    FastOff
    Exit Sub
fail:
    Dim m As String: m = Err.Description & " (line state: row " & r & ", col " & c & ")"
    On Error GoTo -1
    On Error Resume Next
    If Not rd Is Nothing Then rd.CloseIt
    Trace "Profile failed: " & m
    FastOff
    Notify "Profile failed: " & m, vbCritical
End Sub

' Fast route: one DAX query per column on the Data Model (all rows)
Private Sub BigProfile(ByVal src As String, ByVal t0 As Double)
    Dim cMiss() As Double, cMissTok() As Double, cN() As Double, cErr() As Double, cWs() As Double
    Dim cMin() As Double, cMax() As Double, cSum() As Double, cSq() As Double
    Dim res() As Variant, resN() As Long, dict() As Object, capped() As Boolean, errEx() As String
    ReDim cMiss(1 To gNCols): ReDim cMissTok(1 To gNCols): ReDim cN(1 To gNCols)
    ReDim cErr(1 To gNCols): ReDim cWs(1 To gNCols)
    ReDim cMin(1 To gNCols): ReDim cMax(1 To gNCols): ReDim cSum(1 To gNCols): ReDim cSq(1 To gNCols)
    ReDim res(1 To gNCols): ReDim resN(1 To gNCols)
    ReDim dict(1 To gNCols): ReDim capped(1 To gNCols): ReDim errEx(1 To gNCols)

    mNoValid = True
    Dim c As Long, v As Variant, col As String, totalRows As Double, tok As String
    Dim needDict As Boolean, sampleQ As String, sCols As New Collection
    v = Dax("EVALUATE ROW(""n"", COUNTROWS(" & BT & "))")
    totalRows = Nz0(v(0, 0))
    tok = "{""?"", ""NA"", ""N/A"", ""null"", ""none"", ""nil"", ""-"", ""--"", ""nan"", ""#n/a"", ""missing"", ""#null!""}"

    For c = 1 To gNCols
        If Not gUse(c) Then GoTo nextCol
        Status "Profiling column " & c & " of " & gNCols & ": " & gHeaders(c)
        col = BC(c)
        needDict = (Not IsDateType(gTypes(c))) And (gRoles(c) = "Category" Or gRoles(c) = "ID" Or gRoles(c) = "Text" Or Not IsNumericType(gTypes(c)))
        If IsNumericType(gTypes(c)) Then
            v = Dax("EVALUATE ROW(""n"", COUNT(" & col & "), ""mn"", MIN(" & col & "), ""mx"", MAX(" & col & "), ""s"", SUM(" & col & "), ""sq"", SUMX(" & BT & ", " & col & " * " & col & "))")
            cN(c) = Nz0(v(0, 0)): cMiss(c) = totalRows - cN(c)
            If cN(c) > 0 Then cMin(c) = Nz0(v(1, 0)): cMax(c) = Nz0(v(2, 0)): cSum(c) = Nz0(v(3, 0)): cSq(c) = Nz0(v(4, 0))
            If gRoles(c) = "Measure" And cN(c) > 0 Then sCols.Add c
        ElseIf IsDateType(gTypes(c)) Then
            v = Dax("EVALUATE ROW(""b"", COUNTBLANK(" & col & "), ""mn"", MIN(" & col & "), ""mx"", MAX(" & col & "))")
            cMiss(c) = Nz0(v(0, 0)): cN(c) = totalRows - cMiss(c)
            If cN(c) > 0 Then cMin(c) = CDbl(v(1, 0)): cMax(c) = CDbl(v(2, 0))
        Else
            v = Dax("EVALUATE ROW(""b"", COUNTBLANK(" & col & "), ""p"", COUNTROWS(FILTER(" & BT & ", " & col & " IN " & tok & ")), " & _
                    """w"", COUNTROWS(FILTER(" & BT & ", NOT ISBLANK(" & col & ") && LEN(" & col & ") <> LEN(TRIM(" & col & ")))))")
            cMissTok(c) = Nz0(v(1, 0))
            cMiss(c) = Nz0(v(0, 0)) + cMissTok(c): cN(c) = totalRows - cMiss(c): cWs(c) = Nz0(v(2, 0))
        End If
        If needDict And cN(c) > 0 Then
            v = Dax("EVALUATE ROW(""d"", DISTINCTCOUNT(" & col & ") - IF(COUNTBLANK(" & col & ") > 0, 1, 0))")
            mDistinct(c) = Nz0(v(0, 0))
            v = Dax("EVALUATE TOPN(1, FILTER(SUMMARIZECOLUMNS(" & col & ", ""n"", COUNTROWS(" & BT & ")), NOT ISBLANK(" & col & ")), [n], DESC)")
            If Not IsEmpty(v) Then
                Set dict(c) = CreateObject("Scripting.Dictionary")
                dict(c).Add CStr(v(0, 0)), CLng(Nz0(v(1, 0)))
            End If
        End If
nextCol:
    Next c

    ' quartiles / outlier share from one evenly spaced sample of the measure columns
    If sCols.Count > 0 Then
        Status "Sampling for quartiles..."
        Dim i As Long, k As Long, rr As Long, nS As Long, a() As Double
        sampleQ = "EVALUATE SELECTCOLUMNS(FILTER(" & BT & ", " & BT & "[ua_s] = 1), ""r"", " & BT & "[ua_s]"
        For i = 1 To sCols.Count: sampleQ = sampleQ & ", ""m" & i & """, " & BC(sCols(i)): Next i
        v = Dax(sampleQ & ")")
        If Not IsEmpty(v) Then
            nS = UBound(v, 2) + 1
            For i = 1 To sCols.Count
                c = sCols(i)
                ReDim a(1 To nS): k = 0
                For rr = 0 To nS - 1
                    If Not IsNull(v(i, rr)) Then k = k + 1: a(k) = CDbl(v(i, rr))
                Next rr
                If k > 0 Then ReDim Preserve a(1 To k): res(c) = a: resN(c) = k
            Next i
        End If
    End If

    WriteProfile src, totalRows, cN, cMiss, cMissTok, cErr, cWs, cMin, cMax, cSum, cSq, res, resN, dict, capped, errEx, False, 0, Timer - t0, 1, totalRows
    ThisWorkbook.Worksheets("Profile").Range("A2").Value = ThisWorkbook.Worksheets("Profile").Range("A2").Value & _
        "   |   Power Query / Data Model: values that did not match the column type were loaded as blank (counted as missing). Quartiles here are from a sample; the KPI sheet has exact ones"
End Sub

Private Sub ReservoirAddV(ByRef holder As Variant, ByRef filled As Long, ByVal seenCount As Double, ByVal x As Double)
    ' holder is a Variant containing Double() ; operate through a local copy-free helper
    Dim j As Long
    If filled < RES_CAP Then
        filled = filled + 1
        holder(filled) = x
    Else
        j = Int(Rnd() * seenCount) + 1
        If j <= RES_CAP Then holder(j) = x
    End If
End Sub

Private Sub WriteProfile(ByVal src As String, ByVal totalRows As Double, _
        ByRef cN() As Double, ByRef cMiss() As Double, ByRef cMissTok() As Double, ByRef cErr() As Double, ByRef cWs() As Double, _
        ByRef cMin() As Double, ByRef cMax() As Double, ByRef cSum() As Double, ByRef cSq() As Double, _
        ByRef res() As Variant, ByRef resN() As Long, ByRef dict() As Object, ByRef capped() As Boolean, ByRef errEx() As String, _
        ByVal doDup As Boolean, ByVal dupRows As Double, ByVal secs As Double, ByVal scl As Double, ByVal seenTotal As Double)

    Dim ws As Worksheet, c As Long, outv() As Variant, row As Long
    Dim used As Long, totMiss As Double, totVals As Double, totTyped As Double, totErr As Double, totTxt As Double, totWs As Double
    Dim a() As Double, i As Long, q1 As Double, q2 As Double, q3 As Double, iqr As Double, lo As Double, hi As Double, outl As Long
    Dim mean As Double, sd As Double, topK As String, topC As Long
    Dim hdr As Variant

    Set ws = FreshSheet("Profile")
    hdr = Array("Column", "Type", "Role", "Count", "Missing", "Missing %", "Placeholder '?'/NA", "Distinct", "Min", "Q1", "Median", "Q3", "Max", "Mean", "Std Dev", "Outlier % (IQR)", "Type errors", "Untrimmed text", "Most common value", "Most common %", "Column quality")
    Dim hr As Long: hr = 12
    For i = 0 To UBound(hdr): ws.Cells(hr, i + 1).Value = hdr(i): Next i
    StyleHeader ws.Range(ws.Cells(hr, 1), ws.Cells(hr, UBound(hdr) + 1))

    ReDim outv(1 To gNCols, 1 To 21)
    row = 0
    For c = 1 To gNCols
        If Not gUse(c) Then GoTo skipCol
        row = row + 1: used = used + 1
        Dim tot As Double: tot = cN(c) + cMiss(c) + cErr(c)
        outv(row, 1) = gHeaders(c): outv(row, 2) = gTypes(c): outv(row, 3) = gRoles(c)
        outv(row, 4) = cN(c) * scl: outv(row, 5) = cMiss(c) * scl
        outv(row, 6) = SafeDiv(cMiss(c), tot)
        outv(row, 7) = cMissTok(c) * scl
        totMiss = totMiss + cMiss(c): totVals = totVals + tot
        If IsNumericType(gTypes(c)) Or IsDateType(gTypes(c)) Then
            totTyped = totTyped + tot: totErr = totErr + cErr(c)
        Else
            totTxt = totTxt + cN(c): totWs = totWs + cWs(c)
        End If
        If mDistinct(c) > 0 Then
            outv(row, 8) = mDistinct(c)
        ElseIf Not dict(c) Is Nothing Then
            outv(row, 8) = IIf(capped(c), DICT_CAP & "+", dict(c).Count)
        End If
        If cN(c) > 0 And (IsNumericType(gTypes(c)) Or IsDateType(gTypes(c))) Then
            outv(row, 9) = cMin(c): outv(row, 13) = cMax(c)
        End If
        If IsNumericType(gTypes(c)) And cN(c) > 0 Then
            mean = cSum(c) / cN(c)
            If cN(c) > 1 Then
                sd = (cSq(c) - cSum(c) * cSum(c) / cN(c)) / (cN(c) - 1)
                If sd < 0 Then sd = 0
                sd = Sqr(sd)
            Else
                sd = 0
            End If
            outv(row, 14) = mean: outv(row, 15) = sd
            If resN(c) > 0 Then
                ReDim a(1 To resN(c))
                For i = 1 To resN(c): a(i) = res(c)(i): Next i
                QuickSortD a, 1, resN(c)
                q1 = PercentileSorted(a, resN(c), 0.25)
                q2 = PercentileSorted(a, resN(c), 0.5)
                q3 = PercentileSorted(a, resN(c), 0.75)
                iqr = q3 - q1
                lo = q1 - 1.5 * iqr: hi = q3 + 1.5 * iqr
                outl = 0
                For i = 1 To resN(c)
                    If a(i) < lo Or a(i) > hi Then outl = outl + 1
                Next i
                outv(row, 10) = q1: outv(row, 11) = q2: outv(row, 12) = q3
                outv(row, 16) = outl / resN(c)
            End If
        End If
        outv(row, 17) = cErr(c) * scl
        If cErr(c) > 0 Then outv(row, 17) = Format$(cErr(c) * scl, "0") & "  (e.g. " & errEx(c) & ")"
        outv(row, 18) = cWs(c) * scl
        If Not dict(c) Is Nothing Then
            If dict(c).Count > 0 Then
                topK = TopKeyByCount(dict(c), topC)
                outv(row, 19) = "'" & topK
                outv(row, 20) = SafeDiv(topC, cN(c))
            End If
        End If
        ' column quality: completeness x validity x tidiness
        Dim q As Double
        q = 1 - SafeDiv(cMiss(c), tot) - SafeDiv(cErr(c), tot) - 0.5 * SafeDiv(cWs(c), IIf(cN(c) = 0, 1, cN(c)))
        If q < 0 Then q = 0
        outv(row, 21) = q
skipCol:
    Next c
    If row > 0 Then
        AsText ws.Range(ws.Cells(hr + 1, 1), ws.Cells(hr + row, 1))
        ws.Range(ws.Cells(hr + 1, 1), ws.Cells(hr + row, 21)).Value = outv
    End If
    Dim lastR As Long: lastR = hr + row
    ws.Range(ws.Cells(hr + 1, 6), ws.Cells(lastR, 6)).NumberFormat = "0.0%"
    ws.Range(ws.Cells(hr + 1, 16), ws.Cells(lastR, 16)).NumberFormat = "0.0%"
    ws.Range(ws.Cells(hr + 1, 20), ws.Cells(lastR, 20)).NumberFormat = "0.0%"
    ws.Range(ws.Cells(hr + 1, 21), ws.Cells(lastR, 21)).NumberFormat = "0%"
    ws.Range(ws.Cells(hr + 1, 4), ws.Cells(lastR, 5)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(hr + 1, 9), ws.Cells(lastR, 15)).NumberFormat = "#,##0.00"
    ' date min/max formatting
    For c = 1 To gNCols
        ' map back: find row of this column
    Next c
    Dim rr As Long
    For rr = hr + 1 To lastR
        If ws.Cells(rr, 2).Value = "Date" Then ws.Range(ws.Cells(rr, 9), ws.Cells(rr, 13)).NumberFormat = "yyyy-mm-dd"
        If ws.Cells(rr, 2).Value = "DateTime" Then ws.Range(ws.Cells(rr, 9), ws.Cells(rr, 13)).NumberFormat = "yyyy-mm-dd hh:mm"
    Next rr

    ' conditional formatting: missing %, column quality
    With ws.Range(ws.Cells(hr + 1, 6), ws.Cells(lastR, 6)).FormatConditions.AddDatabar
        .BarColor.Color = RGB(244, 164, 96)
    End With
    With ws.Range(ws.Cells(hr + 1, 21), ws.Cells(lastR, 21)).FormatConditions.AddColorScale(3)
        .ColorScaleCriteria(1).FormatColor.Color = RGB(248, 105, 107)
        .ColorScaleCriteria(2).FormatColor.Color = RGB(255, 235, 132)
        .ColorScaleCriteria(3).FormatColor.Color = RGB(99, 190, 123)
    End With

    ' ---- quality scorecard -------------------------------------------------
    Dim comp As Double, valid As Double, uniq As Double, cons As Double, overall As Double
    comp = 1 - SafeDiv(totMiss, totVals)
    valid = 1 - SafeDiv(totErr, IIf(totTyped = 0, 1, totTyped))
    If doDup Then uniq = 1 - SafeDiv(dupRows, totalRows) Else uniq = 1
    cons = 1 - SafeDiv(totWs, IIf(totTxt = 0, 1, totTxt))
    Dim nDim As Long: nDim = 2
    overall = comp + cons
    If Not mNoValid Then overall = overall + valid: nDim = nDim + 1
    If doDup Then overall = overall + uniq: nDim = nDim + 1
    overall = overall / nDim

    ws.Range("A1").Value = "Data Profile & Quality Scorecard"
    StyleTitle ws.Range("A1"), 18
    ws.Range("A2").Value = "Dataset: " & CfgGet("DatasetName") & "   |   Source: " & src & "   |   Rows in source: " & Format$(seenTotal, "#,##0") & IIf(scl > 1, "  (statistics from a 1-in-" & scl & " sample = " & Format$(totalRows, "#,##0") & " rows; counts scaled)", "  (full scan)") & _
                           "   |   Columns: " & used & "   |   Time: " & Format$(secs, "0.0") & " s"
    ws.Range("A2").Font.Italic = True
    ws.Range("A4:B4").Value = Array("Quality dimension", "Score")
    StyleHeader ws.Range("A4:B4")
    ws.Range("A5:B5").Value = Array("Completeness (non-missing values)", comp)
    ws.Range("A6:B6").Value = Array("Validity (values match column type)", valid)
    ws.Range("A7:B7").Value = Array("Uniqueness (no duplicate rows)" & IIf(doDup, "", " - not checked (large / sampled)"), uniq)
    ws.Range("A8:B8").Value = Array("Consistency (trimmed text)", cons)
    ws.Range("A9:B9").Value = Array("OVERALL QUALITY SCORE", overall)
    ws.Range("A9:B9").Font.Bold = True
    ws.Range("B5:B9").NumberFormat = "0.0%"
    If mNoValid Then ws.Range("A6:B6").Value = Array("Validity (values match column type)", "not checked")
    If Not doDup Then ws.Range("A7:B7").Value = Array("Uniqueness (no duplicate rows)", "not checked")
    ws.Range("B5:B9").HorizontalAlignment = xlRight
    ws.Range("A10").Value = "Duplicate rows found: " & IIf(doDup, Format$(dupRows, "#,##0"), "n/a") & "    |    Total missing cells" & IIf(scl > 1, " (est.)", "") & ": " & Format$(totMiss * scl, "#,##0")
    With ws.Range("B5:B9").FormatConditions.AddColorScale(3)
        .ColorScaleCriteria(1).FormatColor.Color = RGB(248, 105, 107)
        .ColorScaleCriteria(2).FormatColor.Color = RGB(255, 235, 132)
        .ColorScaleCriteria(3).FormatColor.Color = RGB(99, 190, 123)
    End With
    ws.Columns("A").ColumnWidth = 38
    ws.Columns("B:C").ColumnWidth = 12
    ws.Columns("D:R").ColumnWidth = 13
    ws.Columns("S").ColumnWidth = 24: ws.Columns("T:U").ColumnWidth = 14
    ws.Rows(hr).RowHeight = 32
    ws.Range("A" & hr & ":U" & lastR).AutoFilter
    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("B" & hr + 1).Select
    ActiveWindow.FreezePanes = True
    On Error GoTo 0

    CfgSet "RowsScanned", Format$(totalRows, "0")
    CfgSet "RowsInSource", Format$(seenTotal, "0")
    CfgSet "Q_Completeness", Format$(comp, "0.0000")
    CfgSet "Q_Validity", IIf(mNoValid, "n/a", Format$(valid, "0.0000"))
    CfgSet "Q_Uniqueness", IIf(doDup, Format$(uniq, "0.0000"), "n/a")
    CfgSet "Q_Consistency", Format$(cons, "0.0000")
    CfgSet "Q_Overall", Format$(overall, "0.0000")
    CfgSet "DupRows", IIf(doDup, Format$(dupRows, "0"), "n/a")
    CfgSet "TotalMissing", Format$(totMiss * scl, "0")
    CfgSet "ProfSig", ProfSig()
    LogMsg "Profile done: " & Format$(totalRows, "#,##0") & " rows scanned of " & Format$(seenTotal, "#,##0") & ", quality " & Format$(overall, "0.0%") & " in " & Format$(secs, "0.0") & "s"
    Notify "Profile complete. Overall quality score: " & Format$(overall, "0.0%")
End Sub
