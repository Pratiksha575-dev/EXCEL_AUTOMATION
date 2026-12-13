Attribute VB_Name = "modAnalyze"
Option Explicit
'==============================================================================
' modAnalyze - STEP 4: KPIs, category breakdowns, trends, anomaly detection and
' correlations for ANY dataset. Streams the source in two passes so it works
' on files far larger than an Excel sheet.
'==============================================================================
Private Const CHUNK As Long = 50000
Private Const RES_CAP As Long = 20000
Private Const CAT_CAP As Long = 300
Private Const MAX_MEAS As Long = 12
Private Const MAX_CATS As Long = 6
Private Const EXT_N As Long = 15

Private mNM As Long, mCol() As Long                       ' measures
Private mNC As Long, cCol() As Long                       ' category columns
Private dCol As Long                                      ' primary date column (0 = none)
Private mN() As Double, mSum() As Double, mSq() As Double, mMin() As Double, mMax() As Double
Private mRes() As Variant, mResN() As Long, mSeen() As Double
Private mMean() As Double, mSd() As Double, mQ1() As Double, mMed() As Double, mQ3() As Double, mP5() As Double, mP95() As Double
Private mLoF() As Double, mHiF() As Double
Private pXY() As Double, pX() As Double, pY() As Double, pXX() As Double, pYY() As Double, pN() As Double
Private dRes() As Double, dResN As Long, dSeen As Double, dMin As Double, dMax As Double
Private hasTime As Boolean
Private mScale As Double
Private mSeenTotal As Double
Private mCatCnt(1 To MAX_CATS, 0 To CAT_CAP) As Long
Private mCatSum(1 To MAX_CATS, 0 To CAT_CAP, 1 To 4) As Double
Private mCatMN(1 To MAX_CATS, 0 To CAT_CAP, 1 To 4) As Long
Private mCatIdx(1 To MAX_CATS) As Object

Public Sub RunAnalysis()
    Dim t0 As Double
    If Not HasData() Then Notify "Please load a dataset first (Step 1).", vbExclamation: Exit Sub
    t0 = Timer
    FastOn
    On Error GoTo fail
    SelectColumns
    If mNM = 0 And mNC = 0 And dCol = 0 Then
        FastOff
        Notify "No Measure / Category / Date columns are enabled. Edit the Role column on the Schema sheet.", vbExclamation
        Exit Sub
    End If
    Dim src As String: src = ActiveSourceName()
    ' drop the previous run's outputs so nothing stale reaches the dashboard or report
    Dim old As Variant
    For Each old In Array("KPI", "Category", "Trend", "Anomalies", "Correlation")
        DeleteSheetIfExists CStr(old)
    Next old
    For Each old In Array("HistRow", "TrendRows", "TrendCols", "TrendGran", "WeekdayCol", "HasHour", "CatCount", "AnaSig")
        CfgSet CStr(old), ""
    Next old
    If UseBigEngine() Then
        If BigLoad() Then
            BigAnalyze t0
            FastOff
            Exit Sub
        End If
    End If
    CfgSet "ExactPct", "N"
    Rnd -1: Randomize 4321
    Pass1 src
    Dim win As Variant
    DoPass2AndWrite src, t0
    FastOff
    Exit Sub
fail:
    Dim m As String: m = Err.Description
    On Error GoTo -1
    On Error Resume Next
    Trace "Analysis failed: " & m
    FastOff
    Notify "Analysis failed: " & m, vbCritical
End Sub

Private Function NameScore(ByVal nm As String) As Long
    Dim k As Variant, s As String
    s = LCase$(nm)
    For Each k In Array("total", "amount", "revenue", "sales", "price", "fare", "income", "salary", "cost", "profit", "wage", "pay")
        If InStr(s, k) > 0 Then NameScore = NameScore + 3
    Next k
    For Each k In Array("value", "score", "delay", "duration", "count", "quantity", "weight", "length", "temp", "pressure")
        If InStr(s, k) > 0 Then NameScore = NameScore + 2
    Next k
    For Each k In Array("distance", "rate", "age", "year")
        If InStr(s, k) > 0 Then NameScore = NameScore + 1
    Next k
End Function

Private Sub SelectColumns()
    Dim c As Long, i As Long, best As Long, bestScore As Long, s As Long
    mNM = 0: mNC = 0: dCol = 0
    ReDim mCol(1 To MAX_MEAS): ReDim cCol(1 To MAX_CATS)
    For c = 1 To gNCols
        If gUse(c) Then
            Select Case gRoles(c)
                Case "Measure"
                    If mNM < MAX_MEAS And IsNumericType(gTypes(c)) Then mNM = mNM + 1: mCol(mNM) = c
                Case "Category"
                    If mNC < MAX_CATS Then mNC = mNC + 1: cCol(mNC) = c
                Case "Date"
                    If dCol = 0 And IsDateType(gTypes(c)) Then dCol = c
            End Select
        End If
    Next c
    ' user override for the primary date column
    Dim pd As String: pd = CfgGet("PrimaryDate")
    If Len(pd) > 0 Then
        c = ColIndexByName(pd)
        If c > 0 Then If IsDateType(gTypes(c)) Then dCol = c
    End If
    hasTime = (dCol > 0 And dCol <= gNCols)
    If hasTime Then hasTime = (gTypes(dCol) = "DateTime")
    ' primary measure = best name match, else first
    Dim pm As String: pm = CfgGet("PrimaryMeasure")
    If mNM > 0 Then
        best = 1: bestScore = -1
        For i = 1 To mNM
            s = NameScore(gHeaders(mCol(i)))
            If StrComp(gHeaders(mCol(i)), pm, vbTextCompare) = 0 Then s = 100
            If s > bestScore Then bestScore = s: best = i
        Next i
        CfgSet "PrimaryMeasure", gHeaders(mCol(best))
    End If
End Sub

'=============================================================== FAST PATH ====
' Same outputs as the streaming passes, but every number comes from DAX queries
' on the Data Model that Power Query filled (all rows).
Private Sub BigAnalyze(ByVal t0 As Double)
    Dim j As Long, k As Long, i As Long, c As String, v As Variant, totalRows As Double
    Dim mm As Long: mm = mNM: If mm < 1 Then mm = 1
    Dim tm As Long: tm = mNM: If tm > 4 Then tm = 4
    mScale = 1
    CfgSet "ExactPct", "Y"
    ReDim mN(1 To mNM + 1): ReDim mSum(1 To mNM + 1): ReDim mSq(1 To mNM + 1): ReDim mMin(1 To mNM + 1): ReDim mMax(1 To mNM + 1)
    ReDim mRes(1 To mNM + 1): ReDim mResN(1 To mNM + 1): ReDim mSeen(1 To mNM + 1)
    ReDim mMean(1 To mNM + 1): ReDim mSd(1 To mNM + 1): ReDim mQ1(1 To mNM + 1): ReDim mMed(1 To mNM + 1)
    ReDim mQ3(1 To mNM + 1): ReDim mP5(1 To mNM + 1): ReDim mP95(1 To mNM + 1): ReDim mLoF(1 To mNM + 1): ReDim mHiF(1 To mNM + 1)
    ReDim pXY(1 To mNM + 1, 1 To mNM + 1): ReDim pX(1 To mNM + 1, 1 To mNM + 1): ReDim pY(1 To mNM + 1, 1 To mNM + 1)
    ReDim pXX(1 To mNM + 1, 1 To mNM + 1): ReDim pYY(1 To mNM + 1, 1 To mNM + 1): ReDim pN(1 To mNM + 1, 1 To mNM + 1)

    v = Dax("EVALUATE ROW(""n"", COUNTROWS(" & BT & "))")
    totalRows = Nz0(v(0, 0)): mSeenTotal = totalRows

    ' ---- measure statistics -----------------------------------------------
    For j = 1 To mNM
        Status "Analysing measure " & j & " of " & mNM & ": " & gHeaders(mCol(j))
        c = BC(mCol(j))
        v = Dax("EVALUATE ROW(""n"", COUNT(" & c & "), ""s"", SUM(" & c & "), ""sq"", SUMX(" & BT & ", " & c & " * " & c & "), ""mn"", MIN(" & c & "), ""mx"", MAX(" & c & "), " & _
                """p5"", PERCENTILE.INC(" & c & ", 0.05), ""q1"", PERCENTILE.INC(" & c & ", 0.25), ""md"", MEDIAN(" & c & "), ""q3"", PERCENTILE.INC(" & c & ", 0.75), ""p95"", PERCENTILE.INC(" & c & ", 0.95))")
        mN(j) = Nz0(v(0, 0))
        If mN(j) > 0 Then
            mSum(j) = Nz0(v(1, 0)): mSq(j) = Nz0(v(2, 0)): mMin(j) = Nz0(v(3, 0)): mMax(j) = Nz0(v(4, 0))
            mP5(j) = Nz0(v(5, 0)): mQ1(j) = Nz0(v(6, 0)): mMed(j) = Nz0(v(7, 0)): mQ3(j) = Nz0(v(8, 0)): mP95(j) = Nz0(v(9, 0))
            mMean(j) = mSum(j) / mN(j)
            If mN(j) > 1 Then
                Dim vv As Double: vv = (mSq(j) - mSum(j) * mSum(j) / mN(j)) / (mN(j) - 1)
                If vv > 0 Then mSd(j) = Sqr(vv)
            End If
            mLoF(j) = mQ1(j) - 1.5 * (mQ3(j) - mQ1(j)): mHiF(j) = mQ3(j) + 1.5 * (mQ3(j) - mQ1(j))
        End If
    Next j

    ' ---- evenly spaced sample: histogram and correlations ------------------
    If mNM > 0 Then
        Status "Sampling for histogram and correlation..."
        Dim q As String
        q = "EVALUATE SELECTCOLUMNS(FILTER(" & BT & ", " & BT & "[ua_s] = 1), ""r"", " & BT & "[ua_s]"
        For j = 1 To mNM: q = q & ", ""m" & j & """, " & BC(mCol(j)): Next j
        v = Dax(q & ")")
        If Not IsEmpty(v) Then
            Dim a() As Double, nS As Long, x As Double, y As Double, rr As Long
            nS = UBound(v, 2) + 1
            For j = 1 To mNM
                ReDim a(1 To nS): k = 0
                For rr = 0 To nS - 1
                    If Not IsNull(v(j, rr)) Then k = k + 1: a(k) = CDbl(v(j, rr))
                Next rr
                If k > 0 Then
                    ReDim Preserve a(1 To k)
                    QuickSortD a, 1, k
                    mRes(j) = a: mResN(j) = k
                End If
            Next j
            For rr = 0 To nS - 1
                For j = 1 To mNM - 1
                    If Not IsNull(v(j, rr)) Then
                        x = CDbl(v(j, rr))
                        For k = j + 1 To mNM
                            If Not IsNull(v(k, rr)) Then
                                y = CDbl(v(k, rr))
                                pN(j, k) = pN(j, k) + 1: pX(j, k) = pX(j, k) + x: pY(j, k) = pY(j, k) + y
                                pXY(j, k) = pXY(j, k) + x * y: pXX(j, k) = pXX(j, k) + x * x: pYY(j, k) = pYY(j, k) + y * y
                            End If
                        Next k
                    End If
                Next j
            Next rr
        End If
    End If

    ' ---- anomalies ----------------------------------------------------------
    Dim zCnt() As Double, iqrCnt() As Double, eN() As Long, eVal() As Double, eRow() As Double, eZ() As Double
    ReDim zCnt(1 To mm): ReDim iqrCnt(1 To mm): ReDim eN(1 To mm)
    ReDim eVal(1 To mm, 1 To EXT_N): ReDim eRow(1 To mm, 1 To EXT_N): ReDim eZ(1 To mm, 1 To EXT_N)
    For j = 1 To mNM
        If mSd(j) > 0 Then
            Status "Checking anomalies: " & gHeaders(mCol(j))
            c = BC(mCol(j))
            Dim fz As String
            fz = "FILTER(" & BT & ", NOT ISBLANK(" & c & ") && ABS(" & c & " - (" & DNum(mMean(j)) & ")) > " & DNum(3 * mSd(j)) & ")"
            v = Dax("EVALUATE ROW(""z"", COUNTROWS(" & fz & "), ""i"", COUNTROWS(FILTER(" & BT & ", NOT ISBLANK(" & c & ") && (" & c & " < " & DNum(mLoF(j)) & " || " & c & " > " & DNum(mHiF(j)) & "))))")
            zCnt(j) = Nz0(v(0, 0)): iqrCnt(j) = Nz0(v(1, 0))
            If zCnt(j) > 0 Then
                v = Dax("EVALUATE TOPN(" & EXT_N & ", SUMMARIZECOLUMNS(" & c & ", FILTER(ALL(" & c & "), ABS(" & c & " - (" & DNum(mMean(j)) & ")) > " & DNum(3 * mSd(j)) & "), ""k"", COUNTROWS(" & BT & ")), ABS(" & c & " - (" & DNum(mMean(j)) & ")), DESC)")
                If Not IsEmpty(v) Then
                    For i = 0 To UBound(v, 2)
                        If eN(j) < EXT_N Then
                            eN(j) = eN(j) + 1
                            eRow(j, eN(j)) = 0: eVal(j, eN(j)) = Nz0(v(0, i))
                            eZ(j, eN(j)) = (eVal(j, eN(j)) - mMean(j)) / mSd(j)
                        End If
                    Next i
                End If
            End If
        End If
    Next j

    ' ---- trend by day / weekday / hour --------------------------------------
    Dim winLo As Double, winHi As Double, gran As String, nb As Long, base As Long, outsideWin As Double
    Dim tCnt() As Double, tSum() As Double, tMN() As Double
    Dim wCnt(1 To 7) As Double, wSum(1 To 7, 1 To 12) As Double, wMN(1 To 7, 1 To 12) As Double
    Dim hCnt(0 To 23) As Double, hSum(0 To 23, 1 To 12) As Double, hMN(0 To 23, 1 To 12) As Double
    If dCol > 0 Then
        Status "Building trends..."
        Dim aggs As String, d As Double, cnt As Double, b As Long, wd As Long
        aggs = """c"", COUNTROWS(" & BT & ")"
        For j = 1 To tm
            aggs = aggs & ", ""s" & j & """, SUM(" & BC(mCol(j)) & "), ""n" & j & """, COUNT(" & BC(mCol(j)) & ")"
        Next j
        v = Dax("EVALUATE SUMMARIZECOLUMNS(" & BC(dCol) & ", " & aggs & ") ORDER BY " & BC(dCol))
        If Not IsEmpty(v) Then
            Dim tot As Double, cum As Double, gotLo As Boolean
            For i = 0 To UBound(v, 2)
                If Not IsNull(v(0, i)) Then tot = tot + Nz0(v(1, i))
            Next i
            For i = 0 To UBound(v, 2)
                If Not IsNull(v(0, i)) Then
                    cum = cum + Nz0(v(1, i))
                    If Not gotLo And cum >= 0.005 * tot Then winLo = Int(CDbl(v(0, i))): gotLo = True
                    If cum >= 0.995 * tot Then winHi = Int(CDbl(v(0, i))) + 1: Exit For
                End If
            Next i
            If winHi <= winLo Then winHi = winLo + 1
            Dim span As Double: span = winHi - winLo
            If span <= 120 Then
                gran = "Day": nb = CLng(span) + 1
            ElseIf span <= 7300 Then
                gran = "Month": base = Year(winLo) * 12 + Month(winLo) - 1
                nb = (Year(winHi) * 12 + Month(winHi) - 1) - base + 1
            Else
                gran = "Year": base = Year(winLo): nb = Year(winHi) - base + 1
            End If
            If nb < 1 Then nb = 1
            ReDim tCnt(0 To nb - 1): ReDim tSum(0 To nb - 1, 1 To mm): ReDim tMN(0 To nb - 1, 1 To mm)
            For i = 0 To UBound(v, 2)
                If Not IsNull(v(0, i)) Then
                    d = Int(CDbl(v(0, i))): cnt = Nz0(v(1, i))
                    If d >= winLo And d <= winHi Then
                        Select Case gran
                            Case "Day": b = CLng(d - winLo)
                            Case "Month": b = (Year(d) * 12 + Month(d) - 1) - base
                            Case Else: b = Year(d) - base
                        End Select
                        wd = Weekday(d, vbMonday)
                        wCnt(wd) = wCnt(wd) + cnt
                        If b >= 0 And b < nb Then tCnt(b) = tCnt(b) + cnt
                        For j = 1 To tm
                            wSum(wd, j) = wSum(wd, j) + Nz0(v(2 * j, i)): wMN(wd, j) = wMN(wd, j) + Nz0(v(2 * j + 1, i))
                            If b >= 0 And b < nb Then tSum(b, j) = tSum(b, j) + Nz0(v(2 * j, i)): tMN(b, j) = tMN(b, j) + Nz0(v(2 * j + 1, i))
                        Next j
                    Else
                        outsideWin = outsideWin + cnt
                    End If
                End If
            Next i
        End If
        If hasTime And nb > 0 Then
            Dim flt As String
            flt = "FILTER(ALL(" & BC(dCol) & "), " & BC(dCol) & " >= DATE(" & Year(winLo) & "," & Month(winLo) & "," & Day(winLo) & ") && " & _
                  BC(dCol) & " <= DATE(" & Year(winHi) & "," & Month(winHi) & "," & Day(winHi) & "))"
            v = Dax("EVALUATE SUMMARIZECOLUMNS(" & BT & "[ua_hour], " & flt & ", " & aggs & ")")
            If Not IsEmpty(v) Then
                Dim h As Long
                For i = 0 To UBound(v, 2)
                    If Not IsNull(v(0, i)) Then
                        h = CLng(v(0, i))
                        If h >= 0 And h <= 23 Then
                            hCnt(h) = Nz0(v(1, i))
                            For j = 1 To tm
                                hSum(h, j) = Nz0(v(2 * j, i)): hMN(h, j) = Nz0(v(2 * j + 1, i))
                            Next j
                        End If
                    End If
                Next i
            End If
        End If
    End If

    ' ---- categories -----------------------------------------------------------
    Erase mCatCnt: Erase mCatSum: Erase mCatMN
    For k = 1 To MAX_CATS
        Set mCatIdx(k) = CreateObject("Scripting.Dictionary")
    Next k
    For k = 1 To mNC
        Status "Summarising categories: " & gHeaders(cCol(k))
        c = BC(cCol(k))
        aggs = """c"", COUNTROWS(" & BT & ")"
        For j = 1 To tm
            aggs = aggs & ", ""s" & j & """, SUM(" & BC(mCol(j)) & "), ""n" & j & """, COUNT(" & BC(mCol(j)) & ")"
        Next j
        v = Dax("EVALUATE TOPN(" & CAT_CAP & ", SUMMARIZECOLUMNS(" & c & ", " & aggs & "), [c], DESC)")
        Dim shown As Double, idx As Long, key As String: shown = 0
        If Not IsEmpty(v) Then
            For i = 0 To UBound(v, 2)
                If Not IsNull(v(0, i)) Then
                    key = CStr(v(0, i))
                    If Len(key) > 0 And Not mCatIdx(k).Exists(key) And mCatIdx(k).Count < CAT_CAP Then
                        idx = mCatIdx(k).Count + 1
                        mCatIdx(k).Add key, idx
                        mCatCnt(k, idx) = CLng(Nz0(v(1, i))): shown = shown + mCatCnt(k, idx)
                        For j = 1 To tm
                            mCatSum(k, idx, j) = Nz0(v(2 * j, i)): mCatMN(k, idx, j) = CLng(Nz0(v(2 * j + 1, i)))
                        Next j
                    End If
                End If
            Next i
        End If
        v = Dax("EVALUATE ROW(""b"", COUNTBLANK(" & c & "))")
        If totalRows - Nz0(v(0, 0)) - shown > 0 Then mCatCnt(k, 0) = CLng(totalRows - Nz0(v(0, 0)) - shown)
    Next k

    ' ---- same writers as the streaming route ------------------------------------
    Status "Writing results..."
    WriteKPI totalRows
    WriteAnomalies zCnt, iqrCnt, eN, eVal, eRow, eZ, totalRows
    WriteCorrelation
    If dCol > 0 And nb > 0 Then WriteTrend gran, nb, base, winLo, tCnt, tSum, tMN, wCnt, wSum, wMN, hCnt, hSum, hMN, outsideWin, totalRows
    If mNC > 0 Then WriteCategories totalRows

    CfgSet "AnalysedRows", Format$(totalRows, "0")
    CfgSet "RowsInSource", Format$(totalRows, "0")
    CfgSet "AnalysisTime", Format$(Timer - t0, "0.0")
    CfgSet "AnaSig", AnaSig()
    LogMsg "Analysis done (Power Query / Data Model): " & Format$(totalRows, "#,##0") & " rows, " & mNM & " measures, " & mNC & " categories in " & Format$(Timer - t0, "0.0") & "s"
    Notify "Analysis complete (" & Format$(totalRows, "#,##0") & " rows)." & vbCrLf & "Sheets created: " & MadeSheets() & "."
End Sub

'==================================================================== PASS 1 ==
Private Sub Pass1(ByVal src As String)
    Dim rd As clsReader, arr As Variant, nr As Long, r As Long, j As Long, k As Long, x As Double, y As Double, v As Variant
    Dim stride As Long, rowNo As Double, estRows As Double, corrStride As Long
    ReDim mN(1 To mNM + 1): ReDim mSum(1 To mNM + 1): ReDim mSq(1 To mNM + 1): ReDim mMin(1 To mNM + 1): ReDim mMax(1 To mNM + 1)
    ReDim mRes(1 To mNM + 1): ReDim mResN(1 To mNM + 1): ReDim mSeen(1 To mNM + 1)
    Dim tmp() As Double
    ReDim tmp(1 To RES_CAP)
    For j = 1 To mNM
        mMin(j) = 1E+300: mMax(j) = -1E+300
        mRes(j) = tmp
    Next j
    ReDim dRes(1 To RES_CAP): dResN = 0: dSeen = 0: dMin = 1E+300: dMax = -1E+300
    ReDim pXY(1 To mNM + 1, 1 To mNM + 1): ReDim pX(1 To mNM + 1, 1 To mNM + 1): ReDim pY(1 To mNM + 1, 1 To mNM + 1)
    ReDim pXX(1 To mNM + 1, 1 To mNM + 1): ReDim pYY(1 To mNM + 1, 1 To mNM + 1): ReDim pN(1 To mNM + 1, 1 To mNM + 1)

    stride = AutoStride(src)
    estRows = SourceRows(src)
    corrStride = 1
    If estRows / stride > 200000 Then corrStride = CLng(estRows / stride / 200000)
    If corrStride < 1 Then corrStride = 1

    Dim xs() As Double, ok() As Boolean
    ReDim xs(1 To mNM + 1): ReDim ok(1 To mNM + 1)

    Set rd = OpenSource(src, stride)
    Do
        arr = NextTyped(rd, CHUNK)
        If IsEmpty(arr) Then Exit Do
        nr = rd.ChunkRows
        Status "Analysing (pass 1/2)... " & Format$(rd.RowsRead, "#,##0") & " rows"
        For r = 1 To nr
            rowNo = rowNo + 1
            For j = 1 To mNM
                v = arr(r, mCol(j))
                If VarType(v) = vbDouble Then
                    x = v
                    xs(j) = x: ok(j) = True
                    mN(j) = mN(j) + 1: mSum(j) = mSum(j) + x: mSq(j) = mSq(j) + x * x
                    If x < mMin(j) Then mMin(j) = x
                    If x > mMax(j) Then mMax(j) = x
                    mSeen(j) = mSeen(j) + 1
                    If mResN(j) < RES_CAP Then
                        mResN(j) = mResN(j) + 1: mRes(j)(mResN(j)) = x
                    Else
                        k = Int(Rnd() * mSeen(j)) + 1
                        If k <= RES_CAP Then mRes(j)(k) = x
                    End If
                Else
                    ok(j) = False
                End If
            Next j
            If corrStride = 1 Or (rowNo Mod corrStride) = 0 Then
                For j = 1 To mNM - 1
                    If ok(j) Then
                        For k = j + 1 To mNM
                            If ok(k) Then
                                x = xs(j): y = xs(k)
                                pN(j, k) = pN(j, k) + 1: pX(j, k) = pX(j, k) + x: pY(j, k) = pY(j, k) + y
                                pXY(j, k) = pXY(j, k) + x * y: pXX(j, k) = pXX(j, k) + x * x: pYY(j, k) = pYY(j, k) + y * y
                            End If
                        Next k
                    End If
                Next j
            End If
            If dCol > 0 Then
                v = arr(r, dCol)
                If VarType(v) = vbDouble Then
                    x = v
                    If x < dMin Then dMin = x
                    If x > dMax Then dMax = x
                    dSeen = dSeen + 1
                    If dResN < RES_CAP Then
                        dResN = dResN + 1: dRes(dResN) = x
                    Else
                        k = Int(Rnd() * dSeen) + 1
                        If k <= RES_CAP Then dRes(k) = x
                    End If
                End If
            End If
        Next r
    Loop
    mScale = rd.Stride: mSeenTotal = rd.TotalRowsSeen
    rd.CloseIt

    ' per-measure statistics from the reservoirs
    ReDim mMean(1 To mNM + 1): ReDim mSd(1 To mNM + 1): ReDim mQ1(1 To mNM + 1): ReDim mMed(1 To mNM + 1)
    ReDim mQ3(1 To mNM + 1): ReDim mP5(1 To mNM + 1): ReDim mP95(1 To mNM + 1): ReDim mLoF(1 To mNM + 1): ReDim mHiF(1 To mNM + 1)
    Dim a() As Double, i As Long, v2 As Double
    For j = 1 To mNM
        If mN(j) > 0 Then
            mMean(j) = mSum(j) / mN(j)
            If mN(j) > 1 Then
                v2 = (mSq(j) - mSum(j) * mSum(j) / mN(j)) / (mN(j) - 1)
                If v2 < 0 Then v2 = 0
                mSd(j) = Sqr(v2)
            End If
            ReDim a(1 To mResN(j))
            For i = 1 To mResN(j): a(i) = mRes(j)(i): Next i
            QuickSortD a, 1, mResN(j)
            mQ1(j) = PercentileSorted(a, mResN(j), 0.25): mMed(j) = PercentileSorted(a, mResN(j), 0.5)
            mQ3(j) = PercentileSorted(a, mResN(j), 0.75)
            mP5(j) = PercentileSorted(a, mResN(j), 0.05): mP95(j) = PercentileSorted(a, mResN(j), 0.95)
            mLoF(j) = mQ1(j) - 1.5 * (mQ3(j) - mQ1(j)): mHiF(j) = mQ3(j) + 1.5 * (mQ3(j) - mQ1(j))
            mRes(j) = a                                    ' keep sorted sample for histograms
        End If
    Next j
End Sub

'==================================================================== PASS 2 ==
Private Sub DoPass2AndWrite(ByVal src As String, ByVal t0 As Double)
    Dim rd As clsReader, arr As Variant, nr As Long, r As Long, j As Long, k As Long, x As Double, v As Variant
    Dim stride As Long, rowNo As Double, absRow As Double

    ' ---- trend window --------------------------------------------------------
    Dim winLo As Double, winHi As Double, gran As String, nb As Long, base As Long
    Dim a() As Double
    If dCol > 0 And dResN > 0 Then
        ReDim a(1 To dResN)
        For k = 1 To dResN: a(k) = dRes(k): Next k
        QuickSortD a, 1, dResN
        winLo = Int(PercentileSorted(a, dResN, 0.005)): winHi = Int(PercentileSorted(a, dResN, 0.995)) + 1
        If winHi <= winLo Then winHi = winLo + 1
        Dim span As Double: span = winHi - winLo
        If span <= 120 Then
            gran = "Day": nb = CLng(span) + 1
        ElseIf span <= 7300 Then
            gran = "Month"
            base = Year(winLo) * 12 + Month(winLo) - 1
            nb = (Year(winHi) * 12 + Month(winHi) - 1) - base + 1
        Else
            gran = "Year"
            base = Year(winLo)
            nb = Year(winHi) - base + 1
        End If
        If nb < 1 Then nb = 1
    End If

    ' ---- accumulators ---------------------------------------------------------
    Dim mm As Long: mm = mNM: If mm < 1 Then mm = 1
    Dim rowIdx(1 To MAX_CATS) As Long
    Erase mCatCnt: Erase mCatSum: Erase mCatMN
    For k = 1 To MAX_CATS
        Set mCatIdx(k) = CreateObject("Scripting.Dictionary")
    Next k
    Dim tCnt() As Double, tSum() As Double, tMN() As Double
    If nb > 0 Then ReDim tCnt(0 To nb - 1): ReDim tSum(0 To nb - 1, 1 To mm): ReDim tMN(0 To nb - 1, 1 To mm)
    Dim wCnt(1 To 7) As Double, wSum(1 To 7, 1 To 12) As Double, wMN(1 To 7, 1 To 12) As Double
    Dim hCnt(0 To 23) As Double, hSum(0 To 23, 1 To 12) As Double, hMN(0 To 23, 1 To 12) As Double
    Dim outsideWin As Double

    ' anomalies
    Dim zCnt() As Double, iqrCnt() As Double, eN() As Long, eVal() As Double, eRow() As Double, eZ() As Double
    ReDim zCnt(1 To mm): ReDim iqrCnt(1 To mm): ReDim eN(1 To mm)
    ReDim eVal(1 To mm, 1 To EXT_N): ReDim eRow(1 To mm, 1 To EXT_N): ReDim eZ(1 To mm, 1 To EXT_N)

    stride = AutoStride(src)
    Dim cd As Object, key As String, idx As Long, bucket As Long, wd As Long, hr As Long, d As Double, z As Double, az As Double
    Dim hasD As Boolean, kk As Long, mn As Long, mnIdx As Long, totalRows As Double

    Set rd = OpenSource(src, stride)
    Do
        arr = NextTyped(rd, CHUNK)
        If IsEmpty(arr) Then Exit Do
        nr = rd.ChunkRows
        Status "Analysing (pass 2/2)... " & Format$(rd.RowsRead, "#,##0") & " rows"
        For r = 1 To nr
            totalRows = totalRows + 1
            absRow = rd.AbsRowOf(r)

            ' date bucket
            bucket = -1: hasD = False: wd = 0: hr = -1
            If dCol > 0 Then
                v = arr(r, dCol)
                If VarType(v) = vbDouble Then
                    d = v
                    If d >= winLo And d <= winHi Then
                        hasD = True
                        Select Case gran
                            Case "Day": bucket = CLng(Int(d) - winLo)
                            Case "Month": bucket = (Year(d) * 12 + Month(d) - 1) - base
                            Case "Year": bucket = Year(d) - base
                        End Select
                        If bucket < 0 Or bucket >= nb Then bucket = -1
                        wd = Weekday(d, vbMonday)
                        If hasTime Then hr = Int((d - Int(d)) * 24 + 0.000001): If hr > 23 Then hr = 23
                    Else
                        outsideWin = outsideWin + 1
                    End If
                End If
            End If
            If bucket >= 0 Then tCnt(bucket) = tCnt(bucket) + 1
            If wd > 0 Then wCnt(wd) = wCnt(wd) + 1
            If hr >= 0 Then hCnt(hr) = hCnt(hr) + 1

            ' category index per category column
            For k = 1 To mNC
                v = arr(r, cCol(k))
                If IsEmpty(v) Then
                    rowIdx(k) = -1
                Else
                    key = CStr(v)
                    If mCatIdx(k).Exists(key) Then
                        idx = mCatIdx(k)(key)
                    ElseIf mCatIdx(k).Count < CAT_CAP Then
                        idx = mCatIdx(k).Count + 1
                        mCatIdx(k).Add key, idx
                    Else
                        idx = 0
                    End If
                    rowIdx(k) = idx
                    mCatCnt(k, idx) = mCatCnt(k, idx) + 1
                End If
            Next k

            ' measures
            For j = 1 To mNM
                v = arr(r, mCol(j))
                If VarType(v) = vbDouble Then
                    x = v
                    If j <= 4 Then
                        For k = 1 To mNC
                            If rowIdx(k) >= 0 Then
                                mCatSum(k, rowIdx(k), j) = mCatSum(k, rowIdx(k), j) + x
                                mCatMN(k, rowIdx(k), j) = mCatMN(k, rowIdx(k), j) + 1
                            End If
                        Next k
                    End If
                    If bucket >= 0 Then tSum(bucket, j) = tSum(bucket, j) + x: tMN(bucket, j) = tMN(bucket, j) + 1
                    If wd > 0 Then wSum(wd, j) = wSum(wd, j) + x: wMN(wd, j) = wMN(wd, j) + 1
                    If hr >= 0 Then hSum(hr, j) = hSum(hr, j) + x: hMN(hr, j) = hMN(hr, j) + 1
                    ' anomalies
                    If mSd(j) > 0 Then
                        z = (x - mMean(j)) / mSd(j): az = Abs(z)
                        If az > 3 Then
                            zCnt(j) = zCnt(j) + 1
                            If eN(j) < EXT_N Then
                                eN(j) = eN(j) + 1
                                eVal(j, eN(j)) = x: eRow(j, eN(j)) = absRow: eZ(j, eN(j)) = z
                            Else
                                mn = 1: mnIdx = 1
                                For kk = 1 To EXT_N
                                    If Abs(eZ(j, kk)) < Abs(eZ(j, mnIdx)) Then mnIdx = kk
                                Next kk
                                If az > Abs(eZ(j, mnIdx)) Then eVal(j, mnIdx) = x: eRow(j, mnIdx) = absRow: eZ(j, mnIdx) = z
                            End If
                        End If
                        If x < mLoF(j) Or x > mHiF(j) Then iqrCnt(j) = iqrCnt(j) + 1
                    End If
                End If
            Next j
        Next r
    Loop
    rd.CloseIt
    Status "Writing results..."
    Trace "writing KPI": WriteKPI totalRows
    Trace "writing Anomalies": WriteAnomalies zCnt, iqrCnt, eN, eVal, eRow, eZ, totalRows
    Trace "writing Correlation": WriteCorrelation
    Trace "writing Trend": If dCol > 0 And nb > 0 Then WriteTrend gran, nb, base, winLo, tCnt, tSum, tMN, wCnt, wSum, wMN, hCnt, hSum, hMN, outsideWin, totalRows
    Trace "writing Category": If mNC > 0 Then WriteCategories totalRows

    CfgSet "AnalysedRows", Format$(totalRows, "0")
    CfgSet "RowsInSource", Format$(mSeenTotal, "0")
    CfgSet "AnalysisTime", Format$(Timer - t0, "0.0")
    CfgSet "AnaSig", AnaSig()
    LogMsg "Analysis done: " & Format$(totalRows, "#,##0") & " rows, " & mNM & " measures, " & mNC & " categories in " & Format$(Timer - t0, "0.0") & "s"
    Notify "Analysis complete (" & Format$(totalRows, "#,##0") & " rows)." & vbCrLf & "Sheets created: " & MadeSheets() & "."
End Sub

'================================================================== OUTPUTS ====
Private Sub WriteKPI(ByVal totalRows As Double)
    Dim ws As Worksheet, j As Long, outv() As Variant, hdr As Variant, i As Long
    Set ws = FreshSheet("KPI")
    ws.Range("A1").Value = "Key Performance Indicators - " & CfgGet("DatasetName")
    StyleTitle ws.Range("A1"), 18
    ws.Range("A2").Value = "Rows in source: " & Format$(mSeenTotal, "#,##0") & IIf(mScale > 1, " (1-in-" & mScale & " sample of " & Format$(totalRows, "#,##0") & " rows; counts and sums scaled)", " (full scan)") & "   |   Primary measure: " & CfgGet("PrimaryMeasure") & _
        IIf(CfgGet("ExactPct") = "Y", "   |   Quartiles/percentiles calculated from all rows", "   |   Quartiles/percentiles estimated from a " & Format$(RES_CAP, "#,##0") & "-value random sample per column")
    ws.Range("A2").Font.Italic = True
    If mNM = 0 Then ws.Range("A4").Value = "No numeric Measure columns enabled.": Exit Sub
    hdr = Array("Measure", "Count", "Sum", "Mean", "Std Dev", "Min", "P5", "Q1", "Median", "Q3", "P95", "Max", "CV (SD/Mean)", "Outlier fences (low)", "Outlier fences (high)")
    For i = 0 To UBound(hdr): ws.Cells(4, i + 1).Value = hdr(i): Next i
    StyleHeader ws.Range(ws.Cells(4, 1), ws.Cells(4, UBound(hdr) + 1))
    ReDim outv(1 To mNM, 1 To 15)
    AsText ws.Range(ws.Cells(5, 1), ws.Cells(4 + mNM, 1))
    For j = 1 To mNM
        outv(j, 1) = gHeaders(mCol(j)): outv(j, 2) = mN(j) * mScale: outv(j, 3) = mSum(j) * mScale: outv(j, 4) = mMean(j): outv(j, 5) = mSd(j)
        outv(j, 6) = IIf(mN(j) > 0, mMin(j), 0): outv(j, 7) = mP5(j): outv(j, 8) = mQ1(j): outv(j, 9) = mMed(j): outv(j, 10) = mQ3(j)
        outv(j, 11) = mP95(j): outv(j, 12) = IIf(mN(j) > 0, mMax(j), 0)
        outv(j, 13) = SafeDiv(mSd(j), Abs(mMean(j)))
        outv(j, 14) = mLoF(j): outv(j, 15) = mHiF(j)
    Next j
    ws.Range("A5").Resize(mNM, 15).Value = outv
    ws.Range(ws.Cells(5, 2), ws.Cells(4 + mNM, 2)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(5, 3), ws.Cells(4 + mNM, 15)).NumberFormat = "#,##0.00"
    ws.Range(ws.Cells(5, 13), ws.Cells(4 + mNM, 13)).NumberFormat = "0.00"
    ws.Columns("A").ColumnWidth = 30: ws.Columns("B:O").ColumnWidth = 15
    ws.Rows(4).RowHeight = 30

    ' histogram of the primary measure (from the sorted sample)
    Dim pj As Long
    For j = 1 To mNM
        If StrComp(gHeaders(mCol(j)), CfgGet("PrimaryMeasure"), vbTextCompare) = 0 Then pj = j
    Next j
    If pj = 0 Then pj = 1
    Dim n As Long, lo As Double, hi As Double, w As Double, bins(1 To 20) As Double, b As Long
    n = mResN(pj)
    If n > 10 Then
        Dim sorted() As Double
        ReDim sorted(1 To n)
        For i = 1 To n: sorted(i) = mRes(pj)(i): Next i
        lo = PercentileSorted(sorted, n, 0.01): hi = PercentileSorted(sorted, n, 0.99)
        If hi <= lo Then lo = sorted(1): hi = sorted(n)
        If hi > lo Then
            w = (hi - lo) / 20
            For i = 1 To n
                If sorted(i) >= lo And sorted(i) <= hi Then
                    b = Int((sorted(i) - lo) / w) + 1: If b > 20 Then b = 20
                    bins(b) = bins(b) + 1
                End If
            Next i
            Dim hr0 As Long: hr0 = 8 + mNM
            ws.Cells(hr0, 1).Value = "Distribution of " & gHeaders(mCol(pj)) & " (1st-99th percentile, share of sample)"
            ws.Cells(hr0, 1).Font.Bold = True
            ws.Cells(hr0 + 1, 1).Value = "Range": ws.Cells(hr0 + 1, 2).Value = "Share"
            StyleHeader ws.Range(ws.Cells(hr0 + 1, 1), ws.Cells(hr0 + 1, 2))
            For b = 1 To 20
                ws.Cells(hr0 + 1 + b, 1).Value = Format$(lo + (b - 1) * w, "#,##0.0") & " - " & Format$(lo + b * w, "#,##0.0")
                ws.Cells(hr0 + 1 + b, 2).Value = bins(b) / n
            Next b
            ws.Range(ws.Cells(hr0 + 2, 2), ws.Cells(hr0 + 21, 2)).NumberFormat = "0.0%"
            CfgSet "HistRow", CStr(hr0 + 1)
        End If
    End If
End Sub

Private Sub WriteAnomalies(ByRef zCnt() As Double, ByRef iqrCnt() As Double, ByRef eN() As Long, ByRef eVal() As Double, _
                           ByRef eRow() As Double, ByRef eZ() As Double, ByVal totalRows As Double)
    Dim ws As Worksheet, j As Long, i As Long, r As Long, k As Long
    Set ws = FreshSheet("Anomalies")
    ws.Range("A1").Value = "Anomaly Detection"
    StyleTitle ws.Range("A1"), 18
    ws.Range("A2").Value = "Two independent methods: Z-score (|z| > 3) and Tukey IQR fences (1.5 x IQR). " & IIf(CfgGet("ExactPct") = "Y", "Large file: extreme values are listed without row numbers.", "Row numbers refer to data rows of the analysed source (header = row 0).")
    ws.Range("A2").Font.Italic = True
    If mNM = 0 Then ws.Range("A4").Value = "No numeric Measure columns enabled.": Exit Sub
    ws.Range("A4:G4").Value = Array("Measure", "Values", "Z-score anomalies", "Z-score %", "IQR anomalies", "IQR %", "Severity")
    StyleHeader ws.Range("A4:G4")
    For j = 1 To mNM
        r = 4 + j
        AsText ws.Cells(r, 1)
        ws.Cells(r, 1).Value = gHeaders(mCol(j)): ws.Cells(r, 2).Value = mN(j) * mScale
        ws.Cells(r, 3).Value = zCnt(j) * mScale: ws.Cells(r, 4).Value = SafeDiv(zCnt(j), mN(j))
        ws.Cells(r, 5).Value = iqrCnt(j) * mScale: ws.Cells(r, 6).Value = SafeDiv(iqrCnt(j), mN(j))
        ws.Cells(r, 7).Value = IIf(SafeDiv(iqrCnt(j), mN(j)) > 0.1, "High", IIf(SafeDiv(iqrCnt(j), mN(j)) > 0.03, "Medium", "Low"))
    Next j
    ws.Range(ws.Cells(5, 2), ws.Cells(4 + mNM, 3)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(5, 5), ws.Cells(4 + mNM, 5)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(5, 4), ws.Cells(4 + mNM, 4)).NumberFormat = "0.00%"
    ws.Range(ws.Cells(5, 6), ws.Cells(4 + mNM, 6)).NumberFormat = "0.00%"
    With ws.Range(ws.Cells(5, 6), ws.Cells(4 + mNM, 6)).FormatConditions.AddDatabar
        .BarColor.Color = RGB(237, 125, 49)
    End With

    r = 7 + mNM
    ws.Cells(r, 1).Value = "Most extreme values (by |z-score|)"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 5)).Value = Array("Measure", "Data row", "Value", "Z-score", "Mean")
    StyleHeader ws.Range(ws.Cells(r, 1), ws.Cells(r, 5))
    Dim outv() As Variant, tot As Long, ord() As Long, tmp As Long
    tot = 0
    For j = 1 To mNM: tot = tot + eN(j): Next j
    If tot > 0 Then
        ReDim outv(1 To tot, 1 To 5)
        k = 0
        For j = 1 To mNM
            ' sort this measure's extremes by |z| desc (simple insertion)
            If eN(j) = 0 Then GoTo nextMeasure
            ReDim ord(1 To eN(j))
            For i = 1 To eN(j): ord(i) = i: Next i
            Dim a As Long, b As Long
            For a = 2 To eN(j)
                tmp = ord(a): b = a - 1
                Do While b >= 1
                    If Abs(eZ(j, ord(b))) < Abs(eZ(j, tmp)) Then ord(b + 1) = ord(b): b = b - 1 Else Exit Do
                Loop
                ord(b + 1) = tmp
            Next a
            For i = 1 To eN(j)
                k = k + 1
                outv(k, 1) = gHeaders(mCol(j)): outv(k, 2) = IIf(eRow(j, ord(i)) > 0, eRow(j, ord(i)), "-"): outv(k, 3) = eVal(j, ord(i))
                outv(k, 4) = eZ(j, ord(i)): outv(k, 5) = mMean(j)
            Next i
nextMeasure:
        Next j
        AsText ws.Cells(r + 1, 1).Resize(tot, 1)
        ws.Cells(r + 1, 1).Resize(tot, 5).Value = outv
        ws.Range(ws.Cells(r + 1, 2), ws.Cells(r + tot, 2)).NumberFormat = "#,##0"
        ws.Range(ws.Cells(r + 1, 3), ws.Cells(r + tot, 5)).NumberFormat = "#,##0.00"
    Else
        ws.Cells(r + 1, 1).Value = "No |z| > 3 values found."
    End If
    ws.Columns("A").ColumnWidth = 30: ws.Columns("B:G").ColumnWidth = 18
End Sub

Private Sub WriteCorrelation()
    Dim ws As Worksheet, j As Long, k As Long, n As Double, num As Double, den As Double, m() As Variant
    Set ws = FreshSheet("Correlation")
    ws.Range("A1").Value = "Correlation Matrix (Pearson)"
    StyleTitle ws.Range("A1"), 18
    If mNM < 2 Then ws.Range("A3").Value = "Need at least two Measure columns.": Exit Sub
    ReDim m(1 To mNM, 1 To mNM)
    AsText ws.Range(ws.Cells(3, 2), ws.Cells(3, mNM + 1))
    AsText ws.Range(ws.Cells(4, 1), ws.Cells(3 + mNM, 1))
    For j = 1 To mNM
        ws.Cells(3, j + 1).Value = gHeaders(mCol(j)): ws.Cells(j + 3, 1).Value = gHeaders(mCol(j))
        For k = 1 To mNM
            If j = k Then
                m(j, k) = 1
            Else
                Dim a As Long, b As Long
                If j < k Then a = j: b = k Else a = k: b = j
                n = pN(a, b)
                If n > 2 Then
                    num = n * pXY(a, b) - pX(a, b) * pY(a, b)
                    den = Sqr(Abs((n * pXX(a, b) - pX(a, b) ^ 2) * (n * pYY(a, b) - pY(a, b) ^ 2)))
                    If den > 0 Then m(j, k) = num / den Else m(j, k) = 0
                    If m(j, k) > 1 Then m(j, k) = 1
                    If m(j, k) < -1 Then m(j, k) = -1
                End If
            End If
        Next k
    Next j
    ws.Cells(4, 2).Resize(mNM, mNM).Value = m
    ws.Cells(4, 2).Resize(mNM, mNM).NumberFormat = "0.00"
    StyleHeader ws.Range(ws.Cells(3, 1), ws.Cells(3, mNM + 1))
    ws.Range(ws.Cells(4, 1), ws.Cells(3 + mNM, 1)).Font.Bold = True
    With ws.Cells(4, 2).Resize(mNM, mNM).FormatConditions.AddColorScale(3)
        .ColorScaleCriteria(1).Type = xlConditionValueNumber: .ColorScaleCriteria(1).Value = -1
        .ColorScaleCriteria(1).FormatColor.Color = RGB(91, 155, 213)
        .ColorScaleCriteria(2).Type = xlConditionValueNumber: .ColorScaleCriteria(2).Value = 0
        .ColorScaleCriteria(2).FormatColor.Color = RGB(255, 255, 255)
        .ColorScaleCriteria(3).Type = xlConditionValueNumber: .ColorScaleCriteria(3).Value = 1
        .ColorScaleCriteria(3).FormatColor.Color = RGB(237, 125, 49)
    End With
    ws.Columns("A").ColumnWidth = 28: ws.Columns("B:Z").ColumnWidth = 14
    ws.Rows(3).RowHeight = 42
    ws.Cells(5 + mNM, 1).Value = "Strongest relationships (|r| >= 0.5)"
    ws.Cells(5 + mNM, 1).Font.Bold = True
    Dim r As Long: r = 6 + mNM
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 3)).Value = Array("Variable A", "Variable B", "Correlation")
    StyleHeader ws.Range(ws.Cells(r, 1), ws.Cells(r, 3))
    Dim found As Long
    For j = 1 To mNM - 1
        For k = j + 1 To mNM
            If Abs(m(j, k)) >= 0.5 Then
                r = r + 1: found = found + 1
                ws.Cells(r, 1).Value = gHeaders(mCol(j)): ws.Cells(r, 2).Value = gHeaders(mCol(k)): ws.Cells(r, 3).Value = m(j, k)
                ws.Cells(r, 3).NumberFormat = "0.00"
            End If
        Next k
    Next j
    If found = 0 Then ws.Cells(r + 1, 1).Value = "No pairs with |r| >= 0.5."
End Sub

Private Sub WriteTrend(ByVal gran As String, ByVal nb As Long, ByVal base As Long, ByVal winLo As Double, _
        ByRef tCnt() As Double, ByRef tSum() As Double, ByRef tMN() As Double, _
        ByRef wCnt() As Double, ByRef wSum() As Double, ByRef wMN() As Double, _
        ByRef hCnt() As Double, ByRef hSum() As Double, ByRef hMN() As Double, ByVal outsideWin As Double, ByVal totalRows As Double)
    Dim ws As Worksheet, b As Long, j As Long, c As Long, tm As Long, nm As Long
    Set ws = FreshSheet("Trend")
    ws.Range("A1").Value = "Trend Analysis by " & gHeaders(dCol) & " (" & GranWord(gran) & ")"
    StyleTitle ws.Range("A1"), 18
    ws.Range("A2").Value = "Window: 0.5th-99.5th percentile of dates." & IIf(outsideWin > 0, " " & Format$(outsideWin, "#,##0") & " rows outside the window were excluded from trends (possible bad dates).", "")
    ws.Range("A2").Font.Italic = True
    tm = mNM: If tm > 4 Then tm = 4
    ws.Cells(4, 1).Value = "Period": ws.Cells(4, 2).Value = "Records"
    c = 2
    For j = 1 To tm
        c = c + 1: ws.Cells(4, c).Value = "Mean " & gHeaders(mCol(j))
    Next j
    c = c + 1: ws.Cells(4, c).Value = "Records change %"
    StyleHeader ws.Range(ws.Cells(4, 1), ws.Cells(4, c))
    Dim outv() As Variant
    ReDim outv(1 To nb, 1 To c)
    For b = 0 To nb - 1
        Select Case gran
            Case "Day": outv(b + 1, 1) = CDbl(winLo + b)
            Case "Month": outv(b + 1, 1) = CDbl(DateSerial((base + b) \ 12, ((base + b) Mod 12) + 1, 1))
            Case "Year": outv(b + 1, 1) = CDbl(DateSerial(base + b, 1, 1))
        End Select
        outv(b + 1, 2) = tCnt(b) * mScale
        For j = 1 To tm
            If tMN(b, j) > 0 Then outv(b + 1, 2 + j) = tSum(b, j) / tMN(b, j)
        Next j
        If b > 0 Then If tCnt(b - 1) > 0 Then outv(b + 1, c) = (tCnt(b) - tCnt(b - 1)) / tCnt(b - 1)
    Next b
    ws.Cells(5, 1).Resize(nb, c).Value = outv
    Select Case gran
        Case "Day": ws.Range(ws.Cells(5, 1), ws.Cells(4 + nb, 1)).NumberFormat = "yyyy-mm-dd"
        Case "Month": ws.Range(ws.Cells(5, 1), ws.Cells(4 + nb, 1)).NumberFormat = "mmm yyyy"
        Case "Year": ws.Range(ws.Cells(5, 1), ws.Cells(4 + nb, 1)).NumberFormat = "yyyy"
    End Select
    ws.Range(ws.Cells(5, 2), ws.Cells(4 + nb, 2)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(5, 3), ws.Cells(4 + nb, c - 1)).NumberFormat = "#,##0.00"
    ws.Range(ws.Cells(5, c), ws.Cells(4 + nb, c)).NumberFormat = "0.0%"
    ws.Columns("A").ColumnWidth = 14: ws.Columns(2).ColumnWidth = 14
    ws.Range(ws.Cells(1, 3), ws.Cells(1, c)).ColumnWidth = 18
    ws.Rows(4).RowHeight = 30
    CfgSet "TrendRows", CStr(nb): CfgSet "TrendCols", CStr(c): CfgSet "TrendGran", gran

    ' weekday table
    Dim wc As Long: wc = c + 2
    ws.Cells(4, wc).Value = "Weekday": ws.Cells(4, wc + 1).Value = "Records"
    For j = 1 To tm: ws.Cells(4, wc + 1 + j).Value = "Mean " & gHeaders(mCol(j)): Next j
    StyleHeader ws.Range(ws.Cells(4, wc), ws.Cells(4, wc + 1 + tm))
    Dim dn As Variant: dn = Array("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
    For b = 1 To 7
        ws.Cells(4 + b, wc).Value = dn(b - 1): ws.Cells(4 + b, wc + 1).Value = wCnt(b) * mScale
        For j = 1 To tm
            If wMN(b, j) > 0 Then ws.Cells(4 + b, wc + 1 + j).Value = wSum(b, j) / wMN(b, j)
        Next j
    Next b
    ws.Range(ws.Cells(5, wc + 1), ws.Cells(11, wc + 1)).NumberFormat = "#,##0"
    ws.Range(ws.Cells(5, wc + 2), ws.Cells(11, wc + 1 + tm)).NumberFormat = "#,##0.00"
    CfgSet "WeekdayCol", CStr(wc)

    ' hour table
    If hasTime Then
        ws.Cells(14, wc).Value = "Hour": ws.Cells(14, wc + 1).Value = "Records"
        For j = 1 To tm: ws.Cells(14, wc + 1 + j).Value = "Mean " & gHeaders(mCol(j)): Next j
        StyleHeader ws.Range(ws.Cells(14, wc), ws.Cells(14, wc + 1 + tm))
        For b = 0 To 23
            ws.Cells(15 + b, wc).Value = Format$(b, "00") & ":00": ws.Cells(15 + b, wc + 1).Value = hCnt(b) * mScale
            For j = 1 To tm
                If hMN(b, j) > 0 Then ws.Cells(15 + b, wc + 1 + j).Value = hSum(b, j) / hMN(b, j)
            Next j
        Next b
        ws.Range(ws.Cells(15, wc + 1), ws.Cells(38, wc + 1)).NumberFormat = "#,##0"
        ws.Range(ws.Cells(15, wc + 2), ws.Cells(38, wc + 1 + tm)).NumberFormat = "#,##0.00"
        CfgSet "HasHour", "Y"
    Else
        CfgSet "HasHour", "N"
    End If
    ws.Range(ws.Cells(1, wc), ws.Cells(1, wc + 6)).ColumnWidth = 16
End Sub

' Category breakdown (counts and measure means were accumulated in pass 2)
Private Sub WriteCategories(ByVal totalRows As Double)
    Dim ws As Worksheet, k As Long, j As Long, i As Long, r As Long, tm As Long, idx As Long
    Dim d As Object, ky As Variant, keys As Variant, tot As Double, shown As Double, startR As Long

    tm = mNM: If tm > 4 Then tm = 4
    Set ws = FreshSheet("Category")
    ws.Range("A1").Value = "Category Breakdown"
    StyleTitle ws.Range("A1"), 18
    ws.Range("A2").Value = "Top 15 values per category column by record count; mean of up to four measures per value."
    ws.Range("A2").Font.Italic = True
    r = 4
    For k = 1 To mNC
        Set d = CreateObject("Scripting.Dictionary")
        tot = 0
        For Each ky In mCatIdx(k).Keys
            d(ky) = mCatCnt(k, mCatIdx(k)(ky))
            tot = tot + d(ky)
        Next ky
        If mCatCnt(k, 0) > 0 Then tot = tot + mCatCnt(k, 0)
        keys = TopKeys(d, 15)
        AsText ws.Cells(r, 1)
        ws.Cells(r, 1).Value = gHeaders(cCol(k)) & "  (" & mCatIdx(k).Count & IIf(mCatIdx(k).Count >= CAT_CAP, "+", "") & " distinct values)"
        ws.Cells(r, 1).Font.Bold = True: ws.Cells(r, 1).Font.Size = 12
        r = r + 1
        ws.Cells(r, 1).Value = "Value": ws.Cells(r, 2).Value = "Records": ws.Cells(r, 3).Value = "Share"
        For j = 1 To tm: ws.Cells(r, 3 + j).Value = "Mean " & gHeaders(mCol(j)): Next j
        StyleHeader ws.Range(ws.Cells(r, 1), ws.Cells(r, 3 + tm))
        startR = r + 1
        shown = 0
        If d.Count > 0 Then
            For i = 0 To UBound(keys)
                r = r + 1
                ws.Cells(r, 1).NumberFormat = "@": ws.Cells(r, 1).Value = CStr(keys(i))
                ws.Cells(r, 2).Value = d(keys(i)) * mScale: ws.Cells(r, 3).Value = SafeDiv(d(keys(i)), tot)
                shown = shown + d(keys(i))
                idx = mCatIdx(k)(keys(i))
                For j = 1 To tm
                    If mCatMN(k, idx, j) > 0 Then ws.Cells(r, 3 + j).Value = mCatSum(k, idx, j) / mCatMN(k, idx, j)
                Next j
            Next i
        End If
        CfgSet "CatStart" & k, CStr(startR)
        CfgSet "CatEnd" & k, CStr(r)
        If tot - shown > 0 Then
            r = r + 1
            ws.Cells(r, 1).Value = "(all other values)": ws.Cells(r, 2).Value = (tot - shown) * mScale: ws.Cells(r, 3).Value = SafeDiv(tot - shown, tot)
            ws.Cells(r, 1).Font.Italic = True
        End If
        ws.Range(ws.Cells(startR, 2), ws.Cells(r, 2)).NumberFormat = "#,##0"
        ws.Range(ws.Cells(startR, 3), ws.Cells(r, 3)).NumberFormat = "0.0%"
        If tm > 0 Then ws.Range(ws.Cells(startR, 4), ws.Cells(r, 3 + tm)).NumberFormat = "#,##0.00"
        r = r + 3
    Next k
    CfgSet "CatCount", CStr(mNC)
    ws.Columns("A").ColumnWidth = 36: ws.Columns("B:H").ColumnWidth = 16
End Sub

' the analysis sheets that really exist (there is no Trend sheet without a date column)
Private Function MadeSheets() As String
    Dim n As Variant, s As String
    For Each n In Array("KPI", "Category", "Trend", "Anomalies", "Correlation")
        If SheetExists(CStr(n)) Then s = s & IIf(Len(s) > 0, ", ", "") & n
    Next n
    MadeSheets = s
End Function
