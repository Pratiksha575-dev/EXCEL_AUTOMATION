Attribute VB_Name = "modDashboard"
Option Explicit
'==============================================================================
' modDashboard - STEP 5: one dashboard sheet with KPI cards, insights, slicers,
' interactive PivotCharts and the analysis charts, ready to print. The pivot
' tables behind the PivotCharts live on the PivotTables sheet. Nothing here
' depends on specific column names.
'==============================================================================
Private Const DL As Double = 14          ' left margin of the dashboard, points
Private Const DW As Double = 940         ' width of the dashboard, points
Private Const CH_H As Double = 218       ' chart height, points
Private Const MAXP As Long = 8
Private Const MAXF As Long = 8          ' most filters the dashboard shows

Private mN As Long                       ' pivot charts built
Private mKey(1 To MAXP) As String, mTitle(1 To MAXP) As String, mType(1 To MAXP) As String
Private mClr(1 To MAXP) As String, mFmt(1 To MAXP) As String
Private mPt(1 To MAXP) As PivotTable
Private mTot As PivotTable
Private mPageTop As Double, mPageH As Double
Private mBreaks As Collection

' the number the charts use: the one picked on the dashboard, else the primary measure
Public Function DashMeasure() As String
    Dim s As String, c As Long
    s = CfgGet("DashMeasure")
    If Len(s) > 0 Then c = ColIndexByName(s)
    If c > 0 Then
        If gUse(c) And gRoles(c) = "Measure" And IsNumericType(gTypes(c)) Then DashMeasure = gHeaders(c): Exit Function
    End If
    DashMeasure = CfgGet("PrimaryMeasure")
End Function

' the column picked to group the charts by (0 = let the dashboard choose)
Private Function GroupColumn() As Long
    Dim s As String, c As Long
    s = CfgGet("DashGroup", "Auto")
    If s = "Auto" Then Exit Function
    c = ColIndexByName(s)
    If c > 0 Then If gUse(c) And gRoles(c) = "Category" Then GroupColumn = c
End Function

' number of different values in a column
Private Function DistinctOf(ByVal col As Long, ByVal big As Boolean, ByVal wsD As Worksheet, ByVal lastR As Long) As Long
    Dim cols() As Long, distinct() As Long, n As Long, i As Long, v As Variant, r As Long, d As Object
    CategoryList cols, distinct, n
    For i = 1 To n
        If cols(i) = col Then DistinctOf = distinct(i): Exit Function
    Next i
    DistinctOf = 1000
    On Error Resume Next
    If big Then
        v = Dax("EVALUATE ROW(""d"", DISTINCTCOUNT(" & BC(col) & "))")
        DistinctOf = CLng(v(0, 0))
    ElseIf lastR >= 3 Then
        Set d = CreateObject("Scripting.Dictionary")
        v = wsD.Range(wsD.Cells(2, col), wsD.Cells(lastR, col)).Value2
        For r = 1 To UBound(v, 1)
            d(CStr(v(r, 1))) = 1
            If d.Count > 100 Then Exit For
        Next r
        DistinctOf = d.Count
    End If
End Function

Public Sub BuildDashboard()
    Dim ws As Worksheet, big As Boolean, srcName As String, nCh As Long
    If Not HasData() Then Notify "Please load a dataset first (Step 1).", vbExclamation: Exit Sub
    FastOn
    On Error GoTo fail
    ' pivot tables need the rows on a sheet (very large CSV files use the Data Model instead)
    If Not UseBigEngine() Then
        If Val(CfgGet("EstRows", "0")) <= MAXROWS Then EnsureData
    End If
    EnsureResults
    Trace "dashboard start"
    big = BigReady()
    If Not big And SheetExists("Data") Then srcName = IIf(SheetExists("Clean"), "Clean", "Data")

    DropPivots
    Set ws = FreshSheet("Dashboard")
    ws.Cells.Font.Name = "Segoe UI"
    ws.Columns("A").ColumnWidth = 2
    gDark = (UCase$(CfgGet("DashTheme", "LIGHT")) = "DARK")
    ws.Range("A1:AZ700").Interior.Color = Th("bg")

    ChartDataReset
    mN = 0: Set mTot = Nothing
    If big Or Len(srcName) > 0 Then BuildPivots big, srcName
    BuildAnalysisData

    Application.ScreenUpdating = True        ' shapes position reliably with updating on
    LayoutDashboard ws, big

    CfgSet "ChartSig", "Y"
    gDark = False
    nCh = ws.ChartObjects.Count
    FastOff
    LogMsg "Dashboard built with " & nCh & " charts (" & mN & " PivotCharts)"
    Notify "Dashboard created: " & nCh & " charts, " & mN & " of them PivotCharts with slicers."
    Exit Sub
fail:
    Dim m As String: m = Err.Description
    On Error GoTo -1
    On Error Resume Next
    gDark = False
    Application.PrintCommunication = True
    FastOff
    Notify "Dashboard failed: " & m, vbCritical
End Sub

Private Function BigReady() As Boolean
    Dim n As String
    If CfgGet("ExactPct") <> "Y" Or ActiveSourceName() <> "FILE" Then Exit Function
    On Error Resume Next
    n = ThisWorkbook.Connections("Query - ua_big").Name
    BigReady = (Len(n) > 0)
End Function

' slicers go first, then the sheets that hold them and their pivot tables
Private Sub DropPivots()
    Dim i As Long
    Set mTot = Nothing
    For i = 1 To MAXP
        Set mPt(i) = Nothing
    Next i
    On Error Resume Next
    For i = ThisWorkbook.SlicerCaches.Count To 1 Step -1
        ThisWorkbook.SlicerCaches(i).Delete
    Next i
    On Error GoTo 0
    DeleteSheetIfExists "Dashboard"
    DeleteSheetIfExists "PivotTables"
    DeleteSheetIfExists "PivotDash"
End Sub

'==================================================================== pivots ===
' Category columns worth charting, with their number of distinct values (from the Category sheet)
Private Sub CategoryList(ByRef cols() As Long, ByRef distinct() As Long, ByRef n As Long)
    Dim cat As Worksheet, k As Long, st As Long, s As String, p As Long, c As Long, d As Long
    Dim seen As String, sig As String, r As Long, en As Long
    ReDim cols(1 To 12): ReDim distinct(1 To 12)
    n = 0
    If Not SheetExists("Category") Then Exit Sub
    Set cat = ThisWorkbook.Worksheets("Category")
    For k = 1 To CfgGetLong("CatCount", 0)
        st = CLng(CfgGet("CatStart" & k, "0"))
        If st > 2 Then
            s = CStr(cat.Cells(st - 2, 1).Value)
            p = InStrRev(s, "  (")
            If p > 0 Then
                c = ColIndexByName(Left$(s, p - 1))
                d = CLng(Val(Mid$(s, p + 3)))
                sig = "|" & d
                en = CLng(CfgGet("CatEnd" & k, "0"))
                For r = st To en
                    sig = sig & "," & cat.Cells(r, 2).Value
                Next r
                sig = sig & "|"
                If c > 0 And d >= 2 And n < 12 And InStr(seen, sig) = 0 Then n = n + 1: cols(n) = c: distinct(n) = d: seen = seen & sig
            End If
        End If
    Next k
End Sub

' True when the column's values do not all occur (nearly) equally often
Private Function IsUneven(ByVal col As Long) As Boolean
    Dim cat As Worksheet, k As Long, st As Long, en As Long, r As Long, mn As Double, mx As Double, s As String, p As Long
    IsUneven = True
    If Not SheetExists("Category") Then Exit Function
    Set cat = ThisWorkbook.Worksheets("Category")
    For k = 1 To CfgGetLong("CatCount", 0)
        st = CLng(CfgGet("CatStart" & k, "0")): en = CLng(CfgGet("CatEnd" & k, "0"))
        If st > 2 And en >= st Then
            s = CStr(cat.Cells(st - 2, 1).Value): p = InStrRev(s, "  (")
            If p > 0 Then
                If StrComp(Left$(s, p - 1), gHeaders(col), vbTextCompare) = 0 Then
                    mn = 1E+99
                    For r = st To en
                        If cat.Cells(r, 2).Value > mx Then mx = cat.Cells(r, 2).Value
                        If cat.Cells(r, 2).Value < mn Then mn = cat.Cells(r, 2).Value
                    Next r
                    IsUneven = (mx - mn > mx * 0.05)
                    Exit Function
                End If
            End If
        End If
    Next k
End Function

Private Function IsAdditive(ByVal nm As String) As Boolean
    Dim k As Variant
    For Each k In Array("amount", "total", "sales", "revenue", "price", "fare", "cost", "profit", "income", "salary", "quantity", "qty", "pay", "distance", "weight")
        If InStr(LCase$(nm), k) > 0 Then IsAdditive = True: Exit Function
    Next k
End Function

Private Sub BuildPivots(ByVal big As Boolean, ByVal srcName As String)
    Dim wp As Worksheet, wsD As Worksheet, pc As PivotCache, lastR As Long, colT As Long
    Dim cols() As Long, distinct() As Long, nCat As Long, i As Long
    Dim cA As Long, cB As Long, cC As Long, cD As Long, cE As Long, dC As Long
    Dim pm As Long, m2 As Long, cnt As Long, dt As Long

    Set wp = FreshSheet("PivotTables")
    wp.Cells.Font.Name = "Segoe UI": wp.Cells.Font.Size = 10
    wp.Range("A1").Value = "Pivot tables behind the dashboard charts"
    StyleTitle wp.Range("A1"), 16
    wp.Range("A2").Value = "Filter with the slicers on the Dashboard; these tables and their charts follow."
    wp.Range("A2").Font.Italic = True

    If Not big Then
        Set wsD = ThisWorkbook.Worksheets(srcName)
        lastR = LastUsedRow(wsD)
        If lastR < 2 Then Exit Sub
        Set pc = ThisWorkbook.PivotCaches.Create(xlDatabase, wsD.Range(wsD.Cells(1, 1), wsD.Cells(lastR, gNCols)))
    End If

    CategoryList cols, distinct, nCat
    ' a column without blanks (and not itself charted), so that "Records" counts every row
    Dim used As String: used = "|"
    For i = 1 To nCat
        used = used & cols(i) & "|"
    Next i
    ' (nor the date column: it is the rows of "Records over time")
    If BigDateCol() > 0 Then used = used & BigDateCol() & "|"
    cnt = CountColumn(big, wsD, lastR, used)

    If nCat > 0 Then
        ' counts: the first column whose bars differ
        For i = nCat To 1 Step -1
            If IsUneven(cols(i)) Then cA = cols(i)
        Next i
        If cA = 0 Then cA = cols(1)
        ' average: the first other column; total: the one after it
        For i = 1 To nCat
            If cols(i) <> cA Then
                If cB = 0 Then
                    cB = cols(i)
                ElseIf cD = 0 Then
                    cD = cols(i)
                End If
            End If
        Next i
        If cB = 0 Then cB = cA
        If cD = 0 Then cD = cA
        ' share: the column with the fewest values, other than the counted one
        dC = 1000000
        For i = 1 To nCat
            If (cols(i) <> cA Or nCat = 1) And distinct(i) < dC Then dC = distinct(i): cC = cols(i)
        Next i
        ' second count chart: a column no count chart shows yet, with bars that differ
        For i = nCat To 1 Step -1
            If cols(i) <> cA And cols(i) <> cC And distinct(i) <= 60 Then
                If IsUneven(cols(i)) Then cE = cols(i)
            End If
        Next i
    End If
    pm = ColIndexByName(DashMeasure())
    For i = 1 To gNCols
        If gUse(i) And gRoles(i) = "Measure" And IsNumericType(gTypes(i)) And i <> pm Then m2 = i: Exit For
    Next i
    Dim gx As Long, gxMany As Long
    gx = GroupColumn()
    If gx > 0 Then              ' one column picked: every category chart is about it
        cA = gx: cB = gx: cC = gx: cD = gx: cE = 0
        dC = DistinctOf(gx, big, wsD, lastR)
        If cnt = gx Then cnt = CountColumn(big, wsD, lastR, used & gx & "|")
    End If
    ' with only a date and category columns nothing is left over: count any column but the date,
    ' which "Records over time" needs for its rows
    If BigDateCol() > 0 And cnt = BigDateCol() Then cnt = CountColumn(big, wsD, lastR, "|" & cnt & "|")

    If cA > 0 Then
        AddPivot wp, pc, big, "p_count", "Records by " & gHeaders(cA), cA, cnt, xlCount, "Records", 10, "Column", "blue", "#,##0"
        AddPivot wp, pc, big, "p_share", IIf(dC > 8, "Share among the top 8: ", "Share by ") & gHeaders(cC), cC, cnt, xlCount, "Records", 8, "Doughnut", "teal", "#,##0"
        If pm > 0 Then
            AddPivot wp, pc, big, "p_avg", "Average " & gHeaders(pm) & " by " & gHeaders(cB), cB, pm, xlAverage, "Average of " & gHeaders(pm), 10, "Bar", "teal", "#,##0.00"
            If IsAdditive(gHeaders(pm)) Then
                AddPivot wp, pc, big, "p_sum", "Total " & gHeaders(pm) & " by " & gHeaders(cD), cD, pm, xlSum, "Total of " & gHeaders(pm), 10, "Column", "violet", "#,##0"
            ElseIf gx > 0 Then
                AddPivot wp, pc, big, "p_sum", "Highest " & gHeaders(pm) & " by " & gHeaders(cD), cD, pm, xlMax, "Highest " & gHeaders(pm), 10, "Column", "violet", "#,##0.00"
            ElseIf m2 > 0 Then
                AddPivot wp, pc, big, "p_sum", "Average " & gHeaders(m2) & " by " & gHeaders(cD), cD, m2, xlAverage, "Average of " & gHeaders(m2), 10, "Column", "violet", "#,##0.00"
            End If
        ElseIf cD <> cA And gx = 0 Then
            AddPivot wp, pc, big, "p_sum", "Records by " & gHeaders(cD), cD, cnt, xlCount, "Records", 10, "Column", "violet", "#,##0"
        End If
        If cE > 0 Then AddPivot wp, pc, big, "p_count2", "Records by " & gHeaders(cE), cE, cnt, xlCount, "Records", 10, "Bar", "coral", "#,##0"
    End If

    dt = BigDateCol()
    If dt > 0 And Not big And CfgGet("TrendRows") <> "" Then AddTrendPivot wp, pc, dt, cnt

    ' grand totals for the two live KPI cards
    colT = 2 + 3 * MAXP
    On Error GoTo noTot
    Set mTot = CacheFor(big, pc).CreatePivotTable(wp.Cells(5, colT), "pt_totals")
    AddData mTot, big, cnt, xlCount, "Records"
    If pm > 0 Then AddData mTot, big, pm, xlAverage, "Average of " & gHeaders(pm)
    On Error Resume Next
    wp.Cells(4, colT).Value = "All rows (after slicer filters)"
    wp.Cells(4, colT).Font.Bold = True
    wp.Columns(colT).ColumnWidth = 16: wp.Columns(colT + 1).ColumnWidth = 24
    BoxCells mTot.TableRange1
    Exit Sub
noTot:
    Trace "totals pivot skipped: " & Err.Description
    Set mTot = Nothing
End Sub

' The Data Model needs a separate cache for every pivot table; a sheet source shares one
Private Function CacheFor(ByVal big As Boolean, ByVal pc As PivotCache) As PivotCache
    If big Then
        Set CacheFor = ThisWorkbook.PivotCaches.Create(SourceType:=xlExternal, SourceData:=ThisWorkbook.Connections("ThisWorkbookDataModel"), Version:=6)
    Else
        Set CacheFor = pc
    End If
End Function

Private Function CountColumn(ByVal big As Boolean, ByVal wsD As Worksheet, ByVal lastR As Long, ByVal avoid As String) As Long
    Dim c As Long, k As Long, blanks As Double, fewest As Double
    CountColumn = 1
    If big Then
        If SheetExists("Profile") Then
            With ThisWorkbook.Worksheets("Profile")
                For c = 13 To 12 + gNCols
                    If Len(CStr(.Cells(c, 1).Value)) > 0 And Val(CStr(.Cells(c, 6).Value)) = 0 Then
                        k = ColIndexByName(CStr(.Cells(c, 1).Value))
                        If k > 0 And InStr(avoid, "|" & k & "|") = 0 Then CountColumn = k: Exit Function
                    End If
                Next c
            End With
        End If
        Exit Function
    End If
    fewest = 1E+99
    For c = 1 To gNCols
        If InStr(avoid, "|" & c & "|") = 0 Then
            blanks = Application.WorksheetFunction.CountBlank(wsD.Range(wsD.Cells(2, c), wsD.Cells(lastR, c)))
            If blanks < fewest Then fewest = blanks: CountColumn = c
            If blanks = 0 Then Exit For
        End If
    Next c
End Function

' adds one value field to a pivot table (sheet source or Data Model)
Private Sub AddData(ByVal pt As PivotTable, ByVal big As Boolean, ByVal col As Long, ByVal fn As Long, ByVal caption As String)
    Dim nm As String, m As Object
    nm = caption
    If ColIndexByName(nm) > 0 Then nm = nm & " (value)"
    If big Then
        On Error Resume Next
        Set m = pt.CubeFields.GetMeasure("[ua_big].[Column" & col & "]", fn, nm)
        On Error GoTo 0
        If m Is Nothing Then Set m = pt.CubeFields("[Measures].[" & nm & "]")
        pt.AddDataField m, nm
    Else
        pt.AddDataField pt.PivotFields(gHeaders(col)), nm, fn
    End If
End Sub

Private Sub AddPivot(ByVal wp As Worksheet, ByVal pc As PivotCache, ByVal big As Boolean, ByVal key As String, ByVal title As String, _
                     ByVal catCol As Long, ByVal valCol As Long, ByVal fn As Long, ByVal caption As String, ByVal topN As Long, _
                     ByVal defType As String, ByVal clr As String, ByVal fmt As String)
    Dim pt As PivotTable, col As Long, fld As String
    Dim tr As Range, n As Long, r As Long, labs() As String, vals() As Double, v As Variant
    If mN >= MAXP Then Exit Sub
    ProgressNote "Preparing: " & title
    On Error GoTo skip
    col = 2 + 3 * mN
    Set pt = CacheFor(big, pc).CreatePivotTable(wp.Cells(5, col), "pt_" & key)
    If big Then
        fld = "[ua_big].[Column" & catCol & "].[Column" & catCol & "]"
        pt.CubeFields("[ua_big].[Column" & catCol & "]").Orientation = xlRowField
    Else
        fld = gHeaders(catCol)
        With pt.PivotFields(fld)
            .Orientation = xlRowField
            .Position = 1
        End With
    End If
    AddData pt, big, valCol, fn, caption
    On Error Resume Next
    pt.RowAxisLayout xlTabularRow
    pt.ColumnGrand = False: pt.RowGrand = False
    pt.DataFields(1).NumberFormat = fmt
    pt.PivotFields(fld).AutoSort xlDescending, pt.DataFields(1).Name
    pt.AllowMultipleFilters = True
    If big Then
        pt.PivotFields(fld).PivotFilters.Add2 xlTopCount, pt.CubeFields(pt.DataFields(1).Name), topN
    Else
        pt.PivotFields(fld).PivotFilters.Add2 Type:=xlTopCount, DataField:=pt.DataFields(1), Value1:=topN
    End If
    pt.TableStyle2 = "PivotStyleMedium2"
    If Not big Then pt.RefreshTable     ' on the Data Model this would reload the whole file
    On Error GoTo skip

    Set tr = pt.TableRange1
    n = tr.Rows.Count - 1
    If n < 1 Then GoTo skip
    ReDim labs(1 To n): ReDim vals(1 To n)
    For r = 1 To n
        v = tr.Cells(r + 1, 1).Value
        If IsError(v) Then v = "(error)"
        labs(r) = CStr(v)
        If Len(labs(r)) = 0 Then labs(r) = "(blank)"
        v = tr.Cells(r + 1, 2).Value2
        If VarType(v) = vbDouble Then vals(r) = v
    Next r
    mN = mN + 1
    Set mPt(mN) = pt
    mKey(mN) = key: mTitle(mN) = title: mType(mN) = defType: mClr(mN) = clr: mFmt(mN) = fmt
    ChartDataAdd key, title, defType, clr, fmt, "P", labs, vals, n
    wp.Columns(col).ColumnWidth = 24: wp.Columns(col + 1).ColumnWidth = 22: wp.Columns(col + 2).ColumnWidth = 3
    wp.Cells(4, col).Value = title: wp.Cells(4, col).Font.Bold = True
    BoxCells tr
    Exit Sub
skip:
    Trace "pivot " & key & " skipped: " & Err.Description
    On Error Resume Next
    If Not pt Is Nothing Then pt.TableRange2.Clear
End Sub

' records over time, grouped to the same period as the Trend sheet. A picked month
' or day is a filter on the pivot table, so the chart stays live and the slicers
' and timeline still apply.
Private Sub AddTrendPivot(ByVal wp As Worksheet, ByVal pc As PivotCache, ByVal dt As Long, ByVal cnt As Long)
    Dim pt As PivotTable, col As Long, per As Variant, first As Range, gran As String, f As PivotField
    Dim firstDate As Double, lastDate As Double, mon As Long, oneDay As Long, years As Boolean, wsS As Worksheet
    gran = CfgGet("TrendGran")
    If mN >= MAXP Or dt = cnt Then Exit Sub
    On Error GoTo skip
    If Len(CfgGet("TrendScope")) > 0 Then
        If gran = "Hour" Then oneDay = PickedDay()
        mon = ShownMonth(gran)
        If oneDay > 0 Then mon = Year(oneDay) * 12 + Month(oneDay) - 1
    End If
    Set wsS = ThisWorkbook.Worksheets(CStr(IIf(SheetExists("Clean"), "Clean", "Data")))
    ' Excel needs many minutes to group a very large number of different times, so
    ' such files get an ordinary chart (dates without times stay quick at any size)
    If CfgGet("TrendTimes") = "Y" And LastUsedRow(wsS) - 1 > 100000 Then Exit Sub
    firstDate = Int(Application.WorksheetFunction.Min(wsS.Columns(dt)))
    lastDate = Int(Application.WorksheetFunction.Max(wsS.Columns(dt)))
    col = 2 + 3 * mN
    ' filter fields sit above the table, so a filtered one starts lower
    Set pt = pc.CreatePivotTable(wp.Cells(IIf(mon > 0, 10, 5), col), "pt_trend")
    pt.PivotFields(gHeaders(dt)).Orientation = xlRowField
    AddData pt, False, cnt, xlCount, "Records"
    '                      sec    min    hour   day    month  quarter year
    Select Case gran
        Case "Hour": per = Array(False, False, True, oneDay > 0, mon > 0, False, mon > 0)
        Case "Day"
            ' grouping by day alone would add 1 Jan of every year together
            years = (mon > 0 Or Year(firstDate) <> Year(lastDate))
            per = Array(False, False, False, True, years, False, years)
        Case "Week": per = Array(False, False, False, True, False, False, False)
        Case "Month": per = Array(False, False, False, False, True, False, True)
        Case "Quarter": per = Array(False, False, False, False, False, True, True)
        Case Else: per = Array(False, False, False, False, False, False, True)
    End Select
    Set first = pt.PivotFields(gHeaders(dt)).DataRange.Cells(1, 1)
    If gran = "Week" Then
        first.Group Start:=firstDate - Weekday(firstDate, vbMonday) + 1, End:=True, By:=7, Periods:=per
    Else
        first.Group Start:=True, End:=True, Periods:=per
    End If
    If mon > 0 Then FilterPeriod pt, mon, oneDay
    On Error Resume Next
    For Each f In pt.RowFields
        f.Subtotals = Array(False, False, False, False, False, False, False, False, False, False, False, False)
    Next f
    pt.ColumnGrand = False: pt.RowGrand = False
    pt.DataFields(1).NumberFormat = "#,##0"
    If gran = "Hour" Then ShowEveryHour pt
    pt.TableStyle2 = "PivotStyleMedium2"
    On Error GoTo skip
    If pt.TableRange1.Rows.Count > 1600 Then GoTo skip
    mN = mN + 1
    Set mPt(mN) = pt
    mKey(mN) = "trend": mTitle(mN) = TrendTitle()
    mType(mN) = IIf(pt.TableRange1.Rows.Count > 62, "Line", "Column"): mClr(mN) = "amber": mFmt(mN) = "#,##0"
    wp.Columns(col).ColumnWidth = 24: wp.Columns(col + 1).ColumnWidth = 18
    wp.Cells(4, col).Value = mTitle(mN): wp.Cells(4, col).Font.Bold = True
    BoxCells pt.TableRange1
    Exit Sub
skip:
    Trace "trend pivot skipped: " & Err.Description
    On Error Resume Next
    If Not pt Is Nothing Then pt.TableRange2.Clear
End Sub

' narrows a grouped date field to one month (year * 12 + month - 1), or one day
Private Sub FilterPeriod(ByVal pt As PivotTable, ByVal mon As Long, ByVal oneDay As Long)
    Dim f As PivotField, it As PivotItem, yf As PivotField, mf As PivotField, df As PivotField, yr As String
    yr = CStr(mon \ 12)
    For Each f In pt.RowFields
        Set it = Nothing
        On Error Resume Next
        Set it = f.PivotItems(yr)
        On Error GoTo 0
        ' Excel's group items: 12 months or 366 days of the year, plus "before" and "after"
        If Not it Is Nothing Then
            Set yf = f
        ElseIf f.PivotItems.Count = 14 Then
            Set mf = f
        ElseIf f.PivotItems.Count = 368 Then
            Set df = f
        End If
    Next f
    OnlyItem yf, yr
    OnlyItem mf, mf.PivotItems((mon Mod 12) + 2).Name
    If oneDay > 0 Then OnlyItem df, df.PivotItems(CLng(DateSerial(2000, Month(oneDay), Day(oneDay)) - DateSerial(2000, 1, 1)) + 2).Name
End Sub

Private Sub OnlyItem(ByVal f As PivotField, ByVal itemName As String)
    f.Orientation = xlPageField
    f.ClearAllFilters
    f.CurrentPage = itemName
End Sub

' keeps hours without records on the axis, without the "before" and "after" items
Private Sub ShowEveryHour(ByVal pt As PivotTable)
    Dim f As PivotField
    For Each f In pt.RowFields
        If f.PivotItems.Count = 26 Then
            f.ShowAllItems = True
            f.PivotItems(1).Visible = False
            f.PivotItems(26).Visible = False
        End If
    Next f
End Sub

'============================================================= analysis data ===
Private Sub AddSeries(ByVal key As String, ByVal title As String, ByVal defType As String, ByVal clr As String, ByVal fmt As String, _
                      ByVal sh As Worksheet, ByVal r1 As Long, ByVal r2 As Long, ByVal labCol As Long, ByVal valCol As Long, _
                      Optional ByVal labFmt As String = "", Optional ByVal section As String = "A")
    Dim labs() As String, vals() As Double, n As Long, r As Long, v As Variant
    If r2 < r1 Then Exit Sub
    ReDim labs(1 To r2 - r1 + 1): ReDim vals(1 To r2 - r1 + 1)
    For r = r1 To r2
        v = sh.Cells(r, valCol).Value2
        If VarType(v) = vbDouble And Len(CStr(sh.Cells(r, labCol).Value)) > 0 Then
            n = n + 1
            If Len(labFmt) > 0 Then labs(n) = Format$(sh.Cells(r, labCol).Value, labFmt) Else labs(n) = CStr(sh.Cells(r, labCol).Value)
            vals(n) = v
        End If
    Next r
    ChartDataAdd key, title, defType, clr, fmt, section, labs, vals, n
End Sub

Private Sub BuildAnalysisData()
    Dim t As Worksheet, nb As Long, wc As Long, c As Long, r As Long, labFmt As String, i As Long, hasLive As Boolean, shape1 As String
    Dim pm As String: pm = DashMeasure()
    If SheetExists("Trend") And CfgGet("TrendRows") <> "" Then
        Set t = ThisWorkbook.Worksheets("Trend")
        nb = CLng(CfgGet("TrendRows"))
        labFmt = TrendLabelFormat(CfgGet("TrendGran"))
        If CfgGet("TrendGran") = "Day" And Len(CfgGet("TrendScope")) > 0 Then labFmt = "dd"   ' the title names the month
        shape1 = IIf(nb > 62, "Line", "Column")
        For i = 1 To mN
            If mKey(i) = "trend" Then hasLive = True
        Next i
        AddSeries "trend", TrendTitle(), shape1, "amber", "#,##0", t, 5, 4 + nb, 1, 2, labFmt, IIf(hasLive, "P", "A")
        For c = 3 To CLng(CfgGet("TrendCols")) - 1
            If StrComp(CStr(t.Cells(4, c).Value), "Mean " & pm, vbTextCompare) = 0 Then
                AddSeries "a_avgtrend", "Average " & pm & IIf(CfgGet("TrendGran") = "Hour", " by hour", " over time") & IIf(Len(CfgGet("TrendScope")) > 0, " (" & CfgGet("TrendScope") & ")", ""), "Line", "blue", "#,##0.00", t, 5, 4 + nb, 1, c, labFmt
            End If
        Next c
        If CfgGet("WeekdayCol") <> "" Then
            wc = CLng(CfgGet("WeekdayCol"))
            AddSeries "a_week", "Records by weekday", "Column", "teal", "#,##0", t, 5, 11, wc, wc + 1
        End If
        If CfgGet("HasHour") = "Y" And Not (CfgGet("TrendGran") = "Hour" And Len(CfgGet("TrendScope")) = 0) Then
            wc = CLng(CfgGet("TrendCols")) + 2
            AddSeries "a_hour", "Records by hour of day (all dates)", "Line", "coral", "#,##0", t, 15, 38, wc, wc + 1, "hh:nn"
        End If
    End If
    If CfgGet("HistRow") <> "" Then
        r = CLng(CfgGet("HistRow"))
        AddSeries "a_hist", "Distribution of " & CfgGet("PrimaryMeasure"), "Column", "violet", "0%", ThisWorkbook.Worksheets("KPI"), r + 1, r + 20, 1, 2
    End If
    If SheetExists("Anomalies") Then
        Set t = ThisWorkbook.Worksheets("Anomalies")
        r = 5
        Do While Len(CStr(t.Cells(r, 1).Value)) > 0 And r < 30
            r = r + 1
        Loop
        If VarType(t.Cells(5, 6).Value2) = vbDouble Then AddSeries "a_anom", "Outliers by measure (share of values)", "Bar", "coral", "0.0%", t, 5, r - 1, 1, 6
    End If
    AddCorrelationData
    If SheetExists("Profile") Then AddSeries "a_qual", "Data quality dimensions", "Bar", "teal", "0%", ThisWorkbook.Worksheets("Profile"), 5, 8, 1, 2
End Sub

' the strongest eight pairs of the correlation matrix
Private Sub AddCorrelationData()
    Dim ws As Worksheet, n As Long, j As Long, k As Long, m As Long
    Dim nm() As String, rv() As Double, tn As String, tv As Double
    If Not SheetExists("Correlation") Then Exit Sub
    Set ws = ThisWorkbook.Worksheets("Correlation")
    Do While Len(CStr(ws.Cells(3, 2 + n).Value)) > 0
        n = n + 1
    Loop
    If n < 2 Then Exit Sub
    ReDim nm(1 To n * n): ReDim rv(1 To n * n)
    For j = 1 To n - 1
        For k = j + 1 To n
            If VarType(ws.Cells(3 + j, 1 + k).Value2) = vbDouble Then
                m = m + 1
                nm(m) = CStr(ws.Cells(3, 1 + j).Value) & " / " & CStr(ws.Cells(3, 1 + k).Value)
                rv(m) = ws.Cells(3 + j, 1 + k).Value2
            End If
        Next k
    Next j
    If m = 0 Then Exit Sub
    For j = 2 To m
        tn = nm(j): tv = rv(j): k = j - 1
        Do While k >= 1
            If Abs(rv(k)) >= Abs(tv) Then Exit Do
            nm(k + 1) = nm(k): rv(k + 1) = rv(k): k = k - 1
        Loop
        nm(k + 1) = tn: rv(k + 1) = tv
    Next j
    If m > 8 Then m = 8
    Do While m > 0
        If Abs(rv(m)) >= 0.1 Then Exit Do
        m = m - 1
    Loop
    ChartDataAdd "a_corr", "Strongest correlations between measures (r)", "Bar", "blue", "0.00", "A", nm, rv, m
End Sub

'==================================================================== layout ===
' moves y to the next printed page when a block of height h would be cut in two
Private Function PageFit(ByVal ws As Worksheet, ByVal y As Double, ByVal h As Double) As Double
    Dim r As Long
    If y + h - mPageTop > mPageH Then
        r = 1
        Do While ws.Rows(r + 1).Top < y - 4
            r = r + 1
        Loop
        r = r + 1
        mBreaks.Add r
        mPageTop = ws.Rows(r).Top
        y = mPageTop + 8
    End If
    PageFit = y
End Function

Private Sub Button(ByVal ws As Worksheet, ByVal nm As String, ByVal L As Double, ByVal T As Double, ByVal W As Double, _
                   ByVal caption As String, ByVal macro As String, Optional ByVal primary As Boolean = False)
    Dim s As Shape
    Set s = AddBox(ws, nm, L, T, W, 27, IIf(primary, Th("blue"), Th("card")), IIf(primary, -1, Th("border")), 6, macro)
    BoxText s, caption, 10, IIf(primary, RGB(255, 255, 255), Th("ink")), primary, True, 4
    s.DrawingObject.PrintObject = False
End Sub

Private Sub Heading(ByVal ws As Worksheet, ByVal nm As String, ByRef y As Double, ByVal text As String, ByVal keepWith As Double)
    Dim s As Shape
    y = PageFit(ws, y, 24 + keepWith)
    Set s = AddBox(ws, nm, DL, y, DW, 20, Th("bg"))
    BoxText s, text, 12, Th("ink"), True, False, 0
    y = y + 24
End Sub

Private Sub LayoutDashboard(ByVal ws As Worksheet, ByVal big As Boolean)
    Dim s As Shape, y As Double, x As Double, i As Long, k As Long, rowsTxt As String, pm As String
    Dim paperW As Double, paperH As Double, wp As Worksheet

    paperW = 792: paperH = 612
    On Error Resume Next
    If ws.PageSetup.PaperSize = xlPaperA4 Then paperW = 842: paperH = 595
    On Error GoTo 0
    mPageH = (paperH - 29) / ((paperW - 29) / (DW + 2 * DL + 12)) * 0.975
    mPageTop = 0
    Set mBreaks = New Collection
    pm = DashMeasure()
    rowsTxt = Format$(Val(CfgGet("RowsInSource", CfgGet("EstRows", "0"))), "#,##0")

    ' ---- header and toolbar ----------------------------------------------------------
    Set s = AddBox(ws, "hdr_bg", 0, 0, DW + 2 * DL, 60, Th("card"))
    Set s = AddBox(ws, "hdr_line", 0, 60, DW + 2 * DL, 1, Th("border"))
    Set s = AddBox(ws, "hdr_title", DL, 7, DW - 400, 27, Th("card"))
    BoxText s, CfgGet("DatasetName") & " dashboard", 17, Th("ink"), True, False, 0
    Set s = AddBox(ws, "hdr_sub", DL, 34, DW - 400, 19, Th("card"))
    BoxText s, rowsTxt & " rows, " & gNCols & " columns. Generated " & Format$(Now, "dd mmm yyyy, hh:nn"), 9.5, Th("muted"), False, False, 0
    x = DL + DW - 376
    Button ws, "btn_home", x, 17, 76, "Home", "modMain.GoHome"
    Button ws, "btn_print", x + 84, 17, 76, "Print", "modDashboard.PrintDashboard", True
    Button ws, "btn_pdf", x + 168, 17, 90, "Save as PDF", "modDashboard.SaveDashboardPdf"
    Button ws, "hdr_theme", x + 266, 17, 110, IIf(gDark, "Light mode", "Dark mode"), "modMain.CmdToggleTheme"

    Set s = AddBox(ws, "tool_label", DL, 70, 116, 22, Th("bg"))
    BoxText s, "Chart type for all:", 10, Th("muted"), False, False, 0
    s.DrawingObject.PrintObject = False
    AddAllPicker ws, DL + 118, 72, 100
    If mN > 0 Then Button ws, "btn_reset", DL + 232, 68, 100, "Reset filters", "modDashboard.ResetFilters"
    AddViewPickers ws, 98

    ' ---- KPI cards ------------------------------------------------------------------
    Dim lab(1 To 4) As String, vl(1 To 4) As String, sb(1 To 4) As String, link(1 To 4) As String
    Dim cMean As Double, cMed As Double, hasPm As Boolean, rr As Long, kpi As Worksheet
    If SheetExists("KPI") And Len(pm) > 0 Then
        Set kpi = ThisWorkbook.Worksheets("KPI")
        For rr = 5 To kpi.Cells(kpi.Rows.Count, 1).End(xlUp).Row
            If StrComp(CStr(kpi.Cells(rr, 1).Value), pm, vbTextCompare) = 0 Then
                cMean = kpi.Cells(rr, 4).Value: cMed = kpi.Cells(rr, 9).Value: hasPm = True
                Exit For
            End If
        Next rr
    End If
    lab(1) = "Total rows": vl(1) = rowsTxt: sb(1) = gNCols & " columns"
    lab(2) = "Data quality": vl(2) = Format$(Val(CfgGet("Q_Overall", "0")), "0.0%"): sb(2) = Format$(Val(CfgGet("TotalMissing", "0")), "#,##0") & " missing cells"
    If hasPm Then
        lab(3) = "Average " & pm: vl(3) = FmtNum(cMean): sb(3) = "median of all rows " & FmtNum(cMed)
    Else
        lab(3) = "Measure columns": vl(3) = CStr(CountByRole("Measure")): sb(3) = "set roles on the Schema sheet"
    End If
    lab(4) = "Anomaly rate": vl(4) = "-": sb(4) = "no numeric measure"
    If SheetExists("Anomalies") And hasPm Then
        Dim an As Worksheet: Set an = ThisWorkbook.Worksheets("Anomalies")
        For rr = 5 To 19
            If StrComp(CStr(an.Cells(rr, 1).Value), pm, vbTextCompare) = 0 Then
                vl(4) = Format$(an.Cells(rr, 6).Value, "0.0%"): sb(4) = Format$(an.Cells(rr, 5).Value, "#,##0") & " outlying values"
                Exit For
            End If
        Next rr
    End If
    ' the row count and the average follow the slicers
    If Not mTot Is Nothing Then
        Dim body As Range, hc As Range
        Set wp = ThisWorkbook.Worksheets("PivotTables")
        Set body = mTot.DataBodyRange
        Set hc = wp.Cells(2, body.Column)
        hc.Formula = "=IFERROR(TEXT(" & body.Cells(1, 1).Address & ",""#,##0""),""0"")"
        link(1) = "='PivotTables'!" & hc.Address
        lab(1) = "Rows shown": sb(1) = "of " & rowsTxt & " rows, " & gNCols & " columns"
        If hasPm And body.Columns.Count > 1 Then
            hc.Offset(0, 1).Formula = "=IFERROR(TEXT(" & body.Cells(1, 2).Address & "," & IIf(Abs(cMean) >= 100, """#,##0""", """#,##0.00""") & "),""-"")"
            link(3) = "='PivotTables'!" & hc.Offset(0, 1).Address
        End If
        wp.Range(hc, hc.Offset(0, 1)).Font.Color = RGB(150, 150, 150)
        Application.Calculate
    End If
    Dim kw As Double: kw = (DW - 30) / 4
    For i = 1 To 4
        x = DL + (i - 1) * (kw + 10)
        Set s = AddBox(ws, "kpi_" & i, x, 128, kw, 76, Th("card"), Th("border"))
        Set s = AddBox(ws, "kpibar_" & i, x, 128, kw, 3, ThSeries(i))
        Set s = AddBox(ws, "kpil_" & i, x + 3, 135, kw - 6, 17, Th("card"))
        BoxText s, IIf(Len(lab(i)) > 40, Left$(lab(i), 38) & "...", lab(i)), 9.5, Th("muted"), False, False, 6
        Set s = AddBox(ws, "kpiv_" & i, x + 3, 152, kw - 6, 31, Th("card"))
        BoxText s, vl(i), 20, Th("ink"), True, False, 6
        If Len(link(i)) > 0 Then
            s.DrawingObject.Formula = link(i)
            With s.TextFrame2.TextRange.Font
                .Name = "Segoe UI": .Size = 20: .Bold = msoTrue: .Fill.ForeColor.RGB = Th("ink")
            End With
        End If
        Set s = AddBox(ws, "kpis_" & i, x + 3, 183, kw - 6, 16, Th("card"))
        BoxText s, sb(i), 9, ThSeries(i), False, False, 6
    Next i

    ' ---- key insights -----------------------------------------------------------------
    Dim ins As Collection, t As String, n As Long, ln As String
    Set ins = BuildInsights()
    y = 216
    t = "Key insights"
    For i = 2 To ins.Count
        If n >= 5 Then Exit For
        ln = ins(i): If Len(ln) > 170 Then ln = Left$(ln, 167) & "..."
        t = t & vbCr & ChrW(9613) & "  " & ln: n = n + 1
    Next i
    Set s = AddBox(ws, "insights", DL, y, DW, 32 + n * 16, Th("card"), Th("border"), 8)
    BoxText s, t, 9.5, Th("ink"), False, False, 12, False
    With s.TextFrame2
        .MarginTop = 9
        .TextRange.ParagraphFormat.SpaceAfter = 3
        .TextRange.Paragraphs(1).Font.Size = 11: .TextRange.Paragraphs(1).Font.Bold = msoTrue
        For i = 1 To n
            .TextRange.Paragraphs(i + 1).Characters(1, 1).Font.Fill.ForeColor.RGB = ThSeries(Choose(i, 1, 3, 4, 2, 5))
        Next i
    End With
    y = y + 32 + n * 16 + 10

    ' ---- slicers ------------------------------------------------------------------------
    If mN > 0 Then AddSlicers ws, big, y

    ' ---- pivot charts ---------------------------------------------------------------------
    Dim cw As Double: cw = (DW - 10) / 2
    Dim co As ChartObject, typ As String
    If mN > 0 Then
        Heading ws, "head_pivot", y, "PivotCharts (follow the filters)" & IIf(Len(CfgGet("TrendScope")) > 0, " - showing " & CfgGet("TrendScope"), ""), CH_H
        For i = 1 To mN
            If i Mod 2 = 1 Then y = PageFit(ws, y, CH_H)
            ProgressNote "Drawing live chart " & i & " of " & mN
            Set co = ws.ChartObjects.Add(DL + IIf(i Mod 2 = 1, 0, cw + 10), y, cw, CH_H)
            co.Name = "ch_" & mKey(i)
            co.Placement = xlMove
            Trace "pivot chart " & mKey(i)
            co.Chart.SetSourceData mPt(i).TableRange1
            On Error Resume Next
            co.Chart.ShowAllFieldButtons = False
            On Error GoTo 0
            StyleChartCard co.Chart, mTitle(i)
            typ = EffectiveType(mKey(i), mType(i))
            ApplyType co.Chart, typ, mClr(i), mFmt(i)
            AddTypePicker ws, co, typ
            If i Mod 2 = 0 Or i = mN Then y = y + CH_H + 10
        Next i
        y = y + 6
    End If

    ShowPickedDates

    ' ---- analysis charts -------------------------------------------------------------------
    For i = 1 To ChartCount()
        If ChartInfo(i, 6) = "A" Then
            If k = 0 Then Heading ws, "head_analysis", y, "Analysis charts (slicers do not change these)", CH_H
            If k Mod 2 = 0 Then y = PageFit(ws, y, CH_H)
            ProgressNote "Drawing analysis chart " & k + 1
            MakeDataChart ws, i, DL + IIf(k Mod 2 = 0, 0, cw + 10), y, cw, CH_H
            k = k + 1
            If k Mod 2 = 0 Then y = y + CH_H + 10
        End If
    Next i
    If k Mod 2 = 1 Then y = y + CH_H + 10

    ' ---- window and page setup -------------------------------------------------------------
    On Error Resume Next
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ActiveWindow.Zoom = 100
    ActiveWindow.ScrollRow = 1: ActiveWindow.ScrollColumn = 1
    ws.Tab.Color = Th("blue")
    ws.Range("A1").Select
    Trace "dashboard page setup"
    Dim lastRow As Long
    lastRow = 1
    Do While ws.Rows(lastRow).Top < y
        lastRow = lastRow + 1
    Loop
    ws.PageSetup.PrintArea = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, ws.Shapes("hdr_bg").BottomRightCell.Column)).Address
    Application.PrintCommunication = False
    With ws.PageSetup
        .Orientation = xlLandscape: .Zoom = False: .FitToPagesWide = 1: .FitToPagesTall = False
        .LeftMargin = Application.InchesToPoints(0.2): .RightMargin = Application.InchesToPoints(0.2)
        .TopMargin = Application.InchesToPoints(0.2): .BottomMargin = Application.InchesToPoints(0.2)
        .HeaderMargin = 0: .FooterMargin = 0
        .CenterHorizontally = True
    End With
    Application.PrintCommunication = True
    ws.ResetAllPageBreaks
    Dim br As Variant
    For Each br In mBreaks
        ws.HPageBreaks.Add ws.Rows(br)
    Next br
    On Error GoTo 0
End Sub

' "Group by", "Number" and "Trend by" lists above the cards
Private Sub AddViewPickers(ByVal ws As Worksheet, ByVal T As Double)
    Dim x As Double, i As Long
    x = DL
    If mN > 0 Then
        PickerLabel ws, "lbl_group", x, T, 52, "Group by:"
        AddViewList ws, "dd_group", x + 54, T + 2, 140, "DashGroup", "Category"
        x = x + 204
    End If
    If CountByRole("Measure") > 0 Then
        PickerLabel ws, "lbl_number", x, T, 50, "Number:"
        AddViewList ws, "dd_number", x + 52, T + 2, 140, "DashMeasure", "Measure"
        x = x + 202
    End If
    If SheetExists("TrendBase") Then
        PickerLabel ws, "lbl_period", x, T, 52, "Trend by:"
        AddPeriodPicker ws, x + 54, T + 2, 90, "dd_period"
        x = x + 154
        If MonthFilterApplies() Then
            PickerLabel ws, "lbl_month", x, T, 42, "Month:"
            AddMonthPicker ws, x + 44, T + 2, 96
            x = x + 150
        End If
        If DayFilterApplies() Then
            PickerLabel ws, "lbl_day", x, T, 28, "Day:"
            AddDayPicker ws, x + 30, T + 2, 82
        End If
    End If
End Sub

Private Sub PickerLabel(ByVal ws As Worksheet, ByVal nm As String, ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal text As String)
    Dim s As Shape
    Set s = AddBox(ws, nm, L, T, W, 22, Th("bg"))
    BoxText s, text, 10, Th("muted"), False, False, 0
    s.DrawingObject.PrintObject = False
End Sub

Private Sub AddViewList(ByVal ws As Worksheet, ByVal nm As String, ByVal L As Double, ByVal T As Double, ByVal W As Double, _
                        ByVal key As String, ByVal role As String)
    Dim dd As Object, c As Long, i As Long, cur As String
    Set dd = ws.DropDowns.Add(L, T, W, 18)
    dd.Name = nm
    If role = "Category" Then
        cur = "Auto": dd.AddItem "Auto": i = 1: dd.ListIndex = 1
        If GroupColumn() > 0 Then cur = gHeaders(GroupColumn())
    Else
        cur = DashMeasure()
    End If
    Dim nMeas As Long
    For c = 1 To gNCols
        If gUse(c) And gRoles(c) = role Then
            If role = "Measure" And IsNumericType(gTypes(c)) Then nMeas = nMeas + 1
            If role = "Category" Or (IsNumericType(gTypes(c)) And nMeas <= 12) Then
                dd.AddItem gHeaders(c): i = i + 1
                If gHeaders(c) = cur Then dd.ListIndex = i
            End If
        End If
    Next c
    dd.OnAction = "modMain.PickView"
    dd.PrintObject = False
End Sub

' the columns that can be filters (2 to 60 different values), in file order
Public Function FilterChoices(ByRef cols() As Long, ByRef counts() As Long) As Long
    Dim c As Long, n As Long, d As Long
    LoadSchemaState
    ReDim cols(1 To gNCols): ReDim counts(1 To gNCols)
    For c = 1 To gNCols
        If gUse(c) And Not IsDateType(gTypes(c)) Then
            d = DifferentValues(c)
            If d >= 2 And d <= 60 Then n = n + 1: cols(n) = c: counts(n) = d
        End If
    Next c
    FilterChoices = n
End Function

' how many different values the column has; counting stops at 61
Private Function DifferentValues(ByVal col As Long) As Long
    Dim ws As Worksheet, v As Variant, seen As Object, i As Long, lastR As Long, s As String
    If SheetExists("Data") And Not BigReady() Then
        Set ws = ThisWorkbook.Worksheets(CStr(IIf(SheetExists("Clean"), "Clean", "Data")))
        lastR = LastUsedRow(ws)
        If lastR < 3 Then Exit Function
        v = ws.Range(ws.Cells(2, col), ws.Cells(lastR, col)).Value2
        Set seen = CreateObject("Scripting.Dictionary")
        seen.CompareMode = 1                 ' a slicer does not tell "a" from "A"
        For i = 1 To UBound(v, 1)
            If Not IsEmpty(v(i, 1)) And Not IsError(v(i, 1)) Then
                seen(CStr(v(i, 1))) = 1
                If seen.Count > 60 Then Exit For
            End If
        Next i
        DifferentValues = seen.Count
    ElseIf SheetExists("Profile") Then       ' very large files are not on a sheet
        With ThisWorkbook.Worksheets("Profile")
            For i = 13 To 12 + gNCols
                If CStr(.Cells(i, 1).Value) = gHeaders(col) Then
                    s = CStr(.Cells(i, 8).Value)
                    If InStr(s, "+") > 0 Then DifferentValues = 61 Else DifferentValues = CLng(Val(s))
                    Exit For
                End If
            Next i
        End With
    End If
End Function

' the filter columns: those ticked under "Choose filters", else picked automatically
Public Function FilterColumns(ByRef pick() As Long) As Long
    Dim cols() As Long, distinct() As Long, nCat As Long, i As Long, c As Long, n As Long, s As Variant
    LoadSchemaState
    ReDim pick(1 To MAXF)
    For Each s In Split(CfgGet("DashFilters"), vbTab)
        c = ColIndexByName(CStr(s))
        If c > 0 And n < MAXF Then If gUse(c) Then n = n + 1: pick(n) = c
    Next s
    If n = 0 Then
        CategoryList cols, distinct, nCat
        c = GroupColumn()
        If c > 0 Then n = 1: pick(1) = c
        For i = 1 To nCat
            If n < 4 And distinct(i) <= 60 And cols(i) <> pick(1) Then n = n + 1: pick(n) = cols(i)
        Next i
    End If
    FilterColumns = n
End Function

' a slicer for each filter column plus a date timeline, wired to every pivot table
Private Sub AddSlicers(ByVal ws As Worksheet, ByVal big As Boolean, ByRef y As Double)
    Dim i As Long, j As Long, n As Long
    Dim sc As SlicerCache, sl As Slicer, sw As Double, pick() As Long, dt As Long
    n = FilterColumns(pick)
    dt = BigDateCol()
    Heading ws, "head_filters", y, "Filters (they change the PivotCharts and the figures marked 'shown')", 120
    Button ws, "btn_filters", DL + DW - 112, y - 29, 112, "Choose filters", "modMain.ShowFilterForm"
    sw = (DW - 30) / 4
    For i = 1 To n
        If j = 4 Then y = PageFit(ws, y + 114, 108): j = 0
        Set sc = Nothing: Set sl = Nothing
        On Error Resume Next
        If big Then
            Set sc = ThisWorkbook.SlicerCaches.Add2(mPt(1), "[ua_big].[Column" & pick(i) & "]")
            If Not sc Is Nothing Then Set sl = sc.Slicers.Add(ws, "[ua_big].[Column" & pick(i) & "].[Column" & pick(i) & "]", "sl_" & i, gHeaders(pick(i)), y, DL + j * (sw + 10), sw, 108)
        Else
            Set sc = ThisWorkbook.SlicerCaches.Add2(mPt(1), gHeaders(pick(i)))
            If Not sc Is Nothing Then Set sl = sc.Slicers.Add(ws, , "sl_" & i, gHeaders(pick(i)), y, DL + j * (sw + 10), sw, 108)
        End If
        If Not sl Is Nothing Then
            ConnectSlicer sc
            If gDark Then sl.Style = DarkStyle("SlicerStyleDark1", "ua_slicer_dark") Else sl.Style = "SlicerStyleLight1"
            j = j + 1
        ElseIf Not sc Is Nothing Then
            sc.Delete
        End If
        On Error GoTo 0
    Next i
    If j > 0 Then y = y + 114
    If dt > 0 Then
        Set sc = Nothing: Set sl = Nothing
        y = PageFit(ws, y, 108)
        On Error Resume Next
        If big Then
            Set sc = ThisWorkbook.SlicerCaches.Add2(mPt(1), "[ua_big].[Column" & dt & "]", , xlTimeline)
        Else
            Set sc = ThisWorkbook.SlicerCaches.Add2(mPt(1), gHeaders(dt), , xlTimeline)
        End If
        If Not sc Is Nothing Then
            Set sl = sc.Slicers.Add(ws, , "tl_date", gHeaders(dt), y, DL, DW, 108)
            If sl Is Nothing Then
                sc.Delete
            Else
                ConnectSlicer sc
                If gDark Then sl.Style = DarkStyle("TimeSlicerStyleDark1", "ua_timeline_dark") Else sl.Style = "TimeSlicerStyleLight1"
                y = y + 118
            End If
        End If
        On Error GoTo 0
    End If
    y = y + 4
End Sub

' Excel's own "dark" slicer styles keep a white box, so a copy with a dark box is made once
Private Function DarkStyle(ByVal baseName As String, ByVal nm As String) As String
    Dim st As TableStyle
    DarkStyle = baseName
    On Error Resume Next
    Set st = ThisWorkbook.TableStyles(nm)
    If st Is Nothing Then
        Set st = ThisWorkbook.TableStyles(baseName).Duplicate(nm)
        If st Is Nothing Then Exit Function
        With st.TableStyleElements(xlWholeTable)
            .Interior.Color = Th("card")
            .Font.Color = Th("ink")
        End With
        st.TableStyleElements(xlHeaderRow).Font.Color = Th("ink")
        With st.TableStyleElements(xlSlicerUnselectedItemWithData)
            .Interior.Color = Th("border"): .Font.Color = Th("ink")
        End With
        With st.TableStyleElements(xlSlicerSelectedItemWithData)
            .Interior.Color = Th("blue"): .Font.Color = RGB(255, 255, 255)
        End With
    End If
    DarkStyle = nm
End Function

Private Sub ConnectSlicer(ByVal sc As SlicerCache)
    Dim i As Long
    On Error Resume Next
    For i = 2 To mN
        sc.PivotTables.AddPivotTable mPt(i)
    Next i
    If Not mTot Is Nothing Then sc.PivotTables.AddPivotTable mTot
End Sub

' a month or day picked for the trend is set on the date timeline too, so that
' every PivotChart and "shown" figure covers the same dates
Private Sub ShowPickedDates()
    Dim sc As SlicerCache, gran As String, mon As Long, oneDay As Long, d1 As Date, d2 As Date
    If Len(CfgGet("TrendScope")) = 0 Then Exit Sub
    gran = CfgGet("TrendGran")
    If gran = "Hour" Then oneDay = PickedDay()
    If oneDay > 0 Then
        d1 = oneDay: d2 = oneDay
    Else
        mon = ShownMonth(gran)
        If mon = 0 Then Exit Sub
        d1 = DateSerial(mon \ 12, (mon Mod 12) + 1, 1)
        d2 = DateSerial(mon \ 12, (mon Mod 12) + 2, 0)
    End If
    On Error Resume Next
    For Each sc In ThisWorkbook.SlicerCaches
        If sc.SlicerCacheType = xlTimeline Then
            Err.Clear
            sc.TimelineState.SetFilterDateRange d1, d2
            If Err.Number <> 0 Then Trace "timeline range not set: " & Err.Description
        End If
    Next sc
End Sub

'==================================================================== actions ==
Public Sub ResetFilters()
    Dim sc As SlicerCache
    If Busy() Then Exit Sub
    On Error Resume Next
    For Each sc In ThisWorkbook.SlicerCaches
        sc.ClearAllFilters
    Next sc
    ShowPickedDates        ' the Month / Day choice stays in force
End Sub

Public Sub PrintDashboard()
    If Busy() Then Exit Sub
    If Not SheetExists("Dashboard") Then Exit Sub
    ThisWorkbook.Worksheets("Dashboard").Activate
    On Error Resume Next
    Application.Dialogs(xlDialogPrint).Show
End Sub

Public Sub SaveDashboardPdf(Optional ByVal path As String = "")
    Dim p As Variant
    If Busy() Then Exit Sub
    If Not SheetExists("Dashboard") Then Exit Sub
    If Len(path) = 0 Then
        p = Application.GetSaveAsFilename(InitialFileName:=CfgGet("DatasetName") & "_dashboard.pdf", FileFilter:="PDF (*.pdf),*.pdf", Title:="Save dashboard as PDF")
        If VarType(p) = vbBoolean Then Exit Sub
        path = CStr(p)
    End If
    On Error GoTo fail
    ThisWorkbook.Worksheets("Dashboard").ExportAsFixedFormat 0, path
    LogMsg "Dashboard exported to " & path
    Notify "Dashboard saved to:" & vbCrLf & path
    Exit Sub
fail:
    Notify "Could not save the PDF to " & path & vbCrLf & "Close it if it is open in a viewer and check the folder. (" & Err.Description & ")", vbCritical
End Sub

' Re-runs analysis / profile when they are missing or older than the current settings
Public Sub EnsureResults()
    Dim sv As Boolean
    sv = gQuiet: gQuiet = True
    If Not SheetExists("KPI") Or CfgGet("AnaSig") <> AnaSig() Then RunAnalysis
    If Not SheetExists("Profile") Or CfgGet("ProfSig") <> ProfSig() Then RunProfile
    gQuiet = sv
End Sub

'==================================================================== numbers ==
Public Function FmtNum(ByVal v As Double) As String
    Dim a As Double: a = Abs(v)
    If a >= 1000000000# Then
        FmtNum = Format$(v / 1000000000#, "0.00") & "B"
    ElseIf a >= 1000000# Then
        FmtNum = Format$(v / 1000000#, "0.00") & "M"
    ElseIf a >= 10000 Then
        FmtNum = Format$(v / 1000#, "0.0") & "K"
    ElseIf a >= 100 Then
        FmtNum = Format$(v, "#,##0")
    Else
        FmtNum = Format$(v, "0.00")
    End If
End Function

'------------------------------------------------------------------- insights --
Public Function BuildInsights() As Collection
    Dim c As New Collection, s As String
    Dim ws As Worksheet, r As Long, lastR As Long, best As Double, bestName As String

    c.Add "Dataset has " & Format$(Val(CfgGet("RowsInSource", CfgGet("EstRows", "0"))), "#,##0") & " rows and " & gNCols & _
          " columns; overall data-quality score is " & Format$(Val(CfgGet("Q_Overall", "0")), "0.0%") & "."

    If SheetExists("Profile") Then
        Set ws = ThisWorkbook.Worksheets("Profile")
        lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        best = -1
        For r = 13 To lastR
            If Val(CStr(ws.Cells(r, 6).Value)) > best Then best = ws.Cells(r, 6).Value: bestName = CStr(ws.Cells(r, 1).Value)
        Next r
        If best > 0 Then
            c.Add "Most incomplete column: '" & bestName & "' (" & Format$(best, "0.0%") & " missing). Total missing cells: " & Format$(Val(CfgGet("TotalMissing", "0")), "#,##0") & "."
        ElseIf lastR >= 13 Then
            c.Add "No missing values were found in any profiled column."
        End If
    End If

    If SheetExists("Category") And CfgGetLong("CatCount", 0) > 0 Then
        Set ws = ThisWorkbook.Worksheets("Category")
        Dim k As Long, st As Long
        For k = 1 To CfgGetLong("CatCount", 0)
            If k > 2 Then Exit For
            st = CLng(CfgGet("CatStart" & k, "0"))
            If st > 0 Then
                c.Add "In '" & Replace(Split(CStr(ws.Cells(st - 2, 1).Value), "  (")(0), "'", "") & "', the most frequent value is '" & CStr(ws.Cells(st, 1).Value) & _
                      "' (" & Format$(ws.Cells(st, 3).Value, "0.0%") & " of records)."
            End If
        Next k
    End If

    If SheetExists("KPI") And Len(DashMeasure()) > 0 Then
        Set ws = ThisWorkbook.Worksheets("KPI")
        lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        For r = 5 To lastR
            If StrComp(CStr(ws.Cells(r, 1).Value), DashMeasure(), vbTextCompare) = 0 Then
                Dim mean As Double, med As Double
                mean = ws.Cells(r, 4).Value: med = ws.Cells(r, 9).Value
                s = "'" & DashMeasure() & "' averages " & FmtNum(mean) & " (median " & FmtNum(med) & ")"
                If med <> 0 Then
                    If mean > med * 1.2 Then
                        s = s & " - right-skewed: a few large values pull the mean above the median."
                    ElseIf mean < med * 0.8 Then
                        s = s & " - left-skewed: a few small values pull the mean below the median."
                    Else
                        s = s & " - fairly symmetric distribution."
                    End If
                End If
                c.Add s
                Exit For
            End If
        Next r
    End If

    If SheetExists("Correlation") Then
        Set ws = ThisWorkbook.Worksheets("Correlation")
        Dim n As Long, j As Long, v As Double, bj As Long, bk As Long
        n = ws.Cells(3, ws.Columns.Count).End(xlToLeft).Column - 1
        best = 0
        For j = 1 To n - 1
            For k = j + 1 To n
                If IsNumeric(ws.Cells(3 + j, 1 + k).Value) Then
                    v = ws.Cells(3 + j, 1 + k).Value
                    If Abs(v) > Abs(best) Then best = v: bj = j: bk = k
                End If
            Next k
        Next j
        If bj > 0 And Abs(best) >= 0.5 Then
            c.Add "Strongest relationship: '" & ws.Cells(3, 1 + bj).Value & "' vs '" & ws.Cells(3, 1 + bk).Value & "' (r = " & Format$(best, "0.00") & ", " & IIf(best > 0, "move together", "move in opposite directions") & ")."
        End If
    End If

    If SheetExists("Trend") And CfgGet("TrendRows") <> "" Then
        Set ws = ThisWorkbook.Worksheets("Trend")
        Dim nb As Long: nb = CLng(CfgGet("TrendRows"))
        If nb >= 2 Then
            Dim pk As Long, mx As Double, low As Double
            low = 1E+300
            For r = 5 To 4 + nb
                If ws.Cells(r, 2).Value > mx Then mx = ws.Cells(r, 2).Value: pk = r
                If ws.Cells(r, 2).Value < low Then low = ws.Cells(r, 2).Value
            Next r
            Dim lbl As String, gran As String
            gran = CfgGet("TrendGran")
            If pk > 0 And mx > low * 1.05 Then          ' no "peak" when every period is alike
                If Len(TrendLabelFormat(gran)) > 0 Then lbl = Format$(ws.Cells(pk, 1).Value, TrendLabelFormat(gran)) Else lbl = CStr(ws.Cells(pk, 1).Value)
                Select Case gran
                    Case "Hour": lbl = "at " & lbl
                    Case "Day": lbl = "on " & lbl
                    Case "Week": lbl = "in the week of " & lbl
                    Case Else: lbl = "in " & lbl
                End Select
                c.Add "Activity peaks " & lbl & " with " & Format$(mx, "#,##0") & " records (" & GranWord(gran) & " view" & IIf(Len(CfgGet("TrendScope")) > 0, " of " & CfgGet("TrendScope"), "") & ", " & nb & " periods)."
            End If
        End If
    End If

    If SheetExists("Anomalies") And CfgGetLong("CatCount", -1) >= -1 Then
        Set ws = ThisWorkbook.Worksheets("Anomalies")
        best = 0: bestName = ""
        For r = 5 To 20
            If IsNumeric(ws.Cells(r, 6).Value) And Len(CStr(ws.Cells(r, 1).Value)) > 0 Then
                If ws.Cells(r, 6).Value > best Then best = ws.Cells(r, 6).Value: bestName = CStr(ws.Cells(r, 1).Value)
            End If
        Next r
        If best > 0 Then c.Add "'" & bestName & "' has the most outliers: " & Format$(best, "0.0%") & " of values fall outside the IQR fences - review the Anomalies sheet."
    End If
    Set BuildInsights = c
End Function
