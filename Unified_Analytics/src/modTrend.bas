Attribute VB_Name = "modTrend"
Option Explicit
'==============================================================================
' modTrend - the Trend sheet. The analysis keeps its date figures on the hidden
' TrendBase sheet (one row per hour, or per day when there are no times), so the
' period can be changed without reading the data again.
'
' TrendBase layout: row 1 measure names, rows 3+ start of the hour or day,
' records, then (sum, count) per measure. The 24 hour-of-day rows sit to the
' right, starting two columns after the main block.
'==============================================================================
Public Const HOURLY_MAX_DAYS As Long = 3660    ' longer files: hours for all dates together only
Private Const MAX_PERIODS As Long = 150001

' Days shown in the trends. Dates far away from the rest (typing mistakes) are
' left out; otherwise every date is used.
Public Sub TrendWindow(ByVal p005 As Double, ByVal p995 As Double, ByVal dMin As Double, ByVal dMax As Double, _
                       ByRef firstDay As Double, ByRef lastDay As Double)
    firstDay = Int(p005): lastDay = Int(p995)
    If Int(dMax) - Int(dMin) <= (lastDay - firstDay) * 1.25 + 2 Then firstDay = Int(dMin): lastDay = Int(dMax)
    If lastDay < firstDay Then lastDay = firstDay
    If lastDay - firstDay > MAX_PERIODS - 1 Then firstDay = lastDay - MAX_PERIODS + 1
End Sub

' cnt(0..nSlots-1), sm / num(0..nSlots-1, 1..measures): one slot per hour (perDay = 24) or per day
Public Sub SaveTrendBase(ByVal dateName As String, ByVal firstDay As Double, ByVal lastDay As Double, ByVal perDay As Long, _
        ByRef cnt() As Double, ByRef sm() As Double, ByRef num() As Double, _
        ByRef hCnt() As Double, ByRef hSum() As Double, ByRef hNum() As Double, _
        ByVal tm As Long, ByRef names() As String, ByVal scl As Double, ByVal hasTimes As Boolean, ByVal outside As Double)
    Dim ws As Worksheet, cur As Object, nSlots As Long, i As Long, j As Long, n As Long, r As Long, d As Double
    Dim outv() As Variant, allFirst As Boolean, allJan As Boolean, hourly As Boolean, hc As Long, finest As String
    nSlots = (CLng(lastDay - firstDay) + 1) * perDay
    For i = 0 To nSlots - 1
        If cnt(i) > 0 Then n = n + 1
    Next i
    DeleteSheetIfExists "TrendBase"
    If n = 0 Then Exit Sub
    Set cur = ActiveSheet
    Set ws = GetSheet("TrendBase")
    cur.Activate
    ws.Visible = xlSheetHidden
    ReDim outv(1 To n, 1 To 2 + 2 * IIf(tm > 0, tm, 1))
    allFirst = True: allJan = True
    For i = 0 To nSlots - 1
        If cnt(i) > 0 Then
            r = r + 1
            d = firstDay + i \ perDay
            If Day(d) <> 1 Then allFirst = False
            If Day(d) <> 1 Or Month(d) <> 1 Then allJan = False
            If perDay = 24 Then
                If i Mod 24 <> 0 Then hourly = True
                d = d + (i Mod 24) / 24
            End If
            outv(r, 1) = d
            outv(r, 2) = cnt(i) * scl
            For j = 1 To tm
                outv(r, 1 + 2 * j) = sm(i, j): outv(r, 2 + 2 * j) = num(i, j)
            Next j
        End If
    Next i
    For j = 1 To tm
        ws.Cells(1, 1 + 2 * j).NumberFormat = "@"
        ws.Cells(1, 1 + 2 * j).Value = names(j)
    Next j
    ws.Cells(3, 1).Resize(n, 2 + 2 * IIf(tm > 0, tm, 1)).Value = outv
    hc = 2 * tm + 5
    If hasTimes Then
        For i = 0 To 23
            ws.Cells(3 + i, hc).Value = i
            ws.Cells(3 + i, hc + 1).Value = hCnt(i) * scl
            For j = 1 To tm
                ws.Cells(3 + i, hc + 2 * j).Value = hSum(i, j): ws.Cells(3 + i, hc + 1 + 2 * j).Value = hNum(i, j)
            Next j
        Next i
    End If
    If hourly Then
        finest = "Hour"
    ElseIf allJan Then
        finest = "Year"
    ElseIf allFirst Then
        finest = "Month"
    Else
        finest = "Day"
    End If
    CfgSet "TrendDateCol", dateName
    CfgSet "TrendFinest", finest
    CfgSet "TrendTimes", IIf(hasTimes, "Y", "N")
    CfgSet "TrendMeasures", CStr(tm)
    CfgSet "TrendNote", IIf(outside > 0, "Dates from " & Format$(firstDay, "dd mmm yyyy") & " to " & Format$(lastDay, "dd mmm yyyy") & " are shown. " & _
        Format$(outside, "#,##0") & " rows with dates far outside that range were left out (possibly typing mistakes).", _
        "All dated rows from " & Format$(firstDay, "dd mmm yyyy") & " to " & Format$(lastDay, "dd mmm yyyy") & " are included.")
End Sub

' the periods that make sense for the loaded dates
Public Function TrendChoices() As Variant
    Dim s As String, f As String
    f = CfgGet("TrendFinest", "Day")
    s = "Auto"
    If CfgGet("TrendTimes") = "Y" Then s = s & ",Hourly"
    If f = "Hour" Or f = "Day" Then s = s & ",Daily,Weekly"
    If f <> "Year" Then s = s & ",Monthly,Quarterly"
    s = s & ",Yearly"
    TrendChoices = Split(s, ",")
End Function

Public Function TrendChoice() As String
    Dim c As Variant, want As String
    want = CfgGet("TrendPeriod", "Auto")
    TrendChoice = "Auto"
    For Each c In TrendChoices()
        If StrComp(c, want, vbTextCompare) = 0 Then TrendChoice = c
    Next c
End Function

'------------------------------------------------------- month and day filters ---
' Hourly and daily views can be narrowed to one month, hourly also to one day.
' A month is numbered year * 12 + month - 1, a day is its date serial.

' the dates held on TrendBase, in order
Private Function BaseDates() As Variant
    Dim b As Worksheet, lastR As Long
    If Not SheetExists("TrendBase") Then Exit Function
    Set b = ThisWorkbook.Worksheets("TrendBase")
    lastR = b.Cells(b.Rows.Count, 1).End(xlUp).Row
    If lastR < 3 Then Exit Function
    BaseDates = b.Range(b.Cells(3, 1), b.Cells(lastR + 1, 1)).Value2     ' one spare row keeps it an array
End Function

Public Function TrendMonths() As Collection
    Dim c As New Collection, d As Variant, i As Long, m As Long, last As Long
    d = BaseDates()
    last = -1
    If Not IsEmpty(d) Then
        For i = 1 To UBound(d, 1) - 1
            m = Year(d(i, 1)) * 12 + Month(d(i, 1)) - 1
            If m <> last Then c.Add m: last = m
        Next i
    End If
    Set TrendMonths = c
End Function

Public Function TrendDays(ByVal monthNo As Long) As Collection
    Dim c As New Collection, d As Variant, i As Long, n As Long, last As Long
    d = BaseDates()
    If Not IsEmpty(d) Then
        For i = 1 To UBound(d, 1) - 1
            If Year(d(i, 1)) * 12 + Month(d(i, 1)) - 1 = monthNo Then
                n = Int(d(i, 1))
                If n <> last Then c.Add n: last = n
            End If
        Next i
    End If
    Set TrendDays = c
End Function

' the chosen month, 0 = all of them
Public Function PickedMonth() As Long
    Dim v As Long, m As Variant
    v = CLng(Val(CfgGet("TrendMonth")))
    If v = 0 Then Exit Function
    For Each m In TrendMonths()
        If m = v Then PickedMonth = v
    Next m
End Function

' the chosen day, 0 = all of them (needs data with times)
Public Function PickedDay() As Long
    Dim v As Long, m As Long, d As Variant
    v = CLng(Val(CfgGet("TrendDay")))
    If v = 0 Or CfgGet("TrendFinest") <> "Hour" Then Exit Function
    m = DayMonth()
    If m = 0 Then Exit Function
    For Each d In TrendDays(m)
        If d = v Then PickedDay = v
    Next d
End Function

' daily figures covering more than a year are shown one month at a time
Public Function DailyByMonth() As Boolean
    Dim d As Variant
    d = BaseDates()
    If Not IsEmpty(d) Then DailyByMonth = (Int(d(UBound(d, 1) - 1, 1)) - Int(d(1, 1)) + 1 > 366)
End Function

' the month that the view "gran" is narrowed to, 0 = all dates. A long daily
' view opens on the latest month.
Public Function ShownMonth(ByVal gran As String) As Long
    Dim c As Collection
    If gran <> "Hour" And gran <> "Day" Then Exit Function
    ShownMonth = PickedMonth()
    If ShownMonth = 0 And gran = "Day" Then
        If DailyByMonth() Then
            Set c = TrendMonths()
            ShownMonth = c(c.Count)
        End If
    End If
End Function

' the month whose days can be listed: the chosen one, or the only one there is
Private Function DayMonth() As Long
    Dim c As Collection
    DayMonth = PickedMonth()
    If DayMonth = 0 Then
        Set c = TrendMonths()
        If c.Count = 1 Then DayMonth = c(1)
    End If
End Function

Private Function MonthName3(ByVal monthNo As Long) As String
    MonthName3 = Format$(DateSerial(monthNo \ 12, (monthNo Mod 12) + 1, 1), "mmm yyyy")
End Function

' heading of the "records over time" chart for the view that is showing
Public Function TrendTitle() As String
    Dim g As String, scope As String
    g = CfgGet("TrendGran"): scope = CfgGet("TrendScope")
    If g = "Hour" Then
        If Len(scope) = 0 Then
            TrendTitle = "Records by hour (all dates added up)"
        ElseIf PickedDay() > 0 Then
            TrendTitle = "Records by hour (" & scope & ")"
        Else
            TrendTitle = "Records by hour (" & scope & " added up)"
        End If
    Else
        TrendTitle = "Records over time (" & GranWord(g) & IIf(Len(scope) > 0, ", " & scope, "") & ")"
    End If
End Function

Private Function GranFor(ByVal choice As String, ByVal span As Double) As String
    Dim f As String
    Select Case choice
        Case "Hourly": GranFor = "Hour"
        Case "Daily": GranFor = "Day"
        Case "Weekly": GranFor = "Week"
        Case "Monthly": GranFor = "Month"
        Case "Quarterly": GranFor = "Quarter"
        Case "Yearly": GranFor = "Year"
        Case Else
            f = CfgGet("TrendFinest", "Day")
            If f = "Year" Or span > 7300 Then
                GranFor = "Year"
            ElseIf f = "Month" Or span > 120 Then
                GranFor = "Month"
            ElseIf f = "Hour" And span < 1 Then
                GranFor = "Hour"
            Else
                GranFor = "Day"
            End If
    End Select
End Function

Private Function PeriodIndex(ByVal d As Double, ByVal gran As String) As Long
    Select Case gran
        Case "Day": PeriodIndex = CLng(Int(d))
        Case "Week": PeriodIndex = (CLng(Int(d)) - 2) \ 7          ' serial 2 is a Monday
        Case "Month": PeriodIndex = Year(d) * 12 + Month(d) - 1
        Case "Quarter": PeriodIndex = Year(d) * 4 + (Month(d) - 1) \ 3
        Case Else: PeriodIndex = Year(d)
    End Select
End Function

Private Function PeriodValue(ByVal i As Long, ByVal gran As String) As Variant
    Select Case gran
        Case "Day": PeriodValue = CDbl(i)
        Case "Week": PeriodValue = CDbl(i * 7 + 2)
        Case "Month": PeriodValue = CDbl(DateSerial(i \ 12, (i Mod 12) + 1, 1))
        Case "Quarter": PeriodValue = "Q" & (i Mod 4) + 1 & " " & i \ 4
        Case Else: PeriodValue = CDbl(DateSerial(i, 1, 1))
    End Select
End Function

' how a period is written on chart axes ("" = the cell already holds text)
Public Function TrendLabelFormat(ByVal gran As String) As String
    Select Case gran
        Case "Day", "Week": TrendLabelFormat = "dd mmm yy"
        Case "Month": TrendLabelFormat = "mmm yy"
        Case "Year": TrendLabelFormat = "yyyy"
        Case Else: TrendLabelFormat = ""
    End Select
End Function

' (Re)writes the Trend sheet for the chosen period
Public Sub BuildTrend()
    Dim b As Worksheet, ws As Worksheet, data As Variant, n As Long, tm As Long, lastR As Long
    Dim gran As String, choice As String, i As Long, j As Long, k As Long, p As Long, c As Long
    Dim first As Long, nb As Long, tCnt() As Double, tSum() As Double, tNum() As Double
    Dim show() As Long, nShow As Long, nm As String, wc As Long, hc As Long
    If Not SheetExists("TrendBase") Then Exit Sub
    FastOn
    On Error GoTo fail
    Set b = ThisWorkbook.Worksheets("TrendBase")
    tm = CfgGetLong("TrendMeasures", 0)
    lastR = b.Cells(b.Rows.Count, 1).End(xlUp).Row
    n = lastR - 2
    data = b.Range(b.Cells(3, 1), b.Cells(lastR, 2 + 2 * IIf(tm > 0, tm, 1))).Value2
    choice = TrendChoice()
    gran = GranFor(choice, data(n, 1) - data(1, 1))

    ' narrowed to a month or a day (hourly and daily views only)
    Dim mon As Long, oneDay As Long, scope As String, lo As Long, hi As Long, keep() As Boolean
    mon = ShownMonth(gran)
    If gran = "Hour" Then oneDay = PickedDay()
    If oneDay > 0 Then
        scope = Format$(oneDay, "dd mmm yyyy")
    ElseIf mon > 0 Then
        scope = MonthName3(mon)
    End If
    ReDim keep(1 To n)
    For i = 1 To n
        keep(i) = True
        If mon > 0 Then keep(i) = (Year(data(i, 1)) * 12 + Month(data(i, 1)) - 1 = mon)
        If oneDay > 0 Then keep(i) = (Int(data(i, 1)) = oneDay)
        If keep(i) Then
            If lo = 0 Then lo = i
            hi = i
        End If
    Next i
    If lo = 0 Then lo = 1: hi = n

    ' means shown: the first four measures and the one picked on the dashboard
    ReDim show(1 To 5)
    For j = 1 To tm
        If j <= 4 Then
            nShow = nShow + 1: show(nShow) = j
        ElseIf StrComp(CStr(b.Cells(1, 1 + 2 * j).Value), DashMeasure(), vbTextCompare) = 0 Then
            nShow = nShow + 1: show(nShow) = j
        End If
    Next j

    If gran = "Hour" Then
        nb = 24
    Else
        first = PeriodIndex(data(lo, 1), gran)
        nb = PeriodIndex(data(hi, 1), gran) - first + 1
    End If
    ReDim tCnt(0 To nb - 1): ReDim tSum(0 To nb - 1, 1 To 5): ReDim tNum(0 To nb - 1, 1 To 5)
    If gran = "Hour" And Len(scope) = 0 Then
        hc = 2 * tm + 5
        For p = 0 To 23
            tCnt(p) = b.Cells(3 + p, hc + 1).Value2
            For k = 1 To nShow
                tSum(p, k) = b.Cells(3 + p, hc + 2 * show(k)).Value2: tNum(p, k) = b.Cells(3 + p, hc + 1 + 2 * show(k)).Value2
            Next k
        Next p
    Else
        For i = 1 To n
            If keep(i) Then
                If gran = "Hour" Then
                    p = CLng(Int((data(i, 1) - Int(data(i, 1))) * 24 + 0.0001))
                Else
                    p = PeriodIndex(data(i, 1), gran) - first
                End If
                tCnt(p) = tCnt(p) + data(i, 2)
                For k = 1 To nShow
                    j = show(k)
                    tSum(p, k) = tSum(p, k) + data(i, 1 + 2 * j): tNum(p, k) = tNum(p, k) + data(i, 2 + 2 * j)
                Next k
            End If
        Next i
    End If

    Set ws = FreshSheet("Trend")
    CfgSet "TrendGran", gran: CfgSet "TrendScope", scope
    ws.Range("A1").Value = "Trend Analysis by " & CfgGet("TrendDateCol") & " - " & Mid$(TrendTitle(), 9)
    StyleTitle ws.Range("A1"), 18
    ws.Range("A2").Value = CfgGet("TrendNote")
    ws.Range("A2").Font.Italic = True
    ws.Range("A3").Value = "View by:"
    ws.Range("A3").Font.Bold = True: ws.Range("A3").HorizontalAlignment = xlRight
    ws.Rows(3).RowHeight = 22
    ws.Cells(4, 1).Value = "Period": ws.Cells(4, 2).Value = "Records"
    c = 2
    For k = 1 To nShow
        c = c + 1: ws.Cells(4, c).Value = "Mean " & CStr(b.Cells(1, 1 + 2 * show(k)).Value)
    Next k
    c = c + 1: ws.Cells(4, c).Value = "Records change %"
    StyleHeader ws.Range(ws.Cells(4, 1), ws.Cells(4, c))

    Dim outv() As Variant
    ReDim outv(1 To nb, 1 To c)
    For p = 0 To nb - 1
        If gran = "Hour" Then outv(p + 1, 1) = Format$(p, "00") & ":00" Else outv(p + 1, 1) = PeriodValue(first + p, gran)
        outv(p + 1, 2) = tCnt(p)
        For k = 1 To nShow
            If tNum(p, k) > 0 Then outv(p + 1, 2 + k) = tSum(p, k) / tNum(p, k)
        Next k
        If p > 0 And gran <> "Hour" Then
            If tCnt(p - 1) > 0 Then outv(p + 1, c) = (tCnt(p) - tCnt(p - 1)) / tCnt(p - 1)
        End If
    Next p
    With ws.Range(ws.Cells(5, 1), ws.Cells(4 + nb, 1))
        Select Case gran
            Case "Day", "Week": .NumberFormat = "yyyy-mm-dd"
            Case "Month": .NumberFormat = "mmm yyyy"
            Case "Year": .NumberFormat = "yyyy"
            Case Else: .NumberFormat = "@"
        End Select
    End With
    ws.Cells(5, 1).Resize(nb, c).Value = outv
    ws.Range(ws.Cells(5, 2), ws.Cells(4 + nb, 2)).NumberFormat = "#,##0"
    If nShow > 0 Then ws.Range(ws.Cells(5, 3), ws.Cells(4 + nb, c - 1)).NumberFormat = "#,##0.00"
    ws.Range(ws.Cells(5, c), ws.Cells(4 + nb, c)).NumberFormat = "0.0%"
    If gran = "Week" Then ws.Cells(4, 1).Value = "Week starting"
    ws.Columns("A").ColumnWidth = 18: ws.Columns(2).ColumnWidth = 14
    ws.Range(ws.Cells(1, 3), ws.Cells(1, c)).ColumnWidth = 18
    ws.Rows(4).RowHeight = 30
    CfgSet "TrendRows", CStr(nb): CfgSet "TrendCols", CStr(c)

    wc = c + 2
    If CfgGet("TrendFinest") = "Hour" Or CfgGet("TrendFinest") = "Day" Then
        WeekdayBlock ws, b, data, n, show, nShow, wc
        CfgSet "WeekdayCol", CStr(wc)
    Else
        CfgSet "WeekdayCol", ""
    End If
    If CfgGet("TrendTimes") = "Y" Then
        HourBlock ws, b, show, nShow, wc, 2 * tm + 5
        CfgSet "HasHour", "Y"
    Else
        CfgSet "HasHour", "N"
    End If
    ws.Range(ws.Cells(1, wc), ws.Cells(1, wc + 6)).ColumnWidth = 16
    ws.Range("C1:F1").ColumnWidth = 18
    AddPeriodPicker ws, ws.Range("B3").Left + 4, ws.Range("B3").Top + 2, 90, "dd_period"
    If MonthFilterApplies() Then
        ws.Range("C3").Value = "Month:": ws.Range("C3").Font.Bold = True: ws.Range("C3").HorizontalAlignment = xlRight
        AddMonthPicker ws, ws.Range("D3").Left + 4, ws.Range("D3").Top + 2, 110
    End If
    If DayFilterApplies() Then
        ws.Range("E3").Value = "Day:": ws.Range("E3").Font.Bold = True: ws.Range("E3").HorizontalAlignment = xlRight
        AddDayPicker ws, ws.Range("F3").Left + 4, ws.Range("F3").Top + 2, 110
    End If
    FastOff
    Exit Sub
fail:
    Dim msg As String: msg = Err.Description
    On Error GoTo -1
    On Error Resume Next
    FastOff
    Notify "The trend table could not be built: " & msg, vbCritical
End Sub

Private Sub WeekdayBlock(ByVal ws As Worksheet, ByVal b As Worksheet, ByRef data As Variant, ByVal n As Long, _
                         ByRef show() As Long, ByVal nShow As Long, ByVal wc As Long)
    Dim cnt(1 To 7) As Double, sm(1 To 7, 1 To 5) As Double, num(1 To 7, 1 To 5) As Double
    Dim i As Long, k As Long, w As Long, dn As Variant
    For i = 1 To n
        w = Weekday(data(i, 1), vbMonday)
        cnt(w) = cnt(w) + data(i, 2)
        For k = 1 To nShow
            sm(w, k) = sm(w, k) + data(i, 1 + 2 * show(k)): num(w, k) = num(w, k) + data(i, 2 + 2 * show(k))
        Next k
    Next i
    ws.Cells(4, wc).Value = "Weekday": ws.Cells(4, wc + 1).Value = "Records"
    For k = 1 To nShow: ws.Cells(4, wc + 1 + k).Value = "Mean " & CStr(b.Cells(1, 1 + 2 * show(k)).Value): Next k
    StyleHeader ws.Range(ws.Cells(4, wc), ws.Cells(4, wc + 1 + nShow))
    dn = Array("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
    For w = 1 To 7
        ws.Cells(4 + w, wc).Value = dn(w - 1): ws.Cells(4 + w, wc + 1).Value = cnt(w)
        For k = 1 To nShow
            If num(w, k) > 0 Then ws.Cells(4 + w, wc + 1 + k).Value = sm(w, k) / num(w, k)
        Next k
    Next w
    ws.Range(ws.Cells(5, wc + 1), ws.Cells(11, wc + 1)).NumberFormat = "#,##0"
    If nShow > 0 Then ws.Range(ws.Cells(5, wc + 2), ws.Cells(11, wc + 1 + nShow)).NumberFormat = "#,##0.00"
End Sub

Private Sub HourBlock(ByVal ws As Worksheet, ByVal b As Worksheet, ByRef show() As Long, ByVal nShow As Long, _
                      ByVal wc As Long, ByVal hc As Long)
    Dim h As Long, k As Long, num As Double
    ws.Cells(14, wc).Value = "Hour": ws.Cells(14, wc + 1).Value = "Records"
    For k = 1 To nShow: ws.Cells(14, wc + 1 + k).Value = "Mean " & CStr(b.Cells(1, 1 + 2 * show(k)).Value): Next k
    StyleHeader ws.Range(ws.Cells(14, wc), ws.Cells(14, wc + 1 + nShow))
    For h = 0 To 23
        ws.Cells(15 + h, wc).Value = Format$(h, "00") & ":00": ws.Cells(15 + h, wc + 1).Value = b.Cells(3 + h, hc + 1).Value2
        For k = 1 To nShow
            num = b.Cells(3 + h, hc + 1 + 2 * show(k)).Value2
            If num > 0 Then ws.Cells(15 + h, wc + 1 + k).Value = b.Cells(3 + h, hc + 2 * show(k)).Value2 / num
        Next k
    Next h
    ws.Range(ws.Cells(15, wc + 1), ws.Cells(38, wc + 1)).NumberFormat = "#,##0"
    If nShow > 0 Then ws.Range(ws.Cells(15, wc + 2), ws.Cells(38, wc + 1 + nShow)).NumberFormat = "#,##0.00"
End Sub

Public Function MonthFilterApplies() As Boolean
    Dim g As String
    g = CfgGet("TrendGran")
    If g = "Hour" Or g = "Day" Then
        If g = "Hour" And CfgGet("TrendFinest") <> "Hour" Then Exit Function
        MonthFilterApplies = (TrendMonths().Count > 1)
    End If
End Function

Public Function DayFilterApplies() As Boolean
    If CfgGet("TrendGran") = "Hour" And CfgGet("TrendFinest") = "Hour" Then DayFilterApplies = (DayMonth() > 0)
End Function

Public Sub AddMonthPicker(ByVal ws As Worksheet, ByVal L As Double, ByVal T As Double, ByVal W As Double)
    Dim dd As Object, m As Variant, i As Long
    Set dd = ws.DropDowns.Add(L, T, W, 18)
    dd.Name = "dd_month"
    Dim gran As String, sel As Long
    gran = CfgGet("TrendGran")
    sel = ShownMonth(gran)
    If Not (gran = "Day" And DailyByMonth()) Then dd.AddItem "All months": i = 1: dd.ListIndex = 1
    For Each m In TrendMonths()
        dd.AddItem MonthName3(m): i = i + 1
        If m = sel Then dd.ListIndex = i
    Next m
    dd.OnAction = "modMain.PickPeriod"
    dd.PrintObject = False
End Sub

Public Sub AddDayPicker(ByVal ws As Worksheet, ByVal L As Double, ByVal T As Double, ByVal W As Double)
    Dim dd As Object, d As Variant, i As Long
    Set dd = ws.DropDowns.Add(L, T, W, 18)
    dd.Name = "dd_day"
    dd.AddItem "All days": i = 1: dd.ListIndex = 1
    For Each d In TrendDays(DayMonth())
        dd.AddItem Format$(d, "dd mmm"): i = i + 1
        If d = PickedDay() Then dd.ListIndex = i
    Next d
    dd.OnAction = "modMain.PickPeriod"
    dd.PrintObject = False
End Sub

' the value behind line i of the day list (the first line is "All days")
Public Function DayAt(ByVal i As Long) As Long
    If i > 1 Then DayAt = TrendDays(DayMonth())(i - 1)
End Function

' "View by" list, used on the Trend sheet and on the dashboard
Public Sub AddPeriodPicker(ByVal ws As Worksheet, ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal nm As String)
    Dim dd As Object, c As Variant, i As Long
    Set dd = ws.DropDowns.Add(L, T, W, 18)
    dd.Name = nm
    For Each c In TrendChoices()
        i = i + 1
        dd.AddItem c
        If c = TrendChoice() Then dd.ListIndex = i
    Next c
    dd.OnAction = "modMain.PickPeriod"
    dd.PrintObject = False
End Sub
