Attribute VB_Name = "modUtil"
Option Explicit
'==============================================================================
' modUtil - numeric helpers: sorting, percentiles, reservoir sampling
'==============================================================================

Public Sub QuickSortD(ByRef a() As Double, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, p As Double, t As Double
    Do While lo < hi
        i = lo: j = hi
        p = a((lo + hi) \ 2)
        Do While i <= j
            Do While a(i) < p: i = i + 1: Loop
            Do While a(j) > p: j = j - 1: Loop
            If i <= j Then
                t = a(i): a(i) = a(j): a(j) = t
                i = i + 1: j = j - 1
            End If
        Loop
        ' recurse into the smaller part, loop on the larger
        If (j - lo) < (hi - i) Then
            If lo < j Then QuickSortD a, lo, j
            lo = i
        Else
            If i < hi Then QuickSortD a, i, hi
            hi = j
        End If
    Loop
End Sub

' p in 0..1; a(1..n) must be sorted ascending
Public Function PercentileSorted(ByRef a() As Double, ByVal n As Long, ByVal p As Double) As Double
    Dim pos As Double, lo As Long, fr As Double
    If n <= 0 Then Exit Function
    If n = 1 Then PercentileSorted = a(1): Exit Function
    pos = p * (n - 1) + 1
    lo = Int(pos)
    If lo >= n Then PercentileSorted = a(n): Exit Function
    fr = pos - lo
    PercentileSorted = a(lo) + fr * (a(lo + 1) - a(lo))
End Function

Public Function SafeDiv(ByVal a As Double, ByVal b As Double) As Double
    If b = 0 Then SafeDiv = 0 Else SafeDiv = a / b
End Function

' Adds x to a reservoir of capacity cap. seen = number of values offered so far (after increment).
Public Sub ReservoirAdd(ByRef res() As Double, ByRef filled As Long, ByVal cap As Long, ByVal seen As Double, ByVal x As Double)
    If filled < cap Then
        filled = filled + 1
        res(filled) = x
    Else
        Dim j As Long
        j = Int(Rnd() * seen) + 1
        If j <= cap Then res(j) = x
    End If
End Sub

Public Function TopKeyByCount(ByVal d As Object, ByRef cnt As Long) As String
    Dim k As Variant, best As Long
    best = -1
    For Each k In d.Keys
        If d(k) > best Then best = d(k): TopKeyByCount = CStr(k)
    Next k
    cnt = best
End Function

' Returns keys of d sorted by descending count (top n). Result is 0-based variant array of keys.
Public Function TopKeys(ByVal d As Object, ByVal n As Long) As Variant
    Dim keys As Variant, cnts() As Long, i As Long, j As Long, m As Long
    Dim kk() As Variant, tk As Variant, tc As Long
    m = d.Count
    If m = 0 Then TopKeys = Array(): Exit Function
    keys = d.Keys
    ReDim kk(0 To m - 1): ReDim cnts(0 To m - 1)
    For i = 0 To m - 1: kk(i) = keys(i): cnts(i) = d(keys(i)): Next i
    ' partial selection sort for top n (n is small)
    If n > m Then n = m
    For i = 0 To n - 1
        For j = i + 1 To m - 1
            If cnts(j) > cnts(i) Then
                tc = cnts(i): cnts(i) = cnts(j): cnts(j) = tc
                tk = kk(i): kk(i) = kk(j): kk(j) = tk
            End If
        Next j
    Next i
    ReDim Preserve kk(0 To n - 1)
    TopKeys = kk
End Function
