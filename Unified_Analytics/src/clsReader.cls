Attribute VB_Name = "clsReader"
Option Explicit
'==============================================================================
' clsReader - streams rows in chunks from a CSV/text file or from a worksheet.
' Chunks are returned as 1-based 2D Variant arrays (rows x ncols).
'==============================================================================
Private m_mode As String            ' "CSV" or "SHEET"
Private m_stm As Object             ' ADODB.Stream
Private m_delim As String
Private m_ncols As Long
Private m_rowsRead As Long
Private m_chars As Double
Private m_chunkRows As Long
Private m_ws As Worksheet
Private m_wb As Workbook
Private m_ownWb As Boolean
Private m_nextRow As Long
Private m_lastRow As Long
Private m_useValue As Boolean
Private m_stride As Long
Private m_lineNo As Double
Private m_sampledBefore As Double

Public Property Get RowsRead() As Long
    RowsRead = m_rowsRead
End Property

Public Property Get CharsRead() As Double
    CharsRead = m_chars
End Property

Public Property Get ChunkRows() As Long
    ChunkRows = m_chunkRows
End Property

Public Property Let UseValue(ByVal v As Boolean)
    m_useValue = v
End Property

Public Property Let Stride(ByVal v As Long)
    If v < 1 Then v = 1
    m_stride = v
End Property

Public Property Get Stride() As Long
    If m_stride < 1 Then Stride = 1 Else Stride = m_stride
End Property

' total data rows consumed from the source so far (sampled or not)
Public Property Get TotalRowsSeen() As Double
    TotalRowsSeen = m_lineNo
End Property

' absolute data-row number (1-based) of the r-th row of the last chunk
Public Property Get AbsRowOfChunkRow() As Double
    AbsRowOfChunkRow = 0
End Property

Public Function AbsRowOf(ByVal r As Long) As Double
    AbsRowOf = (m_sampledBefore + r) * Stride
End Function

Public Property Get Mode() As String
    Mode = m_mode
End Property

'---------------------------------------------------------------- CSV mode ----
Public Function OpenCsv(ByVal path As String, ByVal delim As String, ByVal ncols As Long, _
                        ByVal skipHeader As Boolean, Optional ByVal charset As String = "utf-8", _
                        Optional ByVal lineSep As Long = 10) As Boolean
    Set m_stm = CreateObject("ADODB.Stream")
    With m_stm
        .Type = 2
        .charset = charset
        .LineSeparator = lineSep
        .Open
        .LoadFromFile path
    End With
    m_mode = "CSV"
    m_lineNo = 0: m_sampledBefore = 0
    m_delim = delim
    m_ncols = ncols
    m_rowsRead = 0
    m_chars = 0
    If skipHeader Then
        Dim h As String
        ReadLineRaw h
    End If
    OpenCsv = True
End Function

Public Function ReadHeaderLine() As String
    Dim h As String
    ReadLineRaw h
    ReadHeaderLine = h
End Function

Private Function ReadLineRaw(ByRef line As String) As Boolean
    Dim nxt As String
    If m_stm.EOS Then Exit Function
    line = m_stm.ReadText(-2)
    If Len(line) > 0 Then
        If Right$(line, 1) = vbCr Then line = Left$(line, Len(line) - 1)
    End If
    If InStr(line, """") > 0 Then
        Do While ((Len(line) - Len(Replace(line, """", ""))) And 1) = 1
            If m_stm.EOS Then Exit Do
            ' a lone quote inside a value (5" pipe) is not an open quoted field
            If Not OpenQuotedField(line) Then Exit Do
            nxt = m_stm.ReadText(-2)
            If Len(nxt) > 0 Then
                If Right$(nxt, 1) = vbCr Then nxt = Left$(nxt, Len(nxt) - 1)
            End If
            line = line & vbLf & nxt
        Loop
    End If
    m_chars = m_chars + Len(line) + 1
    ReadLineRaw = True
End Function

' True when the line ends inside a field that started with a quote
Private Function OpenQuotedField(ByVal line As String) As Boolean
    Dim i As Long, n As Long, ch As String, inQ As Boolean, atStart As Boolean, d As String
    d = m_delim: If Len(d) = 0 Then d = ","
    n = Len(line): atStart = True
    i = 1
    Do While i <= n
        ch = Mid$(line, i, 1)
        If inQ Then
            If ch = """" Then
                If Mid$(line, i + 1, 1) = """" Then i = i + 1 Else inQ = False
            End If
        Else
            If ch = """" And atStart Then inQ = True
            atStart = (ch = d Or ch = vbLf)
        End If
        i = i + 1
    Loop
    OpenQuotedField = inQ
End Function

Private Sub FillRow(ByRef arr() As Variant, ByVal n As Long, ByVal line As String)
    Dim v() As String, c As Long, ub As Long, lim As Long
    v = Split(line, m_delim)
    If InStr(line, """") > 0 Then v = FixQuotes(v)
    ub = UBound(v)
    lim = ub + 1
    If lim > m_ncols Then lim = m_ncols
    For c = 1 To lim
        arr(n, c) = v(c - 1)
    Next c
End Sub

' Re-joins fields that were split inside quotes and strips the quotes.
Private Function FixQuotes(ByRef v() As String) As String()
    Dim out() As String, i As Long, k As Long, f As String, q As Long, ub As Long
    ub = UBound(v)
    ReDim out(0 To ub)
    k = -1
    i = 0
    Do While i <= ub
        f = v(i)
        If Left$(f, 1) = """" Then
            q = Len(f) - Len(Replace(f, """", ""))
            Do While ((q And 1) = 1 Or (Len(f) = 1)) And i < ub
                i = i + 1
                f = f & m_delim & v(i)
                q = Len(f) - Len(Replace(f, """", ""))
            Loop
            If Len(f) >= 2 And Right$(f, 1) = """" Then
                f = Mid$(f, 2, Len(f) - 2)
                f = Replace(f, """""", """")
            End If
        End If
        k = k + 1
        out(k) = f
        i = i + 1
    Loop
    ReDim Preserve out(0 To k)
    FixQuotes = out
End Function

'-------------------------------------------------------------- SHEET mode ----
Public Function OpenSheet(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long, _
                          ByVal ncols As Long, Optional ByVal wb As Workbook = Nothing, _
                          Optional ByVal ownWb As Boolean = False) As Boolean
    m_mode = "SHEET"
    m_lineNo = 0: m_sampledBefore = 0
    Set m_ws = ws
    Set m_wb = wb
    m_ownWb = ownWb
    m_nextRow = firstRow
    m_lastRow = lastRow
    m_ncols = ncols
    m_rowsRead = 0
    OpenSheet = True
End Function

'------------------------------------------------------------------ common ----
' Returns Empty at end of data. Otherwise a 1-based (rows x ncols) array;
' ChunkRows gives the number of rows in it.
Public Function ReadChunk(ByVal maxRows As Long) As Variant
    Dim arr() As Variant, n As Long, line As String
    m_chunkRows = 0
    If m_mode = "CSV" Then
        ReDim arr(1 To maxRows, 1 To m_ncols)
        Dim stp As Long: stp = Stride
        Do While n < maxRows
            If Not ReadLineRaw(line) Then Exit Do
            If Len(line) > 0 Then
                m_lineNo = m_lineNo + 1
                If stp = 1 Then
                    n = n + 1
                    FillRow arr, n, line
                ElseIf (m_lineNo - stp * Int(m_lineNo / stp)) = 0 Then
                    n = n + 1
                    FillRow arr, n, line
                End If
            End If
        Loop
        If n = 0 Then ReadChunk = Empty: Exit Function
        If n < maxRows Then
            Dim a2() As Variant, r As Long, c As Long
            ReDim a2(1 To n, 1 To m_ncols)
            For r = 1 To n
                For c = 1 To m_ncols
                    a2(r, c) = arr(r, c)
                Next c
            Next r
            ReadChunk = a2
        Else
            ReadChunk = arr
        End If
        m_chunkRows = n
        m_sampledBefore = m_rowsRead
        m_rowsRead = m_rowsRead + n
    Else
        If m_nextRow > m_lastRow Then ReadChunk = Empty: Exit Function
        Dim lastR As Long, rng As Range, v As Variant
        lastR = m_nextRow + maxRows - 1
        If lastR > m_lastRow Then lastR = m_lastRow
        Set rng = m_ws.Range(m_ws.Cells(m_nextRow, 1), m_ws.Cells(lastR, m_ncols))
        If m_useValue Then v = rng.Value Else v = rng.Value2
        If Not IsArray(v) Then
            ReDim arr(1 To 1, 1 To 1)
            arr(1, 1) = v
            v = arr
        End If
        Dim cnt As Long, startAbs As Double
        cnt = lastR - m_nextRow + 1
        startAbs = m_lineNo
        m_lineNo = m_lineNo + cnt
        m_nextRow = lastR + 1
        If Stride > 1 Then
            Dim keepN As Long, i As Long, cc As Long, j As Long, v2() As Variant
            keepN = 0
            For i = 1 To cnt
                If ((startAbs + i) Mod Stride) = 0 Then keepN = keepN + 1
            Next i
            If keepN = 0 Then
                m_chunkRows = 0
                m_sampledBefore = m_rowsRead
                ReadChunk = ReadChunkSkip(maxRows)
                Exit Function
            End If
            ReDim v2(1 To keepN, 1 To m_ncols)
            j = 0
            For i = 1 To cnt
                If ((startAbs + i) Mod Stride) = 0 Then
                    j = j + 1
                    For cc = 1 To m_ncols: v2(j, cc) = v(i, cc): Next cc
                End If
            Next i
            v = v2
            cnt = keepN
        End If
        m_chunkRows = cnt
        m_sampledBefore = m_rowsRead
        m_rowsRead = m_rowsRead + cnt
        ReadChunk = v
    End If
End Function

Private Function ReadChunkSkip(ByVal maxRows As Long) As Variant
    ReadChunkSkip = ReadChunk(maxRows)
End Function

Public Sub CloseIt()
    On Error Resume Next
    If m_mode = "CSV" Then
        m_stm.Close
        Set m_stm = Nothing
    ElseIf m_ownWb Then
        m_wb.Close False
    End If
    Set m_ws = Nothing
    Set m_wb = Nothing
End Sub
