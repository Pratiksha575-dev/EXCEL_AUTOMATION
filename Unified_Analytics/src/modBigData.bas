Attribute VB_Name = "modBigData"
Option Explicit
'==============================================================================
' modBigData - fast route for large CSV files: Power Query loads the file once
' into the workbook Data Model, then every statistic is a DAX query. All rows
' are used (no sampling for counts, sums, categories or trends).
' Model columns are Column1..ColumnN (same order as the Schema), plus ua_hour
' (from the primary date column) and ua_s = 1 on an evenly spaced sample.
' Timestamps are reduced to dates so the model stays small and loads quickly.
'==============================================================================
Public Const BT As String = "'ua_big'"
Private Const QNAME As String = "ua_big"
Private Const CNAME As String = "Query - ua_big"

Public Function UseBigEngine() As Boolean
    Dim m As String
    m = UCase$(Trim$(CfgGet("ScanMode", "AUTO")))
    If m <> "AUTO" And m <> "FULL" Then Exit Function          ' user asked for sampling
    If CfgGet("SourceKind") <> "CSV" Then Exit Function
    If ActiveSourceName() <> "FILE" Then Exit Function
    UseBigEngine = (Val(CfgGet("EstRows", "0")) > Val(CfgGet("BigRows", "300000")))
End Function

' Column reference inside DAX
Public Function BC(ByVal c As Long) As String
    BC = BT & "[Column" & c & "]"
End Function

' Locale independent number literal
Public Function DNum(ByVal x As Double) As String
    DNum = Trim$(Str$(x))
End Function

Public Function Nz0(ByRef v As Variant) As Double
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    Nz0 = CDbl(v)
End Function

' Primary date column (same choice as the analysis)
Public Function BigDateCol() As Long
    Dim c As Long, pd As String
    pd = CfgGet("PrimaryDate")
    If Len(pd) > 0 Then
        c = ColIndexByName(pd)
        If c > 0 Then If IsDateType(gTypes(c)) Then BigDateCol = c: Exit Function
    End If
    For c = 1 To gNCols
        If gUse(c) And gRoles(c) = "Date" And IsDateType(gTypes(c)) Then BigDateCol = c: Exit Function
    Next c
End Function

Private Function Signature() As String
    Dim c As Long, s As String, p As String
    p = CfgGet("SourcePath")
    s = "v4|" & CfgGet("Delimiter", ",") & "|" & p & "|" & Format$(FileDateTime(p), "yyyymmddhhnnss") & "|" & DateOrderInUse() & "|" & CfgGet("Encoding", "utf-8") & "|" & BigDateCol()
    For c = 1 To gNCols: s = s & "|" & Left$(gTypes(c), 2): Next c
    Signature = s
End Function

Public Function ModelReady() As Boolean
    Dim n As String
    On Error Resume Next
    n = ThisWorkbook.Connections(CNAME).Name
    ModelReady = (Len(n) > 0)
End Function

Public Sub BigDrop()
    On Error Resume Next
    ThisWorkbook.Connections(CNAME).Delete
    ThisWorkbook.Queries(QNAME).Delete
    CfgSet "BigSig", ""
End Sub

' True when the file contains a double quote anywhere (needs quote-aware parsing)
Private Function HasQuotes(ByVal path As String) As Boolean
    Const BLOCK As Long = 4194304
    Dim f As Integer, buf() As Byte, raw As String, size As Double, done As Double, n As Long
    On Error GoTo assume
    f = FreeFile
    Open path For Binary Access Read As #f
    size = LOF(f)
    Do While done < size
        n = BLOCK: If size - done < n Then n = size - done
        ReDim buf(0 To n - 1)
        Get #f, , buf
        raw = buf
        If InStrB(1, raw, ChrB$(34)) > 0 Then HasQuotes = True: Exit Do
        done = done + n
    Loop
    Close #f
    Exit Function
assume:
    HasQuotes = True
    On Error Resume Next
    Close #f
End Function

' Loads the CSV into the Data Model (skipped when the same file is already there)
Public Function BigLoad() As Boolean
    Dim m As String, types As String, errs As String, c As Long, ty As String, dc As Long
    Dim path As String, delim As String, t0 As Double, sig As String, cul As String
    On Error GoTo fail
    LoadSchemaState
    sig = Signature()
    If ModelReady() And CfgGet("BigSig") = sig Then BigLoad = True: Exit Function
    BigDrop
    t0 = Timer
    path = Replace(CfgGet("SourcePath"), """", """""")
    delim = CfgGet("Delimiter", ",")
    If delim = vbTab Then delim = "#(tab)"
    cul = IIf(DateOrderInUse() = "DMY", "en-GB", "en-US")
    Dim cp As Long
    Select Case LCase$(CfgGet("Encoding", "utf-8"))
        Case "windows-1252": cp = 1252
        Case "unicode": cp = 1200
        Case "unicodefffe": cp = 1201
        Case Else: cp = 65001
    End Select
    For c = 1 To gNCols
        Select Case gTypes(c)
            Case "Integer", "Decimal": ty = "type number"
            Case "Date": ty = "type date"
            Case "DateTime": ty = "type datetime"
            Case Else: ty = "type text"
        End Select
        types = types & IIf(c > 1, ", ", "") & "{""Column" & c & """, " & ty & "}"
        errs = errs & IIf(c > 1, ", ", "") & "{""Column" & c & """, null}"
    Next c
    m = "let S = Csv.Document(File.Contents(""" & path & """), [Delimiter=""" & delim & """, Columns=" & gNCols & _
        ", Encoding=" & cp & ", QuoteStyle=QuoteStyle." & IIf(HasQuotes(CfgGet("SourcePath")), "Csv", "None") & "]), D = Table.Skip(S, 1), " & _
        "T = Table.TransformColumnTypes(D, {" & types & "}, """ & cul & """), " & _
        "E = Table.ReplaceErrorValues(T, {" & errs & "})"
    ' hour of the primary timestamp, then every timestamp becomes a plain date
    dc = BigDateCol()
    Dim hasHr As Boolean, dts As String
    If dc > 0 Then hasHr = (gTypes(dc) = "DateTime")
    If hasHr Then
        m = m & ", H = Table.AddColumn(E, ""ua_hour"", each if [Column" & dc & "] = null then null else Time.Hour([Column" & dc & "]), Int64.Type)"
    Else
        m = m & ", H = E"
    End If
    For c = 1 To gNCols
        If gTypes(c) = "DateTime" Then dts = dts & IIf(Len(dts) > 0, ", ", "") & "{""Column" & c & """, DateTime.Date, type date}"
    Next c
    If Len(dts) > 0 Then
        m = m & ", Dt = Table.TransformColumns(H, {" & dts & "})"
    Else
        m = m & ", Dt = H"
    End If
    Dim stride As Long
    stride = CLng(Val(CfgGet("EstRows", "0")) / 20000)
    If stride < 1 Then stride = 1
    m = m & ", I = Table.AddIndexColumn(Dt, ""ua_i"", 0, 1, Int64.Type)" & _
        ", F = Table.AddColumn(I, ""ua_s"", each if Number.Mod([ua_i], " & stride & ") = 0 then 1 else 0, Int64.Type)" & _
        ", R = Table.RemoveColumns(F, {""ua_i""}) in R"

    Status "Power Query is loading " & CfgGet("DatasetName") & ". The bar cannot move during this part."
    ThisWorkbook.Queries.Add QNAME, m
    ThisWorkbook.Connections.Add2 CNAME, "", "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=" & QNAME & ";Extended Properties=""""", _
        """" & QNAME & """", 6, True, False
    CfgSet "BigSig", sig
    Trace "model loaded in " & Format$(Timer - t0, "0.0") & "s"
    LogMsg "Power Query load into Data Model: " & Format$(Timer - t0, "0.0") & "s"
    BigLoad = True
    Exit Function
fail:
    Trace "load failed: " & Err.Description
    LogMsg "Power Query load failed, using the streaming reader instead: " & Err.Description
    BigDrop
End Function

' Runs a DAX query. Returns a 0-based array (field, row), or Empty when no rows.
Public Function Dax(ByVal q As String) As Variant
    Dim cn As Object, rs As Object
    Dim t0 As Double: t0 = Timer
    ThisWorkbook.Model.Initialize
    Set cn = ThisWorkbook.Model.DataModelConnection.ModelConnection.ADOConnection
    cn.CommandTimeout = 600
    Set rs = CreateObject("ADODB.Recordset")
    On Error GoTo bad
    rs.Open q, cn
    If Not rs.EOF Then Dax = rs.GetRows()
    rs.Close
    If gTrace Then Trace "dax " & Format$(Timer - t0, "0.0") & "s  " & Left$(q, 90)
    Exit Function
bad:
    Dim msg As String, num As Long: msg = Err.Description: num = Err.Number
    On Error GoTo -1
    On Error Resume Next
    msg = msg & " " & cn.Errors(0).Description
    Trace "dax FAILED: " & msg & "  <<" & q & ">>"
    On Error GoTo 0
    Err.Raise num, "Dax", msg
End Function
