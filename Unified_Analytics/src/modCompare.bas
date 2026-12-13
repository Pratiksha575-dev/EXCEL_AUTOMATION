Attribute VB_Name = "modCompare"
Option Explicit
'==============================================================================
' modCompare - STEP 6: compare any two tables (sheets / workbooks / CSV files):
' values AND formulas, added / deleted rows, changed cells, column changes and a
' numeric reconciliation. Matches rows by key column(s) or by position.
' Source spec: "@SheetName" = a sheet of this workbook, otherwise a file path.
'==============================================================================
Private Const DETAIL_CAP As Long = 100000



' CSV / text files are read by the app's own reader: any delimiter, UTF-8 or ANSI,
' leading zeros kept and nothing treated as a formula
Private Sub LoadCsvTable(ByVal path As String, ByVal t As clsTable)
    Dim charset As String, lineSep As Long, delim As String, hl As String, hdr() As String
    Dim rd As clsReader, probe As clsReader, nc As Long, c As Long, r As Long, k As Long
    Dim chunks As Collection, sizes As Collection, a As Variant, n As Long, total As Long

    If Len(Dir$(path)) = 0 Then Err.Raise vbObjectError + 10, , "File not found: " & path
    If FileLen(path) = 0 Then Err.Raise vbObjectError + 11, , "The file is empty: " & path
    DetectTextFormat path, charset, lineSep
    Set probe = New clsReader
    probe.OpenCsv path, ",", 1, False, charset, lineSep
    hl = probe.ReadHeaderLine()
    probe.CloseIt
    delim = DetectDelimiter(hl)
    hdr = SplitHeader(hl, delim)
    nc = UBound(hdr) + 1

    Set rd = New clsReader
    rd.OpenCsv path, delim, nc, True, charset, lineSep
    Set chunks = New Collection: Set sizes = New Collection
    Do
        a = rd.ReadChunk(50000)
        If IsEmpty(a) Then Exit Do
        n = rd.ChunkRows
        If total + n > MAXROWS Then n = MAXROWS - total
        chunks.Add a: sizes.Add n
        total = total + n
        If total >= MAXROWS Then Exit Do
    Loop
    rd.CloseIt

    Dim v() As Variant, isD() As Variant, s As String, d As Double, rowAt As Long
    ReDim v(1 To total + 1, 1 To nc)
    ReDim isD(1 To nc)
    For c = 1 To nc: v(1, c) = hdr(c - 1): isD(c) = False: Next c
    SetDateOrder ""
    For k = 1 To chunks.Count          ' the file's own dates decide day/month order
        s = SniffDateOrder(chunks(k), CLng(sizes(k)), nc)
        If Len(s) > 0 Then SetDateOrder s: Exit For
    Next k
    rowAt = 1
    For k = 1 To chunks.Count
        a = chunks(k)
        For r = 1 To sizes(k)
            rowAt = rowAt + 1
            For c = 1 To nc
                If VarType(a(r, c)) = vbString Then
                    s = a(r, c)
                    If Len(s) = 0 Then
                    ElseIf IsNumStr(s) Then
                        v(rowAt, c) = CDbl(s)
                    ElseIf ParseDateStr(s, d) Then
                        v(rowAt, c) = d: isD(c) = True
                    Else
                        v(rowAt, c) = s
                    End If
                End If
            Next c
        Next r
    Next k
    t.v = v: t.nR = total: t.nC = nc
    t.dateCol = isD: t.hasF = False
    t.label = FileBase(path)
    SetHeaders t
End Sub

' Trimmed, unique column names (a repeated name would otherwise be compared twice)
Private Sub SetHeaders(ByVal t As clsTable)
    Dim hh() As String, c As Long, used As Object, x As Variant
    Set used = CreateObject("Scripting.Dictionary")
    ReDim hh(1 To t.nC)
    x = t.v
    For c = 1 To t.nC
        If IsError(x(1, c)) Then
            hh(c) = UniqueName("", c, used)
        Else
            hh(c) = UniqueName(Trim$(CStr(x(1, c))), c, used)
        End If
    Next c
    t.hdr = hh
End Sub

Private Sub LoadTable(ByVal src As String, ByVal sh As String, ByVal t As clsTable)
    Dim ws As Worksheet, wb As Workbook, own As Boolean, lr As Long, lc As Long, rng As Range, c As Long, x As Variant
    If Left$(src, 1) = "@" Then
        Set ws = ThisWorkbook.Worksheets(Mid$(src, 2))
        t.label = "this workbook: " & ws.Name
    Else
        Select Case FileExt(src)
            Case "xlsx", "xlsm", "xls", "xlsb"
                Set wb = OpenReadOnly(src, own)
                If Len(sh) > 0 Then Set ws = wb.Worksheets(sh) Else Set ws = wb.Worksheets(1)
                t.label = FileBase(src) & " [" & ws.Name & "]"
            Case Else
                LoadCsvTable src, t
                Exit Sub
        End Select
    End If
    lr = LastUsedRow(ws): lc = LastUsedCol(ws)
    Set rng = ws.Range(ws.Cells(1, 1), ws.Cells(lr, lc))
    x = rng.Value2
    If Not IsArray(x) Then
        Dim one() As Variant: ReDim one(1 To 1, 1 To 1): one(1, 1) = x: x = one
    End If
    t.v = x
    t.nR = lr - 1: t.nC = lc
    SetHeaders t
    Dim isD() As Variant, nf As String, r As Long, lim As Long
    ReDim isD(1 To lc)
    lim = lr: If lim > 200 Then lim = 200
    For c = 1 To lc
        isD(c) = False
        For r = 2 To lim
            If Not IsEmpty(x(r, c)) Then
                nf = LCase$(ws.Cells(r, c).NumberFormat)
                isD(c) = (VarType(x(r, c)) = vbDouble And (InStr(nf, "yy") > 0 Or InStr(nf, "d-mmm") > 0))
                Exit For
            End If
        Next r
    Next c
    t.dateCol = isD
    t.hasF = False
    On Error Resume Next
    Dim hf As Variant
    hf = rng.HasFormula
    If IsNull(hf) Then t.hasF = True Else If hf = True Then t.hasF = True
    On Error GoTo 0
    If t.hasF Then
        t.f = rng.Formula
        If Not IsArray(t.f) Then
            Dim one2() As Variant: ReDim one2(1 To 1, 1 To 1): one2(1, 1) = t.f: t.f = one2
        End If
    End If
    If own Then wb.Close False
End Sub

Private Function ColMap(ByVal t As clsTable) As Object
    Dim d As Object, c As Long
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    For c = 1 To t.nC
        If Len(t.hdr(c)) > 0 Then If Not d.Exists(t.hdr(c)) Then d.Add t.hdr(c), c
    Next c
    Set ColMap = d
End Function

Private Function SameVal(ByRef a As Variant, ByRef b As Variant) As Boolean
    Dim ta As Long, tb As Long, x As Double, y As Double, m As Double
    ta = VarType(a): tb = VarType(b)
    If ta = vbError Or tb = vbError Then
        If ta = tb Then SameVal = (CStr(a) = CStr(b))
        Exit Function
    End If
    Dim blankA As Boolean, blankB As Boolean
    blankA = (ta = vbEmpty): If ta = vbString Then blankA = (Len(a) = 0)
    blankB = (tb = vbEmpty): If tb = vbString Then blankB = (Len(b) = 0)
    If blankA Or blankB Then SameVal = (blankA And blankB): Exit Function
    If ta = vbDouble And tb = vbDouble Then
        x = a: y = b: m = Abs(x): If Abs(y) > m Then m = Abs(y)
        If m < 1 Then m = 1
        SameVal = (Abs(x - y) <= 1E-9 * m)
    ElseIf ta = tb Then
        SameVal = (a = b)
    Else
        SameVal = (CStr(a) = CStr(b))
    End If
End Function

Private Function KeyOf(ByRef tv As Variant, ByVal r As Long, ByRef kc() As Long, ByVal nk As Long) As String
    Dim i As Long, s As String
    For i = 1 To nk
        s = s & CStr(tv(r, kc(i))) & Chr$(1)
    Next i
    KeyOf = s
End Function

' Fills d with the column's values; False if any is blank, repeated or a fraction
Private Function UniqueKeys(ByRef tv As Variant, ByVal c As Long, ByVal nR As Long, ByVal d As Object) As Boolean
    Dim r As Long, lim As Long, v As Variant, s As String
    lim = nR: If lim > 200000 Then lim = 200000
    For r = 2 To lim + 1
        v = tv(r, c)
        If IsEmpty(v) Or IsError(v) Then Exit Function
        If VarType(v) = vbDouble Then If v <> Int(v) Then Exit Function
        s = CStr(v)
        If d.Exists(s) Then Exit Function
        d.Add s, 1
    Next r
    UniqueKeys = True
End Function

' Picks the column that identifies rows: unique and filled in BOTH tables, with
' most values present on both sides; an ID-like name wins over any other.
Private Function AutoKey(ByVal a As clsTable, ByVal b As clsTable, ByVal mapB As Object) As String
    Dim c As Long, da As Object, db As Object, av As Variant, bv As Variant, k As Variant
    Dim hit As Long, small As Long, score As Long, best As Long, nm As String, cb As Long
    av = a.v: bv = b.v
    If a.nR < 1 Or b.nR < 1 Then Exit Function
    For c = 1 To a.nC
        If Len(a.hdr(c)) > 0 And mapB.Exists(a.hdr(c)) Then
            cb = mapB(a.hdr(c))
            Set da = CreateObject("Scripting.Dictionary")
            Set db = CreateObject("Scripting.Dictionary")
            If Not a.dateCol(c) Then
                If UniqueKeys(av, c, a.nR, da) Then
                    If UniqueKeys(bv, cb, b.nR, db) Then
                        hit = 0
                        For Each k In da.Keys
                            If db.Exists(k) Then hit = hit + 1
                        Next k
                        small = da.Count: If db.Count < small Then small = db.Count
                        If hit * 2 >= small Then
                            nm = LCase$(a.hdr(c))
                            score = 1
                            If nm = "id" Or nm Like "*[_ ]id" Or nm Like "id[_ ]*" Or nm Like "*number" Or nm Like "*[_ ]no" _
                                    Or nm Like "*code" Or nm Like "*key" Or a.hdr(c) Like "*[a-z]ID" Or a.hdr(c) Like "*[a-z]Id" Then score = 2
                            If score > best Then best = score: AutoKey = a.hdr(c)
                            If best = 2 Then Exit Function
                        End If
                    End If
                End If
            End If
        End If
    Next c
End Function

Public Sub RunCompare(ByVal srcA As String, ByVal shA As String, ByVal srcB As String, ByVal shB As String, Optional ByVal keyCols As String = "")
    Trace "RunCompare entered"
    Dim A As clsTable, B As clsTable, t0 As Double
    Set A = New clsTable: Set B = New clsTable
    t0 = Timer
    FastOn
    On Error GoTo fail
    Trace "start"
    Status "Loading table A..."
    LoadTable srcA, shA, A
    Trace "A loaded " & A.nR & "x" & A.nC
    Status "Loading table B..."
    LoadTable srcB, shB, B
    Trace "B loaded " & B.nR & "x" & B.nC
    Dim av As Variant, bv As Variant, af As Variant, bf As Variant
    av = A.v: bv = B.v
    If A.hasF Then af = A.f
    If B.hasF Then bf = B.f

    Dim mapA As Object, mapB As Object, h As Variant
    Set mapA = ColMap(A): Set mapB = ColMap(B)

    ' ---- key columns ---------------------------------------------------------
    Dim kc() As Long, kcB() As Long, nk As Long, parts() As String, i As Long, keyDesc As String
    Dim useMap As Boolean, mapV As Variant
    If keyCols = "|rowmap|" Then
        keyCols = ""
        If SheetExists("RowMap") Then
            If LastUsedRow(ThisWorkbook.Worksheets("RowMap")) - 1 = B.nR And B.nR > 0 Then
                mapV = ThisWorkbook.Worksheets("RowMap").Range("A1").Resize(B.nR + 1, 1).Value2
                useMap = True: keyCols = "|none|"
            End If
        End If
    End If
    If Len(Trim$(keyCols)) = 0 Then keyCols = AutoKey(A, B, mapB)
    If Len(keyCols) > 0 Then
        parts = Split(keyCols, ",")
        ReDim kc(1 To UBound(parts) + 1): ReDim kcB(1 To UBound(parts) + 1)
        For i = 0 To UBound(parts)
            Dim nm As String: nm = Trim$(parts(i))
            If mapA.Exists(nm) And mapB.Exists(nm) Then
                nk = nk + 1: kc(nk) = mapA(nm): kcB(nk) = mapB(nm)
                keyDesc = keyDesc & IIf(Len(keyDesc) > 0, " + ", "") & nm
            End If
        Next i
    End If
    If nk = 0 Then keyDesc = IIf(useMap, "original row (recorded by the cleaning step)", "(row position)")

    ' ---- column differences ----------------------------------------------------
    Dim colsAdded As Collection, colsDeleted As Collection
    Set colsAdded = New Collection: Set colsDeleted = New Collection
    Dim c As Long
    For c = 1 To A.nC
        If Len(A.hdr(c)) > 0 Then If Not mapB.Exists(A.hdr(c)) Then colsDeleted.Add A.hdr(c)
    Next c
    For c = 1 To B.nC
        If Len(B.hdr(c)) > 0 Then If Not mapA.Exists(B.hdr(c)) Then colsAdded.Add B.hdr(c)
    Next c
    Dim common() As Long, commonB() As Long, nc As Long
    ReDim common(1 To A.nC): ReDim commonB(1 To A.nC)
    For c = 1 To A.nC
        If Len(A.hdr(c)) > 0 Then
            If mapB.Exists(A.hdr(c)) Then nc = nc + 1: common(nc) = c: commonB(nc) = mapB(A.hdr(c))
        End If
    Next c

    Trace "columns mapped, key=" & keyDesc
    ' ---- row matching -------------------------------------------------------------
    Dim dictB As Object, matchOfA() As Long, usedB() As Boolean
    ReDim matchOfA(1 To A.nR + 1): ReDim usedB(1 To B.nR + 1)
    Dim r As Long, k As String
    If useMap Then
        For r = 2 To B.nR + 1
            Dim orig As Long: orig = CLng(mapV(r, 1))
            If orig >= 2 And orig <= A.nR + 1 Then matchOfA(orig) = r: usedB(r) = True
        Next r
    ElseIf nk > 0 Then
        Set dictB = CreateObject("Scripting.Dictionary")
        For r = 2 To B.nR + 1
            Dim kb As String, tmp As String, j As Long
            kb = ""
            For j = 1 To nk: kb = kb & CStr(bv(r, kcB(j))) & Chr$(1): Next j
            If dictB.Exists(kb) Then dictB(kb) = dictB(kb) & "," & r Else dictB.Add kb, CStr(r)
        Next r
        For r = 2 To A.nR + 1
            k = KeyOf(av, r, kc, nk)
            matchOfA(r) = 0
            If dictB.Exists(k) Then
                Dim lst As String, p As Long
                lst = dictB(k)
                p = InStr(lst, ",")
                If p = 0 Then
                    matchOfA(r) = CLng(lst): dictB.Remove k
                Else
                    matchOfA(r) = CLng(Left$(lst, p - 1)): dictB(k) = Mid$(lst, p + 1)
                End If
                usedB(matchOfA(r)) = True
            End If
        Next r
    Else
        For r = 2 To A.nR + 1
            If r <= B.nR + 1 Then matchOfA(r) = r: usedB(r) = True
        Next r
    End If

    Trace "rows matched"
    ' ---- compare cells -----------------------------------------------------------------
    Dim det() As Variant, nd As Long
    ReDim det(1 To DETAIL_CAP, 1 To 8)
    Dim nAdded As Double, nDeleted As Double, nMatched As Double, nChangedRows As Double, nChangedCells As Double, nFormula As Double
    Dim colChg() As Double: ReDim colChg(1 To IIf(nc < 1, 1, nc))
    Dim rb As Long, rowChanged As Boolean, va As Variant, vb As Variant, fa As String, fb As String
    Dim changedCells As Collection: Set changedCells = New Collection        ' "rowB|colB" for Diff_View
    Dim deletedRows As Collection: Set deletedRows = New Collection
    Dim addedRows As Collection: Set addedRows = New Collection
    Dim bothF As Boolean: bothF = (A.hasF And B.hasF)

    For r = 2 To A.nR + 1
        rb = matchOfA(r)
        If rb = 0 Then
            nDeleted = nDeleted + 1
            deletedRows.Add r
            If nd < DETAIL_CAP Then
                nd = nd + 1
                det(nd, 1) = "Deleted row": det(nd, 2) = IIf(nk > 0, KeyText(KeyOf(av, r, kc, nk)), "row " & r)
                det(nd, 7) = r: det(nd, 8) = ""
            End If
        Else
            nMatched = nMatched + 1
            rowChanged = False
            For j = 1 To nc
                va = av(r, common(j)): vb = bv(rb, commonB(j))
                Dim diffV As Boolean, diffF As Boolean
                diffV = Not SameVal(va, vb)
                diffF = False
                If bothF Then
                    fa = CStr(af(r, common(j))): fb = CStr(bf(rb, commonB(j)))
                    If Left$(fa, 1) = "=" Or Left$(fb, 1) = "=" Then diffF = (fa <> fb)
                End If
                If diffV Or diffF Then
                    rowChanged = True
                    nChangedCells = nChangedCells + 1: colChg(j) = colChg(j) + 1
                    If diffF Then nFormula = nFormula + 1
                    If nd < DETAIL_CAP Then
                        nd = nd + 1
                        det(nd, 1) = IIf(diffF, "Formula changed", "Value changed")
                        det(nd, 2) = IIf(nk > 0, KeyText(KeyOf(av, r, kc, nk)), "row " & r)
                        det(nd, 3) = A.hdr(common(j))
                        If diffF Then
                            det(nd, 4) = fa: det(nd, 5) = fb
                        Else
                            det(nd, 4) = ShowVal(va, A.dateCol(common(j))): det(nd, 5) = ShowVal(vb, B.dateCol(commonB(j)))
                        End If
                        If VarType(va) = vbDouble And VarType(vb) = vbDouble Then det(nd, 6) = CDbl(vb) - CDbl(va)
                        det(nd, 7) = r: det(nd, 8) = rb
                    End If
                    changedCells.Add rb & "|" & commonB(j)
                End If
            Next j
            If rowChanged Then nChangedRows = nChangedRows + 1
        End If
    Next r
    For r = 2 To B.nR + 1
        If Not usedB(r) Then
            nAdded = nAdded + 1
            addedRows.Add r
            If nd < DETAIL_CAP Then
                nd = nd + 1
                det(nd, 1) = "Added row"
                If nk > 0 Then
                    Dim ks As String: ks = ""
                    For j = 1 To nk: ks = ks & IIf(Len(ks) > 0, " | ", "") & CStr(bv(r, kcB(j))): Next j
                    det(nd, 2) = ks
                Else
                    det(nd, 2) = "row " & r
                End If
                det(nd, 7) = "": det(nd, 8) = r
            End If
        End If
    Next r

    Trace "cells compared nd=" & nd
    ' ---- write the Diff sheet ----------------------------------------------------------------
    Dim ws As Worksheet, row As Long
    Set ws = FreshSheet("Diff")
    ws.Range("A1").Value = "Configuration Verification & Reconciliation Report"
    StyleTitle ws.Range("A1"), 18
    ws.Range("A2").Value = "A (baseline): " & A.label & "     |     B (compared): " & B.label & "     |     Matched by: " & keyDesc & "     |     " & Format$(Timer - t0, "0.0") & " s"
    ws.Range("A2").Font.Italic = True

    ws.Range("A4:B4").Value = Array("Summary", "Count")
    StyleHeader ws.Range("A4:B4")
    Dim sm As Variant
    sm = Array( _
        Array("Rows in A", A.nR), Array("Rows in B", B.nR), Array("Rows matched", nMatched), _
        Array("Rows deleted (in A, not in B)", nDeleted), Array("Rows added (in B, not in A)", nAdded), _
        Array("Matched rows with changes", nChangedRows), Array("Changed cells", nChangedCells), Array("   of which formula changes", nFormula), _
        Array("Columns only in A (deleted)", colsDeleted.Count), Array("Columns only in B (added)", colsAdded.Count), _
        Array("Columns compared", nc))
    For i = 0 To UBound(sm)
        ws.Cells(5 + i, 1).Value = sm(i)(0): ws.Cells(5 + i, 2).Value = sm(i)(1)
    Next i
    ws.Range("B5:B15").NumberFormat = "#,##0"
    Dim identical As Boolean
    identical = (nDeleted = 0 And nAdded = 0 And nChangedCells = 0 And colsAdded.Count = 0 And colsDeleted.Count = 0)
    ws.Range("A17").Value = IIf(identical, "RESULT: tables are IDENTICAL", "RESULT: DIFFERENCES FOUND")
    ws.Range("A17").Font.Bold = True: ws.Range("A17").Font.Size = 12
    ws.Range("A17").Font.Color = IIf(identical, RGB(0, 128, 0), RGB(192, 0, 0))
    If nMatched > 0 And nc > 0 Then
        ws.Range("A18").Value = "Cell-level match rate (matched rows): " & Format$(1 - nChangedCells / (nMatched * nc), "0.00%")
    End If
    ' column lists
    Dim cl As String
    If colsDeleted.Count > 0 Then
        cl = "": For i = 1 To colsDeleted.Count: cl = cl & colsDeleted(i) & IIf(i < colsDeleted.Count, ", ", ""): Next i
        ws.Range("A19").Value = "Deleted columns: " & cl
    End If
    If colsAdded.Count > 0 Then
        cl = "": For i = 1 To colsAdded.Count: cl = cl & colsAdded(i) & IIf(i < colsAdded.Count, ", ", ""): Next i
        ws.Range("A20").Value = "Added columns: " & cl
    End If

    ' numeric reconciliation
    row = 22
    ws.Cells(row, 1).Value = "Numeric reconciliation (column totals)": ws.Cells(row, 1).Font.Bold = True
    row = row + 1
    ws.Range(ws.Cells(row, 1), ws.Cells(row, 6)).Value = Array("Column", "Sum A", "Sum B", "Difference", "Difference %", "Changed cells")
    StyleHeader ws.Range(ws.Cells(row, 1), ws.Cells(row, 6))
    Dim sa As Double, sb As Double, isNum As Boolean, nNum As Long
    For j = 1 To nc
        sa = 0: sb = 0: isNum = False
        If A.dateCol(common(j)) Then GoTo nextRecon      ' adding up dates means nothing
        For i = 1 To nk
            If kc(i) = common(j) Then GoTo nextRecon     ' nor does adding up ID numbers
        Next i
        For r = 2 To A.nR + 1
            If VarType(av(r, common(j))) = vbDouble Then sa = sa + av(r, common(j)): isNum = True
        Next r
        If isNum Then
            For r = 2 To B.nR + 1
                If VarType(bv(r, commonB(j))) = vbDouble Then sb = sb + bv(r, commonB(j))
            Next r
            row = row + 1: nNum = nNum + 1
            AsText ws.Cells(row, 1)
            ws.Cells(row, 1).Value = A.hdr(common(j)): ws.Cells(row, 2).Value = sa: ws.Cells(row, 3).Value = sb
            ws.Cells(row, 4).Value = sb - sa: ws.Cells(row, 5).Value = SafeDiv(sb - sa, Abs(sa)): ws.Cells(row, 6).Value = colChg(j)
        End If
nextRecon:
    Next j
    If nNum > 0 Then
        ws.Range(ws.Cells(24, 2), ws.Cells(row, 4)).NumberFormat = "#,##0.00"
        ws.Range(ws.Cells(24, 5), ws.Cells(row, 5)).NumberFormat = "0.00%"
        ws.Range(ws.Cells(24, 6), ws.Cells(row, 6)).NumberFormat = "#,##0"
    End If

    ' detail list
    row = row + 3
    ws.Cells(row, 1).Value = "Detailed differences" & IIf(nd >= DETAIL_CAP, " (first " & Format$(DETAIL_CAP, "#,##0") & " listed)", "")
    ws.Cells(row, 1).Font.Bold = True
    row = row + 1
    ws.Range(ws.Cells(row, 1), ws.Cells(row, 8)).Value = Array("Type", "Key", "Column", "Value in A", "Value in B", "Numeric change", "Row in A", "Row in B")
    StyleHeader ws.Range(ws.Cells(row, 1), ws.Cells(row, 8))
    Dim hdrRow As Long: hdrRow = row
    If nd > 0 Then
        Dim out() As Variant, q As Long
        ReDim out(1 To nd, 1 To 8)
        For q = 1 To nd
            For j = 1 To 8: out(q, j) = det(q, j): Next j
        Next q
        ws.Range(ws.Cells(row + 1, 1), ws.Cells(row + nd, 8)).NumberFormat = "@"
        ws.Range(ws.Cells(row + 1, 1), ws.Cells(row + nd, 8)).Value = out
        ws.Range(ws.Cells(row + 1, 6), ws.Cells(row + nd, 8)).NumberFormat = "General"
        ' colour by type
        With ws.Range(ws.Cells(row + 1, 1), ws.Cells(row + nd, 1)).FormatConditions
            .Delete
            With .Add(xlCellValue, xlEqual, "=""Added row""")
                .Interior.Color = RGB(198, 239, 206)
            End With
            With .Add(xlCellValue, xlEqual, "=""Deleted row""")
                .Interior.Color = RGB(255, 199, 206)
            End With
            With .Add(xlCellValue, xlEqual, "=""Value changed""")
                .Interior.Color = RGB(255, 235, 156)
            End With
            With .Add(xlCellValue, xlEqual, "=""Formula changed""")
                .Interior.Color = RGB(221, 191, 247)
            End With
        End With
        ws.Range(ws.Cells(hdrRow, 1), ws.Cells(row + nd, 8)).AutoFilter
    Else
        ws.Cells(row + 1, 1).Value = "No differences."
    End If
    ws.Columns("A").ColumnWidth = 36: ws.Columns("B").ColumnWidth = 30: ws.Columns("C:F").ColumnWidth = 18: ws.Columns("G:H").ColumnWidth = 10

    Trace "diff sheet written"
    ' ---- visual diff -------------------------------------------------------------------------
    If B.nR <= 60000 And B.nC <= 120 Then BuildDiffView B, addedRows, deletedRows, changedCells, A
    CfgSet "CmpChangedCells", Format$(nChangedCells, "0")
    CfgSet "CmpAdded", Format$(nAdded, "0"): CfgSet "CmpDeleted", Format$(nDeleted, "0"): CfgSet "CmpChangedRows", Format$(nChangedRows, "0")
    CfgSet "CmpIdentical", IIf(identical, "Y", "N")
    FastOff
    LogMsg "Compare done: " & A.label & " vs " & B.label & " -> added " & nAdded & ", deleted " & nDeleted & ", changed cells " & nChangedCells
    LoadSchemaState            ' restores the dataset's own date order
    Notify "Comparison complete." & vbCrLf & "Added rows: " & nAdded & vbCrLf & "Deleted rows: " & nDeleted & vbCrLf & "Changed cells: " & nChangedCells & vbCrLf & "See the Diff and Diff_View sheets."
    Exit Sub
fail:
    Dim m As String: m = Err.Description
    On Error GoTo -1
    On Error Resume Next
    LoadSchemaState
    FastOff
    Notify "Compare failed: " & m, vbCritical
End Sub

Private Function ShowVal(ByRef v As Variant, ByVal isD As Boolean) As Variant
    If IsEmpty(v) Then
        ShowVal = "(blank)"
    ElseIf isD And VarType(v) = vbDouble Then
        ShowVal = Format$(v, IIf(v = Int(v), "yyyy-mm-dd", "yyyy-mm-dd hh:nn:ss"))
    Else
        ShowVal = v
    End If
End Function

Private Sub BuildDiffView(ByVal B As clsTable, ByVal addedRows As Collection, ByVal deletedRows As Collection, _
                          ByVal changedCells As Collection, ByVal A As clsTable)
    Dim ws As Worksheet, r As Long, c As Long, i As Long, n As Long, av As Variant
    av = A.v
    Set ws = FreshSheet("Diff_View")
    Dim bvv As Variant
    bvv = B.v
    AsText ws.Range(ws.Cells(1, 1), ws.Cells(1, B.nC))
    For c = 1 To B.nC
        If B.dateCol(c) Then
            ws.Columns(c).NumberFormat = "yyyy-mm-dd"
        Else
            For r = 2 To B.nR + 1          ' text columns stay text (leading zeros)
                If Not IsEmpty(bvv(r, c)) Then
                    If VarType(bvv(r, c)) = vbString Then AsText ws.Columns(c)
                    Exit For
                End If
            Next r
        End If
    Next c
    GuardFormulas bvv
    ws.Range(ws.Cells(1, 1), ws.Cells(B.nR + 1, B.nC)).Value2 = bvv
    StyleHeader ws.Range(ws.Cells(1, 1), ws.Cells(1, B.nC))
    Dim parts() As String, rng As Range, cnt As Long, lim As Long
    lim = 20000
    ' changed cells (yellow)
    Dim batch As Range
    For i = 1 To changedCells.Count
        If i > lim Then Exit For
        parts = Split(changedCells(i), "|")
        If batch Is Nothing Then Set batch = ws.Cells(CLng(parts(0)), CLng(parts(1))) Else Set batch = Union(batch, ws.Cells(CLng(parts(0)), CLng(parts(1))))
        cnt = cnt + 1
        If cnt >= 200 Then batch.Interior.Color = RGB(255, 235, 156): Set batch = Nothing: cnt = 0
    Next i
    If Not batch Is Nothing Then batch.Interior.Color = RGB(255, 235, 156)
    ' added rows (green)
    Set batch = Nothing: cnt = 0
    For i = 1 To addedRows.Count
        If i > lim Then Exit For
        If batch Is Nothing Then Set batch = ws.Range(ws.Cells(addedRows(i), 1), ws.Cells(addedRows(i), B.nC)) Else Set batch = Union(batch, ws.Range(ws.Cells(addedRows(i), 1), ws.Cells(addedRows(i), B.nC)))
        cnt = cnt + 1
        If cnt >= 100 Then batch.Interior.Color = RGB(198, 239, 206): Set batch = Nothing: cnt = 0
    Next i
    If Not batch Is Nothing Then batch.Interior.Color = RGB(198, 239, 206)
    ' deleted rows appended under the table (red) using column names
    If deletedRows.Count > 0 Then
        Dim startR As Long, mapA As Object, ca As Long
        startR = B.nR + 4
        ws.Cells(startR - 1, 1).Value = "Rows deleted from B (present in A):"
        ws.Cells(startR - 1, 1).Font.Bold = True
        Set mapA = ColMap(A)
        n = 0
        For i = 1 To deletedRows.Count
            If i > 5000 Then Exit For
            n = n + 1
            For c = 1 To B.nC
                If mapA.Exists(B.hdr(c)) Then
                    ca = mapA(B.hdr(c))
                    ws.Cells(startR + n - 1, c).Value2 = av(deletedRows(i), ca)
                End If
            Next c
        Next i
        ws.Range(ws.Cells(startR, 1), ws.Cells(startR + n - 1, B.nC)).Interior.Color = RGB(255, 199, 206)
    End If
    ws.Columns.ColumnWidth = 14
    ws.Rows(1).RowHeight = 24
    ws.Range("A1").AddComment "Legend: yellow = changed cell, green = added row, red (below table) = deleted row"
End Sub


Private Function KeyText(ByVal k As String) As String
    k = Replace(k, Chr$(1), " | ")
    If Right$(k, 3) = " | " Then k = Left$(k, Len(k) - 3)
    KeyText = k
End Function
