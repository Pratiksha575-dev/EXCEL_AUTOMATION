Attribute VB_Name = "modProgress"
Option Explicit
'==============================================================================
' modProgress - the "Working..." window with the step, a bar and the time left.
' A job is a list of phases; each has an expected time worked out from the size
' of the data (measured on test files), corrected by how fast this computer
' turns out to be. Short jobs finish without showing the window.
'==============================================================================
Private Const SHOW_OVER As Double = 6          ' seconds: shorter jobs get no window

Public gProgressText As String                 ' what the window shows (read by tests)

Private mDepth As Long
Private mShown As Boolean
Private mTitle As String
Private mPlan As Variant
Private mCur As Long
Private mStart As Double, mPhaseStart As Double, mLastPaint As Double
Private mCurExp As Double, mFrac As Double
Private mDoneExp As Double, mDoneAct As Double
Private mDetail As String

' True while a job runs; the buttons ignore clicks meanwhile
Public Function Busy() As Boolean
    Busy = (mDepth > 0)
End Function

Public Sub ProgressStart(ByVal title As String, ByVal plan As String)
    mDepth = mDepth + 1
    If mDepth > 1 Then Exit Sub
    mTitle = title: mPlan = Split(plan, ","): mCur = -1
    mStart = Timer: mPhaseStart = Timer: mLastPaint = -10
    mCurExp = 0: mFrac = -1: mDoneExp = 0: mDoneAct = 0
    mDetail = "Starting..."
    gProgressText = ""
End Sub

Public Sub ProgressPhase(ByVal id As String)
    Dim i As Long
    If mDepth = 0 Then Exit Sub
    If mCur >= 0 Then mDoneExp = mDoneExp + mCurExp: mDoneAct = mDoneAct + Since(mPhaseStart)
    For i = mCur + 1 To UBound(mPlan)
        If mPlan(i) = id Then mCur = i: Exit For
    Next i
    mPhaseStart = Timer
    mCurExp = Expected(id)
    mFrac = -1
    mDetail = PhaseName(id) & "..."
    Paint True
End Sub

' share of the current phase that is done, 0 to 1 (only where it is really known)
Public Sub ProgressFraction(ByVal f As Double)
    If f > 1 Then f = 1
    mFrac = f
End Sub

Public Sub ProgressNote(ByVal msg As String)
    If mDepth = 0 Then Exit Sub
    mDetail = msg
    Paint False
End Sub

Public Sub ProgressEnd()
    If mDepth > 0 Then mDepth = mDepth - 1
    If mDepth > 0 Then Exit Sub
    If mShown Then
        On Error Resume Next
        Unload frmProgress
        mShown = False
    End If
End Sub

Private Function Since(ByVal t As Double) As Double
    Since = Timer - t
    If Since < 0 Then Since = Since + 86400
End Function

Private Function PhaseName(ByVal id As String) As String
    Select Case id
        Case "import": PhaseName = "Reading the file"
        Case "load": PhaseName = "Loading the rows"
        Case "rules": PhaseName = "Preparing the cleaning rules"
        Case "clean": PhaseName = "Cleaning the data"
        Case "profile", "bigprofile": PhaseName = "Checking quality"
        Case "analyse": PhaseName = "Analysing"
        Case "dashboard": PhaseName = "Building the dashboard"
        Case "report": PhaseName = "Building the report"
        Case "compare": PhaseName = "Comparing"
        Case "pdf": PhaseName = "Saving the PDF"
        Case Else: PhaseName = "Working"
    End Select
End Function

' seconds this phase usually takes for the loaded file
Private Function Expected(ByVal id As String) As Double
    Dim rows As Double, cells As Double, big As Boolean, ncol As Double
    rows = Val(CfgGet("RowsInSource", CfgGet("EstRows", "0")))
    ncol = Val(CfgGet("NCols", "1")): If ncol < 1 Then ncol = 1
    cells = rows * ncol
    On Error Resume Next
    big = UseBigEngine()
    On Error GoTo 0
    Select Case id
        Case "import": Expected = 2
        Case "load": If rows <= MAXROWS Then Expected = 0.5 + 0.0000096 * cells
        Case "rules": If rows <= MAXROWS Then Expected = 1
        Case "clean": If rows <= MAXROWS Then Expected = 1 + 0.000014 * cells
        Case "bigprofile": If rows > MAXROWS Then Expected = QueryLoad(big, rows) + 3 + 0.000007 * rows
        Case "profile"
            If big Then Expected = QueryLoad(big, rows) + 3 + 0.000007 * rows Else Expected = 0.5 + 0.000006 * cells
        Case "analyse"
            If big Then Expected = QueryLoad(big, rows) + 3 + 0.00003 * rows Else Expected = 1 + 0.0000036 * cells
        Case "dashboard": Expected = 10 + 0.000008 * rows
        Case "report": Expected = 3
        Case "compare": Expected = 3 + 0.00002 * cells
        Case "pdf": Expected = 6
    End Select
End Function

' Power Query reads the file once; it is the long part for very large files
Private Function QueryLoad(ByVal big As Boolean, ByVal rows As Double) As Double
    If Not big Then Exit Function
    If ModelReady() Then Exit Function
    QueryLoad = 0.0001 * rows
End Function

Private Function Nice(ByVal secs As Double) As String
    If secs < 8 Then
        Nice = "A few seconds left"
    ElseIf secs < 55 Then
        Nice = "About " & (CLng(secs + 2.5) \ 5) * 5 & " seconds left"     ' brackets: * binds before \
    ElseIf secs < 90 Then
        Nice = "About 1 minute left"
    Else
        Nice = "About " & CLng((secs + 30) \ 60) & " minutes left"
    End If
End Function

Private Sub Paint(ByVal force As Boolean)
    Dim el As Double, phaseEl As Double, remain As Double, speed As Double, i As Long
    Dim stepNo As Long, steps As Long, e As Double, timeText As String, stepText As String, pct As Double
    If Not force Then If Since(mLastPaint) < 0.4 Then Exit Sub
    mLastPaint = Timer
    el = Since(mStart): phaseEl = Since(mPhaseStart)
    speed = 1
    If mDoneExp > 5 Then speed = mDoneAct / mDoneExp
    If speed < 0.5 Then speed = 0.5
    If speed > 2.5 Then speed = 2.5

    If mFrac > 0.1 Then
        remain = phaseEl * (1 - mFrac) / mFrac
    Else
        remain = mCurExp * speed - phaseEl
        If remain < 0 Then remain = 0
    End If
    For i = 0 To UBound(mPlan)
        If i = mCur Then
            steps = steps + 1: stepNo = steps
        Else
            e = Expected(CStr(mPlan(i)))
            If e > 0 Then steps = steps + 1
            If i > mCur Then remain = remain + e * speed
        End If
    Next i
    If mCur >= 0 And steps > 1 Then
        stepText = "Step " & stepNo & " of " & steps & ": " & PhaseName(CStr(mPlan(mCur)))
    ElseIf mCur >= 0 Then
        stepText = PhaseName(CStr(mPlan(mCur)))
    Else
        stepText = "Getting ready"
    End If

    If mCur >= 0 And mFrac < 0 And phaseEl > mCurExp * speed * 1.3 + 5 Then
        timeText = "Taking longer than usual - still working"
    Else
        timeText = Nice(remain)
        If remain > 45 Then timeText = timeText & "  (ready around " & Format$(Now + remain / 86400#, "h:nn AM/PM") & ")"
    End If
    If el + remain > 0 Then pct = el / (el + remain)
    If pct > 0.97 Then pct = 0.97
    gProgressText = mTitle & " | " & stepText & " | " & mDetail & " | " & timeText

    If gSilent Then Exit Sub
    If Not mShown Then
        If el + remain < SHOW_OVER Then Exit Sub
        If Not Application.Visible Then Exit Sub
    End If
    On Error Resume Next
    If Not mShown Then
        frmProgress.Show vbModeless
        mShown = True
    End If
    With frmProgress
        .lblTitle.Caption = mTitle
        .lblStep.Caption = stepText
        .lblDetail.Caption = mDetail
        .lblTime.Caption = timeText
        .lblElapsed.Caption = "Time so far: " & CLng(el) \ 60 & ":" & Format$(CLng(el) Mod 60, "00")
        .lblBar.Width = .lblTrack.Width * pct
        .Repaint
    End With
    DoEvents
End Sub
