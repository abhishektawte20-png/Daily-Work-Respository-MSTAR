Attribute VB_Name = "TrackerTools"
Option Explicit

' ============================================================================
'  Daily Update Tracker 2027 - button macros (live inside this workbook)
'  Every button asks a few simple questions in pop-up boxes, then writes to
'  Roster / Teams / Weightages / Base_Targets / Ramping / the TEAM sheets.
'  Nothing is ever deleted.  REFRESH ALL TEAMS copies the team sheets into the
'  consolidated All_Teams sheet that the dashboards read.
' ============================================================================

Private Const ROST_FIRST As Long = 7
Private Const ROST_LAST As Long = 406
Private Const LOG_FIRST As Long = 7
Private Const LOG_LASTCOL As Long = 44
Private Const POOL As String = "Not assigned (Ramping pool)"
Private Const TEST_SHEET As String = "_TestAnswers"

' ---------------------------------------------------------------- pop-up layer
' (all questions and messages go through these four helpers, so the macros can
'  also be tested automatically: if a sheet called _TestAnswers exists, answers
'  are read from it instead of showing pop-ups. That sheet does not exist in
'  the real workbook.)

Private Function TestSheet() As Worksheet
    Dim w As Worksheet
    For Each w In ThisWorkbook.Worksheets
        If w.Name = TEST_SHEET Then
            Set TestSheet = w
            Exit Function
        End If
    Next w
End Function

Private Function Ask(ByVal prompt As String, ByVal ttl As String, Optional ByVal dflt As String = "") As String
    Dim t As Worksheet, n As Long
    Set t = TestSheet()
    If t Is Nothing Then
        Ask = Trim$(InputBox(prompt, ttl, dflt))
    Else
        n = CLng(Val(CStr(t.Range("A1").Value))) + 1
        t.Range("A1").Value = n
        Ask = Trim$(CStr(t.Cells(n + 1, 2).Value))
        LogTest t, "ASK: " & prompt
    End If
End Function

Private Function Confirm(ByVal msg As String, ByVal ttl As String) As Boolean
    Dim t As Worksheet, n As Long
    Set t = TestSheet()
    If t Is Nothing Then
        Confirm = (MsgBox(msg, vbYesNo + vbQuestion, ttl) = vbYes)
    Else
        n = CLng(Val(CStr(t.Range("A1").Value))) + 1
        t.Range("A1").Value = n
        Confirm = (UCase$(Left$(Trim$(CStr(t.Cells(n + 1, 2).Value)), 1)) = "Y")
        LogTest t, "CONFIRM: " & msg
    End If
End Function

Private Sub Tell(ByVal msg As String, ByVal ttl As String, Optional ByVal isError As Boolean = False)
    Dim t As Worksheet
    Set t = TestSheet()
    If t Is Nothing Then
        If isError Then
            MsgBox msg, vbExclamation, ttl
        Else
            MsgBox msg, vbInformation, ttl
        End If
    Else
        LogTest t, IIf(isError, "ERROR: ", "INFO: ") & msg
    End If
End Sub

Private Sub LogTest(ByVal t As Worksheet, ByVal s As String)
    Dim n As Long
    n = CLng(Val(CStr(t.Range("C1").Value))) + 1
    t.Range("C1").Value = n
    t.Cells(n + 1, 4).Value = s
End Sub

' ---------------------------------------------------------------- small helpers
Private Function Sh(ByVal n As String) As Worksheet
    Set Sh = ThisWorkbook.Worksheets(n)
End Function

Private Function SheetExists(ByVal n As String) As Boolean
    Dim w As Worksheet
    For Each w In ThisWorkbook.Worksheets
        If w.Name = n Then
            SheetExists = True
            Exit Function
        End If
    Next w
End Function

Private Function FirstEmptyRow(ByVal w As Worksheet, ByVal col As Long, ByVal r1 As Long, ByVal r2 As Long) As Long
    Dim r As Long
    For r = r1 To r2
        If Len(Trim$(CStr(w.Cells(r, col).Value))) = 0 Then
            FirstEmptyRow = r
            Exit Function
        End If
    Next r
    FirstEmptyRow = 0
End Function

Private Function TeamSheetName(ByVal lead As String) As String
    Dim s As String
    s = lead
    s = Replace(s, "/", "-")
    s = Replace(s, "\", "-")
    s = Replace(s, "?", "-")
    s = Replace(s, "*", "-")
    s = Replace(s, "[", "-")
    s = Replace(s, "]", "-")
    s = Replace(s, ":", "-")
    If Len(s) > 31 Then s = Left$(s, 31)
    TeamSheetName = s
End Function

Private Function IsLead(ByVal lead As String) As Boolean
    Dim r As Long
    For r = 7 To 26
        If StrComp(Trim$(CStr(Sh("Teams").Cells(r, 1).Value)), lead, vbTextCompare) = 0 And Len(lead) > 0 Then
            IsLead = True
            Exit Function
        End If
    Next r
End Function

' last row whose cell in column col has text/number (works in every host)
Private Function LastFilled(ByVal ws As Worksheet, ByVal col As Long) As Long
    Dim n As Long, v As Variant, i As Long
    n = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If n < LOG_FIRST Then
        LastFilled = LOG_FIRST - 1
        Exit Function
    End If
    v = ws.Range(ws.Cells(LOG_FIRST, col), ws.Cells(n, col)).Value
    For i = UBound(v, 1) To 1 Step -1
        If Len(CStr(v(i, 1))) > 0 Then
            LastFilled = LOG_FIRST - 1 + i
            Exit Function
        End If
    Next i
    LastFilled = LOG_FIRST - 1
End Function

' last row that still carries the pre-filled formulas (column D)
Private Function LastFormulaRow(ByVal ws As Worksheet) As Long
    Dim n As Long
    n = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    Do While n >= LOG_FIRST
        If ws.Cells(n, 4).HasFormula Then Exit Do
        n = n - 1
    Loop
    If n < LOG_FIRST - 1 Then n = LOG_FIRST - 1
    LastFormulaRow = n
End Function

Private Sub Unprot(ByVal w As Worksheet)
    On Error Resume Next
    If w.ProtectContents Then w.Unprotect
    On Error GoTo 0
End Sub

Private Sub Prot(ByVal w As Worksheet)
    On Error Resume Next
    w.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True, AllowFormattingColumns:=True, AllowFormattingRows:=True, AllowSorting:=True, AllowFiltering:=True
    On Error GoTo 0
End Sub

Private Sub SpeedUp(ByVal turnOn As Boolean)
    On Error Resume Next
    If turnOn Then
        Application.ScreenUpdating = False
        Application.Calculation = xlCalculationManual
    Else
        Application.Calculation = xlCalculationAutomatic
        Application.ScreenUpdating = True
    End If
    On Error GoTo 0
End Sub

' numbered pick-list. Returns "" if cancelled.  dfltIdx > 0 = item chosen when the box is left empty.
Private Function ChooseFrom(ByVal ttl As String, ByVal rng As Range, Optional ByVal dfltIdx As Long = 0) As String
    Dim c As Range, msg As String, items() As String, n As Long, ans As String, i As Long
    For Each c In rng.Cells
        If Len(Trim$(CStr(c.Value))) > 0 Then
            n = n + 1
            ReDim Preserve items(1 To n)
            items(n) = Trim$(CStr(c.Value))
            msg = msg & n & ") " & items(n) & vbLf
        End If
    Next c
    If n = 0 Then
        Tell "The list is empty - add entries first.", ttl, True
        Exit Function
    End If
    If dfltIdx > n Then dfltIdx = 0
    If dfltIdx > 0 Then
        ans = Ask(msg & vbLf & "Type the number (leave as it is for " & items(dfltIdx) & "):", ttl, CStr(dfltIdx))
        If ans = "" And TestSheet() Is Nothing Then Exit Function
        If ans = "" Then ans = CStr(dfltIdx)
    Else
        ans = Ask(msg & vbLf & "Type the number (or the exact name):", ttl)
    End If
    If ans = "" Then Exit Function
    If IsNumeric(ans) Then
        i = CLng(ans)
        If i >= 1 And i <= n Then
            ChooseFrom = items(i)
            Exit Function
        End If
    End If
    For i = 1 To n
        If StrComp(items(i), ans, vbTextCompare) = 0 Then
            ChooseFrom = items(i)
            Exit Function
        End If
    Next i
    Tell "'" & ans & "' is not in the list.", ttl, True
End Function

Private Function AskDate(ByVal prompt As String, ByVal ttl As String, ByRef ok As Boolean) As Date
    Dim s As String
    ok = False
    s = Ask(prompt & vbLf & "(type like 15-Mar-2027)", ttl, Format(Date, "dd-mmm-yyyy"))
    If s = "" Then Exit Function
    If Not IsDate(s) Then
        Tell "'" & s & "' is not a valid date. Please use a format like 15-Mar-2027.", ttl, True
        Exit Function
    End If
    AskDate = CDate(s)
    ok = True
End Function

' find a CURRENT person (no end date) by part of the name; returns Roster row or 0
Private Function PickEmployeeRow(ByVal ttl As String) As Long
    Dim s As String, r As Long, w As Worksheet, hits(1 To 20) As Long, n As Long
    Dim msg As String, ans As String, i As Long
    Set w = Sh("Roster")
    s = Ask("Type any part of the employee's name:", ttl)
    If s = "" Then Exit Function
    For r = ROST_FIRST To ROST_LAST
        If Len(CStr(w.Cells(r, 2).Value)) > 0 And Len(CStr(w.Cells(r, 6).Value)) = 0 Then
            If InStr(1, CStr(w.Cells(r, 2).Value), s, vbTextCompare) > 0 Then
                If n < 20 Then
                    n = n + 1
                    hits(n) = r
                End If
            End If
        End If
    Next r
    If n = 0 Then
        Tell "No current employee matches '" & s & "'.", ttl, True
        Exit Function
    End If
    If n = 1 Then
        PickEmployeeRow = hits(1)
        Exit Function
    End If
    For i = 1 To n
        msg = msg & i & ") " & w.Cells(hits(i), 2).Value & "   (" & w.Cells(hits(i), 3).Value & ")" & vbLf
    Next i
    ans = Ask(msg & vbLf & "Type the number:", ttl)
    If IsNumeric(ans) Then
        i = CLng(ans)
        If i >= 1 And i <= n Then PickEmployeeRow = hits(i)
    End If
End Function

Private Function PoolIndex() As Long
    Dim r As Long, k As Long
    For r = 7 To 26
        If Len(Trim$(CStr(Sh("Teams").Cells(r, 1).Value))) > 0 Then
            k = k + 1
            If StrComp(Trim$(CStr(Sh("Teams").Cells(r, 1).Value)), POOL, vbTextCompare) = 0 Then
                PoolIndex = k
                Exit Function
            End If
        End If
    Next r
End Function

' ---------------------------------------------------------------- team-sheet rows
' one daily row per calendar day d1..d2 for this person at the bottom of the team sheet.
' Days the person already has on that sheet are reused, never duplicated. Returns the number of NEW rows.
Private Function AppendTeamRows(ByVal ws As Worksheet, ByVal nm As String, ByVal d1 As Date, ByVal d2 As Date) As Long
    Dim n As Long, i As Long, lastF As Long, lastB As Long, firstR As Long, lastR As Long, created As Long
    Dim have() As Boolean, v As Variant, out() As Variant, wasP As Boolean, off As Long, k As Long, a As Long
    n = CLng(d2 - d1) + 1
    If n < 1 Then Exit Function
    ReDim have(0 To n - 1)
    lastF = LastFormulaRow(ws)
    lastB = LastFilled(ws, 2)
    If lastB >= LOG_FIRST Then
        v = ws.Range(ws.Cells(LOG_FIRST, 1), ws.Cells(lastB, 2)).Value
        For i = 1 To UBound(v, 1)
            If CStr(v(i, 2)) = nm Then
                If IsDate(v(i, 1)) Then
                    off = CLng(CDate(v(i, 1)) - d1)
                    If off >= 0 And off < n Then have(off) = True
                End If
            End If
        Next i
    End If
    For i = 0 To n - 1
        If Not have(i) Then created = created + 1
    Next i
    If created = 0 Then Exit Function
    ReDim out(1 To created, 1 To 2)
    k = 0
    For i = 0 To n - 1
        If Not have(i) Then
            k = k + 1
            out(k, 1) = d1 + i
            out(k, 2) = nm
        End If
    Next i
    firstR = lastB + 1
    lastR = firstR + created - 1
    wasP = ws.ProtectContents
    Unprot ws
    If lastR > lastF Then
        ' out of pre-filled formula rows: copy the last formula row down, then blank the typed-in cells of the new rows
        a = lastF + 1
        ws.Range(ws.Cells(lastF, 3), ws.Cells(lastR, LOG_LASTCOL)).FillDown
        ws.Range(ws.Cells(a, 8), ws.Cells(lastR, 9)).ClearContents
        ws.Range(ws.Cells(a, 11), ws.Cells(lastR, 32)).ClearContents
    End If
    ws.Range(ws.Cells(firstR, 1), ws.Cells(lastR, 2)).Value = out
    ws.Range(ws.Cells(firstR, 1), ws.Cells(lastR, 1)).NumberFormat = "dd-mmm-yy"
    If wasP Then Prot ws
    AppendTeamRows = created
End Function

' ---------------------------------------------------------------- ramp helper
Private Function FirstStage() As String
    Dim c As Range
    For Each c In Sh("Ramping").Range("F7:F16").Cells
        If Len(Trim$(CStr(c.Value))) > 0 Then
            FirstStage = Trim$(CStr(c.Value))
            Exit Function
        End If
    Next c
End Function

' latest ramp stage of this person on the Ramping tab ("" if never on it)
Private Function CurrentRampStage(ByVal nm As String) As String
    Dim w As Worksheet, v As Variant, i As Long, best As Double, hit As Boolean
    Set w = Sh("Ramping")
    v = w.Range("H7:J206").Value
    For i = 1 To UBound(v, 1)
        If StrComp(CStr(v(i, 1)), nm, vbTextCompare) = 0 And IsDate(v(i, 2)) Then
            If (Not hit) Or CDbl(CDate(v(i, 2))) >= best Then
                best = CDbl(CDate(v(i, 2)))
                CurrentRampStage = Trim$(CStr(v(i, 3)))
                hit = True
            End If
        End If
    Next i
End Function

Private Function AppendRampRow(ByVal nm As String, ByVal d As Date, ByVal stg As String) As Boolean
    Dim w As Worksheet, r As Long
    Set w = Sh("Ramping")
    r = FirstEmptyRow(w, 8, 7, 206)
    If r = 0 Then Exit Function
    w.Cells(r, 8).Value = nm
    w.Cells(r, 9).Value = d
    w.Cells(r, 9).NumberFormat = "dd-mmm-yyyy"
    w.Cells(r, 10).Value = stg
    AppendRampRow = True
End Function

' ---------------------------------------------------------------- joiner core
' returns the number of daily rows created, or -1 (and the reason in why)
Private Function CreateJoiner(ByVal nm As String, ByVal lead As String, ByVal grp As String, _
                              ByVal startD As Date, ByVal ramp As Boolean, ByVal batch As String, ByRef why As String) As Long
    Dim wr As Worksheet, r As Long, yr As Long, d1 As Date, d2 As Date, i As Long, ws As Worksheet
    Set wr = Sh("Roster")
    CreateJoiner = -1
    For i = ROST_FIRST To ROST_LAST
        If StrComp(Trim$(CStr(wr.Cells(i, 2).Value)), nm, vbTextCompare) = 0 Then
            why = "'" & nm & "' is already on the Roster. To change their team use Move Team."
            Exit Function
        End If
    Next i
    If Not IsLead(lead) Then
        why = "'" & lead & "' is not on the Teams list. Use Add Team Lead first."
        Exit Function
    End If
    If Not SheetExists(TeamSheetName(lead)) Then
        why = "There is no team sheet called '" & TeamSheetName(lead) & "'."
        Exit Function
    End If
    yr = CLng(Sh("Settings").Range("B3").Value)
    If Year(startD) > yr Then
        why = "The start date is after the tracker year " & yr & "."
        Exit Function
    End If
    r = FirstEmptyRow(wr, 2, ROST_FIRST, ROST_LAST)
    If r = 0 Then
        why = "The Roster is full (400 rows)."
        Exit Function
    End If
    If ramp Then
        If Len(FirstStage()) = 0 Then
            why = "No ramp weeks are listed on the Ramping tab (F7:F16)."
            Exit Function
        End If
        If FirstEmptyRow(Sh("Ramping"), 8, 7, 206) = 0 Then
            why = "The ramp-progress table on Ramping is full (200 rows)."
            Exit Function
        End If
    End If
    wr.Cells(r, 2).Value = nm
    wr.Cells(r, 3).Value = lead
    wr.Cells(r, 4).Value = batch
    wr.Cells(r, 5).Value = startD
    wr.Cells(r, 8).Value = grp
    wr.Cells(r, 10).Value = startD
    wr.Cells(r, 5).NumberFormat = "dd-mmm-yyyy"
    wr.Cells(r, 10).NumberFormat = "dd-mmm-yyyy"
    If ramp Then AppendRampRow nm, startD, FirstStage()
    d1 = startD
    If d1 < DateSerial(yr, 1, 1) Then d1 = DateSerial(yr, 1, 1)
    d2 = DateSerial(yr, 12, 31)
    Set ws = Sh(TeamSheetName(lead))
    CreateJoiner = AppendTeamRows(ws, nm, d1, d2)
End Function

' ================================================================ BUTTONS ==
Public Sub AddJoiner()
    Dim nm As String, lead As String, grp As String, ok As Boolean, startD As Date, ramp As Boolean
    Dim n As Long, why As String
    nm = Ask("Full name of the NEW joiner (type it):", "Add joiner (1/5)")
    If nm = "" Then Exit Sub
    lead = ChooseFrom("Add joiner (2/5) - which team? (pick 'Not assigned' if no lead yet)", Sh("Teams").Range("A7:A26"))
    If lead = "" Then Exit Sub
    startD = AskDate("First working day:", "Add joiner (3/5)", ok)
    If Not ok Then Exit Sub
    ramp = Confirm("Is " & nm & " in the RAMPING programme (week-by-week targets)?", "Add joiner (4/5)")
    grp = ChooseFrom("Add joiner (5/5) - target group after ramp-up (normally 1 = Standard)", Sh("Base_Targets").Range("A7:A16"), 1)
    If grp = "" Then Exit Sub
    SpeedUp True
    n = CreateJoiner(nm, lead, grp, startD, ramp, "", why)
    SpeedUp False
    If n < 0 Then
        Tell "Could not add " & nm & ": " & why, "Add joiner", True
        Exit Sub
    End If
    Tell nm & " added to " & lead & " from " & Format(startD, "dd-mmm-yyyy") & "." & vbLf & n & " daily rows created on the '" & TeamSheetName(lead) & "' sheet." & _
         IIf(ramp, vbLf & "Started in " & FirstStage() & " on the Ramping tab.", "") & vbLf & "Click REFRESH ALL TEAMS to update the dashboards.", "Done"
End Sub

Public Sub AddRampBatch()
    Dim names As String, parts() As String, i As Long, nm As String, lead As String, grp As String
    Dim ok As Boolean, startD As Date, batch As String, n As Long, added As Long, skipped As String, why As String
    names = Ask("Type ALL the names in the new batch, separated by a semicolon ( ; )" & vbLf & "Example: Asha Rao; Ravi Patil; Meena Shah", "Add ramp batch (1/4)")
    If names = "" Then Exit Sub
    lead = ChooseFrom("Add ramp batch (2/4) - which team? (1 option is 'Not assigned (Ramping pool)')", Sh("Teams").Range("A7:A26"), PoolIndex())
    If lead = "" Then Exit Sub
    startD = AskDate("Batch start date:", "Add ramp batch (3/4)", ok)
    If Not ok Then Exit Sub
    grp = ChooseFrom("Add ramp batch (4/4) - target group after ramp-up (normally 1 = Standard)", Sh("Base_Targets").Range("A7:A16"), 1)
    If grp = "" Then Exit Sub
    batch = Format(startD, "mmm-yy") & " batch"
    parts = Split(names, ";")
    SpeedUp True
    For i = LBound(parts) To UBound(parts)
        nm = Trim$(parts(i))
        If Len(nm) > 0 Then
            why = ""
            n = CreateJoiner(nm, lead, grp, startD, True, batch, why)
            If n >= 0 Then
                added = added + 1
            Else
                skipped = skipped & nm & " (" & why & "); "
            End If
        End If
    Next i
    SpeedUp False
    If added = 0 Then
        Tell "Nobody was added: " & skipped, "Add ramp batch", True
        Exit Sub
    End If
    Tell added & " researcher(s) added to " & lead & " and started in " & FirstStage() & "." & _
         IIf(Len(skipped) > 0, vbLf & "NOT added: " & skipped, "") & vbLf & "Click REFRESH ALL TEAMS to update the dashboards.", "Done"
End Sub

Public Sub MoveUpRampWeek()
    Dim r As Long, w As Worksheet, cur As String, nxt As String, c As Range, found As Boolean
    Dim ok As Boolean, d As Date, ans As String
    r = PickEmployeeRow("Move up a ramp week")
    If r = 0 Then Exit Sub
    Set w = Sh("Roster")
    cur = CurrentRampStage(CStr(w.Cells(r, 2).Value))
    If cur = "" Or StrComp(cur, "Graduated", vbTextCompare) = 0 Then
        Tell w.Cells(r, 2).Value & " is not currently in the ramping programme.", "Move up a ramp week", True
        Exit Sub
    End If
    For Each c In Sh("Ramping").Range("F7:F16").Cells
        If found And Len(Trim$(CStr(c.Value))) > 0 Then
            nxt = Trim$(CStr(c.Value))
            Exit For
        End If
        If StrComp(Trim$(CStr(c.Value)), cur, vbTextCompare) = 0 Then found = True
    Next c
    If nxt = "" Then nxt = "Graduated"
    ans = UCase$(Ask(w.Cells(r, 2).Value & " is in " & cur & "." & vbLf & "Type YES to move to " & nxt & ", or type GRADUATE to finish ramping now.", "Move up a ramp week", "YES"))
    If ans = "GRADUATE" Then
        nxt = "Graduated"
    ElseIf ans <> "YES" And ans <> "Y" Then
        Exit Sub
    End If
    d = AskDate("Effective from which date?", "Move up a ramp week", ok)
    If Not ok Then Exit Sub
    If Not AppendRampRow(CStr(w.Cells(r, 2).Value), d, nxt) Then
        Tell "The ramp-progress table on Ramping is full (200 rows).", "Move up a ramp week", True
        Exit Sub
    End If
    Tell w.Cells(r, 2).Value & " is now " & nxt & " from " & Format(d, "dd-mmm-yyyy") & "." & IIf(nxt = "Graduated", vbLf & "They get the normal target from then on.", ""), "Done"
End Sub

Public Sub NewRampTarget()
    Dim w As Worksheet, stg As String, d As Date, ok As Boolean, v As String, r As Long
    Set w = Sh("Ramping")
    stg = ChooseFrom("Ramp target - which week?", w.Range("F7:F16"))
    If stg = "" Then Exit Sub
    d = AskDate("New target for '" & stg & "' applies FROM which date?", "Ramp target", ok)
    If Not ok Then Exit Sub
    v = Ask("Target PPD for '" & stg & "':", "Ramp target")
    If Not IsNumeric(v) Or v = "" Then
        Tell "Please enter a number.", "Ramp target", True
        Exit Sub
    End If
    If CDbl(v) <= 0 Then
        Tell "The target must be greater than 0.", "Ramp target", True
        Exit Sub
    End If
    r = FirstEmptyRow(w, 1, 7, 46)
    If r = 0 Then
        Tell "The stage-target table is full.", "Ramp target", True
        Exit Sub
    End If
    w.Cells(r, 1).Value = d
    w.Cells(r, 1).NumberFormat = "dd-mmm-yyyy"
    w.Cells(r, 2).Value = stg
    w.Cells(r, 3).Value = CDbl(v)
    w.Cells(r, 4).Value = "Added via button on " & Format(Date, "dd-mmm-yyyy")
    Tell "'" & stg & "' target becomes " & v & " from " & Format(d, "dd-mmm-yyyy") & ".", "Done"
End Sub

Public Sub RemoveLeaver()
    Dim r As Long, ok As Boolean, d As Date, w As Worksheet
    r = PickEmployeeRow("Remove leaver")
    If r = 0 Then Exit Sub
    Set w = Sh("Roster")
    d = AskDate("Last working day for " & w.Cells(r, 2).Value & ":", "Remove leaver", ok)
    If Not ok Then Exit Sub
    If Len(CStr(w.Cells(r, 5).Value)) > 0 Then
        If d < CDate(w.Cells(r, 5).Value) Then
            Tell "That is before their start date.", "Remove leaver", True
            Exit Sub
        End If
    End If
    If Not Confirm("Set the last day of " & w.Cells(r, 2).Value & " to " & Format(d, "dd-mmm-yyyy") & "?" & vbLf & "Rows after this date drop out of all totals.", "Confirm") Then Exit Sub
    w.Cells(r, 6).Value = d
    w.Cells(r, 6).NumberFormat = "dd-mmm-yyyy"
    Tell w.Cells(r, 2).Value & " is excluded after " & Format(d, "dd-mmm-yyyy") & ".", "Done"
End Sub

Public Sub MoveTeam()
    Dim r As Long, r2 As Long, w As Worksheet, newLead As String, ok As Boolean, eff As Date, c As Long, n As Long, yr As Long
    r = PickEmployeeRow("Move to another team")
    If r = 0 Then Exit Sub
    Set w = Sh("Roster")
    newLead = ChooseFrom("Move team - NEW team for " & w.Cells(r, 2).Value, Sh("Teams").Range("A7:A26"))
    If newLead = "" Then Exit Sub
    If StrComp(newLead, CStr(w.Cells(r, 3).Value), vbTextCompare) = 0 Then
        Tell "They are already in that team.", "Move team", True
        Exit Sub
    End If
    If Not SheetExists(TeamSheetName(newLead)) Then
        Tell "There is no team sheet for '" & newLead & "'.", "Move team", True
        Exit Sub
    End If
    eff = AskDate("First day in the new team:", "Move team", ok)
    If Not ok Then Exit Sub
    If Len(CStr(w.Cells(r, 5).Value)) > 0 Then
        If eff <= CDate(w.Cells(r, 5).Value) Then
            Tell "The move date must be after their current start date.", "Move team", True
            Exit Sub
        End If
    End If
    r2 = FirstEmptyRow(w, 2, ROST_FIRST, ROST_LAST)
    If r2 = 0 Then
        Tell "The Roster is full (400 rows).", "Move team", True
        Exit Sub
    End If
    yr = CLng(Sh("Settings").Range("B3").Value)
    SpeedUp True
    n = AppendTeamRows(Sh(TeamSheetName(newLead)), CStr(w.Cells(r, 2).Value), eff, DateSerial(yr, 12, 31))
    For c = 1 To 11
        If c <> 7 Then w.Cells(r2, c).Value = w.Cells(r, c).Value
    Next c
    w.Cells(r2, 3).Value = newLead
    w.Cells(r2, 5).Value = eff
    w.Cells(r2, 5).NumberFormat = "dd-mmm-yyyy"
    w.Cells(r2, 6).ClearContents
    w.Cells(r, 6).Value = eff - 1
    w.Cells(r, 6).NumberFormat = "dd-mmm-yyyy"
    SpeedUp False
    Tell w.Cells(r, 2).Value & " moves to " & newLead & " from " & Format(eff, "dd-mmm-yyyy") & "." & vbLf & _
         n & " new rows on their new team sheet. History before that date stays with the old team." & vbLf & "Click REFRESH ALL TEAMS to update the dashboards.", "Done"
End Sub

Public Sub AddTeamLead()
    Dim nm As String, w As Worksheet, r As Long, sn As String, tpl As Worksheet, nw As Worksheet, anchor As Worksheet
    Dim i As Long, wasP As Boolean
    nm = Ask("Name of the new team lead:", "Add team lead")
    If nm = "" Then Exit Sub
    Set w = Sh("Teams")
    If IsLead(nm) Then
        Tell "'" & nm & "' is already a team lead.", "Add team lead", True
        Exit Sub
    End If
    sn = TeamSheetName(nm)
    If SheetExists(sn) Then
        Tell "A sheet called '" & sn & "' already exists.", "Add team lead", True
        Exit Sub
    End If
    If Not SheetExists("_Template") Then
        Tell "The hidden '_Template' sheet is missing.", "Add team lead", True
        Exit Sub
    End If
    r = FirstEmptyRow(w, 1, 7, 26)
    If r = 0 Then
        Tell "The Teams list is full (20).", "Add team lead", True
        Exit Sub
    End If
    Set anchor = Sh("Due_Diligence")
    For i = 7 To 26
        If Len(Trim$(CStr(w.Cells(i, 1).Value))) > 0 Then
            If SheetExists(TeamSheetName(Trim$(CStr(w.Cells(i, 1).Value)))) Then Set anchor = Sh(TeamSheetName(Trim$(CStr(w.Cells(i, 1).Value))))
        End If
    Next i
    Set tpl = Sh("_Template")
    SpeedUp True
    tpl.Visible = xlSheetVisible
    tpl.Copy After:=anchor
    tpl.Visible = xlSheetHidden
    Set nw = ThisWorkbook.Worksheets(anchor.Index + 1)
    nw.Name = sn
    nw.Visible = xlSheetVisible
    wasP = nw.ProtectContents
    Unprot nw
    nw.Range("A1").Value = nm & " - daily tracker"
    If wasP Then Prot nw
    w.Cells(r, 1).Value = nm
    w.Cells(r, 2).Value = "All Rounders"
    w.Cells(r, 3).Value = "Y"
    SpeedUp False
    Tell nm & " added with their own team tab '" & sn & "'." & vbLf & "Next: use Add Joiner or Move Team to put people in their team.", "Done"
End Sub

Public Sub NewWeightage()
    Dim w As Worksheet, lastR As Long, r As Long, d As Date, ok As Boolean, c As Long, col As String, v As String
    Dim k As Long, again As Boolean, i As Long
    Set w = Sh("Weightages")
    For i = 7 To 21
        If IsDate(w.Cells(i, 1).Value) Then lastR = i
    Next i
    If lastR = 0 Then
        Tell "Please type the first weightage row by hand.", "New weightage", True
        Exit Sub
    End If
    d = AskDate("New weightages apply FROM which date?" & vbLf & "(the latest row is dated " & Format(w.Cells(lastR, 1).Value, "dd-mmm-yyyy") & ")", "New weightage", ok)
    If Not ok Then Exit Sub
    If d < CDate(w.Cells(lastR, 1).Value) Then
        Tell "The date must be on or after the latest row (" & Format(w.Cells(lastR, 1).Value, "dd-mmm-yyyy") & ").", "New weightage", True
        Exit Sub
    End If
    If d > CDate(w.Cells(lastR, 1).Value) Then
        If lastR >= 21 Then
            Tell "The weightage table is full (15 versions). Clear an old row first.", "New weightage", True
            Exit Sub
        End If
        r = lastR + 1
        w.Cells(r, 1).Value = d
        w.Cells(r, 1).NumberFormat = "dd-mmm-yyyy"
        For c = 2 To 17
            w.Cells(r, c).Value = w.Cells(lastR, c).Value
        Next c
        w.Cells(r, 18).Value = "New version - added via button"
    Else
        r = lastR
    End If
    Do
        col = ChooseFrom("Which weight changed from " & Format(d, "dd-mmm-yyyy") & "?", w.Range("B6:Q6"))
        If col = "" Then Exit Do
        k = 0
        For c = 2 To 17
            If StrComp(Trim$(CStr(w.Cells(6, c).Value)), col, vbTextCompare) = 0 Then k = c
        Next c
        v = Ask("New weight for '" & col & "' (a number, e.g. 0.824):", "New weightage")
        If Not IsNumeric(v) Or v = "" Then
            Tell "Please enter a number.", "New weightage", True
        ElseIf CDbl(v) < 0 Then
            Tell "A weight cannot be negative.", "New weightage", True
        Else
            w.Cells(r, k).Value = CDbl(v)
            w.Cells(r, 18).Value = "Changed via button: " & col & " = " & v
            Tell col & " = " & v & " from " & Format(d, "dd-mmm-yyyy") & ". Earlier dates keep their old weights.", "Done"
        End If
        again = Confirm("Change another weight on the same date?", "New weightage")
    Loop While again
End Sub

Public Sub NewBaseTarget()
    Dim w As Worksheet, grp As String, d As Date, ok As Boolean, v As String, r As Long, i As Long
    Set w = Sh("Base_Targets")
    grp = ChooseFrom("Base target change - which group?", w.Range("A7:A16"))
    If grp = "" Then Exit Sub
    d = AskDate("New base target applies FROM which date?", "Base target change", ok)
    If Not ok Then Exit Sub
    v = Ask("New base target (PPD) for '" & grp & "':", "Base target change")
    If Not IsNumeric(v) Or v = "" Then
        Tell "Please enter a number.", "Base target change", True
        Exit Sub
    End If
    If CDbl(v) <= 0 Then
        Tell "The target must be greater than 0.", "Base target change", True
        Exit Sub
    End If
    For i = 7 To 46
        If StrComp(CStr(w.Cells(i, 5).Value), grp, vbTextCompare) = 0 And Len(CStr(w.Cells(i, 4).Value)) > 0 Then
            If CDate(w.Cells(i, 4).Value) = d Then
                Tell "A target for '" & grp & "' on that exact date already exists (row " & i & "). Edit that row instead.", "Base target change", True
                Exit Sub
            End If
        End If
    Next i
    r = FirstEmptyRow(w, 4, 7, 46)
    If r = 0 Then
        Tell "The target table is full.", "Base target change", True
        Exit Sub
    End If
    w.Cells(r, 4).Value = d
    w.Cells(r, 4).NumberFormat = "dd-mmm-yyyy"
    w.Cells(r, 5).Value = grp
    w.Cells(r, 6).Value = CDbl(v)
    w.Cells(r, 7).Value = "Added via button on " & Format(Date, "dd-mmm-yyyy")
    Tell "'" & grp & "' base target becomes " & v & " from " & Format(d, "dd-mmm-yyyy") & ". Earlier dates are unchanged.", "Done"
End Sub

' ---------------------------------------------------------------- consolidate
Public Sub RefreshAllTeams()
    Dim lg As Worksheet, ws As Worksheet, i As Long, lead As String, lastB As Long, oldLast As Long
    Dim outRow As Long, cnt As Long, nTeams As Long, missing As String, wasP As Boolean, v As Variant
    Set lg = Sh("All_Teams")
    wasP = lg.ProtectContents
    SpeedUp True
    Unprot lg
    oldLast = LastFilled(lg, 2)
    If oldLast >= LOG_FIRST Then lg.Range(lg.Cells(LOG_FIRST, 1), lg.Cells(oldLast, LOG_LASTCOL)).ClearContents
    outRow = LOG_FIRST
    For i = 7 To 26
        lead = Trim$(CStr(Sh("Teams").Cells(i, 1).Value))
        If Len(lead) > 0 Then
            If SheetExists(TeamSheetName(lead)) Then
                Set ws = Sh(TeamSheetName(lead))
                lastB = LastFilled(ws, 2)
                If lastB >= LOG_FIRST Then
                    cnt = lastB - LOG_FIRST + 1
                    v = ws.Range(ws.Cells(LOG_FIRST, 1), ws.Cells(lastB, LOG_LASTCOL)).Value
                    lg.Range(lg.Cells(outRow, 1), lg.Cells(outRow + cnt - 1, LOG_LASTCOL)).Value = v
                    outRow = outRow + cnt
                End If
                nTeams = nTeams + 1
            Else
                missing = missing & lead & ", "
            End If
        End If
    Next i
    If outRow > LOG_FIRST Then
        lg.Range(lg.Cells(LOG_FIRST, 1), lg.Cells(outRow - 1, 1)).NumberFormat = "dd-mmm-yy"
        lg.Range(lg.Cells(LOG_FIRST, 42), lg.Cells(outRow - 1, 42)).NumberFormat = "mmm-yy"
        lg.Range(lg.Cells(LOG_FIRST, 39), lg.Cells(outRow - 1, 39)).NumberFormat = "0%"
        lg.Range(lg.Cells(LOG_FIRST, 35), lg.Cells(outRow - 1, 35)).NumberFormat = "0.00"
        lg.Range(lg.Cells(LOG_FIRST, 37), lg.Cells(outRow - 1, 38)).NumberFormat = "0.00"
        lg.Range(lg.Cells(LOG_FIRST, 40), lg.Cells(outRow - 1, 40)).NumberFormat = "0.00"
    End If
    If wasP Then Prot lg
    Sh("Settings").Range("B12").Value = Date
    Sh("Settings").Range("B12").NumberFormat = "dd-mmm-yyyy"
    Sh("Settings").Range("B13").Value = Now
    Sh("Settings").Range("B13").NumberFormat = "dd-mmm-yyyy hh:mm"
    SpeedUp False
    Tell (outRow - LOG_FIRST) & " rows from " & nTeams & " team sheet(s) copied to All_Teams." & _
         IIf(Len(missing) > 0, vbLf & "No sheet found for: " & missing, "") & vbLf & "Dashboards are now up to date.", "Refresh done"
End Sub

' ---------------------------------------------------------------- upcoming batches (Batches tab, 3 tables of 11)
Public Sub OnboardBatch1()
    OnboardBatch 1
End Sub

Public Sub OnboardBatch2()
    OnboardBatch 2
End Sub

Public Sub OnboardBatch3()
    OnboardBatch 3
End Sub

Private Sub OnboardBatch(ByVal k As Long)
    Dim ws As Worksheet, b0 As Long, lead As String, grp As String, d As Date, i As Long, nm As String
    Dim names As String, cnt As Long, added As Long, skipped As String, why As String, n As Long, ttl As String
    ttl = "Onboard batch " & k
    If Not SheetExists("Batches") Then
        Tell "The Batches tab is missing.", ttl, True
        Exit Sub
    End If
    Set ws = Sh("Batches")
    b0 = 4 + (k - 1) * 19
    If Not IsDate(ws.Cells(b0 + 1, 2).Value) Then
        Tell "Please type the batch START DATE (yellow cell next to 'Start date') first.", ttl, True
        Exit Sub
    End If
    d = CDate(ws.Cells(b0 + 1, 2).Value)
    lead = Trim$(CStr(ws.Cells(b0 + 1, 4).Value))
    If Not IsLead(lead) Then
        Tell "The team '" & lead & "' is not on the Teams list. Pick one from the drop-down.", ttl, True
        Exit Sub
    End If
    grp = Trim$(CStr(ws.Cells(b0 + 1, 6).Value))
    If grp = "" Then grp = "Standard"
    For i = 1 To 11
        If Len(Trim$(CStr(ws.Cells(b0 + 3 + i, 2).Value))) > 0 Then cnt = cnt + 1
    Next i
    If cnt = 0 Then
        Tell "Type the names in the table first.", ttl, True
        Exit Sub
    End If
    If Not Confirm("Onboard " & cnt & " researcher(s) into '" & lead & "' starting " & Format(d, "dd-mmm-yyyy") & "?" & vbLf & "They start in " & FirstStage() & " on the Ramping tab.", ttl) Then Exit Sub
    SpeedUp True
    For i = 1 To 11
        nm = Trim$(CStr(ws.Cells(b0 + 3 + i, 2).Value))
        If Len(nm) > 0 Then
            why = ""
            n = CreateJoiner(nm, lead, grp, d, True, "Batch " & k, why)
            If n >= 0 Then
                added = added + 1
            Else
                skipped = skipped & nm & " (" & why & "); "
            End If
        End If
    Next i
    SpeedUp False
    Tell added & " researcher(s) onboarded from Batch " & k & "." & IIf(Len(skipped) > 0, vbLf & "NOT added: " & skipped, "") & vbLf & "Click REFRESH ALL TEAMS to update the dashboards.", "Done"
End Sub
