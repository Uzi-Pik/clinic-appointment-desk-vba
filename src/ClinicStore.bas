Attribute VB_Name = "ClinicStore"
Option Explicit

Public Enum BookingColumn
    AId = 1
    APatient
    AProvider
    ARoom
    AVisit
    ADay
    AStart
    AEnd
    AStatus
    AVersion
    AWait
End Enum

Public Type DeskSnapshot
    Patients As Variant
    Providers As Variant
    Rooms As Variant
    VisitTypes As Variant
    Shifts As Variant
    Blocks As Variant
    Appointments As Variant
End Type

Public Sub ReadSnapshot(ByRef model As DeskSnapshot)
    model.Patients = Data("Patients", 2)
    model.Providers = Data("Providers", 2)
    model.Rooms = Data("Rooms", 3)
    model.VisitTypes = Data("VisitTypes", 4)
    model.Shifts = Data("Shifts", 4)
    model.Blocks = Data("Blocks", 7)
    model.Appointments = Data("Appointments", AWait)
End Sub

Public Function Data(ByVal sheetName As String, ByVal columns As Long) As Variant
    Dim s As Worksheet, n As Long
    Set s = ThisWorkbook.Worksheets(sheetName)
    n = s.Cells(s.Rows.Count, 1).End(xlUp).Row
    If n > 1 Then Data = s.Cells(2, 1).Resize(n - 1, columns).Value2
End Function

Public Function FindId(ByRef rows As Variant, ByVal id As String) As Long
    Dim i As Long
    If Len(id) = 0 Or IsEmpty(rows) Then Exit Function
    For i = LBound(rows, 1) To UBound(rows, 1)
        If StrComp(CStr(rows(i, 1)), id, vbTextCompare) = 0 Then
            FindId = i
            Exit Function
        End If
    Next
End Function

Public Function AsciiDigits(ByVal value As String) As Boolean
    Dim i As Long, n As Long
    If Len(value) = 0 Then Exit Function
    For i = 1 To Len(value)
        n = AscW(Mid$(value, i, 1))
        If n < 48 Or n > 57 Then Exit Function
    Next
    AsciiDigits = True
End Function

Public Function IsoDay(ByVal raw As String, ByRef result As Long) As Boolean
    Dim d As Date, y As Long
    On Error GoTo InvalidDate
    raw = Trim$(raw)
    If Len(raw) <> 10 Or Mid$(raw, 5, 1) <> "-" Or Mid$(raw, 8, 1) <> "-" Then Exit Function
    If Not AsciiDigits(Left$(raw, 4) & Mid$(raw, 6, 2) & Right$(raw, 2)) Then Exit Function
    y = CLng(Left$(raw, 4))
    If y < 2000 Or y > 2099 Then Exit Function
    d = DateSerial(y, CInt(Mid$(raw, 6, 2)), CInt(Right$(raw, 2)))
    If Format$(d, "yyyy-mm-dd") <> raw Then Exit Function
    result = CLng(d)
    IsoDay = True
    Exit Function
InvalidDate:
End Function

Public Function ClockMinute(ByVal raw As String, ByRef result As Long) As Boolean
    Dim hours As Long, mins As Long
    raw = Trim$(raw)
    If Len(raw) <> 5 Or Mid$(raw, 3, 1) <> ":" Then Exit Function
    If Not AsciiDigits(Left$(raw, 2) & Right$(raw, 2)) Then Exit Function
    hours = CLng(Left$(raw, 2)): mins = CLng(Right$(raw, 2))
    If hours > 23 Or mins > 59 Then Exit Function
    result = hours * 60 + mins
    ClockMinute = True
End Function

Public Function ClockLabel(ByVal tick As Long) As String
    ClockLabel = Format$(tick \ 60, "00") & ":" & Format$(tick Mod 60, "00")
End Function

Public Function UsesSlot(ByVal status As String) As Boolean
    UsesSlot = (status <> "Cancelled")
End Function

Public Function Overlap(ByVal lo As Long, ByVal hi As Long, ByVal otherLo As Long, ByVal otherHi As Long) As Boolean
    Overlap = lo < otherHi And otherLo < hi
End Function

Public Function GetEnd(ByVal visit As String, ByVal tick As Long) As Long
    Dim types As Variant
    types = Data("VisitTypes", 4)
    GetEnd = VisitEnd(types, visit, tick)
End Function

Public Function VisitEnd(ByRef types As Variant, ByVal visit As String, ByVal tick As Long) As Long
    Dim k As Long
    k = FindId(types, visit)
    If k > 0 Then VisitEnd = tick + CLng(types(k, 3))
End Function

Public Function ExplainSlot(ByVal patient As String, ByVal provider As String, ByVal room As String, _
                            ByVal visit As String, ByVal day As Long, ByVal tick As Long, _
                            ByVal ignoreId As String) As String
    Dim model As DeskSnapshot
    ReadSnapshot model
    ExplainSlot = RuleSlot(model, patient, provider, room, visit, day, tick, ignoreId)
End Function

Public Function RuleSlot(ByRef model As DeskSnapshot, ByVal patient As String, ByVal provider As String, _
                         ByVal room As String, ByVal visit As String, ByVal day As Long, ByVal tick As Long, _
                         ByVal ignoreId As String) As String
    Dim a As Variant, i As Long, j As Long, finish As Long, wd As Long, ok As Boolean, kind As String
    RuleSlot = "Select a patient, provider, room and visit type."
    a = model.Patients: If FindId(a, patient) = 0 Then Exit Function
    a = model.Providers: If FindId(a, provider) = 0 Then Exit Function
    a = model.Rooms: i = FindId(a, room): If i = 0 Then Exit Function
    kind = CStr(a(i, 3))
    a = model.VisitTypes: j = FindId(a, visit): If j = 0 Then Exit Function
    RuleSlot = "That room does not support the visit type."
    If CStr(a(j, 4)) <> kind Then Exit Function
    finish = tick + CLng(a(j, 3))
    RuleSlot = "The appointment must start and end on the same clinic day."
    If day < CLng(DateSerial(2000, 1, 1)) Or day > CLng(DateSerial(2099, 12, 31)) Then Exit Function
    If tick < 0 Or finish > 1440 Or finish <= tick Then Exit Function
    wd = Weekday(CDate(day), vbMonday)
    a = model.Shifts
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If a(i, 1) = provider And a(i, 2) = wd And a(i, 3) <= tick And finish <= a(i, 4) Then ok = True
        Next
    End If
    RuleSlot = "The visit does not fit inside one provider shift."
    If Not ok Then Exit Function
    a = model.Blocks
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If a(i, 2) = day And (a(i, 5) = provider Or a(i, 6) = room) Then
                If Overlap(tick, finish, CLng(a(i, 3)), CLng(a(i, 4))) Then
                    RuleSlot = "Time blocked: " & CStr(a(i, 7)) & "."
                    Exit Function
                End If
            End If
        Next
    End If
    a = model.Appointments
    If Not IsEmpty(a) Then
        For i = 1 To UBound(a, 1)
            If CLng(a(i, ADay)) = day And CStr(a(i, AId)) <> ignoreId And UsesSlot(CStr(a(i, AStatus))) Then
                If Overlap(tick, finish, CLng(a(i, AStart)), CLng(a(i, AEnd))) Then
                    If a(i, AProvider) = provider Then
                        RuleSlot = "Provider overlaps " & a(i, AId) & ".": Exit Function
                    ElseIf a(i, ARoom) = room Then
                        RuleSlot = "Room overlaps " & a(i, AId) & ".": Exit Function
                    ElseIf a(i, APatient) = patient Then
                        RuleSlot = "Patient overlaps " & a(i, AId) & ".": Exit Function
                    End If
                End If
            End If
        Next
    End If
    RuleSlot = ""
End Function

Public Function NextBookingId(ByRef rows As Variant) As String
    Dim i As Long, n As Long, v As Long, candidate As String
    If Not IsEmpty(rows) Then
        For i = 1 To UBound(rows, 1)
            candidate = CStr(rows(i, AId))
            If Len(candidate) = 7 And Left$(candidate, 1) = "A" And AsciiDigits(Mid$(candidate, 2)) Then
                v = CLng(Mid$(candidate, 2))
                If v > n Then n = v
            End If
        Next
    End If
    If n = 999999 Then Err.Raise vbObjectError + 302, , "No demo booking IDs remain."
    NextBookingId = "A" & Format$(n + 1, "000000")
End Function

Public Function TransitionAllowed(ByVal current As String, ByVal target As String) As Boolean
    Select Case current
        Case "Booked": TransitionAllowed = target = "Checked in" Or target = "Cancelled" Or target = "No-show"
        Case "Checked in": TransitionAllowed = target = "Completed"
    End Select
End Function

Public Function WaitEligible(ByRef waitRows As Variant, ByVal i As Long, ByRef a As Variant, _
                             ByVal provider As String, ByVal day As Long, ByVal tick As Long, ByVal finish As Long) As Boolean
    Dim j As Long
    If i < 1 Then Exit Function
    If waitRows(i, 4) <> "" And waitRows(i, 4) <> provider Then Exit Function
    If day < waitRows(i, 5) Or day > waitRows(i, 6) Then Exit Function
    If tick < waitRows(i, 7) Or finish > waitRows(i, 8) Then Exit Function
    If Not IsEmpty(a) Then
        For j = 1 To UBound(a, 1)
            If a(j, AWait) = waitRows(i, 1) And a(j, AStatus) <> "Cancelled" Then Exit Function
        Next
    End If
    WaitEligible = True
End Function

Public Function RanksBefore(ByRef w As Variant, ByVal a As Long, ByVal b As Long) As Boolean
    If w(a, 9) <> w(b, 9) Then
        RanksBefore = w(a, 9) > w(b, 9)
    ElseIf w(a, 10) <> w(b, 10) Then
        RanksBefore = w(a, 10) < w(b, 10)
    Else
        RanksBefore = StrComp(CStr(w(a, 1)), CStr(w(b, 1)), vbTextCompare) < 0
    End If
End Function

Private Function RowSnapshot(ByRef rowData As Variant) As String
    RowSnapshot = Format$(CDate(rowData(1, ADay)), "yyyy-mm-dd") & " " & ClockLabel(CLng(rowData(1, AStart))) & "-" & _
                  ClockLabel(CLng(rowData(1, AEnd))) & " | " & rowData(1, APatient) & " | " & rowData(1, AProvider) & _
                  "/" & rowData(1, ARoom) & " | " & rowData(1, AVisit) & " | " & rowData(1, AStatus) & " | v" & rowData(1, AVersion)
    If Len(CStr(rowData(1, AWait))) > 0 Then RowSnapshot = RowSnapshot & " | " & rowData(1, AWait)
End Function

Private Function WriteAndLog(ByVal i As Long, ByRef rowData As Variant, ByVal action As String) As String
    Dim bookings As Worksheet, log As Worksheet, lr As ListRow, target As Range, ar As Range, backup As Variant
    Dim eventData(1 To 1, 1 To 5) As Variant, errorText As String, undoBad As Boolean, attemptedData As Boolean, attemptedAudit As Boolean
    On Error GoTo RestoreRows
    If ThisWorkbook.ReadOnly Then WriteAndLog = "This workbook is read-only.": Exit Function
    Set bookings = ThisWorkbook.Worksheets("Appointments"): Set log = ThisWorkbook.Worksheets("Audit")
    If i = 0 Then
        Set lr = bookings.ListObjects("tblAppointments").ListRows.Add
        Set target = lr.Range
    Else
        Set target = bookings.Cells(i + 1, 1).Resize(1, AWait)
        backup = target.Value2
        eventData(1, 4) = RowSnapshot(backup)
    End If
    Set ar = log.Cells(log.Rows.Count, 1).End(xlUp).Offset(1, 0).Resize(1, 5)
    eventData(1, 1) = Now
    eventData(1, 2) = rowData(1, AId)
    eventData(1, 3) = action
    eventData(1, 5) = RowSnapshot(rowData)
    ar.Cells(1, 1).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    target.Cells(1, ADay).NumberFormat = "yyyy-mm-dd"
    attemptedData = True
    target.Value2 = rowData
    attemptedAudit = True
    ar.Value2 = eventData
    Exit Function
RestoreRows:
    errorText = Err.Description
    On Error Resume Next
    Err.Clear
    If attemptedAudit Then ar.ClearContents
    If Err.Number <> 0 Then undoBad = True: Err.Clear
    If Not lr Is Nothing Then
        lr.Delete
    ElseIf attemptedData And Not IsEmpty(backup) Then
        target.Value2 = backup
    End If
    If Err.Number <> 0 Then undoBad = True
    On Error GoTo 0
    If undoBad Then
        WriteAndLog = "Write failed; rollback could not be verified. Close without saving and inspect the workbook."
    Else
        WriteAndLog = "No change saved: " & errorText
    End If
End Function

Public Function PutBooking(ByVal id As String, ByVal version As Long, ByVal patient As String, _
                           ByVal provider As String, ByVal room As String, ByVal visit As String, _
                           ByVal day As Long, ByVal tick As Long, ByVal waitId As String, ByRef savedId As String) As String
    Dim a As Variant, wr As Variant, i As Long, k As Long, rowData As Variant, action As String
    ReDim rowData(1 To 1, 1 To AWait)
    a = Data("Appointments", AWait)
    i = FindId(a, id)
    savedId = vbNullString
    If Len(id) <> 0 Then
        PutBooking = "The booking changed. Refresh and select it again."
        If i = 0 Then Exit Function
        If a(i, AVersion) <> version Then Exit Function
        PutBooking = "Only a booked visit can be moved."
        If a(i, AStatus) <> "Booked" Then Exit Function
        PutBooking = "Moving a visit cannot change its patient. Cancel and book again instead."
        If a(i, APatient) <> patient Then Exit Function
        PutBooking = "The booking did not change."
        If a(i, AProvider) = provider And a(i, ARoom) = room And a(i, AVisit) = visit And a(i, ADay) = day And a(i, AStart) = tick Then Exit Function
        waitId = CStr(a(i, AWait)): action = "Reschedule"
    Else
        id = NextBookingId(a): version = 0: action = "Book"
        If Len(waitId) > 0 Then
            PutBooking = "The waitlist request no longer fits this opening. Refresh the shortlist."
            wr = Data("Waitlist", 10): k = FindId(wr, waitId)
            If k = 0 Then Exit Function
            If wr(k, 2) <> patient Or wr(k, 3) <> visit Then Exit Function
            If Not WaitEligible(wr, k, a, provider, day, tick, GetEnd(visit, tick)) Then Exit Function
            action = "Waitlist book"
        End If
    End If
    PutBooking = ExplainSlot(patient, provider, room, visit, day, tick, id)
    If Len(PutBooking) > 0 Then Exit Function
    rowData(1, AId) = id: rowData(1, APatient) = patient: rowData(1, AProvider) = provider: rowData(1, ARoom) = room
    rowData(1, AVisit) = visit: rowData(1, ADay) = day: rowData(1, AStart) = tick: rowData(1, AEnd) = GetEnd(visit, tick)
    rowData(1, AStatus) = "Booked": rowData(1, AVersion) = version + 1: rowData(1, AWait) = waitId
    PutBooking = WriteAndLog(i, rowData, action)
    If Len(PutBooking) = 0 Then savedId = id
End Function

Public Function PutStatus(ByVal id As String, ByVal version As Long, ByVal target As String) As String
    Dim a As Variant, i As Long, j As Long, rowData As Variant
    ReDim rowData(1 To 1, 1 To AWait)
    a = Data("Appointments", AWait): i = FindId(a, id)
    PutStatus = "The booking changed. Refresh and select it again."
    If i = 0 Then Exit Function
    If a(i, AVersion) <> version Then Exit Function
    PutStatus = "Cannot change " & a(i, AStatus) & " to " & target & "."
    If Not TransitionAllowed(CStr(a(i, AStatus)), target) Then Exit Function
    For j = 1 To AWait: rowData(1, j) = a(i, j): Next
    rowData(1, AStatus) = target: rowData(1, AVersion) = version + 1
    PutStatus = WriteAndLog(i, rowData, target)
End Function

Public Sub OpenClinicDesk()
    If ThisWorkbook.Date1904 Then
        MsgBox "This demo requires the Excel 1900 date system.", vbExclamation
        Exit Sub
    End If
    frmDesk.Show vbModal
End Sub

Public Sub VerifyClinicDemo()
    Dim day As Long, visibleRows As Long, feedback As String, loadedDesk As Boolean
    On Error GoTo Failed
    If Not IsoDay("2026-09-07", day) Then Err.Raise vbObjectError + 410, , "The example date did not parse."
    feedback = ExplainSlot("P022", "DR01", "R1", "FU", day, 615, "")
    If Left$(feedback, 17) <> "Provider overlaps" Then Err.Raise vbObjectError + 411, , "The expected provider conflict was not detected."
    feedback = ExplainSlot("P022", "DR01", "R1", "FU", day, 630, "")
    If Len(feedback) <> 0 Then Err.Raise vbObjectError + 412, , "The expected gap did not pass: " & feedback
    Load frmDesk
    loadedDesk = True
    visibleRows = frmDesk.Controls("lstSchedule").ListCount
    Unload frmDesk
    loadedDesk = False
    If visibleRows <> 9 Then Err.Raise vbObjectError + 413, , "The fresh seed should show nine rows on its first day."
    MsgBox "The fresh demo passed its slot and form checks. No records changed.", vbInformation
    Exit Sub
Failed:
    feedback = Err.Description
    On Error Resume Next
    If loadedDesk Then Unload frmDesk
    On Error GoTo 0
    MsgBox "Demo check did not pass: " & feedback, vbExclamation
End Sub
