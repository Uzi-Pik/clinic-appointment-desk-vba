Attribute VB_Name = "ClinicChecks"
Option Explicit

Private Sub Expect(ByVal ok As Boolean, ByVal label As String)
    If Not ok Then Err.Raise vbObjectError + 650, "ClinicChecks", label
End Sub

Public Function RunClinicChecks() As String
    Dim d As Long, t As Long, id As String, id2 As String, out As String, a As Variant, w As Variant, k As Long
    Dim ap As Worksheet, audit As Worksheet, tabBookings As ListObject, seedCount As Long
    On Error GoTo Failed
    Set ap = ThisWorkbook.Worksheets("Appointments"): Set tabBookings = ap.ListObjects("tblAppointments")
    Set audit = ThisWorkbook.Worksheets("Audit"): seedCount = tabBookings.ListRows.Count
    Expect IsEmpty(Data("Audit", 5)), "check runner requires a fresh seed"
    Expect IsoDay("2026-09-07", d), "parse sample date"
    Expect Not IsoDay("2026-02-29", t), "reject rollover date"
    Expect IsoDay("2028-02-29", t), "allow leap day"
    Expect Not ClockMinute("24:00", t), "reject invalid hour"
    Expect ClockMinute("10:30", t), "parse time"
    Expect t = 630, "minute calculation"
    Expect Not Overlap(540, 570, 570, 600), "touching intervals do not overlap"
    Expect Overlap(540, 570, 569, 600), "one-minute intersection"
    Expect Len(ExplainSlot("P019", "DR01", "R1", "NEW", d, 630, "")) = 0, "visit ends exactly at blocked time"
    Expect ExplainSlot("P019", "DR01", "R1", "NEW", d, 631, "") Like "Time blocked:*", "provider block"
    Expect ExplainSlot("P019", "DR02", "R3", "PROC", d + 1, 570, "") Like "Time blocked:*", "room block"
    Expect ExplainSlot("P019", "DR01", "R1", "NEW", d, 545, "") Like "Provider overlaps*", "provider overlap"
    Expect ExplainSlot("P019", "DR02", "R1", "NEW", d, 540, "") Like "Provider overlaps*", "completed visit occupies historical slot"
    Expect ExplainSlot("P019", "DR02", "R1", "NEW", d, 560, "") Like "Room overlaps*", "room overlap with another provider"
    Expect ExplainSlot("P002", "DR02", "R3", "PROC", d, 570, "") Like "Patient overlaps*", "same patient / different provider and room"
    Expect ExplainSlot("P019", "DR01", "R1", "NEW", d, 705, "") Like "The visit does not fit*", "lunch boundary"
    Expect ExplainSlot("P019", "DR01", "R1", "PROC", d, 630, "") Like "That room*", "room capability"
    Expect Len(ExplainSlot("P019", "DR02", "R2", "NEW", d, 590, "")) = 0, "cancellation releases a slot"
    Expect Not TransitionAllowed("Checked in", "No-show"), "illegal status transition"

    Load frmDesk
    Expect frmDesk.Controls("lstSchedule").ListCount = 9, "native control has opening day rows"
    frmDesk.Controls("txtSearch").Value = "Patient 03"
    Expect frmDesk.Controls("lstSchedule").ListCount = 1, "search narrows native list"
    frmDesk.Controls("cboFilter").ListIndex = 2
    Expect frmDesk.Controls("lstSchedule").ListCount = 0, "provider filter combines with search"
    Unload frmDesk

    w = Data("Waitlist", 10): a = Data("Appointments", AWait): k = FindId(w, "W004")
    Expect WaitEligible(w, k, a, "DR01", d, 630, 650), "eligible waitlist request"
    Expect Not WaitEligible(w, k, a, "DR02", d, 630, 650), "preferred provider mismatch"
    out = PutBooking("", 0, "P022", "DR01", "R1", "FU", d, 630, "W004", id)
    Expect Len(out) = 0 And Len(id) > 0, "make waitlist booking: " & out
    a = Data("Appointments", AWait)
    Expect Not WaitEligible(w, k, a, "DR01", d, 630, 650), "waitlist request consumed"
    out = PutBooking(id, 3, "P022", "DR01", "R1", "FU", d, 587, "", id2)
    Expect out Like "The booking changed*", "stale form version rejected"
    out = PutBooking(id, 1, "P022", "DR01", "R1", "FU", d, 590, "", id2)
    Expect Len(out) = 0 And id = id2, "move at both adjacent boundaries: " & out
    out = PutStatus(id, 2, "Cancelled")
    Expect Len(out) = 0, "cancel at current version: " & out
    a = Data("Appointments", AWait)
    Expect WaitEligible(w, k, a, "DR01", d, 630, 650), "cancellation returns waitlist request"
    Expect UBound(Data("Audit", 5), 1) = 3, "only successful changes are logged"
    Expect tabBookings.ListRows.Count = seedCount + 1, "one appended row"

    audit.Protect
    out = PutBooking("", 0, "P023", "DR01", "R1", "FU", d, 630, "", id2)
    audit.Unprotect
    Expect Len(out) > 0 And Len(id2) = 0, "report a failed audit write"
    Expect tabBookings.ListRows.Count = seedCount + 1, "no partially inserted booking remains"
    Expect UBound(Data("Audit", 5), 1) = 3, "failed write added no event"
    tabBookings.ListRows(tabBookings.ListRows.Count).Delete
    audit.Range("A2:E4").ClearContents
    RunClinicChecks = "PASS: clinic integration checks"
    Exit Function
Failed:
    RunClinicChecks = "FAIL: " & Err.Description
    On Error Resume Next
    Unload frmDesk
    If Not audit Is Nothing Then audit.Unprotect
End Function
