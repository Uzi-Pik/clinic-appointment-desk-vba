"""Run the unmodified slot rules in LibreOffice Basic with a Calc-backed data adapter.

For Linux with LibreOffice, its Python UNO binding and openpyxl-free system Python:
  /usr/bin/python3 tests/check_calc.py
This exercises portable booking rules and workbook formulas, not Excel COM or MSForms.
"""
import re
import subprocess
import tempfile
import time
import uuid
from pathlib import Path
import uno
from com.sun.star.beans import PropertyValue
from com.sun.star.connection import NoConnectException

root = Path(__file__).resolve().parents[1]
source = (root / 'src/ClinicStore.bas').read_text()
functions = ('FindId', 'AsciiDigits', 'IsoDay', 'ClockMinute', 'ClockLabel', 'UsesSlot', 'Overlap',
             'GetEnd', 'VisitEnd', 'ExplainSlot', 'RuleSlot', 'NextBookingId', 'TransitionAllowed', 'WaitEligible', 'RanksBefore')
parts = [re.search(r'^Public Enum BookingColumn.*?^End Enum', source, re.M | re.S).group(),
         re.search(r'^Public Type DeskSnapshot.*?^End Type', source, re.M | re.S).group(),
         re.search(r'^Public Sub ReadSnapshot.*?^End Sub', source, re.M | re.S).group()]
parts += [re.search(fr'^Public Function {name}\(.*?^End Function', source, re.M | re.S).group()
          for name in functions]

adapter = '''
Private Function Data(ByVal name As String, ByVal width As Long) As Variant
    Dim sh As Object, cur As Object, rows As Variant, row As Variant, result As Variant, n As Long, i As Long, j As Long
    sh = ThisComponent.Sheets.getByName(name)
    cur = sh.createCursor()
    cur.gotoEndOfUsedArea(False)
    n = cur.RangeAddress.EndRow
    If n = 0 Then Exit Function
    rows = sh.getCellRangeByPosition(0, 1, width-1, n).getDataArray()
    ReDim result(1 To n, 1 To width)
    For i = 1 To n
        row = rows(i-1)
        For j = 1 To width
            result(i, j) = row(j-1)
        Next j
    Next i
    Data = result
End Function

Public Function Exercise() As String
    Dim d As Long, t As Long, w As Variant, a As Variant, k As Long, result As String, stage As String, good As Boolean
    On Error GoTo ReportError
    stage = "dates"
    If Not IsoDay("2026-09-07", d) Then result = result & " date"
    If IsoDay("2026-02-29", t) Then result = result & " invalid-date"
    If Not IsoDay("2028-02-29", t) Then result = result & " leap-date"
    stage = "clock"
    good = ClockMinute("10:30", t)
    stage = "clock assertions"
    If Not good Or t <> 630 Then result = result & " time"
    stage = "invalid clock"
    If ClockMinute("24:00", t) Then result = result & " invalid-time"
    stage = "clock display"
    If ClockLabel(630) <> "10:30" Then result = result & " clock-label"
    stage = "overlap"
    If Overlap(540, 570, 570, 590) Then result = result & " adjacent"
    If Not Overlap(540, 570, 569, 590) Then result = result & " intersect"
    stage = "load patients"
    a = Data("Patients", 2)
    stage = "find patient"
    k = FindId(a, "P019")
    stage = "slot rules"
    If ExplainSlot("P019", "DR01", "R1", "NEW", d, 630, "") <> "" Then result = result & " edge"
    If Left$(ExplainSlot("P019", "DR01", "R1", "NEW", d, 631, ""), 12) <> "Time blocked" Then result = result & " provider-block"
    If Left$(ExplainSlot("P019", "DR02", "R3", "PROC", d+1, 570, ""), 12) <> "Time blocked" Then result = result & " room-block"
    If Left$(ExplainSlot("P019", "DR01", "R1", "NEW", d, 545, ""), 17) <> "Provider overlaps" Then result = result & " provider-overlap"
    If Left$(ExplainSlot("P019", "DR02", "R1", "NEW", d, 560, ""), 13) <> "Room overlaps" Then result = result & " room-overlap"
    If Left$(ExplainSlot("P002", "DR02", "R3", "PROC", d, 570, ""), 16) <> "Patient overlaps" Then result = result & " patient-overlap"
    If Left$(ExplainSlot("P019", "DR01", "R1", "NEW", d, 705, ""), 22) <> "The visit does not fit" Then result = result & " lunch"
    If Left$(ExplainSlot("P019", "DR01", "R1", "PROC", d, 630, ""), 9) <> "That room" Then result = result & " room-capability"
    If ExplainSlot("P019", "DR02", "R2", "NEW", d, 590, "") <> "" Then result = result & " cancellation"
    If ExplainSlot("P001", "DR01", "R1", "NEW", d, 540, "A000001") <> "" Then result = result & " exclude-moving-row"
    If TransitionAllowed("Checked in", "No-show") Or Not TransitionAllowed("Booked", "Cancelled") Then result = result & " transition"
    stage = "waitlist"
    a = Data("Appointments", AWait): w = Data("Waitlist", 10): k = FindId(w, "W004")
    If NextBookingId(a) <> "A000020" Then result = result & " booking-id"
    If Not WaitEligible(w, k, a, "DR01", d, 630, 650) Then result = result & " wait-fit"
    If WaitEligible(w, k, a, "DR02", d, 630, 650) Then result = result & " wait-provider"
    If WaitEligible(w, k, a, "DR01", d, 700, 721) Then result = result & " wait-window"
    If Not RanksBefore(w, 4, 1) Then result = result & " wait-priority"
    If Not RanksBefore(w, 2, 4) Then result = result & " wait-oldest"
    w(2, 10) = w(4, 10)
    If Not RanksBefore(w, 2, 4) Then result = result & " wait-stable-id"
    a(1, AWait) = "W004"
    If WaitEligible(w, k, a, "DR01", d, 630, 650) Then result = result & " wait-consumed"
    a(1, AStatus) = "Cancelled"
    If Not WaitEligible(w, k, a, "DR01", d, 630, 650) Then result = result & " wait-restored"
    If result = "" Then result = "PASS: portable VBA rule checks"
    Exercise = result
    Exit Function
ReportError:
    Exercise = "Basic runtime error in " & stage & " " & Err & ": " & Error$
End Function
'''

def prop(name, value):
    item = PropertyValue()
    item.Name, item.Value = name, value
    return item

with tempfile.TemporaryDirectory(prefix='clinic-lo-') as folder:
    socket = 'clinic_' + uuid.uuid4().hex
    loc = f'pipe,name={socket};urp;StarOffice.ComponentContext'
    p = subprocess.Popen(['libreoffice', '--headless', '--norestore', '--nodefault', '--nofirststartwizard',
                          '-env:UserInstallation=' + Path(folder).as_uri(), '--accept=' + loc])
    try:
        ctx = uno.getComponentContext()
        resolver = ctx.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver', ctx)
        for _ in range(60):
            try:
                remote = resolver.resolve('uno:' + loc)
                break
            except NoConnectException:
                time.sleep(.1)
        else:
            raise RuntimeError('LibreOffice listener did not start')
        desktop = remote.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', remote)
        doc = desktop.loadComponentFromURL((root / 'Clinic-Desk-Preview.xlsx').as_uri(), '_blank', 0, (prop('Hidden', True),))
        try:
            doc.calculateAll()
            start = doc.Sheets.getByName('Start')
            counts = tuple(start.getCellByPosition(i, 8).Value for i in range(1, 6))
            assert counts == (6, 5, 3, 1, 1), counts
            print('PASS: workbook formulas recomputed in LibreOffice', counts)
            if not doc.BasicLibraries.hasByName("Standard"):
                doc.BasicLibraries.createLibrary("Standard")
            doc.BasicLibraries.getByName('Standard').insertByName('RulesUnderTest',
                'Option VBASupport 1\nOption Explicit\n' + '\n\n'.join(parts) + adapter)
            script = doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.RulesUnderTest.Exercise?language=Basic&location=document')
            result = script.invoke((), (), ())[0]
            assert result == 'PASS: portable VBA rule checks', result
            print(result)
        finally:
            doc.setModified(False)
            doc.close(True)
    finally:
        p.terminate()
        p.wait(timeout=10)
