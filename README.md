# Clinic appointment desk

An Excel VBA demo for a receptionist working from one local workbook. The desk can find a patient in the day schedule, book or move a visit, check a patient in, and offer a free slot to someone on the waitlist. Every patient record is fictional. There are no contact details, clinical notes, or network calls.

![Start sheet with five daily booking counts and instructions](docs/workbook-preview.png)

> **Unsigned preview.** This preview's workbook formulas and portable scheduling rules were run in LibreOffice. The `.xlsm` was inspected for its embedded source and form. The UserForm, full save path and build script have not been run in desktop Excel on Windows.

## Try it

1. Download [Clinic-Desk.xlsm](Clinic-Desk.xlsm?raw=true) and open a local copy in desktop Excel for Windows. Review the VBA in `src` before allowing the macros for this workbook, and follow your organization's security rules. Excel for the web does not run this UserForm.
2. Open **Developer > Macros**, select **OpenClinicDesk**, and select **Run**. On a fresh copy you can first run **VerifyClinicDemo** to check the example rules and load the form without changing records. The calendar opens on **Monday, 7 September 2026**. Search `Patient 03` or filter by provider. Select a row to bring its current booking into the right panel.
3. Select **New booking**. Use **Demo Patient 22**, **Dr. Taylor (demo)**, **Consult 1**, and **Follow-up**. Try `10:15` to see a provider conflict. Then enter `10:30` and choose **Match waitlist to selected time**. The list shows people whose preferred time, doctor and appointment type fit. Select a request and confirm to book it.
4. Change the status to **Checked in**, then **Completed**. Each change adds an entry with a timestamp and a before/after view. Save the workbook to keep changes.

[Clinic-Desk-Preview.xlsx](Clinic-Desk-Preview.xlsx?raw=true) shows the sample week and source tables without macros. The [layout preview](docs/desk-layout.png) is a diagram based on the form definition, not a screenshot from Excel.

## Booking rules

- Appointments are stored as a date and whole minutes from midnight. A 09:00–09:30 visit can sit next to a 09:30 start. It cannot overlap a provider, room or patient already using that time. The full visit must fit in one shift and the room must support the visit type. Blocks can reserve either a provider or a room.
- The opening finder starts at the requested time, rounds up to the next five-minute mark if needed, and shows up to eight results that day. Results are suggestions. Saving checks the slot again.
- A waitlist match must fit the whole visit, not only its start. Order is desk priority, then oldest request, then request ID. Priority is a sample reception field, not medical triage. A request linked to a booking is removed from the suggestions until the booking is cancelled.
- Moving a visit keeps its booking ID, patient and history. A version check catches stale form selections. Cancelling releases the time; a completed or no-show visit stays in the calendar history.

## Source and checks

`src/ClinicStore.bas` contains the scheduling and save rules. `src/frmDesk.code.txt` is the UserForm code behind; `src/form-layout.csv` defines the native controls. The Windows builder recreates the workbook and can run the checks in `tests/ClinicChecks.bas`. See [build and verification](docs/build-and-verification.md).

Use fictional data only. This is not a patient-record system. It has no shared-edit locking, role-based access, automated reminders, or tamper-proof audit log. Use the form, not direct edits to the tables, to exercise the checks. Keep one local copy per tester.
