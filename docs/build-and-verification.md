# Build and verification

## Source map

| Item | Role |
| --- | --- |
| `Appointments` | Booking ID, patient, provider, room, visit type, day, minute positions, status, version and optional waitlist ID. |
| `Providers`, `Rooms`, `VisitTypes`, `Shifts`, `Blocks` | Scheduling reference data. Visit types own the duration and room requirement. |
| `Patients`, `Waitlist` | Synthetic patient labels and sample requests. No phone numbers, birth dates, or clinical notes. |
| `Audit` | Records actions taken through the form. It is an ordinary worksheet, not an access log or security control. |
| `ClinicStore.bas` | Checks appointments and writes the booking and event. It attempts to undo a partial write if an error occurs. A workbook or computer failure is not a recoverable transaction. |
| `frmDesk.code.txt`, `form-layout.csv` | UserForm events and a single control layout shared by both builders. |

## Windows desktop Excel

The supplied `.xlsm` is an unsigned preview. A project build does not require changing Excel's policy to enable all macros. To rebuild locally with the PowerShell script, desktop Excel must allow **Trust access to the VBA project object model** in **File > Options > Trust Center > Trust Center Settings > Macro Settings**. If company policy blocks the setting, do not work around it. The setting is for the build, not ordinary use. Turn it back off after building if you enabled it temporarily.

In Windows PowerShell, from the project directory:

```powershell
.\Build-ClinicDesk.ps1 -OutputPath .\Clinic-Desk-Local.xlsm
```

The script opens the `.xlsx` seed read-only, copies the sheets, imports the standard module and creates the form. With tests enabled (the default), it loads the UserForm and runs the scratch booking, move, cancellation, stale-selection and partial-write checks in the newly created workbook. It removes the test module and restores the seed rows before saving. `-SkipTests` builds only and is not a substitute for the smoke test below.

After a build, reopen the result in desktop Excel, open the VBA editor and use **Debug > Compile**. Run **VerifyClinicDemo** on the unchanged sample, then run **OpenClinicDesk** and follow the README scenario. Check that a booked slot appears on the correct day, a conflict adds no audit row, and a saved booking persists after closing and reopening the file. This is the outstanding Windows verification for the supplied preview. The PowerShell route was not executed during this preview build.

## Reproducible package without Excel

`tools/rebuild-packed.sh` runs a small generator against the pinned [xlflow source](https://github.com/harumiWeb/xlflow), using the public source checkout at commit `e01d6733cd94e39ef1fb433248d61a0525c93995`. You need Go 1.26.12 and Python 3. The script takes a path to that checkout and a new `.xlsm` path. The tool itself is not included. Packing checks the binary structure; it is not an Excel VBA compile or runtime test. [`xlflow`'s pack documentation](https://harumiweb.github.io/xlflow/commands/pack) describes that distinction.

```sh
bash tools/rebuild-packed.sh /path/to/xlflow ./Clinic-Desk-Rebuilt.xlsm
```

On Linux with LibreOffice and the Python UNO module:

```sh
/usr/bin/python3 tests/check_calc.py
```

The Calc test opens the actual seed workbook, recalculates the five daily counts and runs the unmodified portable VBA rule functions with a Calc-backed table reader. It covers boundaries, room capabilities, provider and room blocks, patient/provider/room collisions, shift gaps, waitlist filtering and ranking, and date/time validation. It does not exercise Excel's write API or MSForms.

For a package check with Python, install `openpyxl`, `olefile` and `oletools` and run `python tests/check_package.py`. This opens the zipped OOXML, checks worksheet-to-project identities and embedded control names, compares the extracted VBA source to `src`, and checks that the two workbooks have the same cell data and formulas.
