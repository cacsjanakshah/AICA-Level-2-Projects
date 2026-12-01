WAGE CALCULATIOR - VERSION 3.0
================================
OFFLINE WINDOWS DESKTOP SOFTWARE (Python 3.10+, including Python 3.11.9)

INSTALLATION / UPDATE
---------------------
1. Extract the ZIP using Windows 'Extract All' (do not run from inside the ZIP).
2. Close any older copy of Wage Calculatior before opening this version.
3. For safety, backup %LOCALAPPDATA%\WageCalculatior\wages.db.
4. Double-click RUN_WAGE_CALCULATIOR.bat from the extracted folder.
5. Existing employee/attendance data continues in the same local database.
6. No extra Python packages, Excel installation, or network connection required.
   RUN_WAGE_CALCULATIOR.bat detects py -3.11 / py -3 / python.

NEW IN VERSION 3.0
------------------
* Excel (.xlsx) IMPORT: employee master, normal attendance, special rate attendance.
* Excel (.xlsx) EXPORT: employee master (all records), normal attendance (selected month),
  special attendance (selected month), monthly wage sheet (filtered).
* Excel templates built into the app under 'Excel Import / Export'.
* Monthly Payroll filters: month/year, department, and employee name or employee ID.
* Filtered monthly wage sheet PDF export (A4 landscape, multi-page).
* Filtering applies equally to on-screen totals and the Excel/PDF wage exports.
* Excel exports include styled headers, freeze pane, column filtering and numeric amounts.
* Each import validates every row and makes a local SQLite backup before committing.
* Excel import is atomic: if validation fails, no records are imported.

HOW TO IMPORT EMPLOYEE MASTER
-----------------------------
Excel Import / Export -> Employee Master Template -> fill -> Import Employee Master.
Columns: Employee ID | Employee Name | Department | Monthly Rate | Active
Leave Employee ID BLANK for new employees. To UPDATE employees, use their existing ID.
Use Yes/No for Active (blank means active).
Repeated imports with blank IDs CREATE additional employees, so use the ID for updates.

HOW TO IMPORT ATTENDANCE
------------------------
Import the employee master first, then the attendance.
Normal attendance columns:
 Employee ID | Employee Name | Date | In Time | Out Time | Break Minutes
Special attendance columns:
 Employee ID | Employee Name | Date | In Time | Out Time | Break Minutes |
 Special Hourly Rate | Remarks
Employee ID is preferred. If blank, employee NAME must uniquely match the master.
Date: 2026-11-12 or 12/11/2026 or a genuine Excel date cell.
Time: 0930 or 09:30; Excel time cells are also accepted.
Break: unpaid minutes; default 0.
Special Hourly Rate: rupees PER HOUR; special shift payments are in addition to regular pay.
Normal imports UPDATE existing Employee+Date entries (retain their original rate snapshot).
Identical special rows are SKIPPED on re-import, but distinct special rows may exist
on the same employee/date. Frozen-month attendance cannot be added or edited by import.
Attendance in a month becomes frozen on the 11th of the following month.
Bulk import of historical records in frozen months is intentionally blocked.

EXCEL EXPORT / PDF
------------------
Excel Import / Export -> choose reporting month and Export Employee Master / Regular /
Special Attendance as required. Employee Master exports all months and statuses.
Monthly Payroll -> choose month/year -> filter Department and Employee name/ID ->
Export Excel OR Export PDF. Only matching employees with recorded hours appear.
All payroll exports have regular pay, special pay, and total wages.
Month status is FINAL/FROZEN or PROVISIONAL/OPEN.

WAGE CALCULATIONS
-----------------
Normal wages = (monthly wage for working 1 hour per day * total regular hours) /
               number of calendar days in reporting month.
Special wages = special hourly rate * actual special hours.
Gross pay = normal wages + special wages.
Time entries support overnight shifts, unpaid breaks, and a calendar date picker.
Hours accept four-digit numeric input automatically formatted as HH:MM.

DATABASE / LIMITATIONS
----------------------
Windows database: %LOCALAPPDATA%\WageCalculatior\wages.db
Automated import backups are saved beside it as wages_backup_before_*.db.
The month-lock relies on the workstation's date, not a secure server clock.
The app is intended for one offline workstation; it has no audit-proof security,
password controls, or role-based access. A database administrator can modify SQLite.
Gross wage calculations exclude PF, ESI, overtime premium, leaves, TDS etc.
PDF uses built-in PDF fonts (non-Western-script employee names may be replaced).
For full fidelity of multilingual employee names, use Excel export.

OPTIONAL WINDOWS EXE
--------------------
Run BUILD_EXE.bat to install PyInstaller and build dist\WageCalculatior.exe.
An EXE is not precompiled in this ZIP. Database is unchanged when using the EXE.
