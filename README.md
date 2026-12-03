# FaceDesk classroom prototype

## Start on Windows in VS Code

Extract the ZIP. Use File → Open Folder and select the folder containing app.py. Choose Terminal → New Terminal (PowerShell). Run each line separately and continue after it succeeds.

    py -3.12 -m venv .venv
    .\.venv\Scripts\python.exe -m pip install -r requirements.txt
    .\.venv\Scripts\python.exe download_models.py
    .\.venv\Scripts\python.exe app.py

Internet is needed for the first install and model download. On later launches, run only the last line. To use VS Code's Run button, choose Python: Select Interpreter from the command palette and select .venv\Scripts\python.exe.

## Upgrade

Close FaceDesk and Excel. Extract the new ZIP to a temporary location. Copy app.py, records.py, schedule_editor.py and attendance_export.py (all four changed with the Late rule, exit warning and workbook sync) into your existing project folder next to FaceDesk.xlsx. Keep the workbook, models and virtual environment there. Existing profiles, schedules, explicit roster entries and historical ScanLog rows are retained. Use Add student to assign an ID and subject to a recognized existing face. New subject tabs receive new attendance entries; historical rows remain in ScanLog.

## Use FaceDesk

- Subjects opens the weekly schedule. Enter a subject name, tick its meeting days in the dropdown, choose a start and end time, and save. Select an existing schedule to edit it. Use New schedule to add a different time block. Each checked day in a block shares its hours. The end time is exclusive.
- Add student captures one live face. The form contains Subject, ID number and Name. A single active subject is selected using the computer's local clock. If none or several are active, choose manually. You can always override the dropdown. Select the same face and a different subject to add another enrollment.
- Start camera runs attendance. The same button stops the camera. Each successful scheduled check-in writes one record: Present up to 30 minutes after the class start, Late after that. Duplicate scans, spoof attempts and unknown faces do not add rows. A student already marked Absent (see Closing FaceDesk) is re-marked Present or Late by a later scan, based on the scan time.
- Under Subject records select a subject. Attendance lists saved check-ins, newest first. Enrolled students lists students even before they have attended. Right-click a student for profile edits or deletion. Excel sheets and records persist after restart. Removed schedules keep their subject's history available.
- For older files with multiple sections of a subject, enrollment choices distinguish sections. The records view combines those sections under the subject. Schedule rows with different times appear as separate editable blocks.

## Closing FaceDesk

If a class is running when you close the window and enrolled students have not checked in, a warning appears with two choices. Proceed marks every one of those students Absent for that class time, then exits. Exit without mark exits and records nothing. Closing the warning with its X cancels the exit. Students of a subject with no attendance workbook chosen are skipped. Closing with no running class, or when everyone has checked in, exits without a warning.

## Test before a classroom demonstration

Use a live volunteer, a phone photo, a printed ID, an unknown live face and a second scan of an enrolled student. Check both the on-screen message and whether the subject sheet gained a row. Liveness and identity scores depend on your webcam and lighting. Session thumbnails are kept in memory. The workbook stores biometric templates, so share it only with authorized operators.

## Automatic attendance files

In Subjects choose a subject, then Browse under Attendance workbook. Pick a new .xlsx filename, set the first reporting month and save the schedule. For an existing subject select its schedule and assign the file once. All weekly blocks for the same subject share that path. A new destination is populated with existing scans. FaceDesk keeps its internal database and automatically updates the chosen workbook after enrollment or an accepted attendance scan. The Attendance log tab includes all recorded scans, even outside the seven-month window. Status rules: Present up to 30 minutes after the start, Late after 30 minutes, Absent for a missed class or an exit-time mark. The Excel file is the source of truth. Monthly sheets only have columns for scheduled class days. On each update FaceDesk fills only empty cells, adds new students and adds or removes future class-day columns that have no marks. Marks you type or clear, names and IDs you edit, rows you add or delete, extra sheets, and every day before today are never overwritten. Schedule edits affect only today and later days without marks. Cell colours and widths are redrawn on update. Workbooks made by an earlier version keep their existing cells as yours. Close Excel while scanning. If writing fails, FaceDesk keeps the scan locally; close Excel or reconnect the folder and start the camera to retry. No CSV export step is required.

## Camera alerts

The highlighted banner stays in the live window. Unknown or ambiguous faces, a recognized student outside the active list, no active meeting, multiple faces and unsuccessful liveness checks produce warnings. Duplicate attendance is an informational message. With no face visible, YOLOX periodically checks the central scan area for common objects. A phone, bottle, book or laptop can trigger a warning. Object detection depends on lighting, placement and trained categories; a quiet empty view shows the waiting message. YOLOX is separate from the anti-spoofing model. A face visible on a screen still goes through the liveness check.

For an existing installation replace app.py, camera.py and download_models.py, then run the model downloader once before restarting.
