# ProgressFlow test report

Version 1.1.0, tested 2026-12-08. There was no earlier reviewed version of ProgressFlow, so this is a full review of the owner's August 2026 build (`/home/user/gsheet/ProgressFlow`, called "the owner's version" below). The weighted grade categories, the editable grade scale, the batched report writer, the `Recalculate Letter Grades` command, the sequential IDs and the formula-injection helper are the owner's work and were kept.

## How it was tested

| Layer | Command | What it covers | Result |
|---|---|---|---|
| Static checks | `npm run check` (also part of `npm test`) | Syntax, sidebar to server wiring, menu handlers, HTML file references, Apps Script API usage typechecked against `@types/google-apps-script`, manifest scopes, inline handlers, unescaped `innerHTML` | 0 errors, 0 warnings |
| Runtime smoke tests | `npm test` | The add-on loads, `onOpen` builds the menu in `AuthMode.NONE` and `FULL` with `createAddonMenu()`, `onInstall` works, every menu item runs on a sample spreadsheet, alone and one after another | pass |
| Unit tests | `npm test` (`test/progressflow.test.mjs`) | 19 tests, listed below | 19/19 pass |
| Browser tests | `npm run test:ui` | `ui.test.mjs`: renders the sidebar and the Settings dialog in headless Chromium with `google.script.run` wired to the real server code, fills fields and clicks every visible button on every tab. `progressflow-flows.test.mjs`: one scripted session with real data (below) | pass |
| The owner's checkers | `tools/*.js` from `/home/user/gsheet/tools`, run on the final `src/` | See "The owner's checkers" | clean |

Totals: `npm test` 33 tests, 33 pass, 0 fail; `npm run test:ui` 4 tests, 4 pass, 0 fail.

### Unit tests (`test/progressflow.test.mjs`)

1. The menu works in `AuthMode.NONE`; the sidebar renders; Settings opens as a modal dialog; the manifest asks for `drive.file`, `script.container.ui`, `spreadsheets.currentonly` and `userinfo.email` only (the email is used for "Recorded By") and has the time zone `Etc/UTC`.
2. **Initialize Student Tracker** creates the four sheets with the exact headers, a frozen header row, date formats and the attendance status dropdown, and no unused settings sheet; running it again changes nothing; a partly set up spreadsheet gets only the missing sheets; a user's own sheet with one of the names is refused and nothing is created.
3. Before setup every sidebar call (and the menu items) returns "not set up" with the next step and creates no sheets.
4. `addStudent` assigns `STU000000001`, keeps grade level and phone as text (leading zero kept), parses the enrollment date in the spreadsheet's time zone (Tokyo) and defaults it to today there, stores formula-looking text as text; missing names, invalid emails and an impossible date are rejected and add nothing.
5. `addAssignment` accepts only configured categories (any letter case, stored with the configured spelling), defaults points to 100 and weightage to 1, and rejects a blank name, zero points, a negative weightage and an impossible date.
6. `recordGrade` computes the percentage and letter grade, notes extra credit, rejects an unknown student or assignment, a missing, negative or non-numeric score, zero total points and a bad date, accepts a score of zero, and **recording the same student and assignment again corrects the mark instead of adding a second one**.
7. `recordAttendance` validates the status, date and tardiness, defaults the status to Present and the date to today, stores the signed-in user in Recorded By (blank when Google gives none), and **recording the same student and day again corrects that record**.
8. Reads for the sidebar contain no `Date` objects (checked for every read function), dates arrive as `yyyy-MM-dd` text (`yyyy-MM-dd HH:mm` with a time), the student list does not receive parent email, phone, address, emergency contact, special needs or notes, and empty sheets give empty lists.
9. Weighted grades: 80 at weight 20, 90 at 30 and 70 at 50 give 78; a category with no marks is left out and its weight shared (86 for 80/90 with the exam weight removed); an assignment's Weightage scales its points inside its category; marks without a configured category sit in Uncategorised at 0% and are reported; the weighted summary lists every student and a student without marks has no grade.
10. Grade categories and scale: validation messages (empty, duplicate names, negative or zero weights, bands that overlap or do not start at 0%, blank labels), weights scaled to 100%, bands sorted from the highest minimum, an unreadable saved scale falls back to the built-in one.
11. Class statistics: the class average is the mean of every student's overall (weighted) grade, tardy counts as attending, the at-risk count follows the threshold setting, the distribution counts students per grade label under the current scale (highest band first) and follows a changed scale; an empty class gives zeros.
12. Flag at-risk: the sheet lists the students below the threshold with their weighted average, grade and number of marks; names that look like formulas are stored as text; the sheet is rebuilt, not appended to; the menu item reports the outcome; a user's own "At-Risk Students" sheet is refused and kept.
13. Students whose marks all sit in 0% categories are counted as not assessed, not flagged.
14. Progress reports: an individual report is appended, the report for everyone rebuilds the sheet, the report shows class and school year, the weighted breakdown, the marks and attendance including Excused; formula-looking names are stored as text; unknown students, an empty roster and a user's own "Progress Reports" sheet give clear errors and leave the sheet alone; the menu item reports the outcome.
15. Recalculate Letter Grades asks first (declining changes nothing), relabels with the current scale and leaves rows without a percentage alone.
16. Settings: defaults, validation (threshold 1 to 100 whole number, length limits), partial save keeps the other values, the unused notification email, auto-generate and attendance-tracking keys are deleted.
17. Export: the column list flags the private columns; without confirmation nothing is written; declining the confirmation creates no file; confirming names the private columns still included, creates the *ProgressFlow Exports* folder and a private CSV in it with dates as `yyyy-MM-dd`, quotes escaped and excluded columns absent; excluding every column says so.
18. IDs are never reused after rows are deleted; marks and attendance share one Record ID counter.
19. Sheets written by the owner's version (dates in cells, stored percentages, `REC000000001` IDs, a *ProgressFlow Settings* sheet) are read correctly and numbering continues.

### Browser flow test (`test-ui/progressflow-flows.test.mjs`)

Setup from the overview; the Settings dialog saves categories (60/40, with Uncategorised added at 0%), threshold and class name; adding a student whose first name is `<img src=x onerror=...>` (shown as text, no script runs; grade level kept; special needs kept in the sheet); adding an assignment with a category from the settings; recording a mark (total points filled from the assignment) and correcting it (one mark in the sheet); recording attendance; the overview shows the class average 65%, attendance 100% (tardy counts), the at-risk banner and the distribution; **Flag At-Risk** writes the sheet; **View Progress** shows the weighted grade, the marks and the attendance summary and generates a report; **Generate All Reports**; the weighted summary; the export panel shows private columns unticked and the exported file does not contain the special needs note. No page errors, console errors or server errors.

### The owner's checkers

`/home/user/gsheet/tools` was copied to the scratch folder and run on the final `src/` (`wiring`, `smoke`, `ux`, `xss`, `honesty`, `callgraph`, `scopes`, `apisig`, `run`, `idtest`, `crud`, `formula`, `injection`, `undo`, `finance`, `logic`, `tz`, `locale`, `silent`, `stub`, `dead`, `addon`, `blast`, `preview`).

- All report 0 findings. `logic` (the weighted-grade invariants, 80/20, 90/30, 70/50 gives 78 and empty categories renormalised) holds: 2 of 2.
- `idtest` proves the three ID generators unique, including after deleting rows.
- `crud` reports `addStudent` as "THREW - Utilities.parseDate is not a function": that is a gap in the owner's checker's mock (`tools/gasmock.js` has no `Utilities.parseDate`); real Apps Script and this repository's mock both have it, and unit test 4 runs `addStudent` against the typed mock.
- `undo`, `finance`, `locale`, `preview` find nothing to exercise.

## Bugs found in the owner's version

There was no earlier reviewed version, so these are all new. File:line refer to `/home/user/gsheet/ProgressFlow`.

| # | Where | Symptom | Fix |
|---|---|---|---|
| 1 | `Code.gs:270-310`, `406-425`, `Sidebar.html` (every list) | `getAllStudents`, `getAllAssignments` and `getStudentGrades` returned sheet rows with `Date` objects (Enrollment Date, Due Date, Submission Date, Graded Date). `google.script.run` delivers `null` for them, so the Students, Assignments and Grades tabs and the student progress view stopped working as soon as one record had a date, which the Add Student form always sets. | Reads return plain values; dates are text in the spreadsheet's time zone. |
| 2 | `Code.gs:48-53` | **Settings** opened with `showSidebar`, replacing the main sidebar, and ignored the 400 px width. | Settings is a modal dialog (also reachable from the Overview). |
| 3 | `Code.gs:55-145`, `Code.gs:1708-1716` | `getOrCreateSheet` created empty sheets on every read, setup treated a one-row sheet as empty and wrote headers over it, setup created an unused "ProgressFlow Settings" sheet, and it showed blocking alerts when called from the sidebar (`:152`). | Reads require setup and say how to run it; only missing or empty sheets are set up; a foreign sheet is refused; no settings sheet. |
| 4 | `Code.gs:147-181`, `183-208` | No validation: blank names, invalid emails, impossible dates and non-numeric points were stored; `enrollmentDate \|\| new Date()` and the form's date string were written as typed (UTC and locale dependent); grade level and phone lost leading zeros. | Validation with clear messages; dates are midnight in the spreadsheet's time zone; grade level and phone stored as text. |
| 5 | `Code.gs:210-240` | `recordGrade` divided by `totalPoints` without checking it (0 gave `Infinity`, a blank gave `NaN`), accepted any student and assignment ID, and **recording a mark for the same student and assignment again added a second row**, so the mark counted twice in every category average (DEEP_AUDIT: "re-entering one silently double-counts"). Marks could not be corrected. | Validation; one mark per student and assignment: recording again corrects it. |
| 6 | `Code.gs:242-268` | `recordAttendance` accepted any status and any text as the date, and recording a day twice counted it twice in the attendance rate. | Validation; one record per student and day, corrected on a second entry. |
| 7 | `Code.gs:565`, `931`, `Sidebar.html:1375-1383` | The attendance rate counted a tardy student as not attending, and Excused absences were not reported anywhere. | Present and Tardy count as attending; the reports and the student view show Excused. |
| 8 | `Code.gs:868-950` | The "Class Average" was the mean of every single mark, while the at-risk list and the reports used each student's weighted overall grade, so the three disagreed. | The class average is the mean of every student's overall (weighted) grade; the overview says so. |
| 9 | `Code.gs:841-866`, `Sidebar.html:1015-1030` | The grade distribution counted marks by the Letter Grade stored when the mark was entered but was shown as "N students", and it went stale when the scale changed. | It counts students' overall grades under the current scale, highest band first. |
| 10 | `Code.gs:196`, `Sidebar.html` (assignment form) | The assignment's **Weightage** ("1.0 = normal weight") was stored and never used. | It scales the assignment's points inside its category average (1.0 gives the owner's formula, so 80/90/70 at 20/30/50 still gives 78). |
| 11 | `Code.gs:1657-1706`, `Settings.html` | Settings written and never read (DEEP_AUDIT theme 1): the notification email (default: the user's own address, so the manifest needed `userinfo.email` for settings), auto-generate reports and attendance tracking did nothing; class name and school year were saved and never shown. | The class name and school year appear on every report; the other three settings and their stored values were removed; threshold, class name and school year are validated. |
| 12 | `Code.gs:790-838`, `Sidebar.html:1555-1575` | **Generate All Reports** from the sidebar showed blocking alerts, the sidebar always said "All progress reports generated successfully!" even when it failed or there were no students, and the report sheet was cleared even if it was the user's own sheet. | The result is returned to the sidebar; a foreign "Progress Reports" sheet is refused; the menu item has its own alert. |
| 13 | `Code.gs:688-788` | **Flag At-Risk** cleared any sheet named "At-Risk Students" without asking. | A sheet that ProgressFlow did not write is refused. |
| 14 | `Code.gs:455-583`, `585-652`, `736-760` | Student names and other text written to report and at-risk sheets as typed: a name starting with `=` became a formula. | Text is written through `sanitizeCellValue_` (the owner's helper) everywhere. |
| 15 | `Code.gs:1719-1757`, `Sidebar.html:1633` | **Export Data** wrote every student's private details (parent email, phone, address, emergency contact, special needs, notes) and all marks and attendance to a CSV in the Drive root with full Drive access, exported dates as JavaScript date strings, and never showed the file link (audit: PII export). | Guarded export: choose columns, private ones unticked, confirmation naming them, private file in a *ProgressFlow Exports* folder, `drive.file` instead of `drive`, dates as `yyyy-MM-dd`. |
| 16 | `Code.gs:270-310` | The whole Students sheet, special needs and parent contacts included, was sent to the browser to show a list of names. | The list gets the non-private columns only. |
| 17 | `Sidebar.html:1555, 1579, 1633` | **Flag At-Risk**, **Generate All Reports** and **Export Data** used the global `event`. | Buttons are found by ID. |
| 18 | `Sidebar.html:1021-1100`, `1244-1300`, `1529-1545` | Several server calls had no failure handler, and a not-set-up spreadsheet only showed an error. | One server-call helper with a failure handler that shows the error; the sidebar shows a Set up card. |
| 19 | `Sidebar.html:1288-1294` | The total points of a chosen assignment were only filled in after visiting the Assignments tab (`currentAssignments` was empty otherwise). | The Grades tab loads the assignments it needs. |
| 20 | `Sidebar.html:1175, 1271, 1343` | Default dates came from `toISOString()` (UTC), so the date picker showed tomorrow or yesterday near midnight. | The default date is the browser's local date. |
| 21 | `Sidebar.html:1720-1730` | Messages (errors included) disappeared after 5 seconds. | Errors and warnings stay until dismissed. |
| 22 | `Sidebar.html:1042-1048`, `1735-1785` | After a search, `selectStudent` used the position in the unfiltered list to highlight a row of the filtered list, so the wrong student was highlighted. | The search and the list share the original indexes, and the highlight follows them. |
| 23 | `Code.gs:1620-1655` | ID generation was not under a lock, so two people recording at once could get the same ID. | A document lock around every change. |
| 24 | `appsscript.json` | The manifest requested full `drive` and `userinfo.email` for the export and for default settings, and the time zone `Africa/Lagos`. | `drive.file` (export folder only), `userinfo.email` only for Recorded By, time zone `Etc/UTC` (all dates use the spreadsheet's time zone). |

## Owner features kept

- Weighted grade categories (`getGradeCategories`, `saveGradeCategories`, the Uncategorised bucket, renormalising empty categories, scaling weights to 100%) and the Settings dialog sections for them.
- The editable grade scale (`getGradeScale`, `saveGradeScale`, free-text labels, optional grade points) and `Recalculate Letter Grades` with its confirmation.
- The weighted summary, the per-student breakdown with its notes, and the grading-basis messages on the Overview.
- Batched report writing (`buildStudentReportBlock_`, `writeReportBlocks_`) and the single indexed read of the sheets.
- Sequential `STU000000001` / `ASG000000001` / `REC000000001` IDs with the `PROGRESSFLOW_SEQ_*` counters, `sanitizeCellValue_`, `escapeHtml`, the `flagAtRiskStudentsFromMenu` wrapper.

Changed from the owner's version: see the bug table. Removed: the *Notification email*, *auto-generate reports* and *attendance tracking* settings (nothing used them), the empty *ProgressFlow Settings* sheet, the unused `getOrCreateSheet`, `getStudentAttendance`'s raw-row-only result (it now also returns the summary), and the `include` helper.

## Known limitations

- Everyone who can open the spreadsheet can read every column, including parent contacts and special needs. ProgressFlow keeps them out of the sidebar list, but the sheets themselves are not protected; share the spreadsheet only with people who should see student records, or keep sensitive details in a separate spreadsheet.
- Columns are read and written by position; keep the column order. Each sheet is recognized by its first header (*Student ID*, *Assignment ID*, *Record ID*).
- A student has one mark per assignment and one attendance record per day; to keep two marks for the same assignment, create a second assignment.
- A mark keeps the letter grade of the scale that was in force when it was recorded until you run **Recalculate Letter Grades**; the overview, reports and at-risk list always use the current scale.
- The report sheets (*Progress Reports*, *At-Risk Students*) are rebuilt; edits to them are lost, and **Generate All Reports** replaces reports added one by one.
- Percentages like "50%" written to the report sheet are turned into numbers by Google Sheets and shown as 50%.
- Student statuses other than Active are shown but not used in the figures; every student on the sheet counts.
- Exported CSV files contain whatever columns you choose; once the file is shared ProgressFlow can no longer protect it. Cells that start with `=`, `+`, `-` or `@` are not altered in the CSV.

## Manual checklist (real Google Sheets)

1. Install the test deployment and open a new spreadsheet: **Extensions > ProgressFlow** shows Open ProgressFlow, Initialize Student Tracker, Generate Progress Reports, Flag At-Risk Students, Recalculate Letter Grades, Settings. The consent screen lists the spreadsheet, the UI, "See your primary Google Account email address" and "See, edit, create and delete only the specific Google Drive files you use with this app".
2. Open the sidebar before setup: the Set up card appears and no sheet is created. Click **Set up ProgressFlow**: four sheets appear.
3. **Settings**: set categories (for example Homework 20, Quizzes 30, Exams 50) and a grade scale with your own labels, an at-risk threshold, class name and school year; save, close and reopen to check they were kept; check that weights that do not total 100 are scaled and reported.
4. Add a student with a grade level, a phone number starting with 0 and an enrollment date: the row appears once with the exact date; the phone keeps its leading zero and shows no apostrophe; the sidebar list shows no private details.
5. Add three assignments, one per category; the Category list offers exactly your categories.
6. Record marks; record one again for the same assignment: the message says "Corrected" and the sheet still has one row for it. The overall grade in **View Progress** matches a hand calculation.
7. Record attendance (Present, Tardy, Absent, Excused), then record the same day again: one record per day. The attendance rate counts Present and Tardy.
8. **Overview**: class average, attendance rate, at-risk count and the distribution match the sheets. **Flag At-Risk** writes the *At-Risk Students* sheet.
9. **Generate All Reports** and the individual report: the class name, school year, weighted breakdown and attendance appear; run it with a sheet of your own called *Progress Reports*: refused.
10. Edit the grade scale and run **Extensions > ProgressFlow > Recalculate Letter Grades**: confirm; the Letter Grade column changes; decline once and check nothing changes.
11. **Export Data**: private columns are unticked; tick one, confirm: a *ProgressFlow Exports* folder with a CSV appears in My Drive; check the file's sharing is restricted. Decline once: no file.
12. Set the spreadsheet's time zone (File > Settings) far from UTC and add a student enrolled on the 1st of a month: the sheet date shows the 1st (LIVE_TEST_FINDINGS time-zone item).
13. The sidebar and the Settings dialog fit without horizontal scrolling at 300 px.
14. Check the weighted grade as in LIVE_TEST_FINDINGS: marks of 80, 90 and 70 in categories weighted 20, 30 and 50 give 78%; a category with no marks yet is left out (not counted as 0).
