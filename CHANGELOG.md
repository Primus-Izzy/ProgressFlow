# Changelog

## 1.1.0 - 2026-12-08

### Fixed

- The Students, Assignments and Grades tabs and the student progress view stopped working as soon as a record had a date (every student added from the sidebar has one): the server sent `Date` objects, which `google.script.run` turns into `null`. All data now reaches the sidebar as text and numbers.
- **Settings** in the menu replaced the main sidebar; it now opens as a dialog.
- Recording a mark for the same student and assignment again added a second row, so the assignment counted twice in the category average; recording attendance for the same day twice counted it twice. Both now correct the existing record.
- `recordGrade` divided by zero or blank total points, and marks, attendance and students were accepted with any text for IDs, dates and numbers. Input is validated with clear messages.
- Dates from the date pickers were saved as typed (UTC or locale dependent); they are now that day in the spreadsheet's time zone. Grade level and phone numbers lost leading zeros.
- The attendance rate counted tardy students as absent; Excused absences were not reported. Present and Tardy count as attending and the reports show Excused.
- The class average was the mean of every mark while the at-risk list and the reports used each student's weighted overall grade. The class average is now the mean of the students' overall grades.
- The grade distribution counted marks (by a stored label that went stale after a scale change) but was shown as "students". It now counts students' overall grades under the current scale.
- An assignment's *Weightage* was stored and never used; it now scales the assignment inside its category.
- Settings written and never read: the class name and school year now appear on every report; the notification email, auto-generate reports and attendance tracking settings did nothing and were removed.
- **Generate All Reports** from the sidebar always claimed success and showed blocking alerts; **Flag At-Risk** and the report writer cleared any sheet with their name. Results now come back to the sidebar, and a sheet that ProgressFlow did not write is refused.
- Student names written to report and at-risk sheets could become formulas; text is now stored as text.
- Reads created empty sheets when ProgressFlow was not set up, and setup could write headers over a one-row sheet and created an unused settings sheet. Reads now say how to set up.
- Buttons relied on the global `event`, several server calls had no failure handler, the total points of a chosen assignment were only filled after visiting the Assignments tab, default dates came from UTC, errors disappeared after 5 seconds, and the wrong student was highlighted after a search.
- ID generation had no lock, so simultaneous users could get the same ID.

### Added

- Weighted grade categories (Settings): overall grades are the weighted average of category averages, categories without marks are left out and said so, and marks without a category go to *Uncategorised*; a weighted summary and a per-student breakdown with notes.
- An editable grade scale with any labels and optional grade points, and **Recalculate Letter Grades** (menu) to re-label earlier marks after a scale change.
- The at-risk threshold setting is used by the Overview and the at-risk list; students whose marks are all in 0% categories are reported as not assessed.
- Sequential IDs (`STU000000001`, `ASG000000001`, `REC000000001`) that are never reused, instead of a prefix with three random digits that collided.
- Reports, the at-risk list and the statistics read each sheet once instead of once per student, and write in a few batched calls.
- A Set up card in the sidebar and a **Settings** button on the Overview.
- Correct-instead-of-duplicate behaviour for marks and attendance, with messages that say "Recorded" or "Corrected".
- The class name and school year on progress reports; an *Excused* count in reports and the student view.
- Guarded export: choose the columns (private ones unticked by default), confirm, and get a private CSV in a *ProgressFlow Exports* folder; dates are written as `yyyy-MM-dd`.
- Unit tests (`test/progressflow.test.mjs`), a scripted browser test, README, TESTING.md and marketplace listing data.

### Changed

- **Privacy:** the add-on no longer asks for full Google Drive access (`drive.file` for the export folder only). `userinfo.email` stays, but only for the *Recorded By* column of attendance. The sidebar's student list no longer receives parent contacts, phone, address, emergency contact, special needs or notes.
- **Export Data** no longer writes every student's private details to the Drive root; see Added.
- The manifest time zone is `Etc/UTC` (it was `Africa/Lagos`); every date is formatted in the spreadsheet's time zone.
- Settings is a modal dialog. Menu items that are also sidebar functions have their own menu wrappers that report the outcome.

### Removed

- The *Notification email*, *auto-generate reports* and *attendance tracking* settings, which nothing used (saving settings deletes the stored values), the unused *ProgressFlow Settings* sheet, and the unused `include` helper.

## 1.0.0

- Original release.
