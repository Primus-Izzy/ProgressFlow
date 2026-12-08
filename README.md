# ProgressFlow

Student progress tracking for Google Sheets: record marks and attendance, see weighted overall grades under your own categories and grade scale, flag at-risk students and generate progress reports.

**Author:** [Isreal Oyarinde](https://github.com/Primus-Izzy) · **Repository:** https://github.com/Primus-Izzy/ProgressFlow · **Website:** https://primus-izzy.github.io/ProgressFlow/

## Features

- **Four sheets, one click**: setup creates *Students*, *Assignments*, *Grades* and *Attendance* with headers, date formats and an attendance status dropdown. Running setup again never overwrites a sheet; a sheet of the same name that ProgressFlow did not create is refused.
- **Students and assignments**: add students (name, grade level, class, contacts, special needs, notes, enrollment date) and assignments (subject, grade category, total points, due date, weightage) in the sidebar. IDs are sequential (`STU000000001`, `ASG000000001`) and never reused.
- **Marks**: record a score; ProgressFlow stores the percentage and the grade label. A student has one mark per assignment: recording it again corrects the mark instead of counting the assignment twice. A score above the total is accepted as extra credit and said so.
- **Weighted grades**: in Settings you define grade categories and weights (for example Homework 20%, Quizzes 30%, Exams 50%). A student's overall grade is the weighted average of their category averages. A category with no marks yet is left out and its weight shared by the others, and every overall grade says so. Marks on assignments without a matching category go into *Uncategorised* (0% unless you give it a weight). An assignment's *Weightage* (1.0 = normal) scales its points inside its category.
- **Your own grade scale**: any labels (A to F, 1 to 9, Distinction/Merit/Pass...), optional grade points; the scale must start at 0% and have no overlaps. **Recalculate Letter Grades** (menu) re-labels marks recorded under an earlier scale, after asking.
- **Attendance**: Present, Absent, Tardy or Excused, with tardiness, excuse and notes; one record per student and day (recording again corrects it). The attendance rate counts Present and Tardy as attending. *Recorded By* is your Google account's email address when Google provides it.
- **Overview**: class average (the mean of every student's overall grade), attendance rate, how many students are at risk, and how many students have each grade label.
- **At-risk list**: **Flag At-Risk** writes the students whose overall grade is below your threshold to the *At-Risk Students* sheet (rebuilt each time); students whose marks all sit in 0% categories are counted as not assessed instead.
- **Progress reports**: one student's report or everyone's, written to the *Progress Reports* sheet with the class name and school year, the marks, the weighted category breakdown and the attendance summary.
- **Guarded export**: you choose the columns first; email, parent email, phone, address, emergency contact, special needs, notes, comments and excuses are unticked by default. A confirmation names every private column still included, then ProgressFlow saves one CSV (students, marks and attendance) in a *ProgressFlow Exports* folder in your Drive and sets the file to private (and says so if it could not).
- **Private details stay out of the list**: the sidebar's student list does not receive contact details, special needs or notes.

Dates use the spreadsheet's time zone (File > Settings).

## Install

**Google Workspace Marketplace:** coming soon.

### Try it from source

**(a) Without any tools**

1. Create a new Google Sheets spreadsheet.
2. Open **Extensions > Apps Script**.
3. For each file in [`src/`](src/), create a file with the same name in the Apps Script editor and paste its contents: `Code.gs` (script file), and `Sidebar.html` and `Settings.html` (HTML files; enter the name without `.html`).
4. Open **Project Settings**, tick **Show "appsscript.json" manifest file in editor**, then replace the contents of `appsscript.json` with [`src/appsscript.json`](src/appsscript.json).
5. Save, then reload the spreadsheet. The ProgressFlow menu appears under **Extensions**.

**(b) With clasp**

```bash
npm install
npm run deploy -- login     # sign in to Google once
npm run deploy -- setup     # creates the Apps Script project and .clasp.json
npm run deploy -- push      # uploads src/
```

Then, in the Apps Script editor (`npm run deploy -- open`), choose **Deploy > Test deployments > Install** and open a spreadsheet to try it.

## Usage

1. **Extensions > ProgressFlow > Initialize Student Tracker** creates the four sheets. (The sidebar also offers a **Set up ProgressFlow** button.)
2. **Extensions > ProgressFlow > Settings**: set the grade categories and weights, the grade scale, the at-risk threshold (default 70%), the class name and the school year.
3. **Extensions > ProgressFlow > Open ProgressFlow**. On **Students**, click **Add Student**; on **Assignments**, **Add Assignment** and pick a category.
4. On **Grades**, choose a student and an assignment (the total points are filled in), enter the score and click **Record Grade**. Recording the same pair again corrects the mark.
5. On **Attendance**, choose a student, a date and a status, then **Record Attendance**.
6. **Overview** shows the class figures; **Flag At-Risk** fills the *At-Risk Students* sheet. On **Students**, click a student and **View Progress** for their weighted grade, marks and attendance.
7. **Reports**: **Generate All Reports** (or **Extensions > ProgressFlow > Generate Progress Reports**) rebuilds the *Progress Reports* sheet; choose a student for one report; **Weighted Grade Summary** lists everyone's overall grade; **Export Data** exports chosen columns as a private CSV.
8. After changing the grade scale, run **Extensions > ProgressFlow > Recalculate Letter Grades** to re-label marks recorded under the old one.

You can also type records straight into the sheets. Keep the column order, give each row a unique ID, and note that phone numbers and grade levels typed into the sheet lose a leading zero unless you format those columns as plain text first.

## Permissions

| Scope | Why |
|---|---|
| `https://www.googleapis.com/auth/spreadsheets.currentonly` | Create and update the Students, Assignments, Grades, Attendance, Progress Reports and At-Risk Students sheets in the spreadsheet where you use the add-on, and read them for the sidebar. It cannot open any other file. |
| `https://www.googleapis.com/auth/script.container.ui` | Show the ProgressFlow menu, the sidebar, the Settings dialog and result messages inside Google Sheets. |
| `https://www.googleapis.com/auth/drive.file` | Create the *ProgressFlow Exports* folder and the CSV files you export in it. It only reaches files ProgressFlow itself created, not the rest of your Drive. |
| `https://www.googleapis.com/auth/userinfo.email` | Read your own email address for the *Recorded By* column of attendance records. It is not sent anywhere. |

ProgressFlow does not ask for access to Gmail or to your whole Drive.

## Privacy

ProgressFlow reads and writes only the spreadsheet you use it in. Student records, including any private details you enter (parent email, phone, address, emergency contact, special needs, notes), stay in that spreadsheet in your Google account, and anyone you share the spreadsheet with can see them; share it only with people who should see student records. Settings, the grade categories and scale and the last ID numbers handed out are stored in the spreadsheet's document properties. The export copies the columns you choose into a file in a *ProgressFlow Exports* folder in your Drive, private to you; anyone you share that file with can read it. ProgressFlow sends no email, calls no external service, and does not collect, share or sell any data.

## Development

```bash
npm install
npm test          # static checks, runtime smoke tests and unit tests (node:test)
npm run test:ui   # browser tests in headless Chromium: generic click-through and a scripted session (needs: npx playwright install chromium)
npm run check     # readable static-check report
```

Layout:

- `src/` - the add-on: `Code.gs` (server), `Sidebar.html`, `Settings.html`, `appsscript.json`
- `test/` - unit tests (`progressflow.test.mjs`) plus the generic static and smoke tests
- `test-ui/` - generic browser test of the sidebar and dialog, and `progressflow-flows.test.mjs`, a scripted session with real data
- `tools/` - static checker, Apps Script mock runtime, UI harness and clasp deploy helper

See [TESTING.md](TESTING.md) for the test report and [CHANGELOG.md](CHANGELOG.md) for changes.

## Contributing

Issues and pull requests are welcome on GitHub: https://github.com/Primus-Izzy/ProgressFlow. Please run `npm test` and `npm run test:ui` before opening a pull request.

## License

MIT. See [LICENSE](LICENSE).
