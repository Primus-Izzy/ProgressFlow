// Unit tests for ProgressFlow's server code, run against the in-memory Apps Script mock.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { fileURLToPath } from 'node:url';
import { createAddonRuntime } from '../tools/gas-mock/index.mjs';

const SRC = fileURLToPath(new URL('../src/', import.meta.url));
const STUDENT_HEADERS = ['Student ID', 'First Name', 'Last Name', 'Email', 'Grade Level', 'Class/Section', 'Parent Email', 'Phone', 'Address',
  'Emergency Contact', 'Special Needs', 'Notes', 'Enrollment Date', 'Status'];
const ASSIGNMENT_HEADERS = ['Assignment ID', 'Assignment Name', 'Subject', 'Category', 'Total Points', 'Due Date', 'Description', 'Weightage', 'Created Date'];
const GRADE_HEADERS = ['Record ID', 'Student ID', 'Assignment ID', 'Score', 'Total Points', 'Percentage', 'Letter Grade', 'Submission Date', 'Late', 'Comments', 'Graded Date'];
const ATTENDANCE_HEADERS = ['Record ID', 'Student ID', 'Date', 'Status', 'Tardiness (minutes)', 'Excuse', 'Notes', 'Recorded By', 'Recorded Date'];
const SCALE = [{ label: 'A', min: 90, points: 4 }, { label: 'B', min: 80, points: 3 }, { label: 'C', min: 70, points: 2 }, { label: 'F', min: 0, points: 0 }];

function newRuntime(options = {}) {
  const rt = createAddonRuntime(SRC, { spreadsheet: { name: 'Class', sheets: { Sheet1: [['Notes']] } }, user: { email: 'teacher@school.example' }, ...options });
  assert.equal(rt.loadError, null);
  rt.open('FULL');
  return rt;
}

function setUp(options) {
  const rt = newRuntime(options);
  assert.equal(rt.callFromClient('setupStudentTracker').success, true);
  return rt;
}

const rows = (rt, name) => rt.values(name).slice(1);
const localDay = (date, timeZone) => new Intl.DateTimeFormat('en-CA', { timeZone, year: 'numeric', month: '2-digit', day: '2-digit' }).format(date);
const addStudent = (rt, data) => rt.callFromClient('addStudent', { firstName: 'Ada', lastName: 'Lovelace', ...data });
const addAssignment = (rt, data) => rt.callFromClient('addAssignment', { assignmentName: 'Quiz 1', totalPoints: 100, ...data });
const record = (rt, studentId, assignmentId, score, extra = {}) => rt.callFromClient('recordGrade', { studentId, assignmentId, score, ...extra });

function expectError(rt, fn, args, pattern) {
  const result = rt.callFromClient(fn, ...args);
  assert.equal(result.success, false, `${fn}(${JSON.stringify(args)}) should fail`);
  assert.match(result.message, pattern);
}

/** A class with weighted categories Homework 20 / Quizzes 30 / Exams 50 and one student with 80, 90 and 70. */
function weightedClass(options) {
  const rt = setUp(options);
  assert.equal(rt.callFromClient('saveGradeCategories', [
    { name: 'Homework', weight: 20 }, { name: 'Quizzes', weight: 30 }, { name: 'Exams', weight: 50 }]).success, true);
  assert.equal(rt.callFromClient('saveGradeScale', SCALE).success, true);
  const ada = addStudent(rt, {}).studentId;
  const hw = addAssignment(rt, { assignmentName: 'Homework 1', category: 'Homework' }).assignmentId;
  const quiz = addAssignment(rt, { assignmentName: 'Quiz 1', category: 'Quizzes' }).assignmentId;
  const exam = addAssignment(rt, { assignmentName: 'Exam 1', category: 'Exams' }).assignmentId;
  return { rt, ada, hw, quiz, exam };
}

test('menu works in AuthMode.NONE, the sidebar and Settings dialog render, and only the scopes the code needs are requested', () => {
  const rt = createAddonRuntime(SRC);
  const items = rt.open('NONE');
  assert.ok(rt.state.menus.at(-1).isAddon);
  assert.deepEqual(items.map(i => i.caption), ['Open ProgressFlow', 'Initialize Student Tracker', 'Generate Progress Reports', 'Flag At-Risk Students', 'Recalculate Letter Grades', 'Settings']);
  for (const item of items) assert.ok(rt.hasFunction(item.functionName), item.functionName);
  rt.open('FULL');
  rt.call('openSidebar');
  assert.equal(rt.lastUi().type, 'sidebar');
  assert.match(rt.lastUi().html, /function escapeHtml/);
  rt.call('openSettings');
  assert.deepEqual([rt.lastUi().type, rt.lastUi().file, rt.lastUi().title], ['modal', 'Settings', 'ProgressFlow Settings']);

  const manifest = JSON.parse(fs.readFileSync(new URL('../src/appsscript.json', import.meta.url), 'utf8'));
  assert.deepEqual(manifest.oauthScopes, [
    'https://www.googleapis.com/auth/drive.file',
    'https://www.googleapis.com/auth/script.container.ui',
    'https://www.googleapis.com/auth/spreadsheets.currentonly',
    'https://www.googleapis.com/auth/userinfo.email',
  ], 'drive.file instead of full Drive; the user email is only used for "Recorded By"');
  assert.equal(manifest.timeZone, 'Etc/UTC');
});

test('Initialize creates the four sheets with headers and formats; running it again changes nothing; a foreign sheet is refused', () => {
  const rt = newRuntime();
  rt.call('initializeStudentTracker');
  assert.match(rt.state.alerts.at(-1).prompt, /ProgressFlow is ready\. Created the Students, Assignments, Grades and Attendance sheets/);
  assert.deepEqual(rt.sheetNames(), ['Sheet1', 'Students', 'Assignments', 'Grades', 'Attendance'], 'no unused "ProgressFlow Settings" sheet');
  assert.deepEqual(rt.values('Students')[0], STUDENT_HEADERS);
  assert.deepEqual(rt.values('Assignments')[0], ASSIGNMENT_HEADERS);
  assert.deepEqual(rt.values('Grades')[0], GRADE_HEADERS);
  assert.deepEqual(rt.values('Attendance')[0], ATTENDANCE_HEADERS);
  const sheet = name => code => rt.eval(`SpreadsheetApp.getActiveSpreadsheet().getSheetByName(${JSON.stringify(name)}).${code}`);
  assert.equal(sheet('Students')('getFrozenRows()'), 1);
  assert.equal(sheet('Students')("getRange('M2').getNumberFormat()"), 'yyyy-mm-dd');
  assert.deepEqual([...sheet('Attendance')("getRange('D4').getDataValidation().getCriteriaValues()")[0]], ['Present', 'Absent', 'Tardy', 'Excused']);

  addStudent(rt, {});
  const before = ['Students', 'Assignments', 'Grades', 'Attendance'].map(name => rt.values(name));
  const again = rt.callFromClient('setupStudentTracker');
  assert.deepEqual(again.created, []);
  assert.match(again.message, /already set up in this spreadsheet; your data was not changed/);
  assert.deepEqual(['Students', 'Assignments', 'Grades', 'Attendance'].map(name => rt.values(name)), before);

  const partial = newRuntime({ spreadsheet: { sheets: { Students: [STUDENT_HEADERS, ['STU000000007', 'Old', 'Student']] } } });
  assert.deepEqual(partial.callFromClient('setupStudentTracker').created, ['Assignments', 'Grades', 'Attendance']);
  assert.equal(partial.values('Students')[1][1], 'Old', 'an existing sheet is left alone');

  const foreign = newRuntime({ spreadsheet: { sheets: { Grades: [['Name', 'Mark'], ['Bob', '5']] } } });
  expectError(foreign, 'setupStudentTracker', [], /already has a sheet named "Grades" that was not created by ProgressFlow/);
  assert.deepEqual(foreign.sheetNames(), ['Grades'], 'nothing is created next to a foreign sheet');
});

test('before setup every sidebar call explains how to set up, and nothing is created', () => {
  const rt = newRuntime();
  for (const [fn, args] of [['getAllStudents', []], ['getAllAssignments', []], ['getClassStatistics', []], ['getGradeDistribution', []], ['getStudentGrades', ['STU1']],
    ['getStudentAttendance', ['STU1']], ['getStudentGradeBreakdown', ['STU1']], ['getWeightedGradeSummary', []], ['addStudent', [{ firstName: 'A', lastName: 'B' }]],
    ['recordGrade', [{ studentId: 'x' }]], ['recordAttendance', [{ studentId: 'x' }]], ['flagAtRiskStudents', []], ['createAllProgressReports', []],
    ['generateStudentProgressReport', ['STU1']], ['getExportInfo', []]]) {
    const result = rt.callFromClient(fn, ...args);
    assert.equal(result.notSetUp, true, fn);
    assert.match(result.message, /Initialize Student Tracker/);
  }
  assert.deepEqual(rt.sheetNames(), ['Sheet1'], 'reads no longer create empty sheets');
  rt.call('generateAllProgressReports');
  assert.match(rt.state.alerts.at(-1).prompt, /not set up in this spreadsheet yet/);
  rt.call('flagAtRiskStudentsFromMenu');
  assert.match(rt.state.alerts.at(-1).prompt, /not set up in this spreadsheet yet/);
});

test('addStudent assigns sequential IDs, stores text, dates and phones safely, and validates input', () => {
  const tz = 'Asia/Tokyo';
  const rt = setUp({ timeZone: tz });
  const added = addStudent(rt, { email: 'ada@school.example', gradeLevel: '10', phone: '0123456789', enrollmentDate: '2025-09-01', specialNeeds: '=HYPERLINK("x")', notes: 'Likes maths', classSection: '10-A' });
  assert.deepEqual(added, { success: true, studentId: 'STU000000001', message: 'Ada Lovelace was added as STU000000001.' });
  const row = rows(rt, 'Students')[0];
  assert.equal(row[4], '10', 'grade level is kept as text');
  assert.equal(row[7], '0123456789', 'the leading zero of the phone number is kept');
  assert.equal(row[12].toISOString(), '2025-08-31T15:00:00.000Z', 'the enrollment date is midnight in Tokyo, not UTC');
  assert.equal(row[13], 'Active');
  assert.equal(row[10], '=HYPERLINK("x")', 'text that looks like a formula is stored as text');
  assert.equal(rt.formulas('Students').length, 0);
  assert.equal(addStudent(rt, { firstName: 'Grace', lastName: '=Hopper' }).studentId, 'STU000000002');
  assert.equal(localDay(rows(rt, 'Students')[1][12], tz), localDay(new Date(), tz), 'the enrollment date defaults to today in the spreadsheet time zone');
  assert.equal(rt.formulas('Students').length, 0);

  const invalid = [
    [{ firstName: ' ' }, /First name is required/],
    [{ lastName: '' }, /Last name is required/],
    [{ email: 'nope' }, /Email: "nope" is not a valid email address/],
    [{ parentEmail: 'a@b' }, /Parent email: "a@b" is not a valid email address/],
    [{ enrollmentDate: '2025-02-30' }, /Enrollment date must be a valid date/],
  ];
  for (const [input, message] of invalid) expectError(rt, 'addStudent', [{ firstName: 'X', lastName: 'Y', ...input }], message);
  assert.equal(rows(rt, 'Students').length, 2, 'invalid input adds nothing');
});

test('addAssignment checks the category against the configured ones and validates points, weightage and dates', () => {
  const tz = 'America/Chicago';
  const rt = setUp({ timeZone: tz });
  const added = addAssignment(rt, { subject: 'Math', dueDate: '2026-03-01', description: '=cmd', weightage: '2' });
  assert.deepEqual(added, { success: true, assignmentId: 'ASG000000001', message: '"Quiz 1" was added as ASG000000001.' });
  const row = rows(rt, 'Assignments')[0];
  assert.deepEqual([row[3], row[4], row[7]], ['', 100, 2]);
  assert.equal(localDay(row[5], tz), '2026-03-01');
  assert.equal(row[6], '=cmd');
  assert.equal(rt.formulas('Assignments').length, 0);

  expectError(rt, 'addAssignment', [{ assignmentName: 'Lab', category: 'Labs' }], /"Labs" is not one of the grade categories/);
  assert.equal(rt.callFromClient('saveGradeCategories', [{ name: 'Labs', weight: 100 }]).success, true);
  assert.equal(addAssignment(rt, { assignmentName: 'Lab', category: 'labs' }).success, true);
  assert.equal(rows(rt, 'Assignments')[1][3], 'Labs', 'the configured spelling is stored');
  const defaults = rt.callFromClient('addAssignment', { assignmentName: 'Defaults' });
  assert.equal(defaults.success, true);
  assert.deepEqual([rows(rt, 'Assignments')[2][4], rows(rt, 'Assignments')[2][7]], [100, 1], 'points default to 100 and weightage to 1');

  expectError(rt, 'addAssignment', [{ assignmentName: ' ' }], /Assignment name is required/);
  expectError(rt, 'addAssignment', [{ assignmentName: 'X', totalPoints: '0' }], /Total points must be a number of 0.01 or more/);
  expectError(rt, 'addAssignment', [{ assignmentName: 'X', weightage: '-1' }], /Weightage must be a number of 0.01 or more/);
  expectError(rt, 'addAssignment', [{ assignmentName: 'X', dueDate: '2026-13-01' }], /Due date must be a valid date/);
  assert.equal(rows(rt, 'Assignments').length, 3);
});

test('recordGrade computes the percentage and letter, validates input, and a second mark for the same assignment corrects the first', () => {
  const { rt, ada, hw, quiz } = weightedClass();
  const first = record(rt, ada, hw, '85', { totalPoints: '100', comments: '=oops', late: true, submissionDate: '2026-02-01' });
  assert.deepEqual([first.success, first.updated, first.percentage], [true, false, 85]);
  assert.match(first.message, /Recorded Ada Lovelace's mark for "Homework 1": 85\/100 \(85%, B\)\./);
  let row = rows(rt, 'Grades')[0];
  assert.deepEqual([row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[8], row[9]], ['REC000000001', ada, hw, 85, 100, 85, 'B', true, '=oops']);
  assert.equal(rt.formulas('Grades').length, 0);

  const corrected = record(rt, ada, hw, '95');
  assert.deepEqual([corrected.success, corrected.updated, corrected.recordId], [true, true, 'REC000000001']);
  assert.match(corrected.message, /Corrected Ada Lovelace's mark for "Homework 1": 95\/100 \(95%, A\)/);
  assert.equal(rows(rt, 'Grades').length, 1, 're-entering a mark does not count the assignment twice');
  row = rows(rt, 'Grades')[0];
  assert.deepEqual([row[3], row[5], row[6]], [95, 95, 'A']);
  assert.equal(rt.callFromClient('getStudentGradeBreakdown', ada).percentage, 95);

  assert.equal(record(rt, ada, quiz, '12', { totalPoints: '10' }).message.includes('extra credit'), true);
  expectError(rt, 'recordGrade', [{ assignmentId: hw, score: 5 }], /Choose a student/);
  expectError(rt, 'recordGrade', [{ studentId: 'STU000000404', assignmentId: hw, score: 5 }], /Student STU000000404 was not found/);
  expectError(rt, 'recordGrade', [{ studentId: ada, assignmentId: 'ASG404', score: 5 }], /Assignment ASG404 was not found/);
  expectError(rt, 'recordGrade', [{ studentId: ada, assignmentId: hw, score: '' }], /Score is required/);
  expectError(rt, 'recordGrade', [{ studentId: ada, assignmentId: hw, score: '-3' }], /Score must be a number of 0 or more/);
  expectError(rt, 'recordGrade', [{ studentId: ada, assignmentId: hw, score: 'abc' }], /Score must be a number/);
  expectError(rt, 'recordGrade', [{ studentId: ada, assignmentId: hw, score: 5, totalPoints: '0' }], /Total points must be a number of 0.01 or more/);
  expectError(rt, 'recordGrade', [{ studentId: ada, assignmentId: hw, score: 5, submissionDate: 'yesterday' }], /Submission date must be a valid date/);
  assert.equal(rows(rt, 'Grades').length, 2, 'invalid input adds nothing and changes nothing');
  assert.equal(record(rt, ada, hw, 0).success, true, 'a score of zero is a valid score');
  assert.equal(rows(rt, 'Grades')[0][3], 0);
});

test('recordAttendance validates the status and date, and a second record for the same day corrects the first', () => {
  const tz = 'Pacific/Auckland';
  const rt = setUp({ timeZone: tz });
  const ada = addStudent(rt, {}).studentId;
  const first = rt.callFromClient('recordAttendance', { studentId: ada, date: '2026-03-02', status: 'tardy', tardiness: '15', excuse: '=bus', notes: 'Bus late' });
  assert.deepEqual([first.success, first.updated], [true, false]);
  assert.match(first.message, /Recorded Ada Lovelace as Tardy on Mar 2, 2026\./);
  let row = rows(rt, 'Attendance')[0];
  assert.deepEqual([row[0], row[1], row[3], row[4], row[5], row[7]], ['REC000000001', ada, 'Tardy', 15, '=bus', 'teacher@school.example']);
  assert.equal(localDay(row[2], tz), '2026-03-02');
  assert.equal(rt.formulas('Attendance').length, 0);

  const corrected = rt.callFromClient('recordAttendance', { studentId: ada, date: '2026-03-02', status: 'Absent' });
  assert.deepEqual([corrected.updated, corrected.recordId], [true, 'REC000000001']);
  assert.equal(rows(rt, 'Attendance').length, 1, 'one record per student and day');
  row = rows(rt, 'Attendance')[0];
  assert.deepEqual([row[3], row[4]], ['Absent', 0]);
  assert.equal(rt.callFromClient('recordAttendance', { studentId: ada, date: '2026-03-03' }).message.includes('as Present'), true, 'status defaults to Present');
  assert.equal(localDay(rows(rt, 'Attendance')[1][2], tz), '2026-03-03');
  const today = rt.callFromClient('recordAttendance', { studentId: ada, status: 'Excused' });
  assert.equal(today.success, true, 'the date defaults to today');

  expectError(rt, 'recordAttendance', [{ studentId: ada, date: '2026-03-04', status: 'Sleeping' }], /Status must be one of: Present, Absent, Tardy, Excused/);
  expectError(rt, 'recordAttendance', [{ studentId: ada, date: '04/03/2026' }], /Date must be a valid date/);
  expectError(rt, 'recordAttendance', [{ studentId: ada, date: '2026-03-04', tardiness: '-5' }], /Tardiness \(minutes\) must be a number from 0 to 1440/);
  expectError(rt, 'recordAttendance', [{ date: '2026-03-04' }], /Choose a student/);
  expectError(rt, 'recordAttendance', [{ studentId: 'STU404', date: '2026-03-04' }], /Student STU404 was not found/);
  assert.equal(rows(rt, 'Attendance').length, 3);

  const anonymous = setUp({ user: { email: '' } });
  const id = addStudent(anonymous, {}).studentId;
  anonymous.callFromClient('recordAttendance', { studentId: id, date: '2026-03-02' });
  assert.equal(rows(anonymous, 'Attendance')[0][7], '', 'no email from Google leaves "Recorded By" blank');
});

test('reads for the sidebar contain no Date objects and no private student columns; empty sheets give empty lists', () => {
  const rt = setUp();
  assert.deepEqual(rt.callFromClient('getAllStudents').data, []);
  assert.deepEqual(rt.callFromClient('getAllAssignments').data, []);
  assert.equal(rt.callFromClient('getStudentGrades', 'STU1').grades.length, 0);
  assert.deepEqual(rt.callFromClient('getStudentAttendance', 'STU1').summary, { total: 0, present: 0, absent: 0, tardy: 0, excused: 0, attended: 0, rate: null });
  const ada = addStudent(rt, { parentEmail: 'parent@example.com', phone: '0123', address: '1 Main St', emergencyContact: 'Byron', specialNeeds: 'Dyslexia', notes: 'Private', enrollmentDate: '2025-09-01', gradeLevel: '5' }).studentId;
  const quiz = addAssignment(rt, { dueDate: '2026-03-01' }).assignmentId;
  record(rt, ada, quiz, 50, { submissionDate: '2026-02-27' });
  rt.callFromClient('recordAttendance', { studentId: ada, date: '2026-03-02' });
  for (const [fn, args] of [['getAllStudents', []], ['getAllAssignments', []], ['getStudentGrades', [ada]], ['getStudentAttendance', [ada]], ['getClassStatistics', []],
    ['getGradeDistribution', []], ['getStudentGradeBreakdown', [ada]], ['getWeightedGradeSummary', []], ['getGradeCategories', []], ['getGradeScale', []], ['getSettings', []]]) {
    assert.notEqual(rt.callFromClient(fn, ...args), null, `${fn}: google.script.run would deliver null for a Date`);
  }
  const [student] = rt.callFromClient('getAllStudents').data;
  assert.deepEqual([student[0], student[1], student[4], student[12], student[13]], [ada, 'Ada', '5', '2025-09-01', 'Active']);
  for (const index of [6, 7, 8, 9, 10, 11]) assert.equal(student[index], '', `${STUDENT_HEADERS[index]} is not sent to the sidebar`);
  assert.equal(rt.callFromClient('getAllAssignments').data[0][5], '2026-03-01');
  const grades = rt.callFromClient('getStudentGrades', ada);
  assert.equal(grades.grades[0][7], '2026-02-27');
  assert.equal(String(grades.grades[0][10]).length > 0, true, 'the graded timestamp reaches the sidebar as text');
  assert.equal(rt.callFromClient('getStudentAttendance', ada).attendance[0][2], '2026-03-02');
});

test('weighted grades: 80 at 20, 90 at 30 and 70 at 50 give 78; empty categories are renormalised away; weightage scales an assignment', () => {
  const { rt, ada, hw, quiz, exam } = weightedClass();
  record(rt, ada, hw, 80);
  record(rt, ada, quiz, 90);
  record(rt, ada, exam, 70);
  let breakdown = rt.callFromClient('getStudentGradeBreakdown', ada);
  assert.equal(breakdown.percentage, 78);
  assert.deepEqual([breakdown.label, breakdown.gradePoint, breakdown.markCount], ['C', 2, 3]);
  assert.deepEqual(breakdown.categories.map(c => [c.name, c.average, c.effectiveWeight]), [['Homework', 80, 20], ['Quizzes', 90, 30], ['Exams', 70, 50], ['Uncategorised', null, 0]]);

  const partial = weightedClass();
  record(partial.rt, partial.ada, partial.hw, 80);
  record(partial.rt, partial.ada, partial.quiz, 90);
  breakdown = partial.rt.callFromClient('getStudentGradeBreakdown', partial.ada);
  assert.equal(breakdown.percentage, 86, 'the exam weight is shared by the categories that have marks: (80*20 + 90*30) / 50');
  assert.equal(breakdown.renormalised, true);
  assert.match(breakdown.notes.join(' '), /No marks yet in: Exams/);

  // Two homework assignments, the second counting double, with different totals.
  const weighted = weightedClass();
  const h1 = weighted.hw;
  const h2 = addAssignment(weighted.rt, { assignmentName: 'Homework 2', category: 'Homework', weightage: '2', totalPoints: 50 }).assignmentId;
  record(weighted.rt, weighted.ada, h1, 100);
  record(weighted.rt, weighted.ada, h2, 25);
  const homework = weighted.rt.callFromClient('getStudentGradeBreakdown', weighted.ada).categories.find(c => c.name === 'Homework');
  assert.equal(homework.average, 75, '(100 + 25*2) / (100 + 50*2)');

  // Marks on an assessment without a configured category sit in Uncategorised at 0%.
  const loose = weightedClass();
  const extra = addAssignment(loose.rt, { assignmentName: 'Extra' }).assignmentId;
  record(loose.rt, loose.ada, loose.hw, 80);
  record(loose.rt, loose.ada, extra, 10);
  const result = loose.rt.callFromClient('getStudentGradeBreakdown', loose.ada);
  assert.equal(result.percentage, 80);
  assert.match(result.notes.join(' '), /1 mark\(s\) are on assessments with no matching category/);

  const summary = rt.callFromClient('getWeightedGradeSummary');
  assert.deepEqual(summary.students.map(s => [s.name, s.percentage, s.label]), [['Ada Lovelace', 78, 'C']]);
  rt.callFromClient('addStudent', { firstName: 'New', lastName: 'Kid' });
  assert.equal(rt.callFromClient('getWeightedGradeSummary').students[1].percentage, null, 'a student without marks has no grade');
  assert.equal(rt.callFromClient('getStudentGradeBreakdown', 'nobody').success, true);
  expectError(rt, 'getStudentGradeBreakdown', [''], /Choose a student/);
});

test('grade categories and the grade scale are validated, normalised and saved', () => {
  const rt = setUp();
  assert.equal(rt.callFromClient('getGradeCategories').isDefault, true);
  assert.equal(rt.callFromClient('getGradeScale').bands.length, 13);
  assert.match(rt.callFromClient('saveGradeCategories', []).message, /Add at least one grade category/);
  assert.match(rt.callFromClient('saveGradeCategories', [{ name: 'A', weight: 10 }, { name: 'a', weight: 10 }]).message, /Category names must be unique/);
  assert.match(rt.callFromClient('saveGradeCategories', [{ name: 'A', weight: -1 }]).message, /must be a number of 0 or more/);
  assert.match(rt.callFromClient('saveGradeCategories', [{ name: 'A', weight: 0 }]).message, /At least one category must carry a weight above 0%/);
  const scaled = rt.callFromClient('saveGradeCategories', [{ name: 'Tests', weight: 30 }, { name: 'Work', weight: 10 }]);
  assert.deepEqual(scaled.categories.map(c => [c.name, c.weight]), [['Tests', 75], ['Work', 25], ['Uncategorised', 0]]);
  assert.match(scaled.message, /scaled to total 100%/);
  assert.match(rt.callFromClient('saveGradeScale', [{ label: 'A', min: 90 }]).message, /lowest band must start at 0%/);
  assert.match(rt.callFromClient('saveGradeScale', [{ label: 'A', min: 90 }, { label: 'B', min: 90 }, { label: 'F', min: 0 }]).message, /overlap/);
  assert.match(rt.callFromClient('saveGradeScale', [{ label: '', min: 0 }]).message, /needs a label/);
  const saved = rt.callFromClient('saveGradeScale', [{ label: '2.1', min: '60' }, { label: '1', min: '0' }, { label: '1st', min: '70', points: '4' }]);
  assert.deepEqual(saved.bands.map(b => b.label), ['1st', '2.1', '1'], 'bands are sorted from the highest minimum');
  assert.equal(rt.callFromClient('getGradeScale').isDefault, false);
  rt.state.properties.document.set('PF_GRADE_SCALE_BANDS', '{not json');
  assert.equal(rt.callFromClient('getGradeScale').isDefault, true, 'an unreadable saved scale falls back to the built-in one');
});

test('class statistics use each student\'s overall grade, count tardy as attending, and the distribution follows the current scale', () => {
  const { rt, ada, hw, quiz, exam } = weightedClass();
  const grace = addStudent(rt, { firstName: 'Grace', lastName: 'Hopper' }).studentId;
  const idle = addStudent(rt, { firstName: 'Idle', lastName: 'Student' }).studentId;
  record(rt, ada, hw, 90); record(rt, ada, quiz, 90); record(rt, ada, exam, 90);
  record(rt, grace, hw, 60); record(rt, grace, quiz, 60); record(rt, grace, exam, 60);
  for (const [student, day, status] of [[ada, '2026-03-02', 'Present'], [ada, '2026-03-03', 'Tardy'], [grace, '2026-03-02', 'Absent'], [grace, '2026-03-03', 'Excused']]) {
    rt.callFromClient('recordAttendance', { studentId: student, date: day, status });
  }
  const stats = rt.callFromClient('getClassStatistics').stats;
  assert.deepEqual([stats.totalStudents, stats.totalAssignments, stats.averageGrade, stats.attendanceRate, stats.atRiskStudents], [3, 3, 75, 50, 1]);
  assert.equal(stats.hasAverage, true);
  assert.deepEqual([stats.weightedCategories, stats.usingDefaultCategories, stats.usingDefaultScale, stats.gradeBands], [3, false, false, 4]);
  assert.deepEqual(rt.callFromClient('getGradeDistribution').distribution, { A: 1, F: 1 }, 'students, not marks, ordered from the top band');

  rt.callFromClient('saveSettings', { atRiskThreshold: 95 });
  assert.equal(rt.callFromClient('getClassStatistics').stats.atRiskStudents, 2);
  rt.callFromClient('saveGradeScale', [{ label: 'Pass', min: 50 }, { label: 'Fail', min: 0 }]);
  assert.deepEqual(rt.callFromClient('getGradeDistribution').distribution, { Pass: 2 });

  const empty = setUp();
  const emptyStats = empty.callFromClient('getClassStatistics').stats;
  assert.deepEqual([emptyStats.totalStudents, emptyStats.averageGrade, emptyStats.hasAverage, emptyStats.attendanceRate, emptyStats.atRiskStudents], [0, 0, false, 0, 0]);
  assert.deepEqual(empty.callFromClient('getGradeDistribution').distribution, {});
  assert.equal(idle.length > 0, true);
});

test('flag at-risk students lists those below the threshold, reports students it cannot score, and never clears a foreign sheet', () => {
  const tz = 'Europe/Paris';
  const { rt, ada, hw, quiz, exam } = weightedClass({ timeZone: tz });
  const grace = addStudent(rt, { firstName: '=Grace', lastName: 'Hopper' }).studentId;
  record(rt, ada, hw, 90); record(rt, ada, quiz, 90); record(rt, ada, exam, 90);
  record(rt, grace, hw, 40); record(rt, grace, quiz, 50); record(rt, grace, exam, 60);
  const result = rt.callFromClient('flagAtRiskStudents');
  assert.deepEqual([result.success, result.count, result.notAssessed], [true, 1, 0]);
  assert.match(result.message, /Flagged 1 at-risk student \(weighted average below 70%\) on the "At-Risk Students" sheet/);
  const [header, flagged] = rt.values('At-Risk Students');
  assert.deepEqual(header, ['Student ID', 'Student Name', 'Weighted Average (%)', 'Grade', 'Number of Grades', 'Status', 'Date Flagged']);
  assert.deepEqual([flagged[0], flagged[1], flagged[2], flagged[3], flagged[4], flagged[5]], [grace, '=Grace Hopper', 53, 'F', 3, 'At Risk']);
  assert.equal(localDay(flagged[6], tz), localDay(new Date(), tz));
  assert.equal(rt.formulas('At-Risk Students').length, 0, 'a name that looks like a formula is stored as text');

  rt.callFromClient('saveSettings', { atRiskThreshold: 20 });
  assert.equal(rt.callFromClient('flagAtRiskStudents').count, 0);
  assert.equal(rt.values('At-Risk Students').length, 1, 'the sheet is rebuilt, not appended to');
  rt.call('flagAtRiskStudentsFromMenu');
  assert.match(rt.state.alerts.at(-1).prompt, /Flagged 0 at-risk students/, 'the menu item reports the outcome');

  rt.callFromClient('saveGradeCategories', [{ name: 'Homework', weight: 100 }]);
  const unscorable = rt.callFromClient('flagAtRiskStudents', undefined);
  assert.equal(unscorable.success, true);

  const foreign = newRuntime({ spreadsheet: { sheets: { 'At-Risk Students': [['My own list'], ['keep me']] } } });
  foreign.callFromClient('setupStudentTracker');
  expectError(foreign, 'flagAtRiskStudents', [], /already has a sheet named "At-Risk Students" that was not created by ProgressFlow/);
  assert.deepEqual(foreign.values('At-Risk Students'), [['My own list'], ['keep me']]);
});

test('students whose marks are all in categories weighted 0% are counted as not assessed instead of flagged', () => {
  const rt = setUp();
  rt.callFromClient('saveGradeCategories', [{ name: 'Exams', weight: 100 }]);
  const ada = addStudent(rt, {}).studentId;
  const loose = addAssignment(rt, { assignmentName: 'Loose' }).assignmentId;
  record(rt, ada, loose, 10);
  const flagged = rt.callFromClient('flagAtRiskStudents');
  assert.deepEqual([flagged.count, flagged.notAssessed], [0, 1]);
  assert.match(flagged.message, /1 student\(s\) have marks only in categories weighted 0%/);
  const stats = rt.callFromClient('getClassStatistics').stats;
  assert.deepEqual([stats.studentsWithoutWeightedMarks, stats.atRiskStudents, stats.hasAverage], [1, 0, false]);
});

test('progress reports: individual reports are appended, all reports rebuild the sheet, text stays text and a foreign sheet is refused', () => {
  const tz = 'Asia/Kolkata';
  const { rt, ada, hw, quiz, exam } = weightedClass({ timeZone: tz });
  rt.callFromClient('saveSettings', { className: 'Year 5 Maths', schoolYear: '2026/27' });
  const grace = addStudent(rt, { firstName: '=Grace', lastName: 'Hopper', gradeLevel: '6', classSection: '6B' }).studentId;
  record(rt, ada, hw, 80); record(rt, ada, quiz, 90); record(rt, ada, exam, 70);
  for (const [day, status] of [['2026-03-02', 'Present'], ['2026-03-03', 'Tardy'], ['2026-03-04', 'Absent'], ['2026-03-05', 'Excused']]) {
    rt.callFromClient('recordAttendance', { studentId: ada, date: day, status });
  }
  const individual = rt.callFromClient('generateStudentProgressReport', ada);
  assert.equal(individual.success, true);
  assert.match(individual.reportLocation, /Progress Reports sheet, starting at row 2/);
  let report = rt.values('Progress Reports');
  const column = index => report.map(row => String(row[index]));
  assert.equal(report[1][0], 'STUDENT PROGRESS REPORT');
  assert.equal(report[2][1], 'Ada Lovelace');
  assert.ok(report.some(row => row[0] === 'Class / school year:' && row[1] === 'Year 5 Maths · 2026/27'));
  assert.ok(report.some(row => row[0] === 'OVERALL GRADE:' && row[1] === '78.0% (C)'));
  // Sheets turns the text "50%" into the number 0.5 (shown as 50%), so accept either form.
  assert.ok(report.some(row => row[0] === 'Exams' && /^(50%|0\.5)$/.test(String(row[1])) && /^(70\.0%|0\.7)$/.test(String(row[3]))));
  assert.ok(report.some(row => row[0] === 'Quiz 1' || row[0] === 'Homework 1'), 'the marks are listed');
  assert.ok(report.some(row => row[0] === 'Attendance Rate:' && row[1] === '50.0% (present or tardy)'));
  assert.ok(report.some(row => row[0] === 'Excused:' && row[1] === 1));
  assert.equal(column(0).filter(cell => cell === 'STUDENT PROGRESS REPORT').length, 1);

  rt.callFromClient('generateStudentProgressReport', grace);
  report = rt.values('Progress Reports');
  assert.equal(report.filter(row => row[0] === 'STUDENT PROGRESS REPORT').length, 2, 'individual reports are appended');
  assert.ok(report.some(row => row[1] === '=Grace Hopper'), 'a name that looks like a formula is stored as text');
  assert.equal(rt.formulas('Progress Reports').length, 0);
  assert.ok(report.some(row => row[0] === 'No grades recorded yet.'));
  assert.ok(report.some(row => row[0] === 'No attendance records found.'));

  const all = rt.callFromClient('createAllProgressReports');
  assert.deepEqual([all.success, all.count], [true, 2]);
  report = rt.values('Progress Reports');
  assert.equal(report.filter(row => row[0] === 'STUDENT PROGRESS REPORT').length, 2, 'the sheet is rebuilt, not appended to');
  rt.call('generateAllProgressReports');
  assert.match(rt.state.alerts.at(-1).prompt, /Generated progress reports for 2 students/);

  expectError(rt, 'generateStudentProgressReport', ['STU404'], /Student STU404 was not found/);
  expectError(rt, 'generateStudentProgressReport', [''], /Choose a student/);
  assert.match(setUp().callFromClient('createAllProgressReports').message, /no students yet/);

  const foreign = newRuntime({ spreadsheet: { sheets: { 'Progress Reports': [['My notes'], ['keep me']] } } });
  foreign.callFromClient('setupStudentTracker');
  addStudent(foreign, {});
  expectError(foreign, 'createAllProgressReports', [], /already has a sheet named "Progress Reports" that was not created by ProgressFlow/);
  assert.deepEqual(foreign.values('Progress Reports'), [['My notes'], ['keep me']]);
});

test('Recalculate Letter Grades asks first, relabels with the current scale, and leaves rows without a percentage alone', () => {
  const { rt, ada, hw, quiz } = weightedClass();
  record(rt, ada, hw, 85);
  record(rt, ada, quiz, 75);
  rt.setValues('Grades', [...rt.values('Grades'), ['REC9', ada, hw, 'n/a', 10, 'n/a', 'X', '', false, '', '']]);
  assert.deepEqual(rows(rt, 'Grades').map(row => row[6]), ['B', 'C', 'X']);
  rt.callFromClient('saveGradeScale', [{ label: 'Top', min: 80 }, { label: 'Rest', min: 0 }]);

  const declined = createAddonRuntime(SRC, { spreadsheet: { name: 'Class', sheets: { Sheet1: [['Notes']] } }, uiResponses: { alert: 'NO' } });
  declined.open('FULL');
  declined.callFromClient('setupStudentTracker');
  const id = addStudent(declined, {}).studentId;
  const aid = addAssignment(declined, {}).assignmentId;
  record(declined, id, aid, 85);
  declined.eval(`PropertiesService.getDocumentProperties().setProperty('PF_GRADE_SCALE_BANDS', JSON.stringify([{label:'Top',min:80,points:null},{label:'Rest',min:0,points:null}]))`);
  const cancelled = declined.call('recalculateLetterGrades');
  assert.deepEqual([cancelled.success, cancelled.cancelled], [false, true]);
  assert.equal(rows(declined, 'Grades')[0][6], 'B', 'declining changes nothing');

  const result = rt.call('recalculateLetterGrades');
  assert.deepEqual([result.success, result.updated, result.skipped], [true, 2, 1]);
  assert.deepEqual(rows(rt, 'Grades').map(row => row[6]), ['Top', 'Rest', 'X']);
  assert.match(rt.state.alerts.at(-1).prompt, /Re-labelled 3 recorded marks; 2 label\(s\) changed, 1 row\(s\) had no usable percentage/);
  assert.match(rt.state.alerts.at(-2).prompt, /overwrites the Letter Grade cell on 3 row\(s\)/);

  const none = setUp();
  assert.match(none.call('recalculateLetterGrades').message, /no recorded marks to re-label yet/);
});

test('settings are validated and saved, the class name and school year appear on reports, and unused old keys are deleted', () => {
  const rt = setUp();
  assert.deepEqual(rt.callFromClient('getSettings'), { atRiskThreshold: 70, className: '', schoolYear: '' });
  const props = rt.state.properties.document;
  props.set('PF_NOTIFICATION_EMAIL', 'owner@example.com');
  props.set('PF_AUTO_GENERATE_REPORTS', 'true');
  props.set('PF_ATTENDANCE_TRACKING', 'true');
  props.set('PF_AT_RISK_THRESHOLD', 'abc');
  assert.equal(rt.callFromClient('getSettings').atRiskThreshold, 70, 'an unreadable threshold falls back to 70');

  expectError(rt, 'saveSettings', [{ atRiskThreshold: 0 }], /At-risk threshold must be a number from 1 to 100/);
  expectError(rt, 'saveSettings', [{ atRiskThreshold: 101 }], /At-risk threshold must be a number from 1 to 100/);
  expectError(rt, 'saveSettings', [{ atRiskThreshold: 65.5 }], /whole number/);
  expectError(rt, 'saveSettings', [{ className: 'x'.repeat(101) }], /100 characters or fewer/);
  expectError(rt, 'saveSettings', [{ schoolYear: 'x'.repeat(21) }], /20 characters or fewer/);
  const saved = rt.callFromClient('saveSettings', { atRiskThreshold: '65', className: ' Year 5 ', schoolYear: '2026' });
  assert.deepEqual(saved.settings, { atRiskThreshold: 65, className: 'Year 5', schoolYear: '2026' });
  for (const key of ['PF_NOTIFICATION_EMAIL', 'PF_AUTO_GENERATE_REPORTS', 'PF_ATTENDANCE_TRACKING']) assert.equal(props.has(key), false, `${key} is removed`);
  rt.callFromClient('saveSettings', { className: 'Year 6' });
  assert.deepEqual(rt.callFromClient('getSettings'), { atRiskThreshold: 65, className: 'Year 6', schoolYear: '2026' }, 'a partial save keeps the other values');
});

test('export asks which columns, keeps private ones out by default, confirms, and saves a private CSV in a ProgressFlow Exports folder', () => {
  const tz = 'Pacific/Auckland';
  const rt = setUp({ timeZone: tz });
  expectError(rt, 'exportProgressData', [{ confirmed: true }], /nothing to export yet/);
  const ada = addStudent(rt, { email: 'ada@school.example', parentEmail: 'parent@example.com', specialNeeds: 'Dyslexia', notes: 'say "hi", ok', enrollmentDate: '2025-09-01' }).studentId;
  const quiz = addAssignment(rt, {}).assignmentId;
  record(rt, ada, quiz, 88, { comments: 'Great work', submissionDate: '2026-02-27' });
  rt.callFromClient('recordAttendance', { studentId: ada, date: '2026-03-02', excuse: 'Dentist' });

  const info = rt.callFromClient('getExportInfo');
  assert.deepEqual([info.studentCount, info.gradeCount, info.attendanceCount], [1, 1, 1]);
  assert.deepEqual(info.sensitiveHeaders, ['Email', 'Parent Email', 'Phone', 'Address', 'Emergency Contact', 'Special Needs', 'Notes', 'Comments', 'Excuse']);
  const preview = rt.callFromClient('exportProgressData', { excludeColumns: info.sensitiveHeaders });
  assert.deepEqual([preview.success, preview.requiresConfirmation], [false, true], 'nothing is written until the user confirms');
  assert.equal(rt.state.created.length, 0);

  const declined = createAddonRuntime(SRC, { spreadsheet: { name: 'Class', sheets: { Sheet1: [['Notes']] } }, uiResponses: { alert: 'NO' } });
  declined.open('FULL');
  declined.callFromClient('setupStudentTracker');
  addStudent(declined, {});
  const cancelled = declined.callFromClient('exportProgressData', { confirmed: true, excludeColumns: [] });
  assert.deepEqual([cancelled.success, cancelled.cancelled], [false, true]);
  assert.equal(declined.state.created.length, 0, 'declining the confirmation creates no file');
  assert.match(declined.state.alerts.at(-1).prompt, /WILL include these private columns/);

  const exclude = info.sensitiveHeaders.filter(header => header !== 'Parent Email');
  const result = rt.callFromClient('exportProgressData', { confirmed: true, excludeColumns: exclude });
  assert.equal(result.success, true);
  assert.match(rt.state.alerts.at(-1).prompt, /WILL include these private columns:\n  Parent Email\n/);
  assert.match(result.message, /"ProgressFlow Exports".*private to you/);
  assert.match(result.fileName, /^progress_data_\d{4}-\d{2}-\d{2}\.csv$/);
  assert.deepEqual(rt.state.created.map(item => [item.type, item.name]), [['driveFolder', 'ProgressFlow Exports'], ['driveFile', result.fileName]]);
  const csv = rt.eval(`DriveApp.getFilesByName(${JSON.stringify(result.fileName)}).next().getBlob().getDataAsString()`);
  assert.equal(rt.eval(`DriveApp.getFilesByName(${JSON.stringify(result.fileName)}).next().getSharingAccess().toString()`), 'PRIVATE');
  assert.match(csv, /^STUDENTS DATA\n"Student ID","First Name"/);
  assert.match(csv, /GRADES DATA\n"Record ID"/);
  assert.match(csv, /ATTENDANCE DATA\n"Record ID"/);
  assert.match(csv, /"2025-09-01"/, 'dates are written as yyyy-MM-dd');
  assert.match(csv, /"parent@example.com"/);
  assert.doesNotMatch(csv, /Dyslexia|Dentist|Great work|ada@school\.example/, 'the excluded private columns are not in the file');

  const everything = rt.callFromClient('exportProgressData', { confirmed: true, excludeColumns: [...info.headers] });
  assert.equal(everything.success, true);
  const latest = rt.eval(`(() => { const files = DriveApp.getFilesByName(${JSON.stringify(everything.fileName)}); let file; while (files.hasNext()) file = files.next(); return file.getBlob().getDataAsString(); })()`);
  assert.match(latest, /every column was excluded/);
});

test('IDs are never reused after rows are deleted, and grades and attendance share one Record ID counter', () => {
  const rt = setUp();
  const a = addStudent(rt, {}).studentId;
  const b = addStudent(rt, { firstName: 'Grace' }).studentId;
  assert.deepEqual([a, b], ['STU000000001', 'STU000000002']);
  rt.eval("SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Students').deleteRows(3, 1)");
  assert.equal(addStudent(rt, { firstName: 'Alan' }).studentId, 'STU000000003', 'the deleted ID is not given out again');
  const quiz = addAssignment(rt, {}).assignmentId;
  assert.equal(record(rt, a, quiz, 5).recordId, 'REC000000001');
  assert.equal(rt.callFromClient('recordAttendance', { studentId: a, date: '2026-03-02' }).recordId, 'REC000000002', 'the counter is shared with the marks');
  rt.eval("SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Attendance').deleteRows(2, 1)");
  assert.equal(rt.callFromClient('recordAttendance', { studentId: a, date: '2026-03-03' }).recordId, 'REC000000003');
  assert.equal(rt.state.properties.document.get('PROGRESSFLOW_SEQ_STU'), '3');
});

test('sheets written by the owner build (dates in cells, stored percentages, REC IDs) are read correctly', () => {
  const tz = 'UTC';
  const rt = newRuntime({ timeZone: tz, spreadsheet: { sheets: {
    Students: [STUDENT_HEADERS, ['STU000000001', 'Old', 'Hand', '', '7', 'B', '', '', '', '', '', '', new Date('2024-09-02T00:00:00Z'), 'Active']],
    Assignments: [ASSIGNMENT_HEADERS, ['ASG000000001', 'Essay', 'English', '', 20, '', '', 1, new Date('2024-09-01T10:30:00Z')]],
    Grades: [GRADE_HEADERS, ['REC000000001', 'STU000000001', 'ASG000000001', 15, 20, 75, 'C', '', false, '', new Date('2024-09-03T08:15:00Z')]],
    Attendance: [ATTENDANCE_HEADERS, ['REC000000002', 'STU000000001', new Date('2024-09-03T00:00:00Z'), 'Present', 0, '', '', 'teacher@school.example', new Date('2024-09-03T08:15:00Z')]],
    'ProgressFlow Settings': [['unused']],
  } } });
  assert.deepEqual(rt.callFromClient('setupStudentTracker').created, []);
  assert.equal(rt.callFromClient('getStudentGradeBreakdown', 'STU000000001').percentage, 75);
  assert.equal(rt.callFromClient('getStudentGrades', 'STU000000001').grades[0][10], '2024-09-03 08:15');
  assert.equal(rt.callFromClient('getAllAssignments').data[0][8], '2024-09-01 10:30');
  const stats = rt.callFromClient('getClassStatistics').stats;
  assert.deepEqual([stats.totalStudents, stats.averageGrade, stats.attendanceRate], [1, 75, 100]);
  assert.equal(addStudent(rt, { firstName: 'Next' }).studentId, 'STU000000002', 'numbering continues after the owner build\'s IDs');
  assert.deepEqual(rt.values('ProgressFlow Settings'), [['unused']], 'an existing Settings sheet is left alone');
});
