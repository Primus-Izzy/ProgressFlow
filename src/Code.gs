/**
 * ProgressFlow - Student Progress Tracking System for Google Sheets
 * A comprehensive educational tool for tracking student performance, progress, and generating reports
 * Author: Isreal Oyarinde
 */

const STUDENTS_SHEET_NAME = 'Students';
const ASSIGNMENTS_SHEET_NAME = 'Assignments';
const GRADES_SHEET_NAME = 'Grades';
const ATTENDANCE_SHEET_NAME = 'Attendance';
const REPORTS_SHEET_NAME = 'Progress Reports';
const AT_RISK_SHEET_NAME = 'At-Risk Students';
const REPORT_TITLE = 'STUDENT PROGRESS REPORT';
// Progress report blocks are 6 columns wide (the grade table is the widest section)
const REPORT_BLOCK_WIDTH = 6;
const EXPORT_FOLDER_NAME = 'ProgressFlow Exports';

// Bucket that catches marks on assessments whose Category cell is blank or does
// not match a configured category. It is always present so no recorded mark is
// silently dropped from the weighted calculation.
const UNCATEGORISED_CATEGORY = 'Uncategorised';

// Document-property keys for the two teacher-configurable grading rules
const GRADE_CATEGORIES_KEY = 'PF_GRADE_CATEGORIES';
const GRADE_SCALE_KEY = 'PF_GRADE_SCALE_BANDS';

// Column positions (0-based). ProgressFlow reads and writes the sheets by position, so keep the column order.
const STU = { ID: 0, FIRST: 1, LAST: 2, EMAIL: 3, LEVEL: 4, SECTION: 5, PARENT: 6, PHONE: 7, ADDRESS: 8, EMERGENCY: 9, SPECIAL: 10, NOTES: 11, ENROLLED: 12, STATUS: 13 };
const ASG = { ID: 0, NAME: 1, SUBJECT: 2, CATEGORY: 3, POINTS: 4, DUE: 5, DESCRIPTION: 6, WEIGHT: 7, CREATED: 8 };
const GRD = { ID: 0, STUDENT: 1, ASSIGNMENT: 2, SCORE: 3, TOTAL: 4, PERCENT: 5, LETTER: 6, SUBMITTED: 7, LATE: 8, COMMENTS: 9, GRADED: 10 };
const ATT = { ID: 0, STUDENT: 1, DATE: 2, STATUS: 3, TARDY: 4, EXCUSE: 5, NOTES: 6, BY: 7, RECORDED: 8 };

const TABLES = {
  students: {
    name: STUDENTS_SHEET_NAME,
    headers: ['Student ID', 'First Name', 'Last Name', 'Email', 'Grade Level', 'Class/Section', 'Parent Email', 'Phone', 'Address',
      'Emergency Contact', 'Special Needs', 'Notes', 'Enrollment Date', 'Status'],
    color: '#4285f4', textColor: 'white', dayColumns: [STU.ENROLLED],
  },
  assignments: {
    name: ASSIGNMENTS_SHEET_NAME,
    headers: ['Assignment ID', 'Assignment Name', 'Subject', 'Category', 'Total Points', 'Due Date', 'Description', 'Weightage', 'Created Date'],
    color: '#34a853', textColor: 'white', dayColumns: [ASG.DUE], stampColumns: [ASG.CREATED],
  },
  grades: {
    name: GRADES_SHEET_NAME,
    headers: ['Record ID', 'Student ID', 'Assignment ID', 'Score', 'Total Points', 'Percentage', 'Letter Grade', 'Submission Date', 'Late', 'Comments', 'Graded Date'],
    color: '#fbbc04', textColor: 'black', dayColumns: [GRD.SUBMITTED], stampColumns: [GRD.GRADED],
  },
  attendance: {
    name: ATTENDANCE_SHEET_NAME,
    headers: ['Record ID', 'Student ID', 'Date', 'Status', 'Tardiness (minutes)', 'Excuse', 'Notes', 'Recorded By', 'Recorded Date'],
    color: '#ea4335', textColor: 'white', dayColumns: [ATT.DATE], stampColumns: [ATT.RECORDED],
  },
};
const TABLE_KEYS = ['students', 'assignments', 'grades', 'attendance'];

const ATTENDANCE_STATUSES = ['Present', 'Absent', 'Tardy', 'Excused'];
// Statuses that count as attending school (a tardy student was there).
const ATTENDED_STATUSES = ['Present', 'Tardy'];
// Student columns the sidebar list never receives (contact details and private notes).
const STUDENT_PRIVATE_COLUMNS = [STU.PARENT, STU.PHONE, STU.ADDRESS, STU.EMERGENCY, STU.SPECIAL, STU.NOTES];
// Columns an export leaves out unless the user ticks them.
const SENSITIVE_EXPORT_COLUMNS = ['Email', 'Parent Email', 'Phone', 'Address', 'Emergency Contact', 'Special Needs', 'Notes', 'Comments', 'Excuse'];

const SETTING_KEYS = { atRiskThreshold: 'PF_AT_RISK_THRESHOLD', className: 'PF_CLASS_NAME', schoolYear: 'PF_SCHOOL_YEAR' };
// Written by earlier versions; nothing used them (and one held the user's email address), so saving settings deletes them.
const LEGACY_SETTING_KEYS = ['PF_NOTIFICATION_EMAIL', 'PF_AUTO_GENERATE_REPORTS', 'PF_ATTENDANCE_TRACKING'];

const USER_ERROR = 'ProgressFlowError';
const NOT_SET_UP = 'ProgressFlowNotSetUp';
const DAY_MS = 24 * 60 * 60 * 1000;

function onInstall(e) {
  onOpen(e);
}

/**
 * Builds the add-on menu. It only adds menu items, so it also works in AuthMode.NONE
 * (add-on installed but not used in this spreadsheet yet).
 */
function onOpen(e) {
  SpreadsheetApp.getUi()
    .createAddonMenu()
    .addItem('Open ProgressFlow', 'openSidebar')
    .addSeparator()
    .addItem('Initialize Student Tracker', 'initializeStudentTracker')
    .addItem('Generate Progress Reports', 'generateAllProgressReports')
    .addItem('Flag At-Risk Students', 'flagAtRiskStudentsFromMenu')
    .addItem('Recalculate Letter Grades', 'recalculateLetterGrades')
    .addSeparator()
    .addItem('Settings', 'openSettings')
    .addToUi();
}

function openSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('Sidebar').setTitle('ProgressFlow');
  SpreadsheetApp.getUi().showSidebar(html);
}

function openSettings() {
  const html = HtmlService.createHtmlOutputFromFile('Settings').setWidth(480).setHeight(640);
  SpreadsheetApp.getUi().showModalDialog(html, 'ProgressFlow Settings');
}

// ---------------------------------------------------------------------------------------------
// Setup
// ---------------------------------------------------------------------------------------------

/** Menu: Initialize Student Tracker. */
function initializeStudentTracker() {
  const result = setupStudentTracker();
  const ui = SpreadsheetApp.getUi();
  if (result.success && result.created.length) {
    SpreadsheetApp.getActiveSpreadsheet().getSheetByName(result.created[0]).activate();
  }
  ui.alert('ProgressFlow', result.message, ui.ButtonSet.OK);
}

/**
 * Creates the Students, Assignments, Grades and Attendance sheets that are missing. Existing sheets are
 * never changed, and a sheet of the same name that ProgressFlow did not create is refused.
 */
function setupStudentTracker() {
  return runAction_(() => {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    TABLE_KEYS.forEach(key => {
      const spec = TABLES[key];
      const sheet = spreadsheet.getSheetByName(spec.name);
      if (sheet && sheet.getLastRow() > 0 && !hasHeader_(sheet, spec.headers[0])) throw foreignSheetError_(spec);
    });
    const created = [];
    TABLE_KEYS.forEach(key => {
      const spec = TABLES[key];
      let sheet = spreadsheet.getSheetByName(spec.name);
      if (sheet && sheet.getLastRow() > 0) return;
      if (!sheet) sheet = spreadsheet.insertSheet(spec.name);
      formatNewSheet_(sheet, spec, key);
      created.push(spec.name);
    });
    const message = created.length
      ? `ProgressFlow is ready. Created the ${listText_(created)} sheet${created.length > 1 ? 's' : ''}.` +
        (created.length < TABLE_KEYS.length ? ' Your existing ProgressFlow sheets were kept as they are.' : '')
      : 'ProgressFlow is already set up in this spreadsheet; your data was not changed.';
    return { success: true, created: created, message: message };
  }, { lock: true });
}

function formatNewSheet_(sheet, spec, key) {
  const width = spec.headers.length;
  ensureWidth_(sheet, width);
  ensureHeight_(sheet, 2);
  sheet.getRange(1, 1, 1, width).setValues([spec.headers]).setFontWeight('bold').setBackground(spec.color).setFontColor(spec.textColor);
  sheet.setFrozenRows(1);
  const rows = sheet.getMaxRows() - 1;
  (spec.dayColumns || []).forEach(column => sheet.getRange(2, column + 1, rows, 1).setNumberFormat('yyyy-mm-dd'));
  (spec.stampColumns || []).forEach(column => sheet.getRange(2, column + 1, rows, 1).setNumberFormat('yyyy-mm-dd hh:mm'));
  if (key === 'attendance') {
    const rule = SpreadsheetApp.newDataValidation().requireValueInList(ATTENDANCE_STATUSES, true).setAllowInvalid(false).build();
    sheet.getRange(2, ATT.STATUS + 1, rows, 1).setDataValidation(rule);
  }
  sheet.autoResizeColumns(1, width);
}

// ---------------------------------------------------------------------------------------------
// Adding records (plain data in, plain data out: google.script.run turns Dates into null)
// ---------------------------------------------------------------------------------------------

/**
 * Adds a student. studentData: { firstName, lastName, email, gradeLevel, classSection, parentEmail, phone,
 * address, emergencyContact, specialNeeds, notes, enrollmentDate (YYYY-MM-DD, default today), status }.
 */
function addStudent(studentData) {
  return runAction_(() => {
    const input = studentData || {};
    const table = readTable_('students');
    const timeZone = spreadsheetTimeZone_();
    const row = TABLES.students.headers.map(() => '');
    row[STU.FIRST] = asText_(requireText_(input.firstName, 'First name'));
    row[STU.LAST] = asText_(requireText_(input.lastName, 'Last name'));
    row[STU.EMAIL] = optionalEmail_(input.email, 'Email');
    row[STU.LEVEL] = asLabel_(input.gradeLevel);
    row[STU.SECTION] = asText_(input.classSection);
    row[STU.PARENT] = optionalEmail_(input.parentEmail, 'Parent email');
    row[STU.PHONE] = asLabel_(input.phone);
    row[STU.ADDRESS] = asText_(input.address);
    row[STU.EMERGENCY] = asText_(input.emergencyContact);
    row[STU.SPECIAL] = asText_(input.specialNeeds);
    row[STU.NOTES] = asText_(input.notes);
    const enrolled = parseDayInput_(input.enrollmentDate, 'Enrollment date', timeZone) || parseDayInput_(todayKey_(timeZone), 'Enrollment date', timeZone);
    row[STU.ENROLLED] = enrolled.date;
    row[STU.STATUS] = blank_(input.status) ? 'Active' : asText_(input.status);
    row[STU.ID] = generateStudentId(table.sheet);
    appendRows_(table.sheet, [row]);
    return { success: true, studentId: row[STU.ID], message: `${row[STU.FIRST]} ${row[STU.LAST]} was added as ${row[STU.ID]}.` };
  }, { lock: true });
}

/**
 * Adds an assignment. assignmentData: { assignmentName, subject, category, totalPoints (default 100), dueDate,
 * description, weightage (default 1) }. The category must be one of the configured grade categories (or blank).
 */
function addAssignment(assignmentData) {
  return runAction_(() => {
    const input = assignmentData || {};
    const table = readTable_('assignments');
    const timeZone = spreadsheetTimeZone_();
    const name = requireText_(input.assignmentName, 'Assignment name');
    const points = blank_(input.totalPoints) ? 100 : numberInRange_(input.totalPoints, 'Total points', 0.01, Infinity);
    const weightage = blank_(input.weightage) ? 1 : numberInRange_(input.weightage, 'Weightage', 0.01, Infinity);
    let category = '';
    if (!blank_(input.category)) {
      const wanted = String(input.category).trim();
      const known = getGradeCategories().categories.filter(item => item.name.toLowerCase() === wanted.toLowerCase())[0];
      if (!known) throw userError_(`"${wanted}" is not one of the grade categories. Choose one from the list, or add it in Settings first.`);
      category = known.name;
    }
    const row = TABLES.assignments.headers.map(() => '');
    row[ASG.NAME] = asText_(name);
    row[ASG.SUBJECT] = asText_(input.subject);
    row[ASG.CATEGORY] = asText_(category);
    row[ASG.POINTS] = points;
    row[ASG.DUE] = optionalDate_(input.dueDate, 'Due date', timeZone);
    row[ASG.DESCRIPTION] = asText_(input.description);
    row[ASG.WEIGHT] = weightage;
    row[ASG.CREATED] = new Date();
    row[ASG.ID] = generateAssignmentId(table.sheet);
    appendRows_(table.sheet, [row]);
    return { success: true, assignmentId: row[ASG.ID], message: `"${name}" was added as ${row[ASG.ID]}.` };
  }, { lock: true });
}

/**
 * Records a mark. gradeData: { studentId, assignmentId, score, totalPoints (default: the assignment's), submissionDate,
 * late, comments }. A student has one mark per assignment: recording again corrects the existing mark instead of
 * counting the assignment twice.
 */
function recordGrade(gradeData) {
  return runAction_(() => {
    const input = gradeData || {};
    const students = readTable_('students');
    const assignments = readTable_('assignments');
    const grades = readTable_('grades');
    const timeZone = spreadsheetTimeZone_();
    const student = findRow_(students, input.studentId, 'Student');
    const assignment = findRow_(assignments, input.assignmentId, 'Assignment');
    if (blank_(input.score)) throw userError_('Score is required.');
    const score = numberInRange_(input.score, 'Score', 0, Infinity);
    const totalPoints = blank_(input.totalPoints)
      ? (toNumber_(assignment.values[ASG.POINTS]) || 100)
      : numberInRange_(input.totalPoints, 'Total points', 0.01, Infinity);
    const submitted = optionalDate_(input.submissionDate, 'Submission date', timeZone);
    const percentage = Math.round(score / totalPoints * 10000) / 100;
    const row = TABLES.grades.headers.map(() => '');
    row[GRD.STUDENT] = student.id;
    row[GRD.ASSIGNMENT] = assignment.id;
    row[GRD.SCORE] = score;
    row[GRD.TOTAL] = totalPoints;
    row[GRD.PERCENT] = percentage;
    row[GRD.LETTER] = getLetterGrade(percentage);
    row[GRD.SUBMITTED] = submitted;
    row[GRD.LATE] = toBoolean_(input.late);
    row[GRD.COMMENTS] = asText_(input.comments);
    row[GRD.GRADED] = new Date();

    const existing = grades.rows.filter(entry => sameId_(entry.values[GRD.STUDENT], student.id) && sameId_(entry.values[GRD.ASSIGNMENT], assignment.id))[0];
    const who = `${cellText_(student.values[STU.FIRST])} ${cellText_(student.values[STU.LAST])}`;
    const what = cellText_(assignment.values[ASG.NAME]) || assignment.id;
    const extra = percentage > 100 ? ' The score is above the total points (extra credit).' : '';
    if (existing) {
      row[GRD.ID] = existing.id;
      grades.sheet.getRange(existing.rowNumber, 1, 1, row.length).setValues([row]);
      return { success: true, recordId: existing.id, updated: true, percentage: percentage, message: `Corrected ${who}'s mark for "${what}": ${score}/${totalPoints} (${percentage}%, ${row[GRD.LETTER]}).${extra}` };
    }
    row[GRD.ID] = generateRecordId(grades.sheet);
    appendRows_(grades.sheet, [row]);
    return { success: true, recordId: row[GRD.ID], updated: false, percentage: percentage, message: `Recorded ${who}'s mark for "${what}": ${score}/${totalPoints} (${percentage}%, ${row[GRD.LETTER]}).${extra}` };
  }, { lock: true });
}

/**
 * Records attendance. attendanceData: { studentId, date (YYYY-MM-DD, default today), status, tardiness, excuse, notes }.
 * A student has one record per day: recording again corrects that day's record instead of counting it twice.
 */
function recordAttendance(attendanceData) {
  return runAction_(() => {
    const input = attendanceData || {};
    const students = readTable_('students');
    const attendance = readTable_('attendance');
    const timeZone = spreadsheetTimeZone_();
    const student = findRow_(students, input.studentId, 'Student');
    const day = parseDayInput_(input.date, 'Date', timeZone) || parseDayInput_(todayKey_(timeZone), 'Date', timeZone);
    const status = blank_(input.status) ? 'Present' : canonical_(String(input.status).trim(), ATTENDANCE_STATUSES);
    if (ATTENDANCE_STATUSES.indexOf(status) < 0) throw userError_(`Status must be one of: ${ATTENDANCE_STATUSES.join(', ')}.`);
    const tardiness = blank_(input.tardiness) ? 0 : numberInRange_(input.tardiness, 'Tardiness (minutes)', 0, 1440);
    const row = TABLES.attendance.headers.map(() => '');
    row[ATT.STUDENT] = student.id;
    row[ATT.DATE] = day.date;
    row[ATT.STATUS] = status;
    row[ATT.TARDY] = tardiness;
    row[ATT.EXCUSE] = asText_(input.excuse);
    row[ATT.NOTES] = asText_(input.notes);
    row[ATT.BY] = recorderEmail_();
    row[ATT.RECORDED] = new Date();
    const existing = attendance.rows.filter(entry => sameId_(entry.values[ATT.STUDENT], student.id) && entry.values[ATT.DATE] === day.key)[0];
    const who = `${cellText_(student.values[STU.FIRST])} ${cellText_(student.values[STU.LAST])}`;
    if (existing) {
      row[ATT.ID] = existing.id;
      attendance.sheet.getRange(existing.rowNumber, 1, 1, row.length).setValues([row]);
      return { success: true, recordId: existing.id, updated: true, message: `Corrected ${who}'s attendance for ${formatDayText_(day.key)}: ${status}.` };
    }
    row[ATT.ID] = generateRecordId(attendance.sheet);
    appendRows_(attendance.sheet, [row]);
    return { success: true, recordId: row[ATT.ID], updated: false, message: `Recorded ${who} as ${status} on ${formatDayText_(day.key)}.` };
  }, { lock: true });
}

/** The signed-in user's email address for the "Recorded By" column; blank when Google does not provide one. */
function recorderEmail_() {
  try {
    return Session.getActiveUser().getEmail() || '';
  } catch (error) {
    return '';
  }
}

// ---------------------------------------------------------------------------------------------
// Reads for the sidebar
// ---------------------------------------------------------------------------------------------

/**
 * The student list for the sidebar: one row per student in the Students sheet's column order, dates as text. Contact
 * details, special needs and notes are blanked out; reports and the export read them from the sheet directly.
 */
function getAllStudents() {
  return runAction_(() => {
    const table = readTable_('students');
    const data = table.rows.map(entry => entry.values.map((value, index) => (STUDENT_PRIVATE_COLUMNS.indexOf(index) >= 0 ? '' : value)));
    return { success: true, data: data, headers: TABLES.students.headers };
  });
}

function getAllAssignments() {
  return runAction_(() => {
    const table = readTable_('assignments');
    return { success: true, data: table.rows.map(entry => entry.values), headers: TABLES.assignments.headers };
  });
}

/** Marks of one student (rows in the Grades sheet's column order) and the assignments they refer to. */
function getStudentGrades(studentId, gradeBook) {
  return runAction_(() => {
    const book = gradeBook || loadGradeBook_();
    return {
      success: true,
      grades: book.gradesByStudent[normalizeId_(studentId)] || [],
      assignments: book.assignments,
      gradesHeaders: TABLES.grades.headers,
    };
  });
}

/** Attendance records of one student (rows in the Attendance sheet's column order) with the summary figures. */
function getStudentAttendance(studentId, attendanceBook) {
  return runAction_(() => {
    const book = attendanceBook || loadAttendanceBook_();
    const records = book.byStudent[normalizeId_(studentId)] || [];
    return { success: true, attendance: records, headers: TABLES.attendance.headers, summary: attendanceSummary_(records) };
  });
}

/** Counts of each status and the attendance rate (Present and Tardy count as attending). */
function attendanceSummary_(records) {
  const count = status => records.filter(record => record[ATT.STATUS] === status).length;
  const attended = records.filter(record => ATTENDED_STATUSES.indexOf(record[ATT.STATUS]) >= 0).length;
  return {
    total: records.length,
    present: count('Present'),
    absent: count('Absent'),
    tardy: count('Tardy'),
    excused: count('Excused'),
    attended: attended,
    rate: records.length ? Math.round(attended / records.length * 1000) / 10 : null,
  };
}

/**
 * Reads the Grades and Assignments sheets ONCE and indexes marks by student.
 * Callers that touch every student pass the result around instead of re-reading both sheets per student.
 */
function loadGradeBook_() {
  const grades = readTable_('grades');
  const assignments = readTable_('assignments');
  const gradesByStudent = {};
  grades.rows.forEach(entry => {
    const key = normalizeId_(entry.values[GRD.STUDENT]);
    if (!gradesByStudent[key]) gradesByStudent[key] = [];
    gradesByStudent[key].push(entry.values);
  });
  const assignmentsMap = {};
  assignments.rows.forEach(entry => {
    const weight = toNumber_(entry.values[ASG.WEIGHT]);
    assignmentsMap[entry.id] = {
      name: entry.values[ASG.NAME],
      subject: entry.values[ASG.SUBJECT],
      category: entry.values[ASG.CATEGORY],
      weightage: weight !== null && weight > 0 ? weight : 1,
    };
  });
  return {
    hasGrades: grades.rows.length > 0,
    gradesByStudent: gradesByStudent,
    assignments: assignmentsMap,
    gradeRows: grades.rows.map(entry => entry.values),
  };
}

/** Reads the Attendance sheet ONCE and indexes records by student. */
function loadAttendanceBook_() {
  const table = readTable_('attendance');
  const byStudent = {};
  table.rows.forEach(entry => {
    const key = normalizeId_(entry.values[ATT.STUDENT]);
    if (!byStudent[key]) byStudent[key] = [];
    byStudent[key].push(entry.values);
  });
  return { hasRecords: table.rows.length > 0, byStudent: byStudent, rows: table.rows.map(entry => entry.values) };
}

/** Students with every column, for reports (server side only). */
function loadStudents_() {
  return readTable_('students').rows.map(entry => entry.values);
}

/**
 * Coerces a sheet cell into a number. Returns null for blanks, text and other
 * values that cannot be read as a number, so one dirty row cannot break a report.
 */
function toNumber_(value) {
  if (typeof value === 'number') {
    return isNaN(value) ? null : value;
  }
  if (value === null || value === undefined || value === '') {
    return null;
  }
  const parsed = parseFloat(String(value).replace('%', '').trim());
  return isNaN(parsed) ? null : parsed;
}

/**
 * Builds one student's progress report entirely in memory.
 * Returns the rows to write plus the formatting to apply, both relative to the
 * first row of the block, so callers can write many reports in one batch.
 */
function buildStudentReportBlock_(student, gradesResult, attendanceResult, grading) {
  const gradingContext = grading || loadGradingContext_();
  const studentName = `${student[1]} ${student[2]}`;
  const rows = [];
  const formats = [];

  const setRow = function(offset, values) {
    while (rows.length <= offset) {
      rows.push([]);
    }
    rows[offset] = values;
  };

  setRow(0, [REPORT_TITLE, '', '', new Date()]);
  formats.push({ row: 0, col: 1, numCols: 4, bold: true, fontSize: 16 });

  setRow(1, ['Student:', studentName]);
  formats.push({ row: 1, col: 1, numCols: 2, bold: true });

  setRow(2, ['Grade Level:', student[4] || 'Not specified']);
  setRow(3, ['Class/Section:', student[5] || 'Not specified']);
  if (gradingContext.classLabel) setRow(4, ['Class / school year:', gradingContext.classLabel]);

  let current = 5;
  setRow(current, ['GRADE SUMMARY:']);
  formats.push({ row: current, col: 1, numCols: 1, bold: true, fontSize: 14 });
  current += 1;

  const grades = gradesResult.grades || [];

  if (grades.length > 0) {
    const gradeHeaders = ['Assignment', 'Subject', 'Score', 'Total Points', 'Percentage', 'Letter Grade'];
    setRow(current, gradeHeaders);
    formats.push({ row: current, col: 1, numCols: gradeHeaders.length, bold: true });
    current += 1;

    grades.forEach(grade => {
      const assignmentId = grade[2];
      const assignment = (gradesResult.assignments || {})[assignmentId] ||
        { name: 'Unknown', subject: 'Unknown' };

      // A blank or non-numeric Percentage cell must not take down the whole report
      const percentage = toNumber_(grade[5]);

      setRow(current, [
        assignment.name,
        assignment.subject,
        grade[3], // Score
        grade[4], // Total Points
        percentage === null ? '' : `${percentage.toFixed(1)}%`, // Percentage
        grade[6] // Letter Grade
      ]);
      current += 1;
    });

    const weighted = computeWeightedGrade_(grades, gradesResult.assignments || {}, gradingContext.categories);

    current += 1;
    setRow(current, ['WEIGHTED CATEGORY BREAKDOWN:']);
    formats.push({ row: current, col: 1, numCols: 1, bold: true, fontSize: 14 });
    current += 1;

    const categoryHeaders = ['Category', 'Weight', 'Marks', 'Category Average', 'Counted'];
    setRow(current, categoryHeaders);
    formats.push({ row: current, col: 1, numCols: categoryHeaders.length, bold: true });
    current += 1;

    weighted.categories.forEach(category => {
      setRow(current, [
        category.name,
        `${category.weight}%`,
        category.markCount,
        category.average === null ? 'No marks' : `${category.average.toFixed(1)}%`,
        category.counted ? `Yes (${category.effectiveWeight}% of the total)` : 'No'
      ]);
      current += 1;
    });

    current += 1;

    if (weighted.percentage === null) {
      setRow(current, ['OVERALL GRADE:', 'Not calculated — see the notes below']);
    } else {
      const overallGrade = getLetterGrade(weighted.percentage, gradingContext.bands);
      setRow(current, ['OVERALL GRADE:', `${weighted.percentage.toFixed(1)}% (${overallGrade})`]);
    }
    formats.push({ row: current, col: 1, numCols: 2, bold: true, background: '#e8f0fe' });

    weighted.notes.forEach(note => {
      current += 1;
      setRow(current, ['Note:', note]);
    });

  } else {
    setRow(current, ['No grades recorded yet.']);
  }

  current += 3;

  setRow(current, ['ATTENDANCE SUMMARY:']);
  formats.push({ row: current, col: 1, numCols: 1, bold: true, fontSize: 14 });
  current += 1;

  const attendance = attendanceResult.attendance || [];

  if (attendance.length > 0) {
    const summary = attendanceResult.summary || attendanceSummary_(attendance);

    setRow(current, ['Total Days Recorded:', summary.total]);
    setRow(current + 1, ['Present:', summary.present]);
    setRow(current + 2, ['Absent:', summary.absent]);
    setRow(current + 3, ['Tardy:', summary.tardy]);
    setRow(current + 4, ['Excused:', summary.excused]);
    setRow(current + 5, ['Attendance Rate:', `${summary.rate.toFixed(1)}% (present or tardy)`]);

  } else {
    setRow(current, ['No attendance records found.']);
  }

  return { rows: rows, formats: formats, studentName: studentName };
}

/**
 * Writes one or more report blocks to the Reports sheet in a handful of batched calls
 * (one setValues plus one call per formatting attribute), regardless of student count.
 * Blocks are separated by a single blank row, matching the previous row-by-row layout.
 */
function writeReportBlocks_(reportsSheet, blocks, startRow) {
  const values = [];
  const fontWeights = [];
  const fontSizes = [];
  const backgrounds = [];

  const blankRow = function() {
    values.push(new Array(REPORT_BLOCK_WIDTH).fill(''));
    fontWeights.push(new Array(REPORT_BLOCK_WIDTH).fill('normal'));
    fontSizes.push(new Array(REPORT_BLOCK_WIDTH).fill(10));
    backgrounds.push(new Array(REPORT_BLOCK_WIDTH).fill(null));
  };

  blocks.forEach((block, blockIndex) => {
    if (blockIndex > 0) {
      blankRow();
    }

    const offset = values.length;

    block.rows.forEach(row => {
      const padded = [];
      for (let col = 0; col < REPORT_BLOCK_WIDTH; col++) {
        const value = row[col];
        padded.push(value === undefined || value === null ? '' : sanitizeCellValue_(value));
      }
      values.push(padded);
      fontWeights.push(new Array(REPORT_BLOCK_WIDTH).fill('normal'));
      fontSizes.push(new Array(REPORT_BLOCK_WIDTH).fill(10));
      backgrounds.push(new Array(REPORT_BLOCK_WIDTH).fill(null));
    });

    block.formats.forEach(format => {
      const rowIndex = offset + format.row;
      if (rowIndex >= values.length) {
        return;
      }
      for (let i = 0; i < format.numCols; i++) {
        const colIndex = format.col - 1 + i;
        if (colIndex < 0 || colIndex >= REPORT_BLOCK_WIDTH) {
          continue;
        }
        if (format.bold) {
          fontWeights[rowIndex][colIndex] = 'bold';
        }
        if (format.fontSize) {
          fontSizes[rowIndex][colIndex] = format.fontSize;
        }
        if (format.background) {
          backgrounds[rowIndex][colIndex] = format.background;
        }
      }
    });
  });

  if (values.length === 0) {
    return 0;
  }

  const range = reportsSheet.getRange(startRow, 1, values.length, REPORT_BLOCK_WIDTH);
  range.setValues(values);
  range.setFontWeights(fontWeights);
  range.setFontSizes(fontSizes);
  range.setBackgrounds(backgrounds);

  reportsSheet.autoResizeColumns(1, REPORT_BLOCK_WIDTH);

  return values.length;
}


// ---------------------------------------------------------------------------------------------
// Progress reports, at-risk students and class statistics
// ---------------------------------------------------------------------------------------------

/** Sidebar: appends one student's progress report to the Progress Reports sheet. */
function generateStudentProgressReport(studentId) {
  return runAction_(() => {
    const students = loadStudents_();
    const student = students.filter(row => sameId_(row[STU.ID], studentId))[0];
    if (!student) throw userError_(blank_(studentId) ? 'Choose a student.' : `Student ${String(studentId).trim()} was not found. Refresh the list and try again.`);
    const gradeBook = loadGradeBook_();
    const attendanceBook = loadAttendanceBook_();
    const block = buildStudentReportBlock_(student, getStudentGrades(student[STU.ID], gradeBook), getStudentAttendance(student[STU.ID], attendanceBook), loadGradingContext_());
    const reportsSheet = reportSheet_();
    const reportStartRow = reportsSheet.getLastRow() + 2;
    writeReportBlocks_(reportsSheet, [block], reportStartRow);
    return {
      success: true,
      message: `Progress report generated for ${block.studentName}`,
      reportLocation: `${REPORTS_SHEET_NAME} sheet, starting at row ${reportStartRow}`,
    };
  }, { lock: true });
}

/** Sidebar: rebuilds the Progress Reports sheet with a report for every student. */
function createAllProgressReports() {
  return runAction_(() => {
    const students = loadStudents_();
    if (!students.length) throw userError_('There are no students yet, so there are no reports to generate.');
    const gradeBook = loadGradeBook_();
    const attendanceBook = loadAttendanceBook_();
    const grading = loadGradingContext_();
    const blocks = students.map(student => buildStudentReportBlock_(student, getStudentGrades(student[STU.ID], gradeBook),
      getStudentAttendance(student[STU.ID], attendanceBook), grading));
    const reportsSheet = reportSheet_();
    reportsSheet.clear();
    writeReportBlocks_(reportsSheet, blocks, 2);
    return {
      success: true,
      count: blocks.length,
      message: `Generated progress reports for ${plural_(blocks.length, 'student')} on the "${REPORTS_SHEET_NAME}" sheet (rebuilt; earlier reports on it were replaced).`,
    };
  }, { lock: true });
}

/** Menu: Generate Progress Reports. */
function generateAllProgressReports() {
  const ui = SpreadsheetApp.getUi();
  const result = createAllProgressReports();
  ui.alert(result.success ? 'Progress reports' : 'ProgressFlow', result.message, ui.ButtonSet.OK);
}

/** The Progress Reports sheet; a sheet of that name that ProgressFlow did not write is refused. */
function reportSheet_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName(REPORTS_SHEET_NAME);
  if (!sheet) return spreadsheet.insertSheet(REPORTS_SHEET_NAME);
  if (sheet.getLastRow() > 0) {
    const firstColumn = sheet.getRange(1, 1, Math.min(sheet.getLastRow(), 3), 1).getValues().map(row => cellText_(row[0]));
    if (firstColumn.indexOf(REPORT_TITLE) < 0) {
      throw userError_(`This spreadsheet already has a sheet named "${REPORTS_SHEET_NAME}" that was not created by ProgressFlow. Rename that sheet and try again.`);
    }
  }
  return sheet;
}

/**
 * Sidebar: lists the students whose weighted overall grade is below the at-risk threshold on the
 * "At-Risk Students" sheet (rebuilt each time).
 */
function flagAtRiskStudents() {
  return runAction_(() => {
    const threshold = getSettings().atRiskThreshold;
    const students = loadStudents_();
    const gradeBook = loadGradeBook_();
    const grading = loadGradingContext_();
    const timeZone = spreadsheetTimeZone_();
    const atRisk = [];
    // Students whose marks all sit in unweighted categories cannot be scored against the threshold;
    // they are counted and reported rather than flagged.
    let notAssessed = 0;
    students.forEach(student => {
      const grades = gradeBook.gradesByStudent[normalizeId_(student[STU.ID])] || [];
      if (!grades.length) return;
      const weighted = computeWeightedGrade_(grades, gradeBook.assignments, grading.categories);
      if (weighted.percentage === null) {
        notAssessed++;
        return;
      }
      if (weighted.percentage < threshold) {
        atRisk.push({
          id: student[STU.ID],
          name: `${student[STU.FIRST]} ${student[STU.LAST]}`,
          percentage: Math.round(weighted.percentage * 10) / 10,
          label: getLetterGrade(weighted.percentage, grading.bands),
          gradeCount: weighted.markCount,
        });
      }
    });

    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    const headers = ['Student ID', 'Student Name', 'Weighted Average (%)', 'Grade', 'Number of Grades', 'Status', 'Date Flagged'];
    let sheet = spreadsheet.getSheetByName(AT_RISK_SHEET_NAME);
    if (sheet && sheet.getLastRow() > 0 && !hasHeader_(sheet, headers[0])) {
      throw userError_(`This spreadsheet already has a sheet named "${AT_RISK_SHEET_NAME}" that was not created by ProgressFlow. Rename that sheet and try again.`);
    }
    if (!sheet) sheet = spreadsheet.insertSheet(AT_RISK_SHEET_NAME);
    sheet.clear();
    ensureWidth_(sheet, headers.length);
    ensureHeight_(sheet, atRisk.length + 1);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#ea4335').setFontColor('white');
    if (atRisk.length) {
      const flagged = dateFromDayKey_(todayKey_(timeZone), timeZone);
      const range = sheet.getRange(2, 1, atRisk.length, headers.length);
      range.setValues(atRisk.map(student => [asText_(student.id), asText_(student.name), student.percentage, student.label, student.gradeCount, 'At Risk', flagged]));
      range.setBackgrounds(atRisk.map(student => {
        let color = '#ffcdd2'; // light red
        if (student.percentage < 60) color = '#f8bbd9'; // pink
        if (student.percentage < 50) color = '#ffab91'; // light orange
        return headers.map(() => color);
      }));
      sheet.getRange(2, headers.length, atRisk.length, 1).setNumberFormat('yyyy-mm-dd');
    }
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, headers.length);

    let message = `Flagged ${plural_(atRisk.length, 'at-risk student')} (weighted average below ${threshold}%) on the "${AT_RISK_SHEET_NAME}" sheet`;
    if (notAssessed > 0) {
      message += `. ${notAssessed} student(s) have marks only in categories weighted 0%, so no weighted average could be calculated for them`;
    }
    return { success: true, message: message + '.', count: atRisk.length, notAssessed: notAssessed };
  }, { lock: true });
}

/**
 * Menu: Flag At-Risk Students. flagAtRiskStudents is a sidebar API function: it hands a result object back to
 * google.script.run, so wired straight to a menu item its outcome would go nowhere; this reports it either way.
 */
function flagAtRiskStudentsFromMenu() {
  const ui = SpreadsheetApp.getUi();
  const result = flagAtRiskStudents();
  ui.alert('Flag At-Risk Students', String((result && result.message) || 'Done.'), ui.ButtonSet.OK);
}

// ---------------------------------------------------------------------------------------------
// Class statistics
// ---------------------------------------------------------------------------------------------

/**
 * Overall (weighted) grade of every student that has one, from the single read of the sheets.
 * Returns { results: [{ student, percentage }], withoutGrade: number } where withoutGrade counts students with marks
 * but no weighted grade.
 */
function overallGrades_(students, gradeBook, grading) {
  const results = [];
  let withoutGrade = 0;
  students.forEach(student => {
    const grades = gradeBook.gradesByStudent[normalizeId_(student[STU.ID])] || [];
    if (!grades.length) return;
    const weighted = computeWeightedGrade_(grades, gradeBook.assignments, grading.categories);
    if (weighted.percentage === null) withoutGrade++;
    else results.push({ student: student, percentage: weighted.percentage });
  });
  return { results: results, withoutGrade: withoutGrade };
}

/**
 * The figures on the sidebar's Overview tab. The class average is the mean of every student's overall (weighted) grade,
 * the same grade the at-risk list and the reports use.
 */
function getClassStatistics() {
  return runAction_(() => {
    const students = loadStudents_();
    const gradeBook = loadGradeBook_();
    const attendanceBook = loadAttendanceBook_();
    const grading = loadGradingContext_();
    const overall = overallGrades_(students, gradeBook, grading);
    const attendance = attendanceSummary_(attendanceBook.rows);
    const threshold = getSettings().atRiskThreshold;
    const average = overall.results.length
      ? overall.results.reduce((sum, item) => sum + item.percentage, 0) / overall.results.length
      : null;
    return {
      success: true,
      stats: {
        totalStudents: students.length,
        totalAssignments: Object.keys(gradeBook.assignments).length,
        averageGrade: average === null ? 0 : Math.round(average * 10) / 10,
        hasAverage: average !== null,
        attendanceRate: attendance.rate === null ? 0 : attendance.rate,
        atRiskStudents: overall.results.filter(item => item.percentage < threshold).length,
        // Weighted-grading visibility: how the overall grades were arrived at, and
        // how many students the weighting could not produce a number for.
        weightedCategories: grading.categories.filter(category => category.weight > 0).length,
        usingDefaultCategories: grading.categoriesAreDefault,
        usingDefaultScale: grading.scaleIsDefault,
        gradeBands: grading.bands.length,
        studentsWithoutWeightedMarks: overall.withoutGrade,
      },
    };
  });
}

/**
 * How many students have each grade label: every student's overall (weighted) grade under the current grade scale,
 * highest band first.
 */
function getGradeDistribution() {
  return runAction_(() => {
    const students = loadStudents_();
    const gradeBook = loadGradeBook_();
    const grading = loadGradingContext_();
    const counts = {};
    overallGrades_(students, gradeBook, grading).results.forEach(item => {
      const label = getLetterGrade(item.percentage, grading.bands) || 'No Grade';
      counts[label] = (counts[label] || 0) + 1;
    });
    const distribution = {};
    grading.bands.forEach(band => {
      if (counts[band.label]) distribution[band.label] = counts[band.label];
    });
    Object.keys(counts).forEach(label => {
      if (!distribution[label]) distribution[label] = counts[label];
    });
    return { success: true, distribution: distribution };
  });
}

// ---------------------------------------------------------------------------------------------
// Grade scale and weighted categories
// ---------------------------------------------------------------------------------------------

/**
 * The scale ProgressFlow falls back to when the school has not defined one.
 * These are the cut-offs the add-on used before the scale became editable, so
 * an existing sheet keeps producing the same labels until a teacher changes it.
 */
function getDefaultGradeScale_() {
  return [
    { label: 'A+', min: 97, points: 4.3 },
    { label: 'A', min: 93, points: 4 },
    { label: 'A-', min: 90, points: 3.7 },
    { label: 'B+', min: 87, points: 3.3 },
    { label: 'B', min: 83, points: 3 },
    { label: 'B-', min: 80, points: 2.7 },
    { label: 'C+', min: 77, points: 2.3 },
    { label: 'C', min: 73, points: 2 },
    { label: 'C-', min: 70, points: 1.7 },
    { label: 'D+', min: 67, points: 1.3 },
    { label: 'D', min: 63, points: 1 },
    { label: 'D-', min: 60, points: 0.7 },
    { label: 'F', min: 0, points: 0 }
  ];
}
/**
 * Checks a proposed grade scale: labels are free text so any country's system
 * fits, but the bands must not overlap and together must cover 0-100.
 * Returns the bands sorted from highest to lowest minimum.
 */
function validateGradeScale_(bands) {
  if (!Array.isArray(bands) || bands.length === 0) {
    return { valid: false, message: 'Add at least one grade band before saving.' };
  }

  const cleaned = [];
  const seenMinimums = {};

  for (let i = 0; i < bands.length; i++) {
    const band = bands[i] || {};
    const label = String(band.label === undefined || band.label === null ? '' : band.label).trim();
    if (!label) {
      return { valid: false, message: 'Every band needs a label (band ' + (i + 1) + ' is blank).' };
    }

    const min = toNumber_(band.min);
    if (min === null || min < 0 || min > 100) {
      return { valid: false, message: 'The minimum percentage for "' + label + '" must be a number between 0 and 100.' };
    }

    const key = String(Math.round(min * 100));
    if (seenMinimums[key]) {
      return {
        valid: false,
        message: 'Two bands both start at ' + min + '%, so they overlap. Give every band a different minimum.'
      };
    }
    seenMinimums[key] = true;

    const points = toNumber_(band.points);
    cleaned.push({ label: label, min: min, points: points });
  }

  cleaned.sort((a, b) => b.min - a.min);

  if (cleaned[cleaned.length - 1].min !== 0) {
    return {
      valid: false,
      message: 'The lowest band must start at 0% so the scale covers every percentage from 0 to 100. ' +
        'The lowest band right now starts at ' + cleaned[cleaned.length - 1].min + '%.'
    };
  }

  return { valid: true, message: '', bands: cleaned };
}
/**
 * Returns the grade scale in use. Never throws: an unset or unreadable scale
 * falls back to the built-in one and says so, so callers always get bands.
 */
function getGradeScale() {
  const fallback = getDefaultGradeScale_();

  try {
    const raw = PropertiesService.getDocumentProperties().getProperty(GRADE_SCALE_KEY);

    if (!raw) {
      return {
        success: true,
        bands: fallback,
        isDefault: true,
        message: 'No school grade scale has been defined yet, so the built-in ' +
          fallback.length + '-band scale is in use. Edit it in ProgressFlow Settings.'
      };
    }

    const check = validateGradeScale_(JSON.parse(raw));
    if (!check.valid) {
      return {
        success: true,
        bands: fallback,
        isDefault: true,
        message: 'The saved grade scale could not be used (' + check.message +
          ') so the built-in scale is being applied. Re-save the scale in ProgressFlow Settings.'
      };
    }

    return { success: true, bands: check.bands, isDefault: false, message: '' };

  } catch (error) {
    console.error('Error reading grade scale:', error);
    return {
      success: true,
      bands: fallback,
      isDefault: true,
      message: 'The saved grade scale could not be read, so the built-in scale is being applied.'
    };
  }
}
function saveGradeScale(bands) {
  try {
    const check = validateGradeScale_(bands);
    if (!check.valid) {
      return { success: false, message: check.message };
    }

    PropertiesService.getDocumentProperties().setProperty(GRADE_SCALE_KEY, JSON.stringify(check.bands));

    return {
      success: true,
      bands: check.bands,
      message: 'Grade scale saved: ' + check.bands.length + ' band(s) covering 0-100%.'
    };

  } catch (error) {
    console.error('Error saving grade scale:', error);
    return { success: false, message: 'Failed to save grade scale: ' + error.message };
  }
}
/**
 * Finds the band a percentage falls into. Bands arrive sorted highest first,
 * so the first band whose minimum is met is the match.
 */
function gradeBandFor_(percentage, bands) {
  const value = toNumber_(percentage);
  if (value === null || !Array.isArray(bands) || bands.length === 0) {
    return null;
  }

  for (let i = 0; i < bands.length; i++) {
    if (value >= bands[i].min) {
      return bands[i];
    }
  }

  return bands[bands.length - 1];
}
/**
 * Label for a percentage under the school's grade scale.
 * Pass `bands` when grading many students so the scale is read only once.
 */
function getLetterGrade(percentage, bands) {
  const scale = bands || getGradeScale().bands;
  const band = gradeBandFor_(percentage, scale);
  return band ? band.label : '';
}
/**
 * The categories used before a teacher configures any: a single bucket worth
 * 100%, which reproduces a straight points average over every recorded mark.
 */
function getDefaultGradeCategories_() {
  return [{ name: UNCATEGORISED_CATEGORY, weight: 100 }];
}
/**
 * Checks proposed categories and returns them with weights totalling 100%.
 * Weights that do not add up are scaled rather than rejected, and the returned
 * message says so in plain words. An Uncategorised bucket is always present so
 * marks on assessments with no category are never dropped without mention.
 */
function validateGradeCategories_(categories) {
  if (!Array.isArray(categories) || categories.length === 0) {
    return { valid: false, message: 'Add at least one grade category before saving.' };
  }

  const cleaned = [];
  const seen = {};

  for (let i = 0; i < categories.length; i++) {
    const entry = categories[i] || {};
    const name = String(entry.name === undefined || entry.name === null ? '' : entry.name).trim();
    if (!name) {
      return { valid: false, message: 'Every category needs a name (row ' + (i + 1) + ' is blank).' };
    }

    const key = name.toLowerCase();
    if (seen[key]) {
      return { valid: false, message: 'Two categories are named "' + name + '". Category names must be unique.' };
    }
    seen[key] = true;

    const weight = toNumber_(entry.weight);
    if (weight === null || weight < 0) {
      return { valid: false, message: 'The weight for "' + name + '" must be a number of 0 or more.' };
    }

    cleaned.push({ name: name, weight: weight });
  }

  let total = 0;
  cleaned.forEach(category => {
    total += category.weight;
  });

  if (total <= 0) {
    return { valid: false, message: 'At least one category must carry a weight above 0%.' };
  }

  const notes = [];
  let normalised = false;

  if (Math.round(total * 100) !== 10000) {
    cleaned.forEach(category => {
      category.weight = Math.round((category.weight / total) * 10000) / 100;
    });
    normalised = true;
    notes.push('Weights added up to ' + (Math.round(total * 100) / 100) +
      '%, so they were scaled to total 100%.');
  }

  if (!cleaned.some(category => category.name.toLowerCase() === UNCATEGORISED_CATEGORY.toLowerCase())) {
    cleaned.push({ name: UNCATEGORISED_CATEGORY, weight: 0 });
    notes.push('Marks on assessments with no matching category are grouped under "' +
      UNCATEGORISED_CATEGORY + '", which was added at 0% — give it a weight if those marks should count.');
  }

  return { valid: true, message: notes.join(' '), categories: cleaned, normalised: normalised };
}
/**
 * Returns the weighted categories in use. Never throws: an unset or unreadable
 * configuration falls back to the single 100% bucket and says so.
 */
function getGradeCategories() {
  const fallback = getDefaultGradeCategories_();

  try {
    const raw = PropertiesService.getDocumentProperties().getProperty(GRADE_CATEGORIES_KEY);

    if (!raw) {
      return {
        success: true,
        categories: fallback,
        isDefault: true,
        message: 'No weighted categories have been set up, so every recorded mark counts in one "' +
          UNCATEGORISED_CATEGORY + '" category worth 100% — the same as a straight points average.'
      };
    }

    const check = validateGradeCategories_(JSON.parse(raw));
    if (!check.valid) {
      return {
        success: true,
        categories: fallback,
        isDefault: true,
        message: 'The saved categories could not be used (' + check.message +
          ') so a single 100% "' + UNCATEGORISED_CATEGORY + '" category is being applied.'
      };
    }

    return { success: true, categories: check.categories, isDefault: false, message: check.message };

  } catch (error) {
    console.error('Error reading grade categories:', error);
    return {
      success: true,
      categories: fallback,
      isDefault: true,
      message: 'The saved categories could not be read, so a single 100% "' +
        UNCATEGORISED_CATEGORY + '" category is being applied.'
    };
  }
}
function saveGradeCategories(categories) {
  try {
    const check = validateGradeCategories_(categories);
    if (!check.valid) {
      return { success: false, message: check.message };
    }

    PropertiesService.getDocumentProperties().setProperty(GRADE_CATEGORIES_KEY, JSON.stringify(check.categories));

    const message = 'Saved ' + check.categories.length + ' categories totalling 100%.' +
      (check.message ? ' ' + check.message : '');

    return { success: true, categories: check.categories, message: message };

  } catch (error) {
    console.error('Error saving grade categories:', error);
    return { success: false, message: 'Failed to save grade categories: ' + error.message };
  }
}
/**
 * Reads the grading rules ONCE so callers that grade every student do not
 * re-read document properties per student.
 */
function loadGradingContext_() {
  const scale = getGradeScale();
  const categories = getGradeCategories();
  const settings = getSettings();

  return {
    bands: scale.bands,
    scaleIsDefault: scale.isDefault,
    scaleMessage: scale.message,
    categories: categories.categories,
    categoriesAreDefault: categories.isDefault,
    categoriesMessage: categories.message,
    classLabel: [settings.className, settings.schoolYear].filter(part => part).join(' · ')
  };
}

/**
 * Weighted overall grade for one student, built from recorded marks only.
 *
 * Each category average is that category's earned points over its possible
 * points. The overall grade is the weighted mean of those averages. A category
 * the student has no marks in is excluded and its weight is shared across the
 * categories that do have marks — the excluded names and the renormalisation
 * are reported in `notes` so the UI can show them rather than quietly producing
 * a number.
 */
function computeWeightedGrade_(grades, assignments, categories) {
  const buckets = {};
  const order = [];

  const addBucket = function(name, weight) {
    const key = String(name).toLowerCase();
    if (buckets[key]) {
      return;
    }
    buckets[key] = { name: name, weight: weight, earnedPoints: 0, totalPoints: 0, markCount: 0 };
    order.push(key);
  };

  (categories || []).forEach(category => {
    addBucket(category.name, toNumber_(category.weight) || 0);
  });
  addBucket(UNCATEGORISED_CATEGORY, 0);

  const uncategorisedKey = UNCATEGORISED_CATEGORY.toLowerCase();
  let unusableMarks = 0;
  let markCount = 0;

  (grades || []).forEach(grade => {
    const assignment = (assignments || {})[grade[2]];
    const rawCategory = assignment && assignment.category ? String(assignment.category).trim() : '';
    let key = rawCategory.toLowerCase();
    if (!key || !buckets[key]) {
      key = uncategorisedKey;
    }

    const earned = toNumber_(grade[3]);
    const points = toNumber_(grade[4]);

    if (earned === null || points === null || points <= 0) {
      unusableMarks++;
      return;
    }

    // An assignment's Weightage (1.0 = normal) scales its points within its category.
    const weightage = assignment && assignment.weightage > 0 ? assignment.weightage : 1;
    buckets[key].earnedPoints += earned * weightage;
    buckets[key].totalPoints += points * weightage;
    buckets[key].markCount++;
    markCount++;
  });

  const rows = [];
  const excluded = [];
  let countedWeight = 0;

  order.forEach(key => {
    const bucket = buckets[key];
    const average = bucket.totalPoints > 0 ? (bucket.earnedPoints / bucket.totalPoints) * 100 : null;

    const row = {
      name: bucket.name,
      weight: bucket.weight,
      markCount: bucket.markCount,
      earnedPoints: bucket.earnedPoints,
      totalPoints: bucket.totalPoints,
      average: average === null ? null : Math.round(average * 10) / 10,
      counted: average !== null && bucket.weight > 0,
      effectiveWeight: 0
    };

    if (row.counted) {
      countedWeight += bucket.weight;
    } else if (bucket.weight > 0) {
      excluded.push(bucket.name);
    }

    rows.push({ row: row, average: average });
  });

  let percentage = null;
  if (countedWeight > 0) {
    let weightedSum = 0;
    rows.forEach(entry => {
      if (!entry.row.counted) {
        return;
      }
      const share = entry.row.weight / countedWeight;
      entry.row.effectiveWeight = Math.round(share * 10000) / 100;
      weightedSum += entry.average * share;
    });
    percentage = weightedSum;
  }

  const notes = [];

  if (markCount === 0) {
    notes.push('No usable marks are recorded for this student yet, so no overall grade is calculated.');
  }
  if (unusableMarks > 0) {
    notes.push(unusableMarks + ' recorded row(s) had no usable score or total points and were left out.');
  }
  if (excluded.length > 0) {
    notes.push('No marks yet in: ' + excluded.join(', ') +
      (countedWeight > 0 ?
        '. Those weights were shared across the categories that do have marks.' :
        '.'));
  }

  const uncategorisedRow = rows.map(entry => entry.row)
    .filter(row => row.name.toLowerCase() === uncategorisedKey)[0];
  if (uncategorisedRow && uncategorisedRow.markCount > 0 && uncategorisedRow.weight === 0) {
    notes.push(uncategorisedRow.markCount + ' mark(s) are on assessments with no matching category, so they sit in "' +
      UNCATEGORISED_CATEGORY + '" at 0% and do not change the overall grade.');
  }
  if (markCount > 0 && countedWeight === 0) {
    notes.push('Every recorded mark sits in a category weighted 0%, so no weighted overall grade can be calculated.');
  }

  return {
    categories: rows.map(entry => entry.row),
    percentage: percentage,
    countedWeight: Math.round(countedWeight * 100) / 100,
    excluded: excluded,
    renormalised: excluded.length > 0 && countedWeight > 0,
    markCount: markCount,
    unusableMarks: unusableMarks,
    notes: notes
  };
}

/**
 * Weighted grade for one student, ready for the sidebar: per-category rows, the
 * overall percentage and its band label, plus the notes explaining anything the
 * calculation had to leave out.
 */
function getStudentGradeBreakdown(studentId) {
  return runAction_(() => {
    const gradeBook = loadGradeBook_();
    const grading = loadGradingContext_();
    if (blank_(studentId)) throw userError_('Choose a student.');
    const gradesResult = getStudentGrades(studentId, gradeBook);

    const result = computeWeightedGrade_(gradesResult.grades, gradeBook.assignments, grading.categories);
    const band = result.percentage === null ? null : gradeBandFor_(result.percentage, grading.bands);

    return {
      success: true,
      categories: result.categories,
      percentage: result.percentage === null ? null : Math.round(result.percentage * 10) / 10,
      label: band ? band.label : '',
      gradePoint: band && band.points !== null && band.points !== undefined ? band.points : null,
      markCount: result.markCount,
      renormalised: result.renormalised,
      notes: result.notes,
      usingDefaultCategories: grading.categoriesAreDefault,
      usingDefaultScale: grading.scaleIsDefault,
      configMessage: grading.categoriesAreDefault ? grading.categoriesMessage : ''
    };

  });
}

/**
 * Weighted grade for every student, from a single read of Students, Grades and
 * Assignments.
 */
function getWeightedGradeSummary() {
  return runAction_(() => {
    const gradeBook = loadGradeBook_();
    const grading = loadGradingContext_();

    const students = loadStudents_().map(student => {
      const grades = gradeBook.gradesByStudent[normalizeId_(student[0])] || [];
      const result = computeWeightedGrade_(grades, gradeBook.assignments, grading.categories);
      const band = result.percentage === null ? null : gradeBandFor_(result.percentage, grading.bands);

      return {
        id: student[0],
        name: `${student[1] || ''} ${student[2] || ''}`.trim(),
        percentage: result.percentage === null ? null : Math.round(result.percentage * 10) / 10,
        label: band ? band.label : '',
        markCount: result.markCount,
        renormalised: result.renormalised,
        notes: result.notes
      };
    });

    return {
      success: true,
      students: students,
      categories: grading.categories,
      bandCount: grading.bands.length,
      usingDefaultCategories: grading.categoriesAreDefault,
      usingDefaultScale: grading.scaleIsDefault,
      categoriesMessage: grading.categoriesMessage,
      scaleMessage: grading.scaleMessage
    };

  });
}

/**
 * Returns the Ui, or null in contexts that have none (a trigger, for instance),
 * so a confirmation prompt can refuse rather than crash.
 */
function getUiSafe_() {
  try {
    return SpreadsheetApp.getUi();
  } catch (error) {
    return null;
  }
}

/**
 * YES/NO confirmation naming the sheet and the number of rows whose Letter
 * Grade cell is about to be overwritten.
 */
function confirmGradeRewrite_(rowCount) {
  const ui = getUiSafe_();

  if (!ui) {
    return {
      proceed: false,
      message: 'Letter grades were not rewritten: there is no UI available to confirm overwriting ' +
        rowCount + ' row(s). Run "Recalculate Letter Grades" from the ProgressFlow menu.'
    };
  }

  const response = ui.alert('Rewrite stored letter grades',
    'This overwrites the Letter Grade cell on ' + rowCount + ' row(s) of the "' + GRADES_SHEET_NAME +
    '" sheet using the current grade scale.\n\nScores, total points and percentages are not touched.\n\nContinue?',
    ui.ButtonSet.YES_NO);

  if (response !== ui.Button.YES) {
    return { proceed: false, message: 'Letter grades were left unchanged.' };
  }

  return { proceed: true, message: '' };
}

/**
 * Menu: Recalculate Letter Grades. Re-labels every recorded mark under the current grade scale, so a scale the
 * school edits applies to rows that were graded under the previous one. Asks first, reads the sheet once and
 * writes the Letter Grade column once.
 */
function recalculateLetterGrades() {
  const result = runAction_(() => {
    const table = readTable_('grades');
    if (!table.rows.length) return { success: true, updated: 0, skipped: 0, message: 'There are no recorded marks to re-label yet.' };
    const confirmation = confirmGradeRewrite_(table.rows.length);
    if (!confirmation.proceed) return { success: false, cancelled: true, message: confirmation.message };

    const sheet = table.sheet;
    const rowCount = sheet.getLastRow() - 1;
    const percentages = sheet.getRange(2, GRD.PERCENT + 1, rowCount, 1).getValues();
    const letters = sheet.getRange(2, GRD.LETTER + 1, rowCount, 1).getValues();
    const bands = getGradeScale().bands;
    let changed = 0;
    let skipped = 0;
    const labels = percentages.map((cell, index) => {
      const percentage = toNumber_(cell[0]);
      if (percentage === null) {
        if (!blank_(letters[index][0]) || !blank_(cell[0])) skipped++;
        return [letters[index][0]];
      }
      const label = getLetterGrade(percentage, bands);
      if (label !== letters[index][0]) changed++;
      return [label];
    });
    sheet.getRange(2, GRD.LETTER + 1, rowCount, 1).setValues(labels);
    return {
      success: true,
      updated: changed,
      skipped: skipped,
      message: `Re-labelled ${plural_(table.rows.length, 'recorded mark')}; ${changed} label(s) changed` +
        (skipped > 0 ? `, ${skipped} row(s) had no usable percentage and were left alone` : '') + '.',
    };
  }, { lock: true });
  const ui = getUiSafe_();
  if (ui && !result.cancelled) ui.alert('Recalculate Letter Grades', result.message, ui.ButtonSet.OK);
  return result;
}


// ---------------------------------------------------------------------------------------------
// Settings (document properties: shared by everyone who edits this spreadsheet)
// ---------------------------------------------------------------------------------------------

function getSettings() {
  const properties = PropertiesService.getDocumentProperties();
  const threshold = parseInt(properties.getProperty(SETTING_KEYS.atRiskThreshold), 10);
  return {
    atRiskThreshold: threshold >= 1 && threshold <= 100 ? threshold : 70,
    className: String(properties.getProperty(SETTING_KEYS.className) || '').trim(),
    schoolYear: String(properties.getProperty(SETTING_KEYS.schoolYear) || '').trim(),
  };
}

/** Saves the settings that are sent; settings that are not sent keep their value. */
function saveSettings(settings) {
  return runAction_(() => {
    const input = settings || {};
    const values = getSettings();
    const has = field => input[field] !== undefined && input[field] !== null;
    if (has('atRiskThreshold')) {
      const threshold = numberInRange_(input.atRiskThreshold, 'At-risk threshold', 1, 100);
      if (Math.round(threshold) !== threshold) throw userError_('At-risk threshold must be a whole number from 1 to 100.');
      values.atRiskThreshold = threshold;
    }
    if (has('className')) {
      values.className = String(input.className).trim();
      if (values.className.length > 100) throw userError_('Class name must be 100 characters or fewer.');
    }
    if (has('schoolYear')) {
      values.schoolYear = String(input.schoolYear).trim();
      if (values.schoolYear.length > 20) throw userError_('School year must be 20 characters or fewer.');
    }
    const properties = PropertiesService.getDocumentProperties();
    properties.setProperties({
      [SETTING_KEYS.atRiskThreshold]: String(values.atRiskThreshold),
      [SETTING_KEYS.className]: values.className,
      [SETTING_KEYS.schoolYear]: values.schoolYear,
    });
    LEGACY_SETTING_KEYS.forEach(key => properties.deleteProperty(key));
    return { success: true, settings: values, message: 'Settings saved.' };
  }, { lock: true });
}

// ---------------------------------------------------------------------------------------------
// Export
// ---------------------------------------------------------------------------------------------

/**
 * Sidebar: the columns an export can include (headers of the Students, Grades and Attendance sheets), with the
 * private ones flagged so the user can choose before anything leaves the sheets.
 */
function getExportInfo() {
  return runAction_(() => {
    const tables = ['students', 'grades', 'attendance'].map(key => readTable_(key));
    const headers = [];
    ['students', 'grades', 'attendance'].forEach(key => TABLES[key].headers.forEach(header => {
      if (headers.indexOf(header) < 0) headers.push(header);
    }));
    return {
      success: true,
      headers: headers,
      sensitiveHeaders: headers.filter(header => SENSITIVE_EXPORT_COLUMNS.indexOf(header) >= 0),
      studentCount: tables[0].rows.length,
      gradeCount: tables[1].rows.length,
      attendanceCount: tables[2].rows.length,
    };
  });
}

/**
 * Sidebar: exports the Students, Grades and Attendance sheets as one CSV file in the "ProgressFlow Exports" folder of the
 * user's Drive (a folder ProgressFlow creates; the file is set to private).
 * options: { confirmed: true, excludeColumns: [header names] }. Without confirmed the call only returns what would be
 * exported. A dialog then names every sensitive column that is still included.
 */
function exportProgressData(options) {
  return runAction_(() => {
    const settings = options || {};
    const info = getExportInfo();
    if (!info.success) return info;
    const excluded = Array.isArray(settings.excludeColumns) ? settings.excludeColumns.map(String) : [];
    const includedSensitive = info.sensitiveHeaders.filter(header => excluded.indexOf(header) < 0);
    if (!info.studentCount && !info.gradeCount && !info.attendanceCount) throw userError_('There is nothing to export yet: the sheets have no records.');
    if (!toBoolean_(settings.confirmed)) {
      return {
        success: false,
        requiresConfirmation: true,
        headers: info.headers,
        sensitiveHeaders: info.sensitiveHeaders,
        includedSensitive: includedSensitive,
        message: 'Review which columns will be exported before continuing.',
      };
    }
    const ui = getUiSafe_();
    if (!ui) throw userError_('The export needs your confirmation in the spreadsheet, and no window is available to ask in.');
    const answer = ui.alert(
      'Confirm student data export',
      `This creates a CSV file in your Google Drive with ${plural_(info.studentCount, 'student')}, ${plural_(info.gradeCount, 'mark')} and ` +
      `${plural_(info.attendanceCount, 'attendance record')}.\n\n` +
      (includedSensitive.length
        ? `It WILL include these private columns:\n  ${includedSensitive.join('\n  ')}\n\n`
        : 'No private columns are included.\n\n') +
      'The file is created private to you, but anyone you later share it with gets everything in it.\n\nExport now?',
      ui.ButtonSet.YES_NO);
    if (answer !== ui.Button.YES) return { success: false, cancelled: true, message: 'Export cancelled. No file was created.' };

    const timeZone = spreadsheetTimeZone_();
    const sections = [['STUDENTS DATA', 'students'], ['GRADES DATA', 'grades'], ['ATTENDANCE DATA', 'attendance']].map(pair => {
      const spec = TABLES[pair[1]];
      const keep = [];
      spec.headers.forEach((header, index) => {
        if (excluded.indexOf(header) < 0) keep.push(index);
      });
      const rows = readTable_(pair[1]).rows.map(entry => entry.values);
      const lines = [spec.headers].concat(rows).map(row => keep.map(index => csvCell_(row[index])).join(','));
      return `${pair[0]}\n${keep.length ? lines.join('\n') : '(every column was excluded)'}`;
    });
    const fileName = `progress_data_${todayKey_(timeZone)}.csv`;
    const file = getExportFolder_().createFile(Utilities.newBlob(sections.join('\n\n'), 'text/csv', fileName));
    // A file full of student records must not rely on Drive's defaults.
    let sharingNote = 'The file is private to you.';
    try {
      file.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
    } catch (error) {
      sharingNote = `WARNING: the file was created but its sharing could not be set to private (${error && error.message}). Check it in Drive before sharing.`;
    }
    return {
      success: true,
      message: `Exported to "${EXPORT_FOLDER_NAME}" in your Drive. ${sharingNote}`,
      fileUrl: file.getUrl(),
      fileName: file.getName(),
      excludedColumns: excluded,
      includedSensitive: includedSensitive,
    };
  });
}

/** The "ProgressFlow Exports" folder (created when missing). */
function getExportFolder_() {
  const existing = DriveApp.getFoldersByName(EXPORT_FOLDER_NAME);
  return existing.hasNext() ? existing.next() : DriveApp.createFolder(EXPORT_FOLDER_NAME);
}

/** One CSV field: every cell quoted; text that starts with a formula character is not altered (dates are already text). */
function csvCell_(value) {
  const text = value === null || value === undefined ? '' : String(value);
  return `"${text.replace(/"/g, '""')}"`;
}

// ---------------------------------------------------------------------------------------------
// Sheet access
// ---------------------------------------------------------------------------------------------

function runAction_(action, options) {
  const lock = options && options.lock ? LockService.getDocumentLock() : null;
  if (lock && !lock.tryLock(20000)) {
    return { success: false, message: 'Another ProgressFlow update is in progress. Please try again in a few seconds.' };
  }
  try {
    return action();
  } catch (error) {
    if (error && error.name === NOT_SET_UP) return { success: false, notSetUp: true, message: error.message };
    if (error && error.name === USER_ERROR) return { success: false, message: error.message };
    throw error;
  } finally {
    if (lock) lock.releaseLock();
  }
}

function userError_(message) {
  const error = new Error(message);
  error.name = USER_ERROR;
  return error;
}

function notSetUpError_() {
  const error = new Error('ProgressFlow is not set up in this spreadsheet yet. Click "Set up ProgressFlow" in the sidebar, ' +
    'or choose Extensions > ProgressFlow > Initialize Student Tracker.');
  error.name = NOT_SET_UP;
  return error;
}

function foreignSheetError_(spec) {
  return userError_(`This spreadsheet already has a sheet named "${spec.name}" that was not created by ProgressFlow ` +
    `(cell A1 should be "${spec.headers[0]}"). Rename that sheet, then run Initialize Student Tracker again.`);
}

/**
 * Data rows of a ProgressFlow sheet as { id, rowNumber, values }. Values are plain: dates become text
 * (yyyy-MM-dd, or yyyy-MM-dd HH:mm when they carry a time) in the spreadsheet's time zone. Rows without content are skipped.
 */
function readTable_(key) {
  const spec = TABLES[key];
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(spec.name);
  if (!sheet || sheet.getLastRow() === 0) throw notSetUpError_();
  if (!hasHeader_(sheet, spec.headers[0])) throw foreignSheetError_(spec);
  const lastRow = sheet.getLastRow();
  const timeZone = spreadsheetTimeZone_();
  const width = spec.headers.length;
  const values = lastRow > 1 ? readBlock_(sheet, 2, lastRow - 1, width) : [];
  const rows = [];
  values.forEach((row, index) => {
    if (!row.some(value => cellText_(value) !== '')) return;
    const plain = row.map(value => plainValue_(value, timeZone));
    rows.push({ id: cellText_(row[0]), rowNumber: index + 2, values: plain });
  });
  return { sheet: sheet, spec: spec, rows: rows };
}

function findRow_(table, id, label) {
  if (blank_(id)) throw userError_(`Choose a ${label.toLowerCase()}.`);
  const entry = table.rows.filter(row => sameId_(row.id, id))[0];
  if (!entry) throw userError_(`${label} ${String(id).trim()} was not found. Refresh the list and try again.`);
  return entry;
}

function readBlock_(sheet, row, numRows, width) {
  const columns = Math.min(width, sheet.getMaxColumns());
  return sheet.getRange(row, 1, numRows, columns).getValues().map(values => {
    while (values.length < width) values.push('');
    return values;
  });
}

function hasHeader_(sheet, firstHeader) {
  return cellText_(sheet.getRange(1, 1).getValue()).toLowerCase() === firstHeader.toLowerCase();
}

function appendRows_(sheet, rows) {
  const firstRow = sheet.getLastRow() + 1;
  ensureWidth_(sheet, rows[0].length);
  ensureHeight_(sheet, firstRow + rows.length - 1);
  sheet.getRange(firstRow, 1, rows.length, rows[0].length).setValues(rows);
}

function ensureWidth_(sheet, width) {
  const columns = sheet.getMaxColumns();
  if (columns < width) sheet.insertColumnsAfter(columns, width - columns);
}

function ensureHeight_(sheet, height) {
  const rows = sheet.getMaxRows();
  if (rows < height) sheet.insertRowsAfter(rows, height - rows);
}

// ---------------------------------------------------------------------------------------------
// IDs
// ---------------------------------------------------------------------------------------------

/**
 * Returns the next sequential record ID for a sheet.
 * Takes the highest suffix already present in the ID column and the highest
 * ever issued (persisted in document properties), then adds one — so an ID
 * is never reused, even after rows are deleted.
 */
function nextRecordId_(sheet, prefix, padding) {
  let max = 0;

  if (sheet && sheet.getLastRow() > 1) {
    const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, 1).getValues();
    for (let i = 0; i < values.length; i++) {
      const id = String(values[i][0] || '');
      if (id.indexOf(prefix) === 0) {
        const n = parseInt(id.substring(prefix.length), 10);
        if (!isNaN(n) && n > max) max = n;
      }
    }
  }

  const props = PropertiesService.getDocumentProperties();
  const key = 'PROGRESSFLOW_SEQ_' + prefix;
  const issued = parseInt(props.getProperty(key) || '0', 10);
  if (!isNaN(issued) && issued > max) max = issued;

  const next = max + 1;
  props.setProperty(key, String(next));

  return prefix + String(next).padStart(padding, '0');
}

function generateStudentId(sheet) {
  return nextRecordId_(sheet, 'STU', 9);
}

function generateAssignmentId(sheet) {
  return nextRecordId_(sheet, 'ASG', 9);
}

/** Grades and attendance share one counter, so a Record ID is unique across both sheets. */
function generateRecordId(sheet) {
  return nextRecordId_(sheet, 'REC', 9);
}

// ---------------------------------------------------------------------------------------------
// Values and dates
// ---------------------------------------------------------------------------------------------

function blank_(value) {
  return value === undefined || value === null || String(value).trim() === '';
}

function requireText_(value, label) {
  if (blank_(value)) throw userError_(`${label} is required.`);
  return String(value).trim();
}

/** Text typed by the user is stored as text, never as a formula. */
function asText_(value) {
  const text = value === null || value === undefined ? '' : String(value).trim();
  return sanitizeCellValue_(text);
}

/** Labels that look like numbers (grade level 10, a phone number) are kept as text (a leading apostrophe, which Sheets does not show) so zeros and "+" survive. */
function asLabel_(value) {
  const text = blank_(value) ? '' : String(value).trim();
  return text ? `'${text}` : '';
}

function optionalEmail_(value, label) {
  const email = blank_(value) ? '' : String(value).trim();
  if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw userError_(`${label}: "${email}" is not a valid email address.`);
  return email;
}

function numberInRange_(value, label, min, max) {
  const number = typeof value === 'number' ? value : Number(String(value).trim());
  if (!isFinite(number) || number < min || number > max) {
    throw userError_(max === Infinity ? `${label} must be a number of ${min} or more.` : `${label} must be a number from ${min} to ${max}.`);
  }
  return number;
}

function optionalDate_(value, label, timeZone) {
  const parsed = parseDayInput_(value, label, timeZone);
  return parsed ? parsed.date : '';
}

function canonical_(text, allowed) {
  const lower = String(text).toLowerCase();
  return allowed.filter(item => item.toLowerCase() === lower)[0] || text;
}

function toBoolean_(value) {
  return value === true || /^(true|on|yes|1)$/i.test(String(value).trim());
}

function cellText_(value) {
  if (value === null || value === undefined) return '';
  if (isDate_(value)) return Utilities.formatDate(value, spreadsheetTimeZone_(), 'yyyy-MM-dd');
  return String(value).trim();
}

/** A cell value google.script.run can deliver: dates become text in the spreadsheet's time zone. */
function plainValue_(value, timeZone) {
  if (!isDate_(value)) return value;
  const day = Utilities.formatDate(value, timeZone, 'yyyy-MM-dd');
  const time = Utilities.formatDate(value, timeZone, 'HH:mm');
  return time === '00:00' ? day : `${day} ${time}`;
}

function isDate_(value) {
  return Object.prototype.toString.call(value) === '[object Date]' && !isNaN(value.getTime());
}

function sameId_(a, b) {
  return normalizeId_(a) === normalizeId_(b);
}

function normalizeId_(id) {
  return id === null || id === undefined ? '' : String(id).trim().toUpperCase();
}

function spreadsheetTimeZone_() {
  return SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone() || Session.getScriptTimeZone();
}

/** True for a real calendar date written as YYYY-MM-DD. */
function isDayKey_(text) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(text))) return false;
  const parts = String(text).split('-').map(Number);
  const date = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));
  return date.getUTCFullYear() === parts[0] && date.getUTCMonth() === parts[1] - 1 && date.getUTCDate() === parts[2];
}

function todayKey_(timeZone) {
  return Utilities.formatDate(new Date(), timeZone, 'yyyy-MM-dd');
}

/** Midnight in the spreadsheet's time zone of a YYYY-MM-DD day. */
function dateFromDayKey_(key, timeZone) {
  return Utilities.parseDate(key, timeZone, 'yyyy-MM-dd');
}

/** Parses a date picker value (YYYY-MM-DD) as a day in the spreadsheet's time zone; blank gives null. */
function parseDayInput_(value, label, timeZone) {
  if (isDate_(value)) value = Utilities.formatDate(value, timeZone, 'yyyy-MM-dd');
  if (blank_(value)) return null;
  const text = String(value).trim();
  if (!isDayKey_(text)) throw userError_(`${label} must be a valid date (YYYY-MM-DD).`);
  return { key: text, date: dateFromDayKey_(text, timeZone) };
}

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

function formatDayText_(key) {
  if (!isDayKey_(key)) return key || '';
  const parts = key.split('-').map(Number);
  return `${MONTHS[parts[1] - 1]} ${parts[2]}, ${parts[0]}`;
}

function plural_(count, word) {
  return `${count} ${word}${count === 1 ? '' : 's'}`;
}

function listText_(items) {
  if (items.length <= 1) return items.join('');
  return `${items.slice(0, -1).join(', ')} and ${items[items.length - 1]}`;
}

/**
 * Stops text that starts with = + - or @ (leading spaces ignored) from becoming a formula when written to a
 * cell: a leading apostrophe stores it as text. Plain numbers are left alone.
 */
function sanitizeCellValue_(value) {
  if (typeof value !== 'string') {
    return value;
  }
  // A plain number, signed or not, cannot be a formula. Left alone so "-2" stays a number rather than becoming text.
  if (/^[+-]?\d+(\.\d+)?([eE][+-]?\d+)?$/.test(value.trim())) {
    return value;
  }
  // The formula parser ignores leading whitespace, so look past it.
  if (/^\s*[=+\-@]/.test(value)) {
    return "'" + value;
  }
  return value;
}
