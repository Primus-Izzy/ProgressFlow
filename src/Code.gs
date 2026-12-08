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
const SETTINGS_SHEET_NAME = 'ProgressFlow Settings';

// Bucket that catches marks on assessments whose Category cell is blank or does
// not match a configured category. It is always present so no recorded mark is
// silently dropped from the weighted calculation.
const UNCATEGORISED_CATEGORY = 'Uncategorised';

// Document-property keys for the two teacher-configurable grading rules
const GRADE_CATEGORIES_KEY = 'PF_GRADE_CATEGORIES';
const GRADE_SCALE_KEY = 'PF_GRADE_SCALE_BANDS';

function onInstall(e) {
  onOpen(e);
}

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createAddonMenu()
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
  const html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('ProgressFlow - Student Progress Tracker')
    .setWidth(380);
  SpreadsheetApp.getUi().showSidebar(html);
}

function openSettings() {
  const html = HtmlService.createHtmlOutputFromFile('Settings')
    .setTitle('ProgressFlow Settings')
    .setWidth(400);
  SpreadsheetApp.getUi().showSidebar(html);
}

function initializeStudentTracker() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  
  try {
    const studentsSheet = getOrCreateSheet(STUDENTS_SHEET_NAME);
    
    if (studentsSheet.getLastRow() <= 1) {
      const studentHeaders = [
        'Student ID', 'First Name', 'Last Name', 'Email', 'Grade Level',
        'Class/Section', 'Parent Email', 'Phone', 'Address', 'Emergency Contact',
        'Special Needs', 'Notes', 'Enrollment Date', 'Status'
      ];
      
      studentsSheet.getRange(1, 1, 1, studentHeaders.length).setValues([studentHeaders]);
      studentsSheet.getRange(1, 1, 1, studentHeaders.length).setFontWeight('bold');
      studentsSheet.getRange(1, 1, 1, studentHeaders.length).setBackground('#4285f4');
      studentsSheet.getRange(1, 1, 1, studentHeaders.length).setFontColor('white');
      studentsSheet.setFrozenRows(1);
      
      for (let i = 1; i <= studentHeaders.length; i++) {
        studentsSheet.autoResizeColumn(i);
      }
    }
    
    const assignmentsSheet = getOrCreateSheet(ASSIGNMENTS_SHEET_NAME);
    
    if (assignmentsSheet.getLastRow() <= 1) {
      const assignmentHeaders = [
        'Assignment ID', 'Assignment Name', 'Subject', 'Category', 'Total Points',
        'Due Date', 'Description', 'Weightage', 'Created Date'
      ];
      
      assignmentsSheet.getRange(1, 1, 1, assignmentHeaders.length).setValues([assignmentHeaders]);
      assignmentsSheet.getRange(1, 1, 1, assignmentHeaders.length).setFontWeight('bold');
      assignmentsSheet.getRange(1, 1, 1, assignmentHeaders.length).setBackground('#34a853');
      assignmentsSheet.getRange(1, 1, 1, assignmentHeaders.length).setFontColor('white');
      assignmentsSheet.setFrozenRows(1);
      
      for (let i = 1; i <= assignmentHeaders.length; i++) {
        assignmentsSheet.autoResizeColumn(i);
      }
    }
    
    const gradesSheet = getOrCreateSheet(GRADES_SHEET_NAME);
    
    if (gradesSheet.getLastRow() <= 1) {
      const gradeHeaders = [
        'Record ID', 'Student ID', 'Assignment ID', 'Score', 'Total Points',
        'Percentage', 'Letter Grade', 'Submission Date', 'Late', 'Comments', 'Graded Date'
      ];
      
      gradesSheet.getRange(1, 1, 1, gradeHeaders.length).setValues([gradeHeaders]);
      gradesSheet.getRange(1, 1, 1, gradeHeaders.length).setFontWeight('bold');
      gradesSheet.getRange(1, 1, 1, gradeHeaders.length).setBackground('#fbbc04');
      gradesSheet.getRange(1, 1, 1, gradeHeaders.length).setFontColor('black');
      gradesSheet.setFrozenRows(1);
      
      for (let i = 1; i <= gradeHeaders.length; i++) {
        gradesSheet.autoResizeColumn(i);
      }
    }
    
    const attendanceSheet = getOrCreateSheet(ATTENDANCE_SHEET_NAME);
    
    if (attendanceSheet.getLastRow() <= 1) {
      const attendanceHeaders = [
        'Record ID', 'Student ID', 'Date', 'Status', 'Tardiness (minutes)',
        'Excuse', 'Notes', 'Recorded By', 'Recorded Date'
      ];
      
      attendanceSheet.getRange(1, 1, 1, attendanceHeaders.length).setValues([attendanceHeaders]);
      attendanceSheet.getRange(1, 1, 1, attendanceHeaders.length).setFontWeight('bold');
      attendanceSheet.getRange(1, 1, 1, attendanceHeaders.length).setBackground('#ea4335');
      attendanceSheet.getRange(1, 1, 1, attendanceHeaders.length).setFontColor('white');
      attendanceSheet.setFrozenRows(1);
      
      for (let i = 1; i <= attendanceHeaders.length; i++) {
        attendanceSheet.autoResizeColumn(i);
      }
    }
    
    getOrCreateSheet(SETTINGS_SHEET_NAME);
    initializeSettings();
    
    SpreadsheetApp.getUi().alert('Success', 'Student Progress Tracker initialized successfully!', SpreadsheetApp.getUi().ButtonSet.OK);
    
  } catch (error) {
    console.error('Error initializing student tracker:', error);
    SpreadsheetApp.getUi().alert('Error', 'Failed to initialize student tracker: ' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function addStudent(studentData) {
  try {
    const sheet = getOrCreateSheet(STUDENTS_SHEET_NAME);
    
    if (sheet.getLastRow() <= 0) {
      initializeStudentTracker();
    }
    
    const studentId = generateStudentId(sheet);
    const newRow = [
      studentId,
      studentData.firstName || '',
      studentData.lastName || '',
      studentData.email || '',
      studentData.gradeLevel || '',
      studentData.classSection || '',
      studentData.parentEmail || '',
      studentData.phone || '',
      studentData.address || '',
      studentData.emergencyContact || '',
      studentData.specialNeeds || '',
      studentData.notes || '',
      studentData.enrollmentDate || new Date(),
      studentData.status || 'Active'
    ];
    
    sheet.appendRow(sanitizeRowValues_(newRow));
    
    return { success: true, studentId: studentId, message: 'Student added successfully!' };
    
  } catch (error) {
    console.error('Error adding student:', error);
    return { success: false, message: 'Failed to add student: ' + error.message };
  }
}

function addAssignment(assignmentData) {
  try {
    const sheet = getOrCreateSheet(ASSIGNMENTS_SHEET_NAME);
    
    const assignmentId = generateAssignmentId(sheet);
    const newRow = [
      assignmentId,
      assignmentData.assignmentName || '',
      assignmentData.subject || '',
      assignmentData.category || '',
      assignmentData.totalPoints || 100,
      assignmentData.dueDate || '',
      assignmentData.description || '',
      assignmentData.weightage || 1.0,
      new Date()
    ];
    
    sheet.appendRow(sanitizeRowValues_(newRow));
    
    return { success: true, assignmentId: assignmentId, message: 'Assignment added successfully!' };
    
  } catch (error) {
    console.error('Error adding assignment:', error);
    return { success: false, message: 'Failed to add assignment: ' + error.message };
  }
}

function recordGrade(gradeData) {
  try {
    const sheet = getOrCreateSheet(GRADES_SHEET_NAME);
    
    const percentage = (gradeData.score / gradeData.totalPoints) * 100;
    const letterGrade = getLetterGrade(percentage);
    const recordId = generateRecordId(sheet);
    
    const newRow = [
      recordId,
      gradeData.studentId || '',
      gradeData.assignmentId || '',
      gradeData.score || 0,
      gradeData.totalPoints || 100,
      percentage,
      letterGrade,
      gradeData.submissionDate || '',
      gradeData.late || false,
      gradeData.comments || '',
      new Date()
    ];
    
    sheet.appendRow(newRow);
    
    return { success: true, message: 'Grade recorded successfully!' };
    
  } catch (error) {
    console.error('Error recording grade:', error);
    return { success: false, message: 'Failed to record grade: ' + error.message };
  }
}

function recordAttendance(attendanceData) {
  try {
    const sheet = getOrCreateSheet(ATTENDANCE_SHEET_NAME);
    
    const recordId = generateRecordId(sheet);
    
    const newRow = [
      recordId,
      attendanceData.studentId || '',
      attendanceData.date || new Date(),
      attendanceData.status || 'Present',
      attendanceData.tardiness || 0,
      attendanceData.excuse || '',
      attendanceData.notes || '',
      Session.getActiveUser().getEmail(),
      new Date()
    ];
    
    sheet.appendRow(newRow);
    
    return { success: true, message: 'Attendance recorded successfully!' };
    
  } catch (error) {
    console.error('Error recording attendance:', error);
    return { success: false, message: 'Failed to record attendance: ' + error.message };
  }
}

function getAllStudents() {
  try {
    const sheet = getOrCreateSheet(STUDENTS_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    if (data.length <= 1) {
      return { success: true, data: [], headers: [] };
    }
    
    const headers = data[0];
    const students = data.slice(1);
    
    return { success: true, data: students, headers: headers };
    
  } catch (error) {
    console.error('Error getting students:', error);
    return { success: false, message: 'Failed to get students: ' + error.message };
  }
}

function getAllAssignments() {
  try {
    const sheet = getOrCreateSheet(ASSIGNMENTS_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    if (data.length <= 1) {
      return { success: true, data: [], headers: [] };
    }
    
    const headers = data[0];
    const assignments = data.slice(1);
    
    return { success: true, data: assignments, headers: headers };
    
  } catch (error) {
    console.error('Error getting assignments:', error);
    return { success: false, message: 'Failed to get assignments: ' + error.message };
  }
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
 * Reads the Grades and Assignments sheets ONCE and indexes grades by student.
 * Callers that touch every student pass the result around instead of re-reading
 * both sheets per student.
 */
function loadGradeBook_() {
  const gradesSheet = getOrCreateSheet(GRADES_SHEET_NAME);
  const assignmentsSheet = getOrCreateSheet(ASSIGNMENTS_SHEET_NAME);

  const gradesData = gradesSheet.getDataRange().getValues();
  const assignmentsData = assignmentsSheet.getDataRange().getValues();

  const gradesHeaders = gradesData.length > 0 ? gradesData[0] : [];
  const studentIdIndex = gradesHeaders.indexOf('Student ID');

  const gradesByStudent = {};
  if (gradesData.length > 1 && studentIdIndex !== -1) {
    gradesData.slice(1).forEach(row => {
      const key = row[studentIdIndex];
      if (!gradesByStudent[key]) {
        gradesByStudent[key] = [];
      }
      gradesByStudent[key].push(row);
    });
  }

  const assignmentsMap = {};
  if (assignmentsData.length > 1) {
    const assignmentsHeaders = assignmentsData[0];
    const assignmentIdIdx = assignmentsHeaders.indexOf('Assignment ID');
    const assignmentNameIdx = assignmentsHeaders.indexOf('Assignment Name');
    const subjectIdx = assignmentsHeaders.indexOf('Subject');
    const categoryIdx = assignmentsHeaders.indexOf('Category');

    assignmentsData.slice(1).forEach(assignment => {
      assignmentsMap[assignment[assignmentIdIdx]] = {
        name: assignment[assignmentNameIdx],
        subject: assignment[subjectIdx],
        category: categoryIdx === -1 ? '' : assignment[categoryIdx]
      };
    });
  }

  return {
    hasGrades: gradesData.length > 1,
    gradesHeaders: gradesHeaders,
    gradesByStudent: gradesByStudent,
    assignments: assignmentsMap,
    gradesData: gradesData
  };
}

/**
 * Reads the Attendance sheet ONCE and indexes records by student
 */
function loadAttendanceBook_() {
  const sheet = getOrCreateSheet(ATTENDANCE_SHEET_NAME);
  const data = sheet.getDataRange().getValues();

  const headers = data.length > 0 ? data[0] : [];
  const studentIdIndex = headers.indexOf('Student ID');

  const byStudent = {};
  if (data.length > 1 && studentIdIndex !== -1) {
    data.slice(1).forEach(row => {
      const key = row[studentIdIndex];
      if (!byStudent[key]) {
        byStudent[key] = [];
      }
      byStudent[key].push(row);
    });
  }

  return {
    hasRecords: data.length > 1,
    headers: headers,
    byStudent: byStudent,
    data: data
  };
}

function getStudentGrades(studentId, gradeBook) {
  try {
    const book = gradeBook || loadGradeBook_();

    if (!book.hasGrades) {
      return { success: true, grades: [], assignments: {} };
    }

    return {
      success: true,
      grades: book.gradesByStudent[studentId] || [],
      assignments: book.assignments,
      gradesHeaders: book.gradesHeaders
    };

  } catch (error) {
    console.error('Error getting student grades:', error);
    return { success: false, message: 'Failed to get student grades: ' + error.message };
  }
}

function getStudentAttendance(studentId, attendanceBook) {
  try {
    const book = attendanceBook || loadAttendanceBook_();

    if (!book.hasRecords) {
      return { success: true, attendance: [], headers: [] };
    }

    return {
      success: true,
      attendance: book.byStudent[studentId] || [],
      headers: book.headers
    };

  } catch (error) {
    console.error('Error getting student attendance:', error);
    return { success: false, message: 'Failed to get student attendance: ' + error.message };
  }
}

// Progress report blocks are 6 columns wide (the grade table is the widest section)
const REPORT_BLOCK_WIDTH = 6;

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

  setRow(0, ['STUDENT PROGRESS REPORT', '', '', new Date()]);
  formats.push({ row: 0, col: 1, numCols: 4, bold: true, fontSize: 16 });

  setRow(1, ['Student:', studentName]);
  formats.push({ row: 1, col: 1, numCols: 2, bold: true });

  setRow(2, ['Grade Level:', student[4] || 'Not specified']);
  setRow(3, ['Class/Section:', student[5] || 'Not specified']);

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
    const presentCount = attendance.filter(a => a[3] === 'Present').length;
    const absentCount = attendance.filter(a => a[3] === 'Absent').length;
    const tardyCount = attendance.filter(a => a[3] === 'Tardy').length;
    const total = attendance.length;

    const attendanceRate = total > 0 ? (presentCount / total) * 100 : 0;

    setRow(current, ['Total Days Recorded:', total]);
    setRow(current + 1, ['Present:', presentCount]);
    setRow(current + 2, ['Absent:', absentCount]);
    setRow(current + 3, ['Tardy:', tardyCount]);
    setRow(current + 4, ['Attendance Rate:', `${attendanceRate.toFixed(1)}%`]);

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
        padded.push(value === undefined || value === null ? '' : value);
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

function generateStudentProgressReport(studentId) {
  try {
    const studentsResult = getAllStudents();
    const gradesResult = getStudentGrades(studentId);
    const attendanceResult = getStudentAttendance(studentId);

    if (!studentsResult.success || !gradesResult.success || !attendanceResult.success) {
      return { success: false, message: 'Failed to gather student data.' };
    }

    const student = studentsResult.data.find(s => s[0] === studentId);
    if (!student) {
      return { success: false, message: 'Student not found.' };
    }

    const block = buildStudentReportBlock_(student, gradesResult, attendanceResult, loadGradingContext_());

    const reportsSheet = getOrCreateSheet(REPORTS_SHEET_NAME);
    const reportStartRow = reportsSheet.getLastRow() + 2;
    writeReportBlocks_(reportsSheet, [block], reportStartRow);

    return {
      success: true,
      message: `Progress report generated for ${block.studentName}`,
      reportLocation: `${REPORTS_SHEET_NAME} sheet, starting at row ${reportStartRow}`
    };

  } catch (error) {
    console.error('Error generating progress report:', error);
    return { success: false, message: 'Failed to generate progress report: ' + error.message };
  }
}

function flagAtRiskStudents() {
  try {
    const settings = getSettings();
    const threshold = settings.atRiskThreshold || 70;
    
    const studentsResult = getAllStudents();
    if (!studentsResult.success) {
      return { success: false, message: 'Failed to get students data.' };
    }
    
    const atRiskStudents = [];

    // Read Grades + Assignments once, then work from memory (was one full re-read per student)
    const gradeBook = loadGradeBook_();
    const grading = loadGradingContext_();

    // Students whose marks all sit in unweighted categories cannot be scored
    // against the threshold; they are counted and reported rather than flagged.
    let notAssessed = 0;

    for (const student of studentsResult.data) {
      const studentId = student[0];
      const studentName = `${student[1]} ${student[2]}`;

      const gradesResult = getStudentGrades(studentId, gradeBook);
      if (!gradesResult.success || gradesResult.grades.length === 0) {
        continue;
      }

      const weighted = computeWeightedGrade_(gradesResult.grades, gradeBook.assignments, grading.categories);

      if (weighted.percentage === null) {
        notAssessed++;
        continue;
      }

      if (weighted.percentage < threshold) {
        atRiskStudents.push({
          id: studentId,
          name: studentName,
          percentage: weighted.percentage.toFixed(1),
          label: getLetterGrade(weighted.percentage, grading.bands),
          gradeCount: weighted.markCount
        });
      }
    }

    const flaggingSheet = getOrCreateSheet('At-Risk Students');
    flaggingSheet.clear();

    const headers = ['Student ID', 'Student Name', 'Weighted Average (%)', 'Grade', 'Number of Grades', 'Status', 'Date Flagged'];
    flaggingSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    flaggingSheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    flaggingSheet.getRange(1, 1, 1, headers.length).setBackground('#ea4335');
    flaggingSheet.getRange(1, 1, 1, headers.length).setFontColor('white');
    
    if (atRiskStudents.length > 0) {
      const flaggedData = atRiskStudents.map(student => [
        student.id,
        student.name,
        student.percentage + '%',
        student.label,
        student.gradeCount,
        'At Risk',
        new Date()
      ]);
      
      const flaggedRange = flaggingSheet.getRange(2, 1, flaggedData.length, headers.length);
      flaggedRange.setValues(flaggedData);

      // Batched colour coding: one write instead of one per flagged student
      const backgrounds = atRiskStudents.map(student => {
        const percentage = parseFloat(student.percentage);
        let color = '#ffcdd2'; // Light red
        if (percentage < 60) color = '#f8bbd9'; // Pink
        if (percentage < 50) color = '#ffab91'; // Light orange

        return headers.map(() => color);
      });
      flaggedRange.setBackgrounds(backgrounds);
    }
    
    flaggingSheet.autoResizeColumns(1, headers.length);

    let message = `Flagged ${atRiskStudents.length} at-risk students (weighted average below ${threshold}%)`;
    if (notAssessed > 0) {
      message += `. ${notAssessed} student(s) have marks only in categories weighted 0%, so no weighted average could be calculated for them`;
    }

    return {
      success: true,
      message: message,
      count: atRiskStudents.length,
      notAssessed: notAssessed
    };
    
  } catch (error) {
    console.error('Error flagging at-risk students:', error);
    return { success: false, message: 'Failed to flag at-risk students: ' + error.message };
  }
}

function generateAllProgressReports() {
  try {
    const studentsResult = getAllStudents();
    if (!studentsResult.success || studentsResult.data.length === 0) {
      SpreadsheetApp.getUi().alert('No Data', 'No students found to generate reports.', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }

    // Read the source sheets once for the whole run, then build every report in memory
    const gradeBook = loadGradeBook_();
    const attendanceBook = loadAttendanceBook_();
    const grading = loadGradingContext_();

    const blocks = [];
    let successCount = 0;

    studentsResult.data.forEach(student => {
      try {
        const studentId = student[0];
        const gradesResult = getStudentGrades(studentId, gradeBook);
        const attendanceResult = getStudentAttendance(studentId, attendanceBook);

        if (!gradesResult.success || !attendanceResult.success) {
          return;
        }

        blocks.push(buildStudentReportBlock_(student, gradesResult, attendanceResult, grading));
        successCount++;
      } catch (studentError) {
        console.error('Error building report for student ' + student[0] + ':', studentError);
      }
    });

    const reportsSheet = getOrCreateSheet(REPORTS_SHEET_NAME);
    reportsSheet.clear();

    if (blocks.length > 0) {
      // All reports land in a single batched write
      writeReportBlocks_(reportsSheet, blocks, 2);
    }

    SpreadsheetApp.getUi().alert('Success',
      `Generated progress reports for ${successCount} out of ${studentsResult.data.length} students.`,
      SpreadsheetApp.getUi().ButtonSet.OK);

  } catch (error) {
    console.error('Error generating all progress reports:', error);
    SpreadsheetApp.getUi().alert('Error', 'Failed to generate progress reports: ' + error.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function getGradeDistribution() {
  try {
    const gradesSheet = getOrCreateSheet(GRADES_SHEET_NAME);
    const data = gradesSheet.getDataRange().getValues();
    
    if (data.length <= 1) {
      return { success: true, distribution: {} };
    }
    
    const headers = data[0];
    const letterGradeIndex = headers.indexOf('Letter Grade');
    
    const distribution = {};
    
    data.slice(1).forEach(row => {
      const letterGrade = row[letterGradeIndex] || 'No Grade';
      distribution[letterGrade] = (distribution[letterGrade] || 0) + 1;
    });
    
    return { success: true, distribution: distribution };
    
  } catch (error) {
    console.error('Error getting grade distribution:', error);
    return { success: false, message: 'Failed to get grade distribution: ' + error.message };
  }
}

function getClassStatistics() {
  try {
    const studentsResult = getAllStudents();

    // Grades + Assignments + Attendance are each read exactly once for this whole function
    const gradeBook = loadGradeBook_();
    const attendanceBook = loadAttendanceBook_();

    const gradesData = gradeBook.gradesData;
    const attendanceData = attendanceBook.data;

    const grading = loadGradingContext_();

    const stats = {
      totalStudents: studentsResult.data ? studentsResult.data.length : 0,
      totalAssignments: 0,
      averageGrade: 0,
      attendanceRate: 0,
      atRiskStudents: 0,
      // Weighted-grading visibility: how the overall grades were arrived at, and
      // how many students the weighting could not produce a number for.
      weightedCategories: grading.categories.filter(category => category.weight > 0).length,
      usingDefaultCategories: grading.categoriesAreDefault,
      usingDefaultScale: grading.scaleIsDefault,
      gradeBands: grading.bands.length,
      studentsWithoutWeightedMarks: 0
    };
    
    const assignmentsResult = getAllAssignments();
    stats.totalAssignments = assignmentsResult.data ? assignmentsResult.data.length : 0;
    
    if (gradesData.length > 1) {
      const headers = gradesData[0];
      const percentageIndex = headers.indexOf('Percentage');
      
      let totalPercentage = 0;
      let gradeCount = 0;
      
      gradesData.slice(1).forEach(row => {
        const percentage = toNumber_(row[percentageIndex]);
        if (percentage !== null) {
          totalPercentage += percentage;
          gradeCount++;
        }
      });
      
      stats.averageGrade = gradeCount > 0 ? (totalPercentage / gradeCount).toFixed(1) : 0;
    }
    
    if (attendanceData.length > 1) {
      const headers = attendanceData[0];
      const statusIndex = headers.indexOf('Status');
      
      let presentCount = 0;
      let totalRecords = 0;
      
      attendanceData.slice(1).forEach(row => {
        totalRecords++;
        if (row[statusIndex] === 'Present') {
          presentCount++;
        }
      });
      
      stats.attendanceRate = totalRecords > 0 ? ((presentCount / totalRecords) * 100).toFixed(1) : 0;
    }
    
    const settings = getSettings();
    const threshold = settings.atRiskThreshold || 70;
    
    if (studentsResult.data) {
      for (const student of studentsResult.data) {
        const studentId = student[0];
        const gradesResult = getStudentGrades(studentId, gradeBook);

        if (gradesResult.success && gradesResult.grades.length > 0) {
          const weighted = computeWeightedGrade_(gradesResult.grades, gradeBook.assignments, grading.categories);

          if (weighted.percentage === null) {
            stats.studentsWithoutWeightedMarks++;
          } else if (weighted.percentage < threshold) {
            stats.atRiskStudents++;
          }
        }
      }
    }
    
    return { success: true, stats: stats };
    
  } catch (error) {
    console.error('Error getting class statistics:', error);
    return { success: false, message: 'Failed to get class statistics: ' + error.message };
  }
}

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

  return {
    bands: scale.bands,
    scaleIsDefault: scale.isDefault,
    scaleMessage: scale.message,
    categories: categories.categories,
    categoriesAreDefault: categories.isDefault,
    categoriesMessage: categories.message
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

    buckets[key].earnedPoints += earned;
    buckets[key].totalPoints += points;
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
  try {
    const gradeBook = loadGradeBook_();
    const grading = loadGradingContext_();
    const gradesResult = getStudentGrades(studentId, gradeBook);

    if (!gradesResult.success) {
      return { success: false, message: gradesResult.message };
    }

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

  } catch (error) {
    console.error('Error building student grade breakdown:', error);
    return { success: false, message: 'Failed to build grade breakdown: ' + error.message };
  }
}

/**
 * Weighted grade for every student, from a single read of Students, Grades and
 * Assignments.
 */
function getWeightedGradeSummary() {
  try {
    const studentsResult = getAllStudents();
    if (!studentsResult.success) {
      return { success: false, message: studentsResult.message };
    }

    const gradeBook = loadGradeBook_();
    const grading = loadGradingContext_();

    const students = (studentsResult.data || []).map(student => {
      const grades = gradeBook.gradesByStudent[student[0]] || [];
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

  } catch (error) {
    console.error('Error building weighted grade summary:', error);
    return { success: false, message: 'Failed to build weighted grade summary: ' + error.message };
  }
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
 * Re-labels every recorded mark under the current grade scale, so a scale the
 * school edits applies to rows that were graded under the previous one.
 * Reads the sheet once and writes the Letter Grade column once.
 */
function recalculateLetterGrades() {
  try {
    const sheet = getOrCreateSheet(GRADES_SHEET_NAME);
    const data = sheet.getDataRange().getValues();

    if (data.length <= 1) {
      const ui = getUiSafe_();
      if (ui) {
        ui.alert('No grades', 'There are no recorded marks to re-label yet.', ui.ButtonSet.OK);
      }
      return { success: true, updated: 0, message: 'There are no recorded marks to re-label yet.' };
    }

    const headers = data[0];
    const percentageIndex = headers.indexOf('Percentage');
    const letterIndex = headers.indexOf('Letter Grade');

    if (percentageIndex === -1 || letterIndex === -1) {
      return {
        success: false,
        message: 'The "' + GRADES_SHEET_NAME + '" sheet has no Percentage or Letter Grade column.'
      };
    }

    const rows = data.slice(1);
    const confirmation = confirmGradeRewrite_(rows.length);
    if (!confirmation.proceed) {
      return { success: false, cancelled: true, message: confirmation.message };
    }

    const scale = getGradeScale();
    let changed = 0;
    let skipped = 0;

    const labels = rows.map(row => {
      const percentage = toNumber_(row[percentageIndex]);
      if (percentage === null) {
        skipped++;
        return [row[letterIndex]];
      }
      const label = getLetterGrade(percentage, scale.bands);
      if (label !== row[letterIndex]) {
        changed++;
      }
      return [label];
    });

    // One write for the whole column, regardless of how many marks exist
    sheet.getRange(2, letterIndex + 1, labels.length, 1).setValues(labels);

    const message = 'Re-labelled ' + rows.length + ' recorded mark(s); ' + changed + ' label(s) changed' +
      (skipped > 0 ? ', ' + skipped + ' row(s) had no usable percentage and were left alone' : '') + '.';

    const ui = getUiSafe_();
    if (ui) {
      ui.alert('Letter grades updated', message, ui.ButtonSet.OK);
    }

    return { success: true, updated: changed, skipped: skipped, message: message };

  } catch (error) {
    console.error('Error recalculating letter grades:', error);
    return { success: false, message: 'Failed to recalculate letter grades: ' + error.message };
  }
}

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

function generateRecordId(sheet) {
  return nextRecordId_(sheet, 'REC', 9);
}

function initializeSettings() {
  const properties = PropertiesService.getDocumentProperties();
  const defaultSettings = {
    'PF_AT_RISK_THRESHOLD': '70',
    'PF_NOTIFICATION_EMAIL': Session.getActiveUser().getEmail(),
    'PF_AUTO_GENERATE_REPORTS': 'false',
    'PF_ATTENDANCE_TRACKING': 'true',
    'PF_CLASS_NAME': 'My Class',
    'PF_SCHOOL_YEAR': new Date().getFullYear().toString()
  };
  
  Object.entries(defaultSettings).forEach(([key, value]) => {
    if (!properties.getProperty(key)) {
      properties.setProperty(key, value);
    }
  });
}

function getSettings() {
  const properties = PropertiesService.getDocumentProperties();
  return {
    atRiskThreshold: parseInt(properties.getProperty('PF_AT_RISK_THRESHOLD')) || 70,
    notificationEmail: properties.getProperty('PF_NOTIFICATION_EMAIL') || Session.getActiveUser().getEmail(),
    autoGenerateReports: properties.getProperty('PF_AUTO_GENERATE_REPORTS') === 'true',
    attendanceTracking: properties.getProperty('PF_ATTENDANCE_TRACKING') === 'true',
    className: properties.getProperty('PF_CLASS_NAME') || 'My Class',
    schoolYear: properties.getProperty('PF_SCHOOL_YEAR') || new Date().getFullYear().toString()
  };
}

function saveSettings(settings) {
  try {
    const properties = PropertiesService.getDocumentProperties();
    
    properties.setProperties({
      'PF_AT_RISK_THRESHOLD': (settings.atRiskThreshold || 70).toString(),
      'PF_NOTIFICATION_EMAIL': settings.notificationEmail || Session.getActiveUser().getEmail(),
      'PF_AUTO_GENERATE_REPORTS': settings.autoGenerateReports ? 'true' : 'false',
      'PF_ATTENDANCE_TRACKING': settings.attendanceTracking ? 'true' : 'false',
      'PF_CLASS_NAME': settings.className || 'My Class',
      'PF_SCHOOL_YEAR': settings.schoolYear || new Date().getFullYear().toString()
    });
    
    return { success: true, message: 'Settings saved successfully!' };
    
  } catch (error) {
    console.error('Error saving settings:', error);
    return { success: false, message: 'Failed to save settings: ' + error.message };
  }
}

function getOrCreateSheet(sheetName) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = spreadsheet.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = spreadsheet.insertSheet(sheetName);
  }
  
  return sheet;
}

function exportProgressData() {
  try {
    const studentsSheet = getOrCreateSheet(STUDENTS_SHEET_NAME);
    const gradesSheet = getOrCreateSheet(GRADES_SHEET_NAME);
    const attendanceSheet = getOrCreateSheet(ATTENDANCE_SHEET_NAME);
    
    const studentsData = studentsSheet.getDataRange().getValues();
    const gradesData = gradesSheet.getDataRange().getValues();
    const attendanceData = attendanceSheet.getDataRange().getValues();
    
    let csvContent = 'STUDENTS DATA\n';
    csvContent += studentsData.map(row => 
      row.map(cell => `"${cell.toString().replace(/"/g, '""')}"`).join(',')
    ).join('\n');
    
    csvContent += '\n\nGRADES DATA\n';
    csvContent += gradesData.map(row => 
      row.map(cell => `"${cell.toString().replace(/"/g, '""')}"`).join(',')
    ).join('\n');
    
    csvContent += '\n\nATTENDANCE DATA\n';
    csvContent += attendanceData.map(row => 
      row.map(cell => `"${cell.toString().replace(/"/g, '""')}"`).join(',')
    ).join('\n');
    
    const blob = Utilities.newBlob(csvContent, 'text/csv', 'progress_data.csv');
    const file = DriveApp.createFile(blob);
    
    return { 
      success: true, 
      message: 'Progress data exported successfully!',
      fileUrl: file.getUrl(),
      fileName: file.getName()
    };
    
  } catch (error) {
    console.error('Error exporting progress data:', error);
    return { success: false, message: 'Failed to export progress data: ' + error.message };
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Menu wrapper for flagAtRiskStudents.
 *
 * flagAtRiskStudents is a sidebar API function: it hands a result object back to
 * google.script.run. Wired straight to a menu item that object went nowhere,
 * so clicking "Flag At-Risk Students" did nothing the user could see, including
 * when it failed. This reports the outcome either way.
 */
function flagAtRiskStudentsFromMenu() {
  var ui = SpreadsheetApp.getUi();
  var result;

  try {
    result = flagAtRiskStudents();
  } catch (error) {
    ui.alert('Flag At-Risk Students', 'That did not finish: ' + (error && error.message ? error.message : error), ui.ButtonSet.OK);
    return;
  }

  // A declined confirmation is the user's own answer, not something to report back at them.
  if (result && result.cancelled) return;

  if (result && result.success === false) {
    ui.alert('Flag At-Risk Students', String(result.error || result.message || 'That did not complete.'), ui.ButtonSet.OK);
    return;
  }

  var note = result && (result.message || result.summary);
  ui.alert('Flag At-Risk Students', String(note || 'Done.'), ui.ButtonSet.OK);
}

/**
 * Neutralises spreadsheet formula injection on the way into a cell.
 *
 * A cell whose value starts with = + - or @ is a formula, not text. Anything
 * that reached this add-on from outside — something typed into a form, pasted
 * from a spreadsheet, imported from a file — would otherwise be written as a
 * LIVE formula: =IMPORTXML(...) can post a neighbouring cell to another site,
 * and =HYPERLINK(...) puts a link in the sheet that its owner never wrote.
 *
 * A leading apostrophe tells Sheets to store the value as literal text. The
 * apostrophe is a formatting marker, not part of the value, so what the user
 * typed is what they read back.
 */
function sanitizeCellValue_(value) {
  if (typeof value !== 'string') {
    return value;
  }
  // A plain number, signed or not, cannot be a formula. Left alone so "-2"
  // stays a number rather than becoming text.
  if (/^[+-]?\d+(\.\d+)?([eE][+-]?\d+)?$/.test(value.trim())) {
    return value;
  }
  // The formula parser ignores leading whitespace, so look past it.
  if (/^\s*[=+\-@]/.test(value)) {
    return "'" + value;
  }
  return value;
}

/**
 * sanitizeCellValue_ across one row.
 */
function sanitizeRowValues_(row) {
  return (row || []).map(sanitizeCellValue_);
}
