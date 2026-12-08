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
    .addItem('Flag At-Risk Students', 'flagAtRiskStudents')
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
    
    const studentId = generateStudentId();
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
    
    sheet.appendRow(newRow);
    
    return { success: true, studentId: studentId, message: 'Student added successfully!' };
    
  } catch (error) {
    console.error('Error adding student:', error);
    return { success: false, message: 'Failed to add student: ' + error.message };
  }
}

function addAssignment(assignmentData) {
  try {
    const sheet = getOrCreateSheet(ASSIGNMENTS_SHEET_NAME);
    
    const assignmentId = generateAssignmentId();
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
    
    sheet.appendRow(newRow);
    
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
    const recordId = generateRecordId();
    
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
    
    const recordId = generateRecordId();
    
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

function getStudentGrades(studentId) {
  try {
    const gradesSheet = getOrCreateSheet(GRADES_SHEET_NAME);
    const assignmentsSheet = getOrCreateSheet(ASSIGNMENTS_SHEET_NAME);
    
    const gradesData = gradesSheet.getDataRange().getValues();
    const assignmentsData = assignmentsSheet.getDataRange().getValues();
    
    if (gradesData.length <= 1) {
      return { success: true, grades: [], assignments: {} };
    }
    
    const gradesHeaders = gradesData[0];
    const assignmentsHeaders = assignmentsData.length > 1 ? assignmentsData[0] : [];
    
    const studentIdIndex = gradesHeaders.indexOf('Student ID');
    const assignmentIdIndex = gradesHeaders.indexOf('Assignment ID');
    
    const studentGrades = gradesData.slice(1).filter(row => row[studentIdIndex] === studentId);
    
    const assignmentsMap = {};
    if (assignmentsData.length > 1) {
      const assignmentIdIdx = assignmentsHeaders.indexOf('Assignment ID');
      const assignmentNameIdx = assignmentsHeaders.indexOf('Assignment Name');
      const subjectIdx = assignmentsHeaders.indexOf('Subject');
      
      assignmentsData.slice(1).forEach(assignment => {
        assignmentsMap[assignment[assignmentIdIdx]] = {
          name: assignment[assignmentNameIdx],
          subject: assignment[subjectIdx]
        };
      });
    }
    
    return { 
      success: true, 
      grades: studentGrades, 
      assignments: assignmentsMap,
      gradesHeaders: gradesHeaders 
    };
    
  } catch (error) {
    console.error('Error getting student grades:', error);
    return { success: false, message: 'Failed to get student grades: ' + error.message };
  }
}

function getStudentAttendance(studentId) {
  try {
    const sheet = getOrCreateSheet(ATTENDANCE_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    
    if (data.length <= 1) {
      return { success: true, attendance: [], headers: [] };
    }
    
    const headers = data[0];
    const studentIdIndex = headers.indexOf('Student ID');
    
    const studentAttendance = data.slice(1).filter(row => row[studentIdIndex] === studentId);
    
    return { success: true, attendance: studentAttendance, headers: headers };
    
  } catch (error) {
    console.error('Error getting student attendance:', error);
    return { success: false, message: 'Failed to get student attendance: ' + error.message };
  }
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
    
    const studentName = `${student[1]} ${student[2]}`;
    
    const reportsSheet = getOrCreateSheet(REPORTS_SHEET_NAME);
    
    const reportStartRow = reportsSheet.getLastRow() + 2;
    
    reportsSheet.getRange(reportStartRow, 1, 1, 4).setValues([[
      'STUDENT PROGRESS REPORT', '', '', new Date()
    ]]);
    reportsSheet.getRange(reportStartRow, 1, 1, 4).setFontWeight('bold').setFontSize(16);
    
    reportsSheet.getRange(reportStartRow + 1, 1, 1, 2).setValues([[
      'Student:', studentName
    ]]);
    reportsSheet.getRange(reportStartRow + 1, 1, 1, 2).setFontWeight('bold');
    
    reportsSheet.getRange(reportStartRow + 2, 1, 1, 2).setValues([[
      'Grade Level:', student[4] || 'Not specified'
    ]]);
    
    reportsSheet.getRange(reportStartRow + 3, 1, 1, 2).setValues([[
      'Class/Section:', student[5] || 'Not specified'
    ]]);
    
    let currentRow = reportStartRow + 5;
    
    reportsSheet.getRange(currentRow, 1).setValue('GRADE SUMMARY:');
    reportsSheet.getRange(currentRow, 1).setFontWeight('bold').setFontSize(14);
    currentRow += 1;
    
    if (gradesResult.grades.length > 0) {
      const gradeHeaders = ['Assignment', 'Subject', 'Score', 'Total Points', 'Percentage', 'Letter Grade'];
      reportsSheet.getRange(currentRow, 1, 1, gradeHeaders.length).setValues([gradeHeaders]);
      reportsSheet.getRange(currentRow, 1, 1, gradeHeaders.length).setFontWeight('bold');
      currentRow += 1;
      
      let totalPoints = 0;
      let earnedPoints = 0;
      
      gradesResult.grades.forEach(grade => {
        const assignmentId = grade[2];
        const assignment = gradesResult.assignments[assignmentId] || { name: 'Unknown', subject: 'Unknown' };
        
        const gradeRow = [
          assignment.name,
          assignment.subject,
          grade[3], // Score
          grade[4], // Total Points
          `${grade[5].toFixed(1)}%`, // Percentage
          grade[6] // Letter Grade
        ];
        
        reportsSheet.getRange(currentRow, 1, 1, gradeRow.length).setValues([gradeRow]);
        currentRow += 1;
        
        totalPoints += grade[4];
        earnedPoints += grade[3];
      });
      
      const overallPercentage = totalPoints > 0 ? (earnedPoints / totalPoints) * 100 : 0;
      const overallGrade = getLetterGrade(overallPercentage);
      
      currentRow += 1;
      reportsSheet.getRange(currentRow, 1, 1, 2).setValues([[
        'OVERALL GRADE:', `${overallPercentage.toFixed(1)}% (${overallGrade})`
      ]]);
      reportsSheet.getRange(currentRow, 1, 1, 2).setFontWeight('bold').setBackground('#e8f0fe');
      
    } else {
      reportsSheet.getRange(currentRow, 1).setValue('No grades recorded yet.');
    }
    
    currentRow += 3;
    
    reportsSheet.getRange(currentRow, 1).setValue('ATTENDANCE SUMMARY:');
    reportsSheet.getRange(currentRow, 1).setFontWeight('bold').setFontSize(14);
    currentRow += 1;
    
    if (attendanceResult.attendance.length > 0) {
      const presentCount = attendanceResult.attendance.filter(a => a[3] === 'Present').length;
      const absentCount = attendanceResult.attendance.filter(a => a[3] === 'Absent').length;
      const tardyCount = attendanceResult.attendance.filter(a => a[3] === 'Tardy').length;
      const total = attendanceResult.attendance.length;
      
      const attendanceRate = total > 0 ? (presentCount / total) * 100 : 0;
      
      const attendanceSummary = [
        ['Total Days Recorded:', total],
        ['Present:', presentCount],
        ['Absent:', absentCount],
        ['Tardy:', tardyCount],
        ['Attendance Rate:', `${attendanceRate.toFixed(1)}%`]
      ];
      
      reportsSheet.getRange(currentRow, 1, attendanceSummary.length, 2).setValues(attendanceSummary);
      
    } else {
      reportsSheet.getRange(currentRow, 1).setValue('No attendance records found.');
    }
    
    reportsSheet.autoResizeColumns(1, 6);
    
    return { 
      success: true, 
      message: `Progress report generated for ${studentName}`,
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
    
    for (const student of studentsResult.data) {
      const studentId = student[0];
      const studentName = `${student[1]} ${student[2]}`;
      
      const gradesResult = getStudentGrades(studentId);
      if (!gradesResult.success || gradesResult.grades.length === 0) {
        continue;
      }
      
      let totalPoints = 0;
      let earnedPoints = 0;
      
      gradesResult.grades.forEach(grade => {
        totalPoints += grade[4];
        earnedPoints += grade[3];
      });
      
      const overallPercentage = totalPoints > 0 ? (earnedPoints / totalPoints) * 100 : 0;
      
      if (overallPercentage < threshold) {
        atRiskStudents.push({
          id: studentId,
          name: studentName,
          percentage: overallPercentage.toFixed(1),
          gradeCount: gradesResult.grades.length
        });
      }
    }
    
    const flaggingSheet = getOrCreateSheet('At-Risk Students');
    flaggingSheet.clear();
    
    const headers = ['Student ID', 'Student Name', 'Current Average (%)', 'Number of Grades', 'Status', 'Date Flagged'];
    flaggingSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    flaggingSheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    flaggingSheet.getRange(1, 1, 1, headers.length).setBackground('#ea4335');
    flaggingSheet.getRange(1, 1, 1, headers.length).setFontColor('white');
    
    if (atRiskStudents.length > 0) {
      const flaggedData = atRiskStudents.map(student => [
        student.id,
        student.name,
        student.percentage + '%',
        student.gradeCount,
        'At Risk',
        new Date()
      ]);
      
      flaggingSheet.getRange(2, 1, flaggedData.length, headers.length).setValues(flaggedData);
      
      for (let i = 0; i < flaggedData.length; i++) {
        const percentage = parseFloat(atRiskStudents[i].percentage);
        let color = '#ffcdd2'; // Light red
        if (percentage < 60) color = '#f8bbd9'; // Pink
        if (percentage < 50) color = '#ffab91'; // Light orange
        
        flaggingSheet.getRange(i + 2, 1, 1, headers.length).setBackground(color);
      }
    }
    
    flaggingSheet.autoResizeColumns(1, headers.length);
    
    return { 
      success: true, 
      message: `Flagged ${atRiskStudents.length} at-risk students (below ${threshold}%)`,
      count: atRiskStudents.length 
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
    
    const reportsSheet = getOrCreateSheet(REPORTS_SHEET_NAME);
    reportsSheet.clear();
    
    let successCount = 0;
    
    studentsResult.data.forEach(student => {
      const studentId = student[0];
      const result = generateStudentProgressReport(studentId);
      if (result.success) {
        successCount++;
      }
    });
    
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
    const gradesSheet = getOrCreateSheet(GRADES_SHEET_NAME);
    const attendanceSheet = getOrCreateSheet(ATTENDANCE_SHEET_NAME);
    
    const gradesData = gradesSheet.getDataRange().getValues();
    const attendanceData = attendanceSheet.getDataRange().getValues();
    
    const stats = {
      totalStudents: studentsResult.data ? studentsResult.data.length : 0,
      totalAssignments: 0,
      averageGrade: 0,
      attendanceRate: 0,
      atRiskStudents: 0
    };
    
    const assignmentsResult = getAllAssignments();
    stats.totalAssignments = assignmentsResult.data ? assignmentsResult.data.length : 0;
    
    if (gradesData.length > 1) {
      const headers = gradesData[0];
      const percentageIndex = headers.indexOf('Percentage');
      
      let totalPercentage = 0;
      let gradeCount = 0;
      
      gradesData.slice(1).forEach(row => {
        if (row[percentageIndex] !== undefined && row[percentageIndex] !== '') {
          totalPercentage += parseFloat(row[percentageIndex]);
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
        const gradesResult = getStudentGrades(studentId);
        
        if (gradesResult.success && gradesResult.grades.length > 0) {
          let totalPoints = 0;
          let earnedPoints = 0;
          
          gradesResult.grades.forEach(grade => {
            totalPoints += grade[4];
            earnedPoints += grade[3];
          });
          
          const overallPercentage = totalPoints > 0 ? (earnedPoints / totalPoints) * 100 : 0;
          
          if (overallPercentage < threshold) {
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

function getLetterGrade(percentage) {
  if (percentage >= 97) return 'A+';
  if (percentage >= 93) return 'A';
  if (percentage >= 90) return 'A-';
  if (percentage >= 87) return 'B+';
  if (percentage >= 83) return 'B';
  if (percentage >= 80) return 'B-';
  if (percentage >= 77) return 'C+';
  if (percentage >= 73) return 'C';
  if (percentage >= 70) return 'C-';
  if (percentage >= 67) return 'D+';
  if (percentage >= 63) return 'D';
  if (percentage >= 60) return 'D-';
  return 'F';
}

function generateStudentId() {
  const prefix = 'STU';
  const timestamp = Date.now();
  const random = Math.floor(Math.random() * 1000);
  return `${prefix}${timestamp.toString().slice(-6)}${random.toString().padStart(3, '0')}`;
}

function generateAssignmentId() {
  const prefix = 'ASG';
  const timestamp = Date.now();
  const random = Math.floor(Math.random() * 1000);
  return `${prefix}${timestamp.toString().slice(-6)}${random.toString().padStart(3, '0')}`;
}

function generateRecordId() {
  const prefix = 'REC';
  const timestamp = Date.now();
  const random = Math.floor(Math.random() * 1000);
  return `${prefix}${timestamp.toString().slice(-6)}${random.toString().padStart(3, '0')}`;
}

function initializeSettings() {
  const properties = PropertiesService.getDocumentProperties();
  const defaultSettings = {
    'PF_AT_RISK_THRESHOLD': '70',
    'PF_GRADE_SCALE': 'standard',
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
    gradeScale: properties.getProperty('PF_GRADE_SCALE') || 'standard',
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
      'PF_GRADE_SCALE': settings.gradeScale || 'standard',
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